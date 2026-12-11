#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
render.py — 把 paper.json（结构化论文数据）渲染成 content.md + config.py，并调用引擎出 docx。

设计原则：
1. 不让大模型直接产出 Python 源码（中文引号 / 转义极易炸），模型只产出 JSON，这里确定性地渲染。
2. 正文清洗只做「引擎能接受」的最小子集：标题 / 段落 / 【表X-X】 / 【图X-X】。
3. 生成后把缺失图表清单（scaffold 结果）回传给调用方，便于前端提示。
"""
import json
import os
import re
import contextlib
import io

from paper_engine import (
    AppendixData,
    FigureData,
    PaperConfig,
    TableData,
    build_paper,
    scaffold_figures,
)

PLACEHOLDER_RE = re.compile(r'【(表|图)(\d+-\d+)】')
LIST_RE = re.compile(r'^(?:[-*+•]|\d+[.)、])\s+(.*)$')
HEADING_RE = re.compile(r'^(#{1,4})\s*(.*)$')


@contextlib.contextmanager
def _capture():
    """引擎会往 stdout 打 emoji（📐 等），Windows 的 GBK 控制台会直接崩。
    统一重定向到内存缓冲区，顺带把日志回传给前端。"""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        yield buf


def _strip_emphasis(text: str) -> str:
    text = text.replace('**', '').replace('__', '')
    text = re.sub(r'(?<!\*)\*(?!\*)', '', text)
    text = text.replace('`', '')
    return text


def _normalize_heading(level: str, text: str) -> str:
    text = text.strip()
    # "1.引言" / "1、引言" / "1引言" → "1 引言"
    m = re.match(r'^(\d+(?:\.\d+)*)\s*[.、]?\s*(.+)$', text)
    if m:
        text = f'{m.group(1)} {m.group(2).strip()}'
    return f'{level} {text}'


def normalize_body(md: str):
    """清洗模型正文，返回 (content_md, warnings)。"""
    md = md.replace('\r\n', '\n').replace('\r', '\n')
    md = re.sub(r'^```[a-zA-Z]*\s*$', '', md, flags=re.M)
    md = md.replace('```', '')

    warnings = []
    out = []
    buf = []
    counter = 0

    def flush():
        nonlocal counter
        if not buf:
            return
        para = ''.join(buf).strip()
        buf.clear()
        if para:
            out.append(para)
            out.append('')

    for raw in md.split('\n'):
        line = raw.rstrip()
        s = line.strip()

        if not s:
            flush()
            continue

        if s.startswith('#'):
            flush()
            m = HEADING_RE.match(s)
            out.append(_normalize_heading(m.group(1), m.group(2)))
            out.append('')
            continue

        # markdown 表格：引擎不支持，整行丢弃并提示
        if s.startswith('|') or (re.match(r'^:?-{2,}', s) and '|' in s):
            if 'markdown 表格' not in ' '.join(warnings):
                warnings.append('检测到 markdown 表格，引擎不支持，已丢弃；表格请放进 tables 字段')
            continue

        s = _strip_emphasis(s)

        # 列表项 → 独立段落，编号（1）（2）...
        m = LIST_RE.match(s)
        if m:
            counter += 1
            flush()
            out.append(f'（{counter}）{m.group(1).strip()}')
            out.append('')
            continue

        # 段内出现占位符 → 拆成「文字段 + 占位段」
        if PLACEHOLDER_RE.search(s):
            pos = 0
            for mk in PLACEHOLDER_RE.finditer(s):
                seg = s[pos:mk.start()].strip()
                if seg:
                    flush()
                    out.append(seg)
                    out.append('')
                flush()
                out.append(f'【{mk.group(1)}{mk.group(2)}】')
                out.append('')
                pos = mk.end()
            tail = s[pos:].strip()
            if tail:
                buf.append(tail)
            continue

        buf.append(s)

    flush()
    counter = 0

    # 合并多余空行
    cleaned = []
    for line in out:
        if line == '' and cleaned and cleaned[-1] == '':
            continue
        cleaned.append(line)
    text = '\n'.join(cleaned).strip() + '\n'
    return text, warnings


def _as_table(item):
    item = item or {}
    rows = item.get('rows') or []
    return TableData(
        caption=item.get('caption', ''),
        headers=[str(h) for h in (item.get('headers') or [])],
        rows=[[str(c) for c in row] for row in rows],
    )


def _as_figure(fig_id, item):
    item = item or {}
    caption = item.get('caption', '')
    file = item.get('file') or f'图{fig_id}_{caption}.png'
    return FigureData(caption=caption, file=file)


def _as_appendix(item):
    item = item or {}
    return AppendixData(
        title=item.get('title', ''),
        body_text=item.get('body_text', ''),
        content=item.get('content', ''),
        is_code=bool(item.get('is_code', False)),
        table_headers=list(item.get('table_headers') or []),
        table_rows=list(item.get('table_rows') or []),
        table_caption=item.get('table_caption', ''),
    )


def build_config(spec: dict, paper_dir: str, draw_dir: str) -> PaperConfig:
    meta = spec.get('meta') or {}
    abstract = spec.get('abstract') or {}
    return PaperConfig(
        title=meta.get('title', ''),
        author=meta.get('author', ''),
        major=meta.get('major', '软件工程'),
        class_=meta.get('class', ''),
        instructor=meta.get('instructor', ''),
        header_text=meta.get('header_text', ''),
        school=meta.get('school', '重庆工商大学派斯学院'),
        grade=meta.get('grade', '2023级'),
        abstract_cn=abstract.get('cn', ''),
        keywords_cn=abstract.get('keywords_cn', ''),
        abstract_en=abstract.get('en', ''),
        keywords_en=abstract.get('keywords_en', ''),
        tables={k: _as_table(v) for k, v in (spec.get('tables') or {}).items()},
        figures={k: _as_figure(k, v) for k, v in (spec.get('figures') or {}).items()},
        references=[str(r) for r in (spec.get('references') or [])],
        acknowledgments=spec.get('acknowledgments', ''),
        appendices=[_as_appendix(a) for a in (spec.get('appendices') or [])],
        paper_dir=paper_dir,
        draw_dir=draw_dir,
    )


def render_paper(spec: dict, workdir: str, output_name: str = None):
    """
    生成 paper 目录（content.md / config.py / generate.py / draw）并出 docx。

    返回 dict: {docx, content_md, config_py, todo, warnings, title}
    """
    paper_dir = os.path.join(workdir, 'paper')
    draw_dir = os.path.join(paper_dir, 'draw')
    os.makedirs(draw_dir, exist_ok=True)

    body, warnings = normalize_body(spec.get('body_md', ''))

    # 校验占位符与数据是否对齐
    declared_tables = set((spec.get('tables') or {}).keys())
    declared_figures = set((spec.get('figures') or {}).keys())
    used_tables = {m.group(2) for m in PLACEHOLDER_RE.finditer(body) if m.group(1) == '表'}
    used_figures = {m.group(2) for m in PLACEHOLDER_RE.finditer(body) if m.group(1) == '图'}
    for tid in sorted(used_tables - declared_tables):
        warnings.append(f'正文引用了【表{tid}】但 tables 里没有数据 → 文档会出现红字占位')
    for fid in sorted(used_figures - declared_figures):
        warnings.append(f'正文引用了【图{fid}】但 figures 里没有声明 → 文档会出现灰字占位')

    content_md = os.path.join(paper_dir, 'content.md')
    with open(content_md, 'w', encoding='utf-8', newline='\n') as f:
        f.write(body)

    cfg = build_config(spec, paper_dir, draw_dir)

    # 图表预检（缺失图会生成 .drawio 占位）
    with _capture() as engine_buf:
        missing, checklist = scaffold_figures(cfg, content_md)
        todo = [line.strip() for line in checklist]

        output_name = output_name or (spec.get('meta', {}).get('output_name') or
                                      f"{cfg.title or '课程论文'}.docx")
        output_name = re.sub(r'[\\/:*?"<>|]', '_', output_name)
        if not output_name.lower().endswith('.docx'):
            output_name += '.docx'
        docx_path = os.path.join(workdir, output_name)

        build_paper(cfg, content_md, docx_path, scaffold=False)

    engine_log = [line for line in engine_buf.getvalue().splitlines() if line.strip()]

    config_py = os.path.join(paper_dir, 'config.py')
    write_config_py(spec, config_py, paper_dir, draw_dir)
    write_generate_py(paper_dir, output_name)

    return {
        'docx': docx_path,
        'content_md': content_md,
        'config_py': config_py,
        'todo': todo,
        'warnings': warnings,
        'title': cfg.title,
        'missing_figures': missing,
        'engine_log': engine_log,
        'paper_json': os.path.join(paper_dir, 'paper.json'),
    }


def _py(value, indent=4):
    """把 Python 值序列化成源码片段（用 repr，天然处理中文引号/换行）。"""
    if isinstance(value, str):
        return repr(value)
    if isinstance(value, bool):
        return 'True' if value else 'False'
    if isinstance(value, (int, float)):
        return repr(value)
    if isinstance(value, (list, tuple)):
        inner = ', '.join(_py(v) for v in value)
        return '[' + inner + ']'
    if isinstance(value, dict):
        inner = ', '.join(f'{_py(k)}: {_py(v)}' for k, v in value.items())
        return '{' + inner + '}'
    return repr(value)


def write_config_py(spec, path, paper_dir, draw_dir):
    """输出可复用的 config.py（与 01-技术包 的目录约定一致）。"""
    meta = spec.get('meta') or {}
    abstract = spec.get('abstract') or {}
    lines = [
        '# -*- coding: utf-8 -*-',
        '"""自动生成：课程论文配置。改这里 → 重新运行 generate.py 即可。"""',
        'import os',
        '',
        'from paper_engine import AppendixData, FigureData, PaperConfig, TableData',
        '',
        'PAPER_DIR = os.path.dirname(os.path.abspath(__file__))',
        'DRAW_DIR = os.path.join(PAPER_DIR, \'draw\')',
        '',
        '',
        'TABLES = {}',
    ]
    table_lines = []
    for tid, item in (spec.get('tables') or {}).items():
        item = item or {}
        table_lines.append(
            f'    {tid!r}: TableData(caption={item.get("caption", "")!r}, '
            f'headers={[str(h) for h in (item.get("headers") or [])]!r}, '
            f'rows={[[str(c) for c in row] for row in (item.get("rows") or [])]!r}),'
        )
    if table_lines:
        lines[-1] = 'TABLES = {'
        lines.extend(table_lines)
        lines.append('}')

    fig_lines = []
    for fid, item in (spec.get('figures') or {}).items():
        item = item or {}
        file = item.get('file') or f'图{fid}_{item.get("caption", "")}.png'
        fig_lines.append(f'    {fid!r}: FigureData(caption={item.get("caption", "")!r}, file={file!r}),')
    lines.append('')
    if fig_lines:
        lines.append('FIGURES = {')
        lines.extend(fig_lines)
        lines.append('}')
    else:
        lines.append('FIGURES = {}')

    refs = [str(r) for r in (spec.get('references') or [])]
    lines.append('')
    lines.append('REFERENCES = [')
    for r in refs:
        lines.append(f'    {r!r},')
    lines.append(']')

    ack = spec.get('acknowledgments', '')
    lines.append('')
    lines.append(f'ACKNOWLEDGMENTS = {ack!r}')

    lines.append('')
    lines.append('APPENDICES = [')
    for a in (spec.get('appendices') or []):
        a = a or {}
        lines.append('    AppendixData(')
        lines.append(f'        title={a.get("title", "")!r},')
        lines.append(f'        body_text={a.get("body_text", "")!r},')
        lines.append(f'        content={a.get("content", "")!r},')
        lines.append(f'        is_code={bool(a.get("is_code", False))!r},')
        lines.append(f'        table_headers={list(a.get("table_headers") or [])!r},')
        lines.append(f'        table_rows={list(a.get("table_rows") or [])!r},')
        lines.append(f'        table_caption={a.get("table_caption", "")!r},')
        lines.append('    ),')
    lines.append(']')

    lines.extend([
        '',
        '',
        'def get_config():',
        '    return PaperConfig(',
        f'        title={meta.get("title", "")!r},',
        f'        author={meta.get("author", "")!r},',
        f'        major={meta.get("major", "软件工程")!r},',
        f'        class_={meta.get("class", "")!r},',
        f'        instructor={meta.get("instructor", "")!r},',
        f'        header_text={meta.get("header_text", "")!r},',
        f'        school={meta.get("school", "重庆工商大学派斯学院")!r},',
        f'        grade={meta.get("grade", "2023级")!r},',
        f'        abstract_cn={abstract.get("cn", "")!r},',
        f'        keywords_cn={abstract.get("keywords_cn", "")!r},',
        f'        abstract_en={abstract.get("en", "")!r},',
        f'        keywords_en={abstract.get("keywords_en", "")!r},',
        '        tables=TABLES,',
        '        figures=FIGURES,',
        '        references=REFERENCES,',
        '        acknowledgments=ACKNOWLEDGMENTS,',
        '        appendices=APPENDICES,',
        '        paper_dir=PAPER_DIR,',
        '        draw_dir=DRAW_DIR,',
        f'        output_name={os.path.basename(path) and "课程论文.docx"!r},',
        '    )',
        '',
    ])
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write('\n'.join(lines))


def write_generate_py(paper_dir, output_name):
    path = os.path.join(paper_dir, 'generate.py')
    if os.path.exists(path):
        return
    src = '''#!/usr/bin/env python3
"""<课程名> 课程论文 — 生成入口（自动生成）"""
import os
import sys

# 上一层（或引擎所在目录）加入 sys.path：按你的仓库结构自行调整
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from paper_engine import build_paper
import config

PAPER_DIR = os.path.dirname(os.path.abspath(__file__))
CONTENT_MD = os.path.join(PAPER_DIR, 'content.md')
OUTPUT = os.path.join(PAPER_DIR, {output_name!r})

cfg = config.get_config()
build_paper(cfg, CONTENT_MD, OUTPUT)
'''.format(output_name=output_name)
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(src)
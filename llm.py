#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
llm.py — 最小可用的 OpenAI 兼容客户端 + 两段式提示词（只用标准库，零依赖）。

支持：DeepSeek / 通义千问(DashScope 兼容模式) / 智谱 GLM / Moonshot / OpenAI / 任意中转
只要 base_url 兼容 `/chat/completions` 即可。
"""
import json
import re
import urllib.error
import urllib.request

DEFAULT_MODEL = 'deepseek-chat'

SYSTEM_PROMPT = (
    '你是重庆工商大学派斯学院计算机与智能工程学院的本科课程论文写作助手，'
    '擅长按工科"系统设计与实现"范式撰写课程论文：需求分析 → 系统设计 → 系统实现 → 系统测试。'
    '你只输出 JSON，不输出任何解释文字，不使用 markdown 代码围栏。'
)

CHANNELS = [
    {'name': 'DeepSeek', 'base_url': 'https://api.deepseek.com/v1', 'model': 'deepseek-chat'},
    {'name': '通义千问 DashScope', 'base_url': 'https://dashscope.aliyuncs.com/compatible-mode/v1', 'model': 'qwen-plus'},
    {'name': '智谱 GLM', 'base_url': 'https://open.bigmodel.cn/api/paas/v4', 'model': 'glm-4-plus'},
    {'name': 'Moonshot Kimi', 'base_url': 'https://api.moonshot.cn/v1', 'model': 'moonshot-v1-32k'},
    {'name': 'OpenAI', 'base_url': 'https://api.openai.com/v1', 'model': 'gpt-4o-mini'},
]


def _endpoint(base_url: str) -> str:
    base = (base_url or '').strip().rstrip('/')
    if not base:
        raise ValueError('未配置 API 地址（base_url）')
    if base.endswith('/chat/completions'):
        return base
    if re.search(r'/v\d+[a-z]*$', base):
        return base + '/chat/completions'
    return base + '/v1/chat/completions'


def chat(cfg: dict, messages: list, temperature: float = 0.7,
         max_tokens: int = 8192, timeout: int = 300) -> str:
    """调用 chat/completions，返回字符串内容。失败抛 RuntimeError（带可读原因）。"""
    base = cfg.get('base_url') or ''
    key = (cfg.get('api_key') or '').strip()
    model = (cfg.get('model') or DEFAULT_MODEL).strip()
    if not key:
        raise RuntimeError('还没有填写 API Key（右侧「API 配置」里填一次，会保存在本地 data/config.json）')

    payload = {
        'model': model,
        'messages': messages,
        'temperature': temperature,
        'max_tokens': max_tokens,
        'stream': False,
    }
    req = urllib.request.Request(
        _endpoint(base),
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={
            'Content-Type': 'application/json; charset=utf-8',
            'Authorization': 'Bearer ' + key,
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode('utf-8', 'replace')
    except urllib.error.HTTPError as e:
        body = ''
        try:
            body = e.read().decode('utf-8', 'replace')[:800]
        except Exception:
            pass
        hint = {
            401: 'API Key 无效或已过期',
            403: 'API Key 无权限，或该模型未开通',
            404: '接口地址不对（base_url 应以 /v1 之类结尾），或模型名不存在',
            429: '触发限流/余额不足，稍后再试或充值',
        }.get(e.code, '')
        raise RuntimeError(f'接口返回 HTTP {e.code} {hint}\n{body}') from None
    except urllib.error.URLError as e:
        raise RuntimeError(f'连不上接口：{e.reason}（检查网络 / 代理 / base_url）') from None
    except TimeoutError:
        raise RuntimeError('接口超时（>5 分钟）。可换更快的模型，或把要求写短一点') from None

    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        raise RuntimeError('接口返回的不是 JSON，可能是中转站错误页：\n' + raw[:500]) from None

    if isinstance(data, dict) and data.get('error'):
        err = data['error']
        msg = err.get('message') if isinstance(err, dict) else str(err)
        raise RuntimeError('接口报错：' + str(msg)[:500])

    try:
        return data['choices'][0]['message']['content']
    except (KeyError, IndexError, TypeError):
        raise RuntimeError('接口返回结构异常：' + raw[:500]) from None


def extract_json(text: str) -> dict:
    """从模型输出里稳健地抠出第一个 JSON 对象。"""
    if not text:
        raise ValueError('模型返回为空')
    text = text.strip()
    text = re.sub(r'^```(?:json)?\s*', '', text)
    text = re.sub(r'\s*```$', '', text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    m = re.search(r'```(?:json)?\s*(\{.*?\})\s*```', text, re.S)
    if m:
        try:
            return json.loads(m.group(1))
        except json.JSONDecodeError:
            pass

    start = text.find('{')
    if start < 0:
        raise ValueError('模型输出里没有 JSON 对象：\n' + text[:400])
    depth, in_str, esc = 0, False, False
    for i in range(start, len(text)):
        ch = text[i]
        if in_str:
            if esc:
                esc = False
            elif ch == '\\':
                esc = True
            elif ch == '"':
                in_str = False
            continue
        if ch == '"':
            in_str = True
        elif ch == '{':
            depth += 1
        elif ch == '}':
            depth -= 1
            if depth == 0:
                try:
                    return json.loads(text[start:i + 1])
                except json.JSONDecodeError as e:
                    raise ValueError(f'JSON 解析失败（可能被截断）：{e}') from None
    raise ValueError('模型输出被截断（JSON 未闭合）。请把「字数」调小，或换一个输出上限更大的模型')


# ---------------------------------------------------------------- 提示词

def _clip(text, limit):
    text = (text or '').strip()
    return text if len(text) <= limit else text[:limit] + '\n……（已截断）'


def _common(inputs: dict) -> str:
    parts = [f'课程名称：{inputs.get("course") or "（未填写，按题目推断）"}',
             f'论文题目：{inputs.get("topic") or "（未填写，请自拟一个具体的系统名）"}']
    if inputs.get('requirements'):
        parts.append('【学校/老师给的格式与内容要求（必须遵守）】\n' + _clip(inputs['requirements'], 6000))
    if inputs.get('materials'):
        parts.append('【可用的素材/资料（尽量用上，不要编造与之冲突的内容）】\n' + _clip(inputs['materials'], 5000))
    if inputs.get('extra'):
        parts.append('【其他补充要求】\n' + _clip(inputs['extra'], 2000))
    return '\n\n'.join(parts)


OUTLINE_TMPL = """{common}

请先规划这篇课程论文，只输出如下 JSON（不要任何其它文字）：
{{
  "meta": {{"title": "论文题目（具体到系统名，不要写"设计与实现"以外的空话）", "output_name": "文件名词干，不含扩展名"}},
  "abstract": {{
    "cn": "中文摘要 350-500 字：问题背景、用什么技术、做了哪几个模块、达到什么效果。不要写"本文具有重大意义"这类空话",
    "keywords_cn": "关键词 3-5 个，用中文分号；分隔",
    "en": "English abstract, 150-220 words, faithful translation of the Chinese one",
    "keywords_en": "keyword1; keyword2; keyword3"
  }},
  "chapters": [
    {{"no": "1", "title": "引言", "points": "这一章要写的 3-5 个要点", "words": 800}},
    ...共 7 章...
  ],
  "tables": [{{"id": "3-1", "caption": "表题（写清楚是什么）", "cols": 4, "rows": 5}}],
  "figures": [{{"id": "4-1", "caption": "图题（如：系统总体架构图）"}}],
  "tech_stack": "一句话说明技术选型"
}}

固定骨架（章号与标题不要改）：
1 引言 / 2 相关理论与技术概述 / 3 需求分析 / 4 系统设计 / 5 系统实现 / 6 系统测试 / 7 总结与展望
表格 3-4 张、图 1-2 张就够；表 id 用「章号-序号」，图同理。"""


BODY_TMPL = """{common}

已确定的规划（必须遵守，章号标题不要改）：
{plan}

现在写正文。只输出如下 JSON（不要任何其它文字）：

{{
  "body_md": "……正文……",
  "tables": {{"3-1": {{"caption": "表题", "headers": ["列1","列2","列3"], "rows": [["a","b","c"],["d","e","f"]]}}}},
  "figures": {{"4-1": {{"caption": "图题", "file": "图4-1_系统总体架构图.png"}}}},
  "references": ["[1] 作者. 题名[M]. 出版地: 出版社, 2023: 10-30.", "..."],
  "acknowledgments": "致谢 150-250 字，朴素、具体，不要浮夸",
  "appendices": [{{"title": "附录A 核心代码", "content": "关键代码 1-2 段", "is_code": true}}]
}}

body_md 的硬性规则（写错会直接排版失败，务必遵守）：
1. 只写 7 章正文。参考文献、致谢、附录**不要**写进 body_md（由 JSON 其它字段生成）
2. 标题写法：`# 1 引言`、`## 3.1 功能需求分析`、`### 3.1.1 用户角色`。井号后一个空格，编号与标题之间一个空格
3. **禁止**加粗、斜体、列表符号、代码块、markdown 表格、引用块。纯汉字叙述即可
4. 一个自然段写成一行（行内不要手动换行），段与段之间空一行
5. 表格位置单独放一行：`【表3-1】`；图片位置单独放一行：`【图4-1】`
6. 正文总量 5500-7000 字（不含表格），每章 600-1400 字，第 5 章可以长一些
7. 表格数据要具体（字段名、接口路径、测试用例、性能数字），不要写"数据1/数据2"
8. 图不要自己描述细节，只放占位符，图题写清楚是什么图
9. 参考文献 10-15 条，GB/T 7714 格式，真实可查；记不准的条目末尾加「（待核对）」
10. 不要出现"本文具有重要意义""综上所述"这类空洞套话；章节衔接直接写内容"""


def _plan_text(outline: dict) -> str:
    lines = []
    meta = outline.get('meta') or {}
    if meta.get('title'):
        lines.append('题目：' + meta['title'])
    if outline.get('tech_stack'):
        lines.append('技术选型：' + outline['tech_stack'])
    for ch in (outline.get('chapters') or []):
        lines.append(f"第{ch.get('no')}章 {ch.get('title')}（约{ch.get('words', 900)}字）：{ch.get('points', '')}")
    tabs = outline.get('tables') or []
    if tabs:
        lines.append('表格：' + '；'.join(f"【表{t.get('id')}】{t.get('caption')}（{t.get('cols', 4)}列×{t.get('rows', 5)}行）" for t in tabs))
    figs = outline.get('figures') or []
    if figs:
        lines.append('图片：' + '；'.join(f"【图{f.get('id')}】{f.get('caption')}" for f in figs))
    return '\n'.join(lines) or '（无，按固定骨架自主安排）'


def generate_spec(cfg: dict, inputs: dict, progress=None, temperature: float = 0.75) -> dict:
    """
    两段式生成：先规划，再写正文。返回可直接喂给 render.py 的 spec。
    progress: 可调用对象，接收一句进度文本。
    """
    progress = progress or (lambda m: None)

    progress('第 1/2 步：生成题目、摘要与章节目录…')
    outline_raw = chat(cfg, [
        {'role': 'system', 'content': SYSTEM_PROMPT},
        {'role': 'user', 'content': OUTLINE_TMPL.format(common=_common(inputs))},
    ], temperature=0.5, max_tokens=2048)
    outline = extract_json(outline_raw)

    progress('第 2/2 步：按目录撰写正文（约 6000 字，通常 1-3 分钟）…')
    body_raw = chat(cfg, [
        {'role': 'system', 'content': SYSTEM_PROMPT},
        {'role': 'user', 'content': BODY_TMPL.format(common=_common(inputs), plan=_plan_text(outline))},
    ], temperature=temperature, max_tokens=int(cfg.get('max_tokens') or 8192))
    body = extract_json(body_raw)

    spec = {
        'meta': {
            'title': (body.get('meta') or {}).get('title') or (outline.get('meta') or {}).get('title') or inputs.get('topic') or '',
            'author': inputs.get('author') or '',
            'major': inputs.get('major') or '软件工程',
            'class': inputs.get('class_') or '',
            'instructor': inputs.get('instructor') or '',
            'header_text': '',
            'school': inputs.get('school') or '重庆工商大学派斯学院',
            'grade': inputs.get('grade') or '2023级',
        },
        'abstract': outline.get('abstract') or {},
        'body_md': body.get('body_md') or '',
        'tables': body.get('tables') or {},
        'figures': body.get('figures') or {},
        'references': body.get('references') or [],
        'acknowledgments': body.get('acknowledgments') or '',
        'appendices': body.get('appendices') or [],
    }
    if not spec['body_md'].strip():
        raise RuntimeError('模型没有返回正文（body_md 为空）。换一个模型再试')
    return spec


def test_connection(cfg: dict) -> str:
    out = chat(cfg, [
        {'role': 'user', 'content': '只回复两个字：可用'},
    ], temperature=0, max_tokens=16, timeout=60)
    return (out or '').strip()[:40]
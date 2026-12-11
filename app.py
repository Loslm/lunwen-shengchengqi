#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
app.py — 课程论文生成服务（纯标准库 + python-docx，无前端构建、无框架）

启动：  python app.py
默认：  http://127.0.0.1:8765  （端口被占用会自动往后找）

接口一览：
  GET  /api/state          读取本地配置（Key 打码）
  POST /api/config         保存 API 配置 / 个人信息
  POST /api/test           测试 API 连通性
  POST /api/extract        上传文件 → 抽取纯文本（.docx/.txt/.md）
  POST /api/generate       创建任务（mode: ai | manual | json）
  GET  /api/job?id=        查询任务进度与结果
  GET  /api/download?...   下载 docx / content.md / config.py / 整个 zip
"""
import base64
import io
import json
import os
import re
import socket
import sys
import threading
import time
import traceback
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(APP_DIR, 'data')
JOBS_DIR = os.path.join(DATA_DIR, 'jobs')
CONFIG_PATH = os.path.join(DATA_DIR, 'config.json')
TEMPLATE_DIR = os.path.join(APP_DIR, 'templates')

sys.path.insert(0, APP_DIR)

import llm  # noqa: E402
import render  # noqa: E402

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except Exception:
        pass

DEFAULT_CONFIG = {
    'api': {
        'base_url': 'https://api.deepseek.com/v1',
        'api_key': '',
        'model': 'deepseek-chat',
        'max_tokens': 8192,
        'temperature': 0.75,
    },
    'profile': {
        'author': '',
        'major': '',
        'class_': '',
        'instructor': '',
        'school': '',
        'grade': '',
    },
}

JOBS = {}
JOBS_LOCK = threading.Lock()


# ---------------------------------------------------------------- 配置

def load_config():
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding='utf-8') as f:
                saved = json.load(f)
            for section in ('api', 'profile'):
                if isinstance(saved.get(section), dict):
                    cfg[section].update({k: v for k, v in saved[section].items() if v is not None})
        except Exception as e:
            print(f'[warn] 配置读取失败，使用默认值：{e}')
    return cfg


def save_config(cfg):
    os.makedirs(DATA_DIR, exist_ok=True)
    tmp = CONFIG_PATH + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(tmp, CONFIG_PATH)


def mask_key(key):
    key = (key or '').strip()
    if not key:
        return ''
    if len(key) <= 10:
        return key[:2] + '****'
    return key[:6] + '****' + key[-4:]


# ---------------------------------------------------------------- 任务

def new_job():
    jid = time.strftime('%Y%m%d-%H%M%S') + '-' + base64.b32encode(os.urandom(3)).decode().strip('=').lower()
    job = {
        'id': jid,
        'status': 'pending',
        'progress': [],
        'result': None,
        'error': None,
        'started': time.time(),
        'finished': None,
    }
    with JOBS_LOCK:
        JOBS[jid] = job
    return job


def job_log(job, msg):
    job['progress'].append({'t': round(time.time() - job['started'], 1), 'msg': msg})
    print(f"[{job['id']}] {msg}")


def _spec_from_manual(payload, profile):
    meta = dict(profile or {})
    meta.update(payload.get('meta') or {})
    abstract = payload.get('abstract') or {}
    content_md = payload.get('content_md') or ''
    if not content_md.strip():
        raise ValueError('正文是空的——请粘贴 content.md 内容，或改用「AI 生成」模式')

    refs = []
    for line in re.split(r'\n', payload.get('references_text') or ''):
        line = line.strip()
        if line:
            refs.append(line)

    return {
        'meta': {
            'title': meta.get('title') or payload.get('topic') or '课程论文',
            'author': meta.get('author') or '',
            'major': meta.get('major') or '软件工程',
            'class': meta.get('class_') or '',
            'instructor': meta.get('instructor') or '',
            'header_text': meta.get('header_text') or '',
            'school': meta.get('school') or '重庆工商大学派斯学院',
            'grade': meta.get('grade') or '2023级',
        },
        'abstract': abstract,
        'body_md': content_md,
        'tables': payload.get('tables') or {},
        'figures': payload.get('figures') or {},
        'references': payload.get('references') or refs,
        'acknowledgments': payload.get('acknowledgments') or '',
        'appendices': payload.get('appendices') or [],
    }


def run_job(job, payload, cfg):
    try:
        job['status'] = 'running'
        mode = payload.get('mode') or 'ai'
        workdir = os.path.join(JOBS_DIR, job['id'])
        os.makedirs(workdir, exist_ok=True)

        if mode == 'ai':
            inputs = {
                'course': payload.get('course') or '',
                'topic': payload.get('topic') or '',
                'requirements': payload.get('requirements') or '',
                'materials': payload.get('materials') or '',
                'outline': payload.get('outline') or '',
                'extra': payload.get('extra') or '',
            }
            inputs.update(cfg.get('profile') or {})
            inputs.update(payload.get('profile') or {})
            job_log(job, '已组装提示词，开始调用模型…')
            api_cfg = dict(cfg.get('api') or {})
            if payload.get('api_override'):
                api_cfg.update(payload['api_override'])
            spec = llm.generate_spec(
                api_cfg, inputs,
                progress=lambda m: job_log(job, m),
                temperature=float(api_cfg.get('temperature') or 0.75),
            )
            job_log(job, f"正文草稿到手：{len(spec.get('body_md', ''))} 字符")
        elif mode == 'manual':
            job_log(job, '手动模式：直接排版粘贴的内容…')
            spec = _spec_from_manual(payload, cfg.get('profile') or {})
        elif mode == 'json':
            job_log(job, 'JSON 模式：使用导入的 paper.json…')
            spec = payload.get('spec') or {}
            if not isinstance(spec, dict) or not spec.get('body_md'):
                raise ValueError('paper.json 里缺少 body_md')
        else:
            raise ValueError(f'未知模式：{mode}')

        with open(os.path.join(workdir, 'paper.json'), 'w', encoding='utf-8') as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)
        spec_json_path = os.path.join(workdir, 'paper.json')

        job_log(job, '清洗正文并排版（生成 docx）…')
        result = render.render_paper(spec, workdir, spec.get('meta', {}).get('output_name'))
        result['paper_json'] = spec_json_path
        for line in (result.get('engine_log') or [])[:30]:
            if line.strip():
                job_log(job, '· ' + line.strip())
        job_log(job, f"docx 已生成：{os.path.basename(result['docx'])}")

        job_log(job, '打包可编辑源码（paper/ 目录 + zip）…')
        zip_path = os.path.join(workdir, '论文源码.zip')
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            paper_dir = os.path.join(workdir, 'paper')
            for root, _dirs, files in os.walk(paper_dir):
                for name in files:
                    full = os.path.join(root, name)
                    zf.write(full, os.path.relpath(full, workdir))
            zf.write(result['docx'], os.path.basename(result['docx']))
            zf.write(spec_json_path, 'paper.json')

        body_chars = len(re.sub(r'\s', '', spec.get('body_md', '')))
        result.update({
            'zip': zip_path,
            'chars': body_chars,
            'tables': len(spec.get('tables') or {}),
            'figures': len(spec.get('figures') or {}),
            'references': len(spec.get('references') or []),
            'output_name': os.path.basename(result['docx']),
        })
        job['result'] = result
        job['status'] = 'done'
        job_log(job, '完成 ✅')
    except Exception as e:
        job['status'] = 'error'
        job['error'] = f'{type(e).__name__}: {e}'
        job_log(job, '失败：' + str(e))
        traceback.print_exc()
    finally:
        job['finished'] = time.time()


# ---------------------------------------------------------------- HTTP

class Handler(BaseHTTPRequestHandler):
    server_version = 'PaperKit/1.0'

    def log_message(self, fmt, *args):
        if os.environ.get('PAPERKIT_VERBOSE'):
            print('%s - %s' % (self.address_string(), fmt % args))

    # ---- helpers
    def _send(self, code, body, ctype='application/json; charset=utf-8', extra=None):
        if isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False))

    def _fail(self, code, msg):
        self._json({'ok': False, 'error': str(msg)}, code)

    def _body(self):
        length = int(self.headers.get('Content-Length') or 0)
        raw = self.rfile.read(length) if length else b''
        if not raw:
            return {}
        try:
            return json.loads(raw.decode('utf-8'))
        except Exception:
            raise ValueError('请求体不是合法 JSON')

    # ---- routes
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path in ('/', '/index.html'):
            return self._serve_file(os.path.join(TEMPLATE_DIR, 'index.html'), 'text/html; charset=utf-8')
        if path == '/favicon.ico':
            return self._send(204, b'')
        if path == '/api/health':
            return self._json({'ok': True, 'ts': time.time()})
        if path == '/api/state':
            cfg = load_config()
            return self._json({
                'ok': True,
                'api': {
                    'base_url': cfg['api'].get('base_url', ''),
                    'model': cfg['api'].get('model', ''),
                    'api_key_masked': mask_key(cfg['api'].get('api_key', '')),
                    'has_key': bool((cfg['api'].get('api_key') or '').strip()),
                    'max_tokens': cfg['api'].get('max_tokens', 8192),
                    'temperature': cfg['api'].get('temperature', 0.75),
                },
                'profile': cfg.get('profile', {}),
                'channels': llm.CHANNELS,
            })
        if path == '/api/job':
            jid = (qs.get('id') or [''])[0]
            with JOBS_LOCK:
                job = JOBS.get(jid)
            if not job:
                return self._fail(404, '任务不存在（服务重启过？）')
            return self._json({'ok': True, 'job': job})
        if path == '/api/download':
            return self._download(qs)

        return self._fail(404, '页面不存在：' + path)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            body = self._body()
        except ValueError as e:
            return self._fail(400, e)

        if path == '/api/config':
            cfg = load_config()
            api = body.get('api') or {}
            profile = body.get('profile') or {}
            for k, v in api.items():
                if k == 'api_key' and v in (None, ''):
                    continue  # 空值不覆盖已保存的 key
                if k in ('base_url', 'api_key', 'model'):
                    cfg['api'][k] = str(v).strip()
                elif k in ('max_tokens', 'temperature'):
                    try:
                        cfg['api'][k] = float(v) if k == 'temperature' else int(v)
                    except (TypeError, ValueError):
                        pass
            for k, v in profile.items():
                if k in cfg['profile']:
                    cfg['profile'][k] = str(v).strip()
            save_config(cfg)
            return self._json({'ok': True, 'api_key_masked': mask_key(cfg['api'].get('api_key', '')),
                               'message': '已保存到 data/config.json'})

        if path == '/api/test':
            cfg = load_config()
            api = dict(cfg['api'])
            api.update({k: v for k, v in (body.get('api') or {}).items() if v not in (None, '')})
            try:
                reply = llm.test_connection(api)
                return self._json({'ok': True, 'message': f'连接成功，模型回复：{reply}'})
            except Exception as e:
                return self._json({'ok': False, 'error': str(e)})

        if path == '/api/extract':
            return self._extract(body)

        if path == '/api/generate':
            cfg = load_config()
            mode = body.get('mode') or 'ai'
            if mode == 'ai' and not (cfg['api'].get('api_key') or '').strip():
                if not (body.get('api_override') or {}).get('api_key'):
                    return self._fail(400, '还没有配置 API Key，请先在「API 配置」里填写并保存')
            job = new_job()
            threading.Thread(target=run_job, args=(job, body, cfg), daemon=True).start()
            return self._json({'ok': True, 'job_id': job['id']})

        return self._fail(404, '接口不存在：' + path)

    # ---- files
    def _serve_file(self, path, ctype):
        if not os.path.exists(path):
            return self._send(404, '模板文件缺失：' + os.path.basename(path), 'text/plain; charset=utf-8')
        with open(path, 'rb') as f:
            data = f.read()
        return self._send(200, data, ctype)

    def _download(self, qs):
        jid = (qs.get('job') or [''])[0]
        kind = (qs.get('kind') or ['docx'])[0]
        with JOBS_LOCK:
            job = JOBS.get(jid)
        if not job or not job.get('result'):
            return self._fail(404, '还没有生成结果')
        result = job['result']
        mapping = {
            'docx': (result.get('docx'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'),
            'md': (result.get('content_md'), 'text/markdown; charset=utf-8'),
            'py': (result.get('config_py'), 'text/x-python; charset=utf-8'),
            'zip': (result.get('zip'), 'application/zip'),
            'json': (result.get('paper_json'), 'application/json; charset=utf-8'),
        }
        path, ctype = mapping.get(kind, (None, None))
        if not path or not os.path.exists(path):
            return self._fail(404, f'没有这种文件：{kind}')
        filename = os.path.basename(path)
        if kind == 'docx':
            filename = result.get('output_name') or filename
        with open(path, 'rb') as f:
            data = f.read()
        quoted = filename.encode('utf-8')
        import urllib.parse
        disp = "attachment; filename*=UTF-8''" + urllib.parse.quote(filename)
        return self._send(200, data, ctype, {'Content-Disposition': disp})

    def _extract(self, body):
        name = (body.get('filename') or 'upload.txt')
        b64 = (body.get('b64') or '')
        try:
            raw = base64.b64decode(b64)
        except Exception:
            return self._fail(400, '文件内容解码失败')
        if len(raw) > 20 * 1024 * 1024:
            return self._fail(400, '文件太大（>20MB）')

        ext = os.path.splitext(name)[1].lower()
        text = ''
        try:
            if ext == '.docx':
                from docx import Document
                doc = Document(io.BytesIO(raw))
                parts = [p.text for p in doc.paragraphs]
                for table in doc.tables:
                    for row in table.rows:
                        cells = [c.text.strip() for c in row.cells]
                        if any(cells):
                            parts.append(' | '.join(cells))
                text = '\n'.join(x for x in parts if x.strip())
            elif ext in ('.txt', '.md', '.markdown', '.csv', '.json', '.py'):
                for enc in ('utf-8', 'utf-8-sig', 'gb18030', 'gbk'):
                    try:
                        text = raw.decode(enc)
                        break
                    except UnicodeDecodeError:
                        continue
                if not text:
                    text = raw.decode('utf-8', 'replace')
            elif ext == '.doc':
                return self._fail(400, '旧版 .doc 读不了，请在 Word/WPS 里「另存为」.docx 或直接复制粘贴')
            elif ext == '.pdf':
                return self._fail(400, 'PDF 请直接复制文字粘贴，或另存为 .docx 再上传')
            else:
                return self._fail(400, f'不支持的类型 {ext or "（无扩展名）"}，请用 .docx/.txt/.md')
        except Exception as e:
            return self._fail(400, f'解析 {name} 失败：{e}')

        text = text.strip()
        return self._json({'ok': True, 'filename': name, 'chars': len(text), 'text': text[:60000]})


def free_port(start=8765, tries=40):
    for port in range(start, start + tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            # Windows 上 SO_REUSEADDR 允许两个进程绑同一端口（互抢连接），
            # 只有 POSIX 上它才是「TIME_WAIT 快速复用」的意思。
            if os.name != 'nt':
                s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(('127.0.0.1', port))
                return port
            except OSError:
                continue
    raise SystemExit('找不到可用端口')


def main():
    os.makedirs(JOBS_DIR, exist_ok=True)
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    port = free_port()
    url = f'http://127.0.0.1:{port}'
    try:
        with open(os.path.join(DATA_DIR, 'port.txt'), 'w', encoding='utf-8') as f:
            f.write(str(port))
    except OSError:
        pass
    server = ThreadingHTTPServer(('127.0.0.1', port), Handler)
    print('=' * 58)
    print('  课程论文生成服务已启动')
    print(f'  地址： {url}')
    print('  关闭窗口即可停止服务')
    print('=' * 58)
    if '--no-browser' not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\n已停止。')


if __name__ == '__main__':
    main()
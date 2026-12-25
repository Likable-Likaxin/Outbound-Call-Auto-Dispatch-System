# -*- coding: utf-8 -*-
"""实时单共享表格 · 分表服务

部署在 84 电脑上，提供网页端：
  1. 上传 Excel 追加到在线 WPS 表格「总表」
  2. 按自定义比例在总表填写 FY/HF/SH 编号（如 FY0001）
  3. 按总表地址列把名单分到子表 FY / HF / SH

只依赖 Python 标准库 + openpyxl（读取上传的 Excel）。
运行：
    python server.py            # 端口读取 config.json，默认 8083
"""
import base64
import hashlib
import hmac
import json
import os
import re
import sys
import time
import uuid
import threading
import traceback
import unicodedata
import urllib.request
import urllib.error
import urllib.parse
from datetime import datetime, date, timedelta
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.environ.get('KDOCS_CONFIG') or os.path.join(BASE_DIR, 'config.json')
UPLOAD_DIR = os.path.join(BASE_DIR, 'uploads')
LOG_DIR = os.path.join(BASE_DIR, 'logs')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

DEFAULT_CONFIG = {
    'wps_sid': '',
    'file_id': 'clrDaYZDI8ck',
    'doc_url': 'https://www.kdocs.cn/l/clrDaYZDI8ck',
    'doc_name': '实时单共享表格.xlsx',
    'main_sheet': '总表',
    'sub_sheets': ['FY', 'HF', 'SH'],
    'ratio': {'FY': 1, 'HF': 1, 'SH': 1},
    'number_mode': 'block',
    'number_pad': 4,
    'rules': {'FY': ['FY', '阜阳'], 'HF': ['HF', '合肥'], 'SH': ['SH', '上海']},
    'addr_header': '地址',
    'num_header': '编号',
    'name_header': '姓名',
    'staff': {'FY': [], 'HF': [], 'SH': []},
    'dingtalk_webhook': '',
    'dingtalk_secret': '',
    'notify_text': '【名单已经分配完成】',
    'documents': [],
    'active_file_id': '',
    'default_file_id': 'clrDaYZDI8ck',
    'allocation_mode': 'price',     # 新订单分配模式：order=按序号, time=按下单时间(最近->最远), price=按金额(高->低)
    'unaddressed_mode': 'number',   # 未填地址行的处理：number=按编号前缀(无编号则按比例)、ratio=全部按比例、skip=不分配
    'response_limit_hours': 1.5,    # 响应速度：超过多少小时记为慢呼（默认 1.5 小时）
    'rest_no_dispatch': True,       # 休息时间段默认不下发名单
    'staff_sync_minutes': 30,       # 每半小时自动按排班表同步分员工名单
    'shift_rests': {                # 各班次对应的休息时间段（默认不设置，可自定义添加）
        '早班': [],
        '白班': [],
        '晚班': [],
    },
    'port': 8083,
}

_cfg_lock = threading.Lock()
_op_lock = threading.Lock()          # 所有写操作串行执行
_uploads_lock = threading.Lock()
_uploads = {}                        # token -> {path, filename, header, rows, created}
_status_cache = {}                   # 可选缓存


# ---------------------------------------------------------------------------
# 配置
# ---------------------------------------------------------------------------
def load_config():
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    try:
        with open(CONFIG_PATH, encoding='utf-8') as f:
            user_cfg = json.load(f)
        for k, v in user_cfg.items():
            if k in ('ratio', 'rules') and isinstance(v, dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    except FileNotFoundError:
        pass
    # 兼容旧配置：确保 documents 列表里包含当前文档
    docs = []
    if isinstance(cfg.get('documents'), list):
        for d in cfg['documents']:
            if isinstance(d, dict) and str(d.get('file_id') or '').strip():
                docs.append({
                    'file_id': str(d['file_id']).strip(),
                    'name': str(d.get('name') or d['file_id']).strip(),
                    'url': str(d.get('url') or f'https://www.kdocs.cn/l/{d["file_id"]}').strip(),
                })
    active = str(cfg.get('active_file_id') or cfg.get('file_id') or '').strip()
    if active and all(d['file_id'] != active for d in docs):
        docs.insert(0, {
            'file_id': active,
            'name': str(cfg.get('doc_name') or active),
            'url': str(cfg.get('doc_url') or f'https://www.kdocs.cn/l/{active}'),
        })
    for d in docs:
        if d['file_id'] == active:
            cfg['file_id'] = d['file_id']
            cfg['doc_url'] = d['url']
            cfg['doc_name'] = d['name']
            break
    cfg['documents'] = docs
    cfg['active_file_id'] = active
    return cfg


def save_config(cfg):
    tmp = CONFIG_PATH + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(tmp, CONFIG_PATH)


def public_cfg(cfg):
    out = dict(cfg)
    out.pop('wps_sid', None)
    return out


def log_line(msg):
    line = f'[{datetime.now().strftime("%Y-%m-%d %H:%M:%S")}] {msg}'
    print(line, flush=True)
    try:
        with open(os.path.join(LOG_DIR, 'service.log'), 'a', encoding='utf-8') as f:
            f.write(line + '\n')
    except OSError:
        pass


# ---------------------------------------------------------------------------
# 限流 & KDocs HTTP 客户端
# ---------------------------------------------------------------------------
class KdocsError(Exception):
    pass


class RateLimiter:
    def __init__(self, max_per_sec=7):
        self.max_per_sec = max_per_sec
        self.times = []
        self.lock = threading.Lock()

    def wait(self):
        with self.lock:
            now = time.time()
            self.times = [t for t in self.times if now - t < 1.0]
            if len(self.times) >= self.max_per_sec:
                sleep = 1.0 - (now - self.times[0]) + 0.05
                if sleep > 0:
                    time.sleep(sleep)
                now = time.time()
                self.times = [t for t in self.times if now - t < 1.0]
            self.times.append(time.time())


_limiter = RateLimiter(7)
_ORIGIN = 'https://www.kdocs.cn'


class KdocsClient:
    def __init__(self, wps_sid, file_id):
        if not wps_sid:
            raise KdocsError('config.json 缺少 wps_sid 凭据')
        self.wps_sid = wps_sid
        self.file_id = file_id
        self.base = f'{_ORIGIN}/api/v3/office'
        self.cookie = f'wps_sid={wps_sid}; weboffice_branch=kdocs-amd-t-master-et-agentmode'

    def _request(self, url, payload=None, timeout=120):
        headers = {
            'Cookie': self.cookie,
            'Origin': _ORIGIN,
            'Referer': _ORIGIN + '/',
            'Accept': 'application/json, text/plain, */*',
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                          '(KHTML, like Gecko) Chrome/126.0 Safari/537.36',
        }
        data = None
        if payload is not None:
            data = json.dumps(payload, ensure_ascii=False).encode('utf-8')
            headers['Content-Type'] = 'application/json'
        req = urllib.request.Request(url, data=data, headers=headers, method='POST' if data is not None else 'GET')
        _limiter.wait()
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.status, resp.read().decode('utf-8', errors='replace')
        except urllib.error.HTTPError as e:
            body = e.read().decode('utf-8', errors='replace')
            return e.code, body
        except Exception as e:
            raise KdocsError(f'连接金山文档失败: {e}')

    def core(self, command, param):
        url = f'{self.base}/file/{urllib.parse.quote(str(self.file_id), safe="")}/core/execute'
        payload = {'command': command, 'param': param, 'use_cache': True}
        status, text = self._request(url, payload)
        if status != 200:
            raise KdocsError(f'{command} HTTP {status}: {text[:300]}')
        try:
            data = json.loads(text)
        except ValueError:
            raise KdocsError(f'{command} 返回非 JSON: {text[:300]}')
        if data.get('result') != 'ok':
            raise KdocsError(f'{command} 失败: {json.dumps(data, ensure_ascii=False)[:500]}')
        return data

    def script(self, js):
        url = f'{self.base}/file/{urllib.parse.quote(str(self.file_id), safe="")}/script?runtime_version=2.0'
        payload = {'script': js, 'script_name': 'script', 'file_id': self.file_id, 'Context': {}}
        status, text = self._request(url, payload)
        if status != 200:
            raise KdocsError(f'脚本接口 HTTP {status}: {text[:300]}')
        try:
            data = json.loads(text)
        except ValueError:
            raise KdocsError(f'脚本接口返回非 JSON: {text[:300]}')
        task_id = data.get('task_id') or ((data.get('data') or {}).get('task_id') if isinstance(data.get('data'), dict) else None)
        if not task_id:
            if data.get('error'):
                raise KdocsError(f'脚本执行失败: {data.get("error")}')
            return data
        task_url = f'{_ORIGIN}/api/v3/script/task?task_id={urllib.parse.quote(task_id, safe="")}'
        last = None
        for _ in range(40):
            time.sleep(0.5)
            st, txt = self._request(task_url)
            if st != 200:
                last = txt
                continue
            try:
                res = json.loads(txt)
            except ValueError:
                last = txt
                continue
            if res.get('status') == 'finished':
                if res.get('error'):
                    raise KdocsError(f'脚本执行失败: {res.get("error")}')
                return res
        raise KdocsError(f'脚本执行超时: {str(last)[:200]}')

    def file_info(self):
        url = f'{self.base}/file/{urllib.parse.quote(str(self.file_id), safe="")}'
        status, text = self._request(url)
        if status != 200:
            raise KdocsError(f'获取文档信息 HTTP {status}: {text[:200]}')
        return json.loads(text)


# ---------------------------------------------------------------------------
# 表格基础操作
# ---------------------------------------------------------------------------
def norm_text(v):
    return re.sub(r'\s+', '', str(v if v is not None else '')).replace('　', '').replace('﻿', '')


def is_addr_header(h):
    return '地址' in norm_text(h)


def is_num_header(h):
    return norm_text(h) == '编号'


def col_letter(idx):
    idx += 1
    s = ''
    while idx:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def cell_to_text(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        s = ('%.10f' % v).rstrip('0').rstrip('.')
        return s
    if isinstance(v, int):
        return str(v)
    return str(v)


def norm_order_no(v):
    """订单编号归一化，用于跨表去重比较：
    - 数字/浮点数统一成文本（整数型去掉 .0）
    - 全角转半角、去掉所有空白、去掉 Excel 文本前缀单引号
    - 纯数字带小数的统一去掉小数部分（如 12345.0 -> 12345）
    """
    if v is None:
        return ''
    s = cell_to_text(v)
    s = unicodedata.normalize('NFKC', s).strip()
    s = re.sub(r'\s+', '', s)
    s = s.lstrip("'")
    if re.fullmatch(r'\d+\.0+', s):
        s = s.split('.', 1)[0]
    return s


def get_sheets(client):
    d = client.core('http.et.getSheetsInfo', {})
    sheets = (d.get('detail') or {}).get('sheetsInfo') or []
    return [s for s in sheets if s.get('sheetType', 'et') == 'et']


def meta_by_name(sheets, name):
    for s in sheets:
        if s.get('sheetName') == name:
            return s
    return None


def read_range_cells(client, sheet_id, r1, r2, c1, c2):
    if r2 < r1 or c2 < c1:
        return {}
    d = client.core('http.et.getRangeData', {
        'sheetId': sheet_id,
        'range': {'rowFrom': r1, 'rowTo': r2, 'colFrom': c1, 'colTo': c2},
    })
    rd = (d.get('detail') or {}).get('rangeData') or []
    out = {}
    for c in rd:
        v = (c.get('understandableType') or {}).get('value')
        if v is None:
            v = c.get('cellText') or ''
        s = cell_to_text(v)
        if s != '':
            out[(c['rowFrom'], c['colFrom'])] = s
    return out


def read_row(client, sheet_id, row_idx, max_col):
    cells = read_range_cells(client, sheet_id, row_idx, row_idx, 0, max_col)
    return {c: v for (r, c), v in cells.items() if r == row_idx}


def read_header(client, meta):
    max_col = max(int(meta.get('colTo', 0)), 0)
    if meta.get('isEmpty'):
        return {}
    return read_row(client, meta['sheetId'], 0, max_col)


def read_sheet_grid(client, meta, max_col=None):
    """读取整个 sheet，返回 (sparse cells dict[(r,c)]=str, last_row, last_col)。"""
    if meta.get('isEmpty'):
        return {}, 0, max(int(meta.get('colTo', 0)), max_col or 0)
    r_end = max(int(meta.get('rowTo', 0)), 0)
    c_end = max(int(meta.get('colTo', 0)), max_col or 0)
    cells = {}
    step = 200
    start = 0
    while start <= r_end:
        stop = min(start + step - 1, r_end)
        cells.update(read_range_cells(client, meta['sheetId'], start, stop, 0, c_end))
        start = stop + 1
    return cells, r_end, c_end


def to_grid_rows(cells):
    rows = {}
    for (r, c), v in cells.items():
        rows.setdefault(r, {})[c] = v
    return rows


def cell_formula(v):
    s = '' if v is None else str(v)
    if s == '':
        return None
    # 前缀 ' 强制按文本保存：防止长数字精度丢失、日期被改写、前导零丢失、公式注入
    return "'" + s


def write_ops(client, sheet_id, ops, chunk_size=15000):
    total = 0
    for i in range(0, len(ops), chunk_size):
        chunk = ops[i:i + chunk_size]
        if not chunk:
            continue
        client.core('http.et.updateRangeData', {'sheetId': sheet_id, 'rangeData': chunk})
        total += len(chunk)
    return total


def clear_sheet(client, sheet_name, meta):
    """通过脚本接口清空 sheet 内容（保留格式）。"""
    if not meta or meta.get('isEmpty'):
        return
    max_c = max(int(meta.get('colTo', 0)), 0) + 30
    max_r = max(int(meta.get('rowTo', 0)), 0) + 30
    addr = f'A1:{col_letter(max_c)}{max_r + 1}'
    js = (f"let sh = Sheets.Item({json.dumps(sheet_name, ensure_ascii=False)});"
          f"sh.Range({json.dumps(addr)}).ClearContents(); return 'ok';")
    client.script(js)


def ensure_columns(client, cfg):
    """确保总表存在 地址列（找不到则在第一列新增）和 编号列。

    返回 dict: header{col:name}, addr_col, num_col, main_meta, sheets
    """
    sheets = get_sheets(client)
    main_name = cfg.get('main_sheet', '总表')
    main = meta_by_name(sheets, main_name)
    if not main:
        names = ', '.join(s.get('sheetName', '') for s in sheets)
        raise KdocsError(f'在线文档缺少工作表「{main_name}」，现有: {names}')
    header = read_header(client, main)
    if not header and main.get('isEmpty'):
        # 空表也允许继续，后续写入表头
        header = {}
    max_col = max(list(header.keys()) + [int(main.get('colTo', 0))] + [0])
    header_writes = []

    # ---- 地址列 ----
    addr_col = None
    for c in sorted(header):
        if is_addr_header(header[c]):
            addr_col = c
            break
    if addr_col is None:
        addr_name = cfg.get('addr_header') or '地址'
        col0_has_header = bool(str(header.get(0, '')).strip())
        col0_has_data = False
        if main.get('rowTo', 0) >= 1:
            col0_has_data = bool(read_range_cells(client, main['sheetId'], 1, main['rowTo'], 0, 0))
        if not col0_has_header and not col0_has_data:
            addr_col = 0
            header_writes.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': 0, 'colTo': 0,
                                  'formula': "'" + addr_name})
        else:
            # 第一列已有内容 → 在第一列插入一列
            js = (f"let sh = Sheets.Item({json.dumps(main_name, ensure_ascii=False)});"
                  f"sh.Range('A1').EntireColumn.Insert(); return 'ok';")
            client.script(js)
            addr_col = 0
            header_writes.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': 0, 'colTo': 0,
                                  'formula': "'" + addr_name})
        header[addr_col] = addr_name

    # ---- 编号列 ----
    num_col = None
    for c in sorted(header):
        if is_num_header(header[c]):
            num_col = c
            break
    if num_col is None:
        num_name = cfg.get('num_header') or '编号'
        max_col = max(max_col, addr_col, max(header.keys()) if header else 0)
        candidates = []
        for pref in (1, 0):
            if pref != addr_col:
                candidates.append(pref)
        candidates.extend([c for c in range(0, max_col + 2) if c != addr_col and c not in candidates])
        chosen = None
        for cand in candidates:
            if cand == addr_col:
                continue
            if str(header.get(cand, '')).strip():
                continue
            # 候选列下方不能有数据
            has_data = False
            if main.get('rowTo', 0) >= 1:
                has_data = bool(read_range_cells(client, main['sheetId'], 1, main['rowTo'], cand, cand))
            if not has_data:
                chosen = cand
                break
        if chosen is None:
            chosen = max_col + 1
        num_col = chosen
        header_writes.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': num_col, 'colTo': num_col,
                              'formula': "'" + num_name})
        header[num_col] = num_name

    # ---- 姓名列（B 列，表头「姓名」）----
    name_col = None
    for c in sorted(header):
        if norm_text(header[c]) == norm_text(cfg.get('name_header') or '姓名'):
            name_col = c
            break
    if name_col is None:
        for c in sorted(header):
            if '姓名' in norm_text(header[c]):
                name_col = c
                break
    if name_col is None:
        name_name = cfg.get('name_header') or '姓名'
        max_col = max(max_col, addr_col, num_col, max(header.keys()) if header else 0)
        candidates = [1, 0] + [c for c in range(0, max_col + 2)]
        chosen = None
        for cand in candidates:
            if cand in (addr_col, num_col):
                continue
            if str(header.get(cand, '')).strip():
                continue
            has_data = False
            if main.get('rowTo', 0) >= 1:
                has_data = bool(read_range_cells(client, main['sheetId'], 1, main['rowTo'], cand, cand))
            if not has_data:
                chosen = cand
                break
        if chosen is None:
            chosen = max_col + 1
        name_col = chosen
        header_writes.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': name_col, 'colTo': name_col,
                              'formula': "'" + name_name})
        header[name_col] = name_name

    if header_writes:
        write_ops(client, main['sheetId'], header_writes)
        sheets = get_sheets(client)
        main = meta_by_name(sheets, main_name)

    return {
        'header': header,
        'addr_col': addr_col,
        'num_col': num_col,
        'name_col': name_col,
        'main_meta': main,
        'sheets': sheets,
    }


# ---------------------------------------------------------------------------
# 上传的 Excel 解析
# ---------------------------------------------------------------------------
def conv_upload_cell(v):
    if v is None:
        return ''
    if isinstance(v, datetime):
        if v.hour or v.minute or v.second:
            return v.strftime('%Y-%m-%d %H:%M:%S')
        return v.strftime('%Y-%m-%d')
    if isinstance(v, date):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ('%.10f' % v).rstrip('0').rstrip('.')
    if isinstance(v, int):
        return str(v)
    return str(v).strip()


def parse_upload_file(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ValueError('服务器缺少 openpyxl，无法解析 Excel')
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        raise ValueError(f'无法读取 Excel（请确认是 .xlsx/.xlsm 格式且未加密）: {e}')
    try:
        chosen = None
        for ws in wb.worksheets:
            # 部分导出文件（如某些 WPS/ERP 导出）的 dimension 标记是错误的（例如写成 A1 但实际有几千行），
            # 只读模式下 openpyxl 会按 dimension 只读到表头；重置范围后按实际内容读取。
            try:
                if hasattr(ws, 'reset_dimensions'):
                    ws.reset_dimensions()
            except Exception:
                pass
            rows = []
            for row in ws.iter_rows(values_only=True):
                vals = [conv_upload_cell(v) for v in row]
                while vals and vals[-1] == '':
                    vals.pop()
                rows.append(vals)
            while rows and not any(rows[0]):
                rows.pop(0)
            if rows:
                chosen = rows
                break
        if not chosen:
            raise ValueError('Excel 里没有数据')
        header = [str(x).strip() for x in chosen[0]]
        while header and header[-1] == '':
            header.pop()
        body = []
        width = len(header)
        for r in chosen[1:]:
            if not any(r):
                continue
            if len(r) < width:
                r = r + [''] * (width - len(r))
            elif len(r) > width:
                # 数据行比表头宽时扩展表头
                header.extend([''] * (len(r) - len(header)))
                width = len(r)
            body.append(r[:width])
        return header, body
    finally:
        try:
            wb.close()
        except Exception:
            pass


def cleanup_uploads():
    now = time.time()
    with _uploads_lock:
        dead = [k for k, v in _uploads.items() if now - v.get('created', 0) > 3600]
        for k in dead:
            p = _uploads[k].get('path')
            _uploads.pop(k, None)
            try:
                if p and os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# 业务操作
# ---------------------------------------------------------------------------
def compute_counts(total, ratio):
    groups = ['FY', 'HF', 'SH']
    vals = {}
    for g in groups:
        try:
            x = float(ratio.get(g, 0))
        except (TypeError, ValueError):
            x = 0
        if x < 0:
            x = 0
        vals[g] = x
    s = sum(vals.values())
    if s <= 0:
        raise ValueError('比例必须大于 0')
    raw = {g: total * vals[g] / s for g in groups}
    counts = {g: int(raw[g] // 1) for g in groups}
    remain = total - sum(counts.values())
    order = sorted(groups, key=lambda g: (-(raw[g] - int(raw[g])), groups.index(g)))
    for i in range(remain):
        counts[order[i % len(order)]] += 1
    return counts, vals


def assign_groups(total, ratio, mode='block'):
    counts, vals = compute_counts(total, ratio)
    groups = ['FY', 'HF', 'SH']
    seq = []
    if mode == 'round':
        assigned = {g: 0 for g in groups}
        s = sum(vals.values())
        for i in range(1, total + 1):
            best = None
            best_err = None
            for g in groups:
                err = i * vals[g] / s - assigned[g]
                if best is None or err > best_err + 1e-12:
                    best = g
                    best_err = err
            seq.append(best)
            assigned[best] += 1
    else:
        for g in groups:
            seq.extend([g] * counts[g])
    return seq, counts


def filter_upload_rows(up_header, up_rows):
    """上传筛选：只保留【订单状态】= 待使用，且排除【售后标识】含「退款」的行。"""
    status_idx = None
    after_idx = None
    for i, h in enumerate(up_header):
        nh = norm_text(h)
        if status_idx is None and nh == '订单状态':
            status_idx = i
        if after_idx is None and nh == '售后标识':
            after_idx = i
    stats = {
        'total': len(up_rows), 'kept': len(up_rows),
        'skipped_status': 0, 'skipped_refund': 0,
        'status_col_found': status_idx is not None,
        'refund_col_found': after_idx is not None,
    }
    if status_idx is None:
        return list(up_rows), stats
    kept = []
    for row in up_rows:
        st = str(row[status_idx]).strip() if status_idx < len(row) else ''
        if st != '待使用':
            stats['skipped_status'] += 1
            continue
        if after_idx is not None:
            aft = str(row[after_idx]).strip() if after_idx < len(row) else ''
            if '退款' in aft:
                stats['skipped_refund'] += 1
                continue
        kept.append(row)
    stats['kept'] = len(kept)
    return kept, stats


def sort_upload_rows_by_price(up_header, up_rows):
    """把上传数据按【单价】从高到低排序（无单价或无法解析的排在最后）。返回 (排序后行, 是否找到单价列)。"""
    price_idx = None
    best_score = None
    for i, h in enumerate(up_header):
        sc = price_header_score(h)
        if sc is not None and (best_score is None or sc < best_score):
            best_score = sc
            price_idx = i
    if price_idx is None:
        return list(up_rows), False

    def key(item):
        idx, row = item
        val = row[price_idx] if price_idx < len(row) else ''
        p = parse_price_value(val)
        if p is not None:
            return (0, -p, idx)
        return (1, 0.0, idx)

    indexed = list(enumerate(up_rows))
    indexed.sort(key=key)
    return [row for _, row in indexed], True


def sort_upload_rows_by_time_desc(up_header, up_rows):
    """把上传数据按【下单时间】从最近到最远（降序）排序；无时间或无法解析的排在最后。"""
    time_idx = None
    for i, h in enumerate(up_header):
        nh = norm_text(h)
        if nh == '下单时间' or '下单时间' in nh:
            time_idx = i
            break
    if time_idx is None:
        return list(up_rows), False

    def key(item):
        idx, row = item
        val = row[time_idx] if time_idx < len(row) else ''
        norm = normalize_datetime_text(val)
        if norm:
            try:
                dt = datetime.strptime(norm, '%Y/%m/%d %H:%M:%S')
                return (0, -dt.timestamp(), idx)
            except ValueError:
                pass
        return (1, 0.0, idx)

    indexed = list(enumerate(up_rows))
    indexed.sort(key=key)
    return [row for _, row in indexed], True


def op_preview_upload(client, cfg, filename, file_bytes):
    if not filename:
        raise ValueError('缺少文件名')
    ext = os.path.splitext(filename)[1].lower()
    if ext not in ('.xlsx', '.xlsm'):
        raise ValueError('仅支持 .xlsx / .xlsm 格式，请先在 WPS/Excel 中另存为 .xlsx')
    if len(file_bytes) > 50 * 1024 * 1024:
        raise ValueError('文件太大（上限 50MB）')
    cleanup_uploads()
    token = uuid.uuid4().hex
    path = os.path.join(UPLOAD_DIR, token + '.xlsx')
    with open(path, 'wb') as f:
        f.write(file_bytes)
    try:
        header, body = parse_upload_file(path)
    except Exception:
        try:
            os.remove(path)
        except OSError:
            pass
        raise
    with _uploads_lock:
        _uploads[token] = {'path': path, 'filename': filename, 'header': header, 'rows': body, 'created': time.time()}

    # 读取总表现有表头，用于提示与推荐映射
    main_header = {}
    main_addr_col = None
    try:
        sheets = get_sheets(client)
        main = meta_by_name(sheets, cfg.get('main_sheet', '总表'))
        if main:
            main_header = read_header(client, main)
            for c in sorted(main_header):
                if is_addr_header(main_header[c]):
                    main_addr_col = c
                    break
    except Exception:
        pass

    # 推荐上传表中作为地址的列
    suggest_idx = None
    for i, h in enumerate(header):
        if is_addr_header(h):
            suggest_idx = i
            break
    if suggest_idx is None:
        main_norms = {norm_text(h) for h in main_header.values() if norm_text(h)}
        first = header[0] if header else ''
        if first and norm_text(first) not in main_norms and '订单编号' not in norm_text(first):
            # 上传表第一列不在总表表头里，默认视为地址列
            suggest_idx = 0

    filtered_body, filter_stats = filter_upload_rows(header, body)

    sample = []
    for row in (filtered_body[:5] or body[:5]):
        item = {}
        for i, h in enumerate(header):
            key = h or f'第{i + 1}列'
            item[key] = row[i] if i < len(row) else ''
        sample.append(item)

    return {
        'ok': True,
        'token': token,
        'filename': filename,
        'row_count': len(body),
        'kept_count': len(filtered_body),
        'filter_stats': filter_stats,
        'headers': [{'index': i, 'name': h or f'（第{i + 1}列，无表头）'} for i, h in enumerate(header)],
        'sample': sample,
        'suggest_addr_index': suggest_idx,
        'main_addr_header': main_header.get(main_addr_col) if main_addr_col is not None else None,
        'main_header_count': len([h for h in main_header.values() if str(h).strip()]),
    }


def op_append_upload(client, cfg, token, addr_src_idx=None, dedupe=True):
    with _uploads_lock:
        up = _uploads.get(token)
    if not up:
        raise ValueError('上传文件已过期，请重新选择文件')
    up_header = up['header']
    up_rows = up['rows']
    if not up_rows:
        raise ValueError('上传的 Excel 没有数据行')
    # 上传筛选：只保留【订单状态】=待使用，并排除【售后标识】含「退款」的行
    up_rows, filter_stats = filter_upload_rows(up_header, up_rows)
    if not up_rows:
        raise ValueError(
            f'上传的 Excel 筛选后没有可导入的数据：共 {filter_stats["total"]} 行，'
            f'订单状态非「待使用」{filter_stats["skipped_status"]} 行，'
            f'售后标识含退款 {filter_stats["skipped_refund"]} 行'
        )
    # 写入总表前按当前分配模式排序，保证后续按比例分段时顺序正确
    alloc_mode = cfg.get('allocation_mode') if cfg.get('allocation_mode') in ('order', 'time', 'price') else 'price'
    if alloc_mode == 'order':
        upload_sorted_note = '按原行顺序写入（按序号分配）'
    elif alloc_mode == 'time':
        up_rows, has_time_col = sort_upload_rows_by_time_desc(up_header, up_rows)
        upload_sorted_note = '已按【下单时间】从最近到最远排序写入' if has_time_col else '未找到【下单时间】列，按原顺序写入'
    else:
        up_rows, has_price_col = sort_upload_rows_by_price(up_header, up_rows)
        upload_sorted_note = '已按【单价/金额】从高到低排序写入' if has_price_col else '未找到【单价/金额】列，按原顺序写入'

    info = ensure_columns(client, cfg)
    header = dict(info['header'])
    addr_col = info['addr_col']
    num_col = info['num_col']
    main = info['main_meta']
    main_name = cfg.get('main_sheet', '总表')

    main_norm = {}
    for c, h in header.items():
        nh = norm_text(h)
        if nh and nh not in main_norm:
            main_norm[nh] = c

    max_col = max(list(header.keys()) + [int(main.get('colTo', 0)), addr_col, num_col])
    mapping = []            # (src_idx, dst_col)
    new_headers = []        # (dst_col, name)
    used_dst = {}
    for i, h in enumerate(up_header):
        nh = norm_text(h)
        if addr_src_idx is not None and i == addr_src_idx:
            dst = addr_col
        elif addr_src_idx is not None and is_addr_header(h):
            # 用户已手工指定地址列，忽略上传表里其它叫“地址”的列
            continue
        elif is_addr_header(h):
            dst = addr_col
        elif nh == '编号':
            dst = num_col
        elif nh and nh in main_norm:
            dst = main_norm[nh]
        elif nh:
            max_col += 1
            dst = max_col
            new_headers.append((dst, str(h).strip()))
            main_norm[nh] = dst
        else:
            continue
        if dst in used_dst:
            # 多个上传列映射到同一目标列时，保留第一个非空/第一个映射，避免冲突
            continue
        used_dst[dst] = i
        mapping.append((i, dst))

    if not mapping:
        raise ValueError('上传的 Excel 没有可识别的列')

    # 去重校验：每次导入都必须按「订单编号」与在线总表去重（上传表、总表都必须有「订单编号」列）
    order_src = None
    main_order_col = None
    if dedupe:
        for i, h in enumerate(up_header):
            if norm_text(h) == '订单编号':
                order_src = i
                break
        if order_src is None:
            raise ValueError('上传的 Excel 缺少「订单编号」列，无法与在线总表去重，已取消导入')
        main_order_col = main_norm.get('订单编号')
        if main_order_col is None:
            raise ValueError('在线「总表」缺少「订单编号」列，无法去重，已取消导入')

    # 新表头写入总表末尾
    if new_headers:
        header_ops = [{
            'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': c, 'colTo': c,
            'formula': "'" + name,
        } for c, name in new_headers]
        write_ops(client, main['sheetId'], header_ops)
        for c, name in new_headers:
            header[c] = name

    existing = set()
    # 只读取总表「订单编号」列（分块读到空即停）来确定最后一行与已有订单号，避免整表大范围读取
    main_order_lookup = main_norm.get('订单编号') if main_order_col is None else main_order_col
    last_row = 0
    if main_order_lookup is not None:
        order_map = read_col_map_until_empty(client, main['sheetId'], main_order_lookup)
        if order_map:
            last_row = max(order_map.keys())
        if dedupe:
            for v in order_map.values():
                s = norm_order_no(v)
                if s:
                    existing.add(s)
    else:
        for c in [addr_col, num_col]:
            if c is None:
                continue
            m = read_col_map_until_empty(client, main['sheetId'], c)
            if m:
                last_row = max(last_row, max(m.keys()))

    cursor = last_row
    ops = []
    added = 0
    dup = 0
    empty = 0
    no_order = 0
    uploaded_seen = set()
    for row in up_rows:
        if not any(str(x).strip() for x in row):
            empty += 1
            continue
        if dedupe:
            ono = norm_order_no(row[order_src]) if order_src < len(row) else ''
            if not ono:
                no_order += 1
                continue
            if ono in existing or ono in uploaded_seen:
                dup += 1
                continue
            uploaded_seen.add(ono)
        cursor += 1
        added += 1
        for src, dst in mapping:
            v = row[src] if src < len(row) else ''
            if v is None:
                continue
            f = cell_formula(v)
            if f is None:
                continue
            ops.append({'opType': 'formula', 'rowFrom': cursor, 'rowTo': cursor,
                        'colFrom': dst, 'colTo': dst, 'formula': f})

    if ops:
        write_ops(client, main['sheetId'], ops)

    new_cols = [name for _, name in new_headers]
    sort_note = '；' + upload_sorted_note
    msg = f'已追加 {added} 行到「{main_name}」'
    if filter_stats.get('status_col_found'):
        msg += (f'（上传共 {filter_stats["total"]} 行，仅保留订单状态=待使用且售后退款除外：'
                f'筛掉状态不符 {filter_stats["skipped_status"]} 行、售后退款 {filter_stats["skipped_refund"]} 行'
                f'{sort_note}）')
    else:
        msg += f'（上传表无「订单状态」列，未执行筛选{sort_note}）'
    if dup:
        msg += f'，跳过重复订单 {dup} 行（已与在线总表按订单编号去重）'
    if no_order:
        msg += f'，跳过无订单编号 {no_order} 行'
    if empty:
        msg += f'，跳过空行 {empty} 行'
    if new_cols:
        msg += f'，新增列: {"、".join(new_cols)}'
    if addr_src_idx is not None:
        src_name = up_header[addr_src_idx] if addr_src_idx < len(up_header) else f'第{addr_src_idx + 1}列'
        msg += f'；地址取自上传表「{src_name or "第一列"}」'
    log_line(msg)
    return {'ok': True, 'added': added, 'duplicates': dup, 'empty': empty, 'no_order': no_order,
            'filter_stats': filter_stats,
            'new_columns': new_cols, 'message': msg,
            'header_cols': {str(k): v for k, v in sorted(header.items()) if str(v).strip()},
            'addr_col': addr_col, 'num_col': num_col}


def normalize_staff(staff):
    out = {}
    for g in ('FY', 'HF', 'SH'):
        vals = staff.get(g) if isinstance(staff, dict) else None
        if isinstance(vals, str):
            vals = re.split(r'[,，、\s]+', vals)
        names = []
        for x in (vals or []):
            s = str(x).strip()
            if s and s not in names:
                names.append(s)
        if not names:
            raise ValueError(f'{g} 分组至少需要填写 1 个员工姓名')
        out[g] = names
    return out


def parse_price_value(v):
    s = str(v if v is not None else '').strip()
    if not s or s == '-':
        return None
    s = s.replace(',', '').replace('，', '').replace('¥', '').replace('￥', '').replace('元', '').strip()
    try:
        return float(s)
    except ValueError:
        return None


def price_header_score(h):
    nh = norm_text(h)
    if not nh:
        return None
    if nh in ('单价', '金额', '商品售价（单价）', '商品售价(单价)'):
        return 0
    if '单价' in nh:
        return 1
    if nh in ('用户实付', '订单实收', '订单金额', '商品金额', '成交金额', '实付金额'):
        return 2
    if '金额' in nh and not any(x in nh for x in ('退款', '加价', '邮费', '补贴')):
        return 3
    return None


def find_price_col(header):
    best = None
    best_score = None
    for c in sorted(header):
        sc = price_header_score(header[c])
        if sc is not None and (best_score is None or sc < best_score):
            best_score = sc
            best = c
    return best


def sort_rows_by_unit_price(row_list, rows, price_col):
    if price_col is None:
        return list(row_list)

    def key(r):
        p = parse_price_value(rows.get(r, {}).get(price_col, ''))
        if p is not None:
            return (0, -p, r)
        return (1, 0.0, r)

    return sorted(row_list, key=key)


def find_time_col(header):
    for c in sorted(header):
        if norm_text(header[c]) == '下单时间':
            return c
    for c in sorted(header):
        if '下单时间' in norm_text(header[c]):
            return c
    return None


def sort_rows_by_alloc_mode(row_list, rows, alloc_mode, price_col=None, time_col=None):
    """按分配模式排序：order=保持行顺序；time=下单时间最近->最远；price=金额高->低。"""
    if alloc_mode == 'time' and time_col is not None:
        def key(r):
            val = rows.get(r, {}).get(time_col, '')
            norm = normalize_datetime_text(val)
            if norm:
                try:
                    dt = datetime.strptime(norm, '%Y/%m/%d %H:%M:%S')
                    return (0, -dt.timestamp(), r)
                except ValueError:
                    pass
            return (1, 0.0, r)
        return sorted(row_list, key=key)
    if alloc_mode == 'price' and price_col is not None:
        return sort_rows_by_unit_price(row_list, rows, price_col)
    return list(row_list)


def assign_groups_by_price(total, ratio):
    """按比例分段依次分配：第一段 HF，第二段 FY，最后一段 SH。"""
    counts, _ = compute_counts(total, ratio)
    seq = []
    for g in ('HF', 'FY', 'SH'):
        seq.extend([g] * counts[g])
    return seq, counts


def op_fill_numbers(client, cfg, ratio, mode):
    """按比例填写编号（FY/HF/SH）：只给编号为空的行追加编号，已有编号保持不变。
    新增行按【单价】从高到低分配：单价高的给 HF，其次给 FY，单价低的给 SH。
    仅读取必要列 + 分块读到空即停，避免整表大范围读取导致变慢。"""
    if not isinstance(ratio, dict):
        raise ValueError('缺少编号比例')
    compute_counts(1, ratio)  # 校验比例
    if mode not in ('block', 'round'):
        mode = 'block'

    alloc_mode = cfg.get('allocation_mode') if cfg.get('allocation_mode') in ('order', 'time', 'price') else 'price'
    info = ensure_columns(client, cfg)
    header = info['header']
    num_col = info['num_col']
    main = info['main_meta']
    addr_col = info['addr_col']
    order_col = None
    for c in sorted(header):
        if norm_text(header[c]) == '订单编号':
            order_col = c
            break
    price_col = find_price_col(header)
    time_col = find_time_col(header)

    num_map = read_col_map_until_empty(client, main['sheetId'], num_col)
    addr_map = read_col_map_until_empty(client, main['sheetId'], addr_col) if addr_col is not None else {}
    price_map = read_col_map_until_empty(client, main['sheetId'], price_col) if price_col is not None else {}
    time_map = {}
    if alloc_mode == 'time' and time_col is not None:
        try:
            raw_t = read_raw_col_until_empty(client, main['sheetId'], time_col)
            for rr, cc in raw_t.items():
                dtv = raw_cell_to_datetime(cc)
                if dtv is not None:
                    time_map[rr] = dtv.strftime('%Y/%m/%d %H:%M:%S')
        except Exception:
            time_map = read_col_map_until_empty(client, main['sheetId'], time_col)
    order_map = read_col_map_until_empty(client, main['sheetId'], order_col) if order_col is not None else {}

    data_rows = sorted(set(order_map.keys()) | set(addr_map.keys()) | set(price_map.keys()) | set(time_map.keys()))
    if not data_rows:
        raise ValueError('总表当前为空（没有数据行）：请先在上方「上传 Excel，追加到总表」选择文件并点击「追加到总表」，再执行分表')

    code_re = re.compile(r'^(FY|HF|SH)(\d+)$', re.IGNORECASE)
    existing_max = {'FY': 0, 'HF': 0, 'SH': 0}
    blank_rows = []
    existing_coded = 0
    no_addr_rows = 0
    for r in data_rows:
        val = str(num_map.get(r, '') or '').strip()
        if val == '':
            blank_rows.append(r)
            if not str(addr_map.get(r, '') or '').strip():
                no_addr_rows += 1
            continue
        m = code_re.match(val)
        if m:
            g = m.group(1).upper()
            try:
                existing_max[g] = max(existing_max[g], int(m.group(2)))
            except ValueError:
                pass
            existing_coded += 1
    total_all = len(data_rows)
    total = len(blank_rows)
    if total == 0:
        msg = f'所有数据行均已有编号（共 {total_all} 行），已有编号保持不变'
        log_line(msg)
        return {'ok': True, 'total': 0, 'counts': {'FY': 0, 'HF': 0, 'SH': 0}, 'mode': mode,
                'num_col': num_col, 'num_col_letter': col_letter(num_col),
                'no_addr_rows': 0, 'existing_coded': existing_coded,
                'samples': {}, 'preview': [], 'message': msg}

    if alloc_mode == 'time':
        mini_rows = {r: {time_col: time_map.get(r, '')} for r in blank_rows} if time_col is not None else {}
    elif alloc_mode == 'price':
        mini_rows = {r: {price_col: price_map.get(r, '')} for r in blank_rows} if price_col is not None else {}
    else:
        mini_rows = {}
    sorted_blank = sort_rows_by_alloc_mode(blank_rows, mini_rows, alloc_mode, price_col, time_col)
    seq, counts = assign_groups_by_price(total, ratio)
    pad = max(int(cfg.get('number_pad', 4) or 4), 4)
    for g in ('FY', 'HF', 'SH'):
        if existing_max[g] + counts[g] > 0:
            pad = max(pad, len(str(existing_max[g] + counts[g])))
    seq_no = dict(existing_max)
    ops = []
    preview = []
    samples = {}
    for idx, r in enumerate(sorted_blank):
        g = seq[idx]
        seq_no[g] += 1
        code = f'{g}{seq_no[g]:0{pad}d}'
        if g not in samples:
            samples[g] = code
        if len(preview) < 12:
            preview.append({'row': r + 1, 'code': code})
        ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                    'colFrom': num_col, 'colTo': num_col, 'formula': cell_formula(code)})
    if ops:
        write_ops(client, main['sheetId'], ops)
    col_letter_str = col_letter(num_col)
    if alloc_mode == 'time':
        rule_note = ('按【下单时间】从最近到最远分配（HF→FY→SH）'
                     if time_col is not None else '未找到【下单时间】列，按原行顺序分配（HF→FY→SH）')
    elif alloc_mode == 'order':
        rule_note = '按序号（原行顺序）分配（HF→FY→SH）'
    else:
        rule_note = ('按【单价/金额】从高到低分配（HF→FY→SH）'
                     if price_col is not None else '未找到【单价/金额】列，按原行顺序分配（HF→FY→SH）')
    msg = (f'本次为 {total} 行新增编号（已有编号 {existing_coded} 行保持不变；'
           f'HF {counts["HF"]} / FY {counts["FY"]} / SH {counts["SH"]}，{rule_note}）；执行分表时再按最终城市名单分配员工姓名')
    log_line(msg)
    return {'ok': True, 'total': total, 'counts': counts, 'mode': mode,
            'num_col': num_col, 'num_col_letter': col_letter_str,
            'no_addr_rows': no_addr_rows, 'existing_coded': existing_coded,
            'order_by_price': price_col is not None,
            'samples': samples, 'preview': preview, 'message': msg}


def split_match_group(addr, rules):
    """返回 (group 或 None, 是否命中多个分组)"""
    if not addr:
        return None, False
    low = str(addr).lower()
    matched = []
    for g in ('FY', 'HF', 'SH'):
        kws = rules.get(g) or []
        best_len = 0
        for kw in kws:
            kw = str(kw).strip()
            if kw and kw.lower() in low:
                best_len = max(best_len, len(kw))
        if best_len > 0:
            matched.append((best_len, g))
    if not matched:
        return None, False
    matched.sort(key=lambda x: (-x[0], ('FY', 'HF', 'SH').index(x[1])))
    return matched[0][1], len(matched) > 1


def row_key(row, order_col, exclude_cols):
    order_no = ''
    if order_col is not None:
        order_no = str(row.get(order_col, '') or '').strip()
    if order_no:
        return ('order', order_no)
    return ('row', tuple(sorted(
        (c, str(v).strip()) for c, v in row.items()
        if c not in exclude_cols and str(v).strip()
    )))


def read_sub_sheet_state(client, name, sheets):
    """读取子表已有名单的键与空白地址行（只读，不改动内容）。
    使用分块读到空即停，避免被子表被格式化撑大的 rowTo（如 1048575）拖慢。"""
    meta = meta_by_name(sheets, name)
    st = {'exists': bool(meta), 'sheet_id': meta.get('sheetId') if meta else None,
          'has_header': False, 'last_row': 0, 'keys': set(), 'names': [],
          'addr_col': None, 'addr_blank_rows': []}
    if not meta or meta.get('isEmpty'):
        return st
    header_sub = read_header(client, meta)
    st['has_header'] = any(str(v).strip() for v in header_sub.values())
    order_c = None
    addr_c = None
    name_c = None
    num_c = None
    for c in sorted(header_sub):
        nh = norm_text(header_sub[c])
        if order_c is None and nh == '订单编号':
            order_c = c
        if name_c is None and nh == norm_text('姓名'):
            name_c = c
        if addr_c is None and '地址' in nh:
            addr_c = c
        if num_c is None and nh == '编号':
            num_c = c
    st['addr_col'] = addr_c
    ex_cols = {x for x in (addr_c, num_c, name_c) if x is not None}
    if order_c is not None:
        cols = [c for c in (order_c, addr_c) if c is not None]
        block = read_block_until_empty(client, meta['sheetId'], min(cols), max(cols))
        rows_seen = set()
        for (r, c), _v in block.items():
            if c == order_c or (addr_c is not None and c == addr_c):
                rows_seen.add(r)
        for r in sorted(rows_seen):
            row = {}
            if (r, order_c) in block:
                row[order_c] = block[(r, order_c)]
            if addr_c is not None and (r, addr_c) in block:
                row[addr_c] = block[(r, addr_c)]
            st['keys'].add(row_key(row, order_c, ex_cols))
        st['last_row'] = max(rows_seen) if rows_seen else 0
        if addr_c is not None:
            st['addr_blank_rows'] = [r for r in sorted(rows_seen) if (r, addr_c) not in block]
    else:
        cells, r_end, c_end = read_sheet_grid(client, meta)
        rows = to_grid_rows(cells)
        rows.pop(0, None)
        rows = {r: row for r, row in rows.items() if any(str(v).strip() for v in row.values())}
        for r in sorted(rows):
            st['keys'].add(row_key(rows[r], None, ex_cols))
            if name_c is not None:
                nm = str(rows[r].get(name_c, '')).strip()
                if nm:
                    st['names'].append(nm)
            if addr_c is not None and not str(rows[r].get(addr_c, '')).strip():
                st['addr_blank_rows'].append(r)
        st['last_row'] = max(rows) if rows else 0
    return st


def op_split(client, cfg, rules, dry_run=False, unaddressed_mode=None, staff=None):
    """按地址分表（增量追加版）：
    - 只把尚未出现在 FY/HF/SH 中的新名单追加到对应子表；
    - 子表已有名单原样保留（不覆盖、不清空、不改已有编号/姓名/地址）；
    - 只对空白地址补写城市地址，只给新名单写员工姓名。
    """
    unaddressed_mode = unaddressed_mode or cfg.get('unaddressed_mode') or 'number'
    if unaddressed_mode not in ('number', 'ratio', 'skip'):
        unaddressed_mode = 'number'
    staff = normalize_staff(staff if staff is not None else cfg.get('staff'))
    clean_rules = {}
    for g in ('FY', 'HF', 'SH'):
        vals = rules.get(g) if isinstance(rules, dict) else None
        if isinstance(vals, str):
            vals = re.split(r'[,，、\s]+', vals)
        if not isinstance(vals, (list, tuple)):
            vals = []
        clean = []
        for x in vals:
            s = str(x).strip()
            if s and s not in clean:
                clean.append(s)
        clean_rules[g] = clean
    if not any(clean_rules.values()):
        raise ValueError('请至少为一个分组填写地址匹配关键词')

    def group_label(g):
        for kw in (clean_rules.get(g) or []):
            s = str(kw).strip()
            if s and s.upper() != g and len(s) >= 2:
                return s
        return g

    group_labels = {g: group_label(g) for g in ('FY', 'HF', 'SH')}

    info = ensure_columns(client, cfg)
    header = info['header']
    addr_col = info['addr_col']
    num_col = info['num_col']
    name_col = info.get('name_col')
    main = info['main_meta']
    main_name = cfg.get('main_sheet', '总表')
    max_col = max(list(header.keys()) + [int(main.get('colTo', 0)), addr_col, num_col, name_col or 0])
    order_col = None
    for c in sorted(header):
        if norm_text(header[c]) == '订单编号':
            order_col = c
            break
    # 只读取匹配/分组必需的列（订单编号、地址、编号），不再整表读取 100+ 列
    order_map = read_col_map_until_empty(client, main['sheetId'], order_col) if order_col is not None else {}
    addr_map = read_col_map_until_empty(client, main['sheetId'], addr_col)
    num_map = read_col_map_until_empty(client, main['sheetId'], num_col)
    price_col = find_price_col(header)
    price_map = read_col_map_until_empty(client, main['sheetId'], price_col) if price_col is not None else {}
    alloc_mode = cfg.get('allocation_mode') if cfg.get('allocation_mode') in ('order', 'time', 'price') else 'price'
    time_col = find_time_col(header)
    time_map = read_col_map_until_empty(client, main['sheetId'], time_col) if (alloc_mode == 'time' and time_col is not None) else {}
    row_indices = sorted(set(order_map.keys()) | set(addr_map.keys()))
    rows = {}
    for r in row_indices:
        row = {}
        if order_col is not None and r in order_map:
            row[order_col] = order_map[r]
        if r in addr_map:
            row[addr_col] = addr_map[r]
        if r in num_map:
            row[num_col] = num_map[r]
        if price_col is not None and r in price_map:
            row[price_col] = price_map[r]
        if time_col is not None and r in time_map:
            row[time_col] = time_map[r]
        rows[r] = row
    r_end = max(row_indices) if row_indices else 0
    ex_main_cols = {x for x in (addr_col, num_col, name_col) if x is not None}

    groups = {'FY': [], 'HF': [], 'SH': []}
    row_keys = {}
    unmatched_samples = []
    blank_addr_rows = []
    by_address = 0
    conflicts = 0
    actual_unmatched = 0
    duplicates_skipped = 0
    total_rows = 0
    seen_keys = set()
    for r in sorted(rows):
        if r == 0:
            continue
        row = rows[r]
        if not any(v not in (None, '') for c, v in row.items() if c != num_col):
            continue
        total_rows += 1
        k = row_key(row, order_col, ex_main_cols)
        if k in seen_keys:
            duplicates_skipped += 1
            continue
        seen_keys.add(k)
        row_keys[r] = k
        addr = str(row.get(addr_col, '') or '').strip()
        if not addr:
            blank_addr_rows.append(r)
            continue
        g, multi = split_match_group(addr, clean_rules)
        if multi:
            conflicts += 1
        if g:
            groups[g].append(r)
            by_address += 1
        else:
            actual_unmatched += 1
            if len(unmatched_samples) < 12:
                unmatched_samples.append({'row': r + 1, 'address': addr})

    no_addr = len(blank_addr_rows)
    by_number = 0
    by_ratio = 0
    if unaddressed_mode in ('number', 'ratio') and blank_addr_rows:
        pending_ratio = []
        for r in blank_addr_rows:
            code = str(rows[r].get(num_col, '') or '').strip().upper()
            if unaddressed_mode == 'number':
                pg = None
                for g in ('FY', 'HF', 'SH'):
                    if code.startswith(g):
                        pg = g
                        break
                if pg:
                    groups[pg].append(r)
                    by_number += 1
                    continue
            pending_ratio.append(r)
        if pending_ratio:
            ratio_cfg = cfg.get('ratio') or {'FY': 1, 'HF': 1, 'SH': 1}
            try:
                seq_blank, _ = assign_groups_by_price(len(pending_ratio), ratio_cfg)
            except ValueError:
                seq_blank = ['FY'] * len(pending_ratio)
            pending_sorted = sort_rows_by_alloc_mode(pending_ratio, rows, alloc_mode, price_col, time_col)
            for r, g in zip(pending_sorted, seq_blank):
                groups[g].append(r)
            by_ratio = len(pending_ratio)

    # 读取 FY/HF/SH 已有名单（只读）
    sheets = get_sheets(client)
    sub_names = cfg.get('sub_sheets') or ['FY', 'HF', 'SH']
    existing_states = {}
    existing_key_group = {}
    existing_all_keys = set()
    for name in sub_names:
        st = read_sub_sheet_state(client, name, sheets)
        existing_states[name] = st
        for k in st['keys']:
            existing_all_keys.add(k)
            if k not in existing_key_group:
                existing_key_group[k] = name

    # 过滤掉已在子表中的名单 → 只保留本次新增
    existing_skipped = 0
    for g in ('FY', 'HF', 'SH'):
        filtered = []
        for r in sorted(groups[g]):
            if row_keys.get(r) in existing_all_keys:
                existing_skipped += 1
            else:
                filtered.append(r)
        groups[g] = filtered

    # 地址补写（只写空白单元格）
    address_ops = []
    filled_new_rows = 0
    backfilled_existing = 0
    for r, k in row_keys.items():
        row = rows.get(r, {})
        if str(row.get(addr_col, '') or '').strip():
            continue
        if k in existing_key_group:
            label = group_labels.get(existing_key_group[k], existing_key_group[k])
            row[addr_col] = label
            rows[r] = row
            backfilled_existing += 1
            address_ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                                'colFrom': addr_col, 'colTo': addr_col, 'formula': cell_formula(label)})
    for g in ('FY', 'HF', 'SH'):
        label = group_labels[g]
        for r in groups[g]:
            row = rows.get(r, {})
            if not str(row.get(addr_col, '') or '').strip():
                row[addr_col] = label
                rows[r] = row
                filled_new_rows += 1
                address_ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                                    'colFrom': addr_col, 'colTo': addr_col, 'formula': cell_formula(label)})

    # 新名单员工分配：每批新名单在本组所有员工中轮流平均分配（人数差不超过 1）
    # 若启用「休息时间不下发名单」：按今天的班次 + 对应班次的休息时间段判断，休息中/今日休息的员工跳过
    rest_skipped = []
    available_by_group = {}
    now_dt = datetime.now()
    now_t = now_dt.time()
    today_str = now_dt.strftime('%Y-%m-%d')
    if bool(cfg.get('rest_no_dispatch', True)):
        try:
            today_shifts = load_employee_shifts_for_date(client, cfg, today_str)
        except Exception:
            today_shifts = {}
        shift_rests = get_shift_rests_cfg(cfg)
        for g in ('FY', 'HF', 'SH'):
            city = STAFF_KEY_CITY.get(g, g)
            city_shifts = today_shifts.get(city, {})
            avail = []
            for n in staff[g]:
                sh = str(city_shifts.get(n, '') or '').strip()
                skip = False
                if sh == '休息':
                    skip = True
                elif sh in ('早班', '白班', '晚班'):
                    if is_in_rest_ranges(now_t, shift_rests.get(sh) or []):
                        skip = True
                if skip:
                    rest_skipped.append(f'{city}-{n}' + (f'（{sh}）' if sh else ''))
                else:
                    avail.append(n)
            available_by_group[g] = avail
    else:
        for g in ('FY', 'HF', 'SH'):
            available_by_group[g] = list(staff[g])

    staff_map = {}
    staff_counts = {'FY': {}, 'HF': {}, 'SH': {}}
    for g in ('FY', 'HF', 'SH'):
        names = staff[g]
        new_counts = {n: 0 for n in names}
        avail = available_by_group.get(g) or []
        if avail:
            for j, r in enumerate(groups[g]):
                nm = avail[j % len(avail)]
                staff_map[r] = nm
                new_counts[nm] += 1
        staff_counts[g] = new_counts
    staff_text = '；'.join(
        f'{g}: ' + '、'.join(f'{n} {c} 行' for n, c in staff_counts[g].items() if c > 0)
        for g in ('FY', 'HF', 'SH') if staff_counts[g] and any(staff_counts[g].values())
    )
    matched_total = sum(len(v) for v in groups.values())
    new_counts_total = {g: len(groups[g]) for g in ('FY', 'HF', 'SH')}

    stats = {
        'total': total_rows,
        'unique_total': total_rows - duplicates_skipped,
        'duplicates_skipped': duplicates_skipped,
        'FY': new_counts_total['FY'],
        'HF': new_counts_total['HF'],
        'SH': new_counts_total['SH'],
        'matched': matched_total,
        'existing_skipped': existing_skipped,
        'by_address': by_address,
        'by_number': by_number,
        'by_ratio': by_ratio,
        'unaddressed_mode': unaddressed_mode,
        'no_addr': no_addr,
        'addr_filled_rows': filled_new_rows,
        'backfilled_existing': backfilled_existing,
        'group_labels': group_labels,
        'unmatched': actual_unmatched,
        'conflicts': conflicts,
        'unmatched_samples': unmatched_samples,
        'staff_counts': staff_counts,
        'rest_skipped': rest_skipped,
        'addr_header': header.get(addr_col) or cfg.get('addr_header') or '地址',
        'addr_col_letter': col_letter(addr_col),
    }
    detail = (f'地址匹配 {by_address} 行' +
              (f'，无地址按编号前缀 {by_number} 行' if by_number else '') +
              (f'，无地址按比例 {by_ratio} 行' if by_ratio else '') +
              (f'，无地址未分配 {no_addr - by_number - by_ratio} 行' if no_addr - by_number - by_ratio > 0 else ''))
    addr_parts = []
    if filled_new_rows:
        addr_parts.append(f'为 {filled_new_rows} 行新增名单补写城市地址')
    if backfilled_existing:
        addr_parts.append(f'为 {backfilled_existing} 行已有空白地址补写')
    addr_note = (f'，{"、".join(addr_parts)}（' +
                 '、'.join(f'{g}→{group_labels[g]}' for g in ('FY', 'HF', 'SH')) + '）') if addr_parts else ''
    dedupe_note = f'，重复项已跳过 {duplicates_skipped} 行' if duplicates_skipped else ''
    if dry_run:
        return {'ok': True, 'dry_run': True, 'stats': stats, 'staff_counts': staff_counts,
                'message': f'预演：总表共 {total_rows} 行{dedupe_note}，已有名单 {existing_skipped} 行保留不动；'
                           f'本次新增可分配 FY {new_counts_total["FY"]} / HF {new_counts_total["HF"]} / SH {new_counts_total["SH"]}'
                           f'（{detail}），地址未匹配 {actual_unmatched} 行（预演不写入表格）'}
    if matched_total == 0:
        if existing_skipped > 0:
            msg = f'没有新增名单需要分配：总表共 {total_rows} 行，已有名单 {existing_skipped} 行保持不变（未覆盖）'
            log_line(msg)
            return {'ok': True, 'stats': stats, 'written': {n: 0 for n in sub_names},
                    'staff_counts': staff_counts, 'existing_skipped': existing_skipped, 'message': msg}
        extra = '（总表中没有地址数据，且没有可用的编号前缀；请先填写编号或上传带地址的 Excel）'
        raise ValueError(f'没有可分配的行{extra}，未修改子表')

    # 仅读取本次新增行所在行段的全部列（通常只有几十行，避免整表读取）
    new_rows_all = sorted({r for g in ('FY', 'HF', 'SH') for r in groups[g]})
    if new_rows_all:
        full_cells = read_rows_full(client, main['sheetId'], new_rows_all, max_col)
        for (r, c), v in full_cells.items():
            if r in rows:
                rows[r][c] = v

    # 总表：只写入新增行的姓名 + 空白地址补写（不清空、不覆盖已有内容）
    main_ops = list(address_ops)
    if name_col is not None:
        for r, nm in staff_map.items():
            rows.setdefault(r, {})[name_col] = nm
            main_ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                             'colFrom': name_col, 'colTo': name_col, 'formula': cell_formula(nm)})
    if main_ops:
        write_ops(client, main['sheetId'], main_ops)

    header_cells = {c: v for c, v in header.items() if str(v).strip()}
    if name_col is not None and name_col not in header_cells:
        header_cells[name_col] = cfg.get('name_header') or '姓名'

    written = {}
    for name in sub_names:
        sheets = get_sheets(client)
        sub_meta = meta_by_name(sheets, name)
        st = existing_states.get(name) or {'exists': False, 'has_header': False, 'last_row': 0,
                                           'addr_col': None, 'addr_blank_rows': []}
        if not sub_meta:
            client.core('http.et.addSheet', {'end': True, 'type': 'xlWorksheet',
                                             'defColWidth': 1335, 'count': 1, 'name': name})
            sheets = get_sheets(client)
            sub_meta = meta_by_name(sheets, name)
            st = {'exists': False, 'has_header': False, 'last_row': 0, 'addr_col': None, 'addr_blank_rows': []}
        ops = []
        # 已有行中的空白地址补写（只写空白单元格，不改已有名单）
        if st.get('exists') and st.get('addr_col') is not None and st.get('addr_blank_rows'):
            label = group_labels.get(name, name)
            for rr in st['addr_blank_rows']:
                ops.append({'opType': 'formula', 'rowFrom': rr, 'rowTo': rr,
                            'colFrom': st['addr_col'], 'colTo': st['addr_col'], 'formula': cell_formula(label)})
        new_rows = groups.get(name, [])
        if not st.get('exists') or not st.get('has_header'):
            for c in sorted(header_cells):
                f = cell_formula(header_cells[c])
                if f is not None:
                    ops.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0,
                                'colFrom': c, 'colTo': c, 'formula': f})
            next_row = 1
        else:
            next_row = int(st.get('last_row', 0)) + 1
        for idx, src_r in enumerate(new_rows):
            out_row = next_row + idx
            row = rows[src_r]
            for c in sorted(row):
                if c > max_col:
                    continue
                f = cell_formula(row[c])
                if f is None:
                    continue
                ops.append({'opType': 'formula', 'rowFrom': out_row, 'rowTo': out_row,
                            'colFrom': c, 'colTo': c, 'formula': f})
        if ops and sub_meta:
            write_ops(client, sub_meta['sheetId'], ops)
        written[name] = len(new_rows)

    rest_note = ''
    if rest_skipped:
        rest_note = f'；休息时间跳过员工（不下发名单）：{"、".join(rest_skipped)}'
    msg = (f'分表完成（只追加新名单，不覆盖已有名单）：本次新增 FY {written.get("FY", 0)} 行 / HF {written.get("HF", 0)} 行 / '
           f'SH {written.get("SH", 0)} 行（{detail}{dedupe_note}{addr_note}）；已有名单 {existing_skipped} 行保留不动；地址未匹配 {actual_unmatched} 行{rest_note}')
    log_line(msg + (f'；员工分配：{staff_text}' if staff_text else ''))
    return {'ok': True, 'stats': stats, 'written': written, 'staff_counts': staff_counts,
            'existing_skipped': existing_skipped, 'message': msg}


TAG_FIELD_SPECS = [
    ('一呼', 1),
    ('一呼外呼状态', 1),
    ('备注', 1),
    ('二呼', 1),
    ('二呼外呼状态', 1),
    ('备注', 2),
    ('是否坐席预约', 1),
    ('是否加微', 1),
    ('加微是否通过', 1),
    ('手机号码', 1),
]
TAG_ALIASES = {
    '是否坐席预约': ['是否人工预约'],
    '是否人工预约': ['是否坐席预约'],
}


def _match_tag_col(header, name, occurrence=1):
    for candidate in [name] + TAG_ALIASES.get(name, []):
        target = norm_text(candidate)
        cols = [c for c in sorted(header) if norm_text(header[c]) == target]
        if len(cols) >= occurrence:
            return cols[occurrence - 1]
    return None


def read_col_map_until_empty(client, sheet_id, col, step=5000, max_row_limit=200000):
    """按块读取单列，遇到空块即停止（避免按被格式化撑大的 rowTo 读上百万行）。"""
    out = {}
    start = 1
    while start <= max_row_limit:
        end = min(start + step - 1, max_row_limit)
        cells = read_range_cells(client, sheet_id, start, end, col, col)
        if not cells:
            break
        for (r, _c), v in cells.items():
            if v not in (None, ''):
                out[r] = v
        start = end + 1
    return out


def read_block_until_empty(client, sheet_id, c1, c2, step=2000, max_row_limit=200000):
    """按块读取连续若干列，遇到空块即停止。"""
    out = {}
    start = 1
    while start <= max_row_limit:
        end = min(start + step - 1, max_row_limit)
        cells = read_range_cells(client, sheet_id, start, end, c1, c2)
        if not cells:
            break
        out.update(cells)
        start = end + 1
    return out


def read_rows_full(client, sheet_id, row_list, max_col, chunk=200):
    """只读取指定行（按连续区间分段）的全部列，用于新增行写入子表。"""
    out = {}
    rs = sorted(set(row_list))
    if not rs:
        return out
    segments = []
    start = prev = rs[0]
    for r in rs[1:]:
        if r == prev + 1:
            prev = r
        else:
            segments.append((start, prev))
            start = prev = r
    segments.append((start, prev))
    for a, b in segments:
        cur = a
        while cur <= b:
            end = min(cur + chunk - 1, b)
            out.update(read_range_cells(client, sheet_id, cur, end, 0, max_col))
            cur = end + 1
    return out


NORM_DT_RE = re.compile(
    r'^\s*(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?\s*(?:[T\s]+)?'
    r'(\d{1,2})\s*[:：]\s*(\d{1,2})\s*(?:[:：]\s*(\d{1,2}))?(?:\.\d+)?\s*$'
)
NORM_DATE_RE = re.compile(
    r'^\s*(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?\s*$'
)
NORM_DT_SEARCH_RE = re.compile(
    r'(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?\s*(?:[T\s]+)?'
    r'(\d{1,2})\s*[:：]\s*(\d{1,2})(?:\s*[:：]\s*(\d{1,2}))?(?:\.\d+)?'
)
NORM_DATE_SEARCH_RE = re.compile(
    r'(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?'
)


def normalize_datetime_text(v):
    """把各种日期时间写法统一成 'YYYY/MM/DD HH:MM:SS'；无法识别为日期的内容返回 None（保持原样）。"""
    s = str(v if v is not None else '').strip().lstrip("'").strip()
    if not s:
        return None
    m = NORM_DT_RE.match(s)
    if m:
        y, mo, d, h, mi, se = m.groups()
        se = se or '0'
    else:
        m = NORM_DATE_RE.match(s)
        if m:
            y, mo, d = m.groups()
            h = mi = se = '0'
        else:
            # 容忍日期时间前后有多余字符（如 '2026-12-23 13:06:41w'、'2026/12/19 15:25:14 已呼'）
            m = NORM_DT_SEARCH_RE.search(s)
            if m:
                y, mo, d, h, mi, se = m.groups()
                se = se or '0'
            else:
                m = NORM_DATE_SEARCH_RE.search(s)
                if not m:
                    return None
                y, mo, d = m.groups()
                h = mi = se = '0'
    try:
        yi, moi, di, hi, mii, sei = int(y), int(mo), int(d), int(h), int(mi), int(se)
    except ValueError:
        return None
    if not (1900 <= yi <= 2100 and 1 <= moi <= 12 and 1 <= di <= 31
            and 0 <= hi <= 23 and 0 <= mii <= 59 and 0 <= sei <= 59):
        return None
    try:
        datetime(yi, moi, di, hi, mii, sei)
    except ValueError:
        return None
    return f'{yi:04d}/{moi:02d}/{di:02d} {hi:02d}:{mii:02d}:{sei:02d}'


TARGET_DATE_NUMFMT = 'yyyy/mm/dd hh:mm:ss'


def read_raw_col_until_empty(client, sheet_id, col, step=5000, max_row_limit=200000):
    """分块读取单列原始 cell 数据（含 understandableType / numFormat / cellText），遇空块停止。"""
    out = {}
    start = 1
    while start <= max_row_limit:
        end = min(start + step - 1, max_row_limit)
        d = client.core('http.et.getRangeData', {
            'sheetId': sheet_id,
            'range': {'rowFrom': start, 'rowTo': end, 'colFrom': col, 'colTo': col},
        })
        rd = (d.get('detail') or {}).get('rangeData') or []
        if not rd:
            break
        for cell in rd:
            r = cell.get('rowFrom')
            if r is not None and start <= r <= end:
                out[r] = cell
        start = end + 1
    return out


def excel_serial_to_datetime(serial):
    try:
        f = float(serial)
    except (TypeError, ValueError):
        return None
    if f < 1 or f > 2958465:
        return None
    try:
        dt = datetime(1899, 12, 30) + timedelta(days=f)
        if dt.microsecond >= 500000:
            dt += timedelta(seconds=1)
        return dt.replace(microsecond=0)
    except Exception:
        return None


def format_dt_slash(dt):
    return f'{dt.year:04d}/{dt.month:02d}/{dt.day:02d} {dt.hour:02d}:{dt.minute:02d}:{dt.second:02d}'


def op_normalize_dates(client, cfg):
    """日期格式标准化：把 总表 + HF/FY/SH 的 下单时间、一呼、二呼
    转换为真正的日期时间值（可按年月日筛选），显示格式 yyyy/mm/dd hh:mm:ss（如 2026/12/19 15:25:14）。
    """
    sheets = get_sheets(client)
    main_name = cfg.get('main_sheet', '总表')
    sub_names = [n for n in (cfg.get('sub_sheets') or ['FY', 'HF', 'SH']) if n != main_name]
    names = [main_name] + sub_names
    fields = ('下单时间', '一呼', '二呼')
    stats = {}
    total_changed = 0
    total_formatted = 0
    total_canonical = 0
    total_skipped = 0

    for name in names:
        meta = meta_by_name(sheets, name)
        if not meta or meta.get('isEmpty'):
            stats[name] = {}
            continue
        hdr = read_header(client, meta)
        col_for = {}
        for c in sorted(hdr):
            h = norm_text(hdr[c])
            if h in fields and h not in col_for:
                col_for[h] = c
        sheet_stat = {}
        format_ops = []
        value_ops = []
        for f in fields:
            col = col_for.get(f)
            if col is None:
                sheet_stat[f] = {'changed': 0, 'formatted': 0, 'canonical': 0, 'skipped': 0, 'missing': True}
                continue
            raw = read_raw_col_until_empty(client, meta['sheetId'], col)
            ch = fo = ca = sk = 0
            for r, cell in raw.items():
                ut = cell.get('understandableType') or {}
                typ = ut.get('type')
                val = ut.get('value')
                if val is None:
                    val = cell.get('cellText') or ''
                numfmt = str(cell.get('numFormat') or '').strip()
                orig = str(cell.get('originalCellValue') or '').strip()
                cell_text = str(cell.get('cellText') or '').strip()

                is_dt_cell = (typ == 'datetime')
                if not is_dt_cell and re.fullmatch(r'\d+(?:\.\d+)?', orig) and re.search(r'[yd]', numfmt, re.IGNORECASE):
                    is_dt_cell = True

                if is_dt_cell:
                    dt = excel_serial_to_datetime(orig)
                    if dt is None:
                        # 尝试从文本解析
                        norm = normalize_datetime_text(cell_text or str(val))
                        if norm is None:
                            sk += 1
                            continue
                    else:
                        norm = format_dt_slash(dt)
                    if numfmt.lower() == TARGET_DATE_NUMFMT and cell_text == norm:
                        ca += 1
                    else:
                        fo += 1
                    continue

                src_text = str(val).strip() if val is not None else cell_text
                norm = normalize_datetime_text(src_text)
                if norm is None:
                    sk += 1
                    continue
                # 文本日期 → 先设日期格式（列级 format ops，先执行）再写入原始日期字符串，WPS 会转成真实日期值
                value_ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                                  'colFrom': col, 'colTo': col, 'formula': norm})
                ch += 1
            sheet_stat[f] = {'changed': ch, 'formatted': fo, 'canonical': ca, 'skipped': sk}
            total_changed += ch
            total_formatted += fo
            total_canonical += ca
            total_skipped += sk
            if raw and (ch or fo or ca):
                maxr = max(raw.keys())
                format_ops.append({'opType': 'format', 'rowFrom': 1, 'rowTo': maxr,
                                   'colFrom': col, 'colTo': col, 'xf': {'numfmt': TARGET_DATE_NUMFMT}})
        # 必须先设置日期显示格式，再写入日期字符串，否则文本格式单元格不会转成日期值
        if format_ops:
            write_ops(client, meta['sheetId'], format_ops)
        if value_ops:
            write_ops(client, meta['sheetId'], value_ops)
        stats[name] = sheet_stat

    per = '；'.join(
        f'{n} 转换 {sum(x.get("changed", 0) for x in st.values())} 个/调格式 {sum(x.get("formatted", 0) for x in st.values())} 个'
        for n, st in stats.items() if st
    )
    msg = (f'日期格式标准化完成：文本日期已转换为真实日期值 {total_changed} 个，'
           f'已有日期值调整显示格式 {total_formatted} 个，原本已是标准日期 {total_canonical} 个，'
           f'非日期内容保持不变 {total_skipped} 个；显示格式统一为 yyyy/mm/dd hh:mm:ss（如 2026/12/19 15:25:14，可按年月日筛选）')
    if per:
        msg += f'；{per}'
    log_line(msg)
    return {'ok': True, 'changed': total_changed, 'formatted': total_formatted,
            'canonical': total_canonical, 'skipped': total_skipped,
            'details': stats, 'message': msg}


RESPONSE_LIMIT = timedelta(minutes=90)


def raw_cell_to_datetime(cell):
    """从 getRangeData 原始 cell 提取 datetime（兼容真实日期值、文本日期）。"""
    ut = cell.get('understandableType') or {}
    typ = ut.get('type')
    val = ut.get('value')
    if val is None:
        val = cell.get('cellText') or ''
    numfmt = str(cell.get('numFormat') or '').strip()
    orig = str(cell.get('originalCellValue') or '').strip()
    cell_text = str(cell.get('cellText') or '').strip()
    is_dt = (typ == 'datetime')
    if not is_dt and re.fullmatch(r'\d+(?:\.\d+)?', orig) and re.search(r'[yd]', numfmt, re.IGNORECASE):
        is_dt = True
    if is_dt:
        dt = excel_serial_to_datetime(orig)
        if dt is not None:
            return dt
    src = str(val).strip() if val is not None else cell_text
    norm = normalize_datetime_text(src)
    if norm is None:
        norm = normalize_datetime_text(cell_text)
    if norm is None:
        return None
    try:
        return datetime.strptime(norm, '%Y/%m/%d %H:%M:%S')
    except ValueError:
        return None


SCHEDULE_CITIES = ['合肥', '阜阳', '上海']
SCHEDULE_SHIFTS = ['白班', '早班', '晚班', '休息']
CITY_STAFF_KEYS = {'合肥': 'HF', '阜阳': 'FY', '上海': 'SH'}
STAFF_KEY_CITY = {v: k for k, v in CITY_STAFF_KEYS.items()}  # HF->合肥, FY->阜阳, SH->上海


def parse_date_label(v):
    s = str(v if v is not None else '').strip().lstrip("'").strip()
    if not s:
        return None
    norm = normalize_datetime_text(s)
    if norm:
        return norm[:10].replace('/', '-')
    m = re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$', s)
    if m:
        return f'{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}'
    return None


def normalize_shift_value(v):
    s = str(v if v is not None else '').strip()
    if not s or s == '-':
        return ''
    if s in SCHEDULE_SHIFTS:
        return s
    if '休' in s:
        return '休息'
    if s.upper() == 'AA' or '白' in s:
        return '白班'
    if '早' in s:
        return '早班'
    if '晚' in s:
        return '晚班'
    return ''


def parse_hm_minutes(v):
    m = re.match(r'^(\d{1,2}):(\d{2})$', str(v or '').strip())
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    if 0 <= h <= 23 and 0 <= mi <= 59:
        return h * 60 + mi
    return None


def parse_rest_ranges(v):
    s = str(v if v is not None else '').strip()
    if not s or s == '-':
        return []
    out = []
    for part in re.split(r'[,，、;；\s]+', s):
        m = re.match(r'^(\d{1,2}:\d{2})\s*[-~—–至]\s*(\d{1,2}:\d{2})$', part.strip())
        if not m:
            continue
        a = parse_hm_minutes(m.group(1))
        b = parse_hm_minutes(m.group(2))
        if a is None or b is None or a >= b:
            continue
        item = {'start': f'{a // 60:02d}:{a % 60:02d}', 'end': f'{b // 60:02d}:{b % 60:02d}'}
        if item not in out:
            out.append(item)
    return out


def normalize_rest_ranges_input(rests):
    out = []
    for r in rests or []:
        if not isinstance(r, dict):
            raise ValueError('休息时间段格式错误')
        a = parse_hm_minutes(r.get('start'))
        b = parse_hm_minutes(r.get('end'))
        if a is None or b is None:
            raise ValueError('休息时间段格式错误，应为 HH:MM')
        if a >= b:
            raise ValueError('休息时间段的结束时间必须晚于开始时间')
        item = {'start': f'{a // 60:02d}:{a % 60:02d}', 'end': f'{b // 60:02d}:{b % 60:02d}'}
        if item not in out:
            out.append(item)
    return out


def normalize_shift_rests_input(data):
    out = {}
    for sh in ('早班', '白班', '晚班'):
        vals = data.get(sh) if isinstance(data, dict) else None
        out[sh] = normalize_rest_ranges_input(vals or [])
    return out


def get_shift_rests_cfg(cfg):
    raw = cfg.get('shift_rests') if isinstance(cfg.get('shift_rests'), dict) else None
    if raw is None:
        raw = {'早班': [], '白班': [], '晚班': []}
    try:
        return normalize_shift_rests_input(raw)
    except Exception:
        return {'早班': [], '白班': [], '晚班': []}


def format_rest_ranges(rests):
    parts = []
    for r in rests or []:
        if isinstance(r, dict):
            a = parse_hm_minutes(r.get('start'))
            b = parse_hm_minutes(r.get('end'))
            if a is not None and b is not None and a < b:
                item = f'{a // 60:02d}:{a % 60:02d}-{b // 60:02d}:{b % 60:02d}'
                if item not in parts:
                    parts.append(item)
    return '、'.join(parts)


def is_in_rest_ranges(now_t, rests):
    now_min = now_t.hour * 60 + now_t.minute
    for r in rests or []:
        a = parse_hm_minutes(r.get('start'))
        b = parse_hm_minutes(r.get('end'))
        if a is not None and b is not None and a <= now_min < b:
            return True
    return False


def load_employee_rests(client, cfg):
    """读取员工休息时间段：优先「排班表」，否则「出勤」；返回 {城市: {姓名: [{start,end}]}}。"""
    sheets = get_sheets(client)

    def scan(sheet_name, rest_keywords):
        meta = meta_by_name(sheets, sheet_name)
        if not meta or meta.get('isEmpty'):
            return {}
        hdr = read_header(client, meta)
        rest_c = None
        max_col = max(hdr.keys()) if hdr else 2
        for c in sorted(hdr):
            h = norm_text(hdr[c])
            if rest_c is None and any(k in h for k in rest_keywords):
                rest_c = c
        if rest_c is None:
            return {}
        cells = read_block_until_empty(client, meta['sheetId'], 0, max_col, step=500)
        grid = to_grid_rows(cells)
        out = {}
        current_city = '合肥'
        for r in sorted(grid):
            if r < 1:
                continue
            row = grid[r]
            if sheet_name == '出勤':
                city_raw = str(row.get(0, '')).strip()
                if city_raw in SCHEDULE_CITIES:
                    current_city = city_raw
                city = current_city
            else:
                city = str(row.get(0, '')).strip()
                if city not in SCHEDULE_CITIES:
                    city = current_city
                else:
                    current_city = city
            name = str(row.get(1, '')).strip()
            if not name or name == '汇总':
                continue
            rests = parse_rest_ranges(row.get(rest_c, ''))
            if rests:
                d = out.setdefault(city, {})
                cur = d.get(name) or []
                for x in rests:
                    if x not in cur:
                        cur.append(x)
                d[name] = cur
        return out

    data = scan('排班表', ['休息时间'])
    if not data:
        data = scan('出勤', ['休息段', '休息时间'])
    return data


def load_employee_shifts_for_date(client, cfg, target_date):
    """读取指定日期每位员工的班次：返回 {城市: {姓名: 班次}}。"""
    try:
        data = op_get_schedule_data(client, cfg, force_excel=False)
    except Exception:
        return {}
    out = {}
    for row in data.get('rows', []):
        city = row.get('city')
        name = row.get('name')
        if city and name:
            out.setdefault(city, {})[name] = (row.get('shifts') or {}).get(target_date, '')
    return out


def op_get_schedule_data(client, cfg, force_excel=False):
    """读取网页版排班表：优先读「排班表」工作表；不存在/为空时从「出勤」初始化，并合并配置员工与休息时间段。
    force_excel=True 时强制从在线文档的「出勤」工作表（Excel 排班表）读取。"""
    sheets = get_sheets(client)
    if force_excel and not meta_by_name(sheets, '出勤'):
        raise ValueError('在线文档没有「出勤」工作表，无法读取 Excel 排班表')
    rows_out = []
    dates = []
    source = '排班表'
    meta = None if force_excel else meta_by_name(sheets, '排班表')
    if meta and not meta.get('isEmpty'):
        hdr = read_header(client, meta)
        date_cols = []
        rest_col = None
        max_col = max(hdr.keys()) if hdr else 1
        for c in sorted(hdr):
            h = norm_text(hdr[c])
            if rest_col is None and '休息时间' in h:
                rest_col = c
                continue
            if c < 2:
                continue
            d = parse_date_label(hdr[c])
            if d:
                date_cols.append((c, d))
        if date_cols:
            max_col = max([max_col] + [c for c, _ in date_cols])
            cells = read_block_until_empty(client, meta['sheetId'], 0, max_col, step=500)
            grid_rows = to_grid_rows(cells)
            for r in sorted(grid_rows):
                if r < 1:
                    continue
                row = grid_rows[r]
                name = str(row.get(1, '')).strip()
                if not name or name == '汇总':
                    continue
                city = str(row.get(0, '')).strip()
                if city not in SCHEDULE_CITIES:
                    city = '合肥'
                shifts_map = {}
                for c, d in date_cols:
                    shifts_map[d] = normalize_shift_value(row.get(c, ''))
                rests = parse_rest_ranges(row.get(rest_col, '')) if rest_col is not None else []
                rows_out.append({'city': city, 'name': name, 'shifts': shifts_map, 'rests': rests})
            dates = [d for _, d in date_cols]
            source = '排班表'

    if not rows_out:
        old = meta_by_name(sheets, '出勤')
        if old and not old.get('isEmpty'):
            hdr = read_header(client, old)
            date_cols = []
            rest_col = None
            max_col = max(hdr.keys()) if hdr else 1
            for c in sorted(hdr):
                h = norm_text(hdr[c])
                if rest_col is None and ('休息段' in h or '休息时间' in h):
                    rest_col = c
                    continue
                if c < 2:
                    continue
                d = parse_date_label(hdr[c])
                if d:
                    date_cols.append((c, d))
            if date_cols:
                max_col = max([max_col] + [c for c, _ in date_cols])
                cells = read_block_until_empty(client, old['sheetId'], 0, max_col, step=500)
                grid_rows = to_grid_rows(cells)
                current_city = '合肥'
                by_name = {}
                for r in sorted(grid_rows):
                    if r < 1:
                        continue
                    row = grid_rows[r]
                    city_raw = str(row.get(0, '')).strip()
                    if city_raw in SCHEDULE_CITIES:
                        current_city = city_raw
                    name = str(row.get(1, '')).strip()
                    if not name or name == '汇总':
                        continue
                    key = (current_city, name)
                    rec = by_name.get(key)
                    if rec is None:
                        rec = {'city': current_city, 'name': name, 'shifts': {}, 'rests': []}
                        by_name[key] = rec
                    for c, d in date_cols:
                        val = normalize_shift_value(row.get(c, ''))
                        if val or d not in rec['shifts']:
                            rec['shifts'][d] = val
                    if rest_col is not None:
                        for x in parse_rest_ranges(row.get(rest_col, '')):
                            if x not in rec['rests']:
                                rec['rests'].append(x)
                rows_out = list(by_name.values())
                dates = [d for _, d in date_cols]
                source = '出勤（Excel排班表）' if force_excel else '出勤（初始化）'

    dates = sorted(set(dates))
    if not dates:
        today = date.today()
        dates = [(today + timedelta(days=i)).strftime('%Y-%m-%d') for i in range(14)]

    existing = {(r['city'], r['name']) for r in rows_out}
    staff = cfg.get('staff') or {}
    for city in SCHEDULE_CITIES:
        key = CITY_STAFF_KEYS[city]
        for name in staff.get(key) or []:
            nm = str(name).strip()
            if nm and (city, nm) not in existing:
                rows_out.append({'city': city, 'name': nm, 'shifts': {d: '' for d in dates}, 'rests': []})
                existing.add((city, nm))
    for r in rows_out:
        r['shifts'] = {d: normalize_shift_value(r['shifts'].get(d, '')) for d in dates}
        r['rests'] = r.get('rests') or []
    city_order = {c: i for i, c in enumerate(SCHEDULE_CITIES)}
    rows_out.sort(key=lambda r: city_order.get(r['city'], 9))
    return {
        'ok': True, 'source': source, 'doc_name': cfg.get('doc_name', ''),
        'doc_url': cfg.get('doc_url', ''), 'cities': SCHEDULE_CITIES,
        'shifts': SCHEDULE_SHIFTS, 'dates': dates, 'rows': rows_out,
        'rest_no_dispatch': bool(cfg.get('rest_no_dispatch', True)),
        'shift_rests': get_shift_rests_cfg(cfg),
    }


def op_save_schedule(client, cfg, payload):
    """保存网页版排班表（含每位员工休息时间段）到在线文档的「排班表」工作表。"""
    raw_dates = payload.get('dates') or []
    dates = []
    seen = set()
    for d in raw_dates:
        ds = parse_date_label(d)
        if ds and ds not in seen:
            dates.append(ds)
            seen.add(ds)
    if not dates:
        raise ValueError('排班表至少需要保留一个日期列')
    dates.sort()
    valid_shifts = set(SCHEDULE_SHIFTS)
    rows_in = payload.get('rows') or []
    clean_rows = []
    seen_names = set()
    for item in rows_in:
        if not isinstance(item, dict):
            continue
        city = str(item.get('city') or '').strip()
        if city not in SCHEDULE_CITIES:
            continue
        name = str(item.get('name') or '').strip()
        if not name:
            raise ValueError('存在未填写姓名的员工行，请填写姓名或删除该行')
        if (city, name) in seen_names:
            raise ValueError(f'{city} 存在重名员工：{name}')
        seen_names.add((city, name))
        shifts_in = item.get('shifts') or {}
        shifts_map = {}
        for d in dates:
            v = str(shifts_in.get(d, '') or '').strip()
            if v and v not in valid_shifts:
                raise ValueError(f'存在无效班次：{v}（仅支持 白班/早班/晚班/休息）')
            shifts_map[d] = v
        clean_rows.append({'city': city, 'name': name, 'shifts': shifts_map})
    city_order = {c: i for i, c in enumerate(SCHEDULE_CITIES)}
    clean_rows.sort(key=lambda r: city_order[r['city']])

    sheets = get_sheets(client)
    meta = meta_by_name(sheets, '排班表')
    if not meta:
        client.core('http.et.addSheet', {'end': True, 'type': 'xlWorksheet',
                                         'defColWidth': 1335, 'count': 1, 'name': '排班表'})
        sheets = get_sheets(client)
        meta = meta_by_name(sheets, '排班表')
    else:
        hdr = read_header(client, meta)
        maxc = max(list(hdr.keys()) + [len(dates) + 2])
        old_cells = read_block_until_empty(client, meta['sheetId'], 0, maxc, step=500)
        old_rows = to_grid_rows(old_cells)
        maxr = max(old_rows) if old_rows else 0
        if maxr > 0:
            rng = f'A1:{col_letter(maxc + 5)}{maxr + 20}'
            js = (f"let sh = Sheets.Item({json.dumps('排班表', ensure_ascii=False)});"
                  f"sh.Range({json.dumps(rng)}).ClearContents(); return 'ok';")
            client.script(js)

    header_vals = ['城市', '姓名'] + dates
    ops = []
    for c, v in enumerate(header_vals):
        ops.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0,
                    'colFrom': c, 'colTo': c, 'formula': cell_formula(v)})
    for ri, row in enumerate(clean_rows, 1):
        ops.append({'opType': 'formula', 'rowFrom': ri, 'rowTo': ri,
                    'colFrom': 0, 'colTo': 0, 'formula': cell_formula(row['city'])})
        ops.append({'opType': 'formula', 'rowFrom': ri, 'rowTo': ri,
                    'colFrom': 1, 'colTo': 1, 'formula': cell_formula(row['name'])})
        for ci, d in enumerate(dates, 2):
            v = row['shifts'].get(d, '')
            if v:
                ops.append({'opType': 'formula', 'rowFrom': ri, 'rowTo': ri,
                            'colFrom': ci, 'colTo': ci, 'formula': cell_formula(v)})
    if ops:
        write_ops(client, meta['sheetId'], ops)
    msg = (f'排班表已保存：{len(clean_rows)} 名员工，{len(dates)} 个日期'
           f'（{dates[0]} ~ {dates[-1]}），已写入在线文档「排班表」工作表')
    log_line(msg)
    return {'ok': True, 'message': msg, 'rows': len(clean_rows), 'dates': dates}


def op_sync_staff_from_schedule(client, cfg):
    """按排班表当天班次同步【分员工】名单：
    - 今天为 早班/白班/晚班 的人员 → 保留/添加到分员工名单
    - 今天为「休息」、班次为空、或排班表中没有该人员 → 默认剔除
    """
    sheets = get_sheets(client)
    if not meta_by_name(sheets, '排班表') and not meta_by_name(sheets, '出勤'):
        msg = '排班表同步分员工名单：当前文档没有「排班表」或「出勤」工作表，未改动名单'
        log_line(msg)
        return {'ok': True, 'changed': False, 'added': [], 'removed': [],
                'staff': cfg.get('staff') or {'FY': [], 'HF': [], 'SH': []}, 'message': msg}
    data = op_get_schedule_data(client, cfg)
    today_str = datetime.now().strftime('%Y-%m-%d')
    staff = cfg.get('staff') or {'FY': [], 'HF': [], 'SH': []}
    old_staff = {g: [str(x).strip() for x in (staff.get(g) or []) if str(x).strip()] for g in ('FY', 'HF', 'SH')}
    city_key = CITY_STAFF_KEYS  # 合肥->HF, 阜阳->FY, 上海->SH
    active_order = {'FY': [], 'HF': [], 'SH': []}
    for row in data.get('rows', []):
        city = row.get('city')
        name = str(row.get('name') or '').strip()
        g = city_key.get(city)
        if not g or not name:
            continue
        shift_today = str((row.get('shifts') or {}).get(today_str, '') or '').strip()
        if shift_today in ('早班', '白班', '晚班'):
            if name not in active_order[g]:
                active_order[g].append(name)
    new_staff = {}
    added = []
    removed = []
    for g in ('FY', 'HF', 'SH'):
        city = STAFF_KEY_CITY.get(g, g)
        active_set = set(active_order[g])
        kept = [n for n in old_staff[g] if n in active_set]
        # 被剔除的：原名单中不在今天上班人员里的（含休息、班次为空、不在排班表）
        for n in old_staff[g]:
            if n not in active_set:
                removed.append(f'{city}-{n}')
        # 新增的：今天上班但原名单里没有的
        for n in active_order[g]:
            if n not in kept:
                kept.append(n)
                added.append(f'{city}-{n}')
        new_staff[g] = kept
    changed = new_staff != old_staff
    if changed:
        cfg['staff'] = new_staff
    parts = []
    if added:
        parts.append('添加：' + '、'.join(added))
    if removed:
        parts.append('剔除（今日休息/班次为空/不在排班表）：' + '、'.join(removed))
    detail = '；'.join(parts) if parts else '名单无变化'
    msg = f'排班表同步分员工名单（{today_str}）：{detail}'
    log_line(msg)
    return {'ok': True, 'changed': changed, 'added': added, 'removed': removed,
            'staff': new_staff, 'message': msg}


def schedule_staff_sync_loop():
    """后台线程：每半小时按排班表同步一次分员工名单并保存配置。"""
    time.sleep(3)
    while True:
        try:
            cfg = load_config()
            if str(cfg.get('wps_sid') or '').strip():
                client = KdocsClient(cfg['wps_sid'], cfg['file_id'])
                with _op_lock:
                    res = op_sync_staff_from_schedule(client, cfg)
                    if res.get('changed'):
                        with _cfg_lock:
                            save_config(cfg)
        except Exception as e:
            log_line(f'排班表自动同步分员工失败: {e}')
        try:
            minutes = float(load_config().get('staff_sync_minutes', 30) or 30)
        except Exception:
            minutes = 30
        time.sleep(max(1.0, minutes * 60))


def op_get_schedule(client, cfg):
    """读取当前在线文档的排班表（优先「排班表」，其次「出勤」工作表）。"""
    sheets = get_sheets(client)
    meta = None
    target_name = None
    for cand in ('排班表', '出勤'):
        m = meta_by_name(sheets, cand)
        if m:
            meta = m
            target_name = cand
            break
    if not meta:
        raise ValueError('当前在线文档中没有「排班表」或「出勤」工作表')
    header = read_header(client, meta)
    max_col = max(header.keys()) if header else 0
    meta_col_to = int(meta.get('colTo', 0) or 0)
    if meta_col_to:
        max_col = max(max_col, min(meta_col_to, max_col + 5, 80))
    cells = read_block_until_empty(client, meta['sheetId'], 0, max_col, step=500)
    rows = {}
    for c, v in header.items():
        if c <= max_col:
            rows.setdefault(0, {})[c] = str(v)
    for r, row in to_grid_rows(cells).items():
        if r >= 1:
            rows[r] = {c: v for c, v in row.items() if c <= max_col}
    max_r = max(rows) if rows else 0
    grid = []
    for r in range(0, max_r + 1):
        row = rows.get(r, {})
        grid.append([str(row.get(c, '')) for c in range(max_col + 1)])
    return {'ok': True, 'sheet_name': target_name, 'rows': grid}


def op_response_speed(client, cfg, limit_hours=None):
    """响应速度：在 HF/FY/SH 各自增加/更新「响应速度」列。
    一呼时间 - 下单时间 < 设定小时数 = 及时，否则或一呼无时间 = 慢呼。"""
    if limit_hours is None:
        limit_hours = cfg.get('response_limit_hours', 1.5)
    try:
        limit_hours = float(limit_hours)
    except (TypeError, ValueError):
        limit_hours = 1.5
    if limit_hours <= 0:
        raise ValueError('慢呼判定时间必须大于 0')
    limit_hours = round(limit_hours * 2) / 2  # 以半小时为步长
    if limit_hours < 0.5:
        limit_hours = 0.5
    limit_delta = timedelta(minutes=round(limit_hours * 60))
    sheets = get_sheets(client)
    sub_names = cfg.get('sub_sheets') or ['FY', 'HF', 'SH']
    # 展示顺序按 HF/FY/SH 处理（不影响结果）
    ordered = [n for n in ('HF', 'FY', 'SH') if n in sub_names] + [n for n in sub_names if n not in ('HF', 'FY', 'SH')]
    stats = {}
    total_timely = 0
    total_slow = 0
    total_nocall = 0
    for name in ordered:
        meta = meta_by_name(sheets, name)
        if not meta or meta.get('isEmpty'):
            stats[name] = {'timely': 0, 'slow': 0, 'no_call': 0, 'total': 0}
            continue
        hdr = read_header(client, meta)
        time_c = call_c = order_c = resp_c = None
        max_col = 0
        for c in sorted(hdr):
            h = norm_text(hdr[c])
            if not h:
                continue
            max_col = max(max_col, c)
            if h == '下单时间' and time_c is None:
                time_c = c
            if h == '一呼' and call_c is None:
                call_c = c
            if h == '订单编号' and order_c is None:
                order_c = c
            if h == '响应速度' and resp_c is None:
                resp_c = c
        if time_c is None and call_c is None:
            stats[name] = {'error': '缺少「下单时间 / 一呼」列', 'timely': 0, 'slow': 0, 'no_call': 0, 'total': 0}
            continue
        if resp_c is None:
            resp_c = max_col + 1
            write_ops(client, meta['sheetId'], [{
                'opType': 'formula', 'rowFrom': 0, 'rowTo': 0,
                'colFrom': resp_c, 'colTo': resp_c, 'formula': "'响应速度",
            }])
        time_map = read_raw_col_until_empty(client, meta['sheetId'], time_c) if time_c is not None else {}
        call_map = read_raw_col_until_empty(client, meta['sheetId'], call_c) if call_c is not None else {}
        order_map = read_col_map_until_empty(client, meta['sheetId'], order_c) if order_c is not None else {}
        row_set = set(order_map.keys()) | set(time_map.keys()) | set(call_map.keys())
        if not row_set:
            stats[name] = {'timely': 0, 'slow': 0, 'no_call': 0, 'total': 0, 'col': col_letter(resp_c)}
            continue
        ops = []
        timely = slow = nocall = 0
        for r in sorted(row_set):
            t_order = raw_cell_to_datetime(time_map[r]) if r in time_map else None
            t_call = raw_cell_to_datetime(call_map[r]) if r in call_map else None
            if t_call is None:
                label = '慢呼'
                slow += 1
                nocall += 1
            elif t_order is None:
                label = '慢呼'
                slow += 1
            else:
                if (t_call - t_order) < limit_delta:
                    label = '及时'
                    timely += 1
                else:
                    label = '慢呼'
                    slow += 1
            ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                        'colFrom': resp_c, 'colTo': resp_c, 'formula': cell_formula(label)})
        if ops:
            write_ops(client, meta['sheetId'], ops)
        stats[name] = {'timely': timely, 'slow': slow, 'no_call': nocall, 'total': len(row_set),
                       'col': col_letter(resp_c), 'col_index': resp_c}
        total_timely += timely
        total_slow += slow
        total_nocall += nocall
    detail = '；'.join(
        f'{n} 及时 {st.get("timely", 0)} / 慢呼 {st.get("slow", 0)}'
        + (f'（{st["error"]}）' if st.get('error') else '')
        for n, st in stats.items()
    )
    msg = (f'响应速度计算完成：共及时 {total_timely} 行、慢呼 {total_slow} 行'
           f'（其中一呼无时间按慢呼 {total_nocall} 行）；规则：一呼时间 - 下单时间 < {limit_hours:g} 小时为「及时」，'
           f'达到或超过 {limit_hours:g} 小时、或一呼为空为「慢呼」；结果已写入 HF/FY/SH 的「响应速度」列')
    if detail:
        msg += f'（{detail}）'
    log_line(msg)
    return {'ok': True, 'timely': total_timely, 'slow': total_slow, 'no_call': total_nocall,
            'details': stats, 'message': msg}


def op_sync_tags(client, cfg):
    """同步标签：把 HF / FY / SH 子表中的标签字段按【订单编号】匹配写入总表对应列。"""
    sheets = get_sheets(client)
    main_name = cfg.get('main_sheet', '总表')
    main = meta_by_name(sheets, main_name)
    if not main:
        raise ValueError(f'在线文档缺少工作表「{main_name}」')
    header = read_header(client, main)
    order_col = None
    for c in sorted(header):
        if norm_text(header[c]) == '订单编号':
            order_col = c
            break
    if order_col is None:
        raise ValueError('总表缺少「订单编号」列，无法同步标签')

    target_cols = []
    header_writes = []
    max_col = max(list(header.keys()) + [int(main.get('colTo', 0)), 0])
    for fname, occ in TAG_FIELD_SPECS:
        col = _match_tag_col(header, fname, occ)
        if col is None:
            max_col += 1
            col = max_col
            header_writes.append({'opType': 'formula', 'rowFrom': 0, 'rowTo': 0,
                                  'colFrom': col, 'colTo': col, 'formula': "'" + fname})
            header[col] = fname
        target_cols.append(col)
    if header_writes:
        write_ops(client, main['sheetId'], header_writes)

    sub_names = cfg.get('sub_sheets') or ['FY', 'HF', 'SH']
    merged = {}
    sheet_hits = {n: 0 for n in sub_names}
    for sheet_name in sub_names:
        smeta = meta_by_name(sheets, sheet_name)
        if not smeta or smeta.get('isEmpty'):
            continue
        shdr = read_header(client, smeta)
        s_order_col = None
        for c in sorted(shdr):
            if norm_text(shdr[c]) == '订单编号':
                s_order_col = c
                break
        if s_order_col is None:
            continue
        src_cols = [_match_tag_col(shdr, fname, occ) for fname, occ in TAG_FIELD_SPECS]
        valid_cols = [c for c in src_cols if c is not None]
        if not valid_cols:
            continue
        order_map = read_col_map_until_empty(client, smeta['sheetId'], s_order_col)
        if not order_map:
            continue
        last_row = max(order_map.keys())
        min_c, max_c = min(valid_cols), max(valid_cols)
        block = {}
        step = 1000
        for start in range(1, last_row + 1, step):
            end = min(start + step - 1, last_row)
            block.update(read_range_cells(client, smeta['sheetId'], start, end, min_c, max_c))
        for r, ono_raw in order_map.items():
            okey = norm_order_no(ono_raw)
            if not okey:
                continue
            rec = merged.setdefault(okey, {})
            any_val = False
            for idx, sc in enumerate(src_cols):
                if sc is None:
                    continue
                v = block.get((r, sc))
                v = str(v).strip() if v is not None else ''
                if v:
                    rec[idx] = v
                    any_val = True
            if any_val:
                sheet_hits[sheet_name] = sheet_hits.get(sheet_name, 0) + 1
    if not merged:
        raise ValueError('FY / HF / SH 子表中没有读到可同步的标签数据（请检查子表是否有对应字段列）')

    main_order_map = read_col_map_until_empty(client, main['sheetId'], order_col)
    main_rows = {}
    for r, ono_raw in main_order_map.items():
        okey = norm_order_no(ono_raw)
        if okey:
            main_rows.setdefault(okey, []).append(r)

    ops = []
    updated_rows = set()
    updated_cells = 0
    matched_orders = 0
    unmatched = 0
    unmatched_samples = []
    for okey, rec in merged.items():
        if not rec:
            continue
        rows = main_rows.get(okey)
        if not rows:
            unmatched += 1
            if len(unmatched_samples) < 10:
                unmatched_samples.append(okey)
            continue
        matched_orders += 1
        for r in rows:
            for idx, val in rec.items():
                col = target_cols[idx]
                f = cell_formula(val)
                if f is None:
                    continue
                ops.append({'opType': 'formula', 'rowFrom': r, 'rowTo': r,
                            'colFrom': col, 'colTo': col, 'formula': f})
                updated_rows.add(r)
                updated_cells += 1
    if ops:
        write_ops(client, main['sheetId'], ops)

    detail = ' / '.join(f'{n} {sheet_hits.get(n, 0)} 行' for n in sub_names)
    msg = (f'同步标签完成：从 FY / HF / SH 子表按订单编号匹配到 {matched_orders} 单（{detail}），'
           f'更新总表 {len(updated_rows)} 行、{updated_cells} 个单元格；总表未匹配 {unmatched} 单')
    log_line(msg)
    return {'ok': True, 'matched_orders': matched_orders, 'updated_rows': len(updated_rows),
            'updated_cells': updated_cells, 'unmatched': unmatched,
            'unmatched_samples': unmatched_samples, 'sheet_hits': sheet_hits,
            'fields': [(f'{n}(第{occ}个)' if occ > 1 else n) for n, occ in TAG_FIELD_SPECS],
            'message': msg}


def parse_doc_file_id(raw):
    s = str(raw or '').strip()
    if not s:
        raise ValueError('请输入金山文档链接或 file_id')
    m = re.search(r'/(?:l|file)/([A-Za-z0-9_-]+)', s)
    if m:
        return m.group(1)
    if re.fullmatch(r'[A-Za-z0-9_-]{6,}', s):
        return s
    raise ValueError('无法识别文档 ID，请粘贴类似 https://www.kdocs.cn/l/xxxx 的链接或直接填 file_id')


def fetch_doc_name(client, fallback):
    try:
        info = client.file_info()
        name = ((info.get('file') or {}).get('name') or '').strip()
        if name:
            return name
    except Exception:
        pass
    return fallback


def init_document_structure(client, cfg):
    """为新加入的在线文档补齐 总表 / FY / HF / SH 工作表以及基础列。"""
    main_name = cfg.get('main_sheet', '总表')
    sheets = get_sheets(client)
    if not meta_by_name(sheets, main_name):
        if len(sheets) == 1:
            s0 = sheets[0]
            if s0.get('isEmpty') or int(s0.get('rowTo', 0)) == 0:
                client.core('http.et.setSheetName', {'sheetId': s0['sheetId'], 'name': main_name})
            else:
                client.core('http.et.addSheet', {'end': True, 'type': 'xlWorksheet',
                                                 'defColWidth': 1335, 'count': 1, 'name': main_name})
        else:
            client.core('http.et.addSheet', {'end': True, 'type': 'xlWorksheet',
                                             'defColWidth': 1335, 'count': 1, 'name': main_name})
        sheets = get_sheets(client)
    for name in (cfg.get('sub_sheets') or ['FY', 'HF', 'SH']):
        if not meta_by_name(sheets, name):
            client.core('http.et.addSheet', {'end': True, 'type': 'xlWorksheet',
                                             'defColWidth': 1335, 'count': 1, 'name': name})
            sheets = get_sheets(client)
    main = meta_by_name(sheets, main_name)
    header = read_header(client, main) if main else {}
    if main and not any(str(v).strip() for v in header.values()):
        # 空白总表：预置 A列 地址、B列 姓名
        write_ops(client, main['sheetId'], [
            {'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': 0, 'colTo': 0, 'formula': "'地址"},
            {'opType': 'formula', 'rowFrom': 0, 'rowTo': 0, 'colFrom': 1, 'colTo': 1, 'formula': "'姓名"},
        ])
    ensure_columns(client, cfg)


def add_or_switch_document(cfg, raw, action='add'):
    fid = parse_doc_file_id(raw)
    docs = cfg.get('documents') or []
    existing = next((d for d in docs if d['file_id'] == fid), None)
    if action == 'select' and existing is None:
        raise ValueError('该文档不在已添加的在线表格列表中，请先添加')
    client = KdocsClient(cfg.get('wps_sid', ''), fid)
    if action in ('add', 'create'):
        try:
            client.core('http.et.getSheetsInfo', {})
        except Exception as e:
            raise ValueError(f'无法访问该在线文档（请确认链接正确、有编辑权限）: {e}')
        init_document_structure(client, cfg)
    else:
        client.core('http.et.getSheetsInfo', {})
    name = fetch_doc_name(client, existing.get('name') if existing else fid)
    url = (existing.get('url') if existing else None) or f'https://www.kdocs.cn/l/{fid}'
    doc = {'file_id': fid, 'name': name, 'url': url}
    docs = [d for d in docs if d['file_id'] != fid] + [doc]
    cfg['documents'] = docs
    cfg['active_file_id'] = fid
    cfg['file_id'] = fid
    cfg['doc_name'] = name
    cfg['doc_url'] = url
    return doc


def create_blank_document(cfg, name):
    doc_name = str(name or '').strip() or f'实时单分表_{datetime.now().strftime("%Y%m%d_%H%M")}'
    if not doc_name.lower().endswith('.xlsx'):
        doc_name += '.xlsx'
    payload = {'name': doc_name, 'type': 'et'}
    req = urllib.request.Request(
        'https://www.kdocs.cn/api/v3/office/file/empty/create',
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={
            'Origin': 'https://www.kdocs.cn',
            'Cookie': f'wps_sid={cfg.get("wps_sid", "")};',
            'Content-Type': 'application/json',
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = json.loads(resp.read().decode('utf-8', errors='replace'))
    except urllib.error.HTTPError as e:
        raise ValueError(f'新建在线表格失败 HTTP {e.code}: {e.read().decode("utf-8", errors="replace")[:200]}')
    except Exception as e:
        raise ValueError(f'新建在线表格失败: {e}')
    fid = str(data.get('link_id') or data.get('file_id') or data.get('id') or '').strip()
    if not fid:
        raise ValueError(f'新建在线表格返回异常: {str(data)[:200]}')
    doc = add_or_switch_document(cfg, fid, action='create')
    return doc


def send_dingtalk_notify(cfg):
    """发送钉钉群机器人通知：附带在线 WPS 链接 + 「名单已经分配完成」。"""
    webhook = str(cfg.get('dingtalk_webhook') or '').strip()
    secret = str(cfg.get('dingtalk_secret') or '').strip()
    if not webhook:
        raise ValueError('config.json 未配置钉钉机器人 webhook')
    if secret:
        ts = str(round(time.time() * 1000))
        sign = base64.b64encode(
            hmac.new(secret.encode('utf-8'), f'{ts}\n{secret}'.encode('utf-8'), hashlib.sha256).digest()
        ).decode('ascii')
        sep = '&' if '?' in webhook else '?'
        webhook = f'{webhook}{sep}timestamp={ts}&sign={urllib.parse.quote_plus(sign)}'
    notify_text = str(cfg.get('notify_text') or '【名单已经分配完成】')
    doc_url = str(cfg.get('doc_url') or 'https://www.kdocs.cn/l/clrDaYZDI8ck')
    doc_name = str(cfg.get('doc_name') or '实时单共享表格.xlsx')
    title = '名单已经分配完成'
    text = f'### {notify_text}\n\n[{doc_name}]({doc_url})\n\n{notify_text}'
    payload = {'msgtype': 'markdown', 'markdown': {'title': title, 'text': text}}
    req = urllib.request.Request(
        webhook,
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={'Content-Type': 'application/json; charset=utf-8'},
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            body = resp.read().decode('utf-8', errors='replace')
    except urllib.error.HTTPError as e:
        raise KdocsError(f'钉钉通知 HTTP {e.code}: {e.read().decode("utf-8", errors="replace")[:200]}')
    except Exception as e:
        raise KdocsError(f'钉钉通知发送失败: {e}')
    try:
        data = json.loads(body)
    except ValueError:
        raise KdocsError(f'钉钉返回异常: {body[:200]}')
    if data.get('errcode') != 0:
        raise KdocsError(f'钉钉通知发送失败: {data.get("errmsg") or body[:200]}')
    log_line(f'已发送钉钉群通知：{notify_text} {doc_url}')
    return {'ok': True, 'message': f'已发送钉钉通知：{notify_text} {doc_url}'}


def op_status(client, cfg):
    sheets = get_sheets(client)
    main_name = cfg.get('main_sheet', '总表')
    main = meta_by_name(sheets, main_name)
    header = read_header(client, main) if main else {}
    addr_col = None
    num_col = None
    name_col = None
    name_header_norm = norm_text(cfg.get('name_header') or '姓名')
    for c in sorted(header):
        h = header[c]
        if addr_col is None and is_addr_header(h):
            addr_col = c
        if num_col is None and is_num_header(h):
            num_col = c
        if name_col is None and norm_text(h) == name_header_norm:
            name_col = c
    if name_col is None:
        for c in sorted(header):
            if '姓名' in norm_text(header[c]):
                name_col = c
                break
    order_col = None
    for c in sorted(header):
        if norm_text(header[c]) == '订单编号':
            order_col = c
            break

    def count_data_rows(sheet_meta, cols, row_limit=None):
        if not sheet_meta or sheet_meta.get('isEmpty'):
            return 0, set()
        rows_seen = set()
        for col in cols:
            if col is None:
                continue
            rows_seen.update(read_col_map_until_empty(client, sheet_meta['sheetId'], col).keys())
        return len(rows_seen), rows_seen

    # 总表：用订单编号（无则地址/编号）列实际有值的行数统计（分块读到空即停，避免 rowTo 过大）
    main_key_cols = [c for c in dict.fromkeys([order_col, addr_col, num_col, name_col]) if c is not None]
    main_count_cols = ([order_col] if order_col is not None else main_key_cols[:1])
    if main and main_count_cols:
        total_rows, _ = count_data_rows(main, main_count_cols)
    else:
        total_rows = 0
    addr_filled = 0
    if main and addr_col is not None and not main.get('isEmpty'):
        addr_filled = len(read_col_map_until_empty(client, main['sheetId'], addr_col))

    sub_count_cols = ([order_col] if order_col is not None else [c for c in (addr_col, num_col, name_col) if c is not None][:1])
    sub_key_cols = sub_count_cols
    sheet_counts = {}
    for s in sheets:
        nm = s.get('sheetName')
        if nm == main_name:
            sheet_counts[nm] = total_rows
        elif sub_key_cols:
            cnt, _ = count_data_rows(s, sub_key_cols)
            sheet_counts[nm] = cnt
        else:
            sheet_counts[nm] = 0 if s.get('isEmpty') else max(int(s.get('rowTo', 0)), 0)
    return {
        'ok': True,
        'doc_name': cfg.get('doc_name', ''),
        'doc_url': cfg.get('doc_url', ''),
        'active_file_id': cfg.get('file_id', ''),
        'documents': cfg.get('documents') or [],
        'sheets': [{'name': s.get('sheetName'), 'id': s.get('sheetId'),
                    'rows': sheet_counts.get(s.get('sheetName'), 0)} for s in sheets],
        'main_total_rows': total_rows,
        'header_cols': {str(k): v for k, v in sorted(header.items()) if str(v).strip()},
        'addr_col': addr_col,
        'addr_col_letter': col_letter(addr_col) if addr_col is not None else None,
        'addr_header': header.get(addr_col) if addr_col is not None else None,
        'addr_filled': addr_filled,
        'num_col': num_col,
        'num_col_letter': col_letter(num_col) if num_col is not None else None,
        'num_header': header.get(num_col) if num_col is not None else None,
        'sheet_counts': sheet_counts,
        'config': {
            'ratio': cfg.get('ratio'),
            'number_mode': cfg.get('number_mode', 'block'),
            'allocation_mode': cfg.get('allocation_mode', 'price'),
            'rules': cfg.get('rules'),
            'sub_sheets': cfg.get('sub_sheets', ['FY', 'HF', 'SH']),
            'main_sheet': main_name,
            'notify_text': cfg.get('notify_text', '【名单已经分配完成】'),
            'notify_configured': bool(cfg.get('dingtalk_webhook')),
            'staff': cfg.get('staff') or {'FY': [], 'HF': [], 'SH': []},
            'name_header': cfg.get('name_header', '姓名'),
            'response_limit_hours': cfg.get('response_limit_hours', 1.5),
        },
        'name_col': name_col,
        'name_col_letter': col_letter(name_col) if name_col is not None else None,
        'name_header': header.get(name_col) if name_col is not None else None,
        'server_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    }


# ---------------------------------------------------------------------------
# HTTP 服务
# ---------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = 'KdocsFenban/1.0'

    def log_message(self, fmt, *args):
        pass  # 静默默认访问日志

    def _send(self, status, body, content_type):
        if isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _json(self, obj, status=200):
        self._send(status, json.dumps(obj, ensure_ascii=False), 'application/json; charset=utf-8')

    def _read_json(self):
        try:
            length = int(self.headers.get('Content-Length', 0) or 0)
        except ValueError:
            length = 0
        if length <= 0:
            return {}
        if length > 2 * 1024 * 1024:
            raise ValueError('请求体过大')
        raw = self.rfile.read(length)
        try:
            return json.loads(raw.decode('utf-8'))
        except Exception:
            raise ValueError('请求 JSON 格式错误')

    def _read_multipart(self):
        ctype = self.headers.get('Content-Type', '')
        m = re.search(r'boundary=([^;]+)', ctype)
        if not m:
            raise ValueError('缺少 multipart boundary')
        boundary = m.group(1).strip().strip('"').encode('latin-1')
        try:
            length = int(self.headers.get('Content-Length', 0) or 0)
        except ValueError:
            length = 0
        if length <= 0:
            raise ValueError('空请求')
        if length > 60 * 1024 * 1024:
            raise ValueError('文件太大（上限 50MB）')
        body = self.rfile.read(length)
        fields = {}
        file_bytes = None
        filename = None
        chunks = body.split(b'--' + boundary)
        for part in chunks[1:]:
            if part.startswith(b'--'):
                break
            if part.startswith(b'\r\n'):
                part = part[2:]
            if b'\r\n\r\n' not in part:
                continue
            head, data = part.split(b'\r\n\r\n', 1)
            if data.endswith(b'\r\n'):
                data = data[:-2]
            head_text = head.decode('utf-8', errors='replace')
            nm = re.search(r'name="([^"]*)"', head_text)
            fn = re.search(r'filename="([^"]*)"', head_text)
            if fn:
                filename = fn.group(1)
                file_bytes = data
            elif nm:
                fields[nm.group(1)] = data.decode('utf-8', errors='replace')
        return fields, filename, file_bytes

    def _make_client(self, cfg):
        return KdocsClient(cfg.get('wps_sid', ''), cfg.get('file_id', ''))

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ('/', '/index.html', '/schedule', '/schedule.html'):
            fname = 'schedule.html' if path in ('/schedule', '/schedule.html') else 'index.html'
            try:
                with open(os.path.join(BASE_DIR, fname), 'rb') as f:
                    self._send(200, f.read(), 'text/html; charset=utf-8')
            except FileNotFoundError:
                self._send(404, fname + ' not found', 'text/plain; charset=utf-8')
            return
        if path == '/api/status':
            try:
                cfg = load_config()
                client = self._make_client(cfg)
                with _op_lock:
                    res = op_status(client, cfg)
                self._json(res)
            except Exception as e:
                log_line(f'status 失败: {e}')
                self._json({'ok': False, 'error': str(e)}, 500)
            return
        if path == '/api/schedule':
            try:
                cfg = load_config()
                client = self._make_client(cfg)
                res = op_get_schedule(client, cfg)
                self._json(res)
            except Exception as e:
                self._json({'ok': False, 'error': str(e)}, 500)
            return
        if path == '/api/schedule/data':
            try:
                qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                force_excel = (qs.get('source', [''])[0] == 'excel')
                cfg = load_config()
                client = self._make_client(cfg)
                with _op_lock:
                    res = op_get_schedule_data(client, cfg, force_excel=force_excel)
                self._json(res)
            except Exception as e:
                log_line(f'schedule/data 失败: {e}')
                self._json({'ok': False, 'error': str(e)}, 500)
            return
        if path == '/api/health':
            self._json({'ok': True, 'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')})
            return
        self._json({'ok': False, 'error': 'not found'}, 404)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        try:
            cfg = load_config()
            if path == '/api/preview_upload':
                fields, filename, file_bytes = self._read_multipart()
                if not file_bytes:
                    raise ValueError('没有收到文件')
                client = self._make_client(cfg)
                with _op_lock:
                    res = op_preview_upload(client, cfg, filename or 'upload.xlsx', file_bytes)
                self._json(res)
                return

            data = self._read_json()
            client = self._make_client(cfg)
            if path == '/api/append':
                token = data.get('token')
                if not token:
                    raise ValueError('缺少上传 token')
                addr_idx = data.get('addr_src_idx')
                if addr_idx is not None and addr_idx != '':
                    addr_idx = int(addr_idx)
                else:
                    addr_idx = None
                # 强制去重：每次导入都必须与在线总表按「订单编号」去重，不允许跳过
                dedupe = True
                alloc_mode = data.get('allocation_mode')
                with _op_lock:
                    if alloc_mode in ('order', 'time', 'price'):
                        cfg['allocation_mode'] = alloc_mode
                    res = op_append_upload(client, cfg, token, addr_idx, dedupe)
                    if alloc_mode in ('order', 'time', 'price'):
                        with _cfg_lock:
                            save_config(cfg)
                self._json(res)
                return

            if path == '/api/number':
                ratio = data.get('ratio') or cfg.get('ratio')
                mode = data.get('mode') or 'block'
                with _op_lock:
                    res = op_fill_numbers(client, cfg, ratio, mode)
                    cfg['ratio'] = {g: float(ratio.get(g, 1)) for g in ('FY', 'HF', 'SH')}
                    cfg['number_mode'] = mode
                    with _cfg_lock:
                        save_config(cfg)
                self._json(res)
                return

            if path == '/api/split':
                rules = data.get('rules') or cfg.get('rules')
                dry_run = bool(data.get('dry_run', False))
                unaddressed_mode = data.get('unaddressed_mode') or cfg.get('unaddressed_mode') or 'number'
                staff = data.get('staff') if 'staff' in data else cfg.get('staff')
                staff_norm = normalize_staff(staff)
                ratio = data.get('ratio') or cfg.get('ratio')
                mode = data.get('mode') or cfg.get('number_mode') or 'block'
                alloc_mode_split = data.get('allocation_mode')
                if alloc_mode_split in ('order', 'time', 'price'):
                    cfg['allocation_mode'] = alloc_mode_split
                with _op_lock:
                    number_message = None
                    if not dry_run:
                        # 执行分表时自动按比例先填写编号，再按地址分表并分配员工
                        num_res = op_fill_numbers(client, cfg, ratio, mode)
                        number_message = num_res.get('message')
                        cfg['ratio'] = {g: float(ratio.get(g, 1)) for g in ('FY', 'HF', 'SH')}
                        cfg['number_mode'] = mode
                    res = op_split(client, cfg, rules, dry_run=dry_run, unaddressed_mode=unaddressed_mode, staff=staff_norm)
                    if number_message:
                        res['number_message'] = number_message
                    cfg['staff'] = staff_norm
                    if not dry_run:
                        cfg['unaddressed_mode'] = unaddressed_mode
                        cfg['rules'] = {g: [str(x).strip() for x in (rules.get(g) or []) if str(x).strip()]
                                        for g in ('FY', 'HF', 'SH')}
                    with _cfg_lock:
                        save_config(cfg)
                self._json(res)
                return

            if path == '/api/docs/add':
                raw = data.get('url_or_id') or data.get('url') or data.get('file_id')
                doc = add_or_switch_document(cfg, raw, action='add')
                with _cfg_lock:
                    save_config(cfg)
                msg = f'已添加并切换到在线表格：{doc["name"]}（{doc["url"]}）'
                log_line(msg)
                self._json({'ok': True, 'document': doc, 'message': msg})
                return

            if path == '/api/docs/select':
                fid = str(data.get('file_id') or '').strip()
                if not fid:
                    raise ValueError('缺少要切换的文档 ID')
                doc = add_or_switch_document(cfg, fid, action='select')
                with _cfg_lock:
                    save_config(cfg)
                msg = f'已切换到在线表格：{doc["name"]}（{doc["url"]}）'
                log_line(msg)
                self._json({'ok': True, 'document': doc, 'message': msg})
                return

            if path == '/api/docs/create':
                doc = create_blank_document(cfg, data.get('name'))
                with _cfg_lock:
                    save_config(cfg)
                msg = f'已新建空白在线表格并切换：{doc["name"]}（{doc["url"]}）'
                log_line(msg)
                self._json({'ok': True, 'document': doc, 'message': msg})
                return

            if path == '/api/docs/delete':
                fid = str(data.get('file_id') or '').strip()
                if not fid:
                    raise ValueError('缺少要删除的文档 ID')
                default_fid = str(cfg.get('default_file_id') or 'clrDaYZDI8ck')
                if fid == default_fid:
                    raise ValueError('默认表格《实时单共享表格》不能删除')
                docs = cfg.get('documents') or []
                target = next((d for d in docs if d.get('file_id') == fid), None)
                if not target:
                    raise ValueError('该表格不在已配置的表格列表中')
                remaining = [d for d in docs if d.get('file_id') != fid]
                cfg['documents'] = remaining
                switched_note = ''
                if fid == (cfg.get('active_file_id') or cfg.get('file_id')):
                    fallback = next((d for d in remaining if d.get('file_id') == default_fid), None)
                    if fallback is None and remaining:
                        fallback = remaining[0]
                    if fallback is not None:
                        cfg['active_file_id'] = fallback['file_id']
                        cfg['file_id'] = fallback['file_id']
                        cfg['doc_name'] = fallback.get('name') or fallback['file_id']
                        cfg['doc_url'] = fallback.get('url') or f'https://www.kdocs.cn/l/{fallback["file_id"]}'
                        switched_note = f'；已自动切换当前表格为：{cfg["doc_name"]}'
                with _cfg_lock:
                    save_config(cfg)
                msg = f'已从表格列表删除：{target.get("name") or fid}（仅从列表移除，不会删除 WPS 云文档）{switched_note}'
                log_line(msg)
                self._json({'ok': True, 'message': msg})
                return

            if path == '/api/response_speed':
                lh = data.get('limit_hours') if 'limit_hours' in data else data.get('response_limit_hours')
                with _op_lock:
                    res = op_response_speed(client, cfg, lh)
                    used_lh = cfg.get('response_limit_hours', 1.5)
                    try:
                        used_lh = float(lh) if lh is not None else float(cfg.get('response_limit_hours', 1.5))
                    except (TypeError, ValueError):
                        used_lh = 1.5
                    used_lh = max(0.5, round(used_lh * 2) / 2)
                    cfg['response_limit_hours'] = used_lh
                    with _cfg_lock:
                        save_config(cfg)
                res['limit_hours'] = used_lh
                self._json(res)
                return

            if path == '/api/sync_staff_from_schedule':
                with _op_lock:
                    res = op_sync_staff_from_schedule(client, cfg)
                    if res.get('changed'):
                        with _cfg_lock:
                            save_config(cfg)
                self._json(res)
                return

            if path == '/api/schedule/save':
                cfg_changed = False
                with _op_lock:
                    res = op_save_schedule(client, cfg, data)
                    if 'rest_no_dispatch' in data:
                        cfg['rest_no_dispatch'] = bool(data.get('rest_no_dispatch'))
                        cfg_changed = True
                    if 'shift_rests' in data:
                        cfg['shift_rests'] = normalize_shift_rests_input(data.get('shift_rests'))
                        cfg_changed = True
                    if cfg_changed:
                        with _cfg_lock:
                            save_config(cfg)
                self._json(res)
                return

            if path == '/api/normalize_dates':
                with _op_lock:
                    res = op_normalize_dates(client, cfg)
                self._json(res)
                return

            if path == '/api/sync_tags':
                with _op_lock:
                    res = op_sync_tags(client, cfg)
                self._json(res)
                return

            if path == '/api/notify':
                res = send_dingtalk_notify(cfg)
                self._json(res)
                return

            if path == '/api/config':
                with _cfg_lock:
                    cur = load_config()
                    if 'ratio' in data and isinstance(data['ratio'], dict):
                        ratio_new = {}
                        for g in ('FY', 'HF', 'SH'):
                            val = float(data['ratio'].get(g, 1))
                            if val < 0:
                                raise ValueError('比例不能为负数')
                            ratio_new[g] = val
                        if sum(ratio_new.values()) <= 0:
                            raise ValueError('比例必须大于 0')
                        cur['ratio'] = ratio_new
                    if 'mode' in data and data['mode'] in ('block', 'round'):
                        cur['number_mode'] = data['mode']
                    if 'rules' in data and isinstance(data['rules'], dict):
                        cur['rules'] = {}
                        for g in ('FY', 'HF', 'SH'):
                            vals = data['rules'].get(g) or []
                            if isinstance(vals, str):
                                vals = re.split(r'[,，、\s]+', vals)
                            cur['rules'][g] = [str(x).strip() for x in vals if str(x).strip()]
                    if data.get('unaddressed_mode') in ('number', 'ratio', 'skip'):
                        cur['unaddressed_mode'] = data['unaddressed_mode']
                    if data.get('allocation_mode') in ('order', 'time', 'price'):
                        cur['allocation_mode'] = data['allocation_mode']
                    if 'response_limit_hours' in data:
                        v = float(data['response_limit_hours'])
                        if v <= 0:
                            raise ValueError('慢呼判定时间必须大于 0')
                        v = max(0.5, round(v * 2) / 2)
                        cur['response_limit_hours'] = v
                    if 'staff' in data:
                        cur['staff'] = normalize_staff(data['staff'])
                    save_config(cur)
                self._json({'ok': True, 'message': '设置已保存'})
                return

            self._json({'ok': False, 'error': 'not found'}, 404)
        except ValueError as e:
            self._json({'ok': False, 'error': str(e)}, 400)
        except KdocsError as e:
            log_line(f'操作失败[{path}]: {e}')
            self._json({'ok': False, 'error': str(e)}, 500)
        except Exception as e:
            log_line(f'异常[{path}]: {traceback.format_exc()}')
            self._json({'ok': False, 'error': f'服务器异常: {e}'}, 500)


def main():
    cfg = load_config()
    port = int(sys.argv[1]) if len(sys.argv) > 1 else int(os.environ.get('PORT') or cfg.get('port', 8083))
    try:
        httpd = ThreadingHTTPServer(('0.0.0.0', port), Handler)
    except OSError as e:
        print(f'启动失败，端口 {port} 可能被占用: {e}', flush=True)
        sys.exit(1)
    log_line(f'分表服务已启动，端口 {port}，文档 {cfg.get("file_id")}，配置 {CONFIG_PATH}')
    print('=' * 56)
    print(f' 实时单共享表格 · 分表服务')
    print(f' 本机访问: http://127.0.0.1:{port}')
    print(f' 内网访问: http://192.168.110.84:{port}')
    print(' 按 Ctrl+C 停止')
    print('=' * 56)
    t = threading.Thread(target=schedule_staff_sync_loop, name='schedule-staff-sync', daemon=True)
    t.start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()


if __name__ == '__main__':
    main()

# -*- coding: utf-8 -*-
"""
dsh-jobhunt core engine.

Responsibilities:
  - fetch announcement list pages from configured provincial/municipal sources
  - download job-table attachments (xlsx / docx) for each announcement
  - parse job tables into normalized rows
  - filter rows against the user's DUAL-IDENTITY reporting profile
  - write a multi-sheet Excel deliverable

Design notes:
  * All network access uses urllib (PowerShell Invoke-WebRequest has TLS
    schannel SEC_E_NO_CREDENTIALS failures on this host; urllib works).
  * Matching rules are data-driven from config.json (profile.json), never
    hard-coded to a specific resume.
  * This module is import-safe: it has no side effects until run() is called.
"""

import os
import sys
import json
import re
import io
import time
import ssl
import zipfile
import urllib.request
import urllib.parse
from datetime import datetime

# ---------------------------------------------------------------------------
# paths / io helpers
# ---------------------------------------------------------------------------

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(os.path.dirname(HERE), 'data')

UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
      'AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36')


def _ensure_dir(p):
    if p and not os.path.isdir(p):
        os.makedirs(p, exist_ok=True)


def _ssl_ctx():
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    return ctx


def http_get(url, timeout=30, retries=3):
    """Return bytes. Retries with backoff. Raises last error if all fail."""
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers={
                'User-Agent': UA,
                'Accept': '*/*',
                'Accept-Language': 'zh-CN,zh;q=0.9',
            })
            with urllib.request.urlopen(req, timeout=timeout, context=_ssl_ctx()) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(1.2 * (i + 1))
    raise last


# 附件下载缓存(按 url), 避免同一张大表(如省考职位表/省事业集中招聘表)
# 被多个市级源重复下载解析。仅缓存附件字节, 不缓存 HTML 页面。
_ATT_CACHE = {}


def http_get_cached(url, timeout=90):
    """Same as http_get but memoizes attachment bytes by url for this process."""
    if url in _ATT_CACHE:
        return _ATT_CACHE[url]
    data = http_get(url, timeout=timeout)
    _ATT_CACHE[url] = data
    return data


def _decode_html(data, forced_enc=None):
    """Decode page bytes trying charset in Content-Type / meta, then gbk, utf-8."""
    encs = []
    if forced_enc:
        encs.append(forced_enc)
    # meta charset sniff
    head = data[:4096]
    m = re.search(rb'charset=["\']?\s*([a-zA-Z0-9_-]+)', head, re.I)
    if m:
        encs.append(m.group(1).decode('ascii', 'ignore'))
    encs += ['utf-8', 'gbk', 'gb18030']
    seen = set()
    for e in encs:
        e = (e or '').lower()
        if e in seen:
            continue
        seen.add(e)
        try:
            return data.decode(e)
        except Exception:
            continue
    return data.decode('utf-8', 'ignore')


# ---------------------------------------------------------------------------
# generic job-table parsing
# ---------------------------------------------------------------------------

# canonical output columns
COLS = [
    '考区', '招聘单位', '工作部门', '岗位名称', '岗位代码', '岗位等级',
    '聘用人数', '考生类别', '政治面貌', '学历要求', '学位要求',
    '专业要求(本科)', '专业要求(研究生)', '其他要求', '年龄', '报名截止',
    '发布日期', '公告标题', '公告链接', '数据来源', '身份匹配', '备注',
]


def _norm_header(h):
    if h is None:
        return ''
    s = str(h)
    s = re.sub(r'\s+', '', s)
    return s


def _find_exact_sub(norm_headers, pats):
    """Find column index whose header contains one of the distinctive patterns,
    preferring the longest/most specific pattern. Avoids greedy bare-word
    matches (e.g. the bare '专业' would wrongly hit '专业要求(大专)')."""
    for p in pats:  # pats ordered most-specific first
        for i, h in enumerate(norm_headers):
            if p in h:
                return i
    return -1


def _col_index_map(headers):
    """Map canonical field -> column index by fuzzy header matching."""
    idx = {}
    norm = [_norm_header(h) for h in headers]

    def find(*pats):
        for i, h in enumerate(norm):
            for p in pats:
                if p in h:
                    return i
        return -1

    idx['考区'] = find('考区', '地区', '地市')
    # 招聘单位: 事业单位用"招聘单位"; 省考/国考用"招考单位"
    idx['招聘单位'] = find('招聘单位', '招考单位', '主管单位', '单位名称', '用人单位')
    idx['工作部门'] = find('工作部门', '内设机构', '内设')
    idx['岗位代码'] = _find_exact_sub(norm, ['岗位代码', '职位代码', '岗位编号', '岗位序号'])
    # no dedicated name column in most tables -> fall back to duties, then dept
    idx['岗位名称'] = _find_exact_sub(norm, ['岗位名称', '职位名称', '招考职位', '岗位类别名称'])
    if idx['岗位名称'] < 0:
        idx['岗位名称'] = _find_exact_sub(norm, ['岗位职责任务', '职位简介', '招考职位简介', '岗位简介', '工作职责'])
    idx['岗位等级'] = find('岗位等级', '岗位类别', '职位类型', '职位类别')
    idx['聘用人数'] = find('聘用人数', '招聘人数', '录用人数', '招录人数', '人数')
    # 考生类别 / 应届限制: 既可能是独立列("考生类别"/"招考对象"), 也可能是"是否限应届毕业生报考"
    idx['考生类别'] = find('考生类别', '考生身份', '招考对象', '是否限应届毕业生报考', '是否限应届')
    idx['政治面貌'] = find('政治面貌', '党派', '政治要求')
    idx['学历要求'] = find('学历要求', '学历')
    idx['学位要求'] = find('学位要求', '学位')
    idx['专业要求(本科)'] = _find_exact_sub(norm, ['专业要求(本科)', '专业要求（本科）', '专业(本科)', '专业（本科）', '本科专业'])
    idx['专业要求(研究生)'] = _find_exact_sub(norm, ['专业要求(研究生)', '专业要求（研究生）', '专业(研究生)', '专业（研究生）', '研究生专业'])
    # 兜底: 有些表(如广西事业单位)只有一列泛"专业", 同时适用于本科/研究生两端。
    # 用精确匹配, 排除"专业目录/专业名称及代码/专业参考"等; 该列同时写进本科与研究生专业字段。
    generic_major = _find_exact_sub(norm, ['专业要求', '所学专业', '专业'])
    if generic_major >= 0:
        gh = norm[generic_major]
        if ('目录' not in gh) and ('参考' not in gh):
            if idx['专业要求(本科)'] < 0:
                idx['专业要求(本科)'] = generic_major
            if idx['专业要求(研究生)'] < 0:
                idx['专业要求(研究生)'] = generic_major
    idx['其他要求'] = find('其他要求', '其他条件', '备注要求', '基层工作经历', '是否要求2年以上基层工作经历')
    idx['年龄'] = find('年龄')
    # 是否限应届毕业生报考 单独记录, 供匹配逻辑使用
    idx['_fresh_flag'] = _find_exact_sub(norm, ['是否限应届毕业生报考', '是否限应届', '限应届'])
    idx['_grassroots'] = _find_exact_sub(norm, ['是否要求2年以上基层工作经历', '基层工作经历'])
    return idx


def _cell_str(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _find_header_row(rows, scan=12):
    """Return index of the row that looks like a header."""
    keys = ['招聘单位', '岗位', '职位', '学历']
    best, best_score = 0, -1
    for i, row in enumerate(rows[:scan]):
        cells = [_norm_header(c) for c in row]
        joined = ''.join(cells)
        score = sum(1 for k in keys if k in joined)
        if score > best_score:
            best, best_score = i, score
    return best


def _rows_to_recs(rows, sheet_title, cmap, source_name, announce):
    """Build normalized records from a raw 2D rows list given a col map."""
    out = []
    hi = _find_header_row(rows)
    headers = rows[hi]
    cmap = cmap or _col_index_map(headers)
    # require at least a job-name or unit column to treat as a job table
    if cmap.get('招聘单位', -1) < 0 and cmap.get('岗位名称', -1) < 0:
        return out
    fresh_ci = cmap.get('_fresh_flag', -1)
    for r in rows[hi + 1:]:
        if not r or all(_cell_str(c) == '' for c in r):
            continue
        rec = {}
        for field in COLS:
            ci = cmap.get(field, -1)
            rec[field] = _cell_str(r[ci]) if 0 <= ci < len(r) else ''
        # 应届限制标记: 若表里有"是否限应届毕业生报考"列, 用其值补充考生类别判断
        if 0 <= fresh_ci < len(r):
            rec['_fresh_flag'] = _cell_str(r[fresh_ci])
        rec['_sheet'] = sheet_title
        rec['数据来源'] = source_name
        if announce:
            rec['公告标题'] = announce.get('title', '')
            rec['公告链接'] = announce.get('url', '')
            rec['报名截止'] = announce.get('deadline', '') or ''
            rec['发布日期'] = announce.get('pub_date', '') or ''
        out.append(rec)
    return out


def parse_xlsx(data, source_name='', announce=None):
    """Parse an xlsx attachment into normalized row dicts across all sheets."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
        if not rows:
            continue
        out.extend(_rows_to_recs(rows, ws.title, None, source_name, announce))
    try:
        wb.close()
    except Exception:
        pass
    return out


def parse_xls(data, source_name='', announce=None):
    """Parse an old binary .xls (BIFF) attachment via xlrd, all sheets."""
    try:
        import xlrd
    except Exception:
        # try vendored copy
        import sys as _sys
        _libs = os.path.join(os.path.dirname(os.path.dirname(HERE)), '_libs')
        if os.path.isdir(_libs) and _libs not in _sys.path:
            _sys.path.insert(0, _libs)
        import xlrd
    wb = xlrd.open_workbook(file_contents=data)
    out = []
    for sh in wb.sheets():
        rows = []
        for ri in range(sh.nrows):
            rows.append([sh.cell_value(ri, ci) for ci in range(sh.ncols)])
        if not rows:
            continue
        out.extend(_rows_to_recs(rows, sh.name, None, source_name, announce))
    return out


def parse_zip(data, source_name='', announce=None):
    """Extract job-table files (xlsx/xls/docx) from a zip and parse each."""
    out = []
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except Exception:
        return out
    for info in zf.infolist():
        raw = info.filename
        try:
            name = raw.encode('cp437').decode('gbk')
        except Exception:
            name = raw
        low = name.lower()
        if info.is_dir():
            continue
        try:
            blob = zf.read(info)
        except Exception:
            continue
        sub = parse_attachment(blob, name, source_name, announce, _recurse=False)
        out.extend(sub)
    return out


def parse_docx(data, source_name='', announce=None):
    """Best-effort table extraction from a .docx attachment."""
    try:
        import docx  # python-docx
    except Exception:
        return []
    try:
        d = docx.Document(io.BytesIO(data))
    except Exception:
        return []
    out = []
    for tbl in d.tables:
        rows = []
        for r in tbl.rows:
            rows.append([c.text for c in r.cells])
        if not rows:
            continue
        hi = _find_header_row(rows)
        headers = rows[hi]
        cmap = _col_index_map(headers)
        if cmap.get('招聘单位', -1) < 0 and cmap.get('岗位名称', -1) < 0:
            continue
        for r in rows[hi + 1:]:
            if not r or all(_cell_str(c) == '' for c in r):
                continue
            rec = {f: '' for f in COLS}
            for field in COLS:
                ci = cmap.get(field, -1)
                if 0 <= ci < len(r):
                    rec[field] = _cell_str(r[ci])
            rec['数据来源'] = source_name
            if announce:
                rec['公告标题'] = announce.get('title', '')
                rec['公告链接'] = announce.get('url', '')
                rec['报名截止'] = announce.get('deadline', '') or ''
                rec['发布日期'] = announce.get('pub_date', '') or ''
            out.append(rec)
    return out


def parse_attachment(data, filename, source_name='', announce=None, _recurse=True):
    low = (filename or '').lower()
    is_zip = data[:2] == b'PK' and (low.endswith('.zip') or low.endswith('.rar'))
    if is_zip and _recurse:
        return parse_zip(data, source_name, announce)
    if low.endswith('.xls') and data[:2] != b'PK':
        try:
            return parse_xls(data, source_name, announce)
        except Exception:
            return []
    if low.endswith('.xlsx') or (data[:2] == b'PK' and low.endswith('.xlsx')):
        try:
            return parse_xlsx(data, source_name, announce)
        except Exception:
            # fall back to xls parser (some .xlsx mislabeled)
            try:
                return parse_xls(data, source_name, announce)
            except Exception:
                return []
    if low.endswith('.docx'):
        return parse_docx(data, source_name, announce)
    # unknown/extension-less but PK container -> try as zip bundle, then as xlsx
    if data[:2] == b'PK' and _recurse:
        try:
            rows = parse_zip(data, source_name, announce)
            if rows:
                return rows
        except Exception:
            pass
        try:
            return parse_xlsx(data, source_name, announce)
        except Exception:
            return []
    return []


# ---------------------------------------------------------------------------
# dual-identity matching
# ---------------------------------------------------------------------------

def _contains_any(text, needles):
    if not text:
        return False
    t = text.replace(' ', '')
    return any(n in t for n in needles if n)


def _major_unrestricted(text):
    """True if the major requirement is effectively 'any major' (不限专业)."""
    t = (text or '').replace(' ', '')
    if not t:
        return False
    return any(k in t for k in ('不限专业', '专业不限', '无要求', '不限', '不限任何专业'))


def match_row(rec, profile):
    """Return list of matching identities for a row ('研究生','本科') + note."""
    idents = []
    notes = []

    edu = rec.get('学历要求', '')
    edu_no_space = edu.replace(' ', '')
    junior = rec.get('专业要求(本科)', '')
    grad = rec.get('专业要求(研究生)', '')
    expand = profile.get('expand') or {}

    grad_prof = profile.get('graduate', {})
    grad_needles = list(grad_prof.get('major_include', []))
    if profile.get('_expand_enabled'):
        grad_needles += list(expand.get('graduate_extra', []))

    under_prof = profile.get('undergrad', {})
    under_needles = list(under_prof.get('major_include', []))
    if profile.get('_expand_enabled'):
        under_needles += list(expand.get('undergrad_extra', []))

    # ---- identity: 研究生 ---- (学历 mentions 硕士/研究生, grad-col major matches)
    # 注意: "博士研究生" 也含"研究生", 但博士学历的用户(硕士)不可报; 仅当学历不含"博士"
    # 或同时含"硕士"(如"硕士及以上"/"硕士研究生及以上")时才可报。
    grad_unrestricted = _major_unrestricted(grad)
    junior_unrestricted = _major_unrestricted(junior)
    edu_has_doctor = '博士' in edu_no_space
    edu_has_master = '硕士' in edu_no_space
    if _contains_any(edu_no_space, ['硕士', '研究生']):
        if (not edu_has_doctor) or edu_has_master:
            if grad_unrestricted or _contains_any(grad, grad_needles):
                idents.append('研究生')

    # ---- identity: 本科 ---- (学历 mentions 本科, NOT master-only, undergrad-col matches)
    edu_is_ben = ('本科' in edu_no_space)
    edu_is_grad_only = ('硕士' in edu_no_space or '研究生' in edu_no_space) and '本科' not in edu_no_space
    if edu_is_ben and not edu_is_grad_only:
        if junior_unrestricted or _contains_any(junior, under_needles):
            idents.append('本科')

    if not idents:
        return [], notes

    # ---- exclusion filters ----
    excl = profile.get('exclude', {})
    cand_cat = rec.get('考生类别', '')
    fresh_flag = rec.get('_fresh_flag', '')
    pol = rec.get('政治面貌', '')
    # exclude 应届-only positions (两类来源: "考生类别"/"招考对象"列, 或"是否限应届"列)
    if excl.get('exclude_fresh_graduate', True):
        fresh_only = False
        if _contains_any(cand_cat, ['应届']) and not _contains_any(cand_cat, ['不限', '社会']):
            fresh_only = True
        # 表里"是否限应届毕业生报考"列: 取值可为"是"/"否", 或直接写"2027届高校毕业生"/"应届毕业生"
        ff = (fresh_flag or '').strip()
        if ff and ff not in ('否', '不限', '无', '/'):
            fresh_only = True
        if fresh_only:
            return [], ['排除:仅应届']
    # exclude 党员-required
    if excl.get('exclude_party_required', True):
        if _contains_any(pol, ['中共党员', '党员']) and not _contains_any(pol, ['不限', '无要求', '不限政治面貌']):
            # careful: "中共党员（含预备）" etc -> required
            if '不限' not in pol:
                return [], ['排除:限党员']

    # ---- 户籍 flag (keep, annotate) ----
    hukou_text = junior + grad + rec.get('其他要求', '') + rec.get('岗位名称', '')
    if _contains_any(hukou_text, ['户籍']):
        notes.append('含户籍限制,请人工确认')

    return idents, notes


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

def write_excel(rows_by_identity, path, meta=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    # summary sheet
    ws = wb.active
    ws.title = '汇总'
    ws.append(['身份', '可报岗位数'])
    for k in ('研究生', '本科'):
        ws.append([k, len(rows_by_identity.get(k, []))])
    total = sum(len(v) for v in rows_by_identity.values())
    ws.append(['合计', total])
    if meta:
        ws.append([])
        for k, v in meta.items():
            ws.append([k, str(v)])

    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(color='FFFFFF', bold=True)

    for ident in ('研究生', '本科'):
        data = rows_by_identity.get(ident, [])
        # group by 考区
        by_area = {}
        for r in data:
            by_area.setdefault(r.get('考区') or '未标注', []).append(r)
        for area, recs in sorted(by_area.items(), key=lambda x: -len(x[1])):
            sh = wb.create_sheet(f'{ident}-{area[:18]}')
            sh.append(COLS)
            for c in range(1, len(COLS) + 1):
                cell = sh.cell(row=1, column=c)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(vertical='center')
            for rec in recs:
                sh.append([rec.get(f, '') for f in COLS])
            sh.freeze_panes = 'A2'
            for c in range(1, len(COLS) + 1):
                sh.column_dimensions[get_column_letter(c)].width = 16
            # widen key cols
            for name, w in (('招聘单位', 26), ('专业要求(研究生)', 30),
                            ('专业要求(本科)', 26), ('公告标题', 34), ('公告链接', 40),
                            ('报名截止', 20), ('岗位名称', 22)):
                if name in COLS:
                    sh.column_dimensions[get_column_letter(COLS.index(name) + 1)].width = w

    _ensure_dir(os.path.dirname(path))
    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# source fetching (province adapters)
# ---------------------------------------------------------------------------

def _abs_url(base, href):
    return urllib.parse.urljoin(base, href)


# Guangdong: the verified direct xlsx is a one-off; announcement list needs a
# list-page adapter. We keep a configurable "direct attachments" fallback plus
# a generic list-page scraper driven by config selectors (regex).
def fetch_source(source, log):
    """Return list of announcement dicts: {title,url,attachments:[{url,name}]}."""
    kind = source.get('kind')
    results = []
    if kind == 'direct':
        # source provides direct attachment urls
        for att in source.get('attachments', []):
            results.append({
                'title': source.get('title', att.get('name', '')),
                'url': source.get('page', att['url']),
                'attachments': [att],
            })
        return results

    if kind == 'json':
        # generic JSON-API source: list endpoint returns objects; each item has
        # title/url/date. Config: api_url, page_size_param, pages, or offset.
        # Supported shape: dict with 'articles' (array) each {title, url, date}.
        api_url = source['url']
        pages = int(source.get('pages', 1) or 1)
        page_param = source.get('page_param')  # e.g. "page" -> ?page=N
        offset_param = source.get('offset_param')  # e.g. "offset"
        page_size = int(source.get('page_size', 0) or 0)
        kws = source.get('title_keywords') or []
        texcl = source.get('title_exclude') or []
        seen = set()
        for n in range(pages):
            url = api_url
            q = {}
            if page_param and n > 0:
                q[page_param] = n + 1  # 1-based: page=1 is first page
            if offset_param and page_size:
                q[offset_param] = n * page_size
            if q:
                sep = '&' if ('?' in url) else '?'
                url = url + sep + urllib.parse.urlencode(q)
            log(f'  JSON接口: {url}')
            try:
                raw = http_get(url)
                data = json.loads(_decode_html(raw, source.get('encoding')))
            except Exception as e:  # noqa: BLE001
                log(f'  JSON抓取失败: {e}')
                continue
            arts = data.get('articles') if isinstance(data, dict) else data
            if arts is None and isinstance(data, dict):
                arts = data.get('data', {}).get('articles')
            arts = arts or []
            n_hit = 0
            batch_new = 0
            for a in arts:
                title = (a.get('title') or '').strip()
                link = a.get('url') or a.get('post_url') or ''
                if not title or not link:
                    continue
                full = _abs_url(api_url, link)
                if full in seen:
                    continue
                seen.add(full)
                if kws and not all(k in title for k in kws):
                    continue
                if texcl and any(k in title for k in texcl):
                    continue
                ts = a.get('date') or a.get('first_publish_time')
                results.append({'title': title, 'url': full, 'attachments': None,
                                'date': ts, 'source_meta': {
                                    'region': source.get('region', ''),
                                    'type': source.get('type', ''),
                                }})
                n_hit += 1
                batch_new += 1
            log(f'    本页命中 {n_hit} 条 (共{len(arts)}项)')
            # stop early when the API returns fewer than a page (last page) or
            # when page_size known and short page reached
            if page_size and len(arts) < page_size:
                break
            if not arts:
                break
        return results

    if kind == 'list':
        # fetch listing page(s), extract announcement links by regex
        base_url = source['url']
        enc = source.get('encoding')
        pages = int(source.get('pages', 1) or 1)
        page_pattern = source.get('page_pattern')  # e.g. "index_{n}.html" or "list_{n}.html"
        # page_start: 第2页对应 pattern 里的 n 值。GD多市 index_2.html -> 2(默认);
        # 广西 .shtml 政务站首页无后缀、第2页起 index_1.shtml -> 设 page_start=1。
        page_start = int(source.get('page_start', 2) or 2)
        urls = [base_url]
        if pages > 1 and page_pattern:
            for k in range(pages - 1):
                n = page_start + k
                urls.append(_abs_url(base_url, page_pattern.format(n=n)))
        pattern = source.get('link_pattern', r'<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>')
        url_pat = source.get('url_pattern')
        kw = source.get('title_keyword')
        kws = source.get('title_keywords') or ([] if not kw else [kw])
        texcl = source.get('title_exclude') or []
        seen = set()
        for url in urls:
            log(f'  列表页: {url}')
            try:
                html = _decode_html(http_get(url), enc)
            except Exception as e:  # noqa: BLE001
                log(f'  列表页抓取失败: {e}')
                continue
            n_hit = 0
            # 匹配 <a ...>text</a>; 大小写不敏感(兼容 <A>); 同时抓 title 属性兜底。
            anchor_re = re.compile(
                r'<a\b([^>]*)>(.*?)</a>', re.S | re.I)
            for m in anchor_re.finditer(html):
                attrs, inner = m.group(1), m.group(2)
                hm = re.search(r'href\s*=\s*["\']([^"\']+)["\']', attrs, re.I)
                if not hm:
                    continue
                href = hm.group(1)
                title = re.sub(r'<[^>]+>', '', inner).strip()
                if not title:
                    # 标题可能只在 title="..." 属性里(如惠州 <A title="..">)
                    tm = re.search(r'title\s*=\s*["\']([^"\']+)["\']', attrs, re.I)
                    if tm:
                        title = tm.group(1).strip()
                if not title:
                    continue
                title = title.replace('&nbsp;', ' ').replace('\xa0', ' ').strip()
                full = _abs_url(url, href)
                if full in seen:
                    continue
                if url_pat and not re.search(url_pat, full):
                    continue
                seen.add(full)
                # include: ANY keyword present -> keep (OR 语义, 如 招聘/招录)
                if kws and not any(k in title for k in kws):
                    continue
                # exclude: any keyword present -> drop
                if texcl and any(k in title for k in texcl):
                    continue
                results.append({'title': title, 'url': full, 'attachments': None, 'source_meta': {
                    'region': source.get('region', ''),
                    'type': source.get('type', ''),
                }})
                n_hit += 1
            log(f'    本页命中 {n_hit} 条')
    return results


def _norm_date(raw):
    """把各种写法的日期统一成 'YYYY-MM-DD'；失败返回 ''。"""
    if not raw:
        return ''
    s = str(raw).strip()
    m = re.search(r'(\d{4})\s*[-/年\.]\s*(\d{1,2})\s*[-/月\.]\s*(\d{1,2})', s)
    if m:
        y, mo, d = m.group(1), int(m.group(2)), int(m.group(3))
        try:
            return f'{int(y):04d}-{mo:02d}-{d:02d}'
        except Exception:
            return ''
    return ''


def extract_pub_date(html):
    """从公告页 HTML 里抽取「发布日期」。返回 'YYYY-MM-DD' 或 ''。"""
    if not html:
        return ''
    # 1) meta 标签
    for name in ('PubDate', 'pubdate', 'publishdate', 'PublishDate', 'first_publish_time', 'date', 'publish_time'):
        m = re.search(r'<meta[^>]+name=["\']' + name + r'["\'][^>]*content=["\']([^"\']+)["\']', html, re.I)
        if m:
            d = _norm_date(m.group(1))
            if d:
                return d
        m = re.search(r'<meta[^>]+content=["\']([^"\']+)["\'][^>]*name=["\']' + name + r'["\']', html, re.I)
        if m:
            d = _norm_date(m.group(1))
            if d:
                return d
    # 2) 正文里的「发布日期/发布时间」提示词
    text = re.sub(r'<[^>]+>', ' ', html)
    text = text.replace('&nbsp;', ' ').replace('\xa0', ' ')
    m = re.search(r'(?:发布(?:日期|时间)|发表时间|发布日期|更新日期|发布时间)\s*[:：]?\s*(\d{4}\s*[-/年\.]\s*\d{1,2}\s*[-/月\.]\s*\d{1,2})', text)
    if m:
        d = _norm_date(m.group(1))
        if d:
            return d
    # 3) 页面里出现的第一个完整日期（常见即发布日期，位于标题上方）
    m = re.search(r'(\d{4}\s*[-/年\.]\s*\d{1,2}\s*[-/月\.]\s*\d{1,2})', text)
    if m:
        return _norm_date(m.group(1))
    return ''


def extract_deadline(html, page_text=None):
    """从公告页正文里抽取报名截止时间(或报名时间区间)的文本。
    返回形如 '2026-11-25' 或 '2026-11-19 至 2026-11-25' 的字符串；找不到返回 ''。"""
    r = _extract_deadline_raw(html)
    # 清理 HTML 换行产生的碎片空白, 压缩为单空格
    r = re.sub(r'\s+', ' ', r).strip()
    # 规范化为 YYYY-MM-DD（区间两端都规范）
    if r:
        parts = re.split(r'\s*至\s*', r)
        norm = [_norm_date(p) for p in parts]
        if norm and all(norm):
            r = ' 至 '.join(norm)
        else:
            one = _norm_date(r)
            if one:
                r = one
    return r


def _extract_deadline_raw(html):
    if not html:
        return ''
    # 去标签成纯文本(保留换行)
    text = re.sub(r'<[^>]+>', '\n', html)
    text = text.replace('&nbsp;', ' ').replace('\xa0', ' ')
    text = text.replace('\u3000', ' ').replace('\u2002', ' ')
    text = re.sub(r'[︰︓：]', ':', text)  # 全角/竖排冒号统一为半角
    text = re.sub(r'[ \t\r]+', ' ', text)
    # 把多个连续空白(含标签产生的换行)折叠成一个空格, 避免"2025\n\n年"这种断裂
    text = re.sub(r'\n\s*\n+', '\n', text)
    text = re.sub(r'[ \t]*\n[ \t]*', '\n', text)
    # 修复被HTML标签/空格切碎的数字: "202\n6 年" -> "2026年", "2025\n年" -> "2025年"
    text = re.sub(r'(?<=\d)[\s]+(?=\d)', '', text)
    text = re.sub(r'(?<=\d)[\s]*(?=[年月日])', '', text)
    text = re.sub(r'(?<=[年月日])[\s]+(?=\d)', '', text)
    # 常见"报名时间/报名截止/报名截止时间"等提示词后跟日期区间
    date = r'(?:\d{4}\s*[年\-/\.]\s*\d{1,2}\s*[月\-/\.]\s*\d{1,2}\s*日?|\d{4}-\d{1,2}-\d{1,2})'
    date_noyear = r'(?:\d{1,2}\s*月\s*\d{1,2}\s*日|\d{1,2}[/\-]\d{1,2}|\d{1,2}\s*日)'
    # 报名/截止类提示词后面允许紧跟冒号/为/等字, 或直接接日期
    lead = r'(?:报名(?:截止)?时间|报名截止时间|报名截止|报名期限|报名日期|网上报名时间|网上报名|报名起止|报名)'
    sep = r'[\s:：为是]{0,10}'
    # 时间段内的连接符: "至/到/—/-/~" 之间可能夹着"每天9:00"等, 允许有限噪声
    joiner = r'[^。；;]{0,20}?(?:至|到|—|–|~|-)\s*'
    # 1) 报名时间 + 完整起始日期 + (可选)噪声 + 结束日期(可有/无年份)
    end_alt = r'(?:' + date + r'|' + date_noyear + r')'
    pats = [
        lead + sep + r'(' + date + r')' + joiner + r'(' + end_alt + r')',
        # 无年份区间: "报名日期为11月5日至11月12日"
        lead + sep + r'(' + date_noyear + r')' + joiner + r'(' + end_alt + r')',
        # 只有单日期: "报名时间：2026年11月25日"
        lead + sep + r'(' + date + r')',
        lead + sep + r'(' + date_noyear + r')',
    ]
    def _end_with_context(start, end):
        """若 end 只有'日'没有月份, 用 start 的年月补全, 便于阅读。"""
        if re.fullmatch(r'\d{1,2}\s*日', end.replace(' ', '')):
            mm = re.search(r'(\d{4}\s*年\s*\d{1,2}\s*月|\d{4}-\d{1,2})', start)
            if mm:
                mon = mm.group(1).strip()
                if '年' in mon:
                    return mon + end
                return mon + '-' + end.replace('日', '')
        return end
    for p in pats:
        m = re.search(p, text)
        if m:
            grp = m.groups()
            if len(grp) >= 2 and grp[1]:
                return f'{grp[0]} 至 {_end_with_context(grp[0], grp[1])}'
            return grp[0]
    # 2) 兜底: "应聘人员请于2026年2月2日9:00至2月6日16:00登录...报名" (常见于招聘公告)
    m = re.search(r'(?:请于|应于|须于|于)\s*(' + date + r')' + joiner + r'(' + end_alt + r')', text)
    if m:
        return f'{m.group(1)} 至 {_end_with_context(m.group(1), m.group(2))}'
    # 3) 兜底: "于X月X日前完成报名" / "X月X日前报名" 附近有"报名"
    m = re.search(r'(?:于|在)?\s*(' + date + r')\s*前[^\n。；;]{0,6}报名', text)
    if m:
        return m.group(1)
    m = re.search(r'报名[^\n。；;]{0,20}?(?:于|截至)\s*(' + date + r')', text)
    if m:
        return m.group(1)
    m = re.search(r'(' + date + r')\s*(?:24:?00\s*)?(?:报名)?截止', text)
    if m:
        return m.group(1)
    return ''


def extract_attachments(page_url, log):
    """Fetch an announcement page, find xlsx/docx attachment links, the
    registration deadline AND the publish date. Returns (atts, deadline_str, pub_date)."""
    try:
        html = _decode_html(http_get(page_url))
    except Exception as e:  # noqa: BLE001
        log(f'    附件页抓取失败: {e}')
        return [], '', ''
    deadline = extract_deadline(html)
    pub_date = extract_pub_date(html)
    atts = []
    # 兼容双引号与单引号 href(柳州等 TRS 站用单引号)
    for m in re.finditer(r"<a[^>]+href=[\"']([^\"']+\.(?:xlsx|xls|docx|doc|zip|rar))(?:\?[^\"']*)?[\"'][^>]*>(.*?)</a>",
                         html, re.S | re.I):
        href = m.group(1)
        anchor = re.sub(r'<[^>]+>', '', m.group(2)).strip()
        anchor = anchor.replace('&nbsp;', ' ').replace('\xa0', ' ').strip()
        base_ext = os.path.splitext(urllib.parse.urlparse(href).path)[1] or os.path.splitext(href)[1]
        name = anchor or os.path.basename(href)
        # skip attachments whose anchor is empty/nbsp-only and whose url basename is a
        # meaningless pure number (e.g. 1888957.xlsx) — these are footer/decoration links.
        stem = os.path.splitext(os.path.basename(urllib.parse.urlparse(href).path))[0]
        if not anchor and re.fullmatch(r'\d{4,}', stem or ''):
            continue
        # ensure the name carries the real extension from the URL path
        if base_ext and not name.lower().endswith(base_ext.lower()):
            name = name + base_ext
        atts.append({'url': _abs_url(page_url, href), 'name': name})
    return atts, deadline, pub_date


# ---------------------------------------------------------------------------
# orchestration
# ---------------------------------------------------------------------------

def _job_key(r):
    """Stable identity of a job row, used to detect 'newly seen' jobs."""
    code = (r.get('岗位代码') or '').strip()
    unit = (r.get('招聘单位') or '').strip()
    name = (r.get('岗位名称') or '').strip()
    area = (r.get('考区') or '').strip()
    if code:
        return f'{area}|{code}|{unit}|{name}'
    return f'{area}|{unit}|{name}|{r.get("学历要求","")}'


def _load_seen(path):
    try:
        with open(path, 'r', encoding='utf-8') as f:
            d = json.load(f)
        return {
            'announcements': set(d.get('announcements', [])),
            'jobs': set(d.get('jobs', [])),
        }
    except Exception:
        return {'announcements': set(), 'jobs': set()}


def _save_seen(path, seen):
    tmp = {
        'updatedAt': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'announcements': sorted(seen['announcements']),
        'jobs': sorted(seen['jobs']),
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(tmp, f, ensure_ascii=False, indent=1)


def _collect_rows(sources, label_fn, max_announce, log, skip_ann_urls=None, window=None):
    """Fetch+parse all sources. Returns (all_rows, seen_ann_urls, new_anns).
    skip_ann_urls: set of announcement urls already processed (incremental).
    window: dict {'start': 'YYYY-MM-DD'|'', 'end': 'YYYY-MM-DD'|''} 按公告发布日期过滤；
            发布日不明的公告保留（不因无法判断而误删）。"""
    skip_ann_urls = skip_ann_urls or set()
    window = window or {}
    wstart = (window.get('start') or '').strip()
    wend = (window.get('end') or '').strip()
    all_rows = []
    seen_ann = set()
    new_anns = []
    for src in sources:
        if not src.get('enabled', True):
            continue
        log(f'- 来源: {src.get("name", src.get("id"))}')
        label = label_fn(src)
        announcements = fetch_source(src, log)
        if max_announce and len(announcements) > max_announce:
            announcements = announcements[:max_announce]
        log(f'    发现 {len(announcements)} 条公告')
        for ann in announcements:
            if ann['url'] in skip_ann_urls:
                log(f'    [{ann["title"][:30]}] 已处理过,跳过')
                continue
            # 优先用列表页给的日期(JSON源已有 date)；否则进详情页时抽取发布日期
            pub = _norm_date(ann.get('date') or '') or (ann.get('pub_date') or '')
            atts = ann.get('attachments')
            deadline = ann.get('deadline', '')
            if atts is None or not pub:
                atts2, fetched_deadline, fetched_pub = extract_attachments(ann['url'], log)
                if atts is None:
                    atts = atts2
                if fetched_deadline:
                    deadline = fetched_deadline
                if not pub and fetched_pub:
                    pub = fetched_pub
            ann['pub_date'] = pub
            # 时间范围过滤：已知发布日且在范围外的公告，跳过（省去下载解析）
            if pub and (wstart or wend):
                if wstart and pub < wstart:
                    log(f'    [{ann["title"][:30]}] 发布于 {pub}，早于起始 {wstart}，跳过')
                    continue
                if wend and pub > wend:
                    log(f'    [{ann["title"][:30]}] 发布于 {pub}，晚于结束 {wend}，跳过')
                    continue
            if not deadline:
                log(f'    [{ann["title"][:30]}] 报名截止未识别')
            ann['deadline'] = deadline
            if not atts:
                log(f'    [{ann["title"][:30]}] 无附件,跳过')
                continue
            got = False
            for att in atts:
                try:
                    # 跳过明显非岗位表的附件(报名表/承诺书/专业目录/大纲/委托函等),
                    # 避免无谓下载拖慢速度与产生0行。
                    skip_kw = ('报名表', '报名登记表', '报名信息表', '专业目录', '学科专业',
                               '大纲', '同意报考', '委托函', '承诺书', '诚信', '准考证',
                               '咨询电话', '参考目录')
                    if any(k in att['name'] for k in skip_kw):
                        log(f'    跳过无关附件: {att["name"][:40]}')
                        continue
                    log(f'    下载: {att["name"][:40]}')
                    data = http_get_cached(att['url'], timeout=90)
                    rows = parse_attachment(data, att['name'], label, ann)
                    log(f'      -> {len(rows)} 行')
                    all_rows.extend(rows)
                    if rows:
                        got = True
                except Exception as e:  # noqa: BLE001
                    log(f'      下载/解析失败: {e}')
            seen_ann.add(ann['url'])
            if got:
                new_anns.append({'title': ann['title'], 'url': ann['url'],
                                 'region': src.get('region', ''),
                                 'type': src.get('type', ''),
                                 'pub_date': pub})
    return all_rows, seen_ann, new_anns


def _dedup_rows(all_rows, log):
    seen = set()
    deduped = []
    for r in all_rows:
        key = (r.get('岗位代码') or '', r.get('招聘单位') or '',
               r.get('岗位名称') or '', r.get('考区') or '')
        if key == ('', '', '', ''):
            key = tuple(r.get(f, '') for f in COLS[:8])
        if key in seen:
            continue
        seen.add(key)
        deduped.append(r)
    log(f'[jobhunt] 去重后: {len(deduped)}')
    return deduped


def _filter_sources(sources, cities):
    """按「城市范围」筛选信息源。cities 为空/None -> 全部；否则只保留 city 命中且同省城的源。
    支持粗粒度省级名：选了 '广东' 则含广东所有源；选了 '广州' 只含广州源。"""
    if not cities:
        return sources
    cities = [str(c).strip() for c in cities if str(c).strip()]
    if not cities:
        return sources
    picked = []
    for s in sources:
        city = str(s.get('city', ''))
        region = str(s.get('region', ''))
        # 命中条件：城市名相等，或选了省级(region)涵盖该源，或选'全国'/'不限'
        hit = (city in cities or region in cities or '全国' in cities or '不限' in cities
               or any(c == city or c == region or city.startswith(c) or region.startswith(c)
                      for c in cities))
        if hit:
            picked.append(s)
    return picked


def _degree_allows(ident, degrees):
    """学历筛选：degrees 为集合，可含 '研究生'/'本科'。空 -> 两者都要。"""
    if not degrees:
        return True
    return ident in degrees


def _match_rows(deduped, profile, log):
    by_identity = {'研究生': [], '本科': []}
    excluded = 0
    for r in deduped:
        # 考区兜底: 单招表常无"考区"列, 用省份(数据来源前缀)填充, 避免归到 None/未标注
        if not (r.get('考区') or '').strip():
            src = (r.get('数据来源') or '')
            prov = src.split('-')[0].strip() if '-' in src else ''
            r['考区'] = prov or '未标注'
        idents, notes = match_row(r, profile)
        if not idents:
            excluded += 1
            continue
        r['身份匹配'] = '/'.join(idents)
        r['备注'] = '；'.join(notes)
        for ident in idents:
            by_identity[ident].append(r)
    log(f'[jobhunt] 匹配: 研究生 {len(by_identity["研究生"])} / '
        f'本科 {len(by_identity["本科"])} (排除 {excluded})')
    return by_identity, excluded


def run(config, log=print):
    """Main entry. config is the full plugin config dict."""
    profile = config.get('profile') or {}
    profile['_expand_enabled'] = bool(config.get('expandMajors'))
    sources = config.get('sources') or []
    # 城市范围筛选（可选）
    cities = config.get('cities') or []
    sources = _filter_sources(sources, cities)
    if cities:
        log(f'[jobhunt] 城市范围筛选：{"、".join(str(c) for c in cities)} -> 剩 {len(sources)} 个来源')
    # 学历筛选（可选：['研究生'] / ['本科'] / 两者）
    degrees = config.get('degrees') or []
    # 时间范围（按公告发布日期过滤；为空=不限）
    window = {'start': (config.get('dateFrom') or '').strip(),
              'end': (config.get('dateTo') or '').strip()}
    if window['start'] or window['end']:
        log(f'[jobhunt] 发布日期范围：{window["start"] or "(不限)"} ~ {window["end"] or "(不限)"}')
    max_announce = int(config.get('maxAnnouncements') or 40)
    out_dir = config.get('outputDir') or os.path.join(DATA_DIR, 'output')
    _ensure_dir(out_dir)

    log(f'[jobhunt] 开始抓取，来源 {len(sources)} 个，身份={list((profile or {}).keys())}')

    def label_fn(src):
        region = src.get('region', '')
        typ = src.get('type', '')
        return '-'.join([x for x in [region, typ] if x]) or src.get('name', '')

    all_rows, seen_ann, _new = _collect_rows(sources, label_fn, max_announce, log, window=window)
    log(f'[jobhunt] 原始岗位行: {len(all_rows)}')
    deduped = _dedup_rows(all_rows, log)
    by_identity, excluded = _match_rows(deduped, profile, log)
    # 学历筛选：只保留用户选择的身份
    if degrees:
        by_identity = {k: v for k, v in by_identity.items() if _degree_allows(k, degrees)}
        log(f'[jobhunt] 学历筛选 {degrees} -> 研究生 {len(by_identity.get("研究生", []))} / 本科 {len(by_identity.get("本科", []))}')

    # 全量模式也把本次抓到的公告与岗位写入 seen.json, 作为基线;
    # 这样之后的增量运行只报告真正的「新」岗位, 不会把这次全量的都当新增重推。
    seen_path = config.get('seenPath') or os.path.join(DATA_DIR, 'seen.json')
    seen = _load_seen(seen_path)
    seen['announcements'] |= seen_ann
    seen['jobs'] |= set(_job_key(r) for ident in ('研究生', '本科')
                        for r in by_identity.get(ident, []))
    _save_seen(seen_path, seen)
    log(f'[jobhunt] 已更新基线 seen.json: 公告 {len(seen["announcements"])} / 岗位 {len(seen["jobs"])}')

    stamp = datetime.now().strftime('%Y%m%d_%H%M')
    out_path = os.path.join(out_dir, f'考公岗位_{stamp}.xlsx')
    meta = {
        '生成时间': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        '原始行数': len(all_rows),
        '去重后': len(deduped),
        '排除行数': excluded,
        '来源数': len([s for s in sources if s.get('enabled', True)]),
    }
    write_excel(by_identity, out_path, meta)
    log(f'[jobhunt] 已输出: {out_path}')

    return {
        'ok': True,
        'outputPath': out_path,
        'counts': {
            'raw': len(all_rows),
            'deduped': len(deduped),
            'graduate': len(by_identity.get('研究生', [])),
            'undergrad': len(by_identity.get('本科', [])),
            'excluded': excluded,
        },
    }



def run_incremental(config, log=print):
    """增量模式：只报告「从未见过、且符合双身份」的新岗位。

    - 已处理过的公告 URL 直接跳过（省去重复下载解析）
    - 结果按岗位唯一键 seen.json['jobs'] 去重，只留新增
    - 有新岗位 -> 生成「今日新增」Excel + HTML 简报，并更新 seen.json
    - 无新岗位 -> 不产出文件（newCount=0），调用方据此决定是否推送
    """
    profile = config.get('profile') or {}
    profile['_expand_enabled'] = bool(config.get('expandMajors'))
    sources = config.get('sources') or []
    cities = config.get('cities') or []
    sources = _filter_sources(sources, cities)
    if cities:
        log(f'[jobhunt-inc] 城市范围筛选：{"、".join(str(c) for c in cities)} -> 剩 {len(sources)} 个来源')
    degrees = config.get('degrees') or []
    window = {'start': (config.get('dateFrom') or '').strip(),
              'end': (config.get('dateTo') or '').strip()}
    if window['start'] or window['end']:
        log(f'[jobhunt-inc] 发布日期范围：{window["start"] or "(不限)"} ~ {window["end"] or "(不限)"}')
    max_announce = int(config.get('maxAnnouncements') or 40)
    out_dir = config.get('outputDir') or os.path.join(DATA_DIR, 'output')
    _ensure_dir(out_dir)
    seen_path = config.get('seenPath') or os.path.join(DATA_DIR, 'seen.json')
    seen = _load_seen(seen_path)

    log(f'[jobhunt-inc] 增量抓取，来源 {len(sources)} 个，'
        f'已见公告 {len(seen["announcements"])} / 已见岗位 {len(seen["jobs"])}')

    def label_fn(src):
        region = src.get('region', '')
        typ = src.get('type', '')
        return '-'.join([x for x in [region, typ] if x]) or src.get('name', '')

    all_rows, seen_ann, new_anns = _collect_rows(
        sources, label_fn, max_announce, log, skip_ann_urls=seen['announcements'], window=window)
    deduped = _dedup_rows(all_rows, log)
    by_identity, excluded = _match_rows(deduped, profile, log)
    if degrees:
        by_identity = {k: v for k, v in by_identity.items() if _degree_allows(k, degrees)}

    # 只保留真正「新增」的岗位（按岗位唯一键）
    new_by_identity = {'研究生': [], '本科': []}
    new_job_keys = set()
    for ident, rows in by_identity.items():
        for r in rows:
            k = _job_key(r)
            if k in seen['jobs']:
                continue
            new_by_identity[ident].append(r)
            new_job_keys.add(k)

    new_total = len(set(_job_key(r) for ident in new_by_identity
                        for r in new_by_identity[ident]))
    log(f'[jobhunt-inc] 新增可报岗位: 研究生 {len(new_by_identity["研究生"])} / '
        f'本科 {len(new_by_identity["本科"])}（去重后 {new_total} 个新岗位）')

    # 更新 seen（无论有无新增，都记录本次已抓过的公告，避免下次重抓）
    seen['announcements'] |= seen_ann
    seen['jobs'] |= new_job_keys
    _save_seen(seen_path, seen)

    result = {
        'ok': True,
        'mode': 'incremental',
        'newCount': new_total,
        'newAnnouncements': len(new_anns),
        'counts': {
            'raw': len(all_rows),
            'deduped': len(deduped),
            'newGraduate': len(new_by_identity['研究生']),
            'newUndergrad': len(new_by_identity['本科']),
            'excluded': excluded,
        },
        'outputPath': '',
        'briefingPath': '',
    }

    if new_total == 0:
        log('[jobhunt-inc] 无新增岗位，不生成文件、不推送。')
        return result

    stamp = datetime.now().strftime('%Y%m%d_%H%M')
    xlsx_path = os.path.join(out_dir, f'新增岗位_{stamp}.xlsx')
    meta = {
        '生成时间': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        '模式': '增量',
        '本次新公告数': len(new_anns),
        '新增可报岗位': new_total,
        '排除行数': excluded,
    }
    write_excel(new_by_identity, xlsx_path, meta)
    log(f'[jobhunt-inc] 已输出新增Excel: {xlsx_path}')

    html_path = os.path.join(out_dir, f'今日新增_{stamp}.html')
    _write_briefing_html(html_path, new_by_identity, new_anns, meta)
    log(f'[jobhunt-inc] 已生成简报: {html_path}')

    # 稳定别名，方便固定路径打开/被其它程序读取
    try:
        import shutil
        shutil.copyfile(xlsx_path, os.path.join(out_dir, '最新新增岗位.xlsx'))
        shutil.copyfile(html_path, os.path.join(out_dir, '今日新增岗位简报.html'))
    except Exception:
        pass

    result['outputPath'] = xlsx_path
    result['briefingPath'] = html_path
    return result


def _write_briefing_html(path, by_identity, new_anns, meta):
    """极简 HTML 简报：列出本次新增的可报岗位。"""
    import html as _html
    rows_g = by_identity.get('研究生', [])
    rows_b = by_identity.get('本科', [])
    cols = ['考区', '招聘单位', '岗位名称', '学历要求', '学位要求',
            '专业要求(研究生)', '专业要求(本科)', '聘用人数', '报名截止', '公告标题', '公告链接']

    def table(rows):
        if not rows:
            return '<p style="color:#888">（本轮无）</p>'
        head = ''.join(f'<th>{_html.escape(c)}</th>' for c in cols)
        body = []
        for r in rows:
            tds = []
            for c in cols:
                v = r.get(c, '')
                v = str(v) if v is not None else ''
                if c == '公告链接' and v:
                    tds.append(f'<td><a href="{_html.escape(v)}" target="_blank">打开公告</a></td>')
                else:
                    tds.append(f'<td>{_html.escape(v)}</td>')
            body.append('<tr>' + ''.join(tds) + '</tr>')
        return (f'<table><thead><tr>{head}</tr></thead>'
                f'<tbody>{"".join(body)}</tbody></table>')

    ann_html = ''.join(
        f'<li><a href="{_html.escape(a["url"])}" target="_blank">{_html.escape(a["title"])}</a> '
        f'<span style="color:#888">[{_html.escape(a.get("region",""))}-{_html.escape(a.get("type",""))}]</span></li>'
        for a in new_anns) or '<li>（无）</li>'

    doc = f'''<!doctype html><html><head><meta charset="utf-8">
<title>考公岗位·今日新增</title>
<style>
body{{font-family:-apple-system,"Microsoft YaHei",sans-serif;margin:24px;color:#222}}
h1{{font-size:20px}} h2{{font-size:16px;margin-top:24px;border-left:4px solid #1F4E78;padding-left:8px}}
table{{border-collapse:collapse;width:100%;font-size:12px;margin-top:8px}}
th,td{{border:1px solid #ddd;padding:4px 6px;text-align:left;vertical-align:top}}
th{{background:#1F4E78;color:#fff}} tr:nth-child(even){{background:#f7f9fc}}
.meta{{color:#666;font-size:12px}}
</style></head><body>
<h1>考公考编 · 今日新增可报岗位</h1>
<p class="meta">生成时间：{_html.escape(str(meta.get('生成时间','')))}　
新增公告 {meta.get('本次新公告数',0)} 条　新增可报岗位 {meta.get('新增可报岗位',0)} 个</p>
<h2>本轮抓到的公告</h2><ul>{ann_html}</ul>
<h2>研究生身份（{len(rows_g)}）</h2>{table(rows_g)}
<h2>本科身份（{len(rows_b)}）</h2>{table(rows_b)}
</body></html>'''
    with open(path, 'w', encoding='utf-8') as f:
        f.write(doc)


if __name__ == '__main__':
    # CLI: python core.py <config.json> [--incremental]
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    incremental = '--incremental' in sys.argv
    cfg_path = args[0] if args else os.path.join(DATA_DIR, 'config.json')
    with open(cfg_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    res = run_incremental(cfg) if incremental else run(cfg)
    print(json.dumps(res, ensure_ascii=False, indent=2))

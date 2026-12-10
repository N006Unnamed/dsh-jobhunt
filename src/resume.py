# -*- coding: utf-8 -*-
"""
resume.py — 把上传的简历解析成「报岗画像草案」。

输入: 一个 JSON 文件 {"text": "...", "base64": "...", "filename": "xxx.pdf"}
输出: 打印一段 JSON（stdout），形如
  { "ok": true, "degree": "硕士", "majors": ["人工智能", ...],
    "undergrad_majors": [...], "years": ["2017.09-2021.06", ...], "raw_head": "..." }

策略:
  - 优先用正文 text；否则按 filename 后缀解析 base64 字节
    (docx -> python-docx；pdf -> 可选 pdfminer/PyPDF2，没有则提示用户手填)
  - 从文本里正则抽取学历、专业关键词、时间段
  - 只给「草案」，最终以设置面板里用户确认/编辑为准（绝不写死简历）
"""
import sys
import json
import re
import base64
import io

MAJOR_VOCAB = [
    '人工智能', '计算机科学与技术', '软件工程', '电子信息', '网络工程', '信息安全',
    '数据科学与大数据技术', '智能科学与技术', '自动化', '通信工程', '数学',
    '统计学', '控制科学与工程', '信息与通信工程', '计算机技术', '模式识别',
]


def extract_text_from_docx(data):
    try:
        import docx
        d = docx.Document(io.BytesIO(data))
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                parts.append(' '.join(c.text for c in row.cells))
        return '\n'.join(parts)
    except Exception as e:  # noqa: BLE001
        return f'__ERR__ docx: {e}'


def extract_text_from_pdf(data):
    # try pdfminer.six
    try:
        from pdfminer.high_level import extract_text as _pt
        return _pt(io.BytesIO(data))
    except Exception:
        pass
    try:
        import PyPDF2
        r = PyPDF2.PdfReader(io.BytesIO(data))
        return '\n'.join((p.extract_text() or '') for p in r.pages)
    except Exception as e:  # noqa: BLE001
        return f'__ERR__ pdf: {e}'


def parse(text, filename):
    info = {'ok': True, 'degree': '', 'majors': [], 'undergrad_majors': [],
            'periods': [], 'raw_head': '', 'note': ''}

    low = (filename or '').lower()
    # 学历判断
    if re.search(r'硕士|研究生|master|M\.?S', text, re.I):
        info['degree'] = '硕士'
    elif re.search(r'博士|phd|doctor', text, re.I):
        info['degree'] = '博士'
    elif re.search(r'本科|学士|bachelor|B\.?S', text, re.I):
        info['degree'] = '本科'

    # 专业词汇
    found = []
    for m in MAJOR_VOCAB:
        if m in text:
            found.append(m)
    # 人工智能优先
    if '人工智能' in found:
        info['majors'] = ['人工智能']
    else:
        info['majors'] = found[:3]
    # 本科专业（另一个候选，疑似本科阶段）
    others = [m for m in found if m not in info['majors']]
    info['undergrad_majors'] = others[:3]

    # 时间段
    info['periods'] = re.findall(r'20\d{2}[.\-/年]\s*\d{1,2}?\s*[月.\-/]?\s*[-–—至~]\s*20\d{2}[.\-/年]\s*\d{1,2}?', text)[:6]
    info['raw_head'] = text[:400].strip()

    if not found and not info['degree']:
        info['note'] = '未自动识别到学历/专业，请在面板中手动填写。'
    return info


def main():
    path = sys.argv[1]
    with open(path, 'r', encoding='utf-8') as f:
        payload = json.load(f)

    text = payload.get('text') or ''
    filename = payload.get('filename') or ''
    b64 = payload.get('base64') or ''

    if not text and b64:
        try:
            data = base64.b64decode(b64.split(',')[-1])
        except Exception as e:  # noqa: BLE001
            print(json.dumps({'ok': False, 'error': f'base64 解码失败: {e}'}, ensure_ascii=False))
            return
        low = filename.lower()
        if low.endswith('.docx') or data[:2] == b'PK':
            text = extract_text_from_docx(data)
        elif low.endswith('.pdf') or data[:4] == b'%PDF':
            text = extract_text_from_pdf(data)
        else:
            try:
                text = data.decode('utf-8', 'ignore')
            except Exception:
                text = ''

    res = parse(text, filename)
    if isinstance(text, str) and text.startswith('__ERR__'):
        res['ok'] = False
        res['note'] = f'文件解析失败（{text}）。请把简历关键信息直接填到面板，或上传 .docx/纯文本。'
    print(json.dumps(res, ensure_ascii=False))


if __name__ == '__main__':
    main()

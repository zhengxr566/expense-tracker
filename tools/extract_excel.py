"""记账.xlsx → tools/raw.json（输入值 + Excel 计算出的余额，用于校验）

用法:  python tools/extract_excel.py 记账.xlsx
然后:  node tools/build_data.js   → data/my-data.json（在网页里「导入」）
生成的 JSON 含个人数据，已在 .gitignore 中排除，不会上传到 GitHub。
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent

# 行号 → 项目 key
SHEET1 = {  # '2025.10_2026.03'  G..X = 2025-10 .. 2027-03
    'first_col': 7, 'last_col': 24, 'start': '2025-10',
    'rows': {
        8: 'age', 9: 'edu', 10: 'duty', 11: 'skill', 12: 'overtime', 13: 'adjust_in', 14: 'bonus',
        15: 'tax', 16: 'social', 17: 'union', 18: 'commute', 19: 'mizuho_in', 20: 'mizuho',
        21: 'nisa_t', 22: 'nisa_g',
        24: 'aeon_total', 25: 'aeon_mobile', 26: 'aeon_youtube', 27: 'aeon_electric', 28: 'aeon_gas',
        29: 'aeon_internet', 30: 'aeon_fit365', 31: 'aeon_sub', 32: 'aeon_sub', 33: 'aeon_amazon', 34: 'aeon_car',
        37: 'seven_total', 38: 'seven_internet', 39: 'seven_electric', 40: 'seven_gas',
        44: 'rent', 47: 'water', 51: 'bank_sub',
        55: 'master', 58: 'vpass', 59: 'paypay', 60: 'cash', 61: 'jcb', 62: 'hu', 63: 'car', 64: 'other',
        70: 'profit',
    },
    'base_row': 7,
    'check': {66: 'remain', 67: 'mizuhoBal', 68: 'nisaP', 69: 'nisaV', 74: 'huBal'},
    'nisa_adj_zero': True,
}
SHEET2 = {  # '2026.4_2027.3'  G.. = 2027-04 ..
    'first_col': 7, 'last_col': None, 'start': '2027-04',
    'rows': {
        8: 'age', 9: 'edu', 10: 'duty', 11: 'skill', 12: 'overtime', 13: 'adjust_in', 14: 'bonus', 15: 'perf',
        16: 'tax', 17: 'social', 18: 'union', 19: 'commute',
        22: 'aeon_total', 23: 'aeon_mobile', 24: 'aeon_youtube', 25: 'aeon_electric', 26: 'aeon_gas',
        27: 'aeon_internet', 28: 'aeon_fit365', 31: 'seven_total',
        35: 'rent', 38: 'water', 42: 'bank_sub',
        45: 'master', 48: 'paypay', 49: 'cash', 50: 'living_adjust', 51: 'jcb', 52: 'hu', 53: 'car', 54: 'other',
        55: 'mizuho', 58: 'nisa_t', 59: 'nisa_g', 60: 'nisa_adj', 67: 'profit',
    },
    'base_row': None,
    'check': {63: 'remain', 64: 'mizuhoBal', 65: 'nisaP', 66: 'nisaV', 71: 'huBal'},
    'nisa_adj_zero': False,
}


def ym_add(ym, d):
    y, m = map(int, ym.split('-'))
    t = y * 12 + (m - 1) + d
    return f'{t // 12}-{t % 12 + 1:02d}'


def clean_comment(text):
    lines = [ln for ln in text.splitlines()]
    out = []
    for ln in lines:
        s = ln.strip()
        if not s or s.startswith('======') or s.startswith('ID#') or s.startswith('tc={'):
            continue
        if re.search(r'\(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\)\s*$', s):  # "Name (date)" header
            continue
        if re.match(r'^[^:：]{1,30}:$', s):  # "Name:" header
            continue
        if s.startswith('[Threaded comment]') or s.startswith('Your version of Excel') or s.startswith('Comment:') or s.startswith('Reply:'):
            continue
        out.append(s)
    return ' / '.join(out)


def num(x):
    return float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def extract(wb_f, wb_v, name, spec):
    wsf, wsv = wb_f[name], wb_v[name]
    last = spec['last_col'] or wsf.max_column
    months = {}
    for col in range(spec['first_col'], last + 1):
        ym = ym_add(spec['start'], col - spec['first_col'])
        v, notes, excel = {}, {}, {}
        for row, key in spec['rows'].items():
            cf = wsf.cell(row, col)
            val = num(wsv.cell(row, col).value)
            is_formula = isinstance(cf.value, str) and cf.value.startswith('=')
            # 自动计算项目：公式 → 留空（由引擎计算）
            if key in ('profit', 'nisa_adj') and is_formula:
                val = None
            if val is not None and val != 0:
                v[key] = v.get(key, 0) + val
            if cf.comment:
                t = clean_comment(cf.comment.text)
                if t:
                    notes[key] = (notes.get(key, '') + ' / ' + t).strip(' /')
        if spec['base_row']:
            cf = wsf.cell(spec['base_row'], col)
            if not (isinstance(cf.value, str) and cf.value.startswith('=')):
                val = num(wsv.cell(spec['base_row'], col).value)
                if val:
                    v['base_other'] = val
        if spec['nisa_adj_zero']:
            v['nisa_adj'] = 0
        for row, key in spec['check'].items():
            excel[key] = num(wsv.cell(row, col).value)
            if wsf.cell(row, col).comment:
                t = clean_comment(wsf.cell(row, col).comment.text)
                ovk = {'remain': 'ov_remain', 'mizuhoBal': 'ov_mizuho', 'nisaP': 'ov_nisaP', 'nisaV': 'ov_nisaV', 'huBal': 'ov_hu'}[key]
                if t:
                    notes[ovk] = t
        months[ym] = {'v': v, 'notes': notes, 'excel': excel}
    return months


def main():
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / '记账.xlsx'
    wb_f = openpyxl.load_workbook(src)
    wb_v = openpyxl.load_workbook(src, data_only=True)
    names = wb_f.sheetnames
    months = {}
    months.update(extract(wb_f, wb_v, names[0], SHEET1))
    months.update(extract(wb_f, wb_v, names[1], SHEET2))
    start_remain = num(wb_v[names[0]].cell(3, 7).value) or 0
    out = {'startRemain': start_remain, 'months': months}
    dst = ROOT / 'tools' / 'raw.json'
    dst.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding='utf-8')
    print(f'{len(months)} months → {dst}')


if __name__ == '__main__':
    main()

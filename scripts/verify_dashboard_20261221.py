#!/usr/bin/env python3
"""看板「当月顾问销售情况」区块交叉校验（2026-12-21 新增）

独立于 build_dashboard.py，直接从源表复算：
  1) MC_DATA 各月 × 各顾问的订单/营收/客户/客单价/占比/单客价值/主力产品
  2) 月份下拉选项、默认选中月、首屏表格行、汇总 chips、未开单顾问名单
"""
import re
import os
import json
from collections import defaultdict, Counter
from datetime import datetime

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = '/Users/SaciNa/Documents/臻选&芥子/臻选私域/三诺&华大成交用户清单.xlsx'
CACHE = os.path.join(ROOT, 'base_data_cache.json')
HTML = os.path.join(ROOT, '三诺华大数据看板.html')

PASS = FAIL = 0


def chk(name, ok, detail=''):
    global PASS, FAIL
    if ok:
        PASS += 1
        print('  PASS  %s' % name)
    else:
        FAIL += 1
        print('  FAIL  %s  %s' % (name, detail))


def clean_str(v):
    if v is None:
        return ''
    return ' '.join(str(v).replace('　', ' ').split())


def simplify_product(name):
    """复刻 build_dashboard.py 的 simplify_product（顺序一致）"""
    name = str(name)
    if '镜脂·轻+镜脂·阻' in name or '管理套组' in name:
        return '镜脂套组（轻+阻）'
    if ('轻路' in name and ('镜脂' in name or '镜脂阻' in name)):
        return '轻路+镜脂阻（合并）'
    if '镜脂·轻' in name:
        return '镜脂·轻（单品）'
    if '镜脂·阻' in name or '镜脂*阻' in name:
        return '镜脂·阻（单品）'
    if '益衡' in name:
        return '益衡+轻路套组'
    if '轻路' in name:
        return '轻路'
    if '益净' in name:
        return '益净'
    if '益休' in name:
        return '益休'
    if '益畅' in name:
        return '益畅'
    if '畅青' in name:
        return '畅青'
    if '益家人' in name:
        return '益家人'
    return '其他'


# ---------- 源表读取 ----------
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb.active
raw = list(ws.iter_rows(values_only=True))
hdr = [clean_str(c) for c in raw[0]]


def find_col(*aliases):
    for a in aliases:
        if a in hdr:
            return hdr.index(a)
    raise KeyError('col not found: %s' % (aliases,))


C_SALES = find_col('销售', '销售顾问', '顾问')
C_TIME = find_col('下单时间', '下单日期', '时间')
C_PROD = find_col('产品名称', '商品名称', '产品')
C_AMT = find_col('产品价格', '金额', '实付金额')
C_PHONE = find_col('手机', '手机号', '联系电话', '电话')


def cell(row, i):
    v = row[i]
    return v if v is not None else ''


rows = []
for row in raw[1:]:
    if cell(row, C_PROD) is None and cell(row, C_AMT) is None:
        continue
    amount = cell(row, C_AMT)
    try:
        amount = float(amount) if amount not in (None, '') else 0.0
    except (TypeError, ValueError):
        amount = 0.0
    t_raw = cell(row, C_TIME)
    if isinstance(t_raw, datetime):
        date = t_raw.date()
    else:
        s = str(t_raw).replace('下单时间：', '').strip()
        try:
            date = datetime.strptime(s, '%Y-%m-%d %H:%M:%S').date()
        except Exception:
            date = 'unknown'
    rows.append({
        'sales': clean_str(cell(row, C_SALES)) or '未知',
        'amount': amount,
        'phone': clean_str(cell(row, C_PHONE)),
        'date': date,
        'category': simplify_product(clean_str(cell(row, C_PROD))),
    })

# ---------- 复算：月 × 顾问 ----------
ma = defaultdict(lambda: defaultdict(
    lambda: {'orders': 0, 'revenue': 0.0, 'customers': set(), 'products': Counter()}))
m_cust = defaultdict(set)
all_sales = set()
for r in rows:
    all_sales.add(r['sales'])
    if r['date'] == 'unknown':
        continue
    m = str(r['date'])[:7]
    st = ma[m][r['sales']]
    st['orders'] += 1
    st['revenue'] += r['amount']
    st['customers'].add(r['phone'])
    st['products'][r['category']] += 1
    m_cust[m].add(r['phone'])

base_data = json.load(open(CACHE, encoding='utf-8'))
months = sorted(ma.keys())

exp = {}
for m in months:
    tot_rev = sum(s['revenue'] for s in ma[m].values())
    items = []
    for name, s in sorted(ma[m].items(), key=lambda x: (-x[1]['revenue'], x[0])):
        base = base_data.get(name, {}).get('base', 0)
        items.append({
            'name': name,
            'orders': s['orders'],
            'revenue': round(s['revenue'], 2),
            'customers': len(s['customers']),
            'asp': round(s['revenue'] / s['orders'], 2) if s['orders'] else 0,
            'share': round(s['revenue'] / tot_rev * 100, 1) if tot_rev else 0,
            'vpc': round(s['revenue'] / base, 1) if base else 0,
            'top': s['products'].most_common(1)[0][0] if s['products'] else '—',
        })
    exp[m] = {
        'orders': sum(i['orders'] for i in items),
        'revenue': round(sum(i['revenue'] for i in items), 2),
        'customers': len(m_cust.get(m, set())),
        'items': items,
    }

today_m = datetime.now().strftime('%Y-%m')
cur_m = today_m if today_m in months else months[-1]
print('源表复算: %d 单 | 有数据月份 %s | 当月 %s' % (len(rows), ','.join(months), cur_m))

# ---------- 解析 HTML ----------
html = open(HTML, encoding='utf-8').read()

mm = re.search(r'const MC_DATA = (\{.*?\});\n', html, re.S)
if not mm:
    print('\n=== 当月顾问销售情况 ===')
    chk('MC_DATA 存在', False)
    raise SystemExit(1)
got = json.loads(mm.group(1))

print('\n=== 当月顾问销售情况 ===')
chk('MC_DATA 存在且可解析', True)
chk('月份集合一致', sorted(got.keys()) == months,
    'got=%s exp=%s' % (sorted(got.keys()), months))

opts = re.findall(r'<option value="(\d{4}-\d{2})"( selected)?>', html)
chk('下拉选项数量', len(opts) == len(months), 'got=%d exp=%d' % (len(opts), len(months)))
chk('下拉选项值顺序', [o[0] for o in opts] == months,
    'got=%s' % [o[0] for o in opts])
chk('默认选中为当月', any(o[0] == cur_m and o[1] for o in opts),
    'cur=%s opts=%s' % (cur_m, opts))

# 每月逐顾问核对
for m in months:
    g = got.get(m, {})
    e = exp[m]
    chk('%s 月度合计订单' % m, g.get('orders') == e['orders'],
        'got=%s exp=%s' % (g.get('orders'), e['orders']))
    chk('%s 月度合计营收' % m, abs((g.get('revenue') or 0) - e['revenue']) < 0.02,
        'got=%s exp=%s' % (g.get('revenue'), e['revenue']))
    chk('%s 月度成交客户' % m, g.get('customers') == e['customers'],
        'got=%s exp=%s' % (g.get('customers'), e['customers']))
    gi = g.get('items', [])
    chk('%s 顾问条数' % m, len(gi) == len(e['items']),
        'got=%s exp=%s' % ([i['name'] for i in gi], [i['name'] for i in e['items']]))
    for a, b in zip(gi, e['items']):
        tag = '%s %s' % (m, b['name'])
        chk('%s 订单' % tag, a['orders'] == b['orders'], 'got=%s exp=%s' % (a['orders'], b['orders']))
        chk('%s 营收' % tag, abs(a['revenue'] - b['revenue']) < 0.02,
            'got=%s exp=%s' % (a['revenue'], b['revenue']))
        chk('%s 成交客户' % tag, a['customers'] == b['customers'],
            'got=%s exp=%s' % (a['customers'], b['customers']))
        chk('%s 客单价' % tag, abs(a['asp'] - b['asp']) < 0.02,
            'got=%s exp=%s' % (a['asp'], b['asp']))
        chk('%s 营收占比' % tag, abs(a['share'] - b['share']) < 0.05,
            'got=%s exp=%s' % (a['share'], b['share']))
        chk('%s 单客价值' % tag, abs(a['vpc'] - b['vpc']) < 0.05,
            'got=%s exp=%s' % (a['vpc'], b['vpc']))
        chk('%s 主力产品' % tag, a['top'] == b['top'],
            'got=%s exp=%s' % (a['top'], b['top']))

# 首屏表格
tb = re.search(r'<tbody id="mcTableBody">(.*?)</tbody>', html, re.S)
if not tb:
    chk('首屏表格存在', False)
else:
    chk('首屏表格存在', True)
    trs = re.findall(r'<tr[^>]*>(.*?)</tr>', tb.group(1), re.S)
    chk('首屏表格行数（含合计行）', len(trs) == len(exp[cur_m]['items']) + 1,
        'got=%d exp=%d' % (len(trs), len(exp[cur_m]['items']) + 1))
    for tr, item in zip(trs[:-1], exp[cur_m]['items']):
        cells = [clean_str(c) for c in re.findall(r'<td[^>]*>(.*?)</td>', tr, re.S)]
        cells = [re.sub(r'<[^>]+>', '', c).strip() for c in cells]
        chk('首屏行 %s 顾问' % item['name'], len(cells) > 1 and cells[1] == item['name'],
            'got=%s' % (cells[1] if len(cells) > 1 else None))
        if len(cells) > 7:
            got_asp = cells[5].replace('¥', '').replace(',', '')
            got_share = cells[6].replace('%', '')
            chk('首屏行 %s 客单价' % item['name'], abs(float(got_asp) - round(item['asp'])) < 1,
                'got=%s exp=%s' % (cells[5], item['asp']))
            chk('首屏行 %s 占比' % item['name'], abs(float(got_share) - item['share']) < 0.05,
                'got=%s exp=%s' % (cells[6], item['share']))

# 汇总 chips
def chip(cid):
    mm2 = re.search(r'id="%s">(.*?)</span>' % cid, html, re.S)
    return clean_str(re.sub(r'<[^>]+>', '', mm2.group(1))) if mm2 else None


chk('chip 营收', chip('mcRev') == '¥%s' % format(round(exp[cur_m]['revenue']), ',d'),
    'got=%s exp=¥%s' % (chip('mcRev'), format(round(exp[cur_m]['revenue']), ',d')))
chk('chip 订单', chip('mcOrders') == '%d 单' % exp[cur_m]['orders'],
    'got=%s exp=%d 单' % (chip('mcOrders'), exp[cur_m]['orders']))
chk('chip 成交客户', chip('mcCust') == '%d 人' % exp[cur_m]['customers'],
    'got=%s exp=%d 人' % (chip('mcCust'), exp[cur_m]['customers']))
chk('chip 有成交顾问', chip('mcActive') == '%d 人' % len(exp[cur_m]['items']),
    'got=%s exp=%d 人' % (chip('mcActive'), len(exp[cur_m]['items'])))

# 未开单顾问
active = set(ma.get(cur_m, {}).keys())
zero = [n for n in sorted(all_sales) if n not in active]
note = re.search(r'当月未开单顾问：([^<（]+)', html)
chk('未开单顾问名单', bool(note) and clean_str(note.group(1)).strip() == '、'.join(zero),
    'got=%s exp=%s' % (note.group(1) if note else None, '、'.join(zero)))

print('\n=== 结果 ===')
print('PASS %d / FAIL %d' % (PASS, FAIL))
print('ALL PASS' if FAIL == 0 else 'HAS FAILURES')
raise SystemExit(0 if FAIL == 0 else 1)

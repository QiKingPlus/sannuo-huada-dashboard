#!/usr/bin/env python3
"""看板「三诺商品销售顾问明细」区块交叉校验（2026-12-22 新增）

独立于 build_dashboard.py，直接从源表（臻选私域/三诺自营商品成交订单.xlsx 的「明细」sheet）
复算全部指标，再与生成的 HTML 逐项比对：
  1) 源表独立复算：顾问 / 商品 / 客户 / 渠道 / 月度 五维聚合
  2) HTML 区块结构：chips、顾问表、商品表、客户表、渠道表、月度表、订单流水表
  3) 图表数据：sgChart（双轴堆叠）、sgProdChart（商品横条）
  4) 数据质量提示文案
  5) 主看板 KPI 未被新板块污染
"""
import re
import os
import json
from collections import defaultdict, Counter
from datetime import datetime

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_CANON = '/Users/SaciNa/Documents/臻选&芥子/臻选私域/三诺自营商品成交订单.xlsx'
SRC = _CANON if os.path.exists(_CANON) else os.path.join(ROOT, 'data', '三诺商品分销员汇总.xlsx')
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


PREFIX_RE = re.compile(r'^\s*【([^】]*)】\s*')


def norm_title(t):
    return clean_str(PREFIX_RE.sub('', t))


def channel(t):
    if '设备销售' in t:
        return '设备'
    m = PREFIX_RE.match(t)
    if m:
        return '社群专享' if '专享' in m.group(1) else '社群'
    return '自有品牌'


# ─── 1. 源表独立复算 ───────────────────────────────────────
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb['明细']
hdr = [str(c).strip() if c is not None else '' for c in
       next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
COL = {}
for key, al in {'sales': ['分销员'], 'phone': ['手机号'], 'order_no': ['订单号'],
                'product': ['商品标题'], 'spec': ['规格'], 'amount': ['成交金额'],
                'settle': ['结算状态'], 'status': ['订单状态'],
                'time_raw': ['下单时间']}.items():
    for a in al:
        if a in hdr:
            COL[key] = hdr.index(a)
            break


def gcell(row, key):
    i = COL.get(key)
    if i is None or i >= len(row):
        return None
    return row[i]


rows = []
for row in ws.iter_rows(min_row=2, values_only=True):
    sales = clean_str(gcell(row, 'sales'))
    title = clean_str(gcell(row, 'product'))
    if sales in ('合计', '总计'):
        continue
    amt = gcell(row, 'amount')
    try:
        amt = float(amt) if amt not in (None, '') else 0.0
    except (TypeError, ValueError):
        amt = 0.0
    if not title and amt == 0:
        continue
    t = str(gcell(row, 'time_raw') or '').strip()
    dt = None
    for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d'):
        try:
            dt = datetime.strptime(t, f)
            break
        except ValueError:
            pass
    is_dev = '设备销售' in title
    rows.append({'sales': sales, 'phone': clean_str(gcell(row, 'phone')),
                 'order_no': clean_str(gcell(row, 'order_no')), 'title_raw': title,
                 'title': norm_title(title), 'spec': clean_str(gcell(row, 'spec')),
                 'amount': round(amt, 2), 'settle': clean_str(gcell(row, 'settle')),
                 'status': clean_str(gcell(row, 'status')), 'datetime': dt,
                 'month': dt.strftime('%Y-%m') if dt else '', 'is_device': is_dev,
                 'channel': channel(title)})

_ord = [r for r in rows if not r['is_device']]
_dev = [r for r in rows if r['is_device']]
T_TOTAL = round(sum(r['amount'] for r in rows), 2)
T_GOODS = round(sum(r['amount'] for r in _ord), 2)
T_DEV = round(sum(r['amount'] for r in _dev), 2)
T_ORDERS = len(_ord)
T_CUST = len({r['phone'] for r in _ord if r['phone']})

adv = defaultdict(lambda: {'orders': 0, 'goods': 0.0, 'dev': 0.0, 'total': 0.0,
                           'cust': set(), 'prod': Counter(), 'chan': Counter()})
for r in rows:
    a = adv[r['sales']]
    a['total'] += r['amount']
    if r['is_device']:
        a['dev'] += r['amount']
    else:
        a['orders'] += 1
        a['goods'] += r['amount']
        if r['phone']:
            a['cust'].add(r['phone'])
        a['prod'][r['title']] += r['amount']
        a['chan'][r['channel']] += r['amount']
ADV = {}
for n, a in adv.items():
    tp = sorted(a['prod'].items(), key=lambda x: (-x[1], x[0]))
    tc = sorted(a['chan'].items(), key=lambda x: (-x[1], x[0]))
    ADV[n] = {'orders': a['orders'], 'goods': round(a['goods'], 2), 'dev': round(a['dev'], 2),
              'total': round(a['total'], 2), 'cust': len(a['cust']),
              'share': round(a['total'] / T_TOTAL * 100, 1),
              'asp': round(a['goods'] / a['orders'], 2) if a['orders'] else 0,
              'top_prod': tp[0][0] if tp else '—', 'top_chan': tc[0][0] if tc else '—'}
ADV_SORTED = sorted(ADV.items(), key=lambda x: (-x[1]['total'], x[0]))

prod = defaultdict(lambda: {'orders': 0, 'amount': 0.0, 'sales': set(), 'chan': Counter()})
for r in rows:
    p = prod[r['title'] or r['title_raw']]
    p['orders'] += 1
    p['amount'] += r['amount']
    p['sales'].add(r['sales'])
    p['chan'][r['channel']] += r['amount']
PROD = []
for t, p in prod.items():
    ch = sorted(p['chan'].items(), key=lambda x: (-x[1], x[0]))
    PROD.append({'title': t, 'orders': p['orders'], 'amount': round(p['amount'], 2),
                 'share': round(p['amount'] / T_TOTAL * 100, 1),
                 'sales': '、'.join(sorted(p['sales'])), 'chan': ch[0][0] if ch else '—'})
PROD.sort(key=lambda x: (-x['amount'], -x['orders'], x['title']))

cust = defaultdict(lambda: {'orders': 0, 'amount': 0.0, 'sales': set()})
for r in _ord:
    if not r['phone']:
        continue
    c = cust[r['phone']]
    c['orders'] += 1
    c['amount'] += r['amount']
    c['sales'].add(r['sales'])
CUST = [{'phone': p, 'masked': p[:3] + '****' + p[-4:] if len(p) >= 7 else p,
         'orders': c['orders'], 'amount': round(c['amount'], 2),
         'sales': '、'.join(sorted(c['sales'])), 'repeat': '复购' if c['orders'] > 1 else '首次'}
        for p, c in cust.items()]
CUST.sort(key=lambda x: (-x['amount'], x['phone']))

ch_ = defaultdict(lambda: {'orders': 0, 'amount': 0.0})
for r in rows:
    c = ch_[r['channel']]
    c['orders'] += 1
    c['amount'] += r['amount']
CHAN = [{'name': n, 'orders': c['orders'], 'amount': round(c['amount'], 2),
         'share': round(c['amount'] / T_TOTAL * 100, 1)} for n, c in ch_.items()]
CHAN.sort(key=lambda x: (-x['amount'], x['name']))

mo = defaultdict(lambda: {'orders': 0, 'amount': 0.0})
for r in _ord:
    if not r['month']:
        continue
    m = mo[r['month']]
    m['orders'] += 1
    m['amount'] += r['amount']
MONTH = [{'month': m, 'orders': c['orders'], 'amount': round(c['amount'], 2)} for m, c in mo.items()]
MONTH.sort(key=lambda x: x['month'])

print('=== 源表独立复算 ===')
print('  总计 ¥%s / 经营品 ¥%s / 设备 ¥%s / 订单 %d / 客户 %d'
      % (T_TOTAL, T_GOODS, T_DEV, T_ORDERS, T_CUST))
for n, a in ADV_SORTED:
    print('  %s: 订单%d 经营品¥%.2f 设备¥%.2f 合计¥%.2f 占比%.1f%% 客户%d 客单¥%.2f 主力「%s」(%s)'
          % (n, a['orders'], a['goods'], a['dev'], a['total'], a['share'], a['cust'],
             a['asp'], a['top_prod'], a['top_chan']))
for p in PROD:
    print('  商品「%s」: %d单 ¥%.2f %.1f%% %s %s'
          % (p['title'], p['orders'], p['amount'], p['share'], p['sales'], p['chan']))
for c in CUST:
    print('  客户 %s: %d单 ¥%.2f %s %s' % (c['masked'], c['orders'], c['amount'], c['sales'], c['repeat']))
for c in CHAN:
    print('  渠道 %s: %d单 ¥%.2f %.1f%%' % (c['name'], c['orders'], c['amount'], c['share']))
for m in MONTH:
    print('  月度 %s: %d单 ¥%.2f' % (m['month'], m['orders'], m['amount']))

# ─── 2. HTML 校验 ──────────────────────────────────────────
html = open(HTML, encoding='utf-8').read()
print('\n=== HTML 校验 ===')

chk('HTML 含新区块标题', '三诺商品销售顾问明细' in html)
chk('HTML 含 sgChart canvas', 'id="sgChart"' in html)
chk('HTML 含 sgProdChart canvas', 'id="sgProdChart"' in html)
chk('HTML 含 sg-banner 样式', '.sg-banner' in html)
chk('HTML 含 sub-title 样式', '.sub-title' in html)

# chips
def chip_text(cid):
    m = re.search(r'id="%s"[^>]*>([^<]*)<' % cid, html)
    return m.group(1).strip() if m else ''


for cid, want in [('mcRev', None)]:
    pass

m = re.search(r'<span class="chip-value">([^<]*)</span>', html)
chk('chips 渲染数量 ≥ 5', html.count('class="mc-chip"') >= 9,
    'mc-chip count=%d' % html.count('class="mc-chip"'))

# 提取三诺商品区块（从区块标题到「顾问转化率对比」之前）
m = re.search(r'🏪 三诺商品销售顾问明细(.*?)🎯 顾问转化率对比', html, re.S)
chk('新区块 DOM 可定位', bool(m))
blk = m.group(1) if m else ''

# chips 值：区块内第一组 chip-value
chip_vals = re.findall(r'<span class="chip-label">([^<]*)</span><span class="chip-value">([^<]*)</span>', blk)
chk('区块 chips 5 项', len(chip_vals) == 5, str(chip_vals))
chip_map = {k: v for k, v in chip_vals}
chk('chip 销售额合计', chip_map.get('销售额合计') == '¥{:,.2f}'.format(T_TOTAL),
    '%s vs ¥%s' % (chip_map.get('销售额合计'), T_TOTAL))
chk('chip 经营品订单', chip_map.get('经营品订单') == '%d 单' % T_ORDERS, chip_map.get('经营品订单'))
chk('chip 成交客户', chip_map.get('成交客户') == '%d 人' % T_CUST, chip_map.get('成交客户'))
chk('chip 覆盖顾问', chip_map.get('覆盖顾问') == '%d 人' % len(ADV), chip_map.get('覆盖顾问'))
chk('chip 设备销售', chip_map.get('设备销售') == '¥{:,.2f}'.format(T_DEV), chip_map.get('设备销售'))

# 顾问表
adv_rows = re.findall(r'<td class="sg-nw">(\d+)</td>\s*<td class="sg-nw"><strong>([^<]+)</strong></td>\s*<td class="sg-nw">(\d+)</td>\s*<td class="sg-nw">¥([\d,]+\.\d\d)</td>\s*<td class="sg-nw">([^<]+)</td>\s*<td class="sg-nw">¥([\d,]+\.\d\d)</td>\s*<td class="sg-nw">([\d.]+)%</td>\s*<td class="sg-nw">(\d+)</td>\s*<td class="sg-nw">¥([\d,]+\.\d\d)</td>\s*<td>([^<]*)</td>\s*<td class="sg-nw">([^<]*)</td>',
                      blk)
chk('顾问表行数 = %d' % len(ADV_SORTED), len(adv_rows) == len(ADV_SORTED), str(len(adv_rows)))
for i, (n, a) in enumerate(ADV_SORTED):
    if i >= len(adv_rows):
        break
    r = adv_rows[i]
    ok = (r[1] == n and int(r[2]) == a['orders']
          and float(r[3].replace(',', '')) == a['goods']
          and (r[4] == '—' and a['dev'] == 0 or r[4] == '¥{:,.2f}'.format(a['dev']))
          and float(r[5].replace(',', '')) == a['total']
          and float(r[6]) == a['share']
          and int(r[7]) == a['cust']
          and float(r[8].replace(',', '')) == a['asp']
          and r[9] == a['top_prod'] and r[10] == a['top_chan'])
    chk('顾问行 %s' % n, ok, str(r))

# 顾问合计行
chk('顾问表合计行金额', '¥{:,.2f}'.format(T_TOTAL) in blk)
chk('顾问表合计经营品', '¥{:,.2f}'.format(T_GOODS) in blk)
chk('顾问表合计设备', '¥{:,.2f}'.format(T_DEV) in blk)

# 商品表：标题 + 金额 + 次数
for p in PROD:
    ok = (p['title'] in blk) and ('¥{:,.2f}'.format(p['amount']) in blk)
    chk('商品「%s」¥%.2f' % (p['title'][:18], p['amount']), ok)

# 客户表：脱敏手机号
for c in CUST:
    chk('客户 %s' % c['masked'], c['masked'] in blk)
    chk('客户 %s 金额' % c['masked'], '¥{:,.2f}'.format(c['amount']) in blk)

# 渠道表
for c in CHAN:
    chk('渠道 %s' % c['name'], c['name'] in blk)

# 月度表
for mth in MONTH:
    lbl = mth['month'].replace('-', '年') + '月'
    chk('月度 %s' % lbl, lbl in blk)
    chk('月度 %s 金额' % lbl, '¥{:,.2f}'.format(mth['amount']) in blk)

# 订单流水表：应含全部 13 行（含 2 行设备补录）
flow = re.search(r'📦 三诺商品订单流水(.*?)</table>', html, re.S)
chk('订单流水表存在', bool(flow))
flow_blk = flow.group(1) if flow else ''
tbody_m = re.search(r'<tbody>(.*?)</tbody>', flow_blk, re.S)
tbody_blk = tbody_m.group(1) if tbody_m else flow_blk
chk('订单流水行数 = %d' % len(rows), tbody_blk.count('<tr>') == len(rows),
    'got %d' % tbody_blk.count('<tr>'))
chk('设备补录标记 × %d' % len(_dev), flow_blk.count('设备补录') == len(_dev))
for r in rows:
    if r['order_no']:
        chk('订单号 %s' % r['order_no'][-6:], r['order_no'] in flow_blk)

# 图表 JSON
m = re.search(r'const SG_DATA = (\{.*?\});', html, re.S)
chk('SG_DATA 存在', bool(m))
if m:
    d = json.loads(m.group(1))
    chk('SG_DATA labels', d['labels'] == [n for n, _ in ADV_SORTED], str(d['labels']))
    chk('SG_DATA goods', d['goods'] == [ADV[n]['goods'] for n, _ in ADV_SORTED], str(d['goods']))
    chk('SG_DATA device', d['device'] == [ADV[n]['dev'] for n, _ in ADV_SORTED], str(d['device']))
    chk('SG_DATA orders', d['orders'] == [ADV[n]['orders'] for n, _ in ADV_SORTED], str(d['orders']))

m = re.search(r'const SG_PROD = (\{.*?\});', html, re.S)
chk('SG_PROD 存在', bool(m))
if m:
    d = json.loads(m.group(1))
    chk('SG_PROD labels', d['labels'] == [p['title'] for p in PROD], str(d['labels']))
    chk('SG_PROD values', d['values'] == [p['amount'] for p in PROD], str(d['values']))

# 数据质量提示
chk('含「经营品金额」合计为空的提示', '经营品金额」合计单元格为空' in blk)
chk('含设备补录提示', '设备' in blk and '手工补录' in blk)
chk('含疑似重复录入提示', '疑似重复录入' in blk)
chk('含快照覆盖区间提示', '快照覆盖区间仅' in blk)

# 主 KPI 未被污染 —— 动态复算主线成交清单，断言主 KPI 等于主线值、
# 且不等于「主线 + 三诺商品业务线」合并值
MAIN_SRC = '/Users/SaciNa/Documents/臻选&芥子/臻选私域/三诺&华大成交用户清单.xlsx'
_mwb = openpyxl.load_workbook(MAIN_SRC, data_only=True)
_mws = _mwb.active
_mraw = list(_mws.iter_rows(values_only=True))
_mhdr = [clean_str(c) for c in _mraw[0]]
_mi_price = _mhdr.index('产品价格')
_mi_phone = _mhdr.index('手机')
_main_orders = 0
_main_rev = 0.0
_main_phones = set()
for _r in _mraw[1:]:
    if not _r or all(c is None for c in _r):
        continue
    try:
        _amt = float(_r[_mi_price])
    except (TypeError, ValueError):
        continue
    _main_orders += 1
    _main_rev += _amt
    _main_phones.add(_r[_mi_phone])
_main_rev = round(_main_rev, 2)

_kpi_rev = re.search(r'累计营收</div>\s*<div class="kpi-value">¥([\d,]+)</div>', html)
_kpi_ord = re.search(r'累计订单</div>\s*<div class="kpi-value">([\d,]+)</div>', html)
_kpi_cus = re.search(r'成交客户</div>\s*<div class="kpi-value">([\d,]+)</div>', html)
_html_rev = float(_kpi_rev.group(1).replace(',', '')) if _kpi_rev else -1
_html_ord = int(_kpi_ord.group(1).replace(',', '')) if _kpi_ord else -1
_html_cus = int(_kpi_cus.group(1).replace(',', '')) if _kpi_cus else -1

chk('主 KPI 营收 = 主线源表独立复算', round(_html_rev) == round(_main_rev),
    'HTML=%s 源表=%s' % (_html_rev, _main_rev))
chk('主 KPI 订单 = 主线源表独立复算', _html_ord == _main_orders,
    'HTML=%s 源表=%s' % (_html_ord, _main_orders))
chk('主 KPI 成交客户 = 主线源表独立复算', _html_cus == len(_main_phones),
    'HTML=%s 源表=%s' % (_html_cus, len(_main_phones)))
chk('主 KPI 未并入三诺商品业务线金额',
    abs(_html_rev - (_main_rev + T_TOTAL)) > 0.01,
    '若并入应为 %.2f' % (_main_rev + T_TOTAL))

# 交叉合计自洽
chk('顾问合计 = 总额', round(sum(a['total'] for a in ADV.values()), 2) == T_TOTAL)
chk('商品合计 = 总额', round(sum(p['amount'] for p in PROD), 2) == T_TOTAL)
chk('渠道合计 = 总额', round(sum(c['amount'] for c in CHAN), 2) == T_TOTAL)
chk('经营品+设备 = 总额', round(T_GOODS + T_DEV, 2) == T_TOTAL)
chk('客户合计 = 经营品', round(sum(c['amount'] for c in CUST), 2) == T_GOODS)
chk('月度合计 = 经营品', round(sum(m['amount'] for m in MONTH), 2) == T_GOODS)
chk('顾问订单合计 = 订单数', sum(a['orders'] for a in ADV.values()) == T_ORDERS)

print('\n=== 结果 ===')
print('PASS %d / FAIL %d' % (PASS, FAIL))
print('ALL PASS' if FAIL == 0 else 'HAS FAILURES')
raise SystemExit(0 if FAIL == 0 else 1)

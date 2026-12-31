#!/usr/bin/env python3
"""三诺&华大私域成交数据可视化看板"""

import openpyxl
import json
import math
import os
from datetime import datetime
from collections import defaultdict, Counter

# ─── 1. 数据加载 ───────────────────────────────────────────
wb = openpyxl.load_workbook(
    '/Users/SaciNa/Documents/臻选&芥子/臻选私域/三诺&华大成交用户清单.xlsx',
    data_only=True
)
ws = wb.active

# ─── 1.0 表头驱动的列映射 ───────────────────────────────────
# 源表列顺序曾变动（新增过「收件人」列），硬编码 row[n] 会整体错位，
# 导致年龄图取到「件数」、需求图取到「年龄」、省份图取到「需求」。
# 改为按表头名称定位列，源表再插列也不会错位。
HEADER_ALIASES = {
    'sales':    ['销售', '销售顾问', '顾问'],
    'time_raw': ['下单时间', '下单日期', '时间'],
    'product':  ['产品名称', '商品名称', '产品'],
    'amount':   ['产品价格', '金额', '实付金额'],
    'wechat':   ['微信', '微信昵称', '微信名'],
    'recipient': ['收件人', '收货人', '姓名'],
    'phone':    ['手机', '手机号', '联系电话', '电话'],
    'qty':      ['件数', '数量'],
    'gender':   ['性别'],
    'age':      ['年龄'],
    'demand':   ['需求', '需求类型', '健康需求'],
    'province': ['省份', '省'],
    'city':     ['城市', '市'],
}
# 兜底：旧版 12 列布局（无「收件人」）
LEGACY_IDX = {
    'sales': 0, 'time_raw': 1, 'product': 2, 'amount': 3, 'wechat': 4,
    'phone': 5, 'qty': 6, 'gender': 7, 'age': 8, 'demand': 9,
    'province': 10, 'city': 11,
}

header = [str(c).strip() if c is not None else '' for c in
          next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
COL = {}
for key, aliases in HEADER_ALIASES.items():
    for a in aliases:
        if a in header:
            COL[key] = header.index(a)
            break
    else:
        COL[key] = LEGACY_IDX.get(key)


def cell(row, key):
    i = COL.get(key)
    if i is None or i >= len(row):
        return None
    return row[i]


def clean_str(v):
    """去首尾空白（含全角空格）与内部连续空白"""
    if v is None:
        return ''
    return ' '.join(str(v).replace('　', ' ').split())


PROV_KEYWORDS = ('北京', '天津', '上海', '重庆', '河北', '山西', '辽宁', '吉林',
                 '黑龙江', '江苏', '浙江', '安徽', '福建', '江西', '山东', '河南',
                 '湖北', '湖南', '广东', '广西', '海南', '四川', '贵州', '云南',
                 '西藏', '陕西', '甘肃', '青海', '宁夏', '新疆', '内蒙古',
                 '台湾', '香港', '澳门')


def looks_like_region(s):
    return any(p in s for p in PROV_KEYWORDS)


def parse_age(v):
    """年龄必须是 1~120 的整数，否则视为缺失"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        n = int(v)
    else:
        s = str(v).strip()
        if not s or not s.lstrip('-').isdigit():
            return None
        n = int(s)
    return n if 1 <= n <= 120 else None


def infer_demand(demand):
    """需求列被误填为省市时返回空串，交给后处理按产品主流需求推断"""
    d = clean_str(demand)
    if d == '胃肠':          # 与「肠胃」为同一需求口径，统一
        d = '肠胃'
    return '' if looks_like_region(d) else d


rows = []
for row in ws.iter_rows(min_row=2, values_only=True):
    # 跳过完全空行（产品名和金额都为空），允许顾问为空的行
    if cell(row, 'product') is None and cell(row, 'amount') is None:
        continue

    product = clean_str(cell(row, 'product'))
    amount = cell(row, 'amount')
    try:
        amount = float(amount) if amount not in (None, '') else 0.0
    except (TypeError, ValueError):
        amount = 0.0

    gender = clean_str(cell(row, 'gender'))
    if gender not in ('男', '女'):
        gender = ''

    wechat = clean_str(cell(row, 'wechat'))
    recipient = clean_str(cell(row, 'recipient'))

    rows.append({
        'sales': clean_str(cell(row, 'sales')) or '未知',
        'time_raw': cell(row, 'time_raw'),
        'product': product,
        'amount': amount,
        'name': recipient or wechat,          # 展示名：收件人姓名优先（与 10/07 基线一致），缺失则用微信昵称
        'wechat': wechat,
        'recipient': recipient,
        'phone': clean_str(cell(row, 'phone')),
        'qty': str(cell(row, 'qty')) if cell(row, 'qty') else '',
        'gender': gender,
        'age': parse_age(cell(row, 'age')),
        'demand': infer_demand(cell(row, 'demand')),
        'province': clean_str(cell(row, 'province')),
        'city': clean_str(cell(row, 'city')),
    })

# Parse time
for r in rows:
    raw = r['time_raw']
    if isinstance(raw, datetime):
        r['date'] = raw.date()
        r['datetime'] = raw
    else:
        # Try "下单时间：YYYY-MM-DD HH:MM:SS"
        s = str(raw).replace('下单时间：', '').strip()
        try:
            dt = datetime.strptime(s, '%Y-%m-%d %H:%M:%S')
            r['date'] = dt.date()
            r['datetime'] = dt
        except:
            r['date'] = 'unknown'

# ─── 1.5 客户基盘数据 ─────────────────────────────────────
# 源文件位于 iCloud Drive，离线/未下载时仅为占位文件（openpyxl 报
# "Need authenticator"）。加载失败时回退到上次成功缓存，保证看板核心
# 成交指标仍可正常生成；文件恢复后下次成功运行会自动刷新缓存。
BASE_XLSX = '/Users/SaciNa/Documents/臻选&芥子/臻选私域/客户统计-按员工查看.xlsx'
BASE_CACHE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'base_data_cache.json')


def load_base_data(path):
    wb2 = openpyxl.load_workbook(path, data_only=True)
    ws2 = wb2.active
    bd = {}
    for row in ws2.iter_rows(min_row=6, max_row=10, values_only=True):
        name_raw = str(row[0]).strip()
        bd[name_raw] = {
            'base': int(row[1]) if row[1] else 0,
            'new': int(row[2]) if row[2] else 0,
            'net': int(row[3]) if row[3] else 0,
            'churn': int(row[4]) if row[4] else 0,
        }
    return bd


base_data = {}
try:
    base_data = load_base_data(BASE_XLSX)
    with open(BASE_CACHE, 'w', encoding='utf-8') as f:
        json.dump(base_data, f, ensure_ascii=False)
except Exception as e:
    print(f"[WARN] 客户基盘文件加载失败（{e}），尝试使用本地缓存")
    if os.path.exists(BASE_CACHE):
        with open(BASE_CACHE, 'r', encoding='utf-8') as f:
            base_data = json.load(f)
        print("[INFO] 已使用上次成功缓存的客户基盘数据")
    else:
        print("[WARN] 无本地缓存，客户基盘数据将为空")
total_base = sum(v['base'] for v in base_data.values())
total_churn_all = sum(v['churn'] for v in base_data.values())

# ─── 1.6 三诺商品销售数据 ───────────────────────────────────
# 与 §1 的「华大益生菌」订单是两条独立业务线：三诺商城自有商品（慢糖系列、
# 低计划、百合康保健食品）与 CGM/BGM 设备销售，同样由顾问在社群内推广。
# 数据源为「三诺自营商品成交订单.xlsx」（2026-12-29 用户迁至私域目录并改名，明细 sheet 为订单级流水）。
# 优先读该权威路径；若不存在则回退「工作区 data/ 固化副本」与「~/Downloads 分销员汇总_*.xlsx」中 mtime 更新的一个，
# 保证源文件暂时不可用时看板仍可复现；后续更新直接替换权威路径文件即可。
import glob
import re

_GOODS_CANON = '/Users/SaciNa/Documents/臻选&芥子/臻选私域/三诺自营商品成交订单.xlsx'
_GOODS_DIR = '/Users/SaciNa/Downloads'
_GOODS_LOCAL = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data', '三诺商品分销员汇总.xlsx')

_goods_cands = []
if os.path.exists(_GOODS_LOCAL):
    _goods_cands.append(_GOODS_LOCAL)
_goods_cands += glob.glob(os.path.join(_GOODS_DIR, '分销员汇总_*.xlsx'))

if os.path.exists(_GOODS_CANON):
    GOODS_XLSX = _GOODS_CANON
else:
    GOODS_XLSX = max(_goods_cands, key=os.path.getmtime) if _goods_cands else None

GOODS_HEADER_ALIASES = {
    'sales':    ['分销员', '顾问', '销售顾问', '销售'],
    'phone':    ['手机号', '手机', '联系电话', '电话'],
    'order_no': ['订单号', '订单编号'],
    'product':  ['商品标题', '商品名称', '产品名称', '产品'],
    'spec':     ['规格', '商品规格'],
    'amount':   ['成交金额', '实付金额', '金额'],
    'settle':   ['结算状态'],
    'status':   ['订单状态'],
    'time_raw': ['下单时间', '下单日期', '时间'],
}

# 商品标题前缀是渠道标识，聚合时剥离：「【社群】」「【三诺心选社群专享】」
_GOODS_PREFIX_RE = re.compile(r'^\s*【([^】]*)】\s*')


def norm_goods_title(title):
    """剥离渠道前缀 + 压缩空白（含全角空格），用于商品聚合 key"""
    return clean_str(_GOODS_PREFIX_RE.sub('', title))


def goods_channel(raw_title):
    """渠道归类：设备 / 社群 / 社群专享 / 自有品牌（无前缀）"""
    if '设备销售' in raw_title:
        return '设备'
    m = _GOODS_PREFIX_RE.match(raw_title)
    if m:
        return '社群专享' if '专享' in m.group(1) else '社群'
    return '自有品牌'


goods_rows = []
goods_load_error = ''
if GOODS_XLSX:
    try:
        gwb = openpyxl.load_workbook(GOODS_XLSX, data_only=True)
        gws = gwb['明细'] if '明细' in gwb.sheetnames else gwb.active
        ghdr = [str(c).strip() if c is not None else '' for c in
                next(gws.iter_rows(min_row=1, max_row=1, values_only=True))]
        gcol = {}
        for key, aliases in GOODS_HEADER_ALIASES.items():
            for a in aliases:
                if a in ghdr:
                    gcol[key] = ghdr.index(a)
                    break

        def gcell(row, key):
            i = gcol.get(key)
            if i is None or i >= len(row):
                return None
            return row[i]

        for row in gws.iter_rows(min_row=2, values_only=True):
            sales = clean_str(gcell(row, 'sales'))
            title = clean_str(gcell(row, 'product'))
            if sales in ('合计', '总计'):          # 合计行不是分销员
                continue
            amt = gcell(row, 'amount')
            try:
                amt = float(amt) if amt not in (None, '') else 0.0
            except (TypeError, ValueError):
                amt = 0.0
            if not title and amt == 0.0:
                continue
            if not sales:
                sales = '未知'

            t = str(gcell(row, 'time_raw') or '').strip()
            dt = None
            for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d'):
                try:
                    dt = datetime.strptime(t, fmt)
                    break
                except ValueError:
                    pass

            is_dev = '设备销售' in title
            goods_rows.append({
                'sales': sales,
                'phone': clean_str(gcell(row, 'phone')),
                'order_no': clean_str(gcell(row, 'order_no')),
                'title_raw': title,
                'title': norm_goods_title(title),
                'spec': clean_str(gcell(row, 'spec')),
                'amount': round(amt, 2),
                'settle': clean_str(gcell(row, 'settle')),
                'status': clean_str(gcell(row, 'status')),
                'datetime': dt,
                'date': dt.date() if dt else None,
                'month': dt.strftime('%Y-%m') if dt else '',
                'is_device': is_dev,
                'channel': goods_channel(title),
            })
    except Exception as e:
        goods_load_error = str(e)
        print(f"[WARN] 三诺商品数据加载失败（{e}）")

# ─── 2. 产品分类简化 ───────────────────────────────────────
def simplify_product(name):
    name = str(name)
    if '镜脂·轻+镜脂·阻' in name or '管理套组' in name:
        return '镜脂套组（轻+阻）'
    # 合并订单：轻路+镜脂阻
    if ('轻路' in name and ('镜脂' in name or '镜脂阻' in name)):
        return '轻路+镜脂阻（合并）'
    if '镜脂·轻' in name:
        return '镜脂·轻（单品）'
    if '镜脂·阻' in name or '镜脂*阻' in name:
        return '镜脂·阻（单品）'
    if '益衡' in name or '轻路' not in name and '益衡' in name:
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

for r in rows:
    r['category'] = simplify_product(r['product'])

# 需求列异常行（误填省市）：按同类产品的需求众数推断
_prod_demand = defaultdict(Counter)
for r in rows:
    if r['demand']:
        _prod_demand[r['category']][r['demand']] += 1
for r in rows:
    if not r['demand']:
        cands = _prod_demand.get(r['category'])
        r['demand'] = cands.most_common(1)[0][0] if cands else '未标注'

# ─── 3. 统计计算 ───────────────────────────────────────────
total_orders = len(rows)
total_revenue = sum(r['amount'] for r in rows)
avg_order = total_revenue / total_orders

# Unique customers (by phone)
phone_names = defaultdict(set)
for r in rows:
    phone_names[r['phone']].add(r['name'])
unique_phones = len(phone_names)

# 复购客户
repeat_phones = [p for p, names in phone_names.items() if len([r for r in rows if r['phone'] == p]) > 1]
repeat_customers = len(repeat_phones)

# 顾问业绩
counselor_stats = defaultdict(lambda: {'orders': 0, 'revenue': 0, 'customers': set()})
for r in rows:
    c = r['sales']
    counselor_stats[c]['orders'] += 1
    counselor_stats[c]['revenue'] += r['amount']
    counselor_stats[c]['customers'].add(r['phone'])

# 日趋势
daily = defaultdict(lambda: {'orders': 0, 'revenue': 0})
for r in rows:
    d = str(r['date'])
    daily[d]['orders'] += 1
    daily[d]['revenue'] += r['amount']

# 月度趋势
monthly = defaultdict(lambda: {'orders': 0, 'revenue': 0, 'customers': set()})
for r in rows:
    d = r['date']
    if d == 'unknown':
        continue
    m = str(d)[:7]  # YYYY-MM
    monthly[m]['orders'] += 1
    monthly[m]['revenue'] += r['amount']
    monthly[m]['customers'].add(r['phone'])

# 月度 × 顾问（当月顾问销售情况）
month_advisor = defaultdict(lambda: defaultdict(
    lambda: {'orders': 0, 'revenue': 0.0, 'customers': set(), 'products': Counter()}))
month_customers = defaultdict(set)
for r in rows:
    if r['date'] == 'unknown':
        continue
    m = str(r['date'])[:7]
    st = month_advisor[m][r['sales']]
    st['orders'] += 1
    st['revenue'] += r['amount']
    st['customers'].add(r['phone'])
    st['products'][r['category']] += 1
    month_customers[m].add(r['phone'])

# 产品结构
product_stats = defaultdict(lambda: {'orders': 0, 'revenue': 0})
for r in rows:
    cat = r['category']
    product_stats[cat]['orders'] += 1
    product_stats[cat]['revenue'] += r['amount']

# 需求分布
demand_stats = Counter(r['demand'] for r in rows if r['demand'])

# 性别分布
gender_stats = Counter(r['gender'] for r in rows if r['gender'])

# 年龄分布
ages = [r['age'] for r in rows if r['age'] is not None]
age_known = len(ages)
age_missing = len(rows) - age_known
age_groups = {'<30': 0, '30-39': 0, '40-49': 0, '50-59': 0, '60+': 0}
for a in ages:
    if a < 30: age_groups['<30'] += 1
    elif a < 40: age_groups['30-39'] += 1
    elif a < 50: age_groups['40-49'] += 1
    elif a < 60: age_groups['50-59'] += 1
    else: age_groups['60+'] += 1

# 性别×年龄交叉分析
gender_age = defaultdict(lambda: {'<30': 0, '30-39': 0, '40-49': 0, '50-59': 0, '60+': 0})
for r in rows:
    g = r['gender']
    a = r['age']
    if g and a is not None:
        if a < 30: gender_age[g]['<30'] += 1
        elif a < 40: gender_age[g]['30-39'] += 1
        elif a < 50: gender_age[g]['40-49'] += 1
        elif a < 60: gender_age[g]['50-59'] += 1
        else: gender_age[g]['60+'] += 1

# 地域分布 Top — 省份+城市明细
province_raw = Counter(r['province'] for r in rows if r['province'])
# 省→城市→单数
province_cities = defaultdict(lambda: Counter())
for r in rows:
    p = r['province']
    c = r['city']
    if p and c:
        province_cities[p][c] += 1

province_stats = province_raw

# 时段分布
hour_stats = Counter()
for r in rows:
    if isinstance(r.get('datetime'), datetime):
        hour_stats[r['datetime'].hour] += 1

# 高价值Top
top_customers = defaultdict(lambda: {'total': 0, 'orders': 0, 'products': set(), 'sales': set()})
for r in rows:
    p = r['phone']
    top_customers[p]['total'] += r['amount']
    top_customers[p]['orders'] += 1
    top_customers[p]['products'].add(r['category'])
    top_customers[p]['sales'].add(r['sales'])
    if 'name' not in top_customers[p]:
        top_customers[p]['name'] = r['name']
        top_customers[p]['demand'] = r['demand'] or ''
        top_customers[p]['province'] = r['province'] or ''
        top_customers[p]['city'] = r['city'] or ''

top_sorted = sorted(top_customers.items(), key=lambda x: x[1]['total'], reverse=True)

# Quarter-hour trend
qtr = defaultdict(int)
for r in rows:
    if isinstance(r.get('datetime'), datetime):
        h = r['datetime'].hour
        m = r['datetime'].minute
        q = h * 4 + m // 15
        qtr[q] += 1

# ─── 4. 输出 HTML ──────────────────────────────────────────
daily_sorted = sorted(daily.items())
counselor_sorted = sorted(counselor_stats.items(), key=lambda x: x[1]['revenue'], reverse=True)
product_sorted = sorted(product_stats.items(), key=lambda x: x[1]['revenue'], reverse=True)
demand_sorted = sorted(demand_stats.items(), key=lambda x: x[1], reverse=True)
province_top = province_stats.most_common(10)

# 日期标签
date_labels_json = json.dumps([d[0] for d in daily_sorted])
date_revenue_json = json.dumps([round(d[1]['revenue'], 2) for d in daily_sorted])
date_orders_json = json.dumps([d[1]['orders'] for d in daily_sorted])

# 月度标签与数据
monthly_sorted = sorted(monthly.items())
monthly_labels = [m[0] for m in monthly_sorted]
monthly_labels_json = json.dumps(monthly_labels)
monthly_revenue_json = json.dumps([round(m[1]['revenue'], 2) for m in monthly_sorted])
monthly_orders_json = json.dumps([m[1]['orders'] for m in monthly_sorted])
monthly_customers_json = json.dumps([len(m[1]['customers']) for m in monthly_sorted])

# 月度明细表
monthly_table_rows = ""
for m, s in monthly_sorted:
    avg = s['revenue'] / s['orders'] if s['orders'] else 0
    monthly_table_rows += f"""
    <tr>
        <td>{m}</td>
        <td>{s['orders']}</td>
        <td>¥{s['revenue']:,.0f}</td>
        <td>{len(s['customers'])}</td>
        <td>¥{avg:,.0f}</td>
    </tr>"""

# ─── 当月顾问销售情况 ───────────────────────────────────────
all_months = sorted(monthly.keys())
_today_month = datetime.now().strftime('%Y-%m')
# 优先取自然月；若当月尚无成交数据，回退到最新有数据的月份
cur_month = _today_month if _today_month in monthly else (all_months[-1] if all_months else '')
cur_month_is_today = (cur_month == _today_month)


def month_advisor_items(m):
    """某月各顾问的销售明细（营收降序，营收相同按姓名排序保证构建确定性）"""
    adv = month_advisor.get(m, {})
    tot_rev = sum(s['revenue'] for s in adv.values())
    items = []
    for name, s in sorted(adv.items(), key=lambda x: (-x[1]['revenue'], x[0])):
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
    return items


mc_payload = {}
for m in all_months:
    its = month_advisor_items(m)
    mc_payload[m] = {
        'label': m.replace('-', '年') + '月',
        'orders': sum(i['orders'] for i in its),
        'revenue': round(sum(i['revenue'] for i in its), 2),
        'customers': len(month_customers.get(m, set())),
        'items': its,
    }
mc_payload_json = json.dumps(mc_payload, ensure_ascii=False)

# 月份下拉选项
mc_month_options = ""
for m in all_months:
    sel = ' selected' if m == cur_month else ''
    mc_month_options += f'<option value="{m}"{sel}>{m.replace("-", "年")}月</option>'

# 默认月份（当月）明细表 —— 服务端渲染，JS 切换时再重绘
mc_default_items = mc_payload.get(cur_month, {}).get('items', [])
mc_tot_orders = mc_payload.get(cur_month, {}).get('orders', 0)
mc_tot_rev = mc_payload.get(cur_month, {}).get('revenue', 0)
mc_tot_cust = mc_payload.get(cur_month, {}).get('customers', 0)
mc_avg_asp = (mc_tot_rev / mc_tot_orders) if mc_tot_orders else 0
mc_table_rows = ""
for i, it in enumerate(mc_default_items, 1):
    mc_table_rows += f"""
    <tr>
        <td>{i}</td>
        <td><strong>{it['name']}</strong></td>
        <td>{it['orders']}</td>
        <td>¥{it['revenue']:,.0f}</td>
        <td>{it['customers']}</td>
        <td>¥{it['asp']:,.0f}</td>
        <td>{it['share']}%</td>
        <td>{'¥' + format(it['vpc'], '.1f') if it['vpc'] else '—'}</td>
        <td>{it['top']}</td>
    </tr>"""
mc_table_rows += f"""
    <tr style="background:#f8f9fa; font-weight:600;">
        <td></td>
        <td>合计/均值</td>
        <td>{mc_tot_orders}</td>
        <td>¥{mc_tot_rev:,.0f}</td>
        <td>{mc_tot_cust}</td>
        <td>¥{mc_avg_asp:,.0f}</td>
        <td>100%</td>
        <td>—</td>
        <td>—</td>
    </tr>"""

# 当月未开单顾问（全员中当月无成交者）
mc_active = set(month_advisor.get(cur_month, {}).keys())
mc_zero = [n for n in sorted(counselor_stats.keys()) if n not in mc_active]
mc_zero_text = '、'.join(mc_zero) if mc_zero else '无'
mc_scope_text = ('当月' if cur_month_is_today else '最新有数据月份') + f'（{cur_month.replace("-", "年")}月）'

# ─── 三诺商品销售聚合 ───────────────────────────────────────
# 口径要点：
#  1) 全部指标由「明细」行重算，不引用「分销员汇总」表的硬编码合计
#     （该表汇总 sheet「经营品金额」合计单元格可能为空，直接引用会漏掉经营品金额）。
#  2) BGM/CGM 设备为手工补录行（无手机号/订单号/下单时间），单列为「设备」，
#     计入金额但不计入订单数与成交客户。
sg = {
    'available': bool(goods_rows),
    'source': GOODS_XLSX or '—',
    'rows': goods_rows,
    'total_amount': 0.0,
    'goods_amount': 0.0,
    'device_amount': 0.0,
    'orders': 0,
    'customer_set': set(),
    'advisors': [],
    'products': [],
    'customers': [],
    'channels': [],
    'months': [],
}

if goods_rows:
    _ord = [r for r in goods_rows if not r['is_device']]
    _dev = [r for r in goods_rows if r['is_device']]
    sg['total_amount'] = round(sum(r['amount'] for r in goods_rows), 2)
    sg['goods_amount'] = round(sum(r['amount'] for r in _ord), 2)
    sg['device_amount'] = round(sum(r['amount'] for r in _dev), 2)
    sg['orders'] = len(_ord)
    sg['customer_set'] = {r['phone'] for r in _ord if r['phone']}

    # 顾问维度
    _adv = defaultdict(lambda: {'orders': 0, 'goods_amount': 0.0, 'device_amount': 0.0,
                                'total_amount': 0.0, 'customers': set(),
                                'products': Counter(), 'channels': Counter()})
    for r in goods_rows:
        a = _adv[r['sales']]
        a['total_amount'] += r['amount']
        if r['is_device']:
            a['device_amount'] += r['amount']
        else:
            a['orders'] += 1
            a['goods_amount'] += r['amount']
            if r['phone']:
                a['customers'].add(r['phone'])
            a['products'][r['title']] += r['amount']
            a['channels'][r['channel']] += r['amount']

    for name, a in _adv.items():
        top_p = sorted(a['products'].items(), key=lambda x: (-x[1], x[0]))
        top_c = sorted(a['channels'].items(), key=lambda x: (-x[1], x[0]))
        sg['advisors'].append({
            'name': name,
            'orders': a['orders'],
            'goods_amount': round(a['goods_amount'], 2),
            'device_amount': round(a['device_amount'], 2),
            'total_amount': round(a['total_amount'], 2),
            'share': round(a['total_amount'] / sg['total_amount'] * 100, 1) if sg['total_amount'] else 0,
            'customers': len(a['customers']),
            'asp': round(a['goods_amount'] / a['orders'], 2) if a['orders'] else 0,
            'top_product': top_p[0][0] if top_p else '—',
            'top_channel': top_c[0][0] if top_c else '—',
        })
    sg['advisors'].sort(key=lambda x: (-x['total_amount'], x['name']))

    # 商品维度
    _prod = defaultdict(lambda: {'orders': 0, 'amount': 0.0, 'sales': set(), 'channels': Counter()})
    for r in goods_rows:
        p = _prod[r['title'] or r['title_raw']]
        p['orders'] += 1
        p['amount'] += r['amount']
        p['sales'].add(r['sales'])
        p['channels'][r['channel']] += r['amount']
    for title, p in _prod.items():
        ch = sorted(p['channels'].items(), key=lambda x: (-x[1], x[0]))
        sg['products'].append({
            'title': title,
            'orders': p['orders'],
            'amount': round(p['amount'], 2),
            'share': round(p['amount'] / sg['total_amount'] * 100, 1) if sg['total_amount'] else 0,
            'sales': '、'.join(sorted(p['sales'])),
            'channel': ch[0][0] if ch else '—',
        })
    sg['products'].sort(key=lambda x: (-x['amount'], -x['orders'], x['title']))

    # 客户维度
    _cust = defaultdict(lambda: {'orders': 0, 'amount': 0.0, 'sales': set()})
    for r in _ord:
        if not r['phone']:
            continue
        c = _cust[r['phone']]
        c['orders'] += 1
        c['amount'] += r['amount']
        c['sales'].add(r['sales'])
    for phone, c in _cust.items():
        sg['customers'].append({
            'phone': phone,
            'masked': phone[:3] + '****' + phone[-4:] if len(phone) >= 7 else phone,
            'orders': c['orders'],
            'amount': round(c['amount'], 2),
            'sales': '、'.join(sorted(c['sales'])),
            'repeat': '复购' if c['orders'] > 1 else '首次',
        })
    sg['customers'].sort(key=lambda x: (-x['amount'], x['phone']))

    # 渠道维度
    _ch = defaultdict(lambda: {'orders': 0, 'amount': 0.0})
    for r in goods_rows:
        c = _ch[r['channel']]
        c['orders'] += 1
        c['amount'] += r['amount']
    for name, c in _ch.items():
        sg['channels'].append({
            'name': name,
            'orders': c['orders'],
            'amount': round(c['amount'], 2),
            'share': round(c['amount'] / sg['total_amount'] * 100, 1) if sg['total_amount'] else 0,
        })
    sg['channels'].sort(key=lambda x: (-x['amount'], x['name']))

    # 月度维度（仅经营品订单，设备行无下单时间）
    _mo = defaultdict(lambda: {'orders': 0, 'amount': 0.0})
    for r in _ord:
        if not r['month']:
            continue
        m = _mo[r['month']]
        m['orders'] += 1
        m['amount'] += r['amount']
    for m, c in _mo.items():
        sg['months'].append({'month': m, 'orders': c['orders'], 'amount': round(c['amount'], 2)})
    sg['months'].sort(key=lambda x: x['month'])

# 三诺商品区块：HTML 片段
sg_advisor_rows = ""
for i, a in enumerate(sg['advisors'], 1):
    sg_advisor_rows += f"""
            <tr>
                <td class="sg-nw">{i}</td>
                <td class="sg-nw"><strong>{a['name']}</strong></td>
                <td class="sg-nw">{a['orders']}</td>
                <td class="sg-nw">¥{a['goods_amount']:,.2f}</td>
                <td class="sg-nw">{'¥' + format(a['device_amount'], ',.2f') if a['device_amount'] else '—'}</td>
                <td class="sg-nw">¥{a['total_amount']:,.2f}</td>
                <td class="sg-nw">{a['share']}%</td>
                <td class="sg-nw">{a['customers']}</td>
                <td class="sg-nw">¥{a['asp']:,.2f}</td>
                <td>{a['top_product']}</td>
                <td class="sg-nw">{a['top_channel']}</td>
            </tr>"""
sg_advisor_rows += f"""
            <tr style="background:#f8f9fa; font-weight:600;">
                <td></td>
                <td>合计/均值</td>
                <td>{sg['orders']}</td>
                <td>¥{sg['goods_amount']:,.2f}</td>
                <td>¥{sg['device_amount']:,.2f}</td>
                <td>¥{sg['total_amount']:,.2f}</td>
                <td>100%</td>
                <td>{len(sg['customer_set'])}</td>
                <td>¥{(sg['goods_amount'] / sg['orders'] if sg['orders'] else 0):,.2f}</td>
                <td>—</td>
                <td>—</td>
            </tr>"""

sg_product_rows = ""
for i, p in enumerate(sg['products'], 1):
    sg_product_rows += f"""
            <tr>
                <td class="sg-nw">{i}</td>
                <td>{p['title']}</td>
                <td class="sg-nw">{p['orders']}</td>
                <td class="sg-nw">¥{p['amount']:,.2f}</td>
                <td class="sg-nw">{p['share']}%</td>
                <td class="sg-nw">{p['sales']}</td>
                <td class="sg-nw">{p['channel']}</td>
            </tr>"""

sg_cust_rows = ""
for i, c in enumerate(sg['customers'], 1):
    sg_cust_rows += f"""
            <tr>
                <td class="sg-nw">{i}</td>
                <td class="sg-nw">{c['masked']}</td>
                <td class="sg-nw">{c['sales']}</td>
                <td class="sg-nw">{c['orders']}</td>
                <td class="sg-nw">¥{c['amount']:,.2f}</td>
                <td class="sg-nw">{c['repeat']}</td>
            </tr>"""

sg_channel_rows = ""
for c in sg['channels']:
    sg_channel_rows += f"""
            <tr>
                <td class="sg-nw">{c['name']}</td>
                <td class="sg-nw">{c['orders']}</td>
                <td class="sg-nw">¥{c['amount']:,.2f}</td>
                <td class="sg-nw">{c['share']}%</td>
            </tr>"""

sg_month_rows = ""
for m in sg['months']:
    sg_month_rows += f"""
            <tr>
                <td class="sg-nw">{m['month'].replace('-', '年')}月</td>
                <td class="sg-nw">{m['orders']}</td>
                <td class="sg-nw">¥{m['amount']:,.2f}</td>
            </tr>"""

# 订单流水表：设备补录行标注出来
sg_order_rows = ""
_sg_sorted = sorted(
    goods_rows,
    key=lambda r: (r['datetime'] or datetime(1970, 1, 1), r['title']),
    reverse=True,
)
for i, r in enumerate(_sg_sorted, 1):
    badge = '<span class="badge badge-blue">设备补录</span>' if r['is_device'] else (r['status'] or '—')
    phone_disp = (r['phone'][:3] + '****' + r['phone'][-4:]) if len(r['phone']) >= 7 else '—'
    sg_order_rows += f"""
            <tr>
                <td class="sg-nw">{i}</td>
                <td class="sg-nw">{r['sales']}</td>
                <td class="sg-nw">{phone_disp}</td>
                <td class="sg-nw">{r['order_no'] or '—'}</td>
                <td>{r['title_raw']}</td>
                <td>{r['spec'] or '—'}</td>
                <td class="sg-nw">¥{r['amount']:,.2f}</td>
                <td class="sg-nw">{r['settle'] or '—'}</td>
                <td class="sg-nw">{badge}</td>
                <td class="sg-nw">{r['datetime'].strftime('%Y-%m-%d %H:%M:%S') if r['datetime'] else '—'}</td>
            </tr>"""

sg_chart_json = json.dumps({
    'labels': [a['name'] for a in sg['advisors']],
    'goods': [a['goods_amount'] for a in sg['advisors']],
    'device': [a['device_amount'] for a in sg['advisors']],
    'orders': [a['orders'] for a in sg['advisors']],
}, ensure_ascii=False)

sg_prod_chart_json = json.dumps({
    'labels': [p['title'] for p in sg['products']],
    'values': [p['amount'] for p in sg['products']],
}, ensure_ascii=False)

# 数据质量提示（实测得出，非模板话术）
sg_quality = []
if sg['available']:
    sg_quality.append('汇总表「经营品金额」合计单元格为空，本区块全部指标由明细行重算，不引用汇总表硬编码值。')
    if sg['device_amount']:
        sg_quality.append(f'BGM/CGM 设备行（含手工补录行及带订单号的销售流水）单列「设备」，计入金额但不计入经营品订单数与成交客户（占总额 {round(sg["device_amount"] / sg["total_amount"] * 100, 1)}%）。')
    # 同客户 + 同商品 + 同金额 + 60 秒内的疑似重复录入
    _seen = defaultdict(list)
    for r in _ord:
        _seen[(r['phone'], r['title'], r['amount'])].append(r)
    for key, lst in _seen.items():
        if len(lst) > 1:
            lst2 = sorted(lst, key=lambda x: x['datetime'] or datetime(1970, 1, 1))
            gap = (lst2[-1]['datetime'] - lst2[0]['datetime']).total_seconds() if lst2[0]['datetime'] else None
            if gap is not None and gap <= 60:
                sg_quality.append(f'疑似重复录入：{key[1]}（{key[0][:3]}****{key[0][-4:]}）同额 ¥{key[2]:,.2f} 两单间隔 {int(gap)} 秒，订单数含此 {len(lst)} 单，待业务裁定。')
    if sg['months']:
        _span = f"{sg['months'][0]['month']} ~ {sg['months'][-1]['month']}"
        sg_quality.append(f'快照覆盖区间仅 {_span}（{len(sg["months"])} 个月、{sg["orders"]} 单经营品），非完整周期，勿用于趋势外推。')
    sg_quality.append('数据源为商城导出快照而非实时流水，后续更新请覆盖「臻选私域/三诺自营商品成交订单.xlsx」并重跑；旧副本 data/三诺商品分销员汇总.xlsx 仅作回退。')
sg_quality_html = ''.join(f'<br>• {q}' for q in sg_quality)

# 三诺商品区块 HTML（整块在此拼装，主模板只需插入 {sg_block}）
sg_src_name = os.path.basename(sg['source'])
if sg['available']:
    sg_block = f"""
<div class="sg-wrap">
<div class="dashboard sg-grid">
    <div class="card full-width">
        <div class="card-title">🏪 三诺商品销售顾问明细</div>
        <div class="sg-banner">
            <strong>独立业务线</strong>：三诺商城自有商品（慢糖系列 / 低计划 / 百合康保健食品）与 CGM·BGM 设备销售，
            同样由顾问在社群内推广。与上方「华大益生菌」订单口径完全独立，<strong>不并入上方营收合计</strong>。<br>
            数据源：<code>{sg_src_name}</code>（商城导出快照）｜覆盖顾问 {len(sg['advisors'])} 人
            （未出现在快照中的顾问表示该时段无三诺商品成交，非业绩为 0）
        </div>
        <div class="mc-summary">
            <div class="mc-chip"><span class="chip-label">销售额合计</span><span class="chip-value">¥{sg['total_amount']:,.2f}</span></div>
            <div class="mc-chip"><span class="chip-label">经营品订单</span><span class="chip-value">{sg['orders']} 单</span></div>
            <div class="mc-chip"><span class="chip-label">成交客户</span><span class="chip-value">{len(sg['customer_set'])} 人</span></div>
            <div class="mc-chip"><span class="chip-label">覆盖顾问</span><span class="chip-value">{len(sg['advisors'])} 人</span></div>
            <div class="mc-chip"><span class="chip-label">设备销售</span><span class="chip-value">¥{sg['device_amount']:,.2f}</span></div>
        </div>
        <div class="chart-wrap" style="height: 320px;"><canvas id="sgChart"></canvas></div>
        <div class="mc-table-wrap">
            <table>
                <thead><tr><th class="sg-nw">#</th><th class="sg-nw">顾问</th><th class="sg-nw">订单数</th><th class="sg-nw">经营品金额</th><th class="sg-nw">设备金额</th><th class="sg-nw">合计金额</th><th class="sg-nw">营收占比</th><th class="sg-nw">成交客户</th><th class="sg-nw">客单价</th><th>主力商品</th><th class="sg-nw">主力渠道</th></tr></thead>
                <tbody>{sg_advisor_rows}</tbody>
            </table>
        </div>
        <div class="chart-note">
            口径：订单数与客单价仅计经营品真实订单，设备补录行不计入；客单价 = 经营品金额 ÷ 订单数；
            营收占比 = 顾问合计金额 ÷ 全员合计金额 ¥{sg['total_amount']:,.2f}。
        </div>
    </div>
</div>

<div class="dashboard sg-grid">
    <div class="card">
        <div class="card-title">🏷️ 商品销售明细</div>
        <div class="chart-wrap" style="height: 300px;"><canvas id="sgProdChart"></canvas></div>
        <div class="mc-table-wrap">
            <table>
                <thead><tr><th class="sg-nw">#</th><th>商品</th><th class="sg-nw">订单数</th><th class="sg-nw">销售额</th><th class="sg-nw">占比</th><th class="sg-nw">顾问</th><th class="sg-nw">渠道</th></tr></thead>
                <tbody>{sg_product_rows}</tbody>
            </table>
        </div>
    </div>
    <div class="card">
        <div class="card-title">👥 客户与渠道分布</div>
        <div class="sub-title">成交客户</div>
        <table>
            <thead><tr><th class="sg-nw">#</th><th class="sg-nw">客户</th><th class="sg-nw">顾问</th><th class="sg-nw">订单数</th><th class="sg-nw">金额</th><th class="sg-nw">类型</th></tr></thead>
            <tbody>{sg_cust_rows}</tbody>
        </table>
        <div class="sub-title">渠道结构</div>
        <table>
            <thead><tr><th class="sg-nw">渠道</th><th class="sg-nw">订单数</th><th class="sg-nw">金额</th><th class="sg-nw">占比</th></tr></thead>
            <tbody>{sg_channel_rows}</tbody>
        </table>
        <div class="sub-title">月度趋势（经营品）</div>
        <table>
            <thead><tr><th class="sg-nw">月份</th><th class="sg-nw">订单数</th><th class="sg-nw">金额</th></tr></thead>
            <tbody>{sg_month_rows}</tbody>
        </table>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">📦 三诺商品订单流水</div>
        <div class="mc-table-wrap">
            <table>
                <thead><tr><th class="sg-nw">#</th><th class="sg-nw">顾问</th><th class="sg-nw">客户</th><th class="sg-nw">订单号</th><th>商品标题</th><th>规格</th><th class="sg-nw">成交金额</th><th class="sg-nw">结算状态</th><th class="sg-nw">订单状态</th><th class="sg-nw">下单时间</th></tr></thead>
                <tbody>{sg_order_rows}</tbody>
            </table>
        </div>
        <div class="highlight" style="margin-top:16px;">
            ⚠️ <strong>数据质量与口径提示</strong>：{sg_quality_html}
        </div>
    </div>
</div>
</div>
"""
else:
    sg_block = """
<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">🏪 三诺商品销售顾问明细</div>
        <div class="sg-banner">
            未找到三诺商品数据源（期望 <code>~/Documents/臻选&amp;芥子/臻选私域/三诺自营商品成交订单.xlsx</code>，或回退 <code>data/三诺商品分销员汇总.xlsx</code> / <code>~/Downloads/分销员汇总_*.xlsx</code>）。
            请放置商城导出的快照后重跑构建脚本。
        </div>
    </div>
</div>
"""

# 三诺商品图表脚本（普通字符串，CSS/JS 花括号无需转义）
sg_js = """
// 三诺商品销售顾问明细
const SG_DATA = __SG_CHART__;
const SG_PROD = __SG_PROD__;

new Chart(document.getElementById('sgChart'), {
    type: 'bar',
    data: {
        labels: SG_DATA.labels,
        datasets: [
            { label: '经营品金额 (¥)', data: SG_DATA.goods, backgroundColor: '#667eea', borderRadius: 6, yAxisID: 'y', order: 2 },
            { label: '设备金额 (¥)', data: SG_DATA.device, backgroundColor: '#43e97b', borderRadius: 6, yAxisID: 'y', order: 2 },
            { label: '订单数', data: SG_DATA.orders, type: 'line', borderColor: '#f093fb', backgroundColor: 'transparent', borderWidth: 2, pointRadius: 4, pointBackgroundColor: '#f093fb', tension: 0.3, yAxisID: 'y1', order: 1 }
        ]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: { legend: { position: 'top', labels: { usePointStyle: true } } },
        scales: {
            x: { stacked: true },
            y: { stacked: true, position: 'left', title: { display: true, text: '金额 (¥)' }, grid: { color: '#f0f0f0' } },
            y1: { position: 'right', title: { display: true, text: '订单数' }, grid: { display: false }, min: 0 }
        }
    }
});

new Chart(document.getElementById('sgProdChart'), {
    type: 'bar',
    data: {
        labels: SG_PROD.labels,
        datasets: [{ label: '销售额 (¥)', data: SG_PROD.values, backgroundColor: '#4facfe', borderRadius: 6 }]
    },
    options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: { x: { grid: { color: '#f0f0f0' } } }
    }
});
"""
sg_js = sg_js.replace('__SG_CHART__', sg_chart_json).replace('__SG_PROD__', sg_prod_chart_json)

# 产品数据
prod_labels = [p[0] for p in product_sorted]
prod_values = [round(p[1]['revenue'], 2) for p in product_sorted]
prod_colors = ['#FF6B6B','#4ECDC4','#45B7D1','#96CEB4','#FFEAA7','#DFE6E9','#FDCB6E','#E17055','#00B894']

# 产品数量数据（按订单数排序）
product_qty_sorted = sorted(product_stats.items(), key=lambda x: x[1]['orders'], reverse=True)
prod_qty_labels = [p[0] for p in product_qty_sorted]
prod_qty_values = [p[1]['orders'] for p in product_qty_sorted]
total_qty = sum(prod_qty_values)

# 需求数据
demand_labels = [d[0] for d in demand_sorted]
demand_values = [d[1] for d in demand_sorted]

# 顾问数据
csl_names = [c[0] for c in counselor_sorted]
csl_revenue = [round(c[1]['revenue'], 2) for c in counselor_sorted]
csl_orders = [c[1]['orders'] for c in counselor_sorted]
csl_customers = [len(c[1]['customers']) for c in counselor_sorted]

# 顾问人效数据（客户基盘/转化率/客均产出/流失率）
csl_base = [base_data.get(n, {}).get('base', 0) for n in csl_names]
csl_churn = [base_data.get(n, {}).get('churn', 0) for n in csl_names]
csl_conv_rate = [round(len(counselor_stats[n]['customers']) / b * 100, 1) if b else 0 for n, b in zip(csl_names, csl_base)]
csl_rev_per_cust = [round(counselor_stats[n]['revenue'] / b, 1) if b else 0 for n, b in zip(csl_names, csl_base)]
csl_churn_rate = [round(c / (b + c) * 100, 1) if (b + c) else 0 for n, b, c in zip(csl_names, csl_base, csl_churn)]
overall_conv = round(unique_phones / total_base * 100, 1) if total_base else 0
overall_rev_per_cust = round(total_revenue / total_base, 1) if total_base else 0
overall_churn_rate = round(total_churn_all / (total_base + total_churn_all) * 100, 1) if (total_base + total_churn_all) else 0

# 性别
g_labels = [g[0] for g in gender_stats.most_common()]
g_values = [g[1] for g in gender_stats.most_common()]

# 年龄
ag_labels = list(age_groups.keys())
ag_values = list(age_groups.values())

# 省份 — 纯省名，确保完整显示
prov_top_raw = province_stats.most_common(10)
prov_labels = [p[0] for p in prov_top_raw]
prov_values = [p[1] for p in prov_top_raw]

# 城市分布
city_stats = Counter(r['city'] for r in rows if r['city'])
city_top = city_stats.most_common(10)
city_labels = [c[0] for c in city_top]
city_values = [c[1] for c in city_top]

# 时段
all_hours = list(range(24))
hour_labels = [f"{h}:00" for h in all_hours]
hour_values = [hour_stats.get(h, 0) for h in all_hours]

# Top 客户
top_cust_rows = ""
for i, (phone, data) in enumerate(top_sorted[:10], 1):
    name = data.get('name', phone)
    top_cust_rows += f"""
    <tr>
        <td>{i}</td>
        <td>{name}</td>
        <td>{'、'.join(sorted(data.get('sales', [])))}</td>
        <td>{phone[:3]}****{phone[-4:]}</td>
        <td>¥{data['total']:,.0f}</td>
        <td>{data['orders']}单</td>
        <td>{data.get('demand', '')}</td>
        <td>{data.get('province', '')} {data.get('city', '')}</td>
        <td>{'、'.join(sorted(data['products'])[:3])}</td>
    </tr>"""

latest_date = max(r['date'] for r in rows if r.get('date') != 'unknown')
latest_date_str = str(latest_date).replace('2026-0', '').replace('2026-', '')
# 最新动态摘要
latest_orders = sorted([r for r in rows if r.get('date') != 'unknown'], key=lambda r: r['date'], reverse=True)[:3]
latest_summary = []
for r in latest_orders:
    latest_summary.append(f"{r['date']} {r['sales']} {r['category']} ¥{r['amount']:,.0f}（{r.get('name','') or '未知客户'}）")

html = f"""<!DOCTYPE html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>三诺&华大私域成交数据看板（截至{latest_date_str}）</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei', sans-serif; background: #f0f2f5; color: #333; padding: 20px; }}
.header {{ background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: #fff; padding: 30px 40px; border-radius: 16px; margin-bottom: 24px; }}
.header h1 {{ font-size: 24px; font-weight: 600; margin-bottom: 8px; }}
.header p {{ opacity: 0.85; font-size: 14px; }}
.kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 24px; }}
.kpi-card {{ background: #fff; border-radius: 12px; padding: 20px 24px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
.kpi-label {{ font-size: 13px; color: #888; margin-bottom: 6px; }}
.kpi-value {{ font-size: 28px; font-weight: 700; }}
.kpi-sub {{ font-size: 12px; color: #999; margin-top: 4px; }}
.kpi-up {{ color: #27ae60; }}
.kpi-down {{ color: #e74c3c; }}
.dashboard {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 16px; }}
@media (max-width: 960px) {{ .dashboard {{ grid-template-columns: 1fr; }} }}
.card {{ background: #fff; border-radius: 12px; padding: 20px 24px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
.card-title {{ font-size: 16px; font-weight: 600; margin-bottom: 16px; color: #333; display: flex; align-items: center; gap: 8px; }}
.chart-wrap {{ position: relative; width: 100%; }}
.chart-wrap canvas {{ max-height: 280px; }}
.chart-note {{ margin-top: 10px; font-size: 12px; color: #888; line-height: 1.5; }}
.full-width {{ grid-column: 1 / -1; }}
table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
th {{ background: #f8f9fa; padding: 10px 12px; text-align: left; font-weight: 600; color: #555; border-bottom: 2px solid #e9ecef; }}
td {{ padding: 10px 12px; border-bottom: 1px solid #f0f0f0; }}
tr:hover td {{ background: #fafbfc; }}
.highlight {{ background: #FFF3CD; font-weight: 600; padding: 10px 16px; border-radius: 8px; border-left: 4px solid #ffc107; margin-bottom: 16px; font-size: 13px; }}
.footer {{ text-align: center; padding: 20px; color: #aaa; font-size: 12px; }}
.badge {{ display: inline-block; padding: 2px 8px; border-radius: 10px; font-size: 11px; font-weight: 500; }}
.badge-green {{ background: #d4edda; color: #155724; }}
.badge-red {{ background: #f8d7da; color: #721c24; }}
.badge-blue {{ background: #d1ecf1; color: #0c5460; }}
.picker-wrap {{ margin-left: auto; display: inline-flex; align-items: center; gap: 8px; font-size: 13px; font-weight: 400; color: #6b7484; }}
.picker-wrap select {{ padding: 6px 10px; border: 1px solid #dfe3e8; border-radius: 8px; background: #fff; font-size: 13px; color: #333; cursor: pointer; }}
.picker-wrap select:focus {{ outline: none; border-color: #667eea; }}
.mc-summary {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin-bottom: 18px; }}
.mc-chip {{ background: #f7f9fc; border: 1px solid #e8ecf3; border-radius: 10px; padding: 12px 14px; display: flex; flex-direction: column; gap: 4px; }}
.chip-label {{ font-size: 12px; color: #8a93a3; }}
.chip-value {{ font-size: 19px; font-weight: 700; color: #33415c; }}
.mc-table-wrap {{ margin-top: 20px; }}
.sub-title {{ font-size: 13px; font-weight: 600; color: #6b7484; margin: 16px 0 8px; padding-left: 8px; border-left: 3px solid #667eea; }}
.sg-banner {{ background: #f0f4ff; border: 1px solid #dbe4ff; border-left: 4px solid #667eea; border-radius: 8px; padding: 12px 16px; font-size: 12.5px; color: #4a5568; margin-bottom: 18px; line-height: 1.7; }}
.sg-banner code {{ background: #e6ecff; color: #4c51bf; padding: 1px 6px; border-radius: 4px; font-size: 12px; }}
.dashboard.sg-grid {{ align-items: start; }}
.sg-wrap td.sg-nw, .sg-wrap th.sg-nw {{ white-space: nowrap; }}
</style>
</head>
<body>

<div class="header">
    <h1>📊 三诺&华大 私域成交数据看板</h1>
    <p>数据截至 {max(r['date'] for r in rows if r.get('date') != 'unknown')} | 数据源：三诺&华大成交用户清单 | 自动生成</p>
</div>

<div class="kpi-grid">
    <div class="kpi-card">
        <div class="kpi-label">💰 累计营收</div>
        <div class="kpi-value">¥{total_revenue:,.0f}</div>
        <div class="kpi-sub">较上期 ¥6,999 → <span class="kpi-up">+¥{total_revenue - 6999.70:,.0f}</span></div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">📦 累计订单</div>
        <div class="kpi-value">{total_orders}</div>
        <div class="kpi-sub">较上期 17单 → <span class="kpi-up">+{total_orders - 17}单</span></div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">👤 成交客户</div>
        <div class="kpi-value">{unique_phones}</div>
        <div class="kpi-sub">复购客户 {repeat_customers}人</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">📊 平均客单</div>
        <div class="kpi-value">¥{avg_order:,.0f}</div>
        <div class="kpi-sub">较上期 ¥411 → <span class="kpi-up">+¥{avg_order - 411.75:,.0f}</span></div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">🔁 复购率</div>
        <div class="kpi-value">{repeat_customers/unique_phones*100:.0f}%</div>
        <div class="kpi-sub">{repeat_customers}/{unique_phones} 客户复购</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">🛒 顾问数量</div>
        <div class="kpi-value">{len(counselor_stats)}</div>
        <div class="kpi-sub">最新成交: {csl_names[0] if csl_names else '-'}</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">👥 客户基盘</div>
        <div class="kpi-value">{total_base:,}</div>
        <div class="kpi-sub">{len(counselor_stats)}位顾问服务中</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">🎯 整体转化率</div>
        <div class="kpi-value">{overall_conv}%</div>
        <div class="kpi-sub">{total_orders}单 / {total_base:,}客户</div>
    </div>
</div>

<div class="highlight">
    ⚠️ <strong>最新动态</strong>：<br>{'<br>'.join(f'• {s}' for s in latest_summary)}
</div>

<div class="dashboard">
    <div class="card">
        <div class="card-title">📈 日成交趋势</div>
        <div class="chart-wrap"><canvas id="dailyChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">🏆 顾问业绩对比</div>
        <div class="chart-wrap"><canvas id="counselorChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">📅 月度成交趋势</div>
        <div class="chart-wrap" style="height: 320px;"><canvas id="monthlyChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">📅 月度数据明细</div>
        <table>
            <thead><tr><th>月份</th><th>订单数</th><th>营收</th><th>成交客户</th><th>月均客单</th></tr></thead>
            <tbody>{monthly_table_rows}</tbody>
        </table>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">
            🗓️ 当月顾问销售情况
            <span class="picker-wrap">
                <span>月份</span>
                <select id="mcMonthSelect">{mc_month_options}</select>
            </span>
        </div>
        <div class="mc-summary">
            <div class="mc-chip"><span class="chip-label">当月营收</span><span class="chip-value" id="mcRev">¥{mc_tot_rev:,.0f}</span></div>
            <div class="mc-chip"><span class="chip-label">当月订单</span><span class="chip-value" id="mcOrders">{mc_tot_orders} 单</span></div>
            <div class="mc-chip"><span class="chip-label">成交客户</span><span class="chip-value" id="mcCust">{mc_tot_cust} 人</span></div>
            <div class="mc-chip"><span class="chip-label">有成交顾问</span><span class="chip-value" id="mcActive">{len(mc_default_items)} 人</span></div>
        </div>
        <div class="chart-wrap" style="height: 320px;"><canvas id="mcChart"></canvas></div>
        <div class="mc-table-wrap">
            <table>
                <thead><tr><th>#</th><th>顾问</th><th>订单数</th><th>营收</th><th>成交客户</th><th>客单价</th><th>营收占比</th><th>当月单客价值</th><th>主力产品</th></tr></thead>
                <tbody id="mcTableBody">{mc_table_rows}</tbody>
            </table>
        </div>
        <div class="chart-note">
            口径：默认展示{mc_scope_text}，可切换月份；单客价值 = 当月营收 ÷ 该顾问客户基盘（基盘为累计值，啦啦/ella 等无基盘记录显示「—」）。<br>
            当月未开单顾问：{mc_zero_text}（顾问总人数 {len(counselor_stats)} 人）
        </div>
    </div>
</div>

{sg_block}
<div class="dashboard">
    <div class="card">
        <div class="card-title">🎯 顾问转化率对比</div>
        <div class="chart-wrap"><canvas id="conversionChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">📊 顾问客均产出（¥/客户）</div>
        <div class="chart-wrap"><canvas id="revPerCustChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card">
        <div class="card-title">🍩 产品营收结构</div>
        <div class="chart-wrap"><canvas id="productChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">📦 产品销量结构</div>
        <div class="chart-wrap"><canvas id="productQtyChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card">
        <div class="card-title">🎯 客户需求分布</div>
        <div class="chart-wrap"><canvas id="demandChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">👥 性别×年龄分布（堆叠）</div>
        <div class="chart-wrap"><canvas id="genderAgeChart"></canvas></div>
        <div class="chart-note">基于 {age_known} 单有年龄记录的数据统计（{age_missing} 单未填年龄，不计入分组）</div>
    </div>
</div>

<div class="dashboard">
    <div class="card">
        <div class="card-title">👫 性别占比</div>
        <div class="chart-wrap"><canvas id="genderChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">⏰ 下单时段分布</div>
        <div class="chart-wrap"><canvas id="hourChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card">
        <div class="card-title">📍 省份分布 Top10</div>
        <div class="chart-wrap"><canvas id="provinceChart"></canvas></div>
    </div>
    <div class="card">
        <div class="card-title">🏙️ 城市分布 Top10</div>
        <div class="chart-wrap"><canvas id="cityChart"></canvas></div>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">⭐ 高价值客户 Top10</div>
        <table>
            <thead><tr><th>#</th><th>姓名</th><th>服务顾问</th><th>手机</th><th>累计消费</th><th>订单</th><th>需求</th><th>所在地</th><th>产品</th></tr></thead>
            <tbody>{top_cust_rows}</tbody>
        </table>
    </div>
</div>

<div class="dashboard">
    <div class="card full-width">
        <div class="card-title">📋 顾问业绩明细</div>
        <table>
            <thead><tr><th>顾问</th><th>订单数</th><th>营收</th><th>客单价</th><th>成交客户</th><th>客户基盘</th><th>转化率</th><th>客均产出</th><th>流失率</th><th>营收占比</th></tr></thead>
            <tbody>
"""
for i, cname in enumerate(csl_names):
    s = counselor_stats[cname]
    share = s['revenue'] / total_revenue * 100
    asp = s['revenue'] / s['orders']
    c_count = len(s['customers'])
    b = csl_base[i]
    html += f"""
            <tr>
                <td><strong>{cname}</strong></td>
                <td>{s['orders']}</td>
                <td>¥{s['revenue']:,.0f}</td>
                <td>¥{asp:,.0f}</td>
                <td>{c_count}</td>
                <td>{b:,}</td>
                <td><strong>{csl_conv_rate[i]}%</strong></td>
                <td>¥{csl_rev_per_cust[i]}</td>
                <td>{csl_churn_rate[i]}%</td>
                <td>{share:.1f}%</td>
            </tr>"""

html += f"""
            <tr style="background:#f8f9fa; font-weight:600;">
                <td>合计/均值</td>
                <td>{total_orders}</td>
                <td>¥{total_revenue:,.0f}</td>
                <td>¥{avg_order:,.0f}</td>
                <td>{unique_phones}</td>
                <td>{total_base:,}</td>
                <td><strong>{overall_conv}%</strong></td>
                <td>¥{overall_rev_per_cust}</td>
                <td>{overall_churn_rate}%</td>
                <td>100%</td>
            </tr>
            </tbody>
        </table>
    </div>
</div>

<div class="footer">
    三诺&华大私域成交数据看板 | 数据截至 {latest_date} | 自动生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}
</div>

<script>
const COLORS = ['#667eea','#764ba2','#f093fb','#4facfe','#43e97b','#fa709a','#fee140','#30cfd0','#a8edea','#fed6e3'];

// 日成交趋势
new Chart(document.getElementById('dailyChart'), {{
    type: 'bar',
    data: {{
        labels: {date_labels_json},
        datasets: [
            {{
                label: '营收 (¥)',
                data: {date_revenue_json},
                backgroundColor: '#667eea',
                borderRadius: 6,
                yAxisID: 'y',
                order: 1
            }},
            {{
                label: '订单数',
                data: {date_orders_json},
                type: 'line',
                borderColor: '#f093fb',
                backgroundColor: 'transparent',
                borderWidth: 2,
                pointRadius: 4,
                pointBackgroundColor: '#f093fb',
                tension: 0.3,
                yAxisID: 'y1',
                order: 0
            }}
        ]
    }},
    options: {{
        responsive: true,
        maintainAspectRatio: false,
        interaction: {{ mode: 'index', intersect: false }},
        plugins: {{ legend: {{ position: 'top', labels: {{ usePointStyle: true }} }} }},
        scales: {{
            y: {{ position: 'left', title: {{ display: true, text: '营收 (¥)' }}, grid: {{ color: '#f0f0f0' }} }},
            y1: {{ position: 'right', title: {{ display: true, text: '订单数' }}, grid: {{ display: false }}, min: 0 }}
        }}
    }}
}});

// 当月顾问销售情况（可切换月份）
const MC_DATA = {mc_payload_json};
const MC_COLORS = ['#667eea','#764ba2','#4facfe','#43e97b','#30cfd0','#f093fb','#fa709a','#fee140','#a8edea'];

const mcChart = new Chart(document.getElementById('mcChart'), {{
    type: 'bar',
    data: {{
        labels: [],
        datasets: [
            {{
                label: '营收 (¥)',
                data: [],
                backgroundColor: MC_COLORS,
                borderRadius: 6,
                yAxisID: 'y',
                order: 1
            }},
            {{
                label: '订单数',
                data: [],
                type: 'line',
                borderColor: '#43e97b',
                backgroundColor: 'transparent',
                borderWidth: 2,
                pointRadius: 4,
                pointBackgroundColor: '#43e97b',
                tension: 0.3,
                yAxisID: 'y1',
                order: 0
            }}
        ]
    }},
    options: {{
        responsive: true,
        maintainAspectRatio: false,
        interaction: {{ mode: 'index', intersect: false }},
        plugins: {{ legend: {{ position: 'top', labels: {{ usePointStyle: true }} }} }},
        scales: {{
            y: {{ position: 'left', title: {{ display: true, text: '营收 (¥)' }}, grid: {{ color: '#f0f0f0' }} }},
            y1: {{ position: 'right', title: {{ display: true, text: '订单数' }}, grid: {{ display: false }}, min: 0 }}
        }}
    }}
}});

function mcFmt(v) {{ return '¥' + Number(v).toLocaleString('zh-CN', {{ maximumFractionDigits: 0 }}); }}

function mcRender(m) {{
    const d = MC_DATA[m];
    if (!d) return;
    const items = d.items;
    mcChart.data.labels = items.map(it => it.name);
    mcChart.data.datasets[0].data = items.map(it => it.revenue);
    mcChart.data.datasets[0].backgroundColor = items.map((_, i) => MC_COLORS[i % MC_COLORS.length]);
    mcChart.data.datasets[1].data = items.map(it => it.orders);
    mcChart.update();

    document.getElementById('mcRev').textContent = mcFmt(d.revenue);
    document.getElementById('mcOrders').textContent = d.orders + ' 单';
    document.getElementById('mcCust').textContent = d.customers + ' 人';
    document.getElementById('mcActive').textContent = items.length + ' 人';

    let rows = '';
    items.forEach((it, i) => {{
        rows += '<tr><td>' + (i + 1) + '</td>'
              + '<td><strong>' + it.name + '</strong></td>'
              + '<td>' + it.orders + '</td>'
              + '<td>' + mcFmt(it.revenue) + '</td>'
              + '<td>' + it.customers + '</td>'
              + '<td>¥' + Math.round(it.asp) + '</td>'
              + '<td>' + it.share + '%</td>'
              + '<td>' + (it.vpc ? '¥' + Number(it.vpc).toFixed(1) : '—') + '</td>'
              + '<td>' + it.top + '</td></tr>';
    }});
    rows += '<tr style="background:#f8f9fa; font-weight:600;">'
          + '<td></td><td>合计/均值</td>'
          + '<td>' + d.orders + '</td>'
          + '<td>' + mcFmt(d.revenue) + '</td>'
          + '<td>' + d.customers + '</td>'
          + '<td>¥' + (d.orders ? Math.round(d.revenue / d.orders) : 0) + '</td>'
          + '<td>100%</td><td>—</td><td>—</td></tr>';
    document.getElementById('mcTableBody').innerHTML = rows;
}}

const mcSel = document.getElementById('mcMonthSelect');
if (mcSel) {{
    mcSel.addEventListener('change', function(e) {{ mcRender(e.target.value); }});
    mcRender(mcSel.value);
}}
{sg_js}

// 顾问业绩
new Chart(document.getElementById('counselorChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(csl_names)},
        datasets: [
            {{ label: '营收 (¥)', data: {json.dumps(csl_revenue)}, backgroundColor: COLORS.slice(0, {len(csl_names)}), borderRadius: 6 }}
        ]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ display: false }} }},
        scales: {{ y: {{ grid: {{ color: '#f0f0f0' }} }} }}
    }}
}});

// 顾问转化率对比（真实数据：成交客户/客户基盘）
new Chart(document.getElementById('conversionChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(csl_names)},
        datasets: [{{
            label: '转化率 (%)',
            data: {json.dumps(csl_conv_rate)},
            backgroundColor: COLORS.slice(0, {len(csl_names)}),
            borderRadius: 6,
        }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{
            legend: {{ display: false }},
            tooltip: {{ callbacks: {{ label: function(ctx) {{ const ci = ctx.dataIndex; return ctx.raw.toFixed(1) + '% (' + {json.dumps(csl_customers)}[ci] + '成交客户/' + {json.dumps(csl_base)}[ci] + '客户基盘)'; }} }} }}
        }},
        scales: {{
            y: {{ beginAtZero: true, grid: {{ color: '#f0f0f0' }}, title: {{ display: true, text: '转化率 (%)' }} }}
        }}
    }}
}});

// 客均产出（真实数据：营收/客户基盘）
new Chart(document.getElementById('revPerCustChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(csl_names)},
        datasets: [{{
            label: '客均产出 (¥)',
            data: {json.dumps(csl_rev_per_cust)},
            backgroundColor: COLORS.slice(0, {len(csl_names)}),
            borderRadius: 6,
        }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ display: false }} }},
        scales: {{ y: {{ beginAtZero: true, grid: {{ color: '#f0f0f0' }}, title: {{ display: true, text: '营收/客户 (¥)' }} }} }}
    }}
}});

// 产品营收结构
new Chart(document.getElementById('productChart'), {{
    type: 'doughnut',
    data: {{
        labels: {json.dumps(prod_labels)},
        datasets: [{{ data: {json.dumps(prod_values)}, backgroundColor: {json.dumps(prod_colors[:len(prod_labels)])}, borderWidth: 2, borderColor: '#fff' }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{
            legend: {{ position: 'right', labels: {{ padding: 12, usePointStyle: true, font: {{ size: 11 }} }} }},
            tooltip: {{ callbacks: {{ label: function(ctx) {{ return ctx.label + ': ¥' + ctx.raw.toLocaleString() + ' (' + (ctx.raw / {total_revenue} * 100).toFixed(1) + '%)'; }} }} }}
        }}
    }}
}});

// 产品销量结构
new Chart(document.getElementById('productQtyChart'), {{
    type: 'doughnut',
    data: {{
        labels: {json.dumps(prod_qty_labels)},
        datasets: [{{ data: {json.dumps(prod_qty_values)}, backgroundColor: {json.dumps(prod_colors[:len(prod_qty_labels)])}, borderWidth: 2, borderColor: '#fff' }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{
            legend: {{ position: 'right', labels: {{ padding: 12, usePointStyle: true, font: {{ size: 11 }} }} }},
            tooltip: {{ callbacks: {{ label: function(ctx) {{ return ctx.label + ': ' + ctx.raw + '单 (' + (ctx.raw / {total_qty} * 100).toFixed(1) + '%)'; }} }} }}
        }}
    }}
}});

// 需求分布
new Chart(document.getElementById('demandChart'), {{
    type: 'polarArea',
    data: {{
        labels: {json.dumps(demand_labels)},
        datasets: [{{ data: {json.dumps(demand_values)}, backgroundColor: ['#667eea','#764ba2','#f093fb','#4facfe','#ff6b6b','#2ecc71','#f39c12'], borderWidth: 2, borderColor: '#fff' }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ position: 'bottom', labels: {{ padding: 10, usePointStyle: true }} }} }}
    }}
}});

// 性别占比
new Chart(document.getElementById('genderChart'), {{
    type: 'doughnut',
    data: {{
        labels: {json.dumps(g_labels)},
        datasets: [{{ data: {json.dumps(g_values)}, backgroundColor: ['#4facfe','#f093fb'], borderWidth: 3, borderColor: '#fff' }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ position: 'bottom' }} }}
    }}
}});

// 性别×年龄堆叠柱状图（含总体）
const gaMale = {json.dumps([gender_age.get('男', {}).get(k, 0) for k in ag_labels])};
const gaFemale = {json.dumps([gender_age.get('女', {}).get(k, 0) for k in ag_labels])};
const gaTotal = gaMale.map((v,i) => v + gaFemale[i]);
new Chart(document.getElementById('genderAgeChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(ag_labels)},
        datasets: [
            {{ label: '👨 男', data: gaMale, backgroundColor: '#4facfe' }},
            {{ label: '👩 女', data: gaFemale, backgroundColor: '#f093fb' }}
        ]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{
            legend: {{ position: 'top', labels: {{ usePointStyle: true }} }},
            tooltip: {{
                callbacks: {{
                    footer: function(items) {{
                        const idx = items[0].dataIndex;
                        return '合计: ' + gaTotal[idx] + '人';
                    }}
                }}
            }}
        }},
        scales: {{
            x: {{ stacked: true, grid: {{ display: false }} }},
            y: {{ stacked: true, beginAtZero: true, grid: {{ color: '#f0f0f0' }}, title: {{ display: true, text: '人数' }} }}
        }}
    }},
    plugins: [{{
        id: 'totalLabels',
        afterDatasetsDraw(chart) {{
            const ctx = chart.ctx;
            const meta = chart.getDatasetMeta(0);
            ctx.font = 'bold 13px -apple-system, sans-serif';
            ctx.fillStyle = '#333';
            ctx.textAlign = 'center';
            meta.data.forEach((bar, i) => {{
                const t = gaTotal[i];
                if (t > 0) {{
                    ctx.fillText(t + '人', bar.x, bar.y - 8);
                }}
            }});
        }}
    }}]
}});

// 时段
new Chart(document.getElementById('hourChart'), {{
    type: 'line',
    data: {{
        labels: {json.dumps(hour_labels)},
        datasets: [{{ label: '下单数', data: {json.dumps(hour_values)}, borderColor: '#667eea', backgroundColor: 'rgba(102,126,234,0.1)', fill: true, tension: 0.4, pointRadius: 3 }}]
    }},
    options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ display: false }} }},
        scales: {{ y: {{ beginAtZero: true, grid: {{ color: '#f0f0f0' }} }} }}
    }}
}});

// 省份
new Chart(document.getElementById('provinceChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(prov_labels)},
        datasets: [{{ label: '订单数', data: {json.dumps(prov_values)}, backgroundColor: '#764ba2', borderRadius: 4 }}]
    }},
    options: {{
        indexAxis: 'y',
        responsive: true, maintainAspectRatio: false,
        layout: {{ padding: {{ left: 10 }} }},
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
            x: {{ beginAtZero: true, grid: {{ color: '#f0f0f0' }} }},
            y: {{
                ticks: {{ font: {{ size: 12 }}, autoSkip: false }}
            }}
        }}
    }}
}});

// 城市
new Chart(document.getElementById('cityChart'), {{
    type: 'bar',
    data: {{
        labels: {json.dumps(city_labels)},
        datasets: [{{ label: '订单数', data: {json.dumps(city_values)}, backgroundColor: '#4facfe', borderRadius: 4 }}]
    }},
    options: {{
        indexAxis: 'y',
        responsive: true, maintainAspectRatio: false,
        layout: {{ padding: {{ left: 10 }} }},
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
            x: {{ beginAtZero: true, grid: {{ color: '#f0f0f0' }} }},
            y: {{
                ticks: {{ font: {{ size: 12 }}, autoSkip: false }}
            }}
        }}
    }}
}});

// 月度成交趋势
new Chart(document.getElementById('monthlyChart'), {{
    type: 'bar',
    data: {{
        labels: {monthly_labels_json},
        datasets: [
            {{
                label: '营收 (¥)',
                data: {monthly_revenue_json},
                backgroundColor: '#667eea',
                borderRadius: 6,
                yAxisID: 'y',
                order: 1
            }},
            {{
                label: '订单数',
                data: {monthly_orders_json},
                type: 'line',
                borderColor: '#f093fb',
                backgroundColor: 'transparent',
                borderWidth: 2,
                pointRadius: 5,
                pointBackgroundColor: '#f093fb',
                tension: 0.3,
                yAxisID: 'y1',
                order: 0
            }}
        ]
    }},
    options: {{
        responsive: true,
        maintainAspectRatio: false,
        interaction: {{ mode: 'index', intersect: false }},
        plugins: {{
            legend: {{ position: 'top', labels: {{ usePointStyle: true }} }},
            tooltip: {{
                callbacks: {{
                    afterBody: function(items) {{
                        const i = items[0].dataIndex;
                        return '成交客户: ' + {monthly_customers_json}[i] + '人';
                    }}
                }}
            }}
        }},
        scales: {{
            y: {{ position: 'left', title: {{ display: true, text: '营收 (¥)' }}, grid: {{ color: '#f0f0f0' }} }},
            y1: {{ position: 'right', title: {{ display: true, text: '订单数' }}, grid: {{ display: false }}, min: 0 }}
        }}
    }}
}});
</script>
</body>
</html>
"""

output_path = '/Users/SaciNa/WorkBuddy/2026-05-26-15-30-31/三诺华大数据看板.html'
with open(output_path, 'w', encoding='utf-8') as f:
    f.write(html)

print(f"✅ 看板已生成: {output_path}")
print(f"\n═══ 数据摘要 ═══")
print(f"订单总数: {total_orders}")
print(f"总营收: ¥{total_revenue:,.2f}")
print(f"成交客户: {unique_phones}人 (复购{repeat_customers}人)")
print(f"平均客单: ¥{avg_order:,.0f}")
print(f"顾问数: {len(counselor_stats)}人")
print()
print("── 顾问业绩 ──")
for cname in csl_names:
    s = counselor_stats[cname]
    print(f"  {cname}: {s['orders']}单 ¥{s['revenue']:,.0f} ({s['revenue']/total_revenue*100:.1f}%)")
print()
print("── 产品营收 Top5 ──")
for i, (cat, s) in enumerate(product_sorted[:5], 1):
    print(f"  {i}. {cat}: {s['orders']}单 ¥{s['revenue']:,.0f}")
print()
print("── 日成交 ──")
for d in daily_sorted:
    print(f"  {d[0]}: {d[1]['orders']}单 ¥{d[1]['revenue']:,.0f}")
print()
print("── 月度成交 ──")
for m, s in monthly_sorted:
    avg = s['revenue'] / s['orders'] if s['orders'] else 0
    print(f"  {m}: {s['orders']}单 ¥{s['revenue']:,.0f} 客户{len(s['customers'])}人 客单¥{avg:,.0f}")
print()
print(f"── 当月顾问销售情况 · {mc_scope_text} ──")
for i, it in enumerate(mc_default_items, 1):
    print(f"  {i}. {it['name']}: {it['orders']}单 ¥{it['revenue']:,.0f} "
          f"客户{it['customers']}人 客单¥{it['asp']:,.0f} 占比{it['share']}% "
          f"单客价值{'¥' + format(it['vpc'], '.1f') if it['vpc'] else '—'} 主力产品{it['top']}")
print(f"  合计: {mc_tot_orders}单 ¥{mc_tot_rev:,.0f} 客户{mc_tot_cust}人 | 未开单: {mc_zero_text}")
print()
print("── 需求分布 ──")
for d, c in demand_sorted:
    print(f"  {d}: {c}人")
print()
print("── 高价值客户 Top5 ──")
for i, (phone, data) in enumerate(top_sorted[:5], 1):
    print(f"  {i}. {data['name']}: ¥{data['total']:,.0f} ({data['orders']}单)")

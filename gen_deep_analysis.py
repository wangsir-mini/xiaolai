#!/usr/bin/env python3
"""
业绩深度多维分析报告生成器
生成 index.html —— 比基础仪表盘多 10+ 个分析维度
"""

import openpyxl, json, re, math, calendar, datetime
from collections import Counter, defaultdict
from statistics import median, stdev, mean

DATE_ROW_RE = re.compile(r'^\d+\s*[日号]?\s*(?:(?:周|星期|礼拜)[一二三四五六日天0-9])?\s*$')

def is_date_label(value, amount=None):
    """A 列像日期且 B 列为 0 时，判断为日期行。"""
    if not DATE_ROW_RE.match(str(value).strip()):
        return False
    return amount == 0

def analyze_sheet(ws):
    amounts = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        a, b = row[0], row[1]
        if a is None: continue
        name = str(a).strip()
        if name.startswith('收入:') or name.startswith('收入：'): continue
        amount = None
        try:
            amount = int(b) if b is not None else None
        except (TypeError, ValueError):
            amount = None
        if is_date_label(name, amount): continue
        if b is None: continue
        if amount is None or amount == 0: continue
        amounts.append(amount)
    return amounts

def calc_ranges(amounts):
    r = {'300':0,'301_499':0,'500_999':0,'1000_1499':0,'1500_1999':0,'2000_plus':0}
    for a in amounts:
        if a == 300: r['300']+=1
        elif a <= 499: r['301_499']+=1
        elif a <= 999: r['500_999']+=1
        elif a <= 1499: r['1000_1499']+=1
        elif a <= 1999: r['1500_1999']+=1
        else: r['2000_plus']+=1
    return r

def calc_stats(amounts):
    n = len(amounts)
    if n == 0: return {}
    s = sorted(amounts)
    c = Counter(amounts)
    mode_val, mode_cnt = c.most_common(1)[0]
    return {
        'n': n,
        'sum': sum(amounts),
        'mean': round(sum(amounts)/n, 1),
        'median': median(amounts),
        'stdev': round(stdev(amounts), 1) if n>1 else 0,
        'min': min(amounts),
        'max': max(amounts),
        'q1': s[n//4],
        'q3': s[3*n//4],
        'mode': mode_val,
        'mode_count': mode_cnt,
    }

def calc_daily_pattern(ws):
    days = {}
    current_day = None
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        a, b = row[0], row[1]
        if a is None: continue
        a = str(a).strip()
        try:
            amount = int(b) if b is not None else None
        except (TypeError, ValueError):
            amount = None
        if is_date_label(a, amount):
            m = re.match(r'^(\d+)', a)
            current_day = int(m.group(1)); continue
        if a.startswith('收入'): continue
        if b is None: continue
        try: p = int(b)
        except: continue
        if p == 0: continue
        if current_day is None: continue
        days.setdefault(current_day, {'orders':0,'revenue':0,'count':0})
        days[current_day]['orders']+=1
        days[current_day]['revenue']+=p
        days[current_day]['count']+=1
    return days

def calc_concentration(amounts):
    """Pareto: top-N% of price points contribute X% of revenue"""
    from collections import Counter
    if not amounts:
        return {
            'top_1_amount': 0,
            'top_1_revenue_pct': 0,
            'top20pct_revenue_pct': 0,
            'top50pct_revenue_pct': 0,
        }
    c = Counter(amounts)
    total = sum(amounts)
    sorted_ = sorted(c.items(), key=lambda x: -x[0]*x[1])
    cum = 0
    top_20pct = 0
    top_50pct = 0
    for i, (price, cnt) in enumerate(sorted_):
        rev = price * cnt
        cum += rev
        pct = cum / total * 100
        if i == 0: top_1_amount = price
        if i < max(1, len(sorted_)//5):
            top_20pct = cum
        if i < max(1, len(sorted_)//2):
            top_50pct = cum
    return {
        'top_1_amount': sorted_[0][0],
        'top_1_revenue_pct': round(sorted_[0][0]*sorted_[0][1]/total*100, 1),
        'top20pct_revenue_pct': round(top_20pct/total*100, 1),
        'top50pct_revenue_pct': round(top_50pct/total*100, 1),
    }


def calc_price_validation(ws, month):
    """校验 A 列名称中提取的金额与 B 列实际值是否一致"""
    mismatches = []
    no_extract = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True), 1):
        a, b = row[0], row[1]
        if a is None: continue
        name = str(a).strip()
        if name.startswith('收入:') or name.startswith('收入：'): continue
        try:
            bval = int(b) if b is not None else None
        except (TypeError, ValueError):
            bval = None
        if is_date_label(name, bval): continue
        if b is None: continue
        if bval == 0: continue
        nums = re.findall(r'\d+', name)
        if len(nums) == 0:
            no_extract.append({'month': month, 'row': row_idx, 'name': name, 'b_val': bval})
        elif bval not in [int(n) for n in nums]:
            mismatches.append({'month': month, 'row': row_idx, 'name': name, 'extracted': nums, 'b_val': bval})
    return {'mismatches': mismatches, 'no_extract': no_extract}

# ── Per-year computation ──
def compute_year(xlsx_path, year):
    """读取一个年份的 Excel，返回该年完整分析数据"""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    # 自动识别月份 sheet（N月），按月份排序
    sheet_names = [s for s in wb.sheetnames if re.match(r'^\d+月$', s)]
    sheet_names.sort(key=lambda s: int(re.match(r'^(\d+)月$', s).group(1)))
    if not sheet_names:
        return None

    DATA = {}
    STATS = {}
    RANGES = {}
    DAILY = {}
    CONC = {}
    MONTH_DIST = {}
    ALL_AMOUNTS = []

    for sn in sheet_names:
        amts = analyze_sheet(wb[sn])
        if not amts:
            continue
        DATA[sn] = amts
        STATS[sn] = calc_stats(amts)
        RANGES[sn] = calc_ranges(amts)
        DAILY[sn] = calc_daily_pattern(wb[sn])
        CONC[sn] = calc_concentration(amts)
        ALL_AMOUNTS.extend(amts)
        c = Counter(amts)
        MONTH_DIST[sn] = sorted([{'amount': k, 'count': v} for k, v in c.items()], key=lambda x: x['amount'])

    # 仅有日期行、尚无有效订单的月份先不纳入分析；有数据后会自动加入。
    sheet_names = list(DATA.keys())
    if not sheet_names:
        return None

    OVERALL_STATS = calc_stats(ALL_AMOUNTS)
    OVERALL_CONC = calc_concentration(ALL_AMOUNTS)

    growth = {}
    prev_sn = None
    for sn in sheet_names:
        rev = STATS[sn]['sum']
        if prev_sn is None:
            growth[sn] = {'revenue_growth': 0, 'orders_growth': 0}
        else:
            prev_rev = STATS[prev_sn]['sum']
            prev_ord = STATS[prev_sn]['n']
            growth[sn] = {
                'revenue_growth': round((rev - prev_rev) / prev_rev * 100, 1),
                'orders_growth': round((STATS[sn]['n'] - prev_ord) / prev_ord * 100, 1),
            }
        prev_sn = sn

    daily_avg = {}
    for sn in sheet_names:
        days = DAILY[sn]
        if days:
            n_days = len(days)
            total_orders = sum(d['orders'] for d in days.values())
            total_revenue = sum(d['revenue'] for d in days.values())
            mnum = int(re.match(r'^(\d+)月$', sn).group(1))
            total_days = calendar.monthrange(year, mnum)[1]
            daily_avg[sn] = {
                'active_days': n_days,
                'inactive_days': total_days - n_days,
                'total_days': total_days,
                'orders_per_day': round(total_orders / n_days, 1),
                'revenue_per_day': round(total_revenue / n_days, 1),
            }
        else:
            daily_avg[sn] = {'active_days':0,'inactive_days':0,'total_days':0,'orders_per_day':0,'revenue_per_day':0}

    range_labels = ['300','301_499','500_999','1000_1499','1500_1999','2000_plus']
    range_rev = {}
    for sn in sheet_names:
        rr = {}
        for amt in DATA[sn]:
            if amt == 300: k='300'
            elif amt <= 499: k='301_499'
            elif amt <= 999: k='500_999'
            elif amt <= 1499: k='1000_1499'
            elif amt <= 1999: k='1500_1999'
            else: k='2000_plus'
            rr[k] = rr.get(k, 0) + amt
        for k in range_labels:
            rr.setdefault(k, 0)
        range_rev[sn] = rr

    PRICE_VALIDATION = {}
    for sn in sheet_names:
        PRICE_VALIDATION[sn] = calc_price_validation(wb[sn], sn)

    all_daily_across_months = defaultdict(lambda: {'orders':0,'revenue':0,'count':0})
    for sn in sheet_names:
        for day, d in DAILY[sn].items():
            all_daily_across_months[day]['orders'] += d['orders']
            all_daily_across_months[day]['revenue'] += d['revenue']
            all_daily_across_months[day]['count'] += 1

    return {
        'months': sheet_names,
        'stats': STATS,
        'ranges': RANGES,
        'daily': DAILY,
        'growth': growth,
        'daily_avg': daily_avg,
        'concentration': CONC,
        'overall': OVERALL_STATS,
        'overall_conc': OVERALL_CONC,
        'range_rev': range_rev,
        'range_labels': range_labels,
        'all_daily': {str(k): v for k,v in all_daily_across_months.items()},
        'price_validation': PRICE_VALIDATION,
        'month_dist': MONTH_DIST,
    }

# ── Discover year files and compute ──
import glob
year_files = {}
for f in sorted(glob.glob('*年业绩.xlsx')):
    m = re.match(r'^(\d+)年业绩\.xlsx$', f)
    if m:
        year_files[int(m.group(1))] = f

ALL_YEARS = {}
for year, f in sorted(year_files.items()):
    d = compute_year(f, year)
    if d:
        ALL_YEARS[str(year)] = d

years_json = json.dumps(ALL_YEARS, ensure_ascii=False, indent=2)

# ── HTML ──
html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>业绩深度多维分析</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js">
</script>
<style>
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
body{{
  font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Noto Sans SC",sans-serif;
  background:#080c1a;color:#c8d6e5;line-height:1.6;min-height:100vh
}}
.container{{max-width:1320px;margin:0 auto;padding:24px 20px 80px}}

/* ── Header ── */
.header{{text-align:center;margin-bottom:32px;padding:36px 0 24px;border-bottom:1px solid rgba(0,212,255,.12);position:relative}}
.header h1{{font-size:28px;font-weight:700;color:#fff;letter-spacing:2px}}
.header p{{font-size:13px;color:#6b8299;margin-top:6px}}

/* ── Summary Cards ── */
.section-title{{font-size:17px;font-weight:700;color:#e8edf5;margin:40px 0 20px;padding-bottom:10px;border-bottom:1px solid rgba(0,212,255,.1);letter-spacing:1px;display:flex;align-items:center;gap:8px}}
.section-title .badge{{font-size:10px;background:rgba(0,212,255,.1);color:#00d4ff;padding:2px 10px;border-radius:3px;border:1px solid rgba(0,212,255,.15)}}
.grid-4{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:24px}}
.grid-3{{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:24px}}
.grid-2{{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:24px}}
@media(max-width:900px){{.grid-4{{grid-template-columns:repeat(2,1fr)}}.grid-3{{grid-template-columns:1fr}}.grid-2{{grid-template-columns:1fr}}}}
@media(max-width:480px){{.grid-4{{grid-template-columns:1fr}}}}

.card{{
  background:linear-gradient(135deg,rgba(15,25,45,.85),rgba(10,18,32,.95));
  border-radius:10px;padding:18px 14px;
  border:1px solid rgba(0,212,255,.1);
  box-shadow:0 0 20px rgba(0,212,255,.03);
  transition:border-color .2s;position:relative;overflow:hidden
}}
.card:hover{{border-color:rgba(0,212,255,.22)}}
.card::before{{content:'';position:absolute;top:0;left:0;width:100%;height:2px;background:linear-gradient(90deg,transparent,#00d4ff,transparent);opacity:.4}}
.card .label{{font-size:10px;color:#6b8299;text-transform:uppercase;letter-spacing:1px}}
.card .value{{font-size:20px;font-weight:700;color:#fff;margin-top:4px}}
.card .sub{{font-size:11px;color:#5a7a92;margin-top:2px}}

/* ── Charts ── */
.chart-grid{{display:grid;grid-template-columns:1fr;gap:20px;margin-bottom:28px}}
.chart-card{{
  background:linear-gradient(135deg,rgba(15,25,45,.85),rgba(10,18,32,.95));
  border-radius:10px;padding:20px 18px;
  border:1px solid rgba(0,212,255,.1);
  box-shadow:0 0 20px rgba(0,212,255,.03)
}}
.chart-card h3{{font-size:13px;font-weight:600;color:#7b98b8;margin-bottom:14px;letter-spacing:.5px}}
.chart-card .chart-wrapper{{position:relative;width:100%;height:320px}}

/* ── Tabs ── */
.tab-bar{{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:14px}}
.tab-bar button{{padding:7px 16px;border:1px solid rgba(0,212,255,.13);background:rgba(15,25,45,.6);border-radius:5px;font-size:12px;font-weight:600;color:#6b8299;cursor:pointer;transition:all .18s}}
.tab-bar button:hover{{border-color:rgba(0,212,255,.3);color:#c8d6e5}}
.tab-bar button.active{{background:rgba(0,212,255,.1);color:#00d4ff;border-color:rgba(0,212,255,.4);box-shadow:0 0 14px rgba(0,212,255,.07)}}

/* ── Tables ── */
.data-table{{width:100%;border-collapse:collapse;font-size:12px}}
.data-table th{{text-align:right;padding:6px 8px;font-weight:600;color:#7b98b8;border-bottom:1px solid rgba(0,212,255,.1);background:rgba(0,212,255,.03)}}
.data-table td{{text-align:right;padding:5px 8px;border-bottom:1px solid rgba(255,255,255,.03);color:#a0b8d0}}
.data-table th:first-child,.data-table td:first-child{{text-align:left}}
.data-table tbody tr:hover td{{background:rgba(0,212,255,.04);color:#e8edf5}}

/* ── Stats Cards ── */
.mini-stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(110px,1fr));gap:8px;margin-bottom:16px}}
.mini-stat{{background:rgba(8,12,26,.4);border-radius:6px;padding:10px;text-align:center;border:1px solid rgba(0,212,255,.06)}}
.mini-stat .lbl{{font-size:9px;color:#5a7a92;letter-spacing:1px}}
.mini-stat .val{{font-size:14px;font-weight:700;color:#e8edf5;margin-top:2px}}
.mini-stat .delta{{font-size:10px;font-weight:700;margin-top:3px;line-height:1}}

/* ── Month tabs ── */
.month-tab-bar{{display:flex;gap:5px;flex-wrap:wrap;margin-bottom:18px}}
.month-tab-bar button{{padding:6px 14px;border:1px solid rgba(0,212,255,.12);background:rgba(15,25,45,.6);border-radius:5px;font-size:12px;font-weight:600;color:#6b8299;cursor:pointer;transition:all .18s}}
.month-tab-bar button:hover{{border-color:rgba(0,212,255,.28);color:#c8d6e5}}
.month-tab-bar button.active{{background:rgba(0,212,255,.1);color:#00d4ff;border-color:rgba(0,212,255,.4)}}
.month-panel{{display:none}}
.month-panel.active{{display:block}}

/* ── Price Tags ── */
.price-tags{{display:flex;flex-wrap:wrap;gap:5px}}
.price-tag{{background:rgba(0,212,255,.06);border:1px solid rgba(0,212,255,.12);border-radius:4px;padding:3px 8px;font-size:11px;color:#c8d6e5;white-space:nowrap}}
.price-tag .cnt{{color:#00d4ff;font-weight:700}}
.price-tag .pct{{color:#6b8299}}
.price-tag.consistent{{border-color:rgba(0,230,118,.3)}}
.price-tag.rare{{border-color:rgba(255,82,82,.25)}}

/* ── Misc ── */
.flex-spread{{display:flex;justify-content:space-between;align-items:center;gap:12px}}
.pct-up{{color:#00e676}}
.pct-down{{color:#ff5252}}
.pct-flat{{color:#6b8299}}
.insight{{background:rgba(0,212,255,.04);border-left:2px solid #00d4ff;padding:10px 14px;border-radius:0 6px 6px 0;margin:12px 0;font-size:12px;color:#a0b8d0;line-height:1.7}}
.insight strong{{color:#e8edf5}}

@media(max-width:768px){{
  .container{{padding:14px 10px 50px}}
  .header h1{{font-size:20px}}
  .card{{padding:12px 10px}}
  .card .value{{font-size:16px}}
  .chart-card{{padding:12px;overflow-x:auto}}
  .chart-card .chart-wrapper{{min-width:520px;height:280px}}
  .section-title{{font-size:14px;margin:28px 0 14px}}
  .data-table{{font-size:10px}}
}}
@media(max-width:480px){{
  .container{{padding:10px 6px 36px}}
  .header h1{{font-size:17px}}
  .card .value{{font-size:14px}}
  .chart-card .chart-wrapper{{min-width:400px;height:240px}}
}}
::-webkit-scrollbar{{width:5px;height:5px}}
::-webkit-scrollbar-track{{background:#080c1a}}
::-webkit-scrollbar-thumb{{background:rgba(0,212,255,.15);border-radius:3px}}
/* ── Year Cards & Views ── */
.view{{display:none}}
.view.active{{display:block}}
.year-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:18px;margin-top:8px}}
.year-card{{
  background:linear-gradient(135deg,rgba(15,25,45,.85),rgba(10,18,32,.95));
  border-radius:12px;padding:28px 22px;cursor:pointer;
  border:1px solid rgba(0,212,255,.12);
  box-shadow:0 0 24px rgba(0,212,255,.04);
  transition:all .22s;position:relative;overflow:hidden
}}
.year-card:hover{{border-color:rgba(0,212,255,.35);box-shadow:0 0 30px rgba(0,212,255,.1);transform:translateY(-2px)}}
.year-card::before{{content:'';position:absolute;top:0;left:0;width:100%;height:3px;background:linear-gradient(90deg,transparent,#00d4ff,transparent);opacity:.5}}
.year-card .yr{{font-size:32px;font-weight:700;color:#fff;letter-spacing:1px}}
.year-card .yr-sub{{font-size:12px;color:#5a7a92;margin-top:2px}}
.year-card .yr-stats{{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:18px}}
.year-card .yr-stat{{text-align:center}}
.year-card .yr-stat .l{{font-size:10px;color:#6b8299;letter-spacing:1px}}
.year-card .yr-stat .v{{font-size:18px;font-weight:700;color:#e8edf5;margin-top:3px}}
.year-card .yr-enter{{margin-top:16px;font-size:12px;color:#00d4ff;text-align:center;border:1px solid rgba(0,212,255,.2);border-radius:6px;padding:6px;transition:all .18s}}
.year-card:hover .yr-enter{{background:rgba(0,212,255,.08)}}
.back-btn{{display:inline-flex;align-items:center;gap:6px;padding:8px 18px;border:1px solid rgba(0,212,255,.15);background:rgba(15,25,45,.6);border-radius:6px;font-size:13px;font-weight:600;color:#7b98b8;cursor:pointer;transition:all .18s;margin-bottom:20px}}
.back-btn:hover{{border-color:rgba(0,212,255,.35);color:#c8d6e5}}
.detail-header{{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px}}
.detail-header h2{{font-size:24px;font-weight:700;color:#fff;letter-spacing:1px}}
</style>
</head>
<body>
<div class="container">

<div class="header">
  <h1>业绩深度多维分析</h1>
  <p>年度统计总览 · 点击年份进入深度分析</p>
</div>

<div id="view-overview" class="view active">
  <div class="section-title">年度统计总览 <span class="badge">概览</span></div>
  <div class="year-grid" id="yearGrid"></div>
</div>

<div id="view-detail" class="view">
  <div class="detail-header">
    <button class="back-btn" onclick="showOverview()">← 返回年度总览</button>
    <h2 id="detailTitle"></h2>
  </div>
  <div id="detail"></div>
</div>

</div>

<script>
var YEARS = {years_json};
var D, m;
var fullLbls = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];

// ── utilities ──
function revFmt(v) {{ return '¥' + Number(v).toLocaleString(); }}
function pctFmt(v) {{ return (v>0?'+':'') + v.toFixed(1)+'%'; }}
function pctClass(v) {{ return v>0?'pct-up':v<0?'pct-down':'pct-flat'; }}
function statDelta(current, previous, showGrowth) {{
  if(!showGrowth || previous === undefined || previous === null) return '<div class="delta pct-flat">—</div>';
  var pct = previous === 0 ? (current > 0 ? 100 : 0) : (current - previous) / Math.abs(previous) * 100;
  var arrow = pct>0 ? '▲' : pct<0 ? '▼' : '→';
  return '<div class="delta '+pctClass(pct)+'">'+arrow+' '+pctFmt(pct)+'</div>';
}}
function colors(n) {{
  var pool = ['#00d4ff','#4f8cff','#00e676','#ffd740','#ff5252','#b388ff','#ff80ab','#448aff','#69f0ae','#ffab40','#18ffff','#ea80fc','#c6ff00','#ff6e40','#536dfe','#64ffda','#ff4081','#7c4dff'];
  return pool.slice(0, n);
}}
var chartInst = {{}};
function killChart(k) {{ if(chartInst[k]) {{ chartInst[k].destroy(); delete chartInst[k]; }} }}

function dataLabelPlugin() {{
  return {{
    id:'dlabel',
    afterDatasetsDraw:function(ch) {{
      var ctx = ch.ctx;
      for(var d=0;d<ch.data.datasets.length;d++){{
        var ds=ch.data.datasets[d];
        var meta=ch.getDatasetMeta(d);
        for(var i=0;i<meta.data.length;i++){{
          var v=ds.data[i]; if(!v) continue;
          var el=meta.data[i];
          var pos=el.getCenterPoint();
          var txt=v>=10000?(v/10000).toFixed(1)+'万':v.toString();
          var chartType=ds.type||ch.config.type;
          var labelX=pos.x, labelY=pos.y-6;
          if(chartType==='bar'){{ labelX=el.x; labelY=el.y-8; }}
          var labelColor=Array.isArray(ds.borderColor)?ds.borderColor[i]:(ds.borderColor||'#00d4ff');
          ctx.save();
          ctx.font='bold 12px -apple-system,sans-serif';
          ctx.textAlign='center';ctx.textBaseline='bottom';
          ctx.shadowColor='#080c1a';ctx.shadowBlur=8;
          ctx.fillStyle='#fff';ctx.fillText(txt,labelX,labelY);
          ctx.shadowBlur=0;
          ctx.fillStyle=labelColor;
          ctx.fillText(txt,labelX,labelY);
          ctx.restore();
        }}
      }}
    }}
  }};
}}
var dlPlugin = dataLabelPlugin();

function startChart(id, cfg) {{
  killChart(id);
  chartInst[id] = new Chart(document.getElementById(id), cfg);
}}

// ── Year Overview & Navigation ──
function renderYearCards() {{
  var html = '';
  var yk = Object.keys(YEARS).sort();
  for(var i=0;i<yk.length;i++){{
    var year = yk[i];
    var d = YEARS[year];
    var s = d.overall;
    var months = d.months;
    var maxM = months[0], minM = months[0];
    for(var j=1;j<months.length;j++){{
      if(d.stats[months[j]].sum > d.stats[maxM].sum) maxM = months[j];
      if(d.stats[months[j]].sum < d.stats[minM].sum) minM = months[j];
    }}
    html += '<div class="year-card" onclick="showYearDetail('+year+')">'+
      '<div class="yr">'+year+'年</div>'+
      '<div class="yr-sub">'+months[0]+' - '+months[months.length-1]+' · '+months.length+' 个月</div>'+
      '<div class="yr-stats">'+
        '<div class="yr-stat"><div class="l">总营收</div><div class="v">'+revFmt(s.sum)+'</div></div>'+
        '<div class="yr-stat"><div class="l">总单数</div><div class="v">'+s.n.toLocaleString()+'</div></div>'+
        '<div class="yr-stat"><div class="l">单均价</div><div class="v">'+revFmt(s.mean|0)+'</div></div>'+
        '<div class="yr-stat"><div class="l">中位数</div><div class="v">'+revFmt(s.median)+'</div></div>'+
        '<div class="yr-stat"><div class="l">最高月</div><div class="v" style="font-size:14px;color:#00e676">'+maxM+'</div></div>'+
        '<div class="yr-stat"><div class="l">最低月</div><div class="v" style="font-size:14px;color:#ff5252">'+minM+'</div></div>'+
      '</div>'+
      '<div class="yr-enter">点击进入详细分析 -></div>'+
    '</div>';
  }}
  document.getElementById('yearGrid').innerHTML = html;
}}

function showOverview() {{
  for(var k in chartInst) killChart(k);
  document.getElementById('view-detail').classList.remove('active');
  document.getElementById('view-overview').classList.add('active');
  window.scrollTo(0,0);
}}

function showYearDetail(year) {{
  D = YEARS[year];
  m = D.months;
  document.getElementById('detailTitle').textContent = year + '年 业绩深度分析';
  for(var k in chartInst) killChart(k);
  document.getElementById('view-overview').classList.remove('active');
  document.getElementById('view-detail').classList.add('active');
  document.getElementById('detail').innerHTML = '';
  renderYearDetail();
  window.scrollTo(0,0);
}}

function renderYearDetail() {{

// ── SECTION 1: Summary Overview ──
(function section1() {{
  var s = D.overall;
  var ss = D.stats;
  var totRev = s.sum, totOrd = s.n;
  var revM = totRev/12*m.length; // monthly avg
  var maxM = m.reduce(function(a,b){{
    return D.stats[a].sum > D.stats[b].sum ? a : b;
  }});
  var minM = m.reduce(function(a,b){{
    return D.stats[a].sum < D.stats[b].sum ? a : b;
  }});
  var html = '<div class="grid-4">'+
    '<div class="card"><div class="label">总营收</div><div class="value">'+revFmt(totRev)+'</div><div class="sub">'+m.length+' 个月合计</div></div>'+
    '<div class="card"><div class="label">总单数</div><div class="value">'+totOrd.toLocaleString()+'</div><div class="sub">月均 '+(totOrd/m.length|0)+' 单</div></div>'+
    '<div class="card"><div class="label">整体单均价</div><div class="value">'+revFmt(s.mean|0)+'</div><div class="sub">中位数 '+revFmt(s.median)+'</div></div>'+
    '<div class="card"><div class="label">价格中枢</div><div class="value">Q1 '+revFmt(s.q1)+' / Q3 '+revFmt(s.q3)+'</div><div class="sub">'+s.min+' – '+s.max+' (范围)</div></div>'+
    '<div class="card"><div class="label">最高月营收</div><div class="value" style="font-size:14px;color:#00e676">'+revFmt(D.stats[maxM].sum)+'</div><div class="sub">'+maxM+'</div></div>'+
    '<div class="card"><div class="label">最低月营收</div><div class="value" style="font-size:14px;color:#ff5252">'+revFmt(D.stats[minM].sum)+'</div><div class="sub">'+minM+'</div></div>'+
    '<div class="card"><div class="label">标准差</div><div class="value">'+revFmt(s.stdev|0)+'</div><div class="sub">离散程度</div></div>'+
    '<div class="card"><div class="label">最佳众数</div><div class="value">'+revFmt(s.mode)+'</div><div class="sub">出现 '+s.mode_count+' 次</div></div>'+
    '</div>';

  // Concentration insights
  var cc = D.overall_conc;
  html += '<div class="grid-3">'+
    '<div class="card"><div class="label">最贵订单金额</div><div class="value">'+revFmt(s.max)+'</div><div class="sub">单笔最高</div></div>'+
    '<div class="card"><div class="label">最贵档位营收占比</div><div class="value">'+cc.top_1_revenue_pct+'%</div><div class="sub">¥'+cc.top_1_amount+' 订单贡献</div></div>'+
    '<div class="card"><div class="label">Top 50% 档位营收占比</div><div class="value">'+cc.top50pct_revenue_pct+'%</div><div class="sub">档位集中度</div></div>'+
    '</div>';
  document.getElementById('detail').innerHTML = html;
}})();

// ── SECTION 2: Monthly Trend Charts ──
(function section2() {{
  var h = '<div class="section-title">1. 核心趋势 <span class="badge">6 维度</span></div>';
  h += '<div class="chart-grid">'+
    '<div class="chart-card"><h3>月营收趋势</h3><div class="chart-wrapper"><canvas id="chRev"></canvas></div></div>'+
    '<div class="chart-card"><h3>月单数趋势</h3><div class="chart-wrapper"><canvas id="chOrd"></canvas></div></div>'+
    '<div class="chart-card"><h3>月单均价趋势</h3><div class="chart-wrapper"><canvas id="chAvg"></canvas></div></div>'+
    '<div class="chart-card"><h3>月营收增长/降幅(%)</h3><div class="chart-wrapper"><canvas id="chGr"></canvas></div></div>'+
    '<div class="chart-card"><h3>价格区间营收构成 (堆叠)</h3><div class="chart-wrapper"><canvas id="chStackRev"></canvas></div></div>'+
    '<div class="chart-card"><h3>价格区间单数构成 (堆叠)</h3><div class="chart-wrapper"><canvas id="chStackOrd"></canvas></div></div>'+
    '</div>';
  document.getElementById('detail').insertAdjacentHTML('beforeend', h);

  var vals_rev = []; var vals_ord = []; var vals_avg = [];
  for(var i=0;i<fullLbls.length;i++){{
    if(D.stats[fullLbls[i]]){{
      vals_rev.push(D.stats[fullLbls[i]].sum);
      vals_ord.push(D.stats[fullLbls[i]].n);
      vals_avg.push(D.stats[fullLbls[i]].mean|0);
    }}else{{ vals_rev.push(0); vals_ord.push(0); vals_avg.push(0); }}
  }}

  startChart('chRev', {{
    type:'line',plugins:[dlPlugin],
    data:{{labels:fullLbls,datasets:[{{label:'营收',data:vals_rev,borderColor:'#00d4ff',backgroundColor:'rgba(0,212,255,.07)',fill:true,tension:.3,pointBackgroundColor:'#00d4ff',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:4,borderWidth:3}}]}},
    options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:30}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return revFmt(ctx.parsed.y)}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,grace:'20%',ticks:{{color:'#6b8299',callback:function(v){{return (v/10000).toFixed(1)+'万'}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
  startChart('chOrd', {{
    type:'line',plugins:[dlPlugin],
    data:{{labels:fullLbls,datasets:[{{label:'单数',data:vals_ord,borderColor:'#00e676',backgroundColor:'rgba(0,230,118,.07)',fill:true,tension:.3,pointBackgroundColor:'#00e676',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:4,borderWidth:3}}]}},
    options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:30}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,230,118,.2)',borderWidth:1,padding:8}}}},scales:{{x:{{ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,grace:'20%',ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
  startChart('chAvg', {{
    type:'line',plugins:[dlPlugin],
    data:{{labels:fullLbls,datasets:[{{label:'单均价',data:vals_avg,borderColor:'#b388ff',backgroundColor:'rgba(179,136,255,.07)',fill:true,tension:.3,pointBackgroundColor:'#b388ff',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:4,borderWidth:3}}]}},
    options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:30}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(179,136,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return revFmt(ctx.parsed.y)}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,grace:'20%',ticks:{{color:'#6b8299',callback:function(v){{return '¥'+v}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});

  // Growth bar chart
  var grLabels = []; var grVals = [];
  for(var i=1;i<m.length;i++){{
    grLabels.push(m[i]); grVals.push(D.growth[m[i]].revenue_growth);
  }}
  var grColors = grVals.map(function(v){{ return v>=0?'rgba(0,230,118,.7)':'rgba(255,82,82,.7)'; }});
  var grBorders = grVals.map(function(v){{ return v>=0?'#00e676':'#ff5252'; }});
  startChart('chGr', {{
    type:'bar',plugins:[dlPlugin],
    data:{{labels:grLabels,datasets:[{{label:'营收环比增长',data:grVals,backgroundColor:grColors,borderColor:grBorders,borderWidth:1,borderRadius:4}}]}},
    options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:30}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.parsed.y.toFixed(1)+'%'}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{ticks:{{color:'#6b8299',callback:function(v){{return v+'%'}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});

  // Stacked revenue by price range
  var rangeKeys = ['300','301_499','500_999','1000_1499','1500_1999','2000_plus'];
  var rangeNames = ['300','301-499','500-999','1000-1499','1500-1999','2000+'];
  var rangeColors = ['#ff5252','#ffd740','#00d4ff','#00e676','#b388ff','#ff6e40'];
  var dsRev = []; var dsOrd = [];
  for(var r=0;r<rangeKeys.length;r++){{
    var k = rangeKeys[r];
    var dr = []; var dor = [];
    for(var i=0;i<fullLbls.length;i++){{
      if(D.range_rev[fullLbls[i]]){{
        dr.push(D.range_rev[fullLbls[i]][k]);
        dor.push(D.ranges[fullLbls[i]][k]);
      }}else{{ dr.push(0); dor.push(0); }}
    }}
    dsRev.push({{label:rangeNames[r],data:dr,backgroundColor:rangeColors[r],borderColor:'rgba(8,12,26,.5)',borderWidth:1}});
    dsOrd.push({{label:rangeNames[r],data:dor,backgroundColor:rangeColors[r],borderColor:'rgba(8,12,26,.5)',borderWidth:1}});
  }}
  startChart('chStackRev', {{
    type:'bar',data:{{labels:fullLbls,datasets:dsRev}},
    options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top',labels:{{color:'#7b98b8',boxWidth:12,font:{{size:10}}}}}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.dataset.label+': '+revFmt(ctx.parsed.y)}}}}}}}},scales:{{x:{{stacked:true,ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{stacked:true,ticks:{{color:'#6b8299',callback:function(v){{return (v/10000).toFixed(1)+'万'}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
  startChart('chStackOrd', {{
    type:'bar',data:{{labels:fullLbls,datasets:dsOrd}},
    options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top',labels:{{color:'#7b98b8',boxWidth:12,font:{{size:10}}}}}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.dataset.label+': '+ctx.parsed.y+' 单'}}}}}}}},scales:{{x:{{stacked:true,ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{stacked:true,ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
}})();

// ── SECTION 3: Distribution Deep-Dive ──
(function section3() {{
  var rKeys = ['300','301_499','500_999','1000_1499','1500_1999','2000_plus'];
  var rNames = ['300 元','301-499 元','500-999 元','1000-1499 元','1500-1999 元','2000 元+'];
  var rCols = ['#ff5252','#ffd740','#00d4ff','#00e676','#b388ff','#ff6e40'];

  var h = '<div class="section-title">2. 价格深度分析 <span class="badge">3 维度</span></div>';

  // Range tabs
  h += '<div class="tab-bar" id="rangeTabs2">';
  for(var i=0;i<rKeys.length;i++) h += '<button class="'+(i===0?'active':'')+'" data-rk="'+rKeys[i]+'">'+rNames[i]+'</button>';
  h += '</div>';

  h += '<div class="chart-grid">'+
    '<div class="chart-card"><h3>各月价格区间单数趋势</h3><div class="chart-wrapper"><canvas id="chRange"></canvas></div></div>'+
    '</div>';

  // Overall price distribution bar
  h += '<div class="chart-grid">'+
    '<div class="chart-card"><h3>整体价格分布 (所有月份聚合)</h3><div class="chart-wrapper"><canvas id="chAllPrice"></canvas></div></div>'+
    '<div class="chart-card"><h3>营收贡献占比 (按价格区间)</h3><div class="chart-wrapper"><canvas id="chRangePie"></canvas></div></div>'+
    '</div>';

  document.getElementById('detail').insertAdjacentHTML('beforeend', h);

  // Range line chart
  function drawRange(k) {{
    var vals = [];
    for(var i=0;i<fullLbls.length;i++){{
      if(D.ranges[fullLbls[i]]) vals.push(D.ranges[fullLbls[i]][k]);
      else vals.push(0);
    }}
    var idx = rKeys.indexOf(k);
    startChart('chRange', {{
      type:'line',plugins:[dlPlugin],
      data:{{labels:fullLbls,datasets:[{{label:rNames[idx],data:vals,borderColor:rCols[idx],backgroundColor:rCols[idx]+'22',fill:true,tension:.3,pointBackgroundColor:rCols[idx],pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:4,borderWidth:3}}]}},
      options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:30}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.parsed.y+' 单'}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,grace:'20%',ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
    }});
  }}
  document.getElementById('rangeTabs2').addEventListener('click', function(e){{
    var b=e.target.closest('button'); if(!b) return;
    document.querySelectorAll('#rangeTabs2 button').forEach(function(x){{x.classList.remove('active')}}); b.classList.add('active');
    drawRange(b.dataset.rk);
  }});
  drawRange('300');

  // Overall price distribution
  (function(){{
    var totalRev = D.overall.sum;
    var rangeTotals = [];
    var rangeTotalsRev = [];
    var totalRev = D.overall.sum;
    var rangeTotals = [];
    var rangeTotalsRev = [];
    for(var i=0;i<rKeys.length;i++){{
      var tot=0, revTot=0;
      for(var mi=0;mi<m.length;mi++){{
        tot += D.ranges[m[mi]][rKeys[i]];
        revTot += D.range_rev[m[mi]][rKeys[i]];
      }}
      rangeTotals.push(tot);
      rangeTotalsRev.push(revTot);
    }}
    var rCols2 = rCols;

    startChart('chAllPrice',{{
      type:'bar',
      data:{{labels:rNames,datasets:[{{label:'总单数',data:rangeTotals,backgroundColor:rCols2.map(function(c){{return c+'88'}}),borderColor:rCols2,borderWidth:1,borderRadius:4}}]}},
      options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.parsed.y+' 单'}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',font:{{size:10}}}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
    }});

    // Revenue pie
    startChart('chRangePie',{{
      type:'pie',
      data:{{labels:rNames,datasets:[{{data:rangeTotalsRev,backgroundColor:rCols2,borderColor:'#080c1a',borderWidth:2}}]}},
      options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'right',labels:{{color:'#7b98b8',boxWidth:10,font:{{size:10}}}}}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.label+': '+revFmt(ctx.parsed)+' ('+(ctx.parsed/totalRev*100).toFixed(1)+'%)'}}}}}}}}}}
    }});
  }})();
}})();

// ── SECTION 4: Daily & Derived ──
(function section4() {{
  var h = '<div class="section-title">3. 日度活跃度 <span class="badge">3 维度</span></div>';
  h += '<div class="chart-grid">'+
    '<div class="chart-card"><h3>各月日度活跃天数 &amp; 日均单量</h3><div class="chart-wrapper"><canvas id="chDailyActivity"></canvas></div></div>'+
    '<div class="chart-card"><h3>各月日均营收</h3><div class="chart-wrapper"><canvas id="chDailyRev"></canvas></div></div>'+
    '<div class="chart-card"><h3>各月当日总天数构成 (堆叠)</h3><div class="chart-wrapper"><canvas id="chDailyDays"></canvas></div></div>'+
    '</div>';
  document.getElementById('detail').insertAdjacentHTML('beforeend', h);

  var dd = D.daily_avg;
  var dLbls=[], dAct=[], dOrdPer=[], dRevPer=[], dTot=[], dInact=[];
  for(var i=0;i<fullLbls.length;i++){{
    if(dd[fullLbls[i]]){{
      dLbls.push(fullLbls[i]);
      dAct.push(dd[fullLbls[i]].active_days);
      dOrdPer.push(dd[fullLbls[i]].orders_per_day);
      dRevPer.push(dd[fullLbls[i]].revenue_per_day);
      dTot.push(dd[fullLbls[i]].total_days);
      dInact.push(dd[fullLbls[i]].inactive_days);
    }}else{{ dLbls.push(fullLbls[i]); dAct.push(0); dOrdPer.push(0); dRevPer.push(0); dTot.push(0); dInact.push(0); }}
  }}

  startChart('chDailyActivity',{{
    type:'bar',plugins:[dlPlugin],
    data:{{labels:dLbls,datasets:[
      {{label:'活跃天数',data:dAct,backgroundColor:'rgba(0,212,255,.7)',borderColor:'#00d4ff',borderWidth:1,borderRadius:3,order:1}},
      {{label:'日均单量',data:dOrdPer,type:'line',borderColor:'#00e676',backgroundColor:'transparent',borderWidth:2,pointBackgroundColor:'#00e676',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:3,tension:.3,order:0}}
    ]}},
    options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top',labels:{{color:'#7b98b8',boxWidth:12,font:{{size:10}}}}}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8}}}},scales:{{x:{{ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
  startChart('chDailyRev',{{
    type:'bar',plugins:[dlPlugin],
    data:{{labels:dLbls,datasets:[
      {{label:'日均营收',data:dRevPer,backgroundColor:'rgba(179,136,255,.7)',borderColor:'#b388ff',borderWidth:1,borderRadius:3}}
    ]}},
    options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(179,136,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return revFmt(ctx.parsed.y)}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,ticks:{{color:'#6b8299',callback:function(v){{return '¥'+v|0}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
  startChart('chDailyDays',{{
    type:'bar',plugins:[dlPlugin],
    data:{{labels:dLbls,datasets:[
      {{label:'活跃天数',data:dAct,backgroundColor:'rgba(0,212,255,.7)',borderColor:'#00d4ff',borderWidth:1,borderRadius:3}},
      {{label:'未活跃天数',data:dInact,backgroundColor:'rgba(255,82,82,.45)',borderColor:'#ff5252',borderWidth:1,borderRadius:3}}
    ]}},
    options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top',labels:{{color:'#7b98b8',boxWidth:12,font:{{size:10}}}}}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.dataset.label+': '+ctx.parsed.y+' 天'}}}}}}}},scales:{{x:{{stacked:true,ticks:{{color:'#6b8299',autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{stacked:true,ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
  }});
}})();

// ── SECTION 5: Monthly Deep Dive ──
(function section5() {{
  var h = '<div class="section-title">4. 逐月明细 <span class="badge">数据表格</span></div>';
  h += '<div class="month-tab-bar" id="monthTabBar">';
  for(var i=0;i<m.length;i++) h += '<button class="'+(i===0?'active':'')+'" data-mm="'+m[i]+'">'+m[i]+'</button>';
  h += '</div>';

  var panels = '';
  for(var mi=0;mi<m.length;mi++){{
    var sn = m[mi];
    var ss = D.stats[sn];
    var dd = D.daily_avg[sn];
    var gc = D.concentration[sn];
    var showGrowth = mi > 0;
    var ps = showGrowth ? D.stats[m[mi-1]] : null;
    var pdd = showGrowth ? D.daily_avg[m[mi-1]] : null;
    var pClass = mi===0?'month-panel active':'month-panel';
    panels += '<div class="'+pClass+'" data-mm="'+sn+'">';

    // Mini stats
    panels += '<div class="mini-stats">'+
      '<div class="mini-stat"><div class="lbl">营收</div><div class="val">'+revFmt(ss.sum)+'</div>'+statDelta(ss.sum, ps && ps.sum, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">单数</div><div class="val">'+ss.n+'</div>'+statDelta(ss.n, ps && ps.n, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">单均价</div><div class="val">'+revFmt(ss.mean|0)+'</div>'+statDelta(ss.mean, ps && ps.mean, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">中位数</div><div class="val">'+revFmt(ss.median)+'</div>'+statDelta(ss.median, ps && ps.median, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">最高单笔</div><div class="val">'+revFmt(ss.max)+'</div>'+statDelta(ss.max, ps && ps.max, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">模式(众数)</div><div class="val">'+revFmt(ss.mode)+'('+ss.mode_count+'次)</div>'+statDelta(ss.mode, ps && ps.mode, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">标准差</div><div class="val">'+revFmt(ss.stdev|0)+'</div>'+statDelta(ss.stdev, ps && ps.stdev, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">活跃天数</div><div class="val">'+dd.active_days+'天</div>'+statDelta(dd.active_days, pdd && pdd.active_days, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">当日总天数</div><div class="val">'+dd.total_days+'天</div>'+statDelta(dd.total_days, pdd && pdd.total_days, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">日均单量</div><div class="val">'+dd.orders_per_day+'</div>'+statDelta(dd.orders_per_day, pdd && pdd.orders_per_day, showGrowth)+'</div>'+
      '<div class="mini-stat"><div class="lbl">日均营收</div><div class="val">'+revFmt(dd.revenue_per_day|0)+'</div>'+statDelta(dd.revenue_per_day, pdd && pdd.revenue_per_day, showGrowth)+'</div>'+
      '</div>';

    // Price tags


    panels += '<div class="chart-card"><h3>价格分布</h3><div class="chart-wrapper"><canvas id="mBar-'+sn+'"></canvas></div></div>';
    panels += '</div>';
  }}

  h += '<div id="monthPanels">'+panels+'</div>';
  document.getElementById('detail').insertAdjacentHTML('beforeend', h);

  // Render per-month bar charts (individual price points, not ranges)
  for(let mi=0;mi<m.length;mi++){{
    let sn = m[mi];
    let dist = D.month_dist[sn] || [];
    let lbls = dist.map(function(d){{return '¥'+d.amount}});
    let vals = dist.map(function(d){{return d.count}});
    let revs = dist.map(function(d){{return d.amount*d.count}});
    let totalRev = D.stats[sn].sum;
    let dColors = dist.map(function(d){{
      if(d.amount<=300) return '#ff5252';
      if(d.amount<=500) return '#ffd740';
      if(d.amount<=1000) return '#00d4ff';
      if(d.amount<=1500) return '#00e676';
      if(d.amount<=2000) return '#b388ff';
      return '#ff6e40';
    }});

    startChart('mBar-'+sn,{{
      type:'bar',plugins:[dlPlugin],
      data:{{labels:lbls,datasets:[{{label:'单数',data:vals,backgroundColor:dColors.map(function(c){{return c+'88'}}),borderColor:dColors,borderWidth:1,borderRadius:4}}]}},
      options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:26}}}},
        plugins:{{
          legend:{{display:false}},
          tooltip:{{
            backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,
            callbacks:{{
              label:function(ctx){{
                let i = ctx.dataIndex;
                let rev = revs[i];
                let pct = (rev/totalRev*100).toFixed(1);
                return ctx.parsed.y+' 单 ('+revFmt(rev)+', '+pct+'%)';
              }}
            }}
          }}
        }},
        scales:{{
          x:{{ticks:{{color:'#6b8299',font:{{size:10}},maxRotation:60,autoSkip:false}},grid:{{color:'rgba(255,255,255,.04)'}}}},
          y:{{beginAtZero:true,ticks:{{color:'#6b8299'}},grid:{{color:'rgba(255,255,255,.04)'}}}}
        }}
      }}
    }});
  }}

  // Tab switching
  document.getElementById('monthTabBar').addEventListener('click', function(e){{
    var b=e.target.closest('button'); if(!b) return;
    var mm=b.dataset.mm;
    document.querySelectorAll('#monthTabBar button').forEach(function(x){{x.classList.remove('active')}}); b.classList.add('active');
    document.querySelectorAll('#monthPanels .month-panel').forEach(function(x){{x.classList.remove('active')}});
    var p = document.querySelector('.month-panel[data-mm="'+mm+'"]');
    if(p) p.classList.add('active');
    if(window.updateDailySection) window.updateDailySection(mm);
  }});
}})();

// Add more raw insights to the JSON from Python (amounts per month, per-price details)
// We'll use a script injection approach — reload the page doesn't make sense here.
// Let's fall back to an insights section built from what we have.

(function section6() {{
  var h = '<div class="section-title">每日统计 <span class="badge">单量 / 营收</span></div>';

  var dailyRows = [];
  var totalOrders = 0, totalRevenue = 0;
  for(var mi=0;mi<m.length;mi++){{
    var sn = m[mi];
    var days = D.daily[sn] || {{}};
    var dayKeys = Object.keys(days).map(Number).sort(function(a,b){{return a-b}});
    for(var di=0;di<dayKeys.length;di++){{
      var day = dayKeys[di];
      var row = days[day];
      dailyRows.push({{label:sn+day+'日', orders:row.orders, revenue:row.revenue}});
      totalOrders += row.orders;
      totalRevenue += row.revenue;
    }}
  }}

  h += '<div class="insight">按日期汇总每天的有效订单数和营收；仅列出 Excel 中有订单记录的日期。</div>';
  h += '<div class="chart-card"><h3>每日单量与营收</h3><div class="chart-wrapper"><canvas id="chDailyTotals"></canvas></div></div>';
  h += '<div class="chart-card"><h3>每日明细</h3><div class="data-table-wrap" style="max-height:420px;overflow-y:auto">';
  h += '<table class="data-table"><thead><tr><th>日期</th><th>单数</th><th>营收</th></tr></thead><tbody>';
  for(var i=0;i<dailyRows.length;i++){{
    h += '<tr><td>'+dailyRows[i].label+'</td><td>'+dailyRows[i].orders+'</td><td>'+revFmt(dailyRows[i].revenue)+'</td></tr>';
  }}
  h += '</tbody><tfoot><tr><th>合计</th><th>'+totalOrders+'</th><th>'+revFmt(totalRevenue)+'</th></tr></tfoot></table></div>';
  var section = document.createElement('div');
  section.id = 'dailySection';
  section.innerHTML = h;
  document.getElementById('detail').appendChild(section);

  if(dailyRows.length){{
    startChart('chDailyTotals', {{
      type:'bar',
      data:{{labels:dailyRows.map(function(d){{return d.label}}),datasets:[
        {{label:'单数',data:dailyRows.map(function(d){{return d.orders}}),yAxisID:'yOrders',backgroundColor:'rgba(0,212,255,.7)',borderColor:'#00d4ff',borderWidth:1,borderRadius:3}},
        {{label:'营收',data:dailyRows.map(function(d){{return d.revenue}}),type:'line',yAxisID:'yRevenue',borderColor:'#ffd740',backgroundColor:'transparent',borderWidth:2,pointBackgroundColor:'#ffd740',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:3,tension:.25}}
      ]}},
      options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top',labels:{{color:'#7b98b8',boxWidth:12,font:{{size:10}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',font:{{size:9}},maxRotation:90,autoSkip:true}},grid:{{color:'rgba(255,255,255,.04)'}}}},yOrders:{{beginAtZero:true,position:'left',ticks:{{color:'#6b8299',precision:0}},grid:{{color:'rgba(255,255,255,.04)'}}}},yRevenue:{{beginAtZero:true,position:'right',ticks:{{color:'#6b8299',callback:function(v){{return revFmt(v)}}}},grid:{{drawOnChartArea:false}}}}}}}}
    }});
  }}
}})();

(function dailySectionController(){{
  var section = document.getElementById('dailySection');
  var dailyValuePlugin = {{
    id:'dailyValue',
    afterDatasetsDraw:function(ch){{
      var ctx = ch.ctx;
      ctx.save();
      ctx.font = 'bold 10px -apple-system,sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'bottom';
      for(var d=0;d<ch.data.datasets.length;d++){{
        var ds = ch.data.datasets[d];
        var meta = ch.getDatasetMeta(d);
        for(var i=0;i<meta.data.length;i++){{
          var v = ds.data[i];
          if(!v) continue;
          var pos = meta.data[i].getCenterPoint();
          var txt = (ch.canvas.id === 'chDailyRevenue' ? '¥' : '') + Number(v).toLocaleString();
          ctx.shadowColor = '#080c1a';
          ctx.shadowBlur = 6;
          ctx.fillStyle = '#ffffff';
          ctx.fillText(txt, pos.x, pos.y - 7);
          ctx.shadowBlur = 0;
        }}
      }}
      ctx.restore();
    }}
  }};

  window.updateDailySection = function(mm){{
    var days = D.daily[mm] || {{}};
    var totalDays = (D.daily_avg[mm] && D.daily_avg[mm].total_days) || 31;
    var monthRows = [];
    var monthOrders = 0, monthRevenue = 0;
    for(var day=1;day<=totalDays;day++){{
      var row = days[day] || {{orders:0, revenue:0}};
      monthRows.push({{day:day, label:mm+day+'日', orders:row.orders, revenue:row.revenue}});
      monthOrders += row.orders;
      monthRevenue += row.revenue;
    }}

    var html = '<div class="section-title">每日统计 <span class="badge">'+mm+' · 单量 / 营收</span></div>';
    html += '<div class="insight">当前统计月份：'+mm+'。按自然日展示每天的有效订单数和营收；无订单记录的天数显示为 0。</div>';
    html += '<div class="chart-grid">'+
      '<div class="chart-card"><h3>'+mm+' 每日单数</h3><div class="chart-wrapper" style="height:420px"><canvas id="chDailyOrders"></canvas></div></div>'+
      '<div class="chart-card"><h3>'+mm+' 每日营收</h3><div class="chart-wrapper" style="height:420px"><canvas id="chDailyRevenue"></canvas></div></div>'+
      '</div>';
    html += '<div class="chart-card"><h3>'+mm+' 每日明细</h3><div class="data-table-wrap">';
    html += '<table class="data-table"><thead><tr><th>日期</th><th>单数</th><th>营收</th></tr></thead><tbody>';
    for(var i=0;i<monthRows.length;i++){{
      html += '<tr><td>'+monthRows[i].label+'</td><td>'+monthRows[i].orders+'</td><td>'+revFmt(monthRows[i].revenue)+'</td></tr>';
    }}
    html += '</tbody><tfoot><tr><th>'+mm+'合计</th><th>'+monthOrders+'</th><th>'+revFmt(monthRevenue)+'</th></tr></tfoot></table></div>';
    section.innerHTML = html;

    if(monthRows.length){{
      var dailyLabels = monthRows.map(function(d){{return String(d.day)+'日'}});
      startChart('chDailyOrders', {{
        type:'line',plugins:[dailyValuePlugin],
        data:{{labels:dailyLabels,datasets:[{{label:'单数',data:monthRows.map(function(d){{return d.orders}}),borderColor:'#00d4ff',backgroundColor:'rgba(0,212,255,.12)',borderWidth:2,pointBackgroundColor:'#00d4ff',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:3,tension:.25,fill:true}}]}},
        options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:24}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(0,212,255,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return ctx.parsed.y+' 单'}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',font:{{size:9}},maxRotation:90,autoSkip:true}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,ticks:{{color:'#6b8299',precision:0}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
      }});
      startChart('chDailyRevenue', {{
        type:'line',plugins:[dailyValuePlugin],
        data:{{labels:dailyLabels,datasets:[{{label:'营收',data:monthRows.map(function(d){{return d.revenue}}),borderColor:'#ffd740',backgroundColor:'rgba(255,215,64,.12)',borderWidth:2,pointBackgroundColor:'#ffd740',pointBorderColor:'#080c1a',pointBorderWidth:2,pointRadius:3,tension:.25,fill:true}}]}},
        options:{{responsive:true,maintainAspectRatio:false,layout:{{padding:{{top:24}}}},plugins:{{legend:{{display:false}},tooltip:{{backgroundColor:'rgba(8,12,26,.9)',titleColor:'#e8edf5',bodyColor:'#c8d6e5',borderColor:'rgba(255,215,64,.2)',borderWidth:1,padding:8,callbacks:{{label:function(ctx){{return revFmt(ctx.parsed.y)}}}}}}}},scales:{{x:{{ticks:{{color:'#6b8299',font:{{size:9}},maxRotation:90,autoSkip:true}},grid:{{color:'rgba(255,255,255,.04)'}}}},y:{{beginAtZero:true,ticks:{{color:'#6b8299',callback:function(v){{return revFmt(v)}}}},grid:{{color:'rgba(255,255,255,.04)'}}}}}}}}
      }});
    }} else {{
      killChart('chDailyOrders');
      killChart('chDailyRevenue');
    }}
  }};
  window.updateDailySection(m[0]);
}})();

// ── SECTION 7: Overall Insights ──
(function section7() {{
  // Find key insights from data
  var topMonth = m[0], botMonth=m[0];
  for(var i=1;i<m.length;i++){{
    if(D.stats[m[i]].sum > D.stats[topMonth].sum) topMonth=m[i];
    if(D.stats[m[i]].sum < D.stats[botMonth].sum) botMonth=m[i];
  }}
  var last = m[m.length-1];
  var prev = m[m.length-2];
  var lastGr = D.growth[last].revenue_growth;
  var totalRev = D.overall.sum;
  var totalRev = D.overall.sum;
  var mode = D.overall.mode;
  var modeCnt = D.overall.mode_count;

  var h = '<div class="section-title">6. 关键洞察 <span class="badge">发现</span></div><div class="grid-2">';

  h += '<div class="chart-card"><h3>营收排行</h3><table class="data-table"><thead><tr><th>月份</th><th>营收</th><th>单数</th><th>单均价</th></tr></thead><tbody>';
  var sortedMonths = m.slice().sort(function(a,b){{return D.stats[b].sum - D.stats[a].sum}});
  for(var i=0;i<sortedMonths.length;i++){{
    var sn=sortedMonths[i], ss=D.stats[sn];
    var medal = i===0?'🥇':i===1?'🥈':i===2?'🥉':'';
    h += '<tr><td>'+medal+' '+sn+'</td><td>'+revFmt(ss.sum)+'</td><td>'+ss.n+'</td><td>'+revFmt(ss.mean|0)+'</td></tr>';
  }}
  h += '</tbody></table></div>';

  h += '<div class="chart-card"><h3>月度排名演变</h3><table class="data-table"><thead><tr><th>月份</th><th>营收排名</th><th>单数排名</th><th>单均价排名</th></tr></thead><tbody>';
  for(var i=0;i<m.length;i++){{
    var sn=m[i];
    var revRank = 1 + m.filter(function(x){{return D.stats[x].sum > D.stats[sn].sum}}).length;
    var ordRank = 1 + m.filter(function(x){{return D.stats[x].n > D.stats[sn].n}}).length;
    var avgRank = 1 + m.filter(function(x){{return (D.stats[x].sum/D.stats[x].n) > (D.stats[sn].sum/D.stats[sn].n)}}).length;
    h += '<tr><td>'+sn+'</td><td>#'+revRank+'/'+m.length+'</td><td>#'+ordRank+'/'+m.length+'</td><td>#'+avgRank+'/'+m.length+'</td></tr>';
  }}
  h += '</tbody></table></div>';

  h += '</div>';

  // Textual insights
  h += '<div class="insight"><strong>① 营收格局</strong>：最高月 '+topMonth+'（'+revFmt(D.stats[topMonth].sum)+'），最低月 '+botMonth+'（'+revFmt(D.stats[botMonth].sum)+'），差距 '+((D.stats[topMonth].sum/D.stats[botMonth].sum)-1)*100|0+'%。</div>';
  h += '<div class="insight"><strong>② 价格特征</strong>：全周期最频繁出现的价格是 ¥'+mode+'（'+modeCnt+' 次），占总单数 '+(modeCnt/totalOrd*100).toFixed(1)+'%。</div>';
  h += '<div class="insight"><strong>③ 最新趋势</strong>：'+last+' 营收 '+pctFmt(lastGr)+'（vs '+prev+'），月营收 '+revFmt(D.stats[last].sum)+'，单均价 '+revFmt(D.stats[last].mean|0)+'。</div>';
  h += '<div class="insight"><strong>④ 集中度</strong>：Top 档位（¥'+D.overall_conc.top_1_amount+'）贡献了 '+D.overall_conc.top_1_revenue_pct+'% 营收，Top 50% 档位贡献 '+D.overall_conc.top50pct_revenue_pct+'%。</div>';

  document.getElementById('detail').insertAdjacentHTML('beforeend', h);
}})();

// ── SECTION 8: Price Validation (A-col extracted vs B-col actual) ──
(function section8() {{
  var pv = D.price_validation;
  var allMismatch = [];
  var allNoExtract = [];
  for(var i=0;i<m.length;i++){{
    var mm = pv[m[i]].mismatches || [];
    var ne = pv[m[i]].no_extract || [];
    for(var j=0;j<mm.length;j++) allMismatch.push(mm[j]);
    for(var j=0;j<ne.length;j++) allNoExtract.push(ne[j]);
  }}
  var h = '<div class="section-title">7. 金额校验 <span class="badge">A列 vs B列</span></div>';
  h += '<div class="insight"><strong>校验规则</strong>：从 A 列店铺名中提取数字，与 B 列实际金额对比。不一致或无法提取的行如下：</div>';
  if(allMismatch.length === 0 && allNoExtract.length === 0){{
    h += '<div class="insight" style="color:#00e676">✓ 全部数据校验通过，A 列名称中的金额与 B 列一致。</div>';
  }}
  if(allMismatch.length > 0){{
    h += '<div class="chart-card"><h3>金额不一致 ('+allMismatch.length+' 条)</h3>';
    h += '<div class="data-table-wrap" style="overflow-x:auto;max-height:380px;overflow-y:auto">';
    h += '<table class="data-table"><thead><tr><th>月份</th><th>行号</th><th>店铺名称(A列)</th><th>提取数字</th><th>B列金额</th></tr></thead><tbody>';
    for(var i=0;i<allMismatch.length;i++){{
      var r = allMismatch[i];
      h += '<tr><td>'+r.month+'</td><td>'+r.row+'</td><td style="font-size:11px">'+r.name+'</td><td>'+r.extracted.join(', ')+'</td><td style="color:#ff5252">¥'+r.b_val.toLocaleString()+'</td></tr>';
    }}
    h += '</tbody></table></div></div>';
  }}
  if(allNoExtract.length > 0){{
    h += '<div class="chart-card"><h3>未能提取金额 ('+allNoExtract.length+' 条)</h3>';
    h += '<div class="data-table-wrap" style="overflow-x:auto;max-height:380px;overflow-y:auto">';
    h += '<table class="data-table"><thead><tr><th>月份</th><th>行号</th><th>店铺名称(A列)</th><th>B列金额</th></tr></thead><tbody>';
    for(var i=0;i<allNoExtract.length;i++){{
      var r = allNoExtract[i];
      h += '<tr><td>'+r.month+'</td><td>'+r.row+'</td><td style="font-size:11px">'+r.name+'</td><td>¥'+r.b_val.toLocaleString()+'</td></tr>';
    }}
    h += '</tbody></table></div></div>';
  }}
  document.getElementById('detail').insertAdjacentHTML('beforeend', h);
}})();

}}  // end renderYearDetail

renderYearCards();
</script>
</body>
</html>
'''

with open('index.html', 'w', encoding='utf-8') as f:
    f.write(html)

print('✓ 已生成 index.html')
for year in sorted(ALL_YEARS.keys()):
    d = ALL_YEARS[year]
    months = d['months']
    tot_rev = d['overall']['sum']
    tot_ord = d['overall']['n']
    print(f'  {year}年: {months[0]}-{months[-1]} ({len(months)}月) 营收={tot_rev} 单数={tot_ord}')
    mm = sum(len(d['price_validation'][sn]['mismatches']) for sn in months)
    ne = sum(len(d['price_validation'][sn]['no_extract']) for sn in months)
    if mm > 0:
        print(f'    金额校验: {mm} 条不一致')
        for sn in months:
            for m in d['price_validation'][sn]['mismatches']:
                print(f'      {year}年 {sn} 行{m["row"]}: {m["name"]!r} 提取={m["extracted"]} B={m["b_val"]}')
    if ne > 0:
        print(f'    无法提取: {ne} 条')
        for sn in months:
            for n in d['price_validation'][sn]['no_extract']:
                print(f'      {year}年 {sn} 行{n["row"]}: {n["name"]!r} B={n["b_val"]}')

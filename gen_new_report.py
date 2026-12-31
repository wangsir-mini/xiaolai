#!/usr/bin/env python3
"""新大屏业绩报表生成器：环形入口 + 可拖动年度卡片 + 年度统计大屏。"""
import openpyxl, json, re, calendar
from collections import Counter
from pathlib import Path
from statistics import median, stdev

BASE_DIR = Path(__file__).resolve().parent
ROOT = BASE_DIR
OUT_DIR = BASE_DIR
DATE_RE = re.compile(r'^\d+\s*[日号]?\s*(?:(?:周|星期|礼拜)[一二三四五六日天0-9])?\s*$')
RANGE_KEYS = ['300', '301_499', '500_999', '1000_1499', '1500_1999', '2000_plus']
RANGE_NAMES = ['300元', '301-499元', '500-999元', '1000-1499元', '1500-1999元', '2000元+']

def is_date_label(value, amount=None):
    try:
        v = str(value).strip()
    except Exception:
        return False
    return bool(DATE_RE.match(v)) and amount == 0

def extract_amounts(ws):
    amounts = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        vals = list(row)
        a = vals[0] if len(vals) > 0 else None
        b = vals[1] if len(vals) > 1 else None
        if a is None:
            continue
        name = str(a).strip()
        if name.startswith('收入:') or name.startswith('收入：'):
            continue
        try:
            amount = int(b) if b is not None else None
        except (TypeError, ValueError):
            amount = None
        if is_date_label(name, amount):
            continue
        if b is None:
            continue
        if amount is None or amount == 0:
            continue
        amounts.append(amount)
    return amounts

def calc_ranges(amounts):
    r = {k: 0 for k in RANGE_KEYS}
    for a in amounts:
        if a == 300:
            k = '300'
        elif a <= 499:
            k = '301_499'
        elif a <= 999:
            k = '500_999'
        elif a <= 1499:
            k = '1000_1499'
        elif a <= 1999:
            k = '1500_1999'
        else:
            k = '2000_plus'
        r[k] += 1
    return r

def calc_daily(ws):
    days = {}
    current_day = None
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        vals = list(row)
        a = vals[0] if len(vals) > 0 else None
        b = vals[1] if len(vals) > 1 else None
        if a is None:
            continue
        name = str(a).strip()
        try:
            amount = int(b) if b is not None else None
        except (TypeError, ValueError):
            amount = None
        if is_date_label(name, amount):
            m = re.match(r'^(\d+)', name)
            if m:
                current_day = int(m.group(1))
            continue
        if name.startswith('收入:') or name.startswith('收入：'):
            continue
        if b is None:
            continue
        if amount is None or amount == 0:
            continue
        if current_day is None:
            continue
        d = days.setdefault(str(current_day), {'orders': 0, 'revenue': 0})
        d['orders'] += 1
        d['revenue'] += amount
    return days

def compute_year(path, year):
    wb = openpyxl.load_workbook(path, data_only=True)
    sheet_names = [s for s in wb.sheetnames if re.match(r'^\d+月$', s)]
    sheet_names.sort(key=lambda s: int(re.match(r'^(\d+)月$', s).group(1)))
    if not sheet_names:
        return None

    months = []
    stats = {}
    ranges = {}
    daily = {}
    rev_list = []
    order_list = []
    avg_list = []
    all_amounts = []
    price_counter = Counter()
    month_dist = {}

    for sn in sheet_names:
        amounts = extract_amounts(wb[sn])
        if not amounts:
            continue
        months.append(sn)
        n = len(amounts)
        total = sum(amounts)
        s = sorted(amounts)
        c = Counter(amounts)
        mode_val, mode_cnt = c.most_common(1)[0]
        stats[sn] = {
            'n': n,
            'sum': total,
            'avg': round(total / n, 1),
            'median': median(s),
            'min': min(s),
            'max': max(s),
            'stdev': round(stdev(s), 1) if n > 1 else 0,
            'mode': mode_val,
            'mode_count': mode_cnt,
        }
        ranges[sn] = calc_ranges(amounts)
        daily[sn] = calc_daily(wb[sn])
        rev_list.append(total)
        order_list.append(n)
        avg_list.append(round(total / n, 1))
        all_amounts.extend(amounts)
        price_counter.update(amounts)
        month_dist[sn] = sorted([{'amount': k, 'count': v} for k, v in c.items()], key=lambda x: x['amount'])

    if not months:
        return None

    total_rev = sum(rev_list)
    total_orders = sum(order_list)
    overall = {
        'sum': total_rev,
        'n': total_orders,
        'avg': round(total_rev / total_orders, 1),
        'median': median(all_amounts),
        'stdev': round(stdev(all_amounts), 1) if len(all_amounts) > 1 else 0,
        'mode': price_counter.most_common(1)[0][0],
    }

    # 月度营收峰值
    best_month = max(months, key=lambda m: stats[m]['sum'])
    best_orders_month = max(months, key=lambda m: stats[m]['n'])

    # 全量分布靠前的价位
    top_prices = [{'amount': k, 'count': v} for k, v in price_counter.most_common(10)]

    return {
        'year': year,
        'label': f'{year}年',
        'months': months,
        'stats': stats,
        'ranges': ranges,
        'daily': daily,
        'month_dist': month_dist,
        'rev_by_month': rev_list,
        'orders_by_month': order_list,
        'avg_by_month': avg_list,
        'overall': overall,
        'top_prices': top_prices,
        'best_month': {'month': best_month, 'sum': stats[best_month]['sum'], 'n': stats[best_month]['n']},
        'best_orders_month': {'month': best_orders_month, 'n': stats[best_orders_month]['n']},
    }

def build_data():
    data = {}
    for path in sorted(ROOT.glob('*年业绩.xlsx')):
        name = path.name
        m = re.match(r'^(\d+)年业绩\.xlsx$', name)
        if not m:
            continue
        year = int(m.group(1))
        d = compute_year(path, year)
        if d:
            data[str(year)] = d
    return data

HTML = r"""
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
<title>年度经营分析大屏</title>
<style>
:root{
  --bg:#050816;
  --panel:rgba(13,22,48,.92);
  --panel2:rgba(9,16,38,.94);
  --line:rgba(83,144,255,.26);
  --cyan:#00d4ff;
  --blue:#3b82f6;
  --purple:#8b5cf6;
  --pink:#f43f5e;
  --green:#00e68a;
  --gold:#fbbf24;
  --text:#e8f0fb;
  --muted:#7b8fb5;
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{height:100%;background:var(--bg);overscroll-behavior:none}
body{
  margin:0;height:100%;background:var(--bg);color:var(--text);
  font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;
  overflow:hidden;overscroll-behavior:none;user-select:none;
}
.hidden{display:none!important}
.bg{position:fixed;inset:0;overflow:hidden;z-index:0}
.bg-grid{position:absolute;inset:0;
  background-image:linear-gradient(rgba(50,90,180,.09) 1px,transparent 1px),linear-gradient(90deg,rgba(50,90,180,.09) 1px,transparent 1px);
  background-size:44px 44px;mask-image:radial-gradient(circle at 50% 50%,#000 0%,transparent 78%);
}
.star{position:absolute;border-radius:50%;background:#6ad7ff;opacity:.7;animation:twinkle 3s ease-in-out infinite}
body.report-open .star{animation:none;opacity:.25}
@keyframes twinkle{0%,100%{opacity:.2;transform:scale(.7)}50%{opacity:.9;transform:scale(1)}}

/* ── 环形入口 ── */
#screenEntrance{position:relative;z-index:1;height:100%;width:100%}
.entrance-head{position:absolute;left:0;right:0;top:4%;text-align:center;z-index:3;pointer-events:none}
.entrance-title{font-size:clamp(22px,4.2vw,46px);font-weight:800;letter-spacing:.12em;
  background:linear-gradient(90deg,#00d4ff,#a78bfa,#ff5f8f);-webkit-background-clip:text;background-clip:text;color:transparent;
  filter:drop-shadow(0 0 18px rgba(0,212,255,.45))}
.entrance-sub{color:var(--muted);font-size:clamp(11px,1.6vw,15px);letter-spacing:.3em;margin-top:6px}

.orb{position:absolute;left:50%;top:50%;width:min(72vmin,660px);height:min(72vmin,660px);transform:translate(-50%,-50%)}
.orb::before{
  content:"";position:absolute;inset:0;border-radius:50%;
  border:1px solid rgba(70,130,255,.32);
  box-shadow:0 0 60px rgba(0,160,255,.35),inset 0 0 40px rgba(0,120,255,.14);
  background:radial-gradient(circle at 50% 50%,rgba(0,80,180,.12),rgba(0,20,70,.35));
  animation:orbPulse 4s ease-in-out infinite;
}
.orb::after{
  content:"";position:absolute;inset:8%;border-radius:50%;
  border:1px dashed rgba(0,220,255,.35);animation:spin 26s linear infinite;
}
.orb::before,.orb::after{pointer-events:none}
@keyframes spin{to{transform:rotate(360deg)}}
@keyframes orbPulse{0%,100%{transform:scale(1)}50%{transform:scale(1.025)}}

.orb-core{position:absolute;left:50%;top:50%;width:44%;height:44%;transform:translate(-50%,-50%);border-radius:50%;z-index:2;
  display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;pointer-events:auto;
  background:rgba(2,10,36,.85);border:1px solid rgba(80,170,255,.42);cursor:pointer;outline:none;
  box-shadow:0 0 24px rgba(0,200,255,.38) inset,0 0 46px rgba(0,200,255,.45);
  transition:box-shadow .35s ease,border-color .35s ease,background .35s ease}
.orb-core:hover{box-shadow:0 0 30px rgba(0,240,255,.6) inset,0 0 64px rgba(0,220,255,.58)}
.orb-core:focus-visible{outline:2px solid #00d4ff;outline-offset:4px}
.orb-core.active{background:radial-gradient(circle at 50% 40%,rgba(0,150,180,.45),rgba(2,10,36,.9));border-color:#00e0ff;
  box-shadow:0 0 32px rgba(0,255,230,.65) inset,0 0 82px rgba(0,225,255,.65)}
.power-icon{width:42%;max-width:118px;height:auto;color:#8fe9ff;filter:drop-shadow(0 0 12px rgba(0,210,255,.8));
  transition:transform .45s cubic-bezier(.16,1,.3,1),color .3s ease}
.power-icon path{fill:none;stroke:currentColor;stroke-width:4.5;stroke-linecap:round}
.orb-core:hover .power-icon{color:#fff;transform:scale(1.08)}
.orb-core.active .power-icon{color:#fff;transform:rotate(180deg) scale(1.1)}
.orb-core span{color:var(--muted);font-size:clamp(9px,1.3vw,12px);letter-spacing:.22em;margin-top:8px}

#cardLayer{position:absolute;inset:0;z-index:6;pointer-events:none}
#cardLayer .year-card{pointer-events:auto}

.year-card{position:absolute;z-index:4;border-radius:20px;cursor:grab;touch-action:none;
  background:linear-gradient(145deg,rgba(20,42,86,.92),rgba(7,15,40,.88));
  border:1px solid rgba(96,165,250,.45);
  box-shadow:0 8px 34px rgba(0,80,200,.35),0 0 0 1px rgba(255,255,255,.03) inset;
  display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;
  transition:left .9s cubic-bezier(.16,1,.3,1),top .9s cubic-bezier(.16,1,.3,1),width .9s cubic-bezier(.16,1,.3,1),height .9s cubic-bezier(.16,1,.3,1),border-radius .7s ease,background .7s ease,box-shadow .7s ease,opacity .6s ease,transform .2s ease}
.year-card:hover{z-index:20;border-color:#00d4ff;box-shadow:0 14px 50px rgba(0,210,255,.55)}
.year-card:active{cursor:grabbing}
.year-card.is-current{background:linear-gradient(145deg,rgba(0,90,140,.92),rgba(18,12,70,.88));border-color:var(--cyan)}

.year-card.ring-mode{width:88px!important;height:88px!important;border-radius:50%;
  background:radial-gradient(circle at 35% 30%,rgba(118,203,255,.95),rgba(27,58,140,.94) 55%,rgba(7,15,45,.98));
  box-shadow:0 0 18px rgba(90,190,255,.65),0 0 36px rgba(80,150,255,.28) inset,0 0 0 1px rgba(255,255,255,.12) inset}
.year-card.ring-mode::before{content:"★";display:block;margin-bottom:2px;font-size:17px;color:#fff;
  text-shadow:0 0 8px #00d4ff,0 0 16px #3b82f6;animation:starTwinkle 1.7s ease-in-out infinite}
.year-card.ring-mode .yc-year{font-size:14px;font-weight:800;color:#fff;letter-spacing:.05em;
  text-shadow:0 0 8px rgba(0,220,255,.8)}
.year-card.ring-mode .yc-detail{display:none!important}

.year-card.big{border-radius:22px;background:linear-gradient(135deg,rgba(9,22,58,.96),rgba(38,20,94,.88),rgba(9,52,96,.94),rgba(75,18,98,.88));background-size:220% 220%;
  animation:gradientFlow 3.8s linear infinite;box-shadow:0 18px 52px rgba(20,10,80,.72),0 0 28px rgba(0,215,255,.32)}
.year-card.big::before{content:none}
.year-card.big .yc-detail{display:block}
.year-card.big .yc-year{font-size:clamp(20px,2.6vw,32px);font-weight:800;color:#fff;letter-spacing:.08em}
.year-card.big:hover{transform:scale(1.06)}

@keyframes gradientFlow{0%{background-position:0% 50%}50%{background-position:100% 50%}100%{background-position:0% 50%}}
@keyframes starTwinkle{0%,100%{opacity:.75;transform:scale(.92)}50%{opacity:1;transform:scale(1.12)}}

.year-card .yc-detail{display:none;text-align:center}
.year-card:hover .yc-detail{display:block}
.year-card .yc-main{font-size:clamp(13px,2vw,18px);color:#6ae4ff;font-weight:800;margin-top:9px}
.year-card .yc-sub{font-size:clamp(9px,1.3vw,12px);color:var(--muted);margin-top:6px;padding-bottom:4px}

/* ── 大屏报表 ── */
#screenReport{--report-pad:18px;position:relative;z-index:1;height:100%;width:100%;overflow-y:auto;overflow-x:hidden;overscroll-behavior:contain;scrollbar-gutter:stable;padding:0 var(--report-pad) calc(96px + env(safe-area-inset-bottom));background:
  radial-gradient(circle at 12% 8%,rgba(50,80,200,.24),transparent 38%),
  radial-gradient(circle at 88% 12%,rgba(180,60,210,.16),transparent 34%),
  radial-gradient(circle at 50% 100%,rgba(0,180,160,.12),transparent 40%),var(--bg)}
.dash-toolbar{position:sticky;top:0;z-index:30;display:flex;align-items:center;justify-content:space-between;
  margin:0 calc(0px - var(--report-pad)) 18px;padding:12px calc(var(--report-pad) + 16px);
  border-radius:0 0 18px 18px;background:#08122e;border:0;border-bottom:1px solid var(--line);
  box-shadow:0 10px 28px rgba(0,0,0,.38)}
.dash-toolbar .title{display:flex;align-items:center;gap:10px;font-weight:800;letter-spacing:.08em}
.dash-toolbar .title .dot{width:10px;height:10px;border-radius:50%;background:var(--green);box-shadow:0 0 12px var(--green)}
.btn-back{position:fixed;right:24px;bottom:calc(24px + env(safe-area-inset-bottom));z-index:100;
  width:56px;height:56px;padding:0;border-radius:50%;border:1px solid rgba(0,212,255,.8);
  background:radial-gradient(circle at 35% 28%,rgba(42,126,230,.78),rgba(7,16,43,.99) 70%);
  color:#dff7ff;cursor:pointer;display:flex;align-items:center;justify-content:center;
  box-shadow:0 0 0 4px rgba(0,212,255,.08),0 0 24px rgba(0,212,255,.42),0 14px 30px rgba(0,0,0,.45),inset 0 1px 0 rgba(255,255,255,.2);
  transition:transform .22s ease,border-color .22s ease,box-shadow .22s ease}
.btn-back::before{content:"";position:absolute;inset:-7px;border-radius:50%;border:1px solid rgba(0,212,255,.32);
  animation:returnRing 2.4s ease-out infinite;pointer-events:none}
.btn-back svg{width:26px;height:26px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;
  filter:drop-shadow(0 0 6px rgba(0,212,255,.85))}
.btn-back:hover{transform:scale(1.09);border-color:#7ee7ff;color:#fff;
  box-shadow:0 0 0 6px rgba(0,212,255,.12),0 0 32px rgba(0,212,255,.58),0 16px 34px rgba(0,0,0,.48)}
.btn-back:active{transform:scale(.94)}
.btn-back:focus-visible{outline:2px solid #7ee7ff;outline-offset:4px}
@keyframes returnRing{0%{transform:scale(.84);opacity:.8}75%,100%{transform:scale(1.18);opacity:0}}

.kpi-grid{display:grid;grid-template-columns:repeat(6,1fr);gap:14px;margin-bottom:14px}
.kpi{position:relative;overflow:hidden;border-radius:18px;padding:16px 14px;min-height:104px;
  background:var(--panel);border:1px solid var(--line)}
.kpi::after{content:"";position:absolute;right:-18px;top:-18px;width:64px;height:64px;border-radius:50%;background:radial-gradient(circle,currentColor,transparent 68%);opacity:.24}
.kpi .k-label{color:var(--muted);font-size:12px;letter-spacing:.08em}
.kpi .k-value{font-size:clamp(20px,2.5vw,32px);font-weight:800;margin-top:8px;letter-spacing:.02em}
.kpi .k-note{color:var(--muted);font-size:11px;margin-top:7px}
.kpi.k-cyan{color:var(--cyan)}.kpi.k-blue{color:#7cb8ff}.kpi.k-purple{color:#c4b5fd}
.kpi.k-green{color:var(--green)}.kpi.k-gold{color:var(--gold)}.kpi.k-pink{color:#ff8ba7}

.panel-grid{display:grid;grid-template-columns:repeat(12,1fr);gap:14px}
.panel{background:var(--panel2);border:1px solid var(--line);border-radius:18px;padding:14px;min-width:0}
.panel h3{margin:0 0 12px;font-size:15px;font-weight:700;letter-spacing:.06em;color:#cfe2ff}
.panel .chart-body{position:relative;height:260px}
.panel .chart-body.donut-chart{height:360px}
.panel.w12 .chart-body{height:320px}
.panel.w12 .chart-body.daily-chart{height:420px}
.panel.w6{grid-column:span 6}.panel.w4{grid-column:span 4}.panel.w12{grid-column:span 12}
.month-tabs{display:inline-flex;flex-wrap:wrap;gap:6px;margin-left:10px;vertical-align:middle}
.month-tab{appearance:none;border:1px solid rgba(90,150,255,.35);background:rgba(10,25,60,.72);color:#9bb9e8;border-radius:999px;padding:5px 10px;font-size:12px;font-weight:700;cursor:pointer;transition:.2s}
.month-tab:hover{border-color:#00d4ff;color:#fff}
.month-tab.active{background:linear-gradient(135deg,rgba(0,170,255,.35),rgba(100,70,255,.35));border-color:#00d4ff;color:#fff;box-shadow:0 0 12px rgba(0,212,255,.35)}
.subchart-title{display:flex;align-items:center;gap:8px;margin:16px 0 10px;font-size:14px;font-weight:700;color:#cfe2ff;letter-spacing:.05em}

.data-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border-radius:14px;border:1px solid var(--line);scrollbar-width:thin;scrollbar-color:rgba(0,212,255,.45) rgba(8,18,46,.6)}
.data-wrap::-webkit-scrollbar,.panel-scroll::-webkit-scrollbar{height:8px}
.data-wrap::-webkit-scrollbar-thumb,.panel-scroll::-webkit-scrollbar-thumb{background:rgba(0,212,255,.42);border-radius:999px}
table.data{width:100%;border-collapse:collapse;font-size:13px;min-width:900px}
table.data th,table.data td{padding:10px 12px;border-bottom:1px solid rgba(80,130,190,.14);white-space:nowrap;text-align:right}
table.data th{background:rgba(32,58,110,.45);color:#9bc6ff;font-weight:700;position:sticky;top:0}
table.data td:first-child,table.data th:first-child{text-align:left}
table.data tr:hover td{background:rgba(30,70,140,.2)}

.tag{display:inline-block;margin-left:8px;padding:2px 8px;border-radius:999px;font-size:10px;
  color:#8fe9ff;background:rgba(0,212,255,.10);border:1px solid rgba(0,212,255,.25);vertical-align:middle}
#priceDepthWrap table.data{min-width:920px}
#priceDepthWrap td.num-high{color:#00d4ff;font-weight:800}
#priceDepthWrap td.num-total{color:#fff;font-weight:800}
.top-summary-head{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:12px}
.top-summary-head h3{margin:0}
.summary-signals{display:flex;align-items:center;justify-content:flex-end;flex-wrap:wrap;gap:8px}
.summary-signal{padding:5px 10px;border-radius:999px;background:rgba(13,32,68,.72);border:1px solid rgba(95,155,255,.24);
  font-size:11px;color:#9ec8f4;white-space:nowrap}
.summary-signal strong{color:#eef9ff;font-weight:800}
.year-summary{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}
.year-summary .summary-card{position:relative;padding:14px 16px 14px 18px;border-radius:14px;overflow:hidden;
  background:linear-gradient(135deg,rgba(14,32,72,.84),rgba(10,18,44,.9));border:1px solid rgba(83,144,255,.22)}
.year-summary .summary-card::before{content:"";position:absolute;left:0;top:14px;bottom:14px;width:3px;border-radius:0 4px 4px 0;
  background:linear-gradient(180deg,#00d4ff,#3b82f6)}
.year-summary .summary-card.sc-purple::before{background:linear-gradient(180deg,#8b5cf6,#ff5f8f)}
.year-summary .summary-card.sc-gold::before{background:linear-gradient(180deg,#fbbf24,#f97316)}
.year-summary .summary-card.sc-green::before{background:linear-gradient(180deg,#00e68a,#00d4ff)}
.year-summary h4{margin:0 0 8px;font-size:13px;color:#9fd8ff;letter-spacing:.08em}
.year-summary p{margin:0;color:#c8d8f5;font-size:13px;line-height:1.9;text-align:justify}
.year-summary strong{color:#f2fbff;font-weight:800}
.top-summary{margin-bottom:14px}

@media (max-width:900px){
  .kpi-grid{grid-template-columns:repeat(2,1fr)}
  .panel.w4,.panel.w6{grid-column:span 12}
  .panel.w12 .chart-body{height:280px}
  .panel.w12 .chart-body.daily-chart{height:340px}
  .panel .chart-body.donut-chart{height:340px}
  .year-summary{grid-template-columns:1fr}
}
@media (max-width:600px){
  .panel-scroll{overflow-x:auto;overflow-y:hidden;-webkit-overflow-scrolling:touch;scrollbar-width:thin;scrollbar-color:rgba(0,212,255,.45) rgba(8,18,46,.6)}
  .panel-scroll h3{position:sticky;left:0;z-index:4;width:max-content;max-width:calc(100vw - 70px)}
  .panel-scroll .chart-body{min-width:900px}
  .panel-scroll .chart-body.daily-chart,.panel-scroll .chart-body.price-dist-chart{min-width:1200px}
  .btn-back{right:14px;bottom:calc(14px + env(safe-area-inset-bottom));width:50px;height:50px}
  .btn-back svg{width:23px;height:23px}
  .top-summary-head{align-items:flex-start}
  .summary-signals{justify-content:flex-start}
}
@media (max-width:480px){
  #screenReport{--report-pad:10px;padding:0 var(--report-pad) calc(82px + env(safe-area-inset-bottom))}
  .dash-toolbar{margin-bottom:12px;padding:11px calc(var(--report-pad) + 10px)}
  .kpi-grid{gap:8px}
  .panel-grid{gap:8px}
  .panel .chart-body{height:220px}
  .panel.w12 .chart-body{height:220px}
  .panel.w12 .chart-body.daily-chart{height:300px}
}
</style>
</head>
<body>
<div class="bg" id="bg"></div>

<section id="screenEntrance">
  <div class="entrance-head">
    <div class="entrance-title">年度经营分析</div>
    <div class="entrance-sub">BUSINESS INTELLIGENCE · 2026—2030</div>
  </div>
  <div class="orb" id="orb">
    <div class="orb-core" id="orbCore" role="button" tabindex="0" aria-label="切换年份卡片展开与收起">
      <svg class="power-icon" viewBox="0 0 64 64" aria-hidden="true">
        <path d="M32 7v22"></path>
        <path d="M19.5 15.5a22 22 0 1 0 25 0"></path>
      </svg>
      <span id="orbHint">点击切换</span>
    </div>
  </div>
  <div id="cardLayer"></div>
</section>

<section id="screenReport" class="hidden">
  <div class="dash-toolbar">
    <div class="title"><span class="dot"></span><span id="dashTitle">年度统计大屏</span></div>
  </div>
  <button class="btn-back" id="btnBack" type="button" aria-label="返回环形入口" title="返回环形入口">
    <svg viewBox="0 0 24 24" aria-hidden="true">
      <path d="M4 12a8 8 0 1 0 2.3-5.6"></path>
      <path d="M4 5v5h5"></path>
    </svg>
  </button>
  <div class="panel top-summary">
    <div class="top-summary-head">
      <h3>年度数据总结 <span class="tag">自动生成</span></h3>
      <div class="summary-signals" id="summarySignals"></div>
    </div>
    <div class="year-summary" id="yearSummary"></div>
  </div>
  <div class="kpi-grid" id="kpiGrid"></div>
  <div class="panel-grid">
    <div class="panel w6"><h3>价位单数占比</h3><div class="chart-body donut-chart"><canvas id="chDonut"></canvas></div></div>
    <div class="panel w6"><h3>热门价位 TOP 10</h3><div class="chart-body"><canvas id="chTop"></canvas></div></div>
    <div class="panel w12 panel-scroll"><h3>月度营收趋势</h3><div class="chart-body"><canvas id="chRevenue"></canvas></div></div>
    <div class="panel w12 panel-scroll"><h3>月度单数趋势</h3><div class="chart-body"><canvas id="chOrders"></canvas></div></div>
    <div class="panel w12 panel-scroll"><h3>月单均价趋势</h3><div class="chart-body"><canvas id="chAvg"></canvas></div></div>
    <div class="panel w12 panel-scroll"><h3>各月价格区间单数构成</h3><div class="chart-body"><canvas id="chRange"></canvas></div></div>
    <div class="panel w12"><h3>价格深度分析 <span class="tag">各月价格区间单数</span></h3><div class="data-wrap" id="priceDepthWrap"></div></div>
    <div class="panel w12 panel-scroll"><h3>各月当日总天数构成 (堆叠)</h3><div class="chart-body"><canvas id="chDailyDays"></canvas></div></div>
    <div class="panel w12 panel-scroll"><h3>日度活跃度 <span class="month-tabs" id="monthTabs"></span></h3><div class="chart-body daily-chart"><canvas id="chDaily"></canvas></div><div class="subchart-title">当月价格分布 <span class="tag" id="priceDistMonth"></span></div><div class="chart-body price-dist-chart"><canvas id="chDailyPriceDist"></canvas></div></div>
    <div class="panel w12"><h3>逐月统计明细</h3><div class="data-wrap" id="tableWrap"></div></div>
  </div>
</section>

<script src="chart.umd.min.js"></script>
<script>
const DATA = __DATA_JSON__;
const YEARS = Object.keys(DATA).sort();
const CURRENT_YEAR = YEARS.length ? YEARS[YEARS.length-1] : null;
const CARD_LAYER = document.getElementById('cardLayer');
const ORB = document.getElementById('orb');
const entranceScreen = document.getElementById('screenEntrance');
const reportScreen = document.getElementById('screenReport');
const RANGE_KEYS = ['300','301_499','500_999','1000_1499','1500_1999','2000_plus'];
const RANGE_NAMES = ['300元','301-499元','500-999元','1000-1499元','1500-1999元','2000元+'];
const RANGE_COLORS = ['#0ea5e9','#22c55e','#8b5cf6','#00d4ff','#f59e0b','#f43f5e'];

Chart.defaults.color = '#7b8fb5';
Chart.defaults.borderColor = 'rgba(80,130,190,.14)';
Chart.defaults.font.family = '-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif';

function formatMoneyPlain(v){
  return String(Math.round(Number(v) || 0));
}

function priceRangeColor(v){
  const n = Number(v) || 0;
  if(n === 300) return '#0ea5e9';
  if(n <= 499) return '#22c55e';
  if(n <= 999) return '#8b5cf6';
  if(n <= 1499) return '#00d4ff';
  if(n <= 1999) return '#f59e0b';
  return '#f43f5e';
}

Chart.register({
  id:'dashValueLabels',
  afterDatasetsDraw(chart){
    if(chart.config.type === 'doughnut') return;
    const ctx = chart.ctx;
    const horizontal = chart.options.indexAxis === 'y';
    ctx.save();
    chart.data.datasets.forEach((ds, di)=>{
      if(ds.showLabels !== true) return;
      const meta = chart.getDatasetMeta(di);
      if(meta.hidden) return;
      const isLine = ds.type === 'line';
      const count = meta.data.length;
      const lineStep = (chart.width < 600 && count > 20) ? 4 : ((chart.width < 600 && count > 8) ? 2 : 1);
      meta.data.forEach((el, i)=>{
        const raw = ds.data[i];
        if(raw === null || raw === undefined) return;
        if(raw === 0 && ds.hideZeroLabels) return;
        if(isLine && i % lineStep !== 0) return;
        const text = ds.valueFormatter ? ds.valueFormatter(raw) : String(raw);
        ctx.save();
        ctx.font = (isLine ? '600 10px ' : '700 11px ') + Chart.defaults.font.family;
        ctx.shadowColor = 'rgba(0,0,0,.95)';
        ctx.shadowBlur = 5;
        if(horizontal){
          ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillStyle = '#d7e7ff';
          ctx.fillText(text, el.x + 6, el.y);
        } else if(isLine){
          ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillStyle = '#8de9ff';
          ctx.fillText(text, el.x, el.y - 8);
        } else if(ds.labelInside){
          ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillStyle = '#ffffff';
          ctx.fillText(text, el.x, (el.y + el.base) / 2);
        } else {
          ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillStyle = '#e0ecff';
          ctx.fillText(text, el.x, el.y - 5);
        }
        ctx.restore();
      });
    });
    ctx.restore();
  }
});

Chart.register({
  id:'stackTotals',
  afterDatasetsDraw(chart, args, opts){
    if(!opts || !opts.enabled) return;
    const ctx = chart.ctx;
    const labels = chart.data.labels || [];
    ctx.save();
    labels.forEach((_, i)=>{
      let total = 0, x = null, topY = null;
      chart.data.datasets.forEach((ds, di)=>{
        const meta = chart.getDatasetMeta(di);
        if(meta.hidden) return;
        total += Number(ds.data[i] || 0);
        const el = meta.data[i];
        if(el){
          if(x === null) x = el.x;
          if(topY === null || el.y < topY) topY = el.y;
        }
      });
      if(total > 0 && x !== null && topY !== null){
        ctx.font = '800 11px ' + Chart.defaults.font.family;
        ctx.textAlign = 'center'; ctx.textBaseline = 'bottom';
        ctx.fillStyle = '#dff7ff'; ctx.shadowColor = 'rgba(0,0,0,.95)'; ctx.shadowBlur = 5;
        ctx.fillText(total + '单', x, topY - 7);
      }
    });
    ctx.restore();
  }
});

Chart.register({
  id:'doughnutValueLabels',
  afterDatasetsDraw(chart){
    if(chart.config.type !== 'doughnut') return;
    const ds = chart.data.datasets[0];
    if(!ds) return;
    const meta = chart.getDatasetMeta(0);
    const ctx = chart.ctx;
    ctx.save();
    meta.data.forEach((arc, i)=>{
      const val = Number(ds.data[i] || 0);
      if(!val || arc.endAngle - arc.startAngle < 0.28) return;
      const mid = (arc.startAngle + arc.endAngle) / 2;
      const r = (arc.innerRadius + arc.outerRadius) / 2;
      const x = arc.x + Math.cos(mid) * r;
      const y = arc.y + Math.sin(mid) * r;
      ctx.font = '700 11px ' + Chart.defaults.font.family;
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillStyle = '#fff';
      ctx.shadowColor = 'rgba(0,0,0,.85)'; ctx.shadowBlur = 4;
      ctx.fillText(val + '单', x, y);
    });
    ctx.restore();
  }
});

Chart.register({
  id:'doughnutOuterPercent',
  afterDatasetsDraw(chart){
    if(chart.config.type !== 'doughnut') return;
    const ds = chart.data.datasets[0];
    if(!ds) return;
    const meta = chart.getDatasetMeta(0);
    const total = ds.data.reduce((sum, v)=>sum + (Number(v) || 0), 0);
    if(!total) return;
    const ctx = chart.ctx;
    const chartArea = chart.chartArea;
    const labelMargin = Math.max(38, Math.min(52, chart.width * 0.11));
    const items = [];

    meta.data.forEach((arc, i)=>{
      const val = Number(ds.data[i] || 0);
      if(!val) return;
      const pct = (val / total * 100).toFixed(1).replace('.0','') + '%';
      const mid = (arc.startAngle + arc.endAngle) / 2;
      const side = Math.cos(mid) >= 0 ? 1 : -1;
      const startRadius = arc.outerRadius + 2;
      const elbowRadius = arc.outerRadius + 14;
      const startX = arc.x + Math.cos(mid) * startRadius;
      const startY = arc.y + Math.sin(mid) * startRadius;
      const kneeX = arc.x + Math.cos(mid) * elbowRadius;
      const naturalY = arc.y + Math.sin(mid) * elbowRadius;
      const labelX = side > 0 ? chart.width - labelMargin : labelMargin;
      items.push({i, pct, side, startX, startY, kneeX, labelX, labelY:naturalY});
    });

    // Keep labels on each side separated, while keeping the whole group inside the donut band.
    const minY = chartArea.top + 12;
    const maxY = chartArea.bottom - 12;
    const minGap = 20;
    [items.filter(x=>x.side>0), items.filter(x=>x.side<0)].forEach(group=>{
      if(!group.length) return;
      group.sort((a,b)=>a.labelY-b.labelY);

      // Clamp first, then stack labels with a fixed gap. Shifting the whole group
      // (instead of clamping each label) prevents labels near an edge from
      // collapsing onto the same boundary line.
      group.forEach(it=>{ it.labelY = Math.max(minY, Math.min(maxY, it.labelY)); });
      for(let i=1; i<group.length; i++){
        group[i].labelY = Math.max(group[i].labelY, group[i-1].labelY + minGap);
      }

      const bottomOverflow = group[group.length-1].labelY - maxY;
      if(bottomOverflow > 0){
        group.forEach(it=>{ it.labelY -= bottomOverflow; });
      }
      const topOverflow = minY - group[0].labelY;
      if(topOverflow > 0){
        group.forEach(it=>{ it.labelY += topOverflow; });
      }
    });

    ctx.save();
    ctx.font = '700 11px ' + Chart.defaults.font.family;
    ctx.textBaseline = 'middle';
    ctx.shadowColor = 'rgba(0,0,0,.85)';
    ctx.shadowBlur = 4;
    items.forEach(it=>{
      const color = Array.isArray(ds.backgroundColor) ? ds.backgroundColor[it.i] : '#7dd3fc';
      ctx.strokeStyle = color || '#7dd3fc';
      ctx.lineWidth = 1.25;
      ctx.beginPath();
      ctx.moveTo(it.startX, it.startY);
      ctx.lineTo(it.kneeX, it.labelY);
      ctx.lineTo(it.labelX, it.labelY);
      ctx.stroke();
      ctx.fillStyle = '#f0fbff';
      ctx.textAlign = it.side > 0 ? 'left' : 'right';
      ctx.fillText(it.pct, it.labelX + it.side * 5, it.labelY);
    });
    ctx.restore();
  }
});

/* 星空背景 */
(function makeStars(){
  const bg = document.getElementById('bg');
  for(let i=0;i<90;i++){
    const s = document.createElement('i');
    s.className = 'star';
    const size = Math.random()*2.2 + .8;
    s.style.width = size+'px'; s.style.height = size+'px';
    s.style.left = (Math.random()*100)+'%';
    s.style.top = (Math.random()*100)+'%';
    s.style.animationDelay = (Math.random()*4)+'s';
    s.style.animationDuration = (2+Math.random()*3)+'s';
    bg.appendChild(s);
  }
})();

let orbitOffset = 0;
let dragState = null;
let scattered = false;
let ycCards = [];
let YCARD_COUNT = 1;
const ORB_CORE = document.getElementById('orbCore');
const ORB_HINT = document.getElementById('orbHint');

function buildEntrance(){
  CARD_LAYER.innerHTML = '';
  ycCards = [];
  YEARS.forEach(year=>{
    const d = DATA[year];
    const el = document.createElement('div');
    el.className = 'year-card ring-mode' + (year === CURRENT_YEAR ? ' is-current' : '');
    el.dataset.year = year;
    el.innerHTML =
      '<div class="yc-year">'+d.year+'</div>' +
      '<div class="yc-detail">' +
        '<div class="yc-main">¥'+Number(d.overall.sum).toLocaleString('zh-CN')+'</div>' +
        '<div class="yc-sub">'+d.overall.n+' 单 · 均价 ¥'+Number(d.overall.avg).toLocaleString('zh-CN')+'</div>' +
      '</div>';
    el.addEventListener('pointerdown', ev=>onCardDown(ev, year, el));
    CARD_LAYER.appendChild(el);
    ycCards.push({year, el});
  });
  scattered = false;
  orbitOffset = 0;
  ORB_CORE.classList.remove('active');
  ORB_HINT.textContent = '点击切换';
  layoutCards();
}
window.addEventListener('resize', layoutCards);

function toggleScatter(){
  scattered = !scattered;
  ORB_CORE.classList.toggle('active', scattered);
  ORB_HINT.textContent = scattered ? '点击收回' : '点击展开';
  ycCards.forEach(c=>{
    c.el.classList.toggle('big', scattered);
    c.el.classList.toggle('ring-mode', !scattered);
  });
  layoutCards();
}

function layoutCards(){
  if(!YCARD_COUNT) return;
  if(scattered){ layoutScatter(); return; }
  layoutRing();
}

function layoutRing(){
  const rect = ORB.getBoundingClientRect();
  const centerX = rect.left + rect.width/2;
  const centerY = rect.top + rect.height/2;
  const baseRadius = Math.min(rect.width, rect.height)/2;
  const starSize = Math.max(64, Math.min(96, baseRadius*0.34));
  const radius = baseRadius*0.80;
  ycCards.forEach((c,i)=>{
    const w = starSize;
    c.el.style.width = w+'px';
    c.el.style.height = w+'px';
    const angle = (i*360/YCARD_COUNT)+orbitOffset-90;
    const rad = angle*Math.PI/180;
    c.el.style.left = (centerX + Math.cos(rad)*radius - w/2)+'px';
    c.el.style.top = (centerY + Math.sin(rad)*radius - w/2)+'px';
  });
  window._entranceGeom = {centerX, centerY, radius, starSize};
}

function scatterSlots(n, cardW, cardH){
  const vw = Math.max(document.documentElement.clientWidth || 0, window.innerWidth || 0);
  const vh = Math.max(document.documentElement.clientHeight || 0, window.innerHeight || 0);
  const slots = [];
  const marginX = Math.min(vw*0.08, 90);
  const topBase = vh*0.16;
  const usableW = Math.max(10, vw - marginX*2 - cardW);
  const cols = n <= 2 ? 2 : 3;
  const rows = Math.ceil(n/cols);
  const colW = usableW / Math.max(1, cols-1);
  const rowH = (vh*0.42) / Math.max(1, rows-1);
  for(let i=0;i<n;i++){
    const row = Math.floor(i/cols);
    const col = i%cols;
    const baseX = marginX + col*colW;
    const baseY = topBase + row*rowH;
    const x = Math.max(16, Math.min(baseX, vw - cardW - 16));
    const y = Math.max(16, Math.min(baseY, vh - cardH - 16));
    const jx = (Math.random()*0.12-0.06)*(cols>1?colW:vw*0.08);
    const jy = (Math.random()*0.10-0.05)*(rows>1?rowH:vh*0.06);
    slots.push({x:Math.max(16, Math.min(x+jx, vw-cardW-16)), y:Math.max(16, Math.min(y+jy, vh-cardH-16))});
  }
  return slots;
}

function layoutScatter(){
  const w = Math.min(280, Math.max(200, window.innerWidth*0.30));
  const h = Math.round(w*0.78);
  const slots = scatterSlots(YCARD_COUNT, w, h);
  ycCards.forEach((c,i)=>{
    const p = slots[i] || slots[0];
    c.el.style.width = w+'px';
    c.el.style.height = h+'px';
    c.el.style.left = p.x+'px';
    c.el.style.top = p.y+'px';
  });
}

function onCardDown(ev, year, el){
  ev.preventDefault();
  const geom = window._entranceGeom || {};
  dragState = {
    startX: ev.clientX, startY: ev.clientY,
    startAngle: geom.centerX ? Math.atan2(ev.clientY-geom.centerY, ev.clientX-geom.centerX) : 0,
    startOrbit: orbitOffset,
    moved: false,
    year, el,
    scattered: scattered
  };
  window.addEventListener('pointermove', onDragMove);
  window.addEventListener('pointerup', onDragUp, {once:true});
}
function onDragMove(ev){
  if(!dragState) return;
  if(dragState.scattered){
    if(Math.hypot(ev.clientX-dragState.startX, ev.clientY-dragState.startY)>6) dragState.moved = true;
    return;
  }
  const geom = window._entranceGeom;
  if(!geom || !geom.centerX) return;
  const nowAngle = Math.atan2(ev.clientY-geom.centerY, ev.clientX-geom.centerX);
  const delta = (nowAngle - dragState.startAngle)*180/Math.PI;
  const movedPx = Math.hypot(ev.clientX-dragState.startX, ev.clientY-dragState.startY);
  if(movedPx>6) dragState.moved = true;
  orbitOffset = dragState.startOrbit + delta;
  layoutRing();
}
function onDragUp(ev){
  window.removeEventListener('pointermove', onDragMove);
  if(!dragState) return;
  const wasDragged = dragState.moved;
  const year = dragState.year;
  const wasScattered = dragState.scattered;
  dragState = null;
  if(wasScattered){
    if(!wasDragged) openReport(year);
    return;
  }
  if(wasDragged){
    const step = 360/YCARD_COUNT;
    orbitOffset = Math.round(orbitOffset/step)*step;
    layoutRing();
    return;
  }
  openReport(year);
}

function openReport(year){
  document.body.classList.add('report-open');
  entranceScreen.classList.add('hidden');
  reportScreen.classList.remove('hidden');
  requestAnimationFrame(()=>renderCharts(year));
}
document.getElementById('btnBack').addEventListener('click', ()=>{
  document.body.classList.remove('report-open');
  reportScreen.classList.add('hidden');
  entranceScreen.classList.remove('hidden');
  layoutCards();
});

function makeStarsCount(n){
  let s = '';
  for(let i=0;i<n;i++) s += '★';
  return s;
}

let charts = {};
function destroyCharts(){
  Object.keys(charts).forEach(k=>{ if(charts[k]){ charts[k].destroy(); } });
  charts = {};
}

function renderKpis(d){
  const grid = document.getElementById('kpiGrid');
  grid.innerHTML = '';
  const items = [
    ['总营收', '¥'+Number(d.overall.sum).toLocaleString('zh-CN'), '业绩年度累计', 'k-cyan'],
    ['总单数', Number(d.overall.n).toLocaleString('zh-CN')+' 单', '有效订单合计', 'k-blue'],
    ['单均价', '¥'+Number(d.overall.avg).toLocaleString('zh-CN'), '营收 ÷ 单数', 'k-purple'],
    ['价格中位数', '¥'+Number(d.overall.median).toLocaleString('zh-CN'), '金额排序中位点', 'k-green'],
    ['最高月营收', d.best_month.month+' · ¥'+Number(d.best_month.sum).toLocaleString('zh-CN'), d.best_month.n+' 单', 'k-gold'],
    ['最高单量月', d.best_orders_month.month+' · '+d.best_orders_month.n+' 单', '单月订单峰值', 'k-pink'],
  ];
  items.forEach(it=>{
    const div = document.createElement('div');
    div.className = 'kpi '+it[3];
    div.innerHTML = '<div class="k-label">'+it[0]+'</div><div class="k-value">'+it[1]+'</div><div class="k-note">'+it[2]+'</div>';
    grid.appendChild(div);
  });
}

function renderCharts(year){
  const d = DATA[year];
  const labels = d.months;
  document.getElementById('dashTitle').textContent = d.label + ' · 年度统计大屏';
  renderKpis(d);
  renderMonthTabs(d, d.months[0]);
  destroyCharts();

  charts.revenue = new Chart(document.getElementById('chRevenue').getContext('2d'), {
    type:'line',
    data:{
      labels,
      datasets:[{
        label:'营收 (¥)', data:d.rev_by_month,
        borderColor:'#00d4ff', backgroundColor:'rgba(0,212,255,.12)', pointBackgroundColor:'#00d4ff',
        pointBorderColor:'#07102a', pointBorderWidth:2, pointRadius:4, borderWidth:3, tension:.35, fill:true,
        showLabels:true, valueFormatter:function(v){return '¥'+formatMoneyPlain(v);}
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false},
      layout:{padding:{top:24,right:18,left:8}},
      plugins:{legend:{display:false},tooltip:{callbacks:{label:function(ctx){return '营收: ¥'+Number(ctx.parsed.y).toLocaleString('zh-CN');}}}},
      scales:{
        x:{grid:{display:false},ticks:{color:'#7b8fb5'}},
        y:{beginAtZero:true,grace:'20%',grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',callback:v=>'¥'+formatMoneyPlain(v)}}
      }
    }
  });

  charts.orders = new Chart(document.getElementById('chOrders').getContext('2d'), {
    type:'bar',
    data:{
      labels,
      datasets:[{
        label:'单数', data:d.orders_by_month,
        backgroundColor:'rgba(124,99,255,.72)', borderRadius:8,
        borderColor:'rgba(160,140,255,.95)', borderWidth:1,
        showLabels:true, valueFormatter:function(v){return v+'单';}
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false},
      layout:{padding:{top:24,right:18,left:8}},
      plugins:{legend:{display:false},tooltip:{callbacks:{label:function(ctx){return '单数: '+ctx.parsed.y+' 单';}}}},
      scales:{
        x:{grid:{display:false},ticks:{color:'#7b8fb5'}},
        y:{beginAtZero:true,grace:'20%',grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',precision:0}}
      }
    }
  });

  charts.avg = new Chart(document.getElementById('chAvg').getContext('2d'), {
    type:'line',
    data:{
      labels,
      datasets:[{
        label:'单均价 (¥)', data:d.avg_by_month,
        borderColor:'#f59e0b', backgroundColor:'rgba(245,158,11,.12)', pointBackgroundColor:'#f59e0b',
        pointBorderColor:'#07102a', pointBorderWidth:2, pointRadius:4, borderWidth:3, tension:.35, fill:true,
        showLabels:true, valueFormatter:function(v){return '¥'+formatMoneyPlain(v);}
      }]
    },
    options:{
      responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false},
      layout:{padding:{top:24,right:18,left:8}},
      plugins:{legend:{display:false},tooltip:{callbacks:{label:function(ctx){return '单均价: ¥'+formatMoneyPlain(ctx.parsed.y);}}}},
      scales:{
        x:{grid:{display:false},ticks:{color:'#7b8fb5'}},
        y:{beginAtZero:true,grace:'20%',grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',callback:v=>'¥'+formatMoneyPlain(v)}}
      }
    }
  });

  const rangeData = RANGE_KEYS.map((k,i)=>({label:RANGE_NAMES[i],data:d.months.map(m=>d.ranges[m][k]),
    backgroundColor:RANGE_COLORS[i],borderColor:'rgba(5,12,34,.6)',borderWidth:1}));
  charts.range = new Chart(document.getElementById('chRange').getContext('2d'), {
    type:'bar',
    data:{labels,datasets:rangeData},
    options:{responsive:true,maintainAspectRatio:false,layout:{padding:{top:22}},
      plugins:{legend:{position:'top',labels:{boxWidth:10,color:'#7b8fb5',font:{size:9}}},stackTotals:{enabled:true}},
      scales:{x:{stacked:true,grid:{display:false},ticks:{color:'#7b8fb5'}},
              y:{stacked:true,grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5'}}}}
  });

  const activeDays = [];
  const inactiveDays = [];
  d.months.forEach(m=>{
    const mn = parseInt(m);
    const totalDays = new Date(d.year, mn, 0).getDate();
    const active = Object.keys(d.daily[m] || {}).length;
    activeDays.push(active);
    inactiveDays.push(Math.max(0, totalDays - active));
  });
  charts.dailyDays = new Chart(document.getElementById('chDailyDays').getContext('2d'), {
    type:'bar',
    data:{
      labels,
      datasets:[
        {label:'活跃天数', data:activeDays, stack:'days', backgroundColor:'rgba(0,212,255,.72)',
         borderColor:'#00d4ff', borderWidth:1, borderRadius:5, showLabels:true, labelInside:true,
         hideZeroLabels:true, valueFormatter:function(v){return v+'天';}},
        {label:'未活跃天数', data:inactiveDays, stack:'days', backgroundColor:'rgba(244,63,94,.55)',
         borderColor:'#f43f5e', borderWidth:1, borderRadius:5, showLabels:true, labelInside:true,
         hideZeroLabels:true, valueFormatter:function(v){return v+'天';}}
      ]
    },
    options:{
      responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false},
      layout:{padding:{top:18}},
      plugins:{legend:{position:'top',align:'end',labels:{boxWidth:10,color:'#9db8e8',usePointStyle:true,padding:14}},
        tooltip:{callbacks:{label:function(ctx){return ctx.dataset.label+': '+ctx.parsed.y+' 天';}}}},
      scales:{x:{stacked:true,grid:{display:false},ticks:{color:'#7b8fb5'}},
        y:{stacked:true,beginAtZero:true,grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',precision:0}}}
    }
  });

  const donutCounts = RANGE_KEYS.map(k=>d.months.reduce((s,m)=>s+d.ranges[m][k],0));
  charts.donut = new Chart(document.getElementById('chDonut').getContext('2d'), {
    type:'doughnut',
    data:{labels:RANGE_NAMES.map((n,i)=>n+' · '+donutCounts[i]+'单'),datasets:[{data:donutCounts,backgroundColor:RANGE_COLORS,
      borderColor:'rgba(5,12,34,.8)',borderWidth:2}]},
    options:{responsive:true,maintainAspectRatio:false,cutout:'62%',
      layout:{padding:{top:24,right:64,bottom:50,left:64}},
      plugins:{legend:{position:'bottom',labels:{boxWidth:10,color:'#7b8fb5',font:{size:9}}}}}
  });

  const top = d.top_prices;
  charts.top = new Chart(document.getElementById('chTop').getContext('2d'), {
    type:'bar',
    data:{labels:top.map(x=>'¥'+x.amount),datasets:[{label:'单数',data:top.map(x=>x.count),
      backgroundColor:top.map((x,i)=>RANGE_COLORS[i%RANGE_COLORS.length]),borderRadius:6,
      showLabels:true,valueFormatter:function(v){return v+'单';}}]},
    options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,layout:{padding:{right:34}},
      plugins:{legend:{display:false}},scales:{x:{grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5'}},
      y:{grid:{display:false},ticks:{color:'#7b8fb5',font:{size:9}}}}}
  });

  renderDailyChart(d, d.months[0]);
  renderPriceDepthTable(d);
  renderTable(d);
  renderYearSummary(d);
  renderSummarySignals(d);
}

function renderMonthTabs(d, activeMonth){
  const box = document.getElementById('monthTabs');
  box.innerHTML = '';
  d.months.forEach(m=>{
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'month-tab' + (m === activeMonth ? ' active' : '');
    btn.textContent = m;
    btn.onclick = function(){
      box.querySelectorAll('.month-tab').forEach(b=>b.classList.remove('active'));
      btn.classList.add('active');
      renderDailyChart(d, m);
    };
    box.appendChild(btn);
  });
}

function renderDailyChart(d, month){
  const daily = d.daily[month] || {};
  const mn = parseInt(month);
  const totalDays = new Date(d.year, mn, 0).getDate();
  const days = [];
  for(let day=1; day<=totalDays; day++) days.push(day);
  const orders = days.map(day=>(daily[day] && daily[day].orders) || 0);
  const revs = days.map(day=>(daily[day] && daily[day].revenue) || 0);
  const fmtDays = days.map(day=>mn+'/'+day);
  if(charts.daily) charts.daily.destroy();
  charts.daily = new Chart(document.getElementById('chDaily').getContext('2d'), {
    type:'bar',
    data:{
      labels:fmtDays,
      datasets:[
        {type:'line',label:'营收 (¥)',data:revs,yAxisID:'y',borderColor:'#00d4ff',
         tension:.35,borderWidth:3,pointRadius:3,pointBackgroundColor:'#00d4ff',fill:false,showLabels:true,
         valueFormatter:function(v){return '¥'+formatMoneyPlain(v);}},
        {type:'bar',label:'单数',data:orders,yAxisID:'y1',backgroundColor:'rgba(30,190,140,.6)',
         borderRadius:5,borderColor:'rgba(30,190,140,.9)',borderWidth:1,showLabels:true,
         valueFormatter:function(v){return v+'单';}}
      ]
    },
    options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},
      layout:{padding:{top:24,right:16}},
      plugins:{legend:{position:'top',align:'end',labels:{boxWidth:10,color:'#9db8e8',usePointStyle:true,padding:14}}},
      scales:{x:{grid:{display:false},ticks:{color:'#7b8fb5',font:{size:9},maxRotation:90,minRotation:0,autoSkip:false}},
        y:{position:'left',grace:'25%',grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',callback:v=>'¥'+v}},
        y1:{position:'right',grace:'25%',grid:{display:false},ticks:{color:'#7b8fb5'}}}}
  });
  renderMonthlyPriceDist(d, month);
}

function renderMonthlyPriceDist(d, month){
  const el = document.getElementById('priceDistMonth');
  if(el) el.textContent = month;
  const dist = (d.month_dist && d.month_dist[month]) || [];
  const labels = dist.map(x=>'¥'+x.amount);
  const values = dist.map(x=>x.count);
  if(charts.priceDist) charts.priceDist.destroy();
  charts.priceDist = new Chart(document.getElementById('chDailyPriceDist').getContext('2d'), {
    type:'bar',
    data:{labels,datasets:[{
      label:'单数', data:values,
      backgroundColor:dist.map(x=>priceRangeColor(x.amount)),
      borderColor:'rgba(255,255,255,.18)', borderWidth:1, borderRadius:6,
      showLabels:true, valueFormatter:function(v){return v+'单';}
    }]},
    options:{
      responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false},
      layout:{padding:{top:24,right:18,left:8}},
      plugins:{legend:{display:false},tooltip:{callbacks:{label:function(ctx){return '单数: '+ctx.parsed.y+' 单';}}}},
      scales:{
        x:{grid:{display:false},ticks:{color:'#7b8fb5',font:{size:9},maxRotation:45,autoSkip:false}},
        y:{beginAtZero:true,grace:'20%',grid:{color:'rgba(80,130,190,.10)'},ticks:{color:'#7b8fb5',precision:0}}
      }
    }
  });
}

function renderPriceDepthTable(d){
  const wrap = document.getElementById('priceDepthWrap');
  let h = '<table class="data"><thead><tr><th>月份</th>';
  RANGE_NAMES.forEach(name=>{ h += '<th>'+name+'</th>'; });
  h += '<th>1500+</th><th>总数</th></tr></thead><tbody>';
  d.months.forEach(m=>{
    const r = d.ranges[m] || {};
    h += '<tr><td>'+m+'</td>';
    RANGE_KEYS.forEach(k=>{ h += '<td>'+(r[k]||0)+'</td>'; });
    const high = (r['1500_1999']||0) + (r['2000_plus']||0);
    h += '<td class="num-high">'+high+'</td><td class="num-total">'+d.stats[m].n+'</td></tr>';
  });
  h += '</tbody></table>';
  wrap.innerHTML = h;
}

function renderTable(d){
  const wrap = document.getElementById('tableWrap');
  let h = '<table class="data"><thead><tr><th>月份</th><th>营收</th><th>单数</th><th>均价</th>' +
          '<th>中位数</th><th>最低</th><th>最高</th><th>标准差</th><th>众数</th><th>众数次数</th></tr></thead><tbody>';
  d.months.forEach(m=>{
    const s = d.stats[m];
    h += '<tr><td>'+m+'</td><td>¥'+Number(s.sum).toLocaleString('zh-CN')+'</td><td>'+s.n+'</td>' +
         '<td>¥'+Number(s.avg).toLocaleString('zh-CN')+'</td><td>¥'+s.median+'</td><td>¥'+s.min+'</td>' +
         '<td>¥'+s.max+'</td><td>'+s.stdev+'</td><td>¥'+s.mode+'</td><td>'+s.mode_count+'</td></tr>';
  });
  h += '</tbody></table>';
  wrap.innerHTML = h;
}

function renderYearSummary(d){
  const box = document.getElementById('yearSummary');
  if(!box) return;
  const months = d.months || [];
  const overall = d.overall || {};
  const total = Number(overall.sum) || 0;
  const orders = Number(overall.n) || 0;
  const monthCount = months.length;
  if(!monthCount){ box.innerHTML = ''; return; }

  const money = v => '¥' + Math.round(Number(v) || 0).toLocaleString('zh-CN');
  const num = (v, digits = 1) => Number(v || 0).toLocaleString('zh-CN', {maximumFractionDigits: digits});
  const pct = (part, base) => base ? (part / base * 100).toFixed(1).replace('.0', '') + '%' : '0%';
  const revs = d.rev_by_month || [];
  const orderSeries = d.orders_by_month || [];
  const rangeTotals = RANGE_KEYS.map(k => months.reduce((sum, m) => sum + Number((d.ranges[m] || {})[k] || 0), 0));
  const maxRev = Math.max(...revs);
  const minRev = Math.min(...revs);
  const maxRevIdx = revs.indexOf(maxRev);
  const minRevIdx = revs.indexOf(minRev);

  const overview =
    `<strong>${d.year}年</strong>已纳入<strong>${monthCount}个自然月</strong>，累计营收<strong>${money(total)}</strong>，` +
    `共<strong>${orders.toLocaleString('zh-CN')}单</strong>，单均价<strong>¥${num(overall.avg)}</strong>，` +
    `价格中位数<strong>¥${num(overall.median)}</strong>。月均营收约<strong>${money(total / monthCount)}</strong>，` +
    `月均<strong>${num(orders / monthCount)}单</strong>。`;

  let trend;
  if(monthCount === 1){
    trend = `当前仅纳入<strong>${months[0]}</strong>数据，营收<strong>${money(total)}</strong>、<strong>${orders}单</strong>、` +
      `单均价<strong>¥${num(overall.avg)}</strong>；后续月份数据补充后会自动生成趋势对比。`;
  }else{
    const topMonths = revs.map((v, i) => ({v, i})).sort((a, b) => b.v - a.v).slice(0, 2);
    const topTwoShare = topMonths.reduce((sum, x) => sum + x.v, 0);
    let halfText = '';
    if(monthCount === 12){
      const h1 = revs.slice(0, 6).reduce((sum, v) => sum + v, 0);
      const h2 = revs.slice(6).reduce((sum, v) => sum + v, 0);
      const growth = h1 ? (h2 - h1) / h1 * 100 : 0;
      halfText = `上半年累计<strong>${money(h1)}</strong>，下半年累计<strong>${money(h2)}</strong>，` +
        `下半年较上半年${growth >= 0 ? '增长' : '下降'}<strong>${Math.abs(growth).toFixed(1)}%</strong>。`;
    }
    trend =
      `月度营收峰值为<strong>${months[maxRevIdx]}</strong>（${money(maxRev)}，${orderSeries[maxRevIdx]}单），` +
      `谷值为<strong>${months[minRevIdx]}</strong>（${money(minRev)}，${orderSeries[minRevIdx]}单），` +
      `峰谷差<strong>${money(maxRev - minRev)}</strong>。${halfText}` +
      `营收最高的两个月合计贡献<strong>${pct(topTwoShare, total)}</strong>。`;
  }

  const dominantIdx = rangeTotals.indexOf(Math.max(...rangeTotals));
  const highCount = rangeTotals[4] + rangeTotals[5];
  const topPriceText = (d.top_prices || []).slice(0, 3).map(x => `¥${x.amount}（${x.count}单）`).join('、');
  const price =
    `订单最集中的价格区间为<strong>${RANGE_NAMES[dominantIdx]}</strong>，共<strong>${rangeTotals[dominantIdx]}单</strong>，` +
    `占比<strong>${pct(rangeTotals[dominantIdx], orders)}</strong>；1500元及以上订单<strong>${highCount}单</strong>，` +
    `占比<strong>${pct(highCount, orders)}</strong>，其中2000元及以上<strong>${rangeTotals[5]}单</strong>。` +
    (topPriceText ? `出现最多的单一价位为<strong>${topPriceText}</strong>。` : '');

  const activeDays = months.reduce((sum, m) => sum + Object.keys(d.daily[m] || {}).length, 0);
  const calendarDays = months.reduce((sum, m) => sum + new Date(d.year, parseInt(m, 10), 0).getDate(), 0);
  const perActiveOrders = activeDays ? orders / activeDays : 0;
  const perActiveRevenue = activeDays ? total / activeDays : 0;
  const orderPeakIdx = orderSeries.indexOf(Math.max(...orderSeries));
  const orderLowIdx = orderSeries.indexOf(Math.min(...orderSeries));
  const orderText = monthCount > 1
    ? `订单量峰值出现在<strong>${months[orderPeakIdx]}</strong>（${orderSeries[orderPeakIdx]}单），最低为<strong>${months[orderLowIdx]}</strong>（${orderSeries[orderLowIdx]}单）。`
    : '';
  const activity =
    `已纳入的自然日共<strong>${calendarDays}天</strong>，其中<strong>${activeDays}天</strong>产生有效订单，` +
    `活跃率<strong>${pct(activeDays, calendarDays)}</strong>；按活跃日计算，日均<strong>${num(perActiveOrders)}单</strong>、` +
    `日均营收<strong>${money(perActiveRevenue)}</strong>。${orderText}`;

  box.innerHTML =
    `<div class="summary-card"><h4>📊 年度概览</h4><p>${overview}</p></div>` +
    `<div class="summary-card sc-purple"><h4>📈 月度走势</h4><p>${trend}</p></div>` +
    `<div class="summary-card sc-gold"><h4>💰 价格结构</h4><p>${price}</p></div>` +
    `<div class="summary-card sc-green"><h4>📅 活跃节奏</h4><p>${activity}</p></div>`;
}

function renderSummarySignals(d){
  const box = document.getElementById('summarySignals');
  if(!box) return;
  const peak = d.best_month;
  const top = d.top_prices[0] || {amount:0,count:0};
  const monthCount = d.months.length;
  box.innerHTML =
    '<span class="summary-signal">🏆 峰值 <strong>'+peak.month+' · ¥'+Number(peak.sum).toLocaleString('zh-CN')+'</strong></span>' +
    '<span class="summary-signal">🔥 热门 <strong>¥'+top.amount+' · '+top.count+'单</strong></span>' +
    '<span class="summary-signal">📈 <strong>'+monthCount+'个月 · 均价 ¥'+Number(d.overall.avg).toLocaleString('zh-CN')+'</strong></span>';
}

/* 初始化入口 */
YCARD_COUNT = Math.max(1, YEARS.length);
buildEntrance();
ORB_CORE.addEventListener('click', toggleScatter);
ORB_CORE.addEventListener('keydown', function(ev){
  if(ev.key === 'Enter' || ev.key === ' '){ ev.preventDefault(); toggleScatter(); }
});
</script>
</body>
</html>
"""

def main():
    data = build_data()
    data_json = json.dumps(data, ensure_ascii=False)
    html = HTML.replace('__DATA_JSON__', data_json)
    out = OUT_DIR / 'index.html'
    out.write_text(html, encoding='utf-8')
    print(f'✓ 已生成 {out}')
    for year, d in sorted(data.items(), key=lambda kv: int(kv[0])):
        months = d['months']
        print(f"  {year}年 1月-{months[-1].replace('月','')}月 ({months[-1]}) 营收={d['overall']['sum']} 单数={d['overall']['n']}")

if __name__ == '__main__':
    main()

import json
import os
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "Ecommerce_Sales_Analysis_Dataset.xlsx")
OUT_HTML = os.path.join(BASE_DIR, "Ecommerce_Sales_Dashboard.html")

CITY_COORDS = {
    "Mumbai": (19.0760, 72.8777),
    "Ahmedabad": (23.0225, 72.5714),
    "Delhi": (28.6139, 77.2090),
    "Pune": (18.5204, 73.8567),
    "Chennai": (13.0827, 80.2707),
    "Hyderabad": (17.3850, 78.4867),
    "Jaipur": (26.9124, 75.7873),
    "Bengaluru": (12.9716, 77.5946),
    "Lucknow": (26.8467, 80.9462),
    "Kolkata": (22.5726, 88.3639),
}

STATE_COORDS = {
    "Maharashtra": (19.7515, 75.7139),
    "Gujarat": (22.2587, 71.1924),
    "Delhi": (28.7041, 77.1025),
    "Tamil Nadu": (11.1271, 78.6569),
    "Telangana": (18.1124, 79.0193),
    "Rajasthan": (27.0238, 74.2179),
    "Karnataka": (15.3173, 75.7139),
    "Uttar Pradesh": (26.8467, 80.9462),
    "West Bengal": (22.9868, 87.8550),
}

# Simplified India boundary polygon in (lat, lon)
INDIA_POLY = [
    (35.5, 74.0), (35.8, 76.5), (34.5, 78.5), (32.5, 79.0), (31.0, 79.2),
    (30.0, 80.5), (28.8, 81.0), (27.5, 83.5), (26.8, 88.0), (28.0, 88.8),
    (27.2, 91.5), (28.5, 94.5), (29.0, 96.5), (27.0, 96.8), (25.2, 94.8),
    (23.8, 93.3), (22.0, 92.8), (23.7, 91.2), (24.5, 89.8), (22.0, 89.0),
    (21.6, 87.5), (20.2, 86.5), (19.0, 84.8), (17.5, 83.0), (15.8, 80.8),
    (13.1, 80.3), (10.5, 79.8), (9.2, 79.0), (8.1, 77.5), (9.0, 76.5),
    (11.5, 75.6), (14.5, 74.3), (16.5, 73.3), (19.0, 72.8), (20.8, 72.6),
    (21.5, 71.5), (20.8, 70.2), (22.3, 69.0), (23.7, 68.4), (24.5, 70.8),
    (26.8, 70.0), (28.5, 71.5), (30.5, 73.8), (32.5, 74.5), (34.2, 73.8),
    (35.5, 74.0),
]


def load_records():
    xl = pd.ExcelFile(EXCEL_PATH)
    orders = xl.parse("Orders")
    items = xl.parse("Order_Items")
    customers = xl.parse("Customers")
    products = xl.parse("Products")

    df = (
        items.merge(orders, on="Order_ID", how="left")
        .merge(products[["Product_ID", "Product_Name", "Category"]], on="Product_ID", how="left")
        .merge(customers[["Customer_ID", "Customer_Name", "Customer_Segment"]], on="Customer_ID", how="left")
    )

    df["Order_Date"] = pd.to_datetime(df["Order_Date"])
    df["Qtr"] = "Qtr " + df["Order_Date"].dt.quarter.astype(str)
    df["MonthNum"] = df["Order_Date"].dt.month

    orders["Order_Date"] = pd.to_datetime(orders["Order_Date"])
    orders["Qtr"] = "Qtr " + orders["Order_Date"].dt.quarter.astype(str)
    orders["MonthNum"] = orders["Order_Date"].dt.month

    # Compact aggregated cube so HTML stays fast & lightweight (~250KB)
    cube = (
        df.groupby(
            [
                "Qtr",
                "MonthNum",
                "Shipping_State",
                "Shipping_City",
                "Payment_Method",
                "Sales_Channel",
                "Order_Status",
                "Category",
                "Product_Name",
                "Customer_Name",
            ],
            as_index=False,
        )
        .agg(
            net=("Net_Sales_INR", "sum"),
            gross=("Gross_Sales_INR", "sum"),
            profit=("Profit_INR", "sum"),
            qty=("Quantity", "sum"),
            orders=("Order_ID", "nunique"),
        )
    )
    # Round floats for smaller payload
    cube["net"] = cube["net"].round(2)
    cube["gross"] = cube["gross"].round(2)
    cube["profit"] = cube["profit"].round(2)

    # Order-level summary for exact distinct order counts across any slice
    order_cube = (
        orders.groupby(
            ["Qtr", "MonthNum", "Shipping_State", "Shipping_City", "Payment_Method", "Sales_Channel", "Order_Status"],
            as_index=False,
        )
        .agg(orders=("Order_ID", "count"))
    )

    return cube.to_dict(orient="records"), order_cube.to_dict(orient="records")


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>E-Commerce Sales Analysis Dashboard</title>
<style>
  :root {
    --bg1: #1D1836;
    --card1: #2B2347;
    --border1: #8E446E;
    --bg2: #0B1324;
    --card2: #131E33;
    --border2: #253656;
    --text: #F8FAFC;
    --muted: #CBD5E1;
    --sub: #94A3B8;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    background: var(--bg1);
    color: var(--text);
    min-height: 100vh;
    transition: background 0.25s ease;
  }
  body.theme-navy { background: var(--bg2); }

  /* Top Switcher Bar */
  .topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 10px 24px;
    background: rgba(10, 10, 24, 0.72);
    border-bottom: 1px solid rgba(255,255,255,0.08);
    backdrop-filter: blur(8px);
    position: sticky;
    top: 0;
    z-index: 50;
  }
  .tabs { display: flex; gap: 10px; }
  .tab-btn {
    border: 1px solid rgba(255,255,255,0.16);
    background: rgba(255,255,255,0.05);
    color: #CBD5E1;
    padding: 8px 16px;
    border-radius: 10px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.2s;
  }
  .tab-btn.active {
    background: linear-gradient(135deg, #0F8BFF, #6366F1);
    border-color: transparent;
    color: #fff;
    box-shadow: 0 4px 14px rgba(15,139,255,0.35);
  }
  .reset-btn {
    border: 1px solid rgba(255,255,255,0.2);
    background: transparent;
    color: #E2E8F0;
    padding: 6px 14px;
    border-radius: 8px;
    font-size: 12px;
    cursor: pointer;
  }
  .reset-btn:hover { background: rgba(255,255,255,0.1); }
  .active-filter-pill {
    font-size: 12px;
    color: #93C5FD;
    margin-right: 12px;
  }

  .page { display: none; padding: 18px 22px 26px; max-width: 1600px; margin: 0 auto; }
  .page.active { display: block; }

  /* PAGE 1 GRID (Exact Image 1 Layout) */
  .p1-grid {
    display: grid;
    grid-template-columns: 1.5fr 1.5fr 1.15fr 1.75fr;
    grid-template-rows: 104px 132px 270px 300px;
    gap: 14px;
  }
  .card1 {
    background: var(--card1);
    border: 1.5px solid var(--border1);
    border-radius: 16px;
    padding: 14px 16px;
    display: flex;
    flex-direction: column;
    position: relative;
    overflow: hidden;
  }
  .card1-title {
    font-size: 14px;
    font-weight: 600;
    text-align: center;
    color: #F8FAFC;
    margin-bottom: 8px;
    letter-spacing: 0.2px;
  }

  .p1-hero { grid-column: 1 / 2; grid-row: 1 / 2; justify-content: center; align-items: center; }
  .p1-hero h1 { font-size: 22px; font-weight: 800; text-align: center; line-height: 1.22; letter-spacing: 0.8px; }

  .p1-qtr { grid-column: 2 / 3; grid-row: 1 / 2; }
  .qtr-tiles {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 6px;
    flex: 1;
    align-items: center;
  }
  .qtr-tile {
    background: #5B566E;
    border: 1px solid rgba(255,255,255,0.15);
    color: #F8FAFC;
    border-radius: 6px;
    padding: 10px 4px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    text-align: center;
    transition: all 0.15s;
  }
  .qtr-tile:hover { background: #6E6885; }
  .qtr-tile.active { background: #0F8BFF; border-color: #60A5FA; color: #fff; box-shadow: 0 0 12px rgba(15,139,255,0.5); }

  .p1-state { grid-column: 3 / 4; grid-row: 1 / 2; justify-content: space-between; }
  .state-select {
    width: 100%;
    background: #3A325C;
    color: #F8FAFC;
    border: 1px solid #8E446E;
    border-radius: 8px;
    padding: 9px 12px;
    font-size: 13px;
    outline: none;
    cursor: pointer;
  }

  .p1-map { grid-column: 4 / 5; grid-row: 1 / 4; }

  .p1-kpis {
    grid-column: 1 / 3;
    grid-row: 2 / 3;
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 14px;
  }
  .kpi-card1 {
    background: var(--card1);
    border: 1.5px solid var(--border1);
    border-radius: 16px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    padding: 10px;
  }
  .kpi-val1 { font-size: 36px; font-weight: 800; color: #FFFFFF; line-height: 1.1; }
  .kpi-lbl1 { font-size: 13px; color: #CBD5E1; margin-top: 6px; }

  .p1-prod { grid-column: 3 / 4; grid-row: 2 / 4; }
  .p1-state-bar { grid-column: 1 / 2; grid-row: 3 / 4; }
  .p1-pay-donut { grid-column: 2 / 3; grid-row: 3 / 4; }
  .p1-cust { grid-column: 1 / 2; grid-row: 4 / 5; }
  .p1-cat-donut { grid-column: 2 / 3; grid-row: 4 / 5; }
  .p1-month { grid-column: 3 / 5; grid-row: 4 / 5; }

  /* PAGE 2 GRID (Exact Image 2 Layout) */
  .p2-grid {
    display: grid;
    grid-template-columns: repeat(12, 1fr);
    gap: 14px;
  }
  .card2 {
    background: var(--card2);
    border: 1px solid var(--border2);
    border-radius: 14px;
    padding: 16px 18px;
    display: flex;
    flex-direction: column;
    position: relative;
  }
  .p2-header {
    grid-column: 1 / 13;
    display: flex;
    flex-direction: row;
    align-items: center;
    justify-content: space-between;
    padding: 14px 22px;
    background: linear-gradient(90deg, #131E33, #192844);
  }
  .p2-header h1 { font-size: 22px; font-weight: 700; color: #F8FAFC; }
  .channel-pills { display: flex; gap: 8px; align-items: center; }
  .ch-pill {
    padding: 6px 12px;
    border-radius: 8px;
    background: #1E293B;
    border: 1px solid #334155;
    color: #CBD5E1;
    font-size: 12px;
    cursor: pointer;
    font-weight: 600;
  }
  .ch-pill.active { background: #0F8BFF; border-color: #38BDF8; color: #fff; }
  .pbi-badge { font-size: 15px; font-weight: 700; color: #E2E8F0; margin-left: 14px; display: flex; align-items: center; gap: 6px; }

  .p2-kpi { grid-column: span 3; min-height: 112px; justify-content: center; }
  .p2-kpi-val { font-size: 30px; font-weight: 800; color: #FFFFFF; }
  .p2-kpi-sub { font-size: 12px; color: #4ADE80; margin-top: 6px; font-weight: 600; }
  .p2-kpi-sub span { color: #94A3B8; font-weight: 400; margin-left: 4px; }

  .p2-trend { grid-column: 1 / 7; height: 320px; }
  .p2-channel { grid-column: 7 / 13; height: 320px; }
  .p2-region { grid-column: 1 / 5; height: 320px; }
  .p2-top-prod { grid-column: 5 / 9; height: 320px; }
  .p2-status { grid-column: 9 / 13; height: 320px; }

  .card2-title { font-size: 15px; font-weight: 600; color: #F8FAFC; margin-bottom: 10px; }

  .chart-wrap { flex: 1; width: 100%; min-height: 0; position: relative; }
  svg.chart-svg { width: 100%; height: 100%; overflow: visible; }

  .top-prod-list { display: flex; flex-direction: column; gap: 10px; margin-top: 6px; overflow-y: auto; }
  .top-prod-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 9px 12px;
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.06);
    border-radius: 9px;
    font-size: 13px;
  }
  .top-prod-row .name { font-weight: 600; color: #F1F5F9; }
  .top-prod-row .cat { font-size: 11px; color: #94A3B8; margin-left: 6px; }
  .top-prod-row .val { font-weight: 700; color: #38BDF8; }

  .tooltip {
    position: fixed;
    pointer-events: none;
    background: rgba(15, 23, 42, 0.96);
    border: 1px solid #38BDF8;
    color: #F8FAFC;
    padding: 8px 12px;
    border-radius: 8px;
    font-size: 12px;
    box-shadow: 0 8px 24px rgba(0,0,0,0.45);
    display: none;
    z-index: 999;
    line-height: 1.5;
  }

  @media (max-width: 1150px) {
    .p1-grid { grid-template-columns: 1fr 1fr; grid-template-rows: auto; }
    .p1-hero, .p1-qtr, .p1-state, .p1-kpis, .p1-map, .p1-prod, .p1-state-bar, .p1-pay-donut, .p1-cust, .p1-cat-donut, .p1-month {
      grid-column: span 2; grid-row: auto; min-height: 260px;
    }
    .p2-kpi { grid-column: span 6; }
    .p2-trend, .p2-channel, .p2-region, .p2-top-prod, .p2-status { grid-column: span 12; }
  }
</style>
</head>
<body>
  <div class="topbar">
    <div class="tabs">
      <button class="tab-btn active" onclick="switchTab(1)">Sales Overview (Purple Theme)</button>
      <button class="tab-btn" onclick="switchTab(2)">eCommerce Performance (Navy Theme)</button>
    </div>
    <div style="display:flex;align-items:center;">
      <span id="filterSummary" class="active-filter-pill">All Quarters • All States • All Channels</span>
      <button class="reset-btn" onclick="resetFilters()">Reset Filters</button>
    </div>
  </div>

  <!-- PAGE 1 -->
  <div id="page1" class="page active">
    <div class="p1-grid">
      <div class="card1 p1-hero">
        <h1>E-COMMERCE<br/>SALES DASHBOARD</h1>
      </div>

      <div class="card1 p1-qtr">
        <div class="card1-title">Quarter</div>
        <div class="qtr-tiles" id="qtrTiles">
          <div class="qtr-tile" data-q="Qtr 1" onclick="toggleQtr('Qtr 1')">Qtr 1</div>
          <div class="qtr-tile" data-q="Qtr 2" onclick="toggleQtr('Qtr 2')">Qtr 2</div>
          <div class="qtr-tile" data-q="Qtr 3" onclick="toggleQtr('Qtr 3')">Qtr 3</div>
          <div class="qtr-tile" data-q="Qtr 4" onclick="toggleQtr('Qtr 4')">Qtr 4</div>
        </div>
      </div>

      <div class="card1 p1-state">
        <div class="card1-title">State</div>
        <select id="stateSelect" class="state-select" onchange="setStateFilter(this.value)">
          <option value="ALL">All</option>
        </select>
      </div>

      <div class="card1 p1-map">
        <div class="card1-title">Orders by City</div>
        <div class="chart-wrap" id="p1Map"></div>
      </div>

      <div class="p1-kpis">
        <div class="kpi-card1"><div class="kpi-val1" id="k1Sales">-</div><div class="kpi-lbl1">Amount (INR)</div></div>
        <div class="kpi-card1"><div class="kpi-val1" id="k1Profit">-</div><div class="kpi-lbl1">Profit (INR)</div></div>
        <div class="kpi-card1"><div class="kpi-val1" id="k1Qty">-</div><div class="kpi-lbl1">Quantity</div></div>
        <div class="kpi-card1"><div class="kpi-val1" id="k1Aov">-</div><div class="kpi-lbl1">AOV (INR)</div></div>
      </div>

      <div class="card1 p1-prod">
        <div class="card1-title">Profit by Top Products</div>
        <div class="chart-wrap" id="p1ProdChart"></div>
      </div>

      <div class="card1 p1-state-bar">
        <div class="card1-title">Amount by State</div>
        <div class="chart-wrap" id="p1StateChart"></div>
      </div>

      <div class="card1 p1-pay-donut">
        <div class="card1-title">Quantity by Payment Mode</div>
        <div class="chart-wrap" id="p1PayChart"></div>
      </div>

      <div class="card1 p1-cust">
        <div class="card1-title">Amount by Customer Name</div>
        <div class="chart-wrap" id="p1CustChart"></div>
      </div>

      <div class="card1 p1-cat-donut">
        <div class="card1-title">Quantity by Category</div>
        <div class="chart-wrap" id="p1CatChart"></div>
      </div>

      <div class="card1 p1-month">
        <div class="card1-title">Profit by Month</div>
        <div class="chart-wrap" id="p1MonthChart"></div>
      </div>
    </div>
  </div>

  <!-- PAGE 2 -->
  <div id="page2" class="page">
    <div class="p2-grid">
      <div class="card2 p2-header">
        <h1>eCommerce Performance Dashboard</h1>
        <div style="display:flex;align-items:center;">
          <div class="channel-pills" id="channelPills">
            <button class="ch-pill active" onclick="setChannel('ALL')">All Channels</button>
            <button class="ch-pill" onclick="setChannel('Website')">Website</button>
            <button class="ch-pill" onclick="setChannel('Mobile App')">Mobile App</button>
            <button class="ch-pill" onclick="setChannel('Marketplace')">Marketplace</button>
          </div>
          <div class="pbi-badge">📊 Power BI</div>
        </div>
      </div>

      <div class="card2 p2-kpi">
        <div class="p2-kpi-val" id="k2Rev">-</div>
        <div class="p2-kpi-sub" id="k2RevSub">-</div>
      </div>
      <div class="card2 p2-kpi">
        <div class="p2-kpi-val" id="k2Orders">-</div>
        <div class="p2-kpi-sub" id="k2OrdersSub">-</div>
      </div>
      <div class="card2 p2-kpi">
        <div class="p2-kpi-val" id="k2Margin">-</div>
        <div class="p2-kpi-sub" id="k2MarginSub">-</div>
      </div>
      <div class="card2 p2-kpi">
        <div class="p2-kpi-val" id="k2Aov">-</div>
        <div class="p2-kpi-sub" id="k2AovSub">-</div>
      </div>

      <div class="card2 p2-trend">
        <div class="card2-title">Revenue & Orders Trend</div>
        <div class="chart-wrap" id="p2TrendChart"></div>
      </div>

      <div class="card2 p2-channel">
        <div class="card2-title">Sales by Channel</div>
        <div class="chart-wrap" id="p2ChannelChart"></div>
      </div>

      <div class="card2 p2-region">
        <div class="card2-title">Sales by State</div>
        <div class="chart-wrap" id="p2MapChart"></div>
      </div>

      <div class="card2 p2-top-prod">
        <div class="card2-title">Top Products</div>
        <div class="top-prod-list" id="p2TopProducts"></div>
      </div>

      <div class="card2 p2-status">
        <div class="card2-title">Order Status Breakdown</div>
        <div class="chart-wrap" id="p2StatusChart"></div>
      </div>
    </div>
  </div>

  <div id="tooltip" class="tooltip"></div>

<script>
const CUBE = __CUBE_JSON__;
const ORDER_CUBE = __ORDER_CUBE_JSON__;
const CITY_COORDS = __CITY_COORDS_JSON__;
const STATE_COORDS = __STATE_COORDS_JSON__;
const INDIA_POLY = __INDIA_POLY_JSON__;

const PALETTE = ['#0F8BFF', '#E2B714', '#1CE83D', '#E04458', '#E87A35', '#7B42F6'];
const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const MONTHS_FULL = ['January','February','March','April','May','June','July','August','September','October','November','December'];

let state = { qtr: 'ALL', shipState: 'ALL', channel: 'ALL' };

// Populate state dropdown
const allStates = [...new Set(CUBE.map(r => r.Shipping_State))].sort();
const sel = document.getElementById('stateSelect');
allStates.forEach(s => {
  const o = document.createElement('option');
  o.value = s; o.textContent = s;
  sel.appendChild(o);
});

function switchTab(n) {
  document.querySelectorAll('.tab-btn').forEach((b, i) => b.classList.toggle('active', i === n - 1));
  document.getElementById('page1').classList.toggle('active', n === 1);
  document.getElementById('page2').classList.toggle('active', n === 2);
  document.body.classList.toggle('theme-navy', n === 2);
  render();
}

function toggleQtr(q) {
  state.qtr = (state.qtr === q) ? 'ALL' : q;
  document.querySelectorAll('.qtr-tile').forEach(el => el.classList.toggle('active', el.dataset.q === state.qtr));
  render();
}

function setStateFilter(val) {
  state.shipState = val;
  render();
}

function setChannel(ch) {
  state.channel = ch;
  document.querySelectorAll('.ch-pill').forEach(el => {
    el.classList.toggle('active', (ch === 'ALL' && el.textContent.includes('All')) || el.textContent === ch);
  });
  render();
}

function resetFilters() {
  state = { qtr: 'ALL', shipState: 'ALL', channel: 'ALL' };
  document.getElementById('stateSelect').value = 'ALL';
  document.querySelectorAll('.qtr-tile').forEach(el => el.classList.remove('active'));
  setChannel('ALL');
}

function fmtShort(n, prefix='') {
  if (Math.abs(n) >= 1e6) return prefix + (n / 1e6).toFixed(2) + 'M';
  if (Math.abs(n) >= 1e3) return prefix + (n / 1e3).toFixed(1) + 'K';
  return prefix + Math.round(n).toLocaleString('en-IN');
}

function fmtINR(n) {
  return '₹' + Math.round(n).toLocaleString('en-IN');
}

const tip = document.getElementById('tooltip');
function showTip(e, html) {
  tip.innerHTML = html;
  tip.style.display = 'block';
  tip.style.left = (e.clientX + 14) + 'px';
  tip.style.top = (e.clientY - 12) + 'px';
}
function hideTip() { tip.style.display = 'none'; }

function groupSum(rows, key, valKey) {
  const m = new Map();
  for (const r of rows) {
    m.set(r[key], (m.get(r[key]) || 0) + r[valKey]);
  }
  return [...m.entries()].map(([k, v]) => ({ k, v }));
}

function projectIndia(lat, lon, w, h, pad=18) {
  const minLon = 68.0, maxLon = 97.5, minLat = 7.0, maxLat = 36.5;
  const x = pad + ((lon - minLon) / (maxLon - minLon)) * (w - 2 * pad);
  const y = pad + ((maxLat - lat) / (maxLat - minLat)) * (h - 2 * pad);
  return [x, y];
}

function renderIndiaMap(containerId, pointData, coordsMap, labelTitle) {
  const el = document.getElementById(containerId);
  const w = el.clientWidth || 380, h = el.clientHeight || 340;
  const polyPts = INDIA_POLY.map(([lat, lon]) => projectIndia(lat, lon, w, h).join(',')).join(' ');
  const maxVal = Math.max(...pointData.map(d => d.v), 1);

  let circles = '';
  for (const d of pointData) {
    const coord = coordsMap[d.k];
    if (!coord) continue;
    const [cx, cy] = projectIndia(coord[0], coord[1], w, h);
    const r = 6 + (d.v / maxVal) * 14;
    circles += `
      <circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${(r*1.45).toFixed(1)}" fill="#0F8BFF" opacity="0.22" />
      <circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${r.toFixed(1)}" fill="#0F8BFF" stroke="#93C5FD" stroke-width="1.2" opacity="0.92"
        onmousemove="showTip(event, '<b>${d.k}</b><br/>${labelTitle}: ${d.label || fmtShort(d.v)}')"
        onmouseleave="hideTip()" style="cursor:pointer" />
      <text x="${cx.toFixed(1)}" y="${(cy - r - 4).toFixed(1)}" text-anchor="middle" fill="#CBD5E1" font-size="10">${d.k}</text>
    `;
  }

  el.innerHTML = `<svg class="chart-svg" viewBox="0 0 ${w} ${h}">
    <rect x="0" y="0" width="${w}" height="${h}" rx="10" fill="#0B0F1A" />
    <polygon points="${polyPts}" fill="#171E2E" stroke="#475569" stroke-width="1.5" />
    ${circles}
  </svg>`;
}

function renderHBar(containerId, items, prefix='₹') {
  const el = document.getElementById(containerId);
  const w = el.clientWidth || 400, h = el.clientHeight || 220;
  const padL = 108, padR = 54, padT = 10, padB = 10;
  const maxV = Math.max(...items.map(d => d.v), 1);
  const rowH = (h - padT - padB) / Math.max(items.length, 1);
  const barH = Math.min(28, rowH * 0.62);

  let svg = '';
  items.forEach((d, i) => {
    const bw = ((d.v / maxV) * (w - padL - padR));
    const y = padT + i * rowH + (rowH - barH) / 2;
    const col = PALETTE[i % PALETTE.length];
    svg += `
      <text x="${padL - 8}" y="${y + barH/2 + 4}" text-anchor="end" fill="#E2E8F0" font-size="11.5">${d.k}</text>
      <rect x="${padL}" y="${y}" width="${bw.toFixed(1)}" height="${barH.toFixed(1)}" rx="4" fill="${col}"
        onmousemove="showTip(event, '<b>${d.k}</b><br/>${fmtINR(d.v)}')" onmouseleave="hideTip()" style="cursor:pointer" />
      <text x="${padL + bw + 6}" y="${y + barH/2 + 4}" fill="#FFFFFF" font-size="11.5" font-weight="600">${fmtShort(d.v, prefix)}</text>
    `;
  });
  el.innerHTML = `<svg class="chart-svg" viewBox="0 0 ${w} ${h}">${svg}</svg>`;
}

function renderVCol(containerId, items, prefix='', uniformColor=null, angled=false) {
  const el = document.getElementById(containerId);
  const w = el.clientWidth || 400, h = el.clientHeight || 240;
  const padL = 16, padR = 16, padT = 24, padB = angled ? 48 : 34;
  const maxV = Math.max(...items.map(d => d.v), 1);
  const step = (w - padL - padR) / Math.max(items.length, 1);
  const bw = Math.min(46, step * 0.62);

  let svg = '';
  items.forEach((d, i) => {
    const bh = ((d.v / maxV) * (h - padT - padB));
    const x = padL + i * step + (step - bw) / 2;
    const y = h - padB - bh;
    const col = uniformColor || PALETTE[i % PALETTE.length];
    const lbl = d.k.length > 13 ? d.k.slice(0, 12) + '…' : d.k;
    svg += `
      <rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="4" fill="${col}"
        onmousemove="showTip(event, '<b>${d.k}</b><br/>${prefix ? fmtINR(d.v) : d.v.toLocaleString('en-IN')}')" onmouseleave="hideTip()" style="cursor:pointer" />
      <text x="${(x + bw/2).toFixed(1)}" y="${(y - 6).toFixed(1)}" text-anchor="middle" fill="#FFFFFF" font-size="10.5" font-weight="600">${fmtShort(d.v, prefix)}</text>
      <text x="${(x + bw/2).toFixed(1)}" y="${h - padB + 15}" text-anchor="${angled ? 'end' : 'middle'}"
        transform="${angled ? `rotate(-28 ${(x + bw/2).toFixed(1)} ${h - padB + 15})` : ''}"
        fill="#CBD5E1" font-size="10.5">${lbl}</text>
    `;
  });
  el.innerHTML = `<svg class="chart-svg" viewBox="0 0 ${w} ${h}">${svg}</svg>`;
}

function renderDonut(containerId, items, isPie=false) {
  const el = document.getElementById(containerId);
  const w = el.clientWidth || 380, h = el.clientHeight || 220;
  const total = items.reduce((a, b) => a + b.v, 0) || 1;
  const cx = isPie ? w * 0.34 : w * 0.38;
  const cy = h * 0.5;
  const R = Math.min(cx - 18, cy - 16);
  const r = isPie ? 0 : R * 0.54;

  let ang = -Math.PI / 2;
  let paths = '', legend = '';
  items.forEach((d, i) => {
    const frac = d.v / total;
    const a1 = ang;
    const a2 = ang + frac * Math.PI * 2;
    ang = a2;
    const large = frac > 0.5 ? 1 : 0;
    const x1 = cx + R * Math.cos(a1), y1 = cy + R * Math.sin(a1);
    const x2 = cx + R * Math.cos(a2), y2 = cy + R * Math.sin(a2);
    const x3 = cx + r * Math.cos(a2), y3 = cy + r * Math.sin(a2);
    const x4 = cx + r * Math.cos(a1), y4 = cy + r * Math.sin(a1);
    const col = PALETTE[i % PALETTE.length];
    const pathD = isPie
      ? `M ${cx} ${cy} L ${x1} ${y1} A ${R} ${R} 0 ${large} 1 ${x2} ${y2} Z`
      : `M ${x1} ${y1} A ${R} ${R} 0 ${large} 1 ${x2} ${y2} L ${x3} ${y3} A ${r} ${r} 0 ${large} 0 ${x4} ${y4} Z`;

    const mid = (a1 + a2) / 2;
    const tx = cx + (isPie ? R * 0.62 : (R + r) / 2) * Math.cos(mid);
    const ty = cy + (isPie ? R * 0.62 : (R + r) / 2) * Math.sin(mid);
    const pct = Math.round(frac * 100);

    paths += `<path d="${pathD}" fill="${col}" stroke="#1E1B38" stroke-width="1.5"
      onmousemove="showTip(event, '<b>${d.k}</b><br/>${fmtShort(d.v)} (${pct}%)')" onmouseleave="hideTip()" style="cursor:pointer" />`;
    if (pct >= 8) {
      paths += `<text x="${tx.toFixed(1)}" y="${(ty+4).toFixed(1)}" text-anchor="middle" fill="#FFFFFF" font-size="11" font-weight="700">${pct}%</text>`;
    }

    const ly = 24 + i * 28;
    const lx = w * 0.68;
    legend += `
      <circle cx="${lx}" cy="${ly}" r="5" fill="${col}" />
      <text x="${lx + 12}" y="${ly + 4}" fill="#E2E8F0" font-size="11.5">${d.k}</text>
      <text x="${w - 10}" y="${ly + 4}" text-anchor="end" fill="#FFFFFF" font-size="11.5" font-weight="700">${pct}%</text>
    `;
  });

  el.innerHTML = `<svg class="chart-svg" viewBox="0 0 ${w} ${h}">${paths}${legend}</svg>`;
}

function renderTrendCombo(containerId, monthlyData) {
  const el = document.getElementById(containerId);
  const w = el.clientWidth || 680, h = el.clientHeight || 250;
  const padL = 52, padR = 46, padT = 26, padB = 34;
  const maxRev = Math.max(...monthlyData.map(d => d.rev), 1);
  const maxOrd = Math.max(...monthlyData.map(d => d.ord), 1);
  const step = (w - padL - padR) / 12;
  const bw = Math.min(28, step * 0.55);

  let bars = '', linePts = [], dots = '';
  monthlyData.forEach((d, i) => {
    const bh = (d.rev / maxRev) * (h - padT - padB);
    const x = padL + i * step + (step - bw) / 2;
    const y = h - padB - bh;
    bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="url(#barGrad)"
      onmousemove="showTip(event, '<b>${MONTHS_FULL[i]}</b><br/>Revenue: ${fmtINR(d.rev)}<br/>Orders: ${d.ord}')" onmouseleave="hideTip()" style="cursor:pointer" />`;
    bars += `<text x="${(x+bw/2).toFixed(1)}" y="${h - padB + 16}" text-anchor="middle" fill="#CBD5E1" font-size="11">${MONTHS[i]}</text>`;

    const lx = x + bw / 2;
    const ly = h - padB - (d.ord / maxOrd) * (h - padT - padB) * 0.9;
    linePts.push(`${lx.toFixed(1)},${ly.toFixed(1)}`);
    dots += `<circle cx="${lx.toFixed(1)}" cy="${ly.toFixed(1)}" r="4" fill="#F59E0B" stroke="#0B1324" stroke-width="1.5" />`;
  });

  el.innerHTML = `<svg class="chart-svg" viewBox="0 0 ${w} ${h}">
    <defs>
      <linearGradient id="barGrad" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#38BDF8" />
        <stop offset="100%" stop-color="#1D4ED8" />
      </linearGradient>
    </defs>
    <line x1="${padL}" y1="${padT}" x2="${w-padR}" y2="${padT}" stroke="#1E293B" stroke-dasharray="3,3" />
    <line x1="${padL}" y1="${(h-padB+padT)/2}" x2="${w-padR}" y2="${(h-padB+padT)/2}" stroke="#1E293B" stroke-dasharray="3,3" />
    <text x="${padL-8}" y="${padT+4}" text-anchor="end" fill="#94A3B8" font-size="10.5">${fmtShort(maxRev,'₹')}</text>
    <text x="${padL-8}" y="${h-padB}" text-anchor="end" fill="#94A3B8" font-size="10.5">₹0</text>
    <text x="${w-padR+8}" y="${padT+4}" fill="#F59E0B" font-size="10.5">${maxOrd} ord</text>
    ${bars}
    <polyline fill="none" stroke="#F59E0B" stroke-width="2.5" points="${linePts.join(' ')}" />
    ${dots}
    <rect x="${w*0.35}" y="4" width="12" height="8" rx="2" fill="#38BDF8" />
    <text x="${w*0.35+16}" y="12" fill="#E2E8F0" font-size="11">Revenue</text>
    <circle cx="${w*0.52}" cy="8" r="4" fill="#F59E0B" />
    <text x="${w*0.52+10}" y="12" fill="#E2E8F0" font-size="11">Orders</text>
  </svg>`;
}

function render() {
  const rows = CUBE.filter(r =>
    (state.qtr === 'ALL' || r.Qtr === state.qtr) &&
    (state.shipState === 'ALL' || r.Shipping_State === state.shipState) &&
    (state.channel === 'ALL' || r.Sales_Channel === state.channel)
  );
  const ords = ORDER_CUBE.filter(r =>
    (state.qtr === 'ALL' || r.Qtr === state.qtr) &&
    (state.shipState === 'ALL' || r.Shipping_State === state.shipState) &&
    (state.channel === 'ALL' || r.Sales_Channel === state.channel)
  );

  document.getElementById('filterSummary').textContent =
    `${state.qtr === 'ALL' ? 'All Quarters' : state.qtr} • ${state.shipState === 'ALL' ? 'All States' : state.shipState} • ${state.channel === 'ALL' ? 'All Channels' : state.channel}`;

  const totalNet = rows.reduce((a, b) => a + b.net, 0);
  const totalProfit = rows.reduce((a, b) => a + b.profit, 0);
  const totalQty = rows.reduce((a, b) => a + b.qty, 0);
  const totalOrders = ords.reduce((a, b) => a + b.orders, 0);
  const deliveredOrders = ords.filter(r => r.Order_Status === 'Delivered').reduce((a, b) => a + b.orders, 0);
  const aov = totalOrders ? totalNet / totalOrders : 0;
  const margin = totalNet ? (totalProfit / totalNet) * 100 : 0;
  const fulfill = totalOrders ? (deliveredOrders / totalOrders) * 100 : 0;

  // Page 1 KPIs
  document.getElementById('k1Sales').textContent = fmtShort(totalNet, '₹');
  document.getElementById('k1Profit').textContent = fmtShort(totalProfit, '₹');
  document.getElementById('k1Qty').textContent = fmtShort(totalQty);
  document.getElementById('k1Aov').textContent = fmtShort(aov, '₹');

  // Page 1 Charts
  const byState = groupSum(rows, 'Shipping_State', 'net').sort((a,b) => b.v - a.v).slice(0, 5);
  renderHBar('p1StateChart', byState, '₹');

  const byPay = groupSum(rows, 'Payment_Method', 'qty').sort((a,b) => b.v - a.v);
  renderDonut('p1PayChart', byPay, false);

  const byProdProfit = groupSum(rows, 'Product_Name', 'profit').sort((a,b) => b.v - a.v).slice(0, 5);
  renderVCol('p1ProdChart', byProdProfit, '₹', null, true);

  const byCityOrders = groupSum(ords, 'Shipping_City', 'orders').map(d => ({ ...d, label: d.v.toLocaleString('en-IN') + ' orders' }));
  renderIndiaMap('p1Map', byCityOrders, CITY_COORDS, 'Orders');

  const byCust = groupSum(rows, 'Customer_Name', 'net').sort((a,b) => b.v - a.v).slice(0, 4);
  renderVCol('p1CustChart', byCust, '₹');

  const byCat = groupSum(rows, 'Category', 'qty').sort((a,b) => b.v - a.v);
  renderDonut('p1CatChart', byCat, false);

  const byMonth = Array.from({length: 12}, (_, i) => ({
    k: MONTHS_FULL[i],
    v: rows.filter(r => r.MonthNum === i + 1).reduce((a, b) => a + b.profit, 0)
  }));
  renderVCol('p1MonthChart', byMonth, '₹', '#0F8BFF', true);

  // Page 2 KPIs
  document.getElementById('k2Rev').textContent = fmtINR(totalNet);
  document.getElementById('k2RevSub').innerHTML = `▲ ${fmtShort(totalProfit,'₹')} <span>net profit</span>`;
  document.getElementById('k2Orders').textContent = totalOrders.toLocaleString('en-IN');
  document.getElementById('k2OrdersSub').innerHTML = `▲ ${fulfill.toFixed(1)}% <span>delivered rate</span>`;
  document.getElementById('k2Margin').textContent = margin.toFixed(2) + '%';
  document.getElementById('k2MarginSub').innerHTML = `▲ ${totalQty.toLocaleString('en-IN')} <span>units sold</span>`;
  document.getElementById('k2Aov').textContent = fmtINR(aov);
  document.getElementById('k2AovSub').innerHTML = `▲ ${(totalQty / (totalOrders || 1)).toFixed(2)} <span>items / order</span>`;

  // Page 2 Charts
  const monthlyTrend = Array.from({length: 12}, (_, i) => ({
    rev: rows.filter(r => r.MonthNum === i + 1).reduce((a, b) => a + b.net, 0),
    ord: ords.filter(r => r.MonthNum === i + 1).reduce((a, b) => a + b.orders, 0),
  }));
  renderTrendCombo('p2TrendChart', monthlyTrend);

  const byChannel = groupSum(rows, 'Sales_Channel', 'net').sort((a,b) => b.v - a.v);
  renderDonut('p2ChannelChart', byChannel, true);

  const byStateSales = groupSum(rows, 'Shipping_State', 'net').map(d => ({ ...d, label: fmtINR(d.v) }));
  renderIndiaMap('p2MapChart', byStateSales, STATE_COORDS, 'Net Sales');

  const topProds = groupSum(rows, 'Product_Name', 'net').sort((a,b) => b.v - a.v).slice(0, 6);
  const prodCatMap = new Map(rows.map(r => [r.Product_Name, r.Category]));
  document.getElementById('p2TopProducts').innerHTML = topProds.map((d, i) => `
    <div class="top-prod-row">
      <div><span class="name">${i + 1}. ${d.k}</span><span class="cat">${prodCatMap.get(d.k) || ''}</span></div>
      <div class="val">${fmtINR(d.v)}</div>
    </div>
  `).join('');

  const byStatus = groupSum(ords, 'Order_Status', 'orders').sort((a,b) => b.v - a.v);
  renderVCol('p2StatusChart', byStatus, '', null, false);
}

window.addEventListener('resize', render);
render();
</script>
</body>
</html>
"""


def main():
    cube, order_cube = load_records()
    html = (
        HTML_TEMPLATE
        .replace("__CUBE_JSON__", json.dumps(cube))
        .replace("__ORDER_CUBE_JSON__", json.dumps(order_cube))
        .replace("__CITY_COORDS_JSON__", json.dumps(CITY_COORDS))
        .replace("__STATE_COORDS_JSON__", json.dumps(STATE_COORDS))
        .replace("__INDIA_POLY_JSON__", json.dumps(INDIA_POLY))
    )
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Generated interactive HTML dashboard: {OUT_HTML} ({len(html):,} bytes)")


if __name__ == "__main__":
    main()

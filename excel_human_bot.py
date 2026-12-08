#!/usr/bin/env python3
"""
excel_human_bot.py  -  human-looking data entry in Excel Online (for screen recordings)

Why this replaces the Robot test:
  * Robot's `Keyboard Input  insert_text` injects text without real key events, and the
    Excel Online grid ignores it. Here every character is a REAL key press.
  * It opens the workbooks itself, so no manual "click A1 then press OK" step.

Fills Excel Online with a connected supply-chain data set (inventory, purchase orders, shipments,
supplier scorecard, demand planning, logistics costs) at human speed, with a visible fake pointer.

Usage (from the excel-human-bot folder, venv active):
    python -m pip install playwright
    python excel_human_bot.py --test              # 1 small table, to check it works
    python excel_human_bot.py --hours 3           # the real run (mixed modes)
    python excel_human_bot.py --hours 3 --mode single
    python excel_human_bot.py --hours 3 --mode per-template

Hidden run with video:   python excel_human_bot.py --hours 3 --headless --record
First-time / expired sign-in:   python excel_human_bot.py --login
If a ribbon button is not found:   python excel_human_bot.py --diagnose   (writes ribbon_names.txt)
Easiest: use the control panel (bot_panel.py / start_panel.bat) and click Start.

Close every Chrome window that uses ./chrome-profile before starting.
Press Ctrl+C in the terminal to stop early.
"""
import argparse
import math
import random
import re
import time
from datetime import datetime, timedelta
from pathlib import Path

from playwright.sync_api import Error as PWError
from playwright.sync_api import sync_playwright

# --------------------------------------------------------------------------- settings
HERE = Path(__file__).resolve().parent
PROFILE_DIR = HERE / "chrome-profile"
REC_DIR = HERE / "recordings"                  # videos land here when --record is used
STOP_FILE = HERE / "stop.flag"                 # the control panel creates this to ask for a clean stop
COL_W, ROW_H = 64, 20                          # default column width / row height (px, 100% zoom)
GRID_X0 = 75                                   # screen x of the centre of column A
A1_BELOW_NAMEBOX = 56                          # A1 centre sits this many px below the Name Box centre
NEW_WORKBOOK_URL = "https://excel.new"
HOME_URL = "https://excel.cloud.microsoft/"
NAME_BOX_SELECTORS = [
    'input[aria-label="Name Box"]',
    "#FormulaBar-NameBox-input",
    '[aria-label="Name Box"]',
]


JS_FORMULA_BAR = r"""() => {
  const vis = e => { const r = e.getBoundingClientRect(); return r.width > 20 && r.height > 5; };
  const cands = [...document.querySelectorAll('[contenteditable], textarea, input, [role="textbox"]')].filter(e => {
    if (!vis(e)) return false;
    let s = '', n = e;
    for (let i = 0; i < 6 && n; i++) {
      s += ' ' + (n.id || '') + ' ' + ((n.getAttribute && n.getAttribute('aria-label')) || '');
      n = n.parentElement;
    }
    return /formula/i.test(s) && !/name\s*box|namebox/i.test(s);
  });
  if (!cands.length) return null;
  cands.sort((a, b) => b.getBoundingClientRect().width - a.getBoundingClientRect().width);
  const el = cands[0];
  el.setAttribute('data-hb-fb', '1');
  return el.tagName + (el.id ? '#' + el.id : '') + ' ' + (el.getAttribute('aria-label') || '');
}"""


JS_CURSOR = r"""([x, y, click, kind, scale]) => {
  const ST = 'fill="#000" stroke="#fff" stroke-width="1" stroke-linejoin="round"';
  const RH = '<path d="M2 13 L7.4 8.2 V11.7 H10.6 V14.3 H7.4 V17.8 Z" ' + ST + '/>' +
             '<path d="M24 13 L18.6 8.2 V11.7 H15.4 V14.3 H18.6 V17.8 Z" ' + ST + '/>' +
             '<rect x="11.8" y="3.5" width="2.4" height="19" ' + ST + '/>';
  const K = {
    arrow:   {hx: 3,    hy: 2,    p: '<path d="M3 2 L3 18.5 L7.4 14.6 L10.3 21 L13.2 19.7 L10.4 13.4 L16.2 13.2 Z" fill="#fff" stroke="#000" stroke-width="1.1" stroke-linejoin="round"/>'},
    cross:   {hx: 13,   hy: 13,   p: '<path d="M10 3 H16 V10 H23 V16 H16 V23 H10 V16 H3 V10 H10 Z" fill="#fff" stroke="#000" stroke-width="1.2" stroke-linejoin="miter"/>'},
    ibeam:   {hx: 13,   hy: 13,   p: '<path d="M9.5 2.4 H16.5 V3.8 H13.65 V20.2 H16.5 V21.6 H9.5 V20.2 H12.35 V3.8 H9.5 Z" fill="#000" stroke="#fff" stroke-width=".7"/>'},
    down:    {hx: 13,   hy: 13,   p: '<path d="M13 23 L5 13 H10.5 V3 H15.5 V13 H21 Z" fill="#000" stroke="#fff" stroke-width="1.2" stroke-linejoin="round"/>'},
    right:   {hx: 13,   hy: 13,   p: '<path d="M23 13 L13 5 V10.5 H3 V15.5 H13 V21 Z" fill="#000" stroke="#fff" stroke-width="1.2" stroke-linejoin="round"/>'},
    resize:  {hx: 13,   hy: 13,   p: RH},
    vresize: {hx: 13,   hy: 13,   p: '<g transform="rotate(90 13 13)">' + RH + '</g>'},
    move:    {hx: 13,   hy: 13,   p: '<path d="M13 2 L17.6 7 H14.4 V11.6 H11.6 V7 H8.4 Z" ' + ST + '/><path d="M13 24 L17.6 19 H14.4 V14.4 H11.6 V19 H8.4 Z" ' + ST + '/><path d="M2 13 L7 8.4 V11.6 H11.6 V14.4 H7 V17.6 Z" ' + ST + '/><path d="M24 13 L19 8.4 V11.6 H14.4 V14.4 H19 V17.6 Z" ' + ST + '/>'},
    hand:    {hx: 10.5, hy: 1.5,  p: '<path d="M9 3 Q9 1.5 10.5 1.5 Q12 1.5 12 3 V9.8 Q12 9 13.4 9 Q14.8 9 14.8 10 Q14.8 9.4 16.2 9.4 Q17.6 9.4 17.6 10.6 Q17.6 10.1 19 10.1 Q20.4 10.1 20.4 11.4 V17 Q20.4 20.5 17.8 22.5 L17.4 24.5 H10.2 L9.3 22 Q7.4 20.7 6 18.5 L3.4 14.2 Q2.8 13.1 3.8 12.6 Q4.8 12.1 5.5 12.8 L9 16 Z" fill="#fff" stroke="#000" stroke-width="1" stroke-linejoin="round"/>'}
  };
  // what the page itself asks for (Excel sets real CSS cursors); our guess is used when it says nothing special
  let kk = kind;
  const el = document.elementFromPoint(x, y);
  if (el) {
    const cs = getComputedStyle(el).cursor, tag = el.tagName;
    const M = {text: 'ibeam', 'vertical-text': 'ibeam', pointer: 'hand', grab: 'hand', grabbing: 'hand',
               cell: 'cross', crosshair: 'cross', 'col-resize': 'resize', 'ew-resize': 'resize',
               'e-resize': 'resize', 'w-resize': 'resize', 'row-resize': 'vresize', 'ns-resize': 'vresize',
               'n-resize': 'vresize', 's-resize': 'vresize', move: 'move', 'all-scroll': 'move'};
    if (M[cs]) kk = M[cs];
    else if ((cs === 'auto' || cs === 'default') && (tag === 'INPUT' || tag === 'TEXTAREA')) kk = 'ibeam';
  }
  const k = K[kk] || K.arrow, sc = scale || 1;
  let c = document.getElementById('__hb_cursor');
  if (!c) {
    c = document.createElement('div');
    c.id = '__hb_cursor';
    c.style.cssText = 'position:fixed;left:0;top:0;width:0;height:0;z-index:2147483647;pointer-events:none;';
    c.innerHTML = '<svg width="26" height="26" viewBox="0 0 26 26" style="position:absolute;overflow:visible;' +
      'filter:drop-shadow(1px 2px 1.5px rgba(0,0,0,.45))"></svg>';
    (document.body || document.documentElement).appendChild(c);
  }
  const sv = c.firstChild;
  if (c.dataset.kind !== kk || c.dataset.scale !== String(sc)) {
    c.dataset.kind = kk;
    c.dataset.scale = String(sc);
    sv.innerHTML = k.p;
    sv.style.left = (-k.hx) + 'px';
    sv.style.top = (-k.hy) + 'px';
    sv.style.transformOrigin = k.hx + 'px ' + k.hy + 'px';
    sv.style.transform = 'scale(' + sc + ')';
  }
  c.style.transform = 'translate(' + x + 'px,' + y + 'px)';
  if (click) {
    const r = document.createElement('div'), d = 34 * sc;
    r.style.cssText = 'position:fixed;width:' + d + 'px;height:' + d + 'px;border-radius:50%;pointer-events:none;' +
      'border:3px solid rgba(30,120,255,.85);z-index:2147483646;left:' + x + 'px;top:' + y + 'px;';
    document.documentElement.appendChild(r);
    const a = r.animate([{transform: 'translate(-50%,-50%) scale(.2)', opacity: .95},
                         {transform: 'translate(-50%,-50%) scale(1.3)', opacity: 0}],
                        {duration: 450, easing: 'ease-out'});
    a.onfinish = () => r.remove();
  }
}"""

JS_NAMES = r"""() => {
  const out = new Set();
  document.querySelectorAll('button,[role=button],[role=menuitem],[role=tab],[role=option],[role=radio]').forEach(e => {
    const r = e.getBoundingClientRect();
    if (r.width < 4 || r.height < 4) return;
    const name = (e.getAttribute('aria-label') || e.innerText || e.title || '').trim().replace(/\s+/g, ' ').slice(0, 70);
    if (name) out.add((e.getAttribute('role') || e.tagName.toLowerCase()) + ': ' + name);
  });
  return [...out];
}"""

# a "Pie" gallery item, but not "Insert Pie or Doughnut Chart", 3-D pie, bar of pie, pie of pie
PIE_ITEM = r"^(?!.*(insert|doughnut|3-d|bar of|of pie)).*\bpie\b"


JS_CHARTS = r"""() => {
  let n = 0, named = null, other = null;
  const area = window.innerWidth * window.innerHeight;
  document.querySelectorAll('*').forEach(e => {
    if (e.closest('button,[role=tab],[role=tablist],[role=menu],[role=menuitem],[role=toolbar]')) return;
    const r = e.getBoundingClientRect();
    if (r.width < 160 || r.height < 110 || r.top < 150 || r.width * r.height > area * 0.6) return;
    const label = ((e.getAttribute('aria-label') || '') + ' ' + (e.getAttribute('title') || '')).toLowerCase();
    const other_s = ((e.id || '') + ' ' + (e.getAttribute('class') || '')).toLowerCase();
    const isNamed = /chart/.test(label), isOther = /chart/.test(other_s);
    if (!isNamed && !isOther) return;
    n++;
    const b = {x: r.left, y: r.top, w: r.width, h: r.height};
    if (isNamed && (!named || b.w * b.h > named.w * named.h)) named = b;
    if (isOther && (!other || b.w * b.h > other.w * other.h)) other = b;
  });
  return {n: n, box: named || other};
}"""


class TimeUp(Exception):
    pass


# --------------------------------------------------------------------------- cell helpers
def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def addr(col, row):
    return f"{col_letter(col)}{row}"


def parse_addr(a):
    m = re.fullmatch(r"([A-Z]+)(\d+)", a or "")
    if not m:
        return None
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col, int(m.group(2))


# --------------------------------------------------------------------------- data: one connected supply chain
# A "world" is built once per session: suppliers -> SKUs -> purchase orders -> shipments -> stock levels.
# Every sheet is a different view of the SAME world, so PO numbers, SKUs, suppliers and dates agree
# across sheets, lead times follow the transport mode, and late shipments show up as late POs.
#
# AutoComplete trap: if "Cable Ties" was typed earlier in a column, typing "Cable" would be completed
# to "Cable Ties". check_autocomplete() proves that can't happen for any sheet we generate.

SUP_KEYS = ("name", "country", "mode", "prep", "transit", "origin", "dest", "carriers", "ontime", "reject")
SUPPLIERS = [
    ("Brightway Electronics", "China", "Sea", 10, 30, "Yantian Port", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.82, 1.4),
    ("Precision Components", "India", "Sea", 8, 22, "Nhava Sheva Port", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.88, 0.9),
    ("Alpine Medical Devices", "Netherlands", "Air", 6, 3, "Schiphol Cargo", "JKIA Cargo",
     ["SkyBridge Cargo"], 0.95, 0.4),
    ("Bosphorus Textiles", "Turkey", "Sea", 12, 26, "Ambarli Port", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.80, 1.8),
    ("Kampala Packaging", "Uganda", "Road", 3, 4, "Kampala Depot", "Nairobi DC",
     ["Savanna Freight", "Rift Haulage"], 0.93, 1.1),
    ("Dar Steelworks", "Tanzania", "Road", 5, 5, "Dar es Salaam Plant", "Nairobi DC",
     ["Savanna Freight", "Rift Haulage"], 0.86, 1.6),
    ("Durban Industrial Supply", "South Africa", "Sea", 7, 18, "Durban Port", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.90, 1.0),
    ("Guangzhou Auto Components", "China", "Sea", 9, 29, "Nansha Port", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.84, 1.5),
    ("Port Said Chemicals", "Egypt", "Sea", 6, 16, "Port Said East", "Mombasa Port",
     ["BlueWave Shipping", "Oceanic Lines"], 0.87, 1.2),
    ("Addis Leather Works", "Ethiopia", "Road", 6, 6, "Addis Ababa Depot", "Nairobi DC",
     ["Savanna Freight", "Rift Haulage"], 0.85, 1.3),
]
FREIGHT_PER_KG = {"Sea": 0.35, "Air": 4.5, "Road": 0.55}

# description, supplier index, category, unit cost USD, kg per unit, avg monthly demand, safety stock
SKU_MASTER = [
    ("LED Panel Light 24W", 0, "Electronics", 6.80, 0.9, 900, 150),
    ("Power Bank 20000mAh", 0, "Electronics", 11.50, 0.5, 600, 100),
    ("USB-C Charger 65W", 0, "Electronics", 8.90, 0.3, 750, 120),
    ("Wireless Router AX1800", 0, "Electronics", 24.00, 0.7, 260, 50),
    ("Hydraulic Valve HV-12", 1, "Hardware", 38.00, 2.1, 120, 25),
    ("Ball Bearing 6204", 1, "Hardware", 2.40, 0.12, 2400, 400),
    ("Gearbox Housing GH-40", 1, "Hardware", 64.00, 6.5, 60, 12),
    ("Drive Belt DB-88", 1, "Hardware", 5.30, 0.4, 500, 80),
    ("Infusion Pump IP-300", 2, "Medical", 410.00, 3.2, 24, 6),
    ("Pulse Oximeter PX-10", 2, "Medical", 18.50, 0.2, 300, 60),
    ("Digital Thermometer DT-5", 2, "Medical", 3.90, 0.1, 1200, 200),
    ("Surgical Mask Box 50pk", 2, "Medical", 2.20, 0.4, 3000, 500),
    ("Cotton Fabric Roll 50m", 3, "Textiles", 96.00, 14.0, 40, 10),
    ("Polo Shirt Navy L", 3, "Textiles", 6.40, 0.3, 1100, 180),
    ("Work Overall Blue", 3, "Textiles", 14.80, 0.9, 420, 70),
    ("Safety Vest Hi-Vis", 3, "Textiles", 3.10, 0.25, 1500, 250),
    ("Carton Box 40x30x30", 4, "Packaging", 0.85, 0.35, 6000, 900),
    ("Stretch Wrap 500mm", 4, "Packaging", 7.20, 2.3, 700, 120),
    ("Pallet Strap 12mm", 4, "Packaging", 12.60, 5.0, 240, 40),
    ("Bubble Wrap Roll", 4, "Packaging", 9.40, 1.8, 330, 60),
    ("Rebar 12mm 6m", 5, "Steel", 9.80, 10.6, 1800, 300),
    ("Steel Angle 40x40", 5, "Steel", 13.50, 14.0, 500, 80),
    ("Roofing Sheet 3m", 5, "Steel", 11.20, 7.5, 900, 150),
    ("Binding Wire 25kg", 5, "Steel", 31.00, 25.0, 150, 30),
    ("Lubricant Oil 20L", 6, "Industrial", 52.00, 18.5, 110, 20),
    ("Welding Rod 3.2mm", 6, "Industrial", 19.50, 5.0, 380, 60),
    ("Safety Helmet", 6, "Industrial", 4.60, 0.4, 800, 130),
    ("Cutting Disc 115mm", 6, "Industrial", 0.95, 0.05, 5000, 800),
    ("Solar Lantern 10W", 0, "Electronics", 9.20, 0.6, 700, 110),
    ("CCTV Camera 4MP", 0, "Electronics", 21.50, 0.5, 220, 40),
    ("Pneumatic Fitting PF-6", 1, "Hardware", 1.80, 0.08, 3200, 500),
    ("Hydraulic Hose 1m", 1, "Hardware", 12.40, 1.1, 410, 70),
    ("Blood Pressure Monitor BP-2", 2, "Medical", 27.00, 0.6, 180, 35),
    ("Nitrile Gloves Box 100", 2, "Medical", 4.30, 0.7, 2600, 420),
    ("Bed Sheet Set Queen", 3, "Textiles", 17.50, 1.2, 260, 45),
    ("Uniform Trousers Grey", 3, "Textiles", 8.20, 0.5, 640, 100),
    ("Adhesive Tape 48mm", 4, "Packaging", 1.10, 0.25, 4800, 700),
    ("Cardboard Divider Set", 4, "Packaging", 3.60, 0.9, 900, 150),
    ("Galvanised Pipe 2in", 5, "Steel", 24.00, 11.0, 300, 50),
    ("Steel Mesh 2x1m", 5, "Steel", 16.80, 9.0, 420, 70),
    ("Safety Gloves Leather", 6, "Industrial", 2.90, 0.2, 1900, 300),
    ("Grinding Wheel 180mm", 6, "Industrial", 3.40, 0.4, 1400, 220),
    ("Brake Pad Set BP-20", 7, "Automotive", 14.50, 1.2, 380, 60),
    ("Oil Filter OF-11", 7, "Automotive", 3.20, 0.3, 1800, 280),
    ("Spark Plug Set SP-4", 7, "Automotive", 6.80, 0.25, 900, 150),
    ("Wiper Blade 24in", 7, "Automotive", 2.60, 0.2, 1500, 240),
    ("Car Battery 70Ah", 7, "Automotive", 58.00, 17.0, 160, 30),
    ("Fan Belt FB-31", 7, "Automotive", 4.10, 0.3, 700, 110),
    ("Industrial Detergent 20L", 8, "Chemicals", 21.00, 20.5, 210, 35),
    ("Paint White 20L", 8, "Chemicals", 38.50, 25.0, 190, 30),
    ("Epoxy Resin 5kg", 8, "Chemicals", 27.00, 5.4, 140, 25),
    ("Solvent Thinner 5L", 8, "Chemicals", 9.60, 4.6, 360, 60),
    ("Cement Additive 10kg", 8, "Chemicals", 15.20, 10.4, 250, 40),
    ("Rust Remover 1L", 8, "Chemicals", 5.90, 1.1, 620, 100),
    ("Safety Boots Size 42", 9, "Leather", 24.00, 1.6, 340, 55),
    ("Leather Belt Brown", 9, "Leather", 7.50, 0.3, 520, 80),
    ("Laptop Bag Black", 9, "Leather", 19.80, 0.9, 230, 40),
    ("Work Apron Leather", 9, "Leather", 11.40, 1.0, 280, 45),
    ("Document Folder A4", 9, "Leather", 6.10, 0.4, 460, 70),
    ("Welding Gloves Leather", 9, "Leather", 5.20, 0.35, 540, 90),
]
WAREHOUSES = [("Nairobi DC", 0.35), ("Mombasa Hub", 0.25), ("Kisumu Depot", 0.15),
              ("Eldoret Depot", 0.13), ("Nakuru Hub", 0.12)]
ZONES = [("Ambient", 8000), ("Chilled", 2000), ("Bonded", 3000)]
AGENTS = ["Swift Clearing Ltd", "Pwani Customs Agents", "Lakeside Brokers"]
BORDER_POSTS = {"Uganda": "Malaba Border", "Tanzania": "Namanga Border", "Ethiopia": "Moyale Border"}
DUTY_RATE = {"Electronics": 16, "Hardware": 10, "Medical": 0, "Textiles": 25, "Packaging": 15, "Steel": 25,
             "Industrial": 10, "Automotive": 25, "Chemicals": 10, "Leather": 25}
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]
COST_CATS = [("Freight", 38000, 62000), ("Warehousing", 22000, 30000), ("Customs Duties", 14000, 26000),
             ("Last Mile Delivery", 9000, 18000), ("Insurance", 3000, 6500), ("Packaging", 4000, 8000),
             ("Returns Handling", 4000, 9000), ("Fuel Surcharge", 6000, 14000),
             ("Cross Docking", 5000, 11000), ("Equipment Leasing", 7000, 16000)]


def dstr(x):
    return x.strftime("%Y-%m-%d")


def num(x):
    return f"{x:.2f}".rstrip("0").rstrip(".")


class World:
    def __init__(self):
        r = random
        self.today = datetime.now().date()
        self.suppliers = [dict(zip(SUP_KEYS, t)) for t in SUPPLIERS]
        for s in self.suppliers:
            s["lead"] = s["prep"] + s["transit"] + 3
        self.skus = []
        for i, (desc, si, cat, cost, kg, dem, safe) in enumerate(SKU_MASTER):
            self.skus.append(dict(code=f"SKU-{1001 + i}", desc=desc, sup=si, cat=cat,
                                  cost=round(cost * r.uniform(0.96, 1.05), 2), kg=kg,
                                  demand=int(dem * r.uniform(0.9, 1.15)), safety=safe))
        self._make_orders()
        self._make_receipts()
        self.stock = {}
        for s in self.skus:
            lead = self.suppliers[s["sup"]]["lead"]
            for wh, share in WAREHOUSES:
                dem = s["demand"] * share
                rp = int(dem / 30 * lead + s["safety"] * share)
                self.stock[(s["code"], wh)] = (int(dem * r.uniform(0.15, 1.7)), rp)

    def _make_orders(self):
        r, today = random, self.today
        start = today - timedelta(days=300)
        offsets = sorted(r.randint(0, 298) for _ in range(450))
        self.pos = []
        for i, off in enumerate(offsets):
            sku = r.choice(self.skus)
            sup = self.suppliers[sku["sup"]]
            order = start + timedelta(days=off)
            qty = max(10, int(round(sku["demand"] * r.uniform(0.8, 2.2) / 10.0)) * 10)
            depart = order + timedelta(days=max(2, sup["prep"] + r.randint(-2, 3)))
            jitter = r.randint(-3, 4) if sup["mode"] == "Sea" else r.randint(-1, 1)
            eta = depart + timedelta(days=max(1, sup["transit"] + jitter))
            promised = eta + timedelta(days=3)               # 3 days for customs clearance
            delay = 0 if r.random() < sup["ontime"] else r.randint(2, 14)
            received = promised + timedelta(days=delay)
            if received > today:
                received = None
            if depart > today:
                status, ship = "Open", None
            elif received:
                status, ship = "Received", "Delivered"
            elif today > promised:
                status, ship = "Delayed", "Delayed"
            else:
                status, ship = "In Transit", ("At Customs" if today >= eta else "In Transit")
            weight = int(qty * sku["kg"])
            clear_days = r.randint(1, 3) if r.random() < 0.85 else r.randint(5, 10)
            if received is not None:
                clear_days = min(clear_days, max(1, (received - eta).days))
            cleared = eta + timedelta(days=clear_days)
            if cleared > today or depart > today:
                cleared = None
            self.pos.append(dict(
                no=f"PO-{70001 + i}", order=order, sup=sup, sku=sku, qty=qty,
                cost=round(sku["cost"] * r.uniform(0.98, 1.03), 2), promised=promised,
                received=received, delay=delay if received else None, status=status,
                ship=ship, sid=f"SHP-{40001 + i}", depart=depart, eta=eta,
                carrier=r.choice(sup["carriers"]), weight=weight,
                freight=int(weight * FREIGHT_PER_KG[sup["mode"]] * r.uniform(0.85, 1.2)),
                cleared=cleared, agent=r.choice(AGENTS)))

    def _make_receipts(self):
        """Goods-received notes for every delivered order, and supplier returns / claims against some of them."""
        r, today = random, self.today
        got = sorted((p for p in self.pos if p["received"]), key=lambda p: p["received"])
        self.grns = []
        for i, p in enumerate(got):
            roll = r.random()
            if roll < 0.07:
                cond, recv = "Short", max(1, int(p["qty"] * r.uniform(0.88, 0.98)))
            elif roll < 0.15:
                cond, recv = "Damaged", p["qty"]
            else:
                cond, recv = "Good", p["qty"]
            if p["sup"]["mode"] == "Road":
                wh = "Nairobi DC"
            else:
                wh = r.choices([w for w, _ in WAREHOUSES], weights=[sh for _, sh in WAREHOUSES])[0]
            self.grns.append(dict(no=f"GRN-{50001 + i}", date=p["received"], po=p, recv=recv, wh=wh, cond=cond))
        reasons = ["Damaged in transit", "Quality defect", "Wrong item", "Short shipment", "Expired"]
        weights = [0.34, 0.26, 0.18, 0.14, 0.08]
        raw = []
        for p in r.sample(got, int(len(got) * 0.34)):
            raised = min(today, p["received"] + timedelta(days=r.randint(1, 12)))
            age = (today - raised).days
            if age > 30:
                status = "Credit Issued" if r.random() < 0.85 else "Under Review"
            elif age > 10:
                status = r.choice(["Awaiting Pickup", "Under Review", "Credit Issued"])
            else:
                status = r.choice(["Under Review", "Awaiting Pickup"])
            raw.append(dict(date=raised, po=p, qty=max(1, int(p["qty"] * r.uniform(0.02, 0.15))),
                            reason=r.choices(reasons, weights=weights)[0], status=status))
        raw.sort(key=lambda d: d["date"])
        for i, d in enumerate(raw):
            d["no"] = f"RMA-{3001 + i}"
        self.returns = raw


WORLD = None


def new_world():
    global WORLD
    WORLD = World()
    return WORLD


def _check_seq(seq, where):
    seen = []
    for t in seq:
        if not t or t.startswith("=") or re.fullmatch(r"[\d.\-]+", t) \
                or re.fullmatch(r"\d{4}-\d\d-\d\d", t):
            continue
        tl = t.lower()
        for e in seen:
            if e != tl and e.startswith(tl):
                raise ValueError(f"AutoComplete clash in {where}: '{t}' is a prefix of '{e}'")
        seen.append(tl)


def check_autocomplete(tpl):
    """Raises if typing any text cell could be 'completed' by Excel into an earlier entry."""
    for j in range(len(tpl["headers"])):
        seq = ([tpl["title"], tpl["subtitle"]] if j == 0 else []) + [tpl["headers"][j]]
        seq += [row[j] for row in tpl["rows"]]
        seq.append(tpl["footer"][j] if j < len(tpl["footer"]) else "")
        _check_seq(seq, f"column {j + 1}")
    sm = tpl.get("summary")
    if sm:
        _check_seq([sm["title"], sm["headers"][0]] + sm["labels"] + ["Total"], "the chart table")


def _finish(tpl):
    tpl["header_row"], tpl["first"] = 4, 5
    tpl["last"] = 4 + len(tpl["rows"])
    check_autocomplete(tpl)
    return tpl


def _slice(items, n, recent=False):
    """A run of n consecutive rows. recent=True favours the newest ones (more in-transit / delayed)."""
    n = min(n, len(items))
    if recent and random.random() < 0.7:
        start = max(0, len(items) - n - random.randint(0, 15))
    else:
        start = random.randint(0, len(items) - n)
    return items[start:start + n]


def make_inventory(n):
    w = WORLD
    combos = [(s, wh) for s in w.skus for wh, _ in WAREHOUSES]
    rows = []
    for s, wh in _slice(combos, n):
        on_hand, rp = w.stock[(s["code"], wh)]
        rows.append([s["code"], s["desc"], s["cat"], wh, str(on_hand), str(rp), num(s["cost"]),
                     "=E{r}*G{r}", '=IF(E{r}<=F{r},"Reorder",IF(E{r}<=F{r}*1.5,"Low","OK"))'])
    return _finish(dict(
        name="Inventory Status", title="Inventory Status Report - Regional Distribution Network",
        subtitle=f"As at {w.today:%d %b %Y} - Values in USD - Source: WMS stock snapshot",
        headers=["SKU", "Description", "Category", "Warehouse", "On Hand", "Reorder Point",
                 "Unit Cost", "Stock Value", "Status"],
        rows=rows, edit_cols=[5, 6],
        footer=["Total", "", "", "", "=SUM(E{first}:E{last})", "", "", "=SUM(H{first}:H{last})",
                '=COUNTIF(I{first}:I{last},"Reorder")&" to reorder"']))


def make_po(n):
    w = WORLD
    sl = _slice(w.pos, n, recent=True)
    rows = []
    for p in sl:
        rows.append([p["no"], dstr(p["order"]), p["sup"]["name"], p["sku"]["code"], str(p["qty"]),
                     num(p["cost"]), "=E{r}*F{r}", dstr(p["promised"]),
                     dstr(p["received"]) if p["received"] else "",
                     '=IF(I{r}="",MAX(0,DAYS(TODAY(),H{r})),DAYS(I{r},H{r}))', p["status"]])
    return _finish(dict(
        name="PO Register", title="Purchase Order Register - Inbound Supply",
        subtitle=f"Orders placed {sl[0]['order']:%d %b} to {sl[-1]['order']:%d %b %Y} - Values in USD - Owner: Procurement",
        headers=["PO Number", "Order Date", "Supplier", "SKU", "Qty Ordered", "Unit Cost", "PO Value",
                 "Promised Date", "Received Date", "Days Late", "Status"],
        rows=rows, edit_cols=[5],
        footer=["Total", "", "", "", "=SUM(E{first}:E{last})", "", "=SUM(G{first}:G{last})", "", "",
                "Delayed POs", '=COUNTIF(K{first}:K{last},"Delayed")']))


def make_shipments(n):
    w = WORLD
    ships = [p for p in w.pos if p["ship"]]
    rows = []
    for p in _slice(ships, n, recent=True):
        s = p["sup"]
        rows.append([p["sid"], p["no"], p["carrier"], s["mode"], s["origin"], s["dest"],
                     dstr(p["depart"]), dstr(p["eta"]), str(p["weight"]), str(p["freight"]),
                     "=ROUND(J{r}/I{r},2)", "=DAYS(H{r},G{r})", p["ship"]])
    return _finish(dict(
        name="Shipment Tracker", title="Inbound Shipment Tracker - Freight and Logistics",
        subtitle="Data from carrier portals - Freight cost in USD - Weights in kg",
        headers=["Shipment ID", "PO Number", "Carrier", "Mode", "Origin", "Destination", "Departure",
                 "ETA", "Weight kg", "Freight USD", "Cost per kg", "Transit Days", "Status"],
        rows=rows, edit_cols=[9],
        footer=["Total", "", "", "", "", "", "", "", "=SUM(I{first}:I{last})", "=SUM(J{first}:J{last})",
                "=ROUND(J{r}/I{r},2)", "=ROUND(AVERAGE(L{first}:L{last}),1)",
                '=COUNTIF(M{first}:M{last},"Delayed")&" delayed"']))


def make_scorecard(n):
    w = WORLD
    months = sorted({(p["order"].year, p["order"].month) for p in w.pos})
    rows = []
    for y, m in months:
        for s in w.suppliers:
            mine = [p for p in w.pos if p["sup"] is s and (p["order"].year, p["order"].month) == (y, m)]
            recv = [p for p in mine if p["received"]]
            ontime = sum(1 for p in recv if p["delay"] == 0)
            avg_delay = sum(p["delay"] for p in recv) / max(1, len(recv))
            rows.append([f"{y}-{m:02d}-01", s["name"], s["country"], s["mode"], str(len(mine)), str(len(recv)),
                         str(ontime), "=IF(F{r}=0,0,ROUND(G{r}/F{r}*100,1))",
                         str(int(sum(p["qty"] * p["cost"] for p in mine))), f"{avg_delay:.1f}",
                         f"{s['reject'] * random.uniform(0.8, 1.25):.1f}",
                         '=IF(F{r}=0,"n/a",IF(H{r}>=90,"A",IF(H{r}>=80,"B","C")))'])
    if n < len(rows):
        rows = rows[-n:]
    return _finish(dict(
        name="Supplier Scorecard", title="Vendor Performance Scorecard - Monthly",
        subtitle="Orders placed over the last 300 days - Grade A: 90 percent on time or better - B: 80 percent or better",
        headers=["Month Start", "Supplier", "Country", "Mode", "POs Placed", "POs Received", "On-Time",
                 "On-Time %", "Spend USD", "Avg Delay Days", "Reject Rate %", "Grade"],
        rows=rows, edit_cols=[],
        footer=["Total", "", "", "", "=SUM(E{first}:E{last})", "=SUM(F{first}:F{last})",
                "=SUM(G{first}:G{last})", "=IF(F{r}=0,0,ROUND(G{r}/F{r}*100,1))",
                "=SUM(I{first}:I{last})", "", "", ""]))


def make_demand(n):
    w = WORLD
    combos = [(s, wh, share) for s in w.skus for wh, share in WAREHOUSES]
    rows = []
    for s, wh, share in _slice(combos, n):
        lead = w.suppliers[s["sup"]]["lead"]
        rows.append([s["code"], s["desc"], wh, str(max(1, int(s["demand"] * share))), str(lead),
                     str(max(1, int(s["safety"] * share))), "=ROUND(D{r}/30*E{r},0)+F{r}",
                     str(w.stock[(s["code"], wh)][0]), "=ROUND(H{r}/(D{r}/30),0)",
                     '=IF(H{r}<=G{r},"Order now",IF(I{r}<30,"Watch","OK"))'])
    return _finish(dict(
        name="Demand Planning", title="Demand and Replenishment Planning",
        subtitle="Reorder point = daily demand x lead time + safety stock - Cover shown in days",
        headers=["SKU", "Description", "Warehouse", "Avg Monthly Demand", "Lead Time Days", "Safety Stock",
                 "Reorder Point", "On Hand", "Days of Cover", "Action"],
        rows=rows, edit_cols=[4, 6, 8],
        footer=["Total", "", "", "=SUM(D{first}:D{last})", "", "=SUM(F{first}:F{last})",
                "=SUM(G{first}:G{last})", "=SUM(H{first}:H{last})", "",
                '=COUNTIF(J{first}:J{last},"Order now")&" to order"']))


def make_costs(n):
    w = WORLD
    months = MONTHS[:max(11, w.today.month - 1)]
    combos = [(m, c) for m in months for c in COST_CATS]
    k = len(COST_CATS)
    n = min(n, len(combos))
    start = k * random.randint(0, max(0, (len(combos) - n) // k))
    rows = []
    for m, (cat, lo, hi) in combos[start:start + n]:
        budget = random.randrange(lo, hi, 500)
        rows.append([m, cat, str(budget), str(int(budget * random.uniform(0.88, 1.2))),
                     "=D{r}-C{r}", "=ROUND(E{r}/C{r}*100,1)",
                     '=IF(F{r}>10,"Over budget",IF(F{r}<-10,"Under budget","On track"))'])
    return _finish(dict(
        name="Logistics Costs", title="Logistics Cost Tracker - Budget vs Actual",
        subtitle=f"Fiscal year {w.today.year} - All values in USD - Flag when variance exceeds 10 percent",
        headers=["Month", "Cost Category", "Budget USD", "Actual USD", "Variance USD", "Variance %", "Flag"],
        rows=rows, edit_cols=[4],
        footer=["Total", "", "=SUM(C{first}:C{last})", "=SUM(D{first}:D{last})", "=SUM(E{first}:E{last})",
                "=ROUND(E{r}/C{r}*100,1)", '=COUNTIF(G{first}:G{last},"Over budget")&" over budget"']))


def make_grn(n):
    g = _slice(WORLD.grns, n)
    rows = [[x["no"], dstr(x["date"]), x["po"]["no"], x["po"]["sup"]["name"], x["po"]["sku"]["code"],
             str(x["po"]["qty"]), str(x["recv"]), "=G{r}-F{r}", x["wh"], x["cond"]] for x in g]
    return _finish(dict(
        name="Goods Received", title="Goods Received Notes - Inbound Receiving",
        subtitle=f"{len(g)} receipts - Variance is quantity received minus quantity ordered",
        headers=["GRN No", "Received Date", "PO Number", "Supplier", "SKU", "Qty Ordered", "Qty Received",
                 "Variance", "Warehouse", "Condition"],
        rows=rows, edit_cols=[7],
        footer=["Total", "", "", "", "", "=SUM(F{first}:F{last})", "=SUM(G{first}:G{last})",
                "=SUM(H{first}:H{last})", "", '=COUNTIF(J{first}:J{last},"Damaged")&" damaged"']))


def make_customs(n):
    w = WORLD
    ships = _slice([p for p in w.pos if p["ship"]], n, recent=True)
    rows = []
    for p in ships:
        s = p["sup"]
        entry = {"Sea": "Mombasa Port", "Air": "JKIA Cargo"}.get(s["mode"]) or BORDER_POSTS.get(s["country"], "Malaba Border")
        if p["cleared"]:
            status = "Cleared"
        elif p["eta"] > w.today:
            status = "Pending"
        elif (w.today - p["eta"]).days > 4:
            status = "Held"
        else:
            status = "In Clearance"
        rows.append([p["sid"], p["no"], entry, dstr(p["eta"]), dstr(p["cleared"]) if p["cleared"] else "",
                     '=IF(E{r}="","",DAYS(E{r},D{r}))', str(int(p["qty"] * p["cost"])),
                     str(DUTY_RATE[p["sku"]["cat"]]), "=ROUND(G{r}*H{r}/100,0)", p["agent"], status])
    return _finish(dict(
        name="Customs Clearance", title="Customs Clearance Tracker - Inbound Shipments",
        subtitle=f"{len(rows)} shipments - Duty is declared value times the duty rate for the product category",
        headers=["Shipment ID", "PO Number", "Entry Point", "Arrival Date", "Cleared Date", "Days to Clear",
                 "Declared Value USD", "Duty Rate %", "Duty USD", "Clearing Agent", "Status"],
        rows=rows, edit_cols=[8],
        footer=["Total", "", "", "", "", "", "=SUM(G{first}:G{last})", "", "=SUM(I{first}:I{last})", "",
                '=COUNTIF(K{first}:K{last},"Held")&" held"']))


def make_returns(n):
    g = _slice(WORLD.returns, n)
    rows = [[x["no"], dstr(x["date"]), x["po"]["no"], x["po"]["sup"]["name"], x["po"]["sku"]["code"],
             str(x["qty"]), num(x["po"]["cost"]), "=F{r}*G{r}", x["reason"], x["status"]] for x in g]
    return _finish(dict(
        name="Returns Log", title="Returns and Claims Log - Supplier Credits",
        subtitle=f"{len(g)} return and claim requests - Credit is quantity times the unit cost",
        headers=["RMA No", "Date Raised", "PO Number", "Supplier", "SKU", "Qty Returned", "Unit Cost",
                 "Credit USD", "Reason", "Status"],
        rows=rows, edit_cols=[6],
        footer=["Total", "", "", "", "", "=SUM(F{first}:F{last})", "", "=SUM(H{first}:H{last})", "",
                '=COUNTIF(J{first}:J{last},"Under Review")&" under review"']))


def make_utilisation(n):
    w = WORLD
    d, months = w.today.replace(day=1), []
    for _ in range(10):
        months.append(d)
        d = (d - timedelta(days=1)).replace(day=1)
    months.reverse()
    base = {"Ambient": 0.72, "Chilled": 0.64, "Bonded": 0.58}
    rows = []
    for mi, m in enumerate(months):
        for wh, share in WAREHOUSES:
            for zone, cap0 in ZONES:
                cap = int(round(cap0 * share, -1))
                util = min(0.99, max(0.35, random.gauss(base[zone], 0.12) + 0.01 * mi))
                inbound = int(cap * random.uniform(0.08, 0.22))
                rows.append([dstr(m), wh, zone, str(cap), str(int(cap * util)),
                             "=ROUND(E{r}/D{r}*100,1)", str(inbound),
                             str(int(inbound * random.uniform(0.8, 1.2))), "=G{r}-H{r}",
                             '=IF(F{r}>90,"Congested",IF(F{r}<50,"Under-used","Healthy"))'])
    rows = _slice(rows, n)
    return _finish(dict(
        name="Warehouse Utilisation", title="Warehouse Capacity and Utilisation - Monthly",
        subtitle="Pallet positions by warehouse and storage zone - Congested above 90 percent, under-used below 50",
        headers=["Month Start", "Warehouse", "Zone", "Capacity Pallets", "Occupied Pallets", "Utilisation %",
                 "Inbound Pallets", "Outbound Pallets", "Net Change", "Status"],
        rows=rows, edit_cols=[5],
        footer=["Total", "", "", "=SUM(D{first}:D{last})", "=SUM(E{first}:E{last})",
                "=ROUND(E{r}/D{r}*100,1)", "=SUM(G{first}:G{last})", "=SUM(H{first}:H{last})",
                "=SUM(I{first}:I{last})", '=COUNTIF(J{first}:J{last},"Congested")&" congested"']))


# ---- pie-chart sheets: a long detail list (50+ rows) on the left, a small summary table built with
# ---- SUMIF/COUNTIF formulas to its right, and the pie chart made from that summary.
def _pie_sheet(name, title, subtitle, headers, rows, footer, label_col, value_col, edit_cols, pairs,
               chart_title, label_header, value_header):
    tot = {}
    for label, v in pairs:
        tot[label] = tot.get(label, 0) + v
    labels = [k for k, _ in sorted(tot.items(), key=lambda kv: -kv[1])]
    return _finish(dict(
        name=name, title=title, subtitle=subtitle, headers=headers, rows=rows, footer=footer,
        edit_cols=edit_cols, chart="pie",
        summary=dict(title=chart_title, headers=[label_header, value_header, "Share %"], labels=labels,
                     label_col=label_col, value_col=value_col)))


def make_pie_spend(n):
    pos = _slice(WORLD.pos, n)
    rows = [[p["no"], dstr(p["order"]), p["sup"]["name"], p["sku"]["cat"], str(p["qty"]), num(p["cost"]),
             "=E{r}*F{r}"] for p in pos]
    pairs = [(p["sup"]["name"], p["qty"] * p["cost"]) for p in pos]
    return _pie_sheet(
        "Spend Share", "Spend Analysis - Purchase Orders by Supplier",
        f"{len(pos)} purchase orders - Values in USD - The chart shows each supplier's share of spend",
        ["PO Number", "Order Date", "Supplier", "Category", "Qty", "Unit Cost", "PO Value USD"], rows,
        ["Total", "", "", "", "=SUM(E{first}:E{last})", "", "=SUM(G{first}:G{last})"],
        3, 7, [5], pairs, "Chart data - Spend by Supplier", "Supplier", "Spend USD")


def make_pie_freight(n):
    ships = _slice([p for p in WORLD.pos if p["ship"]], n)
    rows = [[p["sid"], p["no"], p["carrier"], p["sup"]["mode"], str(p["weight"]), str(p["freight"])]
            for p in ships]
    pairs = [(p["carrier"], p["freight"]) for p in ships]
    return _pie_sheet(
        "Freight Share", "Freight Analysis - Cost by Carrier",
        f"{len(ships)} inbound shipments - Freight cost in USD - The chart shows each carrier's share",
        ["Shipment ID", "PO Number", "Carrier", "Mode", "Weight kg", "Freight USD"], rows,
        ["Total", "", "", "", "=SUM(E{first}:E{last})", "=SUM(F{first}:F{last})"],
        3, 6, [5, 6], pairs, "Chart data - Freight by Carrier", "Carrier", "Freight USD")


def make_pie_stock(n):
    w = WORLD
    combos = _slice([(s, wh) for s in w.skus for wh, _ in WAREHOUSES], n)
    rows, pairs = [], []
    for s, wh in combos:
        oh = w.stock[(s["code"], wh)][0]
        rows.append([s["code"], s["desc"], s["cat"], wh, str(oh), num(s["cost"]), "=E{r}*F{r}"])
        pairs.append((s["cat"], oh * s["cost"]))
    return _pie_sheet(
        "Stock Share", "Stock Analysis - Inventory Value by Category",
        f"As at {w.today:%d %b %Y} - {len(rows)} stock lines - The chart shows each category's share of value",
        ["SKU", "Description", "Category", "Warehouse", "On Hand", "Unit Cost", "Stock Value USD"], rows,
        ["Total", "", "", "", "=SUM(E{first}:E{last})", "", "=SUM(G{first}:G{last})"],
        3, 7, [5], pairs, "Chart data - Stock Value by Category", "Category", "Value USD")


def make_pie_status(n):
    pos, best = None, 0
    for _ in range(30):                              # a pie needs several slices: use the newest orders
        end = len(WORLD.pos) - random.randint(0, 4)
        cand = WORLD.pos[max(0, end - n):end]
        kinds = len({p["status"] for p in cand})
        if kinds > best:
            pos, best = cand, kinds
        if best >= 3:
            break
    rows = [[p["no"], p["sup"]["name"], dstr(p["order"]), str(p["qty"]), p["status"]] for p in pos]
    pairs = [(p["status"], 1) for p in pos]
    return _pie_sheet(
        "Order Pipeline", "Order Pipeline - Purchase Orders by Status",
        f"{len(pos)} purchase orders - The chart shows how many orders are in each stage",
        ["PO Number", "Supplier", "Order Date", "Qty", "Status"], rows,
        ["Total", "", "", "=SUM(D{first}:D{last})", ""],
        5, None, [4], pairs, "Chart data - Orders by Status", "Status", "Orders")


def make_pie_returns(n):
    g = _slice(WORLD.returns, n)
    rows = [[x["no"], dstr(x["date"]), x["po"]["no"], x["po"]["sup"]["name"], x["po"]["sku"]["code"],
             str(x["qty"]), num(x["po"]["cost"]), "=F{r}*G{r}", x["reason"]] for x in g]
    pairs = [(x["reason"], x["qty"] * x["po"]["cost"]) for x in g]
    return _pie_sheet(
        "Returns Share", "Returns Analysis - Credit Value by Reason",
        f"{len(g)} return and claim requests - The chart shows which problems cost the most",
        ["RMA No", "Date Raised", "PO Number", "Supplier", "SKU", "Qty Returned", "Unit Cost", "Credit USD",
         "Reason"], rows,
        ["Total", "", "", "", "", "=SUM(F{first}:F{last})", "", "=SUM(H{first}:H{last})", ""],
        9, 8, [6], pairs, "Chart data - Credit by Reason", "Reason", "Credit USD")


TABLE_MAKERS = [make_inventory, make_po, make_shipments, make_scorecard, make_demand, make_costs,
                make_grn, make_customs, make_returns, make_utilisation]
PIE_MAKERS = [make_pie_spend, make_pie_freight, make_pie_stock, make_pie_status, make_pie_returns]
TEMPLATES = TABLE_MAKERS + PIE_MAKERS

# --------------------------------------------------------------------------- keyboard layout (typos)
KEY_ROWS = ["1234567890", "qwertyuiop", "asdfghjkl", "zxcvbnm"]


def neighbour(ch):
    low = ch.lower()
    for row in KEY_ROWS:
        i = row.find(low)
        if i >= 0:
            opts = ([row[i - 1]] if i > 0 else []) + ([row[i + 1]] if i < len(row) - 1 else [])
            c = random.choice(opts)
            return c.upper() if ch.isupper() else c
    return None


# --------------------------------------------------------------------------- the bot
class Human:
    def __init__(self, ctx, deadline, speed, rows_range, show_cursor=True, resize=True, record=False,
                 charts=True, center=True, pointer_scale=1.25):
        self.ctx, self.deadline, self.speed, self.rows_range = ctx, deadline, speed, rows_range
        self.show_cursor, self.resize, self.record = show_cursor, resize, record
        self.charts, self.center = charts, center
        self.pointer_scale = pointer_scale
        self.rhythm = 1.0
        self.warned = set()
        self.dumped = set()
        self.min_rows = 50                       # every sheet gets at least this many rows
        self.rec_index = 0
        self.stamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
        self.widths = []          # per-column pixel widths of the active sheet (default 64)
        self.page = self.frame = self.nb_sel = None
        self.mx, self.my = 640, 360
        self.active_tpl = None
        self.x0, self.y0, self.w, self.h = GRID_X0, 196, 1280, 720
        self.vis_rows, self.vis_cols = 22, 18
        self.fb_ready = False

    # ---- utility
    def log(self, msg):
        print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)

    def check(self):
        if STOP_FILE.exists():
            self.log("Stop requested from the control panel - finishing up.")
            raise TimeUp()
        if time.time() >= self.deadline:
            raise TimeUp()

    def pause(self, a, b):
        time.sleep(random.uniform(a, b) * self.speed)

    @property
    def kb(self):
        return self.page.keyboard

    # ---- finding Excel's grid (it may live inside an iframe)
    def find_grid(self):
        for pg in reversed(self.ctx.pages):
            if pg.is_closed():
                continue
            for fr in pg.frames:
                for sel in NAME_BOX_SELECTORS:
                    try:
                        loc = fr.locator(sel)
                        if loc.count() and loc.first.is_visible():
                            return pg, fr, sel
                    except PWError:
                        pass
        return None

    def dismiss_popups(self):
        rx = re.compile(r"^(Got it|Not now|Maybe later|Skip|No thanks)$", re.I)
        for pg in self.ctx.pages:
            for fr in pg.frames:
                try:
                    b = fr.get_by_role("button", name=rx)
                    if b.count() and b.first.is_visible():
                        b.first.click(timeout=1500)
                except PWError:
                    pass

    def wait_for_grid(self, timeout):
        end = time.time() + timeout
        while time.time() < end:
            found = self.find_grid()
            if found:
                self.page, self.frame, self.nb_sel = found
                time.sleep(2)
                self.dismiss_popups()
                self.calibrate()
                self.setup_formula_bar()
                return True
            self.dismiss_popups()
            time.sleep(1.5)
        return False

    def calibrate(self):
        """Works out where the grid is on screen for the current window size."""
        try:
            self.w, self.h = self.page.evaluate("() => [window.innerWidth, window.innerHeight]")
            box = self.frame.locator(self.nb_sel).first.bounding_box()
            if box:
                self.y0 = box["y"] + box["height"] / 2 + A1_BELOW_NAMEBOX
            self.x0 = GRID_X0
            self.vis_rows = max(5, int((self.h - self.y0 - 70) // ROW_H))
            self.vis_cols = max(5, int((self.w - self.x0 - 40) // COL_W))
            self.log(f"Window {self.w}x{self.h}, grid starts at y={self.y0:.0f}, "
                     f"~{self.vis_rows} rows x {self.vis_cols} cols visible")
        except PWError:
            pass

    def col_width(self, col):
        return self.widths[col - 1] if col - 1 < len(self.widths) else COL_W

    def cell_xy(self, col, row):
        left = self.x0 - COL_W / 2
        x = left + sum(self.col_width(c) for c in range(1, col)) + self.col_width(col) / 2
        return x, self.y0 + (row - 1) * ROW_H

    def setup_formula_bar(self):
        """Finds the formula bar so we can check that typed text really arrived."""
        self.fb_ready = False
        try:
            info = self.frame.evaluate(JS_FORMULA_BAR)
        except PWError:
            info = None
        if info:
            self.fb_ready = True
            self.log(f"Typing check enabled (formula bar: {info})")
        else:
            self.log("Formula bar not found - typing check disabled")

    def read_formula_bar(self):
        try:
            loc = self.frame.locator('[data-hb-fb="1"]').first
            try:
                v = loc.input_value(timeout=1500)
            except PWError:
                v = loc.inner_text(timeout=1500)
            return v.replace("\u200b", "").replace("\xa0", " ")
        except PWError:
            return None

    def save_video(self, vid):
        """Gives a finished page's video a readable name (the page must already be closed)."""
        if not vid:
            return
        try:
            self.rec_index += 1
            dest = REC_DIR / f"{self.stamp}_workbook{self.rec_index:02d}.webm"
            vid.save_as(str(dest))
            vid.delete()
            self.log(f"Saved recording: {dest.name}")
        except Exception as e:                       # never let a video problem stop the run
            self.log(f"(could not save recording: {e})")

    def rotate_page(self):
        """Fresh tab per workbook, so every workbook gets its own video file."""
        old_vid = self.page.video if self.page else None
        new = self.ctx.new_page()
        for pg in list(self.ctx.pages):
            if pg is not new and not pg.is_closed():
                try:
                    pg.close()
                except PWError:
                    pass
        self.page = new
        self.save_video(old_vid)

    def open_workbook(self):
        """Opens a brand-new blank workbook and waits for the grid."""
        self.log("Opening a new blank workbook...")
        if self.record and self.page and not self.page.is_closed():
            self.rotate_page()
        for pg in list(self.ctx.pages):
            try:
                pg.goto("about:blank")      # so an old workbook can't be mistaken for the new one
            except PWError:
                pass
        page = next((p for p in self.ctx.pages if not p.is_closed()), None) or self.ctx.new_page()
        page.goto(NEW_WORKBOOK_URL, wait_until="domcontentloaded")
        ok = self.wait_for_grid(90)
        if not ok:
            self.log("excel.new did not work, trying the Excel home page...")
            page.goto(HOME_URL, wait_until="domcontentloaded")
            time.sleep(4)
            try:
                page.get_by_text(re.compile(r"blank workbook", re.I)).first.click(timeout=8000)
            except PWError:
                self.log("Couldn't find the 'Blank workbook' tile. Please click it yourself - waiting.")
            ok = self.wait_for_grid(180)
        if not ok:
            raise SystemExit("Could not reach an Excel grid. Check you are signed in, then retry.")
        for p in list(self.ctx.pages):       # keep only the workbook tab
            if p is not self.page and not p.is_closed():
                p.close()
        self.mx, self.my = self.w / 2, self.h / 2
        self.widths = []
        self.show(self.mx, self.my)
        self.pause(1.5, 3)

    # ---- mouse
    def cursor_kind(self, x, y):
        """Which pointer Excel would show here: cross over cells, arrows over the headers, I-beam over text boxes."""
        left = self.x0 - COL_W / 2                      # left edge of column A
        nb_y = self.y0 - A1_BELOW_NAMEBOX               # Name Box / formula bar row
        if abs(y - nb_y) <= 13 and (x < 130 or x > 235):
            return "ibeam"
        bottom = self.h - 75                            # above the sheet tabs and scroll bar
        if y >= self.y0 - 10 and y <= bottom:
            if x < left:
                return "right"                          # row numbers
            if x <= self.w - 20:
                return "cross"                          # the cells themselves
        elif self.y0 - 30 <= y < self.y0 - 10 and x >= left:
            edge = left
            for c in range(1, 40):
                edge += self.col_width(c)
                if abs(x - edge) <= 4:
                    return "resize"                     # on a column border
            return "down"                               # column letters
        return "arrow"

    def show(self, x, y, click=False, kind=None):
        """Draws the fake on-screen pointer (Playwright's own mouse is invisible in recordings)."""
        if self.show_cursor and self.page:
            try:
                self.page.evaluate(JS_CURSOR, [x, y, click, kind or self.cursor_kind(x, y),
                                               self.pointer_scale])
            except PWError:
                pass

    def move_to(self, x, y, precise=False):
        if not precise:
            x += random.uniform(-2, 2)
            y += random.uniform(-2, 2)
        sx, sy = self.mx, self.my
        dist = math.hypot(x - sx, y - sy)
        if dist < 2:
            return
        if not precise and dist > 260 and random.random() < 0.35:
            ux, uy = (x - sx) / dist, (y - sy) / dist        # overshoot a little, then settle back
            over = dist * random.uniform(0.04, 0.12)
            self._glide(sx, sy, x + ux * over, y + uy * over, dist)
            self.pause(0.05, 0.18)
            self._glide(self.mx, self.my, x, y, over, wobble=0.0)
        else:
            self._glide(sx, sy, x, y, dist)
        self.mx, self.my = x, y

    def _glide(self, sx, sy, x, y, dist, wobble=1.0):
        """One smooth hand movement: curved path, minimum-jerk speed, a little tremor."""
        dist = max(dist, 1.0)
        duration = min(0.85, max(0.12, 0.16 + dist / 1100)) * random.uniform(0.85, 1.2)
        steps = max(10, int(duration / 0.011))
        bend = random.uniform(-0.18, 0.18) * dist * wobble
        nx, ny = -(y - sy) / dist, (x - sx) / dist            # unit normal to the straight line
        cx, cy = (sx + x) / 2 + nx * bend, (sy + y) / 2 + ny * bend
        for i in range(1, steps + 1):
            t = i / steps
            e = 10 * t ** 3 - 15 * t ** 4 + 6 * t ** 5        # slow start, fast middle, slow finish
            bx = (1 - e) ** 2 * sx + 2 * (1 - e) * e * cx + e * e * x
            by = (1 - e) ** 2 * sy + 2 * (1 - e) * e * cy + e * e * y
            tremor = (1 - t) * 0.6 * wobble
            bx += random.gauss(0, tremor)
            by += random.gauss(0, tremor)
            self.page.mouse.move(bx, by)
            self.show(bx, by)
            time.sleep(random.uniform(0.002, 0.007))
        self.mx, self.my = x, y

    def click(self, x, y):
        self.move_to(x, y)
        self.pause(0.05, 0.2)
        self.show(self.mx, self.my, click=True)
        self.page.mouse.click(self.mx, self.my, delay=random.uniform(40, 120))

    def click_locator(self, loc):
        box = loc.bounding_box()
        if box:
            self.click(box["x"] + box["width"] * random.uniform(0.25, 0.75),
                       box["y"] + box["height"] * random.uniform(0.3, 0.7))
        else:
            loc.click()

    def wander(self):
        self.move_to(random.uniform(150, self.w - 150), random.uniform(self.y0, self.h - 100))
        self.pause(0.3, 1.5)

    def scroll_browse(self):
        self.move_to(random.uniform(self.w * 0.25, self.w * 0.6),
                     random.uniform(self.y0 + 100, self.y0 + 250))
        total = 0
        for _ in range(random.randint(2, 5)):
            d = random.choice([100, 150, 200, 300])
            self.page.mouse.wheel(0, d)
            total += d
            self.pause(0.3, 1.2)
        self.pause(1, 3)
        self.page.mouse.wheel(0, -total)
        self.pause(0.5, 1.2)

    def idle_browse(self, lo, hi):
        end = time.time() + random.uniform(lo, hi)
        while time.time() < end:
            self.check()
            random.choice([self.wander, self.wander, self.scroll_browse,
                           lambda: self.pause(2, 6)])()

    # ---- keyboard
    def char_delay(self, ch):
        """About 5 characters a second on average (roughly 55 words a minute), in bursts, with the odd stop."""
        self.rhythm = min(1.35, max(0.72, self.rhythm + random.gauss(0, 0.07) + 0.12 * (1 - self.rhythm)))
        d = random.lognormvariate(math.log(0.185), 0.36) * self.rhythm
        if ch == " ":
            d += random.uniform(0.04, 0.18)               # gap between words
        elif ch in ".,/-:":
            d *= 1.3
        elif ch.isdigit():
            d *= 0.88
        elif ch.isupper():
            d *= 1.2                                      # shift key
        if random.random() < 0.04:
            d += random.uniform(0.4, 1.3)                 # stops to think / looks back at the source
        return min(d, 1.8) * self.speed

    def type_text(self, text, typo_prob=0.0):
        i = 0
        while i < len(text):
            ch = text[i]
            wrong = neighbour(ch) if (typo_prob and random.random() < typo_prob) else None
            if wrong:
                self.kb.type(wrong)
                time.sleep(self.char_delay(ch))
                extra = 0
                if i + 1 < len(text) and random.random() < 0.4:
                    self.kb.type(text[i + 1])
                    extra = 1
                    time.sleep(self.char_delay(ch))
                self.pause(0.3, 0.9)                       # "notices" the mistake
                for _ in range(1 + extra):
                    self.kb.press("Backspace")
                    self.pause(0.1, 0.25)
                self.pause(0.1, 0.3)
            self.kb.type(ch)
            time.sleep(self.char_delay(ch))
            i += 1

    def type_cell(self, text, typo_prob=0.0):
        """Types into the current cell, then checks the formula bar and redoes the cell if keys were dropped."""
        self.type_text(text, typo_prob)
        if not self.fb_ready:
            return
        for attempt in range(3):
            self.pause(0.4, 0.8)
            got = self.read_formula_bar()
            if got is None or got.strip() == text.strip():
                return
            self.log(f"  keys were dropped (got '{got}', wanted '{text}') - redoing the cell")
            self.pause(0.5, 1.2)
            self.kb.press("Escape")                    # cancel the half-typed entry
            self.pause(0.8 + attempt * 0.6, 1.4 + attempt * 0.6)
            self.type_text(text)

    # ---- navigation
    def current_address(self):
        try:
            nb = self.frame.locator(self.nb_sel).first
            try:
                v = nb.input_value(timeout=2000)
            except PWError:
                v = nb.inner_text(timeout=2000)
            return v.strip().upper()
        except PWError:
            return ""

    def goto_cell(self, a):
        """Reliable jump via the Name Box (typed at human speed)."""
        self.click_locator(self.frame.locator(self.nb_sel).first)
        self.pause(0.15, 0.4)
        self.kb.press("Control+A")
        self.type_text(a)
        self.pause(0.1, 0.3)
        self.kb.press("Enter")
        self.pause(0.3, 0.6)

    def go_to(self, a):
        parsed = parse_addr(a)
        if self.current_address() == a and random.random() < 0.7:
            return
        if parsed and parsed[1] <= self.vis_rows and self.cell_xy(*parsed)[0] < self.w - 60 \
                and random.random() < 0.6:
            self.click(*self.cell_xy(*parsed))
            self.pause(0.1, 0.3)
            if self.current_address() == a:
                return
        self.goto_cell(a)

    # ---- sheet handling
    def sheet_tabs(self):
        loc = self.frame.get_by_text(re.compile(r"^Sheet\d+$"))
        tabs = []
        for i in range(loc.count()):
            try:
                if loc.nth(i).is_visible():
                    tabs.append(loc.nth(i))
            except PWError:
                pass
        return tabs

    def add_sheet(self):
        self.widths = []
        before = len(self.sheet_tabs())
        try:
            btn = self.frame.get_by_role("button", name=re.compile(r"add sheet|new sheet", re.I))
            if btn.count():
                self.click_locator(btn.first)
        except PWError:
            pass
        self.pause(1.2, 2.2)
        if len(self.sheet_tabs()) <= before:
            self.kb.press("Shift+F11")
            self.pause(1.2, 2.2)
        self.goto_cell("A1")

    def switch_sheet(self, sheets):
        tabs = self.sheet_tabs()
        if len(tabs) < 2:
            return
        idx = random.randrange(len(tabs))
        self.click_locator(tabs[idx])
        self.pause(0.8, 1.8)
        self.active_tpl = sheets[idx] if len(tabs) == len(sheets) else None
        self.widths = (self.active_tpl or {}).get("widths", [])

    # ---- filling
    def type_row(self, cells, r, first, last):
        for j, c in enumerate(cells):
            if c:
                text = (c.replace("{r}", str(r)).replace("{first}", str(first))
                        .replace("{last}", str(last)))
                if text.startswith("="):
                    prob = 0.004
                elif re.fullmatch(r"[\d.\-]+", text):
                    prob = 0.008
                else:
                    prob = 0.025
                self.type_cell(text, typo_prob=prob)
            self.pause(0.3, 0.9)
            self.kb.press("Tab" if j < len(cells) - 1 else "Enter")
            self.pause(0.8, 1.6)       # Excel Online lags: let it settle before the next cell

    def fill_sheet(self, tpl):
        n = len(tpl["rows"])
        hdr, first, last = tpl["header_row"], tpl["first"], tpl["last"]
        ncol = len(tpl["headers"])
        self.log(f"Filling '{tpl['name']}' with {n} rows")
        self.widths = []
        self.click(*self.cell_xy(1, 1))          # make sure the grid has keyboard focus
        self.pause(0.8, 1.6)
        if self.current_address() != "A1":
            self.goto_cell("A1")
        self.type_row([tpl["title"]], 1, first, last)
        self.type_row([tpl["subtitle"]], 2, first, last)
        self.go_to(f"A{hdr}")
        self.type_row(tpl["headers"], hdr, first, last)
        for idx, row in enumerate(tpl["rows"]):
            self.check()
            r = first + idx
            self.go_to(f"A{r}")
            self.type_row(row, r, first, last)
            x = random.random()
            if x < 0.12:
                self.wander()
            elif x < 0.17:
                self.scroll_browse()
            elif x < 0.23:
                self.pause(3, 12)               # stops to "look at the numbers"
            self.pause(0.4, 2.0)
        self.go_to(f"A{last + 1}")
        self.type_row(tpl["footer"], last + 1, first, last)
        self.goto_cell(f"A{last + 1}:{col_letter(ncol)}{last + 1}")   # bold totals row
        self.kb.press("Control+B")
        self.pause(0.5, 1)
        if self.resize:
            self.pause(1, 2.5)
            self.resize_columns(tpl)
        self.style_headings(tpl)
        if tpl.get("summary"):
            self.fill_summary(tpl)
            if self.charts:
                self.create_pie_chart(tpl)

    # ---- ribbon helpers: Excel's buttons are found by their accessible names
    def find_ui(self, pattern, roles=("button", "menuitem", "option", "radio", "tab")):
        rx = re.compile(pattern, re.I)
        for fr in self.page.frames:
            for role in roles:
                try:
                    loc = fr.get_by_role(role, name=rx)
                    for i in range(min(loc.count(), 8)):
                        e = loc.nth(i)
                        if e.is_visible():
                            return e
                except PWError:
                    pass
        return None

    def click_ui(self, pattern, roles=("button", "menuitem", "option", "radio", "tab"), wait=4.0):
        end = time.time() + wait
        while True:
            e = self.find_ui(pattern, roles)
            if e is not None:
                try:
                    self.click_locator(e)
                    self.pause(0.5, 1.1)
                    return True
                except PWError:
                    pass
            if time.time() >= end:
                return False
            time.sleep(0.4)

    def dump_ribbon(self, label=""):
        """Writes the names of every visible button to ribbon_names.txt (for fixing selectors)."""
        names = set()
        for fr in self.page.frames:
            try:
                names.update(fr.evaluate(JS_NAMES))
            except PWError:
                pass
        try:
            with open(HERE / "ribbon_names.txt", "a", encoding="utf-8") as f:
                f.write(f"\n=== {label} ({datetime.now():%H:%M:%S}) ===\n")
                f.write("\n".join(sorted(names)) + "\n")
        except OSError:
            pass

    def ui_missing(self, name):
        if name in self.warned:
            return
        self.warned.add(name)
        self.log(f"Could not find the '{name}' button - skipping it (button names saved to ribbon_names.txt)")
        self.dump_ribbon(f"missing: {name}")

    def merge_center(self):
        pat = r"^merge (&|and) center$"
        if self.click_ui(pat, ("button", "menuitem"), wait=1.5):
            return True
        if self.click_ui(r"^merge", ("button",), wait=1.5):            # the Merge dropdown
            if self.click_ui(pat, ("menuitem", "button", "option"), wait=2.5):
                return True
            self.kb.press("Escape")
        self.ui_missing("Merge & Center")
        return False

    def center_selection(self):
        pat = r"^(align )?center( align)?$"
        if self.click_ui(pat, ("button", "menuitem"), wait=1.5):
            return True
        if self.click_ui(r"^(horizontal )?alignment( options)?$|^align left$|^left align$", ("button",), wait=1.5):
            if self.click_ui(pat, ("menuitem", "button", "option"), wait=2.5):
                return True
            self.kb.press("Escape")
        self.ui_missing("Center")
        return False

    def style_headings(self, tpl):
        """Bold title and headings; title lines merged and centred across the table; headings centred."""
        hdr, ncol = tpl["header_row"], len(tpl["headers"])

        def span(text):                      # how many columns the title needs to show in full
            need, k = len(text) * 7.3 + 16, ncol
            while k < 26 and sum(self.col_width(c) for c in range(1, k + 1)) < need:
                k += 1
            return k

        self.goto_cell(f"A1:{col_letter(span(tpl['title']))}1")
        self.kb.press("Control+B")
        self.pause(0.4, 0.9)
        if self.center and not self.merge_center():
            self.center_selection()
        self.goto_cell(f"A2:{col_letter(span(tpl['subtitle']))}2")
        if self.center and not self.merge_center():
            self.center_selection()
        self.goto_cell(f"A{hdr}:{col_letter(ncol)}{hdr}")
        self.kb.press("Control+B")
        self.pause(0.4, 0.9)
        if self.center:
            self.center_selection()
        self.go_to("A1")

    def select_range(self, c1, r1, c2, r2):
        """Drags across the cells with the pointer when they are on screen, else types the range."""
        rng = f"{col_letter(c1)}{r1}:{col_letter(c2)}{r2}"
        x1, y1 = self.cell_xy(c1, r1)
        x2, y2 = self.cell_xy(c2, r2)
        if x2 < self.w - 40 and y2 < self.h - 90 and random.random() < 0.85:
            self.move_to(x1, y1, precise=True)
            self.pause(0.2, 0.5)
            self.page.mouse.down()
            try:
                steps = max(10, int(math.hypot(x2 - x1, y2 - y1) / 8))
                for i in range(1, steps + 1):
                    t = i / steps
                    px, py = x1 + (x2 - x1) * t, y1 + (y2 - y1) * t
                    self.page.mouse.move(px, py)
                    self.show(px, py)
                    time.sleep(random.uniform(0.012, 0.03))
            finally:
                self.page.mouse.up()
            self.mx, self.my = x2, y2
            self.pause(0.5, 1.0)
            if parse_addr(self.current_address()) == (c1, r1):
                return
            self.log("Drag selection missed - selecting the range by typing it instead")
        self.goto_cell(rng)

    def diagnose(self):
        """Saves the names of the ribbon buttons Excel shows, so selectors can be checked."""
        self.open_workbook()
        self.dump_ribbon("Home tab")
        if self.click_ui(r"^insert$", ("tab",), wait=3):
            self.pause(1, 2)
            self.dump_ribbon("Insert tab")
            if self.click_ui(r"insert pie or doughnut", ("button", "menuitem"), wait=3):
                self.pause(1, 2)
                self.dump_ribbon("Pie gallery open")
                self.kb.press("Escape")
        self.log("Saved the button names to ribbon_names.txt")

    def estimate_widths(self, tpl):
        widths = []
        for j, head in enumerate(tpl["headers"]):
            lens = [len(head) + 1]
            for row in tpl["rows"] + [tpl["footer"]]:
                cell = row[j] if j < len(row) else ""
                if cell.startswith("="):
                    lens.append(9)
                elif re.fullmatch(r"\d{4}-\d\d-\d\d", cell):
                    lens.append(10)
                else:
                    lens.append(len(cell))
            widths.append(min(240, max(COL_W, int(max(lens) * 7.2 + 16))))
        return widths

    def widen_columns(self, targets):
        """targets = {column number: wanted pixel width}. Drags the borders right to left."""
        hy = self.y0 - ROW_H                       # centre of the column-letter header row
        left = self.x0 - COL_W / 2
        for col in sorted(targets, reverse=True):
            cur = self.col_width(col)
            delta = targets[col] - cur
            if delta < 6:
                continue
            bx = left + sum(self.col_width(c) for c in range(1, col + 1))
            if bx + delta > self.w - 40:            # border not on screen: leave this column alone
                continue
            self.move_to(bx, hy, precise=True)
            self.pause(0.25, 0.5)
            self.page.mouse.down()
            try:
                steps = max(8, int(delta / 6))
                for i in range(1, steps + 1):
                    px = bx + delta * i / steps
                    self.page.mouse.move(px, hy)
                    self.show(px, hy, kind="resize")
                    time.sleep(random.uniform(0.01, 0.025))
            finally:
                self.page.mouse.up()
            self.mx, self.my = bx + delta, hy
            while len(self.widths) < col:
                self.widths.append(COL_W)
            self.widths[col - 1] = cur + delta
            self.pause(0.3, 0.8)

    def resize_columns(self, tpl):
        """Widens the table's columns, like a person who sees cut-off text."""
        self.log("Widening columns")
        targets = {i + 1: w for i, w in enumerate(self.estimate_widths(tpl)) if w - COL_W >= 6}
        self.widen_columns(targets)
        tpl["widths"] = list(self.widths)
        self.go_to("A1")

    def fill_summary(self, tpl):
        """Types the small chart-data table (live SUMIF / COUNTIF formulas) to the right of the list."""
        sm = tpl["summary"]
        hdr, first, last = tpl["header_row"], tpl["first"], tpl["last"]
        sc = len(tpl["headers"]) + 2
        tpl["sum_col"] = sc
        LC, VC, SC = col_letter(sc), col_letter(sc + 1), col_letter(sc + 2)
        dl = col_letter(sm["label_col"])
        dv = col_letter(sm["value_col"]) if sm["value_col"] else None
        k = len(sm["labels"])
        self.log(f"Building the chart data table ({k} categories)")
        self.go_to(addr(sc, hdr - 1))
        self.type_row([sm["title"]], hdr - 1, first, last)
        self.go_to(addr(sc, hdr))
        self.type_row(sm["headers"], hdr, first, last)
        for i, label in enumerate(sm["labels"]):
            self.check()
            r = hdr + 1 + i
            if dv:
                val = f"=SUMIF(${dl}${first}:${dl}${last},{LC}{r},${dv}${first}:${dv}${last})"
            else:
                val = f"=COUNTIF(${dl}${first}:${dl}${last},{LC}{r})"
            share = f"=ROUND({VC}{r}/SUM({VC}${hdr + 1}:{VC}${hdr + k})*100,1)"
            self.go_to(addr(sc, r))
            self.type_row([label, val, share], r, first, last)
            self.pause(0.3, 1.0)
        tr = hdr + k + 1
        self.go_to(addr(sc, tr))
        self.type_row(["Total", f"=SUM({VC}{hdr + 1}:{VC}{hdr + k})", f"=SUM({SC}{hdr + 1}:{SC}{hdr + k})"],
                      tr, first, last)
        for rng in (f"{LC}{hdr - 1}", f"{LC}{hdr}:{SC}{hdr}", f"{LC}{tr}:{SC}{tr}"):     # bold
            self.goto_cell(rng)
            self.kb.press("Control+B")
            self.pause(0.4, 0.9)
        if self.center:
            self.goto_cell(f"{LC}{hdr}:{SC}{hdr}")
            self.center_selection()
        if self.resize:
            self.go_to("A1")
            longest = max([len(sm["headers"][0]), len("Total")] + [len(x) for x in sm["labels"]])
            self.widen_columns({
                sc: max(COL_W, min(240, int(longest * 7.2 + 16))),
                sc + 1: max(COL_W, int((len(sm["headers"][1]) + 2) * 7.2 + 16)),
                sc + 2: COL_W + 12})
            tpl["widths"] = list(self.widths)
        self.go_to("A1")

    # ---- charts
    def chart_state(self):
        """(how many chart-like objects are on the sheet, bounding box of the main one)."""
        n, box = 0, None
        for fr in self.page.frames:
            try:
                res = fr.evaluate(JS_CHARTS)
            except PWError:
                continue
            if res and res.get("n"):
                n += res["n"]
                box = box or res.get("box")
        return n, box

    def snap(self, label):
        """Saves a screenshot to ./debug so a failed step can be looked at."""
        try:
            d = HERE / "debug"
            d.mkdir(exist_ok=True)
            self.page.screenshot(path=str(d / f"{datetime.now():%H-%M-%S}_{label}.png"), timeout=5000)
        except Exception:
            pass

    def dump_once(self, label):
        if label not in self.dumped:
            self.dumped.add(label)
            self.dump_ribbon(label)

    def _pie_via_ribbon(self):
        if not self.click_ui(r"^insert$", ("tab",), wait=3):
            return False
        self.pause(0.8, 1.6)
        self.dump_once("Insert tab")
        self.click_ui(r"pie or doughnut", ("button", "menuitem"), wait=2.0)      # opens the gallery (if it exists)
        return self.click_ui(PIE_ITEM, ("menuitem", "button", "option", "radio"), wait=3)

    def _pie_via_chart_menu(self):
        self.click_ui(r"^insert$", ("tab",), wait=2)
        for pat in (r"^(?!recommended)(insert )?(all )?charts?$", r"^insert (a )?chart"):
            if self.click_ui(pat, ("button", "menuitem"), wait=1.5):
                if self.click_ui(PIE_ITEM, ("menuitem", "button", "option", "radio"), wait=2.5):
                    return True
                self.kb.press("Escape")
        return False

    def _pie_via_search(self):
        self.kb.press("Alt+q")                      # focuses "Search for tools, help, and more"
        self.pause(0.6, 1.2)
        self.type_text("pie chart")
        self.pause(1.5, 2.5)
        if self.click_ui(PIE_ITEM, ("menuitem", "option", "button", "listitem", "link"), wait=3):
            return True
        if self.click_ui(r"insert pie", ("menuitem", "option", "button", "listitem", "link"), wait=1.5):
            return self.click_ui(PIE_ITEM, ("menuitem", "button", "option", "radio"), wait=2.5)
        self.kb.press("Escape")
        return False

    def insert_pie(self):
        """Tries three ways to insert a pie chart and only stops when a new chart is really there."""
        before, _ = self.chart_state()
        for name, attempt in (("the Insert tab", self._pie_via_ribbon),
                              ("the Charts menu", self._pie_via_chart_menu),
                              ("the search box", self._pie_via_search)):
            try:
                clicked = attempt()
            except PWError:
                clicked = False
            if not clicked:
                self.log(f"  could not find the pie option via {name}")
                self.snap("pie_not_found")
                self.dump_ribbon(f"pie not found via {name}")
                self.kb.press("Escape")
                continue
            self.pause(2.0, 3.5)
            after, _ = self.chart_state()
            if after > before or self.find_ui(r"chart", ("tab",)) is not None:
                self.log(f"Pie chart inserted (via {name})")
                return True
            self.log(f"  clicked Pie via {name} but no chart appeared - trying another way")
            self.snap("pie_clicked_no_chart")
            self.kb.press("Escape")
        return False

    def place_chart(self, tpl):
        """Drags the new chart into the empty space under the chart-data table."""
        n, box = self.chart_state()
        if not box:
            self.log("  (could not locate the chart on screen, leaving it where Excel put it)")
            return
        sm_rows = len(tpl["summary"]["labels"])
        tx, ty = self.cell_xy(tpl["sum_col"], tpl["header_row"] + sm_rows + 4)
        tx = min(tx - 30, self.w - box["w"] - 30)
        ty = min(ty - 10, self.h - box["h"] - 90)
        dx, dy = tx - box["x"], ty - box["y"]
        if abs(dx) + abs(dy) < 25:
            return
        gx, gy = box["x"] + 14, box["y"] + 14       # blank corner: away from the pie and the title
        self.move_to(gx, gy, precise=True)
        self.pause(0.4, 0.9)
        self.page.mouse.down()
        try:
            steps = max(15, int(math.hypot(dx, dy) / 10))
            for i in range(1, steps + 1):
                t = i / steps
                t = t * t * (3 - 2 * t)
                px, py = gx + dx * t, gy + dy * t
                self.page.mouse.move(px, py)
                self.show(px, py)
                time.sleep(random.uniform(0.01, 0.03))
        finally:
            self.page.mouse.up()
        self.mx, self.my = gx + dx, gy + dy
        self.pause(0.8, 1.5)

    def create_pie_chart(self, tpl):
        """Selects the chart-data table, then inserts a pie chart with the pointer visibly doing it."""
        sm, hdr = tpl["summary"], tpl["header_row"]
        sc, k = tpl["sum_col"], len(tpl["summary"]["labels"])
        self.log("Creating the pie chart")
        self.go_to("A1")
        self.select_range(sc, hdr, sc + 1, hdr + k)
        self.pause(0.6, 1.4)
        if not self.insert_pie():
            self.log("The pie chart could not be created. Please send ribbon_names.txt and the ./debug pictures.")
            self.snap("pie_failed")
            self.click_ui(r"^home$", ("tab",), wait=2)
            return False
        self.pause(1.0, 2.0)
        self.place_chart(tpl)
        self.click(*self.cell_xy(1, hdr - 1))       # click away to deselect the chart
        self.pause(0.8, 1.6)
        self.click_ui(r"^home$", ("tab",), wait=2)
        self.pause(0.5, 1.0)
        return True

    def edit_cell(self, tpl):
        """Revises a number in a filled sheet, like someone updating a figure."""
        if not tpl or not tpl.get("edit_cols"):
            return
        idx = random.randrange(len(tpl["rows"]))
        col = random.choice(tpl["edit_cols"])
        try:
            old = float(tpl["rows"][idx][col - 1])
        except ValueError:
            return
        new = str(max(1, int(old * random.uniform(0.8, 1.25))))
        self.go_to(addr(col, tpl["first"] + idx))
        self.pause(0.5, 1.5)
        self.type_cell(new, 0.01)
        self.kb.press("Enter")
        tpl["rows"][idx][col - 1] = new
        self.pause(1, 3)

    # ---- sessions
    def rows(self):
        lo = max(self.rows_range[0], self.min_rows)
        return random.randint(lo, max(self.rows_range[1], lo))

    def run_per_template(self):
        new_world()
        makers = random.sample(TABLE_MAKERS, 3) + random.sample(PIE_MAKERS, 1)
        random.shuffle(makers)
        for maker in makers:
            self.check()
            self.open_workbook()
            self.fill_sheet(maker(self.rows()))
            self.idle_browse(20, 60)

    def run_single_workbook(self):
        new_world()
        self.open_workbook()
        sheets = []
        makers = random.sample(TABLE_MAKERS, random.randint(2, 3)) + random.sample(PIE_MAKERS, 1)
        random.shuffle(makers)
        for i, maker in enumerate(makers):
            self.check()
            if i:
                self.add_sheet()
            tpl = maker(self.rows())
            self.fill_sheet(tpl)
            sheets.append(tpl)
            self.idle_browse(10, 30)
        self.log("Reviewing sheets...")
        end = time.time() + random.uniform(90, 240)
        while time.time() < end:
            self.check()
            random.choice([lambda: self.switch_sheet(sheets), lambda: self.switch_sheet(sheets),
                           self.scroll_browse, self.wander,
                           lambda: self.edit_cell(self.active_tpl)])()
            self.pause(1, 4)

    def run(self, mode):
        while True:
            self.check()
            m = mode if mode != "mixed" else random.choice(["single", "per-template"])
            (self.run_single_workbook if m == "single" else self.run_per_template)()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hours", type=float, default=4.75, help="4.75 = 4 hours 45 minutes")
    ap.add_argument("--mode", choices=["mixed", "single", "per-template"], default="mixed")
    ap.add_argument("--speed", type=float, default=1.0, help="1.0 normal, 1.5 slower, 0.7 faster")
    ap.add_argument("--rows-min", type=int, default=70)
    ap.add_argument("--rows-max", type=int, default=120)
    ap.add_argument("--test", action="store_true", help="one small table, then stop")
    ap.add_argument("--no-cursor", action="store_true", help="hide the fake on-screen pointer")
    ap.add_argument("--pointer-size", type=float, default=1.25, help="1.0 = real cursor size; bigger shows better in recordings")
    ap.add_argument("--no-resize", action="store_true", help="don't widen the columns")
    ap.add_argument("--headless", action="store_true", help="run with no visible browser window")
    ap.add_argument("--record", action="store_true", help="save a video of each workbook to ./recordings")
    ap.add_argument("--size", default="1920x1080", help="browser size for --headless/--record, e.g. 1600x900")
    ap.add_argument("--no-charts", action="store_true", help="don't create the pie charts")
    ap.add_argument("--no-center", action="store_true", help="don't centre the headings")
    ap.add_argument("--diagnose", action="store_true", help="save the names of Excel's ribbon buttons and stop")
    ap.add_argument("--login", action="store_true", help="open a normal window so you can sign in to Microsoft")
    a = ap.parse_args()

    PROFILE_DIR.mkdir(exist_ok=True)
    STOP_FILE.unlink(missing_ok=True)
    if a.login:
        a.headless = a.record = False
    try:
        width, height = (int(v) for v in a.size.lower().split("x"))
    except ValueError:
        raise SystemExit("--size must look like 1920x1080")
    new_world()
    deadline = time.time() + a.hours * 3600
    with sync_playwright() as p:
        opts = dict(channel="chrome", headless=a.headless, ignore_default_args=["--enable-automation"])
        if a.headless or a.record:                    # fixed size so the video matches the page
            opts["viewport"] = {"width": width, "height": height}
        else:
            opts.update(no_viewport=True, args=["--start-maximized", "--disable-infobars"])
        if a.record:
            REC_DIR.mkdir(exist_ok=True)
            opts.update(record_video_dir=str(REC_DIR / "_tmp"),
                        record_video_size={"width": width, "height": height})
        try:    # sandbox on = no "unsupported flag: --no-sandbox" banner
            ctx = p.chromium.launch_persistent_context(str(PROFILE_DIR), chromium_sandbox=True, **opts)
        except PWError:
            ctx = p.chromium.launch_persistent_context(str(PROFILE_DIR), **opts)
        ctx.on("page", lambda pg: pg.on("dialog", lambda d: d.accept()))
        for pg in ctx.pages:
            pg.on("dialog", lambda d: d.accept())

        if a.login:
            closed = []
            ctx.on("close", lambda *_: closed.append(1))
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.goto(HOME_URL)
            print("Sign in to Microsoft in the window that opened, then close the window.", flush=True)
            try:
                while not closed and not STOP_FILE.exists():
                    ctx.pages[0].wait_for_timeout(500)
            except (PWError, IndexError):
                pass
            try:
                ctx.close()
            except Exception:
                pass
            STOP_FILE.unlink(missing_ok=True)
            print("Sign-in finished. Your session is saved.", flush=True)
            return

        bot = Human(ctx, deadline, a.speed, (a.rows_min, a.rows_max),
                    show_cursor=not a.no_cursor, resize=not a.no_resize, record=a.record,
                    charts=not a.no_charts, center=not a.no_center,
                    pointer_scale=min(3.0, max(0.6, a.pointer_size)))
        try:
            if a.diagnose:
                bot.diagnose()
            elif a.test:
                bot.rows_range, bot.min_rows = (6, 8), 6
                bot.open_workbook()
                bot.fill_sheet(random.choice(TABLE_MAKERS)(8))
                bot.add_sheet()
                bot.fill_sheet(random.choice(PIE_MAKERS)(12))
                bot.log("Test finished. Check both sheets.")
                time.sleep(10)
            else:
                bot.log(f"Running until {datetime.fromtimestamp(deadline):%H:%M}"
                        f"{' (hidden)' if a.headless else ''}{' (recording)' if a.record else ''}")
                bot.run(a.mode)
        except TimeUp:
            bot.log("Time is up - stopping.")
        except KeyboardInterrupt:
            bot.log("Stopped by user.")
        finally:
            vid = bot.page.video if (a.record and bot.page) else None
            try:
                ctx.close()
            except Exception:
                pass
            if vid:
                bot.save_video(vid)
            STOP_FILE.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
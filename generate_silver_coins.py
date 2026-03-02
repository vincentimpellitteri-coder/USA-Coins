#!/usr/bin/env python3
"""
USA Silver Coin Spreadsheet Generator (1900–1976)
Generates a fully-formatted Excel workbook with live silver melt values.
"""

import sys, os
from datetime import datetime, timezone

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    os.system(f"{sys.executable} -m pip install openpyxl -q")
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

try:
    import requests
except ImportError:
    os.system(f"{sys.executable} -m pip install requests -q")
    import requests

# ═══════════════════════════════════════════════════════════════
# LIVE SILVER SPOT PRICE
# ═══════════════════════════════════════════════════════════════

def get_silver_spot():
    """Try multiple free endpoints to fetch live silver price (USD/troy oz)."""
    attempts = [
        # metals.live free API
        ("https://api.metals.live/v1/spot/silver",
         lambda r: float(r.json()[0]["silver"])),
        # Fallback: metalpriceapi-style
        ("https://api.metalpriceapi.com/v1/latest?api_key=demo&base=USD&currencies=XAG",
         lambda r: 1 / r.json()["rates"]["XAG"]),
    ]
    for url, parser in attempts:
        try:
            r = requests.get(url, timeout=6)
            if r.ok:
                price = parser(r)
                if price and 5 < price < 500:
                    return round(price, 2), "Live"
        except Exception:
            pass
    return 32.50, "Fallback (update manually)"   # approximate as of early 2026

SPOT_PRICE, SPOT_SOURCE = get_silver_spot()
SPOT_TIMESTAMP = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

# ═══════════════════════════════════════════════════════════════
# SILVER CONTENT (troy oz) — based on official US Mint specs
# ═══════════════════════════════════════════════════════════════

TROY = 31.1035   # grams per troy ounce

AG = {
    "dime_90":    round(2.500  * 0.90 / TROY, 5),   # 0.07234
    "quarter_90": round(6.250  * 0.90 / TROY, 5),   # 0.18084
    "half_90":    round(12.500 * 0.90 / TROY, 5),   # 0.36169
    "dollar_90":  round(26.730 * 0.90 / TROY, 5),   # 0.77344
    "half_40":    round(11.500 * 0.40 / TROY, 5),   # 0.14792
    "ike_40":     round(24.590 * 0.40 / TROY, 5),   # 0.31622
    "qtr_40":     round(5.750  * 0.40 / TROY, 5),   # 0.07396
}

WT = {
    "dime":    2.500,
    "quarter": 6.250,
    "half":    12.500,
    "dollar":  26.730,
    "half40":  11.500,
    "ike40":   24.590,
    "qtr40":   5.750,
}

# ═══════════════════════════════════════════════════════════════
# COIN DATA  [Series, Year, Mint, Denom, Silver%, TotalWtG, AgOz]
# ═══════════════════════════════════════════════════════════════

COINS = []

def add(series, mints_by_year, denom, silver_pct, wt_key, ag_key):
    for year in sorted(mints_by_year):
        for mint in mints_by_year[year]:
            COINS.append([series, year, mint, denom, silver_pct, WT[wt_key], AG[ag_key]])

# ─── BARBER DIME  (1900–1916)  90% silver ──────────────────
add("Barber Dime", {
    1900: ["P","O","S"], 1901: ["P","O","S"], 1902: ["P","O","S"],
    1903: ["P","O","S"], 1904: ["P","O","S"], 1905: ["P","O","S"],
    1906: ["P","D","O","S"], 1907: ["P","D","O","S"],
    1908: ["P","D","O","S"], 1909: ["P","D","O","S"],
    1910: ["P","D","S"],     1911: ["P","D","S"],
    1912: ["P","D","S"],     1913: ["P","S"],
    1914: ["P","D","S"],     1915: ["P","S"],
    1916: ["P","S"],
}, "$0.10", "90%", "dime", "dime_90")

# ─── MERCURY DIME  (1916–1945)  90% silver ─────────────────
add("Mercury Dime", {
    1916: ["P","D","S"], 1917: ["P","D","S"], 1918: ["P","D","S"],
    1919: ["P","D","S"], 1920: ["P","D","S"], 1921: ["P","D"],
    1922: ["D"],         1923: ["P"],         1924: ["P","D","S"],
    1925: ["P","D","S"], 1926: ["P","D","S"], 1927: ["P","D","S"],
    1928: ["P","D","S"], 1929: ["P","D","S"], 1930: ["P","S"],
    1931: ["P","D","S"], 1932: ["P","S"],     1933: ["P","D"],
    1934: ["P","D","S"], 1935: ["P","D","S"], 1936: ["P","D","S"],
    1937: ["P","D","S"], 1938: ["P","D","S"], 1939: ["P","D","S"],
    1940: ["P","D","S"], 1941: ["P","D","S"], 1942: ["P","D","S"],
    1943: ["P","D","S"], 1944: ["P","D","S"], 1945: ["P","D","S"],
}, "$0.10", "90%", "dime", "dime_90")

# ─── ROOSEVELT DIME  (1946–1964)  90% silver ───────────────
_roos = {}
for y in range(1946, 1956): _roos[y] = ["P","D","S"]
for y in range(1956, 1965): _roos[y] = ["P","D"]
add("Roosevelt Dime", _roos, "$0.10", "90%", "dime", "dime_90")

# ─── BARBER QUARTER  (1900–1916)  90% silver ───────────────
add("Barber Quarter", {
    1900: ["P","O","S"], 1901: ["P","O","S"], 1902: ["P","O","S"],
    1903: ["P","O","S"], 1904: ["P","O"],     1905: ["P","O"],
    1906: ["P","D","O"], 1907: ["P","D","O","S"],
    1908: ["P","D","O","S"], 1909: ["P","D","O","S"],
    1910: ["P","D"],     1911: ["P","D","S"], 1912: ["P","D","S"],
    1913: ["P","D","S"], 1914: ["P","D","S"], 1915: ["P","D","S"],
    1916: ["P","D"],
}, "$0.25", "90%", "quarter", "quarter_90")

# ─── STANDING LIBERTY QUARTER  (1916–1930)  90% silver ─────
add("Standing Liberty Quarter", {
    1916: ["P"],         1917: ["P","D","S"], 1918: ["P","D","S"],
    1919: ["P","D","S"], 1920: ["P","D","S"], 1921: ["P"],
    1923: ["P","S"],     1924: ["P","D","S"], 1925: ["P"],
    1926: ["P","D","S"], 1927: ["P","D","S"], 1928: ["P","D","S"],
    1929: ["P","D","S"], 1930: ["P","S"],
}, "$0.25", "90%", "quarter", "quarter_90")

# ─── WASHINGTON QUARTER  (1932–1964)  90% silver ───────────
_wash = {
    1932: ["P","D","S"], 1934: ["P","D"],
    1935: ["P","D","S"], 1936: ["P","D","S"], 1937: ["P","D","S"],
    1938: ["P","S"],     1939: ["P","D","S"], 1940: ["P","D","S"],
    1941: ["P","D","S"], 1942: ["P","D","S"], 1943: ["P","D","S"],
    1944: ["P","D","S"], 1945: ["P","D","S"], 1946: ["P","D","S"],
    1947: ["P","D","S"], 1948: ["P","D","S"], 1949: ["P","D","S"],
    1950: ["P","D","S"], 1951: ["P","D","S"], 1952: ["P","D","S"],
    1953: ["P","D","S"], 1954: ["P","D","S"],
}
for y in range(1955, 1965): _wash[y] = ["P","D"]
add("Washington Quarter", _wash, "$0.25", "90%", "quarter", "quarter_90")

# ─── BARBER HALF DOLLAR  (1900–1915)  90% silver ───────────
add("Barber Half Dollar", {
    1900: ["P","O","S"], 1901: ["P","O","S"], 1902: ["P","O","S"],
    1903: ["P","O","S"], 1904: ["P","O","S"], 1905: ["P","O"],
    1906: ["P","D","O","S"], 1907: ["P","D","O","S"],
    1908: ["P","D","O","S"], 1909: ["P","O","S"],
    1910: ["P","S"],     1911: ["P","S"],     1912: ["P","D","S"],
    1913: ["P"],         1914: ["P"],         1915: ["P","D","S"],
}, "$0.50", "90%", "half", "half_90")

# ─── WALKING LIBERTY HALF  (1916–1947)  90% silver ─────────
add("Walking Liberty Half", {
    1916: ["P","D","S"], 1917: ["P","D","S"], 1918: ["P","D","S"],
    1919: ["P","D","S"], 1920: ["P","D","S"], 1921: ["P","D","S"],
    1923: ["S"],         1927: ["S"],         1928: ["S"],
    1929: ["P","D","S"], 1933: ["S"],
    1934: ["P","D","S"], 1935: ["P","D","S"], 1936: ["P","D","S"],
    1937: ["P","D","S"], 1938: ["P","D"],     1939: ["P","D","S"],
    1940: ["P","D","S"], 1941: ["P","D","S"], 1942: ["P","D","S"],
    1943: ["P","D","S"], 1944: ["P","D","S"], 1945: ["P","D","S"],
    1946: ["P","D","S"], 1947: ["P","D"],
}, "$0.50", "90%", "half", "half_90")

# ─── FRANKLIN HALF DOLLAR  (1948–1963)  90% silver ─────────
add("Franklin Half Dollar", {
    1948: ["P","D"],     1949: ["P","D","S"], 1950: ["P","D"],
    1951: ["P","D","S"], 1952: ["P","D","S"], 1953: ["P","D","S"],
    1954: ["P","D","S"], 1955: ["P"],         1956: ["P"],
    1957: ["P","D"],     1958: ["P","D"],     1959: ["P","D"],
    1960: ["P","D"],     1961: ["P","D"],     1962: ["P","D"],
    1963: ["P","D"],
}, "$0.50", "90%", "half", "half_90")

# ─── KENNEDY HALF  (1964)  90% silver ──────────────────────
for _m in ["P","D"]:
    COINS.append(["Kennedy Half (90%)", 1964, _m, "$0.50", "90%", WT["half"], AG["half_90"]])

# ─── KENNEDY HALF  (1965–1970)  40% silver ─────────────────
add("Kennedy Half (40%)", {
    1965: ["P"], 1966: ["P"], 1967: ["P"],
    1968: ["D","S"], 1969: ["D","S"], 1970: ["D","S"],
}, "$0.50", "40%", "half40", "half_40")

# ─── MORGAN DOLLAR  (1900–1904, 1921)  90% silver ──────────
add("Morgan Dollar", {
    1900: ["P","O","S"], 1901: ["P","O","S"],
    1902: ["P","O","S"], 1903: ["P","O","S"], 1904: ["P","O","S"],
    1921: ["P","D","S"],
}, "$1.00", "90%", "dollar", "dollar_90")

# ─── PEACE DOLLAR  (1921–1935)  90% silver ─────────────────
add("Peace Dollar", {
    1921: ["P"],
    1922: ["P","D","S"], 1923: ["P","D","S"], 1924: ["P","S"],
    1925: ["P","S"],     1926: ["P","D","S"], 1927: ["P","D","S"],
    1928: ["P","S"],     1934: ["P","D","S"], 1935: ["P","S"],
}, "$1.00", "90%", "dollar", "dollar_90")

# ─── EISENHOWER DOLLAR  (1971–1974)  40% silver ────────────
# Collector issues only (sold in brown/blue US Mint packaging)
for _y in [1971, 1972, 1973, 1974]:
    COINS.append(["Ike Dollar (40%) Collector", _y, "S", "$1.00", "40%", WT["ike40"], AG["ike_40"]])

# ─── BICENTENNIAL SILVER  (1776–1976-S)  40% silver ────────
# 3-coin silver collector sets from US Mint
COINS.append(["Bicentennial Quarter (40%)",    "1776-1976", "S", "$0.25", "40%", WT["qtr40"],  AG["qtr_40"]])
COINS.append(["Bicentennial Half (40%)",       "1776-1976", "S", "$0.50", "40%", WT["half40"], AG["half_40"]])
COINS.append(["Bicentennial Ike Dollar (40%)", "1776-1976", "S", "$1.00", "40%", WT["ike40"],  AG["ike_40"]])

# ═══════════════════════════════════════════════════════════════
# SERIES GROUPING & COLORS
# ═══════════════════════════════════════════════════════════════

SERIES_ORDER = [
    "Barber Dime", "Mercury Dime", "Roosevelt Dime",
    "Barber Quarter", "Standing Liberty Quarter", "Washington Quarter",
    "Barber Half Dollar", "Walking Liberty Half", "Franklin Half Dollar",
    "Kennedy Half (90%)", "Kennedy Half (40%)",
    "Morgan Dollar", "Peace Dollar",
    "Ike Dollar (40%) Collector",
    "Bicentennial Quarter (40%)", "Bicentennial Half (40%)", "Bicentennial Ike Dollar (40%)",
]

# bg fill, section header color
SERIES_STYLE = {
    "Barber Dime":                  ("EFF6FF", "1E3A8A"),
    "Mercury Dime":                 ("DBEAFE", "1E3A8A"),
    "Roosevelt Dime":               ("BFDBFE", "1E3A8A"),
    "Barber Quarter":               ("F0FDF4", "14532D"),
    "Standing Liberty Quarter":     ("DCFCE7", "14532D"),
    "Washington Quarter":           ("BBF7D0", "14532D"),
    "Barber Half Dollar":           ("FFF7ED", "7C2D12"),
    "Walking Liberty Half":         ("FFEDD5", "7C2D12"),
    "Franklin Half Dollar":         ("FED7AA", "7C2D12"),
    "Kennedy Half (90%)":           ("FEF9C3", "713F12"),
    "Kennedy Half (40%)":           ("FEF08A", "713F12"),
    "Morgan Dollar":                ("F5F3FF", "4C1D95"),
    "Peace Dollar":                 ("EDE9FE", "4C1D95"),
    "Ike Dollar (40%) Collector":   ("FAE8FF", "701A75"),
    "Bicentennial Quarter (40%)":   ("FEF2F2", "7F1D1D"),
    "Bicentennial Half (40%)":      ("FEE2E2", "7F1D1D"),
    "Bicentennial Ike Dollar (40%)":("FECACA", "7F1D1D"),
}

# Sort COINS by series order, then year, then mint
_series_rank = {s: i for i, s in enumerate(SERIES_ORDER)}
COINS.sort(key=lambda c: (_series_rank.get(c[0], 99), str(c[1]), c[2]))

# ═══════════════════════════════════════════════════════════════
# EXCEL WORKBOOK
# ═══════════════════════════════════════════════════════════════

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Silver Coins"

# ── Helper styles ────────────────────────────────────────────

def fill(hex_col):
    return PatternFill("solid", fgColor=hex_col)

def font(bold=False, size=11, color="000000", italic=False):
    return Font(bold=bold, size=size, color=color, italic=italic, name="Calibri")

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

THIN  = border("thin")
MED   = border("medium")

NAVY  = "1E3A5F"
WHITE = "FFFFFF"
AMBER_BG = "FEF3C7"
AMBER_FX = "B45309"
GREEN_BG  = "D1FAE5"

# ── Row 1: Title ─────────────────────────────────────────────

ws.row_dimensions[1].height = 28
ws.merge_cells("A1:M1")
c = ws["A1"]
c.value = "USA SILVER COIN COLLECTION  ·  1900 – 1976"
c.font  = font(bold=True, size=16, color=WHITE)
c.fill  = fill(NAVY)
c.alignment = align("center")

# ── Row 2: Spot Price Input ──────────────────────────────────

ws.row_dimensions[2].height = 22
ws.merge_cells("A2:B2")
ws["A2"].value = "Silver Spot Price ($/troy oz):"
ws["A2"].font  = font(bold=True, size=10)
ws["A2"].alignment = align("right")

ws["C2"].value          = SPOT_PRICE
ws["C2"].font           = font(bold=True, size=12, color=AMBER_FX)
ws["C2"].fill           = fill(AMBER_BG)
ws["C2"].number_format  = '"$"#,##0.00'
ws["C2"].border         = THIN
ws["C2"].alignment      = align("center")
SPOT_CELL = "$C$2"   # absolute reference used in melt formulas

ws.merge_cells("D2:H2")
ws["D2"].value = f"Source: {SPOT_SOURCE}  ·  Fetched: {SPOT_TIMESTAMP}"
ws["D2"].font  = font(italic=True, size=9, color="6B7280")
ws["D2"].alignment = align("left")

ws.merge_cells("I2:M2")
ws["I2"].value = "⚠  Update C2 to refresh all melt values"
ws["I2"].font  = font(italic=True, size=9, color="9A3412")
ws["I2"].alignment = align("left")

# ── Row 3: Column Headers ────────────────────────────────────

ws.row_dimensions[3].height = 20
HEADERS = [
    ("Series",          14),
    ("Year",             7),
    ("Mint",             6),
    ("Denom",            8),
    ("Silver %",         8),
    ("Total Wt (g)",    11),
    ("Silver (oz)",     11),
    ("Qty Owned",        9),
    ("Grade",            8),
    ("Cost Paid",       11),
    ("Melt Value",      11),
    ("Gain / Loss",     12),
    ("Notes",           20),
]

for col_idx, (hdr, width) in enumerate(HEADERS, 1):
    c = ws.cell(row=3, column=col_idx, value=hdr)
    c.font      = font(bold=True, size=10, color=WHITE)
    c.fill      = fill(NAVY)
    c.alignment = align("center")
    c.border    = THIN
    ws.column_dimensions[get_column_letter(col_idx)].width = width

# ── Data Rows ────────────────────────────────────────────────

DATA_START = 4
current_series = None
row = DATA_START

for coin in COINS:
    series, year, mint, denom, silver_pct, total_wt, ag_oz = coin

    # ── Section separator when series changes ──────────────
    if series != current_series:
        current_series = series
        bg, hdr_col = SERIES_STYLE.get(series, ("F3F4F6", NAVY))

        ws.row_dimensions[row].height = 14
        ws.merge_cells(f"A{row}:M{row}")
        sc = ws.cell(row=row, column=1,
                     value=f"  ▸  {series}  —  {silver_pct} silver")
        sc.font      = font(bold=True, size=9, color=hdr_col)
        sc.fill      = fill(bg)
        sc.alignment = align("left")
        sc.border    = border("thin")
        row += 1

    bg, _ = SERIES_STYLE.get(series, ("FFFFFF", NAVY))
    ws.row_dimensions[row].height = 15

    # Columns A–G: static data
    static = [series, year, mint, denom, silver_pct, total_wt, ag_oz]
    for col_idx, val in enumerate(static, 1):
        c = ws.cell(row=row, column=col_idx, value=val)
        c.fill      = fill(bg)
        c.border    = THIN
        c.alignment = align("center")
        c.font      = font(size=9)
        if col_idx == 1:           # Series — left-align
            c.alignment = align("left")
            c.font = font(size=9, italic=True, color="374151")
        elif col_idx == 6:         # Total weight
            c.number_format = "0.000"
        elif col_idx == 7:         # Silver oz
            c.number_format = "0.00000"

    # Column H — Qty Owned (user fills in)
    c = ws.cell(row=row, column=8, value=None)
    c.fill = fill("FFFFFF"); c.border = THIN; c.alignment = align("center")
    c.number_format = "0"

    # Column I — Grade (user fills in)
    c = ws.cell(row=row, column=9, value=None)
    c.fill = fill("FFFFFF"); c.border = THIN; c.alignment = align("center")
    c.font = font(size=9)

    # Column J — Cost Paid (user fills in)
    c = ws.cell(row=row, column=10, value=None)
    c.fill = fill("FFFFFF"); c.border = THIN; c.alignment = align("center")
    c.number_format = '"$"#,##0.00'

    # Column K — Melt Value = AgOz × Qty × SpotPrice
    c = ws.cell(row=row, column=11,
                value=f'=IF(H{row}="","",G{row}*H{row}*{SPOT_CELL})')
    c.fill          = fill(GREEN_BG)
    c.border        = THIN
    c.alignment     = align("center")
    c.number_format = '"$"#,##0.00'
    c.font          = font(size=9, color="065F46")

    # Column L — Gain/Loss = Melt - Cost
    c = ws.cell(row=row, column=12,
                value=f'=IF(OR(J{row}="",K{row}=""),"",K{row}-J{row})')
    c.fill          = fill("F9FAFB")
    c.border        = THIN
    c.alignment     = align("center")
    c.number_format = '"$"#,##0.00;[Red]"$"-#,##0.00'
    c.font          = font(size=9)

    # Column M — Notes (user fills in)
    c = ws.cell(row=row, column=13, value=None)
    c.fill = fill("FAFAFA"); c.border = THIN

    row += 1

LAST_DATA = row - 1

# ── Totals Row ───────────────────────────────────────────────

ws.row_dimensions[row].height = 20
ws.merge_cells(f"A{row}:G{row}")
c = ws.cell(row=row, column=1, value="PORTFOLIO TOTALS")
c.font      = font(bold=True, size=11, color=WHITE)
c.fill      = fill(NAVY)
c.alignment = align("right")
c.border    = MED

# Qty total
c = ws.cell(row=row, column=8,  value=f"=SUM(H{DATA_START}:H{LAST_DATA})")
c.font = font(bold=True, color=WHITE); c.fill = fill(NAVY)
c.number_format = "0"; c.border = MED; c.alignment = align("center")

# Grade — blank
c = ws.cell(row=row, column=9, value=""); c.fill = fill(NAVY); c.border = MED

# Cost total
c = ws.cell(row=row, column=10, value=f"=SUM(J{DATA_START}:J{LAST_DATA})")
c.font = font(bold=True, color=WHITE); c.fill = fill(NAVY)
c.number_format = '"$"#,##0.00'; c.border = MED; c.alignment = align("center")

# Melt total
c = ws.cell(row=row, column=11, value=f"=SUM(K{DATA_START}:K{LAST_DATA})")
c.font = font(bold=True, color=WHITE); c.fill = fill("065F46")
c.number_format = '"$"#,##0.00'; c.border = MED; c.alignment = align("center")

# Gain/Loss total
c = ws.cell(row=row, column=12, value=f"=SUM(L{DATA_START}:L{LAST_DATA})")
c.font = font(bold=True, color=WHITE); c.fill = fill(NAVY)
c.number_format = '"$"#,##0.00;[Red]"$"-#,##0.00'; c.border = MED; c.alignment = align("center")

# Notes blank
c = ws.cell(row=row, column=13, value=""); c.fill = fill(NAVY); c.border = MED

# ── Freeze panes & view ──────────────────────────────────────

ws.freeze_panes = "A4"
ws.sheet_view.showGridLines = True

# ══════════════════════════════════════════════════════════════
# SUMMARY SHEET
# ══════════════════════════════════════════════════════════════

ws2 = wb.create_sheet("Summary")
ws2.sheet_view.showGridLines = False

ws2.merge_cells("A1:F1")
c = ws2["A1"]
c.value = "SILVER COIN SUMMARY BY SERIES"
c.font  = font(bold=True, size=14, color=WHITE)
c.fill  = fill(NAVY)
c.alignment = align("center")

sum_headers = ["Series", "Silver %", "Ag Content (oz)", "# Entries", "Qty Owned", "Total Melt Value"]
for col_idx, h in enumerate(sum_headers, 1):
    c = ws2.cell(row=2, column=col_idx, value=h)
    c.font      = font(bold=True, size=10, color=WHITE)
    c.fill      = fill(NAVY)
    c.alignment = align("center")
    c.border    = THIN

sum_widths = [30, 10, 16, 12, 12, 18]
for i, w in enumerate(sum_widths, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# Build summary data
from collections import defaultdict
series_info = defaultdict(lambda: {"silver_pct": "", "ag_oz": 0, "count": 0})
for coin in COINS:
    s = coin[0]
    series_info[s]["silver_pct"] = coin[4]
    series_info[s]["ag_oz"]      = coin[6]
    series_info[s]["count"]     += 1

sum_row = 3
for series in SERIES_ORDER:
    if series not in series_info:
        continue
    info = series_info[series]
    bg, hdr_col = SERIES_STYLE.get(series, ("F3F4F6", NAVY))
    ws2.row_dimensions[sum_row].height = 16

    vals = [
        series,
        info["silver_pct"],
        info["ag_oz"],
        info["count"],
        None,   # Qty Owned — user fills
        None,   # Melt value — user fills
    ]
    for col_idx, val in enumerate(vals, 1):
        c = ws2.cell(row=sum_row, column=col_idx, value=val)
        c.fill      = fill(bg)
        c.border    = THIN
        c.alignment = align("center")
        c.font      = font(size=10)
        if col_idx == 1:
            c.alignment = align("left")
            c.font = font(size=10, bold=True, color=hdr_col)
        elif col_idx == 3:
            c.number_format = "0.00000"
    sum_row += 1

ws2.freeze_panes = "A3"

# ══════════════════════════════════════════════════════════════
# REFERENCE SHEET  (coin specs)
# ══════════════════════════════════════════════════════════════

ws3 = wb.create_sheet("Reference")
ws3.sheet_view.showGridLines = True

ws3.merge_cells("A1:G1")
c = ws3["A1"]
c.value = "US SILVER COIN SPECIFICATIONS"
c.font  = font(bold=True, size=13, color=WHITE)
c.fill  = fill(NAVY)
c.alignment = align("center")

ref_headers = ["Series", "Years", "Silver %", "Total Weight (g)", "Silver Content (oz)", "Composition", "Notes"]
for ci, h in enumerate(ref_headers, 1):
    c = ws3.cell(row=2, column=ci, value=h)
    c.font = font(bold=True, size=10, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = align("center")
    c.border = THIN

ref_widths = [30, 14, 10, 16, 20, 26, 40]
for i, w in enumerate(ref_widths, 1):
    ws3.column_dimensions[get_column_letter(i)].width = w

REF_DATA = [
    ("Barber Dime",               "1892–1916",  "90%",  2.500,  AG["dime_90"],    "90% Ag · 10% Cu",       "Winged Liberty Head"),
    ("Mercury Dime",              "1916–1945",  "90%",  2.500,  AG["dime_90"],    "90% Ag · 10% Cu",       "Winged Liberty / Fasces reverse"),
    ("Roosevelt Dime",            "1946–1964",  "90%",  2.500,  AG["dime_90"],    "90% Ag · 10% Cu",       "Silver ended after 1964"),
    ("Barber Quarter",            "1892–1916",  "90%",  6.250,  AG["quarter_90"], "90% Ag · 10% Cu",       "Winged Liberty Head"),
    ("Standing Liberty Quarter",  "1916–1930",  "90%",  6.250,  AG["quarter_90"], "90% Ag · 10% Cu",       "Type 1 (1916-17) & Type 2 (1917-30)"),
    ("Washington Quarter",        "1932–1964",  "90%",  6.250,  AG["quarter_90"], "90% Ag · 10% Cu",       "Silver ended after 1964"),
    ("Barber Half Dollar",        "1892–1915",  "90%",  12.500, AG["half_90"],    "90% Ag · 10% Cu",       "Winged Liberty Head"),
    ("Walking Liberty Half",      "1916–1947",  "90%",  12.500, AG["half_90"],    "90% Ag · 10% Cu",       "Considered one of the most beautiful US coins"),
    ("Franklin Half Dollar",      "1948–1963",  "90%",  12.500, AG["half_90"],    "90% Ag · 10% Cu",       "First Franklin halves"),
    ("Kennedy Half Dollar (90%)", "1964",       "90%",  12.500, AG["half_90"],    "90% Ag · 10% Cu",       "First year; high silver content"),
    ("Kennedy Half Dollar (40%)", "1965–1970",  "40%",  11.500, AG["half_40"],    "40% Ag clad · 60% Cu",  "Silver reduced; clad composition"),
    ("Morgan Dollar",             "1878–1904, 1921", "90%", 26.730, AG["dollar_90"], "90% Ag · 10% Cu",   "Classic US silver dollar"),
    ("Peace Dollar",              "1921–1935",  "90%",  26.730, AG["dollar_90"],  "90% Ag · 10% Cu",       "Last circulating US silver dollar"),
    ("Ike Dollar (40% Silver)",   "1971–1974",  "40%",  24.590, AG["ike_40"],     "40% Ag clad · 60% Cu",  "Collector issues only (S mint); brown & blue packaging"),
    ("Bicentennial Quarter",      "1776-1976",  "40%",  5.750,  AG["qtr_40"],     "40% Ag clad · 60% Cu",  "Collector 3-piece silver set; S mint only"),
    ("Bicentennial Half Dollar",  "1776-1976",  "40%",  11.500, AG["half_40"],    "40% Ag clad · 60% Cu",  "Collector 3-piece silver set; S mint only"),
    ("Bicentennial Ike Dollar",   "1776-1976",  "40%",  24.590, AG["ike_40"],     "40% Ag clad · 60% Cu",  "Collector 3-piece silver set; S mint only"),
]

for ri, row_data in enumerate(REF_DATA, 3):
    for ci, val in enumerate(row_data, 1):
        c = ws3.cell(row=ri, column=ci, value=val)
        c.fill = fill("F8FAFC" if ri % 2 == 0 else "FFFFFF")
        c.border = THIN
        c.alignment = align("center")
        c.font = font(size=9)
        if ci == 1:
            c.alignment = align("left")
            c.font = font(bold=True, size=9)
        elif ci == 5:
            c.number_format = "0.00000"

ws3.freeze_panes = "A3"

# ══════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════

output = "/home/user/USA-Coins/USA_Silver_Coins_1900-1976.xlsx"
wb.save(output)

print(f"✅  Saved: {output}")
print(f"   Coin entries : {len(COINS)}")
print(f"   Series       : {len(SERIES_ORDER)}")
print(f"   Silver spot  : ${SPOT_PRICE:.2f}/troy oz  ({SPOT_SOURCE})")
print(f"   Fetched      : {SPOT_TIMESTAMP}")
print(f"   Sheets       : Silver Coins · Summary · Reference")

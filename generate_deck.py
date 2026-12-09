#!/usr/bin/env python3
"""Generate the weekly HTML leadership deck from the Excel files in weekly_dump/.

Usage:
    python3 generate_deck.py [--input weekly_dump] [--output output] [--date YYYY-MM-DD]

Inputs (discovered by name pattern, lock files "~$*" ignored):
  * quarterly financial*.xlsx              -> sheet "2026 & 2025 Quarterly" (tower Rev/Cost/GP% per quarter)
  * Project_Health_Boards*.xlsx            -> project health board (top-level rows = indent 0)
  * EPM5_002*Opportunity Detail*.xlsx      -> opportunity pipeline
"""
from __future__ import annotations

import argparse
import datetime as dt
import glob
import html
import os
import re
import sys
from collections import OrderedDict, defaultdict

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: pip3 install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))


class DeckError(Exception):
    pass


# --------------------------------------------------------------------------- helpers
def find_file(folder: str, pattern: str, label: str) -> str:
    hits = [p for p in glob.glob(os.path.join(folder, pattern))
            if not os.path.basename(p).startswith("~$")]
    if not hits:
        raise DeckError(f"{label}: no file matching '{pattern}' in {folder}")
    return max(hits, key=os.path.getmtime)  # newest if several


# --------------------------------------------------------------------------- file classifier
# Each category is identified by what is INSIDE the workbook, so file names can change freely.
CATEGORIES = {
    "Opportunities": {
        "name_hint": ["epm5", "opportunity", "opp"],
        # strong, near-unique column signatures of the opportunity detail export
        "signals": [("opp number", 5), ("oppty value @ pc ($m)", 5), ("isc sales stage name", 4),
                    ("sales forecast category shortname", 4), ("opp forecast date", 3), ("opp owner name", 2)],
        "sheet_hint": ["page"],
    },
    "Project Health": {
        "name_hint": ["project_health", "project health", "health", "transformation"],
        "signals": [("overall financial health", 5), ("risks & issues", 4), ("ai adoption", 4),
                    ("pm/lead", 3), ("osat", 3), ("delivery", 2), ("contract type", 2)],
        "sheet_hint": ["project health", "health board"],
    },
    "Financials": {
        "name_hint": ["quarterly", "financial", "finance"],
        "signals": [("tower", 4), ("gp%", 3), ("entire year", 4), ("grand total", 3), ("rev", 1), ("cost", 1)],
        "sheet_hint": ["quarterly", "monthly", "detail"],
    },
}


def _scan_workbook(path: str):
    """Collect lowercased sheet names and the text of the first ~12 rows of each sheet."""
    sheets, cells = [], set()
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        raise DeckError(f"Cannot open workbook '{os.path.basename(path)}': {e}")
    for ws in wb.worksheets:
        sheets.append(norm(ws.title))
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= 12:
                break
            for c in row:
                if c is not None:
                    cells.add(norm(c))
    wb.close()
    return sheets, cells


def _score(path: str, spec: dict):
    sheets, cells = _scan_workbook(path)
    score = 0
    for token, weight in spec["signals"]:
        if any(token in c for c in cells):
            score += weight
    for h in spec["sheet_hint"]:
        if any(h in s for s in sheets):
            score += 2
    base = norm(os.path.basename(path))
    if any(h in base for h in spec["name_hint"]):
        score += 1  # name is only a gentle tiebreaker
    return score


def classify_inputs(folder: str):
    """Identify each category by workbook CONTENT, regardless of file name.

    Returns (sources, report) where sources maps category -> path and report is a
    human-readable list of how each file was classified (for the data-quality slide).
    """
    files = [p for p in glob.glob(os.path.join(folder, "*.xlsx"))
             if not os.path.basename(p).startswith("~$")]
    if not files:
        raise DeckError(f"No .xlsx files found in {folder}. Add this week's exports and rerun.")
    # score every file against every category
    grid = {p: {cat: _score(p, spec) for cat, spec in CATEGORIES.items()} for p in files}
    sources, report, used = {}, [], set()
    # assign greedily by strongest (file, category) score first
    pairs = sorted(((grid[p][cat], p, cat) for p in files for cat in CATEGORIES),
                   key=lambda t: -t[0])
    for sc, p, cat in pairs:
        if cat in sources or p in used or sc <= 0:
            continue
        sources[cat] = p
        used.add(p)
        report.append((cat, os.path.basename(p), sc))
    missing = [c for c in CATEGORIES if c not in sources]
    if missing:
        detail = "; ".join(f"{os.path.basename(p)} -> "
                           + ", ".join(f"{c}:{grid[p][c]}" for c in CATEGORIES) for p in files)
        raise DeckError(
            "Could not identify " + " and ".join(missing)
            + f" among the files in {folder}. Make sure this week's export for each is present. "
            + f"Scores by file [{detail}]")
    # order: Financials, Project Health, Opportunities
    ordered = OrderedDict((c, sources[c]) for c in ["Financials", "Project Health", "Opportunities"])
    return ordered, report


def num(v):
    """Convert cell value to float; returns None for blanks / text / errors."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("%", "").strip()
    if s in ("", "-", "None") or s.startswith("#"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def pct(v):
    """GP% cell -> fraction. Accepts 0.39, '39.44%', '15', '20 %'."""
    if v is None:
        return None
    is_text_pct = isinstance(v, str) and "%" in v
    n = num(v)
    if n is None:
        return None
    if is_text_pct or abs(n) > 1.5:
        n = n / 100.0
    return n


def norm(s) -> str:
    return " ".join(str(s or "").split()).lower()


def esc(s) -> str:
    return html.escape("" if s is None else str(s))


def fm(v, d=2):
    """Money in millions, e.g. 4.51M."""
    if v is None:
        return "–"
    return f"{v / 1e6:,.{d}f}M"


def fk(v):
    if v is None:
        return "–"
    if abs(v) >= 1e6:
        return f"{v / 1e6:,.2f}M"
    if abs(v) >= 1e3:
        return f"{v / 1e3:,.1f}K"
    return f"{v:,.0f}"


def fp(v, d=1):
    return "–" if v is None else f"{v * 100:.{d}f}%"


# --------------------------------------------------------------------------- financials
def load_financials(path: str) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    # pick the quarterly summary sheet dynamically: the one with the most "Tower" header rows
    # (works for any years, e.g. a "2026 & 2025 Quarterly" or a future "2027 & 2026 Quarterly").
    def tower_rows(ws):
        return sum(1 for row in ws.iter_rows(values_only=True)
                   if any(norm(c) == "tower" for c in row))
    ranked = sorted(wb.worksheets, key=tower_rows, reverse=True)
    ws = ranked[0] if ranked and tower_rows(ranked[0]) else None
    if ws is None:
        raise DeckError(f"Financials: no sheet with a 'Tower' header found in {wb.sheetnames}")
    sheet = ws.title
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    blocks = {}
    for i, r in enumerate(rows):
        cells = [norm(c) for c in r]
        if "tower" not in cells:
            continue
        tcol = cells.index("tower")
        period_row = rows[i - 1] if i >= 1 else []
        status_row = rows[i - 2] if i >= 2 else []
        # year sits in the column left of "Projects"
        year = None
        for c in list(period_row) + list(status_row):
            if isinstance(c, (int, float)) and 2000 < c < 2100:
                year = int(c)
                break
        if year is None:
            continue
        periods, status = [], ""
        for c in range(tcol + 1, len(r), 3):
            if norm(r[c]) != "rev":
                continue
            label = period_row[c] if c < len(period_row) else None
            st = status_row[c] if c < len(status_row) and status_row[c] else status
            status = st or status
            if label:
                periods.append((c, str(label).strip(), str(st or "").strip()))
        towers, total = [], None
        for r2 in rows[i + 1:]:
            name = r2[tcol] if tcol < len(r2) else None
            if name is None or str(name).strip() == "":
                break
            vals = {}
            for c, label, _ in periods:
                rev, cost = num(r2[c]), num(r2[c + 1])
                gp = (rev - cost) / rev if rev and cost is not None else None
                vals[label] = {"rev": rev, "cost": cost, "gp": gp}
            entry = {"tower": str(name).strip(), "vals": vals}
            if norm(name) == "grand total":
                total = entry
                break
            towers.append(entry)
        if total is None:
            raise DeckError(f"Financials: no 'Grand Total' row for {year} block in '{sheet}'")
        # data quality: towers sum vs grand total
        checks = []
        for _, label, _ in periods:
            s = sum((t["vals"][label]["rev"] or 0) for t in towers)
            g = total["vals"][label]["rev"] or 0
            if abs(s - g) > 1:
                checks.append(f"{year} {label}: towers sum {s:,.0f} vs Grand Total {g:,.0f}")
        blocks[year] = {"periods": [(lbl, st) for _, lbl, st in periods],
                        "towers": towers, "total": total, "checks": checks}
    if not blocks:
        raise DeckError(f"Financials: could not find any 'Tower' header blocks in '{sheet}'")
    return {"sheet": sheet, "blocks": blocks}


# --------------------------------------------------------------------------- project health
STATUS_RANK = {"blocked": 3, "issues": 2, "on track": 1}


def worst(status):
    if not status:
        return "Not set"
    parts = [p.strip().lower() for p in str(status).split(",") if p.strip()]
    best = max(parts, key=lambda p: STATUS_RANK.get(p, 0), default="")
    return {"blocked": "Blocked", "issues": "Issues", "on track": "On Track"}.get(best, "Not set")


def load_health(path: str) -> dict:
    wb = openpyxl.load_workbook(path)  # need styles for indent
    ws = wb.active
    hdr_row = None
    for r in range(1, min(ws.max_row, 15) + 1):
        if norm(ws.cell(r, 1).value) == "name":
            hdr_row = r
            break
    if hdr_row is None:
        raise DeckError("Project Health: header row with 'Name' not found")
    cols = {norm(ws.cell(hdr_row, c).value): c for c in range(1, ws.max_column + 1)
            if ws.cell(hdr_row, c).value}

    def col(*keys):
        for k in keys:
            for name, c in cols.items():
                if name.startswith(k):
                    return c
        return None

    c_rev, c_gp = col("revenue"), col("gp%")
    c_del, c_pm, c_ct = col("delivery"), col("pm/lead"), col("contract")
    c_res, c_ai = col("resourcing"), col("ai adoption")
    c_opp, c_risk, c_act, c_osat = col("opportunit"), col("risks"), col("key actions"), col("osat")
    missing = [n for n, c in [("Revenue", c_rev), ("Delivery", c_del)] if c is None]
    if missing:
        raise DeckError(f"Project Health: missing columns {missing}")

    def val(r, c):
        return ws.cell(r, c).value if c else None

    projects, sheet_total, all_rows = [], None, 0
    current = None
    for r in range(hdr_row + 1, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if name is None or str(name).strip() == "":
            if num(val(r, c_rev)) is not None:
                sheet_total = num(val(r, c_rev))
            continue
        all_rows += 1
        indent = ws.cell(r, 1).alignment.indent or 0
        item = {
            "name": str(name).strip(), "rev": num(val(r, c_rev)), "gp": pct(val(r, c_gp)),
            "delivery": val(r, c_del), "pm": val(r, c_pm), "contract": val(r, c_ct),
            "resourcing": val(r, c_res), "ai": val(r, c_ai), "opps": val(r, c_opp),
            "risks": val(r, c_risk), "actions": val(r, c_act), "osat": val(r, c_osat),
            "status": worst(val(r, c_del)), "children": [],
        }
        item["indent"] = indent
        if indent == 0:
            current = item
            projects.append(item)
        elif current is not None:
            current["children"].append(item)
    # a sub-row is a "group" when the next row is indented deeper (it rolls up its own children)
    for p in projects:
        ch = p["children"]
        for k, c in enumerate(ch):
            c["group"] = k + 1 < len(ch) and ch[k + 1]["indent"] > c["indent"]
    top_total = sum(p["rev"] or 0 for p in projects)
    checks = []
    if sheet_total is not None and abs(top_total - sheet_total) > 1:
        checks.append(f"Health: top-level revenue {top_total:,.2f} vs sheet total {sheet_total:,.2f}")
    return {"projects": projects, "sheet_total": sheet_total, "top_total": top_total,
            "row_count": all_rows, "checks": checks}


# --------------------------------------------------------------------------- opportunities
OPP_COLS = OrderedDict([
    ("number", ["opp number"]),
    ("name", ["opp name"]),
    ("owner", ["opp owner name"]),
    ("value", ["oppty value @ pc ($m)"]),
    ("stage", ["current stage", "isc sales stage name"]),
    ("date", ["opp forecast date"]),
    ("category", ["sales forecast category shortname"]),
])
# Open Pipeline = these Sales Forecast Category Shortname values only
OPEN_CATEGORIES = ["Pipeline", "Best Case"]
DUE_DAYS = 15  # highlight opportunities whose forecast date is within this many days of the report date
CAT_COLOR = {"Pipeline": "#8a3ffc", "Best Case": "#0f62fe"}
OPEN_ORDER = ["Qualify", "Engage", "Design", "Propose", "Negotiate", "Closing"]
STAGE_ORDER = OPEN_ORDER + ["Won", "Lost"]


def load_opps(path: str) -> dict:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next((i for i, r in enumerate(rows[:20])
                  if any(norm(c) == "opp number" for c in r)), None)
    if hdr_i is None:
        raise DeckError("Opportunities: header row with 'Opp Number' not found")
    hdr = [norm(c) for c in rows[hdr_i]]
    idx, missing = {}, []
    for key, names in OPP_COLS.items():
        found = next((hdr.index(n) for n in names if n in hdr), None)
        if found is None:
            missing.append(names[0])
        idx[key] = found
    if missing:
        raise DeckError(f"Opportunities: missing columns {missing}")
    opps = []
    for r in rows[hdr_i + 1:]:
        if not r or idx["number"] >= len(r) or not r[idx["number"]]:
            continue
        d = r[idx["date"]]
        if isinstance(d, str):
            try:
                d = dt.datetime.fromisoformat(d.strip()[:10])
            except ValueError:
                d = None
        opps.append({
            "number": str(r[idx["number"]]).strip(),
            "name": str(r[idx["name"]] or "").strip(),
            "owner": str(r[idx["owner"]] or "Unassigned").strip(),
            "value": num(r[idx["value"]]) or 0.0,
            "stage": str(r[idx["stage"]] or "Unknown").strip(),
            "date": d,
            "category": str(r[idx["category"]] or "Unknown").strip(),
        })
    if not opps:
        raise DeckError("Opportunities: no data rows found")
    return {"opps": opps}


# --------------------------------------------------------------------------- charts (inline SVG)
def svg_bars(items, color="#0f62fe", height=240, value_fmt=fk, second=None, second_color="#8a3ffc",
             legend=None):
    """items: list of (label, value[, value2]). Vertical grouped bars."""
    if not items:
        return "<p class='muted'>No data</p>"
    w, pad_l, pad_b, pad_t = 760, 50, 46, 24
    n = len(items)
    vals = [abs(i[1] or 0) for i in items] + ([abs(i[2] or 0) for i in items] if second else [])
    vmax = max(vals) or 1
    slot = (w - pad_l - 10) / n
    groups = 2 if second else 1
    bw = min(46, slot * 0.7 / groups)
    ch = height - pad_b - pad_t
    out = [f"<svg viewBox='0 0 {w} {height}' class='chart' role='img'>"]
    for k in range(5):
        y = pad_t + ch * k / 4
        out.append(f"<line x1='{pad_l}' x2='{w - 10}' y1='{y:.1f}' y2='{y:.1f}' class='grid'/>")
        out.append(f"<text x='{pad_l - 6}' y='{y + 4:.1f}' class='ax' text-anchor='end'>"
                   f"{esc(value_fmt(vmax * (4 - k) / 4))}</text>")
    for j, it in enumerate(items):
        x0 = pad_l + slot * j + (slot - bw * groups) / 2
        for g in range(groups):
            v = it[1 + g] or 0
            h = ch * abs(v) / vmax
            c = (color if g == 0 else second_color)
            if v < 0:
                c = "#da1e28"
            x = x0 + g * bw
            out.append(f"<rect x='{x:.1f}' y='{pad_t + ch - h:.1f}' width='{bw - 3:.1f}' height='{h:.1f}' "
                       f"rx='3' fill='{c}'><title>{esc(it[0])}: {esc(value_fmt(v))}</title></rect>")
            out.append(f"<text x='{x + (bw - 3) / 2:.1f}' y='{pad_t + ch - h - 5:.1f}' class='val' "
                       f"text-anchor='middle'>{esc(value_fmt(v))}</text>")
        lab = str(it[0])
        lab = lab if len(lab) <= 16 else lab[:15] + "…"
        out.append(f"<text x='{pad_l + slot * j + slot / 2:.1f}' y='{height - pad_b + 18}' class='ax' "
                   f"text-anchor='middle'>{esc(lab)}</text>")
    if legend:
        lx = pad_l
        for txt, c in legend:
            out.append(f"<rect x='{lx}' y='{height - 14}' width='12' height='12' fill='{c}' rx='2'/>"
                       f"<text x='{lx + 16}' y='{height - 4}' class='ax'>{esc(txt)}</text>")
            lx += 24 + 8 * len(txt)
    out.append("</svg>")
    return "".join(out)


def hbars(items, color="#0f62fe", value_fmt=fk, max_items=12):
    """Horizontal bars as HTML (label, value)."""
    items = items[:max_items]
    if not items:
        return "<p class='muted'>No data</p>"
    vmax = max(abs(v) for _, v in items) or 1
    rows = []
    for lab, v in items:
        w = 100 * abs(v) / vmax
        rows.append(f"<div class='hb'><span class='hb-l' title='{esc(lab)}'>{esc(lab)}</span>"
                    f"<span class='hb-t'><span class='hb-b' style='width:{w:.1f}%;background:{color}'></span></span>"
                    f"<span class='hb-v'>{esc(value_fmt(v))}</span></div>")
    return "".join(rows)


def donut(parts, size=170):
    """parts: list of (label, value, color)."""
    total = sum(v for _, v, _ in parts) or 1
    r, cx, sw = 60, size / 2, 26
    circ = 2 * 3.14159265 * r
    off = 0
    out = [f"<svg viewBox='0 0 {size} {size}' class='donut'>"]
    for lab, v, c in parts:
        ln = circ * v / total
        out.append(f"<circle r='{r}' cx='{cx}' cy='{cx}' fill='none' stroke='{c}' stroke-width='{sw}' "
                   f"stroke-dasharray='{ln:.2f} {circ - ln:.2f}' stroke-dashoffset='{-off:.2f}' "
                   f"transform='rotate(-90 {cx} {cx})'><title>{esc(lab)}: {v}</title></circle>")
        off += ln
    out.append(f"<text x='{cx}' y='{cx + 2}' text-anchor='middle' class='donut-n'>{sum(v for _, v, _ in parts)}</text>"
               f"<text x='{cx}' y='{cx + 20}' text-anchor='middle' class='ax'>projects</text></svg>")
    return "".join(out)


# --------------------------------------------------------------------------- slides
STATUS_COLOR = {"On Track": "#24a148", "Issues": "#ff832b", "Blocked": "#da1e28", "Not set": "#8d8d8d"}
STATUS_ICON = {"On Track": "✔", "Issues": "⚠", "Blocked": "⛔", "Not set": "–"}
STATUS_CLS = {"On Track": "st-ok", "Issues": "st-iss", "Blocked": "st-blk", "Not set": "st-na"}
STATUSES = ["Blocked", "Issues", "On Track", "Not set"]


def badge(status):
    s = status if status in STATUS_CLS else "Not set"
    return f"<span class='badge {STATUS_CLS[s]}'>{STATUS_ICON[s]} {esc(s)}</span>"


def count_chips(counts, show_zero=True):
    return "".join(
        f"<span class='chip {STATUS_CLS[s]}' title='{esc(s)}'>{STATUS_ICON[s]} {esc(s)} <b>{counts.get(s, 0)}</b></span>"
        for s in STATUSES if show_zero or counts.get(s, 0))


def leaf_counts(children):
    c = {s: 0 for s in STATUSES}
    for x in children:
        if not x.get("group"):
            c[x["status"]] += 1
    return c


def kpi_cat(title, value, count, share, tone, other_label, other_value):
    """KPI card with a ring showing share of Open Pipeline plus a split bar infographic."""
    share = max(0.0, min(1.0, share or 0.0))
    r, c = 26, 2 * 3.14159265 * 26
    ring = (f"<svg viewBox='0 0 64 64' class='ring' aria-hidden='true'>"
            f"<circle cx='32' cy='32' r='{r}' fill='none' stroke='rgba(255,255,255,.25)' stroke-width='8'/>"
            f"<circle cx='32' cy='32' r='{r}' fill='none' stroke='#fff' stroke-width='8' stroke-linecap='round' "
            f"stroke-dasharray='{c * share:.2f} {c:.2f}' transform='rotate(-90 32 32)'/>"
            f"<text x='32' y='37' text-anchor='middle' class='ring-t'>{share * 100:.0f}%</text></svg>")
    return (f"<div class='kpi kpi-cat {tone}'><div class='kpi-row'><div>"
            f"<div class='kpi-t'>{esc(title)}</div><div class='kpi-v'>{esc(value)}</div>"
            f"<div class='kpi-s'>{count} opportunities · {share * 100:.1f}% of Open Pipeline</div></div>{ring}</div>"
            f"<div class='split' title='{esc(title)} vs {esc(other_label)}'><span style='width:{share * 100:.1f}%'></span></div>"
            f"<div class='split-l'><span>{esc(title)}</span><span>{esc(other_label)} {esc(other_value)}</span></div></div>")


def kpi(title, value, sub="", tone="teal"):
    return (f"<div class='kpi {tone}'><div class='kpi-t'>{esc(title)}</div>"
            f"<div class='kpi-v'>{esc(value)}</div><div class='kpi-s'>{sub}</div></div>")


def cell_text(v, limit=160):
    s = " ".join(str(v or "").split())
    if s.lower() in ("none", "-", ".", "na", "n/a"):
        return ""
    return esc(s if len(s) <= limit else s[:limit - 1] + "…")


def build(fin, health, opps, report_date, sources):
    slides = []
    # Years are dynamic: the latest year in the file is the current year, the prior one is the baseline.
    years = sorted(fin["blocks"].keys())
    if not years:
        raise DeckError("Financials: no yearly block (Tower table) found in the workbook")
    cur = years[-1]
    prev = years[-2] if len(years) >= 2 else None
    b26 = fin["blocks"][cur]              # b26 = current-year block
    b25 = fin["blocks"].get(prev) if prev else None   # b25 = prior-year block (may be None)
    q26 = [p for p in b26["periods"] if not p[0].lower().startswith("year")]
    fy26_label = next(p[0] for p in b26["periods"] if p[0].lower().startswith("year"))
    fy26 = b26["total"]["vals"][fy26_label]
    fy25 = None
    if b25:
        fy25_label = next(p[0] for p in b25["periods"] if p[0].lower().startswith("year"))
        fy25 = b25["total"]["vals"][fy25_label]
    # pure-forecast quarters only (Q3 "Actuals (Jul+Aug) + Forecast (Sep)" is mostly actuals)
    fc_quarters = [lbl for lbl, st in q26 if st.lower().startswith("forecast")]
    fc_rev = sum(b26["total"]["vals"][q]["rev"] or 0 for q in fc_quarters)

    projects = health["projects"]
    status_counts = OrderedDict((s, 0) for s in ["On Track", "Issues", "Blocked", "Not set"])
    for p in projects:
        status_counts[p["status"]] += 1
    at_risk = [p for p in projects if p["status"] in ("Issues", "Blocked")]
    sub_items = [c for p in projects for c in p["children"]]
    sub_leaves = [c for c in sub_items if not c.get("group")]
    sub_risk = [c for c in sub_leaves if c["status"] in ("Issues", "Blocked")]
    sub_leaf = leaf_counts(sub_items)

    ol = opps["opps"]
    total_val = sum(o["value"] for o in ol)
    by_stage = defaultdict(lambda: [0, 0.0])
    for o in ol:
        by_stage[o["stage"]][0] += 1
        by_stage[o["stage"]][1] += o["value"]
    open_cat_l = [c.lower() for c in OPEN_CATEGORIES]
    open_opps = [o for o in ol if o["category"].lower() in open_cat_l]
    open_val = sum(o["value"] for o in open_opps)
    by_cat = OrderedDict((c, [0, 0.0]) for c in OPEN_CATEGORIES)
    for o in open_opps:
        c = next(k for k in OPEN_CATEGORIES if k.lower() == o["category"].lower())
        by_cat[c][0] += 1
        by_cat[c][1] += o["value"]
    all_cat = defaultdict(lambda: [0, 0.0])
    for o in ol:
        all_cat[o["category"]][0] += 1
        all_cat[o["category"]][1] += o["value"]
    cat_sub = " + ".join(f"{k} ${v[1] / 1e6:,.2f}M" for k, v in by_cat.items())
    pl, bc = by_cat["Pipeline"], by_cat["Best Case"]
    cat_cards = (
        kpi_cat("Pipeline", f"${pl[1] / 1e6:,.2f}M", pl[0], pl[1] / open_val if open_val else 0, "purple",
                "Best Case", f"${bc[1] / 1e6:,.2f}M")
        + kpi_cat("Best Case", f"${bc[1] / 1e6:,.2f}M", bc[0], bc[1] / open_val if open_val else 0, "orange",
                  "Pipeline", f"${pl[1] / 1e6:,.2f}M"))
    won_val = by_stage.get("Won", [0, 0.0])[1]
    lost_val = by_stage.get("Lost", [0, 0.0])[1]
    win_rate = won_val / (won_val + lost_val) if (won_val + lost_val) else None

    # shared pipeline KPI row (used on the Executive Summary and the Pipeline Overview slide)
    pipeline_kpis = (
        kpi('Open Pipeline', f"${open_val / 1e6:,.2f}M", f"{' + '.join(OPEN_CATEGORIES)} · {len(open_opps)} opps", 'orange')
        + cat_cards
        + kpi('Won', f"${won_val / 1e6:,.2f}M", f"{by_stage.get('Won', [0])[0]} opportunities", 'green')
        + kpi('Lost', f"${lost_val / 1e6:,.2f}M", f"{by_stage.get('Lost', [0])[0]} · win rate {fp(win_rate)}", 'red'))

    yoy = ((fy26["rev"] - fy25["rev"]) / fy25["rev"]) if fy25 and fy25["rev"] else None
    yoy_txt = f"{'▲' if (yoy or 0) >= 0 else '▼'} {fp(yoy)} vs FY{prev % 100:02d} ({fm(fy25['rev'])})" if yoy is not None and prev else ""

    # ---- opportunities whose forecast date falls within the next DUE_DAYS days (not yet Won/Lost)
    def days_left(o):
        return (o["date"].date() - report_date).days if o["date"] else None

    due_soon = sorted((o for o in ol if o["stage"] not in ("Won", "Lost")
                       and days_left(o) is not None and 0 <= days_left(o) <= DUE_DAYS),
                      key=lambda o: (o["date"], -o["value"]))
    due_ids = {o["number"] for o in due_soon}
    # overdue = still open (not Won/Lost) but forecast date already before the report date
    overdue = sorted((o for o in ol if o["stage"] not in ("Won", "Lost")
                      and days_left(o) is not None and days_left(o) < 0),
                     key=lambda o: (o["date"], -o["value"]))
    over_ids = {o["number"] for o in overdue}
    over_val = sum(o["value"] for o in overdue)
    due_val = sum(o["value"] for o in due_soon)
    win_end = report_date + dt.timedelta(days=DUE_DAYS)

    def urgency(o):
        """Graded highlight for due-soon rows: the nearer the date, the hotter."""
        d = days_left(o)
        if d is None or o["number"] not in due_ids:
            return ""
        if d <= 3:
            return "u3"
        if d <= 7:
            return "u7"
        return "u15"

    def opp_num(o):
        if o["number"] in over_ids:
            return (f"<span class='overdue' title='Forecast date passed {-days_left(o)} day(s) ago'>"
                    f"⚠ {esc(o['number'])}</span>")
        if o["number"] in due_ids:
            d = days_left(o)
            flame = "🔥 " if d <= 3 else ""
            return (f"<span class='due {urgency(o)}' title='Forecast date in {d} day(s)'>{flame}⏰ {esc(o['number'])}</span>")
        return esc(o["number"])

    def opp_date(o):
        if not o["date"]:
            return "–"
        s = o["date"].strftime('%d-%b-%Y')
        if o["number"] in over_ids:
            s += f" <span class='over-d'>{-days_left(o)}d overdue</span>"
        elif o["number"] in due_ids:
            d = days_left(o)
            s += f" <span class='due-d'>{'today' if d == 0 else f'in {d}d'}</span>"
        return s

    def opp_row(o):
        cls = (" class='over-row'" if o["number"] in over_ids
               else f" class='due-row {urgency(o)}'" if o["number"] in due_ids else "")
        return (f"<tr{cls}><td class='mono'>{opp_num(o)}</td><td>{esc(o['name'])}</td><td>{esc(o['owner'])}</td>"
                f"<td class='n'>${o['value'] / 1e6:,.3f}M</td><td>{esc(o['stage'])}</td>"
                f"<td>{opp_date(o)}</td></tr>")
    ohead = "<thead><tr><th>Opp Number</th><th>Opp Name</th><th>Opp Owner</th><th>Value @ PC ($M)</th><th>Current Stage</th><th>Forecast Date</th></tr></thead>"
    due_legend = (f"<p class='muted'><span class='due'>⏰ Opp Number</span> = forecast date within {DUE_DAYS} days "
                  f"({report_date:%d-%b} – {win_end:%d-%b-%Y}), not yet Won/Lost · {len(due_soon)} opportunities"
                  f" &nbsp;|&nbsp; <span class='overdue'>⚠ Opp Number</span> = forecast date already passed, still open"
                  f" · {len(overdue)} opportunities</p>")
    over_rows = "".join(
        f"<tr class='over-row'><td class='mono'>{opp_num(o)}</td><td>{esc(o['name'])}</td><td>{esc(o['owner'])}</td>"
        f"<td class='n'>${o['value'] / 1e6:,.3f}M</td><td>{esc(o['stage'])}</td><td>{esc(o['category'])}</td>"
        f"<td>{opp_date(o)}</td></tr>" for o in overdue)
    watch_head = ("<thead><tr><th>Opp Number</th><th>Opp Name</th><th>Opp Owner</th>"
                  "<th>Value @ PC ($M)</th><th>Current Stage</th><th>Forecast Category</th><th>Forecast Date</th></tr></thead>")
    over_rows = "".join(
        f"<tr class='over-row'><td class='mono'>{opp_num(o)}</td><td>{esc(o['name'])}</td><td>{esc(o['owner'])}</td>"
        f"<td class='n'>${o['value'] / 1e6:,.3f}M</td><td>{esc(o['stage'])}</td><td>{esc(o['category'])}</td>"
        f"<td>{opp_date(o)}</td></tr>" for o in overdue)
    # due list sorted nearest-first so the most urgent is on top
    due_rows = "".join(
        f"<tr class='due-row {urgency(o)}'><td class='mono'>{opp_num(o)}</td><td>{esc(o['name'])}</td><td>{esc(o['owner'])}</td>"
        f"<td class='n'>${o['value'] / 1e6:,.3f}M</td><td>{esc(o['stage'])}</td><td>{esc(o['category'])}</td>"
        f"<td>{opp_date(o)}</td></tr>" for o in sorted(due_soon, key=lambda o: (days_left(o), -o["value"])))
    due_tbl = (f"<div class='scroll'><table class='tbl' data-filter data-selects='2,4,5' data-valcol='3' data-badge='wt-due'>{watch_head}<tbody>{due_rows}</tbody></table></div>"
               if due_soon else "<p class='muted'>No open opportunities with a forecast date in this window.</p>")
    over_tbl = (f"<div class='scroll'><table class='tbl' data-filter data-selects='2,4,5' data-valcol='3' data-badge='wt-over'>{watch_head}<tbody>{over_rows}</tbody></table></div>"
                if overdue else "<p class='muted'>No open opportunities past their forecast date.</p>")
    near = sum(1 for o in due_soon if (days_left(o) or 99) <= 3)
    near_txt = f" · <span class='hot-k'>🔥 {near} within 3 days</span>" if near else ""
    watch_panel = f"""
      <div class='card watch'>
        <div class='watch-tabs' role='tablist'>
          <button class='wt on' role='tab' aria-selected='true' data-wt='due'>⏰ Due in {DUE_DAYS} days
            <span class='wt-b' id='wt-due' data-base='{len(due_soon)} · ${due_val / 1e6:,.2f}M'>{len(due_soon)} · ${due_val / 1e6:,.2f}M</span></button>
          <button class='wt' role='tab' aria-selected='false' data-wt='over'>⚠ Overdue
            <span class='wt-b' id='wt-over' data-base='{len(overdue)} · ${over_val / 1e6:,.2f}M'>{len(overdue)} · ${over_val / 1e6:,.2f}M</span></button>
        </div>
        <div class='wt-pane on' data-wt='due'>
          <p class='muted'>Open opportunities with a forecast date {report_date:%d-%b} – {win_end:%d-%b-%Y}{near_txt}. Rows closer to the date are highlighted more strongly.</p>
          {due_tbl}</div>
        <div class='wt-pane' data-wt='over'>
          <p class='muted'>Open opportunities whose forecast date has already passed ({len(overdue)} · ${over_val / 1e6:,.2f}M). Needs re-forecasting or closing.</p>
          {over_tbl}</div>
      </div>"""
    over_card = ""
    due_card = watch_panel

    # ---- 1 executive summary
    # stable per-programme id so tiles can deep-link to the drill-down accordion
    def prog_id(name):
        return "prog-" + re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")

    order = {"Blocked": 0, "Issues": 1, "On Track": 2, "Not set": 3}

    # one infographic tile per STATUS. Headline number = count of SUB-PROJECTS (leaf rows)
    # in that status across all 9 programmes. A share ring + bar echo the pipeline KPI cards.
    # Programme chips below deep-link into the drill-down accordion.
    STAT_TONE = {"On Track": "green", "Issues": "orange", "Blocked": "red", "Not set": "purple"}
    sub_total = sum(sub_leaf[s] for s in STATUSES) or 1

    def status_tile(status):
        count = sub_leaf[status]
        share = count / sub_total
        r, c = 26, 2 * 3.14159265 * 26
        ring = (f"<svg viewBox='0 0 64 64' class='ring' aria-hidden='true'>"
                f"<circle cx='32' cy='32' r='{r}' fill='none' stroke='rgba(255,255,255,.25)' stroke-width='8'/>"
                f"<circle cx='32' cy='32' r='{r}' fill='none' stroke='#fff' stroke-width='8' stroke-linecap='round' "
                f"stroke-dasharray='{c * share:.2f} {c:.2f}' transform='rotate(-90 32 32)'/>"
                f"<text x='32' y='37' text-anchor='middle' class='ring-t'>{share * 100:.0f}%</text></svg>")
        members = sorted((p for p in projects if leaf_counts(p["children"])[status]),
                         key=lambda p: -leaf_counts(p["children"])[status])
        chips = "".join(
            f"<a class='prog-chip tile-link' href='#prog' data-prog='{prog_id(p['name'])}' role='button' "
            f"tabindex='0' title='Open {esc(p['name'])} in the Programme Drill-down'>"
            f"{esc(p['name'])}<span class='pc-sub'>{leaf_counts(p['children'])[status]}</span></a>"
            for p in members)
        return (f"<div class='kpi kpi-cat {STAT_TONE[status]}'>"
                f"<div class='kpi-row'><div><div class='kpi-t'>{STATUS_ICON[status]} {esc(status)}</div>"
                f"<div class='kpi-v'>{count}</div>"
                f"<div class='kpi-s'>sub-projects · {share * 100:.1f}% of {sub_total}</div></div>{ring}</div>"
                f"<div class='split'><span style='width:{share * 100:.1f}%'></span></div>"
                f"<div class='stile-chips'>{chips or '<span class=lgt>none</span>'}</div></div>")

    alerts = "".join(status_tile(s) for s in ["On Track", "Issues", "Blocked"])
    sub_donut_parts = [(s, sub_leaf[s], STATUS_COLOR[s]) for s in ["On Track", "Issues", "Blocked", "Not set"] if sub_leaf[s]]
    sub_donut_legend = "".join(
        f"<div class='hl-row'><span class='dot' style='background:{STATUS_COLOR[s]}'></span>"
        f"<span class='hl-n'>{STATUS_ICON[s]} {esc(s)}</span><b>{sub_leaf[s]}</b>"
        f"<span class='muted'>{round(sub_leaf[s] * 100 / sub_total)}%</span></div>"
        for s in ["On Track", "Issues", "Blocked", "Not set"] if sub_leaf[s])
    slides.append(("Executive Summary", f"""
      <div class='kpis'>
        {kpi(f'FY{cur} Revenue (Act + Fcst)', fm(fy26['rev']), yoy_txt, 'teal')}
        {kpi(f'FY{cur} GP%', fp(fy26['gp']), f"Cost {fm(fy26['cost'])}" + (f" · FY{prev % 100:02d} GP {fp(fy25['gp'])}" if fy25 else ''), 'green')}
        {kpi('Forecast Revenue (' + ', '.join(fc_quarters) + ')', fm(fc_rev), 'Remaining forecast quarters', 'blue')}
      </div>
      <h3 class='sec-h'>Opportunity Pipeline — overview</h3>
      <div class='kpis'>{pipeline_kpis}</div>
      <div class='grid2'>
        <div class='card'><h3>{cur} Quarterly Revenue</h3>
          {svg_bars([(lbl, b26['total']['vals'][lbl]['rev']) for lbl, _ in q26], height=220, value_fmt=fm)}
          <p class='muted'>{' · '.join(f"{esc(l)}: {esc(s)}" for l, s in q26)}</p></div>
        <div class='card'><h3>Sub-project Health — {sub_total} sub-projects by status <span class='muted'>(click a programme for details)</span></h3>
          <div class='sub-health'>
            <div class='sub-donut'>{donut(sub_donut_parts)}<div class='hl'>{sub_donut_legend}</div></div>
            <div class='stiles'>{alerts}</div>
          </div></div>
      </div>
      {over_card}
      {due_card}"""))

    # ---- 2 financial 2026 by quarter
    rows = ""
    for t in b26["towers"] + [b26["total"]]:
        cls = " class='tot'" if t is b26["total"] else ""
        rows += f"<tr{cls}><td>{esc(t['tower'])}</td>" + "".join(
            f"<td class='n'>{fk(t['vals'][l]['rev'])}</td><td class='n gp{' neg' if (t['vals'][l]['gp'] or 0) < 0 else ''}'>{fp(t['vals'][l]['gp'])}</td>"
            for l, _ in b26["periods"]) + "</tr>"
    head = "".join(f"<th colspan='2'>{esc(l)}<br><small>{esc(s)}</small></th>" for l, s in b26["periods"])
    sub = "".join("<th>Rev</th><th>GP%</th>" for _ in b26["periods"])
    slides.append((f"FY{cur} Financials by Tower – Actuals & Forecast", f"""
      <div class='card'><table class='tbl'><thead><tr><th rowspan='2'>Tower</th>{head}</tr><tr>{sub}</tr></thead>
      <tbody>{rows}</tbody></table></div>"""))

    # ---- 3 2025 vs 2026 by tower
    if b25:
        def key(n):
            return norm(n).split(" (")[0].split(" w")[0]
        m25 = {key(t["tower"]): t for t in b25["towers"]}
        items, trows = [], ""
        for t in b26["towers"]:
            r26 = t["vals"][fy26_label]["rev"]
            t25 = m25.get(key(t["tower"]))
            r25 = t25["vals"][fy25_label]["rev"] if t25 else None
            items.append((t["tower"], r25 or 0, r26 or 0))
            d = (r26 - r25) / r25 if r25 and r26 is not None else None
            trows += (f"<tr><td>{esc(t['tower'])}</td><td class='n'>{fk(r25)}</td><td class='n'>{fk(r26)}</td>"
                      f"<td class='n{' neg' if (d or 0) < 0 else ' pos'}'>{fp(d) if d is not None else 'new'}</td>"
                      f"<td class='n'>{fp(t25['vals'][fy25_label]['gp']) if t25 else '–'}</td><td class='n'>{fp(t['vals'][fy26_label]['gp'])}</td></tr>")
        trows += (f"<tr class='tot'><td>Grand Total</td><td class='n'>{fk(fy25['rev'])}</td><td class='n'>{fk(fy26['rev'])}</td>"
                  f"<td class='n'>{fp(yoy)}</td><td class='n'>{fp(fy25['gp'])}</td><td class='n'>{fp(fy26['gp'])}</td></tr>")
        slides.append((f"FY{prev} vs FY{cur} – Entire Year by Tower", f"""
          <div class='grid2'>
            <div class='card'><h3>Revenue by Tower</h3>{svg_bars(items, color='#a6c8ff', second=True, second_color='#0f62fe', height=280, legend=[(f'FY{prev}', '#a6c8ff'), (f'FY{cur}', '#0f62fe')])}</div>
            <div class='card'><table class='tbl'><thead><tr><th>Tower</th><th>FY{prev % 100:02d} Rev</th><th>FY{cur % 100:02d} Rev</th><th>YoY</th><th>FY{prev % 100:02d} GP%</th><th>FY{cur % 100:02d} GP%</th></tr></thead>
            <tbody>{trows}</tbody></table></div>
          </div>"""))

    # ---- 4 project health overview
    donut_parts = [(s, c, STATUS_COLOR[s]) for s, c in status_counts.items() if c]
    legend = "".join(f"<div><span class='dot' style='background:{STATUS_COLOR[s]}'></span>{esc(s)}: <b>{c}</b></div>"
                     for s, c in status_counts.items())
    prow = ""
    for p in sorted(projects, key=lambda x: -(x["rev"] or 0)):
        prow += (f"<tr><td>{esc(p['name'])}</td><td>{esc(p['pm'] or '–')}</td><td>{esc(p['contract'] or '–')}</td>"
                 f"<td class='n'>{fk(p['rev'])}</td><td class='n'>{fp(p['gp'])}</td><td>{badge(p['status'])}</td>"
                 f"<td>{badge(worst(p['resourcing']))}</td><td>{badge(worst(p['ai']))}</td><td class='n'>{len(p['children'])}</td></tr>")
    slides.append(("Project Health – Transformation Programmes", f"""
      <div class='grid-health'>
        <div class='card center'><h3>Delivery Status</h3>{donut(donut_parts)}<div class='legend'>{legend}</div>
          <p class='muted'>2026 revenue {fm(health['top_total'])}</p></div>
        <div class='card'><table class='tbl'><thead><tr><th>Programme</th><th>PM / Lead</th><th>Contract</th><th>Rev 2026</th><th>GP%</th>
          <th>Delivery</th><th>Resourcing</th><th>AI adoption</th><th>Sub-projects</th></tr></thead><tbody>{prow}</tbody></table></div>
      </div>"""))

    # ---- 4b programme drill-down accordion (root level -> sub levels)
    acc = ""
    for p in sorted(projects, key=lambda x: (order[x["status"]], -(x["rev"] or 0))):
        cnt = leaf_counts(p["children"])
        n_leaf = sum(cnt.values())
        if p["children"]:
            body_rows = "".join(
                f"<tr class='{'grp' if c.get('group') else ''}'>"
                f"<td style='padding-left:{8 + 7 * c['indent']}px'>{'▸ ' if c.get('group') else ''}{esc(c['name'])}</td>"
                f"<td>{badge(c['status'])}</td><td>{badge(worst(c['resourcing']))}</td><td>{badge(worst(c['ai']))}</td>"
                f"<td>{esc(c['pm'] or '–')}</td><td class='n'>{fk(c['rev'])}</td><td class='n'>{fp(c['gp'])}</td>"
                f"<td>{cell_text(c['risks'], 150) or '–'}</td></tr>" for c in p["children"])
            body = (f"<table class='tbl'><thead><tr><th>Sub-project</th><th>Delivery</th><th>Resourcing</th><th>AI adoption</th>"
                    f"<th>PM / Lead</th><th>Rev 2026</th><th>GP%</th><th>Risks &amp; Issues</th></tr></thead><tbody>{body_rows}</tbody></table>"
                    f"<p class='muted'>▸ = grouping row (rolls up the rows beneath it; not counted in the totals)</p>")
        else:
            body = f"<p class='muted'>No sub-projects. Risks: {cell_text(p['risks'], 300) or '–'}</p>"
        bar = "".join(f"<span class='{STATUS_CLS[s]}' style='width:{100 * cnt[s] / n_leaf:.1f}%' title='{esc(s)}: {cnt[s]}'></span>"
                      for s in STATUSES if n_leaf and cnt[s])
        acc += (f"<details id='{prog_id(p['name'])}' class='acc {STATUS_CLS[p['status']]}'{' open' if p['status'] == 'Blocked' else ''}>"
                f"<summary><span class='acc-n'>{esc(p['name'])}</span>{badge(p['status'])}"
                f"<span class='acc-m'>{esc(p['pm'] or '–')} · Rev {fk(p['rev'])} · GP {fp(p['gp'])}</span>"
                f"<span class='acc-c'>{count_chips(cnt) if n_leaf else '<span class=muted>no sub-projects</span>'}</span>"
                f"<span class='acc-bar'>{bar}</span></summary><div class='acc-b'>{body}</div></details>")
    root_chips = count_chips(status_counts)
    slides.append(("Project Health – Programme Drill-down", f"""
      <div class='card'><div class='acc-top'>
        <div><b>Root level ({len(projects)} programmes)</b><div>{root_chips}</div></div>
        <div><b>Sub level ({len(sub_leaves)} sub-projects)</b><div>{count_chips(sub_leaf)}</div></div>
        <div class='acc-btns'><button type='button' onclick="document.querySelectorAll('details.acc').forEach(d=>d.open=true)">Expand all</button>
          <button type='button' onclick="document.querySelectorAll('details.acc').forEach(d=>d.open=false)">Collapse all</button></div>
      </div></div>
      {acc}"""))

    # ---- 5 risks & actions
    risk_items = [p for p in projects if p["status"] in ("Issues", "Blocked") or p["risks"]]
    rrows = "".join(
        f"<tr><td><b>{esc(p['name'])}</b><br>{badge(p['status'])}</td><td>{cell_text(p['risks'], 260) or '–'}</td>"
        f"<td>{cell_text(p['actions'], 260) or '–'}</td><td>{cell_text(p['opps'], 200) or '–'}</td></tr>"
        for p in risk_items)
    srows = "".join(
        f"<tr><td>{esc(c['name'])}</td><td>{badge(c['status'])}</td><td class='n'>{fk(c['rev'])}</td><td>{cell_text(c['risks'], 140) or '–'}</td></tr>"
        for c in sub_risk)
    slides.append(("Risks, Issues & Key Actions", f"""
      <div class='card'><table class='tbl wrap'><thead><tr><th style='width:16%'>Programme</th><th>Risks &amp; Issues</th><th>Key Actions</th><th>Opportunities</th></tr></thead>
      <tbody>{rrows or "<tr><td colspan='4'>No risks reported</td></tr>"}</tbody></table></div>
      <div class='card'><h3>Flagged sub-projects ({len(sub_risk)})</h3><table class='tbl'><thead><tr><th>Sub-project</th><th>Delivery</th><th>Rev 2026</th><th>Risk</th></tr></thead>
      <tbody>{srows or "<tr><td colspan='4'>None</td></tr>"}</tbody></table></div>"""))

    # ---- 6 pipeline overview
    stages = [s for s in STAGE_ORDER if s in by_stage] + sorted(s for s in by_stage if s not in STAGE_ORDER)
    months = defaultdict(lambda: [0, 0.0])
    for o in open_opps:
        k = o["date"].strftime("%b %Y") if o["date"] else "No date"
        months[(o["date"].strftime("%Y-%m") if o["date"] else "9999", k)][0] += 1
        months[(o["date"].strftime("%Y-%m") if o["date"] else "9999", k)][1] += o["value"]
    srows = "".join(f"<tr><td>{esc(s)}</td><td class='n'>{by_stage[s][0]}</td><td class='n'>${by_stage[s][1] / 1e6:,.2f}M</td></tr>" for s in stages)
    slides.append(("Opportunity Pipeline – Overview", f"""
      <div class='kpis'>{pipeline_kpis}</div>
      <div class='card'><h3>Open Pipeline by Sales Forecast Category</h3>
        <table class='tbl'><thead><tr><th>Category</th><th>#</th><th>Value</th><th>Share of Open Pipeline</th></tr></thead><tbody>
        {''.join(f"<tr><td><span class='dot' style='background:{CAT_COLOR[k]}'></span>{esc(k)}</td><td class='n'>{v[0]}</td><td class='n'>${v[1] / 1e6:,.2f}M</td><td class='n'>{fp(v[1] / open_val if open_val else None)}</td></tr>" for k, v in by_cat.items())}
        <tr class='tot'><td>Open Pipeline</td><td class='n'>{len(open_opps)}</td><td class='n'>${open_val / 1e6:,.2f}M</td><td class='n'>100.0%</td></tr></tbody></table>
        <p class='muted'>Other categories (not in Open Pipeline): {' · '.join(f"{esc(k)}: {v[0]} / ${v[1] / 1e6:,.2f}M" for k, v in sorted(all_cat.items()) if k.lower() not in open_cat_l)} · Total all opportunities ${total_val / 1e6:,.2f}M</p></div>
      <div class='grid2'>
        <div class='card'><h3>Value by Current Stage ($)</h3>{svg_bars([(s, by_stage[s][1]) for s in stages], color='#009d9a', height=240)}
          <table class='tbl'><thead><tr><th>Stage</th><th>#</th><th>Value</th></tr></thead><tbody>{srows}</tbody></table></div>
        <div class='card'><h3>Open Pipeline by Forecast Month ($)</h3>{svg_bars([(k[1], v[1]) for k, v in sorted(months.items())], color='#8a3ffc', height=240)}
          <p class='muted'>{' · '.join(f"{k[1]}: {v[0]} opps" for k, v in sorted(months.items()))}</p></div>
      </div>"""))

    # ---- 7 by owner
    owners = defaultdict(lambda: [0, 0.0, 0.0])
    for o in ol:
        owners[o["owner"]][0] += 1
        owners[o["owner"]][1] += o["value"]
        if o["category"].lower() in open_cat_l:
            owners[o["owner"]][2] += o["value"]
    orank = sorted(owners.items(), key=lambda kv: -kv[1][2])
    orows = "".join(f"<tr><td>{esc(k)}</td><td class='n'>{v[0]}</td><td class='n'>${v[1] / 1e6:,.3f}M</td><td class='n'>${v[2] / 1e6:,.3f}M</td></tr>" for k, v in orank)
    slides.append(("Opportunity Pipeline – By Owner", f"""
      <div class='grid2'>
        <div class='card'><h3>Open pipeline by owner (top 12)</h3>{hbars([(k, v[2]) for k, v in orank if v[2]], color='#0f62fe')}</div>
        <div class='card scroll'><table class='tbl'><thead><tr><th>Opp Owner</th><th>#</th><th>Total Value</th><th>Open Value</th></tr></thead><tbody>{orows}</tbody></table></div>
      </div>"""))

    # ---- 8 top open opportunities
    top = sorted(open_opps, key=lambda o: -o["value"])[:15]
    slides.append(("Top 15 Open Opportunities", f"""
      {due_legend}
      <div class='card'><table class='tbl' data-filter data-selects='2,4' data-flags>{ohead}<tbody>{''.join(opp_row(o) for o in top)}</tbody></table></div>"""))

    # ---- 9 full list
    full = sorted(ol, key=lambda o: (STAGE_ORDER.index(o["stage"]) if o["stage"] in STAGE_ORDER else 99, -o["value"]))
    slides.append((f"All Opportunities ({len(ol)})", f"""
      {due_legend}
      <div class='card'><div class='scroll tall'><table class='tbl' data-filter data-selects='2,4' data-flags>{ohead}<tbody>{''.join(opp_row(o) for o in full)}</tbody></table></div></div>"""))

    # ---- 10 data notes
    notes = b26["checks"] + (b25["checks"] if b25 else []) + health["checks"]
    notes_html = "".join(f"<li class='warn'>{esc(n)}</li>" for n in notes) or "<li class='ok'>All totals reconcile with source Grand Total rows.</li>"
    src = "".join(f"<li><b>{esc(k)}:</b> {esc(os.path.basename(v))} <span class='muted'>(auto-detected by content · modified {dt.datetime.fromtimestamp(os.path.getmtime(v)):%d-%b-%Y %H:%M})</span></li>" for k, v in sources.items())
    slides.append(("Data Sources & Quality Notes", f"""
      <div class='grid2'>
        <div class='card'><h3>Sources</h3><ul>{src}</ul>
          <h3>Method</h3><ul>
            <li>Financials: sheet '{esc(fin['sheet'])}'; GP% recomputed as (Rev − Cost) / Rev.</li>
            <li>Project health: only top-level programmes (no indent) counted – {len(projects)} programmes, {len(sub_leaves)} lowest-level sub-projects ({len(sub_items) - len(sub_leaves)} grouping rows excluded from counts); revenue {fm(health['top_total'])} vs sheet total {fm(health['sheet_total'])}.</li>
            <li>Mixed delivery statuses (e.g. "Issues, On Track") are rated by the worst value.</li>
            <li>Open Pipeline = opportunities whose Sales Forecast Category Shortname is {' or '.join(OPEN_CATEGORIES)} (Commit, Omitted, Closed excluded).</li>
            <li>Opportunities: 'Current Stage' = ISC Sales Stage Name. Values in the source column are in dollars despite the "($M)" header; shown here converted to $M.</li>
            <li>File matching: each input is identified by the sheets and columns inside it, so weekly file names can change without any configuration.</li>
          </ul></div>
        <div class='card'><h3>Reconciliation checks</h3><ul>{notes_html}</ul></div>
      </div>"""))
    return slides


CSS = """
*{box-sizing:border-box}body{margin:0;font-family:'IBM Plex Sans',-apple-system,'Segoe UI',Helvetica,Arial,sans-serif;background:#e8ecf2;color:#161616}
.top{background:linear-gradient(90deg,#0b1a33,#13284d);color:#fff;display:flex;align-items:center;justify-content:space-between;padding:10px 26px;position:sticky;top:0;z-index:5}
.brand{display:flex;align-items:center;gap:14px}.logo{background:#0f62fe;border-radius:8px;width:44px;height:44px;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:15px;letter-spacing:.5px}
.brand h1{font-size:19px;margin:0}.brand small{color:#a6c8ff;font-size:12px}
.period{display:flex;gap:10px;align-items:center}.pill{background:#24a148;padding:6px 14px;border-radius:16px;font-weight:600;font-size:13px}.date{background:#fff;color:#0b1a33;padding:6px 14px;border-radius:6px;font-weight:700;font-size:13px}
.tabs{background:#13284d;display:flex;gap:2px;padding:0 20px;overflow-x:auto;position:sticky;top:64px;z-index:4}
.tabs button{background:none;border:0;color:#c6d3e6;padding:10px 14px;font-size:13px;cursor:pointer;white-space:nowrap;border-bottom:3px solid transparent}
.tabs button.on{color:#fff;border-bottom-color:#33b1ff;background:#1c3561}
.slide{display:none;padding:22px 28px 70px;min-height:calc(100vh - 110px)}.slide.on{display:block}
.slide h2{margin:0 0 16px;font-size:20px;border-left:5px solid #009d9a;padding-left:10px;text-transform:uppercase;letter-spacing:.4px;color:#0b1a33}
.card{background:#fff;border-radius:10px;padding:16px 18px;box-shadow:0 1px 3px rgba(0,0,0,.08);margin-bottom:16px;overflow:hidden}
.card h3{margin:0 0 10px;font-size:14px;color:#393939;text-transform:uppercase;letter-spacing:.3px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px;margin-bottom:16px}
.kpi-row{display:flex;justify-content:space-between;align-items:flex-start;gap:8px}.ring{width:64px;height:64px;flex:none}.ring-t{font-size:14px;font-weight:700;fill:#fff}
.split{height:8px;background:rgba(255,255,255,.25);border-radius:4px;margin-top:10px;overflow:hidden}.split span{display:block;height:100%;background:#fff;border-radius:4px}
.split-l{display:flex;justify-content:space-between;font-size:11px;opacity:.9;margin-top:4px}
.purple{background:linear-gradient(135deg,#491d8b,#8a3ffc)}
.kpi{border-radius:10px;padding:14px 16px;color:#fff;box-shadow:0 2px 6px rgba(0,0,0,.12)}
.kpi-t{font-size:12px;text-transform:uppercase;opacity:.9;letter-spacing:.3px}.kpi-v{font-size:30px;font-weight:700;margin:6px 0}.kpi-s{font-size:12px;opacity:.92}
.teal{background:linear-gradient(135deg,#005d5d,#009d9a)}.green{background:linear-gradient(135deg,#0e6027,#24a148)}.blue{background:linear-gradient(135deg,#002d9c,#0f62fe)}
.orange{background:linear-gradient(135deg,#8a3800,#d2691e)}.red{background:linear-gradient(135deg,#750e13,#da1e28)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:16px}.grid-health{display:grid;grid-template-columns:280px 1fr;gap:16px}
.tbl{width:100%;border-collapse:collapse;font-size:12.5px}.tbl th{background:#0b1a33;color:#fff;padding:7px 8px;text-align:left;font-weight:600;position:sticky;top:0}
.tbl td{padding:6px 8px;border-bottom:1px solid #e0e0e0;vertical-align:top}.tbl tr:nth-child(even) td{background:#f6f8fb}
.tbl tr.tot td{font-weight:700;background:#e5f6ff;border-top:2px solid #0b1a33}.n{text-align:right;white-space:nowrap}.neg{color:#da1e28;font-weight:600}.pos{color:#198038}
.tbl.wrap td{font-size:12px;line-height:1.4}.mono{font-family:Menlo,monospace;font-size:11px}
.scroll{max-height:520px;overflow:auto}.scroll.tall{max-height:calc(100vh - 210px)}
.badge{color:#fff;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600;white-space:nowrap;display:inline-block}
.badge.st-ok{background:#24a148}.badge.st-iss{background:#ff832b;color:#231000;border-radius:3px}.badge.st-blk{background:#da1e28;border-radius:3px;box-shadow:0 0 0 2px #fff,0 0 0 3px #da1e28;text-transform:uppercase;letter-spacing:.3px}.badge.st-na{background:#8d8d8d}
.chip{display:inline-block;padding:3px 9px;border-radius:12px;font-size:12px;margin:3px 6px 3px 0;border:1px solid;white-space:nowrap}
.chip.st-ok{color:#0e6027;background:#defbe6;border-color:#a7f0ba}.chip.st-iss{color:#8a3800;background:#fff2e8;border-color:#ffb784}
.chip.st-blk{color:#750e13;background:#fff1f1;border-color:#ff8389;font-weight:600}.chip.st-na{color:#525252;background:#f4f4f4;border-color:#c6c6c6}
.kchips{margin:6px 0 4px}.kchip{display:inline-block;padding:2px 8px;border-radius:4px;font-size:12px;font-weight:700;margin-right:6px;background:#fff}
.kchip.st-blk{color:#da1e28}.kchip.st-iss{color:#b54d00}
.alert-h{display:flex;justify-content:space-between;align-items:center;gap:8px}.alert-chips{margin:6px 0 4px}.alert-chips .chip{font-size:11px;padding:2px 7px}
.alert .acc-bar{height:7px;margin-bottom:6px}.alert-l{margin:4px 0 0;padding-left:4px;list-style:none;font-size:12px;line-height:1.55}
.alert-r{font-size:11.5px;color:#393939;margin-top:6px;border-top:1px dashed #e0e0e0;padding-top:5px;line-height:1.4}
.due{background:#f1c21b;color:#1c1500;font-weight:700;padding:2px 7px;border-radius:4px;white-space:nowrap;box-shadow:0 0 0 1px #b28600}
.due-d{background:#1c1500;color:#f1c21b;font-size:10.5px;font-weight:700;padding:1px 6px;border-radius:8px;margin-left:4px}
.tbl tr.due-row td{background:#fffbe6!important}.due-card{border-top:4px solid #f1c21b}
/* graded urgency: nearer the due date = hotter */
.tbl tr.due-row.u15 td{background:#fffbe6!important}
.tbl tr.due-row.u7 td{background:#ffe8c7!important}
.tbl tr.due-row.u3 td{background:#ffd7c2!important;box-shadow:inset 3px 0 0 #da1e28}
.due.u7{background:#ff832b;color:#1c0d00}.due.u3{background:#da1e28;color:#fff;box-shadow:0 0 0 1px #750e13;animation:pulse 1.6s ease-in-out infinite}
@keyframes pulse{0%,100%{box-shadow:0 0 0 1px #750e13}50%{box-shadow:0 0 0 3px rgba(218,30,40,.4)}}
.hot-k{color:#da1e28;font-weight:700}
/* watchlist tabs */
.watch{border-top:4px solid #f1c21b}.watch-tabs{display:flex;gap:6px;margin:-4px 0 12px;border-bottom:2px solid #e0e0e0}
.wt{background:none;border:0;border-bottom:3px solid transparent;padding:8px 14px 10px;font-size:13px;font-weight:600;color:#525252;cursor:pointer;display:flex;align-items:center;gap:8px}
.wt:hover{color:#161616}.wt.on{color:#0b1a33;border-bottom-color:#f1c21b}
.wt-b{background:#eef1f5;border-radius:10px;padding:1px 9px;font-size:11.5px;font-weight:700;color:#393939}
.wt.on .wt-b{background:#fff3cd;color:#8a6d00}.wt-pane{display:none}.wt-pane.on{display:block}
.wt-b.wt-filtered{background:#0f62fe;color:#fff}
@media print{.watch-tabs{display:none}.wt-pane{display:block!important}.wt-pane::before{content:attr(data-wt);display:block;font-weight:700;margin:10px 0 6px;text-transform:uppercase}}
.overdue{background:#da1e28;color:#fff;font-weight:700;padding:2px 7px;border-radius:4px;white-space:nowrap;box-shadow:0 0 0 1px #750e13}
.over-d{background:#da1e28;color:#fff;font-size:10.5px;font-weight:700;padding:1px 6px;border-radius:8px;margin-left:4px}
.tbl tr.over-row td{background:#fff1f1!important}
.fbar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 10px}
.fbar input,.fbar select{border:1px solid #c6c6c6;border-radius:5px;padding:6px 9px;font-size:12.5px;background:#fff;color:#161616;max-width:240px}
.fbar input{min-width:220px}.fbar input:focus,.fbar select:focus{outline:2px solid #0f62fe;outline-offset:0;border-color:#0f62fe}
.fbar button{background:#e0e0e0;border:0;border-radius:5px;padding:6px 12px;font-size:12px;cursor:pointer}.fcount{font-size:12px;color:#525252;margin-left:auto}
@media print{.fbar{display:none}}.over-card{border-top:4px solid #da1e28}
.alert.st-iss{border-left-color:#ff832b;background:#fff8f2}.alert.st-blk{border-left-color:#da1e28;background:#fff1f1}
.row-label{font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;color:#0b1a33;background:#dfe6f0;border-left:4px solid #009d9a;padding:5px 10px;border-radius:4px;margin:4px 0 10px}
.sec-h{font-size:14px;color:#393939;text-transform:uppercase;letter-spacing:.3px;margin:18px 0 10px;border-left:4px solid #009d9a;padding-left:8px}
.hl{display:flex;flex-direction:column;gap:2px}.hl-row{display:grid;grid-template-columns:16px 1fr auto 46px;gap:8px;align-items:center;font-size:13.5px;padding:5px 0;border-bottom:1px solid #eef1f5}
.hl-row b{font-size:15px}.hl-row .muted{text-align:right}.hl-n{font-weight:600}
.hl-sub{margin-top:10px;font-size:12.5px;color:#393939}.hl-risk{margin-top:8px;font-size:12.5px;color:#a2191f;line-height:1.5}
.acc-top{display:flex;gap:32px;align-items:flex-start;flex-wrap:wrap}.acc-btns{margin-left:auto}
.acc-btns button{background:#0b1a33;color:#fff;border:0;border-radius:5px;padding:6px 12px;margin-left:6px;cursor:pointer;font-size:12px}
details.acc{background:#fff;border-radius:8px;margin-bottom:8px;box-shadow:0 1px 3px rgba(0,0,0,.08);border-left:6px solid #8d8d8d}
details.acc.st-ok{border-left-color:#24a148}details.acc.st-iss{border-left-color:#ff832b}details.acc.st-blk{border-left-color:#da1e28}
details.acc summary{list-style:none;cursor:pointer;display:grid;grid-template-columns:18px minmax(180px,1.3fr) 110px minmax(200px,1.3fr) minmax(330px,2fr) 120px;gap:10px;align-items:center;padding:10px 14px}
details.acc summary::-webkit-details-marker{display:none}details.acc summary::before{content:'▶';font-size:11px;color:#525252;transition:transform .15s}
details.acc[open] summary::before{transform:rotate(90deg)}details.acc summary:focus-visible{outline:2px solid #0f62fe;outline-offset:2px}
.acc-n{font-weight:700}.acc-m{font-size:12px;color:#525252}.acc-b{padding:0 14px 12px 42px}
.acc-bar{display:flex;height:10px;border-radius:5px;overflow:hidden;background:#f2f4f8}.acc-bar span.st-ok{background:#24a148}.acc-bar span.st-iss{background:#ff832b}.acc-bar span.st-blk{background:#da1e28}.acc-bar span.st-na{background:#c6c6c6}
.tbl tr.grp td{font-weight:600;background:#eef2f8!important}
.alerts{display:grid;grid-template-columns:1fr 1fr;gap:10px}.alert{border-left:5px solid #da1e28;background:#fff1f1;border-radius:8px;padding:10px 12px}
.stiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px}
.stile{border-radius:10px;border:1px solid #e0e0e0;border-top:4px solid #8d8d8d;background:#fff;padding:12px 14px}
.stile.st-ok{border-top-color:#24a148}.stile.st-iss{border-top-color:#ff832b}.stile.st-blk{border-top-color:#da1e28}.stile.st-na{border-top-color:#8d8d8d}
.stile-h{display:flex;align-items:center;gap:8px;margin-bottom:10px}.stile-ic{font-size:18px}.stile-t{font-weight:700;font-size:14px;text-transform:uppercase;letter-spacing:.3px}
.stile-n{margin-left:auto;font-size:26px;font-weight:800;line-height:1}
.stile.st-ok .stile-n{color:#24a148}.stile.st-iss .stile-n{color:#ff832b}.stile.st-blk .stile-n{color:#da1e28}
.stile-body{display:flex;flex-wrap:wrap;gap:6px}
.prog-chip{display:inline-flex;align-items:center;gap:6px;text-decoration:none;color:#161616;background:#f2f4f8;border:1px solid #d7dde6;border-radius:14px;padding:3px 10px;font-size:12.5px;transition:transform .1s,box-shadow .1s}
.prog-chip:hover,.prog-chip:focus-visible{transform:translateY(-1px);box-shadow:0 3px 8px rgba(0,0,0,.15);outline:none;border-color:#0f62fe}
.pc-sub{font-size:10.5px;color:#525252;background:#fff;border-radius:8px;padding:0 6px}
.sub-health{display:grid;grid-template-columns:230px 1fr;gap:16px;align-items:start}
.sub-donut{text-align:center}.sub-donut .hl{margin-top:8px}
.stiles{display:grid;grid-template-columns:repeat(3,1fr)}
.stile-chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.kpi-cat .prog-chip{background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.35);color:#fff}
.kpi-cat .prog-chip:hover,.kpi-cat .prog-chip:focus-visible{background:rgba(255,255,255,.3);border-color:#fff;box-shadow:none}
.kpi-cat .pc-sub{background:rgba(0,0,0,.25);color:#fff}.lgt{color:rgba(255,255,255,.75);font-size:12px}
@media(max-width:900px){.stiles{grid-template-columns:1fr}.sub-health{grid-template-columns:1fr}}
.alert-t{font-weight:700;margin-bottom:4px}.alert-s{font-size:12px;color:#525252;margin-top:4px}
.chart{width:100%;height:auto}.grid{stroke:#e0e0e0}.ax{font-size:11px;fill:#525252}.val{font-size:10.5px;fill:#161616;font-weight:600}
.donut{width:180px}.donut-n{font-size:28px;font-weight:700;fill:#0b1a33}.center{text-align:center}.legend{text-align:left;font-size:13px;line-height:1.9;margin:8px 20px}
.dot{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:8px}
.hb{display:grid;grid-template-columns:190px 1fr 80px;gap:8px;align-items:center;font-size:12.5px;margin:6px 0}
.hb-l{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.hb-t{background:#f2f4f8;border-radius:4px;height:16px}.hb-b{display:block;height:16px;border-radius:4px}.hb-v{text-align:right;font-weight:600}
.muted{color:#6f6f6f;font-size:12px}ul{margin:0 0 12px;padding-left:20px;font-size:13px;line-height:1.7}li.warn{color:#a2191f}li.ok{color:#198038}
.nav{position:fixed;bottom:14px;right:20px;display:flex;gap:8px;align-items:center;z-index:6}
.nav button{background:#0b1a33;color:#fff;border:0;border-radius:6px;padding:8px 14px;cursor:pointer;font-size:14px}.nav span{background:#fff;padding:7px 12px;border-radius:6px;font-size:13px;box-shadow:0 1px 3px rgba(0,0,0,.15)}
.foot{position:fixed;bottom:18px;left:24px;font-size:11px;color:#6f6f6f}
@media print{.tabs,.nav{display:none}.top{position:static}.slide{display:block!important;page-break-after:always;min-height:auto}.scroll{max-height:none;overflow:visible}body{background:#fff}}
@media(max-width:1100px){.kpis{grid-template-columns:repeat(2,1fr)}.grid2,.grid-health{grid-template-columns:1fr}}
"""

JS = """
const S=[...document.querySelectorAll('.slide')],T=[...document.querySelectorAll('.tabs button')],C=document.getElementById('ctr');let i=0;
function go(n){i=Math.max(0,Math.min(S.length-1,n));S.forEach((s,k)=>s.classList.toggle('on',k===i));T.forEach((t,k)=>t.classList.toggle('on',k===i));C.textContent=(i+1)+' / '+S.length;history.replaceState(null,'','#'+(i+1));window.scrollTo(0,0)}
window.addEventListener('beforeprint',()=>document.querySelectorAll('details.acc').forEach(d=>d.open=true));
/* ---------- search & filters ---------- */
const norm=s=>(s||'').toLowerCase().replace(/\\s+/g,' ').trim();
function mkBar(anchor){const b=document.createElement('div');b.className='fbar';anchor.parentNode.insertBefore(b,anchor);return b}
function mkSearch(bar,ph){const q=document.createElement('input');q.type='search';q.placeholder=ph;q.setAttribute('aria-label',ph);bar.appendChild(q);return q}
function mkCount(bar){const c=document.createElement('span');c.className='fcount';bar.appendChild(c);return c}
document.querySelectorAll('table.tbl').forEach(tb=>{
  const rows=[...tb.tBodies[0]?.rows||[]].filter(r=>!r.classList.contains('tot'));
  if(!tb.hasAttribute('data-filter')&&rows.length<7)return;
  const heads=[...tb.tHead.rows[tb.tHead.rows.length-1].cells].map(c=>c.textContent.trim());
  const anchor=tb.closest('.scroll')||tb,bar=mkBar(anchor),q=mkSearch(bar,'Search…');
  const sels=(tb.dataset.selects||'').split(',').filter(x=>x!=='').map(Number).map(ci=>{
    const s=document.createElement('select'),vals=[...new Set(rows.map(r=>r.cells[ci]?.textContent.trim()).filter(Boolean))].sort();
    s.setAttribute('aria-label','Filter by '+(heads[ci]||''));
    s.innerHTML='<option value="">All '+(heads[ci]||'')+'</option>'+vals.map(v=>'<option>'+v.replace(/&/g,'&amp;').replace(/</g,'&lt;')+'</option>').join('');
    bar.appendChild(s);return [ci,s]});
  let flag=null;
  if(tb.hasAttribute('data-flags')){flag=document.createElement('select');flag.setAttribute('aria-label','Filter by date flag');
    flag.innerHTML='<option value="">All dates</option><option value="over-row">⚠ Overdue</option><option value="due-row">⏰ Due ≤ 15 days</option><option value="flag">Overdue + Due soon</option>';bar.appendChild(flag)}
  const clr=document.createElement('button');clr.type='button';clr.textContent='Clear';bar.appendChild(clr);
  const cnt=mkCount(bar);
  const valCol=tb.dataset.valcol?Number(tb.dataset.valcol):null;
  const badge=tb.dataset.badge?document.getElementById(tb.dataset.badge):null;
  const parseM=txt=>{const m=(txt||'').replace(/[$,\\s]/g,'').match(/([-\\d.]+)M?/);return m?parseFloat(m[1]):0};
  function apply(){const t=norm(q.value);let n=0,sum=0;rows.forEach(r=>{let ok=!t||norm(r.textContent).includes(t);
    sels.forEach(([ci,s])=>{if(ok&&s.value&&r.cells[ci]?.textContent.trim()!==s.value)ok=false});
    if(ok&&flag&&flag.value){ok=flag.value==='flag'?(r.classList.contains('over-row')||r.classList.contains('due-row')):r.classList.contains(flag.value)}
    r.style.display=ok?'':'none';if(ok){n++;if(valCol!=null)sum+=parseM(r.cells[valCol]?.textContent)}});
    cnt.textContent=n+' of '+rows.length+' rows';
    if(badge){const filtered=n!==rows.length;badge.textContent=n+' · $'+sum.toFixed(2)+'M'+(filtered?' (filtered)':'');
      badge.classList.toggle('wt-filtered',filtered)}}
  q.addEventListener('input',apply);sels.forEach(([,s])=>s.addEventListener('change',apply));flag&&flag.addEventListener('change',apply);
  clr.onclick=()=>{q.value='';sels.forEach(([,s])=>s.value='');if(flag)flag.value='';apply()};apply()});
/* accordion search: matches programme or sub-project names, auto-opens matches */
(()=>{const acc=[...document.querySelectorAll('details.acc')];if(!acc.length)return;
  const bar=mkBar(acc[0]),q=mkSearch(bar,'Search programme / sub-project / PM…');
  const st=document.createElement('select');st.setAttribute('aria-label','Filter by status');
  st.innerHTML='<option value="">All statuses</option><option value="st-blk">⛔ Blocked</option><option value="st-iss">⚠ Issues</option><option value="st-ok">✔ On Track</option>';bar.appendChild(st);
  const cnt=mkCount(bar);
  function apply(){const t=norm(q.value),s=st.value;let n=0;acc.forEach(d=>{
    const rows=[...d.querySelectorAll('tbody tr')];let show=true;
    if(!t&&!s){rows.forEach(r=>r.style.display='')}
    else{const head=norm(d.querySelector('summary').textContent);
      const headOk=(!t||head.includes(t))&&(!s||d.classList.contains(s));
      const hits=rows.filter(r=>(!t||norm(r.textContent).includes(t))&&(!s||r.querySelector('td:nth-child(2) .badge.'+s)));
      if(hits.length){rows.forEach(r=>r.style.display=hits.includes(r)?'':'none');d.open=true}
      else if(headOk){rows.forEach(r=>r.style.display='')}
      else show=false}
    d.style.display=show?'':'none';if(show)n++});
    cnt.textContent=n+' of '+acc.length+' programmes'}
  q.addEventListener('input',apply);st.addEventListener('change',apply);apply()})();
document.addEventListener('keydown',e=>{if(e.target.closest&&e.target.closest('input,select,textarea'))return;if(e.target.closest&&e.target.closest('summary,button')&&[' ','Enter'].includes(e.key))return;if(['ArrowRight','PageDown',' '].includes(e.key)){e.preventDefault();go(i+1)}if(['ArrowLeft','PageUp'].includes(e.key)){e.preventDefault();go(i-1)}if(e.key==='Home')go(0);if(e.key==='End')go(S.length-1)});
T.forEach((t,k)=>t.onclick=()=>go(k));document.getElementById('prev').onclick=()=>go(i-1);document.getElementById('next').onclick=()=>go(i+1);
/* watchlist tabs (Due / Overdue) */
document.querySelectorAll('.watch').forEach(w=>{
  const tabs=[...w.querySelectorAll('.wt')],panes=[...w.querySelectorAll('.wt-pane')];
  tabs.forEach(t=>t.addEventListener('click',()=>{
    tabs.forEach(x=>{const on=x===t;x.classList.toggle('on',on);x.setAttribute('aria-selected',on)});
    panes.forEach(p=>p.classList.toggle('on',p.dataset.wt===t.dataset.wt))}))});
/* Executive-summary health tiles deep-link into the drill-down accordion */
function openProg(id){const d=document.getElementById(id);if(!d)return;const sec=d.closest('.slide');
  const idx=S.indexOf(sec);if(idx>=0)go(idx);
  document.querySelectorAll('details.acc').forEach(x=>x.open=(x===d));d.open=true;
  setTimeout(()=>d.scrollIntoView({behavior:'smooth',block:'start'}),60)}
document.querySelectorAll('.tile-link[data-prog]').forEach(a=>{
  const run=e=>{e.preventDefault();openProg(a.dataset.prog)};
  a.addEventListener('click',run);
  a.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' ')run(e)})});
go((parseInt(location.hash.slice(1))||1)-1);
"""


def render(slides, report_date: dt.date, title="PMI Transformation Projects"):
    q = (report_date.month - 1) // 3 + 1
    wk = report_date.isocalendar()[1] - ((q - 1) * 13)
    tabs = "".join(f"<button>{esc(t.split(' – ')[0])}</button>" for t, _ in slides)
    body = "".join(f"<section class='slide' aria-label='{esc(t)}'><h2>{esc(t)}</h2>{c}</section>" for t, c in slides)
    return f"""<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'>
<title>{esc(title)} – {report_date:%d-%b-%Y}</title><style>{CSS}</style></head><body>
<header class='top'><div class='brand'><div class='logo'>IBM</div><div><h1>{esc(title)}</h1><small>IBM Consulting · Transformation Projects · Weekly Review</small></div></div>
<div class='period'><span class='pill'>Q{q} – WK{max(wk, 1):02d}</span><span class='date'>{report_date:%d-%b-%Y}</span></div></header>
<nav class='tabs' aria-label='Slides'>{tabs}</nav><main>{body}</main>
<div class='foot'>Generated {dt.datetime.now():%d-%b-%Y %H:%M} · ← → to navigate · Ctrl/Cmd+P to export PDF</div>
<div class='nav'><button id='prev' aria-label='Previous slide'>‹</button><span id='ctr'></span><button id='next' aria-label='Next slide'>›</button></div>
<script>{JS}</script></body></html>"""


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", default=os.path.join(HERE, "weekly_dump"))
    ap.add_argument("--output", default=os.path.join(HERE, "output"))
    ap.add_argument("--date", help="Report date YYYY-MM-DD (default today)")
    a = ap.parse_args(argv)
    report_date = dt.date.fromisoformat(a.date) if a.date else dt.date.today()
    try:
        sources, class_report = classify_inputs(a.input)
        for cat, fname, sc in class_report:
            print(f"  detected {cat:15} <- {fname}  (match score {sc})")
        fin = load_financials(sources["Financials"])
        health = load_health(sources["Project Health"])
        opps = load_opps(sources["Opportunities"])
        slides = build(fin, health, opps, report_date, sources)
        out_html = render(slides, report_date)
    except DeckError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1
    os.makedirs(a.output, exist_ok=True)
    out = os.path.join(a.output, f"Leadership_Deck_{report_date:%Y-%m-%d}.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(out_html)
    print(f"OK: {len(slides)} slides -> {out}")
    cur_year = max(fin['blocks'].keys())
    cur_blk = fin['blocks'][cur_year]
    cur_fy = next(p for p, _ in cur_blk['periods'] if p.lower().startswith('year'))
    print(f"  FY{cur_year} revenue {fm(cur_blk['total']['vals'][cur_fy]['rev'])}"
          f" | programmes {len(health['projects'])} (rev {fm(health['top_total'])})"
          f" | opportunities {len(opps['opps'])} (${sum(o['value'] for o in opps['opps']) / 1e6:,.2f}M)")
    for c in OPEN_CATEGORIES:
        sel = [o["value"] for o in opps["opps"] if o["category"].lower() == c.lower()]
        print(f"  Open pipeline – {c}: {len(sel)} opps, ${sum(sel):,.2f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

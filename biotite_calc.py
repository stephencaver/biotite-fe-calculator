#!/usr/bin/env python3
"""
Biotite Fe3+ calculator
=======================

Reads a raw JEOL electron-microprobe export (.xlsx, .xls, .csv or .txt) and
runs every analysis through the eight stoichiometric Fe3+ estimates of the
"Biotite_Fe_calculator.xls" spreadsheet (one "box" each). It writes an Excel
workbook with one tab per method, plus Summary, Input data and About tabs.

Run it in one of three ways:
  * double-click the launcher for your system ("Run Biotite Calculator"),
    then pick the JEOL export in the file dialog;
  * drag a JEOL export onto the Windows launcher;
  * from a terminal:  python biotite_calc.py EXPORT.xlsx [-o OUTPUT.xlsx]

Works on macOS and Windows (and Linux). Needs Python 3.8+ and openpyxl;
xlrd as well only if you feed it old-style .xls files.
"""

from __future__ import annotations

import argparse
import csv
import datetime as _dt
import math
import os
import re
import statistics
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

__version__ = "1.0.0"

# ---------------------------------------------------------------------------
# Settings you may want to change
# ---------------------------------------------------------------------------

OXYGENS = 11.0            # anhydrous oxygens per formula unit: O10(OH)2 -> 11
H_APFU = 2.0              # H atoms per formula unit, fixed as in the spreadsheet
TOTAL_MIN = 96.0          # analyses whose oxide total (wt%, incl. H2O) is
TOTAL_MAX = 101.5         # outside this range are flagged
EXCLUDE_FLAGGED_FROM_MEANS = True
PREFERRED_SHEET = "working"   # read this sheet when the file has one; else the first JEOL table

# ---------------------------------------------------------------------------
# Chemistry: values copied from the spreadsheet so results match it
# ---------------------------------------------------------------------------

# oxide: (cation label, gram formula weight, cations per oxide, oxygens per oxide)
OXIDES = {
    "SiO2":  ("Si", 60.084, 1, 2),
    "TiO2":  ("Ti", 79.866, 1, 2),
    "Al2O3": ("Al", 101.961, 2, 3),
    "FeO":   ("Fe", 71.844, 1, 1),
    "MnO":   ("Mn", 70.937, 1, 1),
    "MgO":   ("Mg", 40.304, 1, 1),
    "CaO":   ("Ca", 56.077, 1, 1),
    "Na2O":  ("Na", 61.979, 2, 1),
    "K2O":   ("K", 94.196, 2, 1),
}
GFW_FE2O3 = 159.688
GFW_H2O = 18.015
FEO_TO_FE2O3 = GFW_FE2O3 / (2 * OXIDES["FeO"][1])   # wt% FeO -> wt% Fe2O3

INPUT_OXIDES = list(OXIDES) + ["H2O"]                # what the calculator reads
CATIONS = ["Si", "Ti", "Al", "Fe3", "Fe2", "Mn", "Mg", "Ca", "Na", "K"]
CATION_LABELS = {"Fe3": "Fe3+", "Fe2": "Fe2+"}
# the spreadsheet's running "Sum X" rows, as (label, cations summed so far)
RUNNING_SUMS = [
    ("Sum Si", ["Si"]),
    ("Sum Al", ["Si", "Ti", "Al"]),
    ("Sum Mg", ["Si", "Ti", "Al", "Fe3", "Fe2", "Mn", "Mg"]),
    ("Sum Ca", ["Si", "Ti", "Al", "Fe3", "Fe2", "Mn", "Mg", "Ca"]),
    ("Sum Na", ["Si", "Ti", "Al", "Fe3", "Fe2", "Mn", "Mg", "Ca", "Na"]),
    ("Sum K", CATIONS),
]


@dataclass(frozen=True)
class Method:
    key: str
    title: str          # the bold, highlighted title of the spreadsheet box
    constraint: str     # the line under it
    bound: str          # "lower" or "upper" limit on Fe3+
    kind: str           # "ferrous", "ferric" or "cation"
    norm_cations: tuple = ()
    norm_total: float = 0.0


METHODS = [
    Method("ferrous", "All Ferrous Iron", "All Fe as Fe2+, 11 O", "lower", "ferrous"),
    Method("ferric", "All Ferric Iron", "All Fe as Fe3+, 11 O", "upper", "ferric"),
    Method("si3", "No phengite component", "Sum Si = 3", "lower", "cation", ("Si",), 3.0),
    Method("si4", "Maximum Si (no tetrahedral Al)", "Sum Si = 4", "lower", "cation", ("Si",), 4.0),
    Method("al6", "Al fills the dioctahedral sites", "Sum Al = 6", "upper", "cation",
           ("Si", "Ti", "Al"), 6.0),
    Method("mg6", "No trioctahedral substitutions", "Sum Mg = 6", "upper", "cation",
           ("Si", "Ti", "Al", "Fe", "Mn", "Mg"), 6.0),
    Method("mg7", "Octahedral sites full", "Sum Mg = 7", "lower", "cation",
           ("Si", "Ti", "Al", "Fe", "Mn", "Mg"), 7.0),
    Method("asite", "A-site full", "K+Na+Ca = 1", "upper", "cation", ("Ca", "Na", "K"), 1.0),
]


@dataclass
class Result:
    apfu: dict                 # cation -> atoms per formula unit
    oxygens: float             # anhydrous O after Fe3+ assigned
    fe3_ratio: float | None    # Fe3+/sumFe
    feo: float                 # recalculated wt%
    fe2o3: float
    total: float               # recalculated oxide total incl. H2O
    note: str = ""

    @property
    def sums(self):
        return {lab: sum(self.apfu[c] for c in cs) for lab, cs in RUNNING_SUMS}


def calculate(wt: dict, method: Method, oxygens: float = OXYGENS) -> Result:
    """Run one analysis (dict of oxide wt%) through one method.

    Values are used as given; clean them (negatives to 0) before calling.
    """
    moles = {ox: wt.get(ox, 0.0) / OXIDES[ox][1] for ox in OXIDES}
    fe_moles = moles["FeO"]
    note = ""

    if method.kind in ("ferrous", "ferric"):
        # normalise to `oxygens` oxygen atoms
        ox_units = {ox: moles[ox] * OXIDES[ox][3] for ox in OXIDES}
        if method.kind == "ferric":
            ox_units["FeO"] = 1.5 * fe_moles          # Fe2O3: 3 O per 2 Fe
        total_o = sum(ox_units.values())
        scale = oxygens / total_o if total_o else 0.0
        apfu = {}
        for ox, (cat, _gfw, ncat, nox) in OXIDES.items():
            if ox == "FeO":
                continue
            apfu[cat] = ox_units[ox] * scale * ncat / nox
        if method.kind == "ferric":
            apfu["Fe3"], apfu["Fe2"] = ox_units["FeO"] * scale * 2.0 / 3.0, 0.0
        else:
            apfu["Fe3"], apfu["Fe2"] = 0.0, ox_units["FeO"] * scale
        final_o = oxygens
    else:
        # normalise so the named cations add up to norm_total, then turn Fe2+
        # into Fe3+ until the charge balances on `oxygens` oxygens
        cat_units = {OXIDES[ox][0]: moles[ox] * OXIDES[ox][2] for ox in OXIDES}
        denom = sum(cat_units[c] for c in method.norm_cations)
        scale = method.norm_total / denom if denom else 0.0
        norm = {c: v * scale for c, v in cat_units.items()}
        o_all_ferrous = sum(norm[OXIDES[ox][0]] * OXIDES[ox][3] / OXIDES[ox][2] for ox in OXIDES)
        fe = norm["Fe"]
        deficit = oxygens - o_all_ferrous
        if deficit > 0:
            fe3 = min(2.0 * deficit, fe)
            if 2.0 * deficit > fe:
                note = "Fe3+ capped at total Fe (not enough Fe to balance charge)"
        else:
            fe3 = 0.0
            note = f"O = {o_all_ferrous:.3f} > {oxygens:g} with all Fe as Fe2+, so Fe3+ set to 0"
        apfu = {c: norm[c] for c in ("Si", "Ti", "Al", "Mn", "Mg", "Ca", "Na", "K")}
        apfu["Fe3"], apfu["Fe2"] = fe3, fe - fe3
        final_o = o_all_ferrous + 0.5 * fe3

    apfu = {c: apfu[c] for c in CATIONS}
    fe_tot = apfu["Fe3"] + apfu["Fe2"]
    ratio = apfu["Fe3"] / fe_tot if fe_tot > 0 else None
    feot = wt.get("FeO", 0.0)
    r = ratio or 0.0
    feo = feot * (1 - r)
    fe2o3 = feot * r * FEO_TO_FE2O3
    total = sum(wt.get(ox, 0.0) for ox in INPUT_OXIDES if ox != "FeO") + feo + fe2o3
    return Result(apfu, final_o, ratio, feo, fe2o3, total, note)


# ---------------------------------------------------------------------------
# Reading the JEOL export
# ---------------------------------------------------------------------------

def _norm_header(h) -> str:
    return re.sub(r"\s+", "", str(h or "")).upper()


# normalised JEOL header -> our name
HEADER_MAP = {f"{ox.upper()}WT%": ox for ox in INPUT_OXIDES}
HEADER_MAP["FE2O3WT%"] = "Fe2O3"
SAMPLE_RE = re.compile(r"^\s*(Un|St)\s+(\d+)\s+(.*?)\s*$", re.IGNORECASE)


@dataclass
class Analysis:
    un: int
    name: str
    line: object
    raw: dict                       # oxide wt% as exported (None if missing)
    wt: dict = field(default_factory=dict)   # cleaned values used in calculation
    zeroed: list = field(default_factory=list)
    jeol_total: object = None
    datetime: object = None
    flag: str = ""
    results: dict = field(default_factory=dict)

    @property
    def oxide_total(self):
        return sum(self.wt.values())


def _read_rows(path: Path):
    """Yield (sheet name, list of rows) for each sheet/table in the file."""
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                yield ws.title, [list(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise SystemExit("Reading .xls files needs the 'xlrd' package:  "
                             "python -m pip install xlrd   (or save the file as .xlsx)")
        wb = xlrd.open_workbook(str(path))
        for sh in wb.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    v = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        v = xlrd.xldate.xldate_as_datetime(v, wb.datemode)
                    row.append(None if v == "" else v)
                rows.append(row)
            yield sh.name, rows
    elif ext in (".csv", ".txt", ".tsv", ".prn"):
        text = path.read_text(encoding="utf-8-sig", errors="replace")
        sample = text[:20000]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters="\t,;")
        except csv.Error:
            dialect = csv.excel_tab if "\t" in sample else csv.excel
        rows = [[_maybe_number(v) for v in r] for r in csv.reader(text.splitlines(), dialect)]
        yield path.name, rows
    else:
        raise SystemExit(f"Don't know how to read '{ext}' files. Use .xlsx, .xls, .csv or .txt.")


def _maybe_number(v):
    if v is None:
        return None
    s = str(v).strip()
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return s


def _num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return None


def read_jeol_export(path: Path, sheet_name: str | None = None):
    """Return (analyses, messages). Only 'Un' (unknown) rows are kept.

    Reads `sheet_name` if given; otherwise a sheet called PREFERRED_SHEET if the
    file has one; otherwise the first sheet holding a JEOL table.
    """
    messages = []
    sheets = list(_read_rows(path))
    if sheet_name:
        sheets = [s for s in sheets if s[0].strip().lower() == sheet_name.strip().lower()]
        if not sheets:
            raise SystemExit(f"No sheet called '{sheet_name}' in {path.name}.")
    else:
        sheets.sort(key=lambda s: s[0].strip().lower() != PREFERRED_SHEET.lower())
    for sheet, rows in sheets:
        header_idx = next((i for i, r in enumerate(rows)
                           if r and _norm_header(r[0]) == "SAMPLE"), None)
        if header_idx is None:
            continue
        headers = [_norm_header(h) for h in rows[header_idx]]
        col = {}
        for j, h in enumerate(headers):
            if h in HEADER_MAP and HEADER_MAP[h] not in col:
                col[HEADER_MAP[h]] = j
        if "SiO2" not in col:
            continue
        line_col = headers.index("LINE") if "LINE" in headers else None
        total_col = headers.index("TOTAL") if "TOTAL" in headers else None
        dt_col = headers.index("DAT/TIM") if "DAT/TIM" in headers else None
        missing = [ox for ox in INPUT_OXIDES if ox not in col]
        if missing:
            messages.append(f"No column for {', '.join(missing)} in the export; treated as 0.")
        messages.insert(0, f"Read sheet '{sheet}' of {path.name}.")

        analyses, skipped = [], 0
        for r in rows[header_idx + 1:]:
            if not r or r[0] is None or str(r[0]).strip() == "":
                continue
            m = SAMPLE_RE.match(str(r[0]))
            if not m or m.group(1).lower() != "un":
                skipped += 1
                continue

            def get(j):
                return r[j] if j is not None and j < len(r) else None

            raw = {ox: _num(get(col.get(ox))) for ox in INPUT_OXIDES + ["Fe2O3"]}
            if raw["SiO2"] is None:
                skipped += 1
                continue
            a = Analysis(int(m.group(2)), m.group(3), get(line_col), raw,
                         jeol_total=_num(get(total_col)), datetime=get(dt_col))
            analyses.append(a)
        if skipped:
            messages.append(f"Skipped {skipped} row(s) that are not 'Un' analyses "
                            "(standards, blank or non-numeric rows).")
        return analyses, messages
    raise SystemExit(f"Could not find a JEOL data table in {path.name}: expected a header row "
                     "starting with 'SAMPLE' and including 'SiO2 WT%'.")


def clean(a: Analysis, total_min=TOTAL_MIN, total_max=TOTAL_MAX):
    wt = {}
    for ox in INPUT_OXIDES:
        v = a.raw.get(ox) or 0.0
        if v < 0:
            a.zeroed.append(ox)
            v = 0.0
        wt[ox] = v
    fe2o3 = a.raw.get("Fe2O3") or 0.0
    if fe2o3 > 0:     # an export with separate Fe2O3: fold it into total Fe as FeO
        wt["FeO"] += fe2o3 / FEO_TO_FE2O3
    a.wt = wt
    t = a.oxide_total
    if not (total_min <= t <= total_max):
        a.flag = f"Total {t:.2f} wt% outside {total_min:g}-{total_max:g}"


# ---------------------------------------------------------------------------
# Writing the workbook
# ---------------------------------------------------------------------------

def _safe_sheet_title(t):
    return re.sub(r"[\[\]\*\?/\\:]", "-", t)[:31]


def write_workbook(analyses, out_path: Path, source: Path, messages, settings):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    bold = Font(bold=True)
    title_font = Font(bold=True, size=14)
    hdr_fill = PatternFill("solid", fgColor="FFFFCC")      # the spreadsheet's title yellow
    cat_fill = PatternFill("solid", fgColor="CCFFCC")      # its cation-label green
    group_fill = PatternFill("solid", fgColor="DDEBF7")
    stat_fill = PatternFill("solid", fgColor="F2F2F2")
    flag_fill = PatternFill("solid", fgColor="F8CBAD")
    zero_fill = PatternFill("solid", fgColor="E7E6E6")
    thin = Side(style="thin", color="999999")
    hdr_border = Border(bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="bottom", horizontal="center")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    groups = {}
    for a in analyses:
        groups.setdefault(a.un, []).append(a)
    group_keys = sorted(groups)

    def setup(ws, title, subtitle, headers, widths, formats):
        ws["A1"] = title
        ws["A1"].font = title_font
        ws["A2"] = subtitle
        ws.append([])
        ws.append(headers)
        for j, _ in enumerate(headers, 1):
            c = ws.cell(row=4, column=j)
            c.font = bold
            c.alignment = wrap
            c.border = hdr_border
            c.fill = hdr_fill
            ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
        ws.row_dimensions[4].height = 32
        ws.freeze_panes = "E5"
        return formats

    def put_row(ws, values, formats, fill=None, font=None):
        ws.append(values)
        r = ws.max_row
        for j, v in enumerate(values, 1):
            c = ws.cell(row=r, column=j)
            if formats[j - 1] and isinstance(v, (int, float)) and not isinstance(v, bool):
                c.number_format = formats[j - 1]
            if fill:
                c.fill = fill
            if font:
                c.font = font
        return r

    def group_header(ws, un, ncols):
        names = sorted({a.name for a in groups[un]})
        if len(names) == 1:
            label = names[0]
        else:   # shared leading name parts, e.g. ROCK-B_BSE1_bt1 ... _bt9 -> ROCK-B_BSE1
            common = os.path.commonprefix([n.split("_") for n in names])
            label = "_".join(common) or " / ".join(names)
            label += f"  ({len(names)} point names)"
        r = put_row(ws, [f"Un {un}", label] + [None] * (ncols - 2), [None] * ncols,
                    fill=group_fill, font=bold)
        return r

    def stat_rows(ws, members, getters, formats, ncols):
        """Mean and 1 sigma rows for numeric columns (getters[j] -> value or None)."""
        used = [a for a in members if not (EXCLUDE_FLAGGED_FROM_MEANS and a.flag)]
        label = f"n = {len(used)}" + (f" (of {len(members)}; flagged excluded)"
                                       if len(used) != len(members) else "")
        for kind in ("Mean", "1 sigma"):
            vals = [None] * ncols
            vals[1] = kind
            vals[3] = label
            for j, g in enumerate(getters):
                if g is None:
                    continue
                xs = [g(a) for a in used]
                xs = [x for x in xs if isinstance(x, (int, float))]
                if kind == "Mean" and xs:
                    vals[j] = statistics.fmean(xs)
                elif kind == "1 sigma" and len(xs) > 1:
                    vals[j] = statistics.stdev(xs)
            put_row(ws, vals, formats, fill=stat_fill, font=Font(italic=True))

    # ---- one tab per method -------------------------------------------------
    for m in METHODS:
        ws = wb.create_sheet(_safe_sheet_title(m.title))
        sub = (f"{m.constraint}   |   Fe3+ {m.bound} bound   |   {OXYGENS:g} O, "
               f"H fixed at {H_APFU:g} apfu   |   cations in atoms per formula unit")
        cat_headers = [CATION_LABELS.get(c, c) for c in CATIONS]
        headers = (["Un", "Sample", "Line", "Flag"] + cat_headers + ["H"]
                   + [s for s, _ in RUNNING_SUMS]
                   + ["O (final)", "Fe3+/ΣFe", "FeO wt% (recalc.)", "Fe2O3 wt% (recalc.)",
                      "Total wt% (recalc.)", "Note"])
        n = len(headers)
        widths = [6, 30, 7, 34] + [8] * (len(CATIONS) + 1) + [8] * len(RUNNING_SUMS) + [9, 9, 10, 10, 10, 50]
        formats = ([None, None, None, None] + ["0.000"] * (len(CATIONS) + 1)
                   + ["0.000"] * len(RUNNING_SUMS) + ["0.000", "0.000", "0.00", "0.00", "0.00", None])
        setup(ws, m.title, sub, headers, widths, formats)
        for j in range(5, 5 + len(CATIONS) + 1):
            ws.cell(row=4, column=j).fill = cat_fill

        getters = ([None] * 4
                   + [(lambda a, c=c: a.results[m.key].apfu[c]) for c in CATIONS]
                   + [lambda a: H_APFU]
                   + [(lambda a, s=s: a.results[m.key].sums[s]) for s, _ in RUNNING_SUMS]
                   + [lambda a: a.results[m.key].oxygens,
                      lambda a: a.results[m.key].fe3_ratio,
                      lambda a: a.results[m.key].feo,
                      lambda a: a.results[m.key].fe2o3,
                      lambda a: a.results[m.key].total,
                      None])
        for un in group_keys:
            group_header(ws, un, n)
            for a in groups[un]:
                res = a.results[m.key]
                vals = ([a.un, a.name, a.line, a.flag or None]
                        + [res.apfu[c] for c in CATIONS] + [H_APFU]
                        + [res.sums[s] for s, _ in RUNNING_SUMS]
                        + [res.oxygens, res.fe3_ratio, res.feo, res.fe2o3, res.total,
                           res.note or None])
                put_row(ws, vals, formats, fill=flag_fill if a.flag else None)
            stat_rows(ws, groups[un], getters, formats, n)
            ws.append([])

    # ---- Summary ------------------------------------------------------------
    ws = wb.create_sheet("Summary", 0)
    lows = [m for m in METHODS if m.bound == "lower"]
    highs = [m for m in METHODS if m.bound == "upper"]
    headers = (["Un", "Sample", "Line", "Flag", "Oxide total wt%"]
               + [f"Fe3+ apfu\n{m.constraint} ({m.bound[:2]}.)" for m in METHODS]
               + ["Fe3+ apfu\nhighest lower bound", "Fe3+ apfu\nlowest upper bound", "Bounds consistent?"]
               + [f"Fe3+/ΣFe\n{m.constraint}" for m in METHODS])
    n = len(headers)
    widths = [6, 30, 7, 34, 9] + [11] * len(METHODS) + [11, 11, 11] + [11] * len(METHODS)
    formats = ([None, None, None, None, "0.00"] + ["0.000"] * len(METHODS) + ["0.000", "0.000", None]
               + ["0.000"] * len(METHODS))
    setup(ws, "Summary: Fe3+ by method",
          f"Source: {source.name}   |   Fe3+ in atoms per {OXYGENS:g} O   |   "
          "(lo.) = lower-bound method, (up.) = upper-bound method", headers, widths, formats)
    ws.row_dimensions[4].height = 58

    def lo_hi(a):
        lo = max(a.results[m.key].apfu["Fe3"] for m in lows)
        hi = min(a.results[m.key].apfu["Fe3"] for m in highs)
        return lo, hi

    getters = ([None, None, None, None, lambda a: a.oxide_total]
               + [(lambda a, m=m: a.results[m.key].apfu["Fe3"]) for m in METHODS]
               + [lambda a: lo_hi(a)[0], lambda a: lo_hi(a)[1], None]
               + [(lambda a, m=m: a.results[m.key].fe3_ratio) for m in METHODS])
    for un in group_keys:
        group_header(ws, un, n)
        for a in groups[un]:
            lo, hi = lo_hi(a)
            vals = ([a.un, a.name, a.line, a.flag or None, a.oxide_total]
                    + [a.results[m.key].apfu["Fe3"] for m in METHODS]
                    + [lo, hi, "yes" if lo <= hi + 1e-9 else "no"]
                    + [a.results[m.key].fe3_ratio for m in METHODS])
            put_row(ws, vals, formats, fill=flag_fill if a.flag else None)
        stat_rows(ws, groups[un], getters, formats, n)
        ws.append([])

    # ---- Input data ---------------------------------------------------------
    ws = wb.create_sheet("Input data", 1)
    headers = (["Un", "Sample", "Line", "Flag", "Date/time"] + [f"{ox} wt%" for ox in INPUT_OXIDES]
               + ["Oxide total wt%", "JEOL TOTAL", "Negatives set to 0"])
    n = len(headers)
    widths = [6, 30, 7, 34, 17] + [8] * len(INPUT_OXIDES) + [9, 9, 22]
    formats = ([None] * 4 + ["yyyy-mm-dd hh:mm"] + ["0.000"] * len(INPUT_OXIDES)
               + ["0.00", "0.00", None])
    setup(ws, "Input data (as used in the calculations)",
          "Negative (below-detection) values were set to 0 (grey cells). "
          "Cr2O3 and other columns are not used.", headers, widths, formats)
    for un in group_keys:
        group_header(ws, un, n)
        for a in groups[un]:
            vals = ([a.un, a.name, a.line, a.flag or None, a.datetime]
                    + [a.wt[ox] for ox in INPUT_OXIDES]
                    + [a.oxide_total, a.jeol_total, ", ".join(a.zeroed) or None])
            r = put_row(ws, vals, formats, fill=flag_fill if a.flag else None)
            for ox in a.zeroed:
                ws.cell(row=r, column=6 + INPUT_OXIDES.index(ox)).fill = zero_fill
        ws.append([])

    # ---- About --------------------------------------------------------------
    ws = wb.create_sheet("About")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 100
    lines = [
        ("Biotite Fe3+ calculator", f"version {__version__}"),
        ("Source file", str(source)),
        ("Run on", _dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Analyses", f"{len(analyses)} in {len(group_keys)} 'Un' groups; "
                     f"{sum(1 for a in analyses if a.flag)} flagged"),
        ("Oxygens per formula", f"{OXYGENS:g} (anhydrous; H fixed at {H_APFU:g} apfu, not used in normalisation)"),
        ("Flag rule", f"Oxide total incl. H2O outside {settings['total_min']:g}-{settings['total_max']:g} wt%"),
        ("Group statistics", "Mean and 1 sigma per Un group" +
                             (", excluding flagged analyses" if EXCLUDE_FLAGGED_FROM_MEANS else "")),
        ("Negative values", "Set to 0 before calculating"),
        ("", ""),
        ("Method", "Based on 'Biotite_Fe_calculator.xls' (stoichiometric limits on Fe3+; "
                   "cations normalised to the stated constraint, then Fe2+ converted to Fe3+ "
                   "until the formula has 11 O; Fe3+ capped at total Fe and floored at 0)."),
        ("Bugs fixed vs. the spreadsheet",
         "1) 'Sum Si = 4' box: only Si was normalised to 4; the other cations and the Fe3+ step "
         "used the 'Sum Si = 3' box's values. "
         "2) Summary cell for 'Sum Si = 4' showed the 'Sum Si = 3' result. "
         "3) Summary cell for 'Sum Al = 6' showed Fe2+ instead of Fe3+. "
         "4) 'A-site full' box held typed-in numbers from an old analysis instead of the input. "
         "5) 'Sum Na' in the All Ferric box added the wrong column (display only)."),
        ("Caution", "The calculator was adapted from a muscovite (dioctahedral) sheet. "
                    "'No phengite component', 'Maximum Si', 'Al fills the dioctahedral sites' and "
                    "'No trioctahedral substitutions' assume a dioctahedral mica and may not be "
                    "meaningful bounds for biotite."),
        ("", ""),
        ("Gram formula weights", ", ".join(f"{ox} {v[1]}" for ox, v in OXIDES.items())
         + f", Fe2O3 {GFW_FE2O3}, H2O {GFW_H2O}"),
    ]
    for msg in messages:
        lines.append(("Note", msg))
    for k, v in lines:
        ws.append([k, v])
        ws.cell(row=ws.max_row, column=1).font = bold
        ws.cell(row=ws.max_row, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    ws["A1"].font = title_font

    wb.save(out_path)


# ---------------------------------------------------------------------------
# Driver, GUI and command line
# ---------------------------------------------------------------------------

def default_output(path: Path) -> Path:
    return path.with_name(f"{path.stem}_FeCalc.xlsx")


def process(in_path, out_path=None, total_min=TOTAL_MIN, total_max=TOTAL_MAX, sheet=None):
    in_path = Path(in_path).expanduser().resolve()
    out_path = Path(out_path).expanduser().resolve() if out_path else default_output(in_path)
    if out_path == in_path:
        raise SystemExit("The output file would overwrite the input; choose another name.")
    analyses, messages = read_jeol_export(in_path, sheet)
    if not analyses:
        raise SystemExit("No 'Un' analyses found in the file.")
    for a in analyses:
        clean(a, total_min, total_max)
        a.results = {m.key: calculate(a.wt, m) for m in METHODS}
    try:
        write_workbook(analyses, out_path, in_path, messages,
                       {"total_min": total_min, "total_max": total_max})
    except PermissionError:
        raise SystemExit(f"Could not write {out_path.name}. Is it open in Excel? "
                         "Close it and try again.")
    n_groups = len({a.un for a in analyses})
    n_flag = sum(1 for a in analyses if a.flag)
    summary = (f"Processed {len(analyses)} analyses in {n_groups} groups "
               f"({n_flag} flagged).\nSaved: {out_path}")
    return out_path, summary, messages


def open_file(path: Path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError:
        return run_prompt()
    root = tk.Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except Exception:
        pass
    path = filedialog.askopenfilename(
        title="Choose a JEOL microprobe export",
        filetypes=[("JEOL export", "*.xlsx *.xls *.csv *.txt"), ("All files", "*.*")])
    if not path:
        return 0
    try:
        out, summary, messages = process(path)
    except SystemExit as e:
        messagebox.showerror("Biotite Fe3+ calculator", str(e))
        return 1
    except Exception as e:  # show anything unexpected rather than vanish
        messagebox.showerror("Biotite Fe3+ calculator", f"Something went wrong:\n{e!r}")
        return 1
    text = summary + ("\n\n" + "\n".join(messages) if messages else "") + "\n\nOpen it now?"
    if messagebox.askyesno("Biotite Fe3+ calculator", text):
        open_file(out)
    root.destroy()
    return 0


def run_prompt():
    path = input("Path to the JEOL export (you can drag the file here): ").strip().strip("'\"")
    if not path:
        return 0
    out, summary, messages = process(path)
    print("\n".join(messages + [summary]))
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(description="Estimate Fe3+ in biotite from a JEOL microprobe "
                                            "export with the eight stoichiometric methods.")
    p.add_argument("input", nargs="?", help="JEOL export (.xlsx, .xls, .csv, .txt). "
                                            "Omit to choose a file in a dialog.")
    p.add_argument("-o", "--output", help="output .xlsx (default: <input>_FeCalc.xlsx)")
    p.add_argument("--sheet", help=f"sheet to read (default: '{PREFERRED_SHEET}' if present, "
                                   "else the first JEOL table)")
    p.add_argument("--min-total", type=float, default=TOTAL_MIN, help=f"default {TOTAL_MIN}")
    p.add_argument("--max-total", type=float, default=TOTAL_MAX, help=f"default {TOTAL_MAX}")
    p.add_argument("--open", action="store_true", help="open the result when done")
    args = p.parse_args(argv)
    if not args.input:
        return run_gui()
    out, summary, messages = process(args.input, args.output, args.min_total, args.max_total, args.sheet)
    print("\n".join(messages + [summary]))
    if args.open:
        open_file(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())

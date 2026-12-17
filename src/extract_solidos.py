#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_solidos.py
==================

Parses the daily metallurgical sampling workbooks ("REPORTE DIARIO MUESTREO
METALURGICO ...") found in data/raw/ and produces a tidy long-format dataset:

    data/processed/solidos_long.csv        one row per (day, area, location,
                                           measurement, hour) with a value
    data/processed/solidos_long.parquet    same (only if pyarrow is installed)
    data/processed/resumen_turno_cp.csv    per-shift summaries (Cp % "Uso de
                                           Metalurgia" block + "Promedio T
                                           Dia/Noche" rows) - kept OUT of the
                                           hourly table
    data/processed/extraction_report.txt   processing / anomaly report

Usage:
    python src/extract_solidos.py [--raw data/raw] [--out data/processed]
                                  [--only-solido]

Design notes (the sheets are messy - nothing here is hardcoded to fixed rows):

* Sheets contain several stacked/side-by-side "area" tables. Each table block
  has a vertical hour axis (09:00 ... 23:00 then 1900-01-01 00:00 ... 08:00,
  i.e. the *next* day's early hours). Blocks are found generically by
  detecting those hour-axis runs, then reading the measurement header row
  directly above the first hour row, the location header row above that, and
  the area title row above that. Merged cells are expanded via the raw sheet
  XML (openpyxl read-only mode does not expose merges).
* Hour-axis candidates must be strictly increasing round hours, >= 12 cells
  long, and must NOT have a text header directly above (this rejects the
  "HORA" data columns of the RELAVE filters and the sample-delivery tables
  further down the sheet, both of which also contain clock times).
* Blocks that sit side by side share the row band; hours for a row are taken
  from whichever axis column in the band has them (some blocks have an empty
  or annotated own axis column).
* Percentage-type measurements ("% Solido", "% Humedad", "Cp %") are emitted
  as a FRACTION IN 0-1. The source mixes both conventions in one column -
  mostly 0.55, occasionally 55 - so a raw value above 1.5 is read as a 0-100
  figure and divided by 100. value_raw always keeps the untouched cell.
* Typo'd numeric cells are REPAIRED rather than discarded (flag 'repaired'):
  junk characters are dropped ('55}%' -> 0.55, "60'%" -> 0.60, '6+2%' -> 0.62),
  ',' and doubled '.' collapse to one decimal point ('10..8' -> 10.8), a stray
  letter O reads as zero, and '79(78' is recovered as the '79/78' composite.
  Ambiguous cells (two decimal points, stray '-' or ':') are left as 'text'.
* '% Solido' values outside the physically plausible 0.01-1.00 band are kept
  but flagged 'suspect' so they are auditable without entering the analysis.
* Sheet names are normalized (strip spaces, "(n)" suffixes, "_" -> "-",
  2-digit years -> 20xx) and cross-checked against the in-sheet "FECHA:"
  cell; the FECHA date wins on disagreement (e.g. sheet '13-01-2023' whose
  FECHA is 2026-01-13). Both are kept: sheet_name verbatim + resolved date.
* Corrupt/missing area titles (e.g. the ',' LIXIVIACIÓN title from June on)
  are recovered from a memory of location-set -> title learned from earlier
  sheets; failing that a synthetic name is used. Recoveries are logged.
* Two different RELAVE areas coexist on one row; on a name collision the
  area is suffixed with its anchor column letter: 'RELAVE [P]', 'RELAVE [V]'.
"""

from __future__ import annotations

import argparse
import datetime as dt
import difflib
import re
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries
import pandas as pd

# ----------------------------------------------------------------------------
# small text helpers
# ----------------------------------------------------------------------------

def strip_accents(s: str) -> str:
    return "".join(ch for ch in unicodedata.normalize("NFD", s)
                   if unicodedata.category(ch) != "Mn")


def norm_text(s: str) -> str:
    """lowercase, accent-free, whitespace-collapsed."""
    return re.sub(r"\s+", " ", strip_accents(str(s)).lower()).strip()


SOLIDO_RE = re.compile(r"^%\s*solido")          # on norm_text()
PASANTE_RE = re.compile(r"pasante|p80")
COMPOSITE_RE = re.compile(r"^\s*(\d+(?:[.,]\d+)?)\s*/\s*(\d+(?:[.,]\d+)?)\s*$")
TIMESTR_RE = re.compile(r"^\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$")
SENTINELS = {"-", "x", ".", ",", "", "s/m", "s/i", "n/a"}

# ----------------------------------------------------------------------------
# workbook plumbing: merged ranges from raw XML (read-only mode lacks them)
# ----------------------------------------------------------------------------

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def sheet_merge_map(xlsx_path: Path) -> dict[str, list[str]]:
    """Return {sheet_name: [merged range strings]} parsed from the xlsx zip."""
    out: dict[str, list[str]] = {}
    with zipfile.ZipFile(xlsx_path) as z:
        wbx = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid2target = {rel.get("Id"): rel.get("Target") for rel in rels}
        for sh in wbx.find("m:sheets", _NS):
            name = sh.get("name")
            tgt = rid2target.get(sh.get("{%s}id" % _NS["r"]), "")
            path = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
            try:
                xml = z.read(path)
            except KeyError:
                out[name] = []
                continue
            out[name] = re.findall(rb'<mergeCell ref="([A-Z0-9:]+)"/>', xml)
            out[name] = [m.decode() for m in out[name]]
    return out


class Grid:
    """Sparse cell grid with merged-cell awareness."""

    def __init__(self, cells: dict[tuple[int, int], object],
                 merges: list[str], max_row: int, max_col: int):
        self.cells = cells
        self.max_row = max_row
        self.max_col = max_col
        self.anchor: dict[tuple[int, int], tuple[int, int]] = {}
        self.span: dict[tuple[int, int], tuple[int, int]] = {}  # anchor->(c1,c2)
        for ref in merges:
            c1, r1, c2, r2 = range_boundaries(ref)
            self.span[(r1, c1)] = (c1, c2)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self.anchor[(r, c)] = (r1, c1)

    def aval(self, r: int, c: int):
        """Value at (r, c), looking through merged ranges to the anchor."""
        return self.cells.get(self.anchor.get((r, c), (r, c)))

    def anchor_of(self, r: int, c: int) -> tuple[int, int]:
        return self.anchor.get((r, c), (r, c))

    def col_span(self, r: int, c: int) -> tuple[int, int]:
        """Column span of the (possibly merged) cell covering (r, c)."""
        return self.span.get(self.anchor_of(r, c), (c, c))


def load_grid(ws, merges: list[str]) -> Grid:
    """Stream a read-only worksheet into a Grid.

    Row scanning is bounded: stop after 300 consecutive fully-empty rows or
    5000 rows, because some sheets report max_row = 1048576.
    """
    cells: dict[tuple[int, int], object] = {}
    max_c_seen = 1
    last_content = 0
    empty_streak = 0
    max_col = min(ws.max_column or 60, 60)
    for r, row in enumerate(ws.iter_rows(min_row=1, min_col=1,
                                         max_col=max_col), start=1):
        any_val = False
        for c, cell in enumerate(row, start=1):
            v = cell.value
            if v is None:
                continue
            if isinstance(v, str) and v.strip() == "":
                continue
            cells[(r, c)] = v
            any_val = True
            if c > max_c_seen:
                max_c_seen = c
        if any_val:
            last_content = r
            empty_streak = 0
        else:
            empty_streak += 1
            if empty_streak > 300 or r > 5000:
                break
    return Grid(cells, merges, last_content, max_c_seen)

# ----------------------------------------------------------------------------
# dates: sheet-name parsing and in-sheet FECHA cross-check
# ----------------------------------------------------------------------------

NAME_DATE_RE = re.compile(r"^\s*(\d{1,2})[-_. ]+(\d{1,2})[-_. ]+(\d{2,4})")


def parse_sheet_name_date(name: str):
    """'22_03-26 (2)' -> date(2026, 3, 22); None if unparsable. Day first."""
    s = re.sub(r"\(\d+\)", "", name).strip().replace("_", "-")
    m = NAME_DATE_RE.match(s)
    if not m:
        return None
    d, mo, y = (int(g) for g in m.groups())
    if y < 100:
        y += 2000
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def find_fecha_date(grid: Grid):
    """Locate the 'FECHA:' label (around B4/B5) and the datetime to its right."""
    for r in range(1, 13):
        for c in range(1, 13):
            v = grid.aval(r, c)
            if isinstance(v, str) and norm_text(v).startswith("fecha"):
                for cc in range(c + 1, c + 12):
                    w = grid.aval(r, cc)
                    if isinstance(w, dt.datetime) and w.year > 2000:
                        return w.date()
                    # some sheets hold the FECHA as text ('02-07-2026')
                    if isinstance(w, str) and DATEISH_RE.match(w):
                        d = parse_sheet_name_date(w)
                        if d:
                            return d
    return None

# ----------------------------------------------------------------------------
# hour-axis detection
# ----------------------------------------------------------------------------

def hour_key(v):
    """Map a cell value to an 'unwrapped' hour: 9..23 for same-day times,
    24..32 for the 1900-epoch (next-day) datetimes. None if not a round hour.
    """
    if isinstance(v, dt.time):
        if v.minute == 0 and v.second == 0:
            return v.hour, False
        return None
    if isinstance(v, dt.datetime):
        if v.year in (1899, 1900) and v.minute == 0 and v.second == 0:
            return v.hour + 24, True
        return None
    if isinstance(v, str):
        m = TIMESTR_RE.match(v)
        if m and m.group(2) == "00":
            h = int(m.group(1))
            if 0 <= h <= 23:
                return h, False
        return None
    return None


class Run:
    __slots__ = ("col", "start", "end", "hours")

    def __init__(self, col, start, end, hours):
        self.col, self.start, self.end, self.hours = col, start, end, hours

    def __len__(self):
        return self.end - self.start + 1


def find_axis_runs(grid: Grid) -> list[Run]:
    """Vertical runs of strictly increasing round hours, per column."""
    runs: list[Run] = []
    for c in range(1, grid.max_col + 1):
        cur: dict[int, int] = {}
        prev_uw = None
        start = None
        for r in range(1, grid.max_row + 2):        # +2 -> final flush
            hk = hour_key(grid.aval(r, c)) if r <= grid.max_row else None
            uw = None
            if hk is not None:
                h0, epoch = hk
                if prev_uw is None:
                    uw = h0
                else:
                    opts = [h0] if epoch else [h0, h0 + 24]
                    good = [o for o in opts if prev_uw < o <= prev_uw + 6]
                    uw = min(good) if good else None
            if uw is None:
                if cur:
                    runs.append(Run(c, start, r - 1, cur))
                cur, prev_uw, start = {}, None, None
                if hk is not None:                   # value starts a new run
                    h0, epoch = hk
                    cur = {r: h0}
                    prev_uw, start = h0, r
            else:
                if not cur:
                    start = r
                cur[r] = uw
                prev_uw = uw
    return runs


DATEISH_RE = re.compile(r"^\s*\d{1,2}[-_./ ]+\d{1,2}[-_./ ]+\d{2,4}\s*$")


def is_valid_axis(grid: Grid, run: Run) -> bool:
    """Reject runs sitting under a text header (e.g. 'HORA' data columns or
    the lab sample-delivery tables): a real axis has a date or nothing above.

    The block's own date header is normally a datetime (a '=+F4' formula), but
    on some sheets (02-07-2026 .. 06-07-2026) it was typed as *text*
    ('02-07-2026'). A date-looking string is therefore NOT a disqualifier -
    without this exception those sheets yield no blocks at all.
    """
    for dr in (1, 2):
        v = grid.aval(run.start - dr, run.col)
        if isinstance(v, str) and v.strip() and not DATEISH_RE.match(v):
            return False
    return True


class Band:
    """A horizontal band of side-by-side blocks sharing the same rows."""

    def __init__(self):
        self.runs: list[Run] = []
        self.top = 10**9
        self.bottom = 0

    def add(self, run: Run):
        self.runs.append(run)
        self.top = min(self.top, run.start)
        self.bottom = max(self.bottom, run.end)

    def overlaps(self, run: Run) -> bool:
        return run.start <= self.bottom and run.end >= self.top

    def hour_map(self) -> dict[int, int]:
        hours: dict[int, int] = {}
        for run in sorted(self.runs, key=len, reverse=True):
            for r, uw in run.hours.items():
                hours.setdefault(r, uw)
        return hours

    @property
    def axis_cols(self):
        return sorted({r.col for r in self.runs})


def build_bands(grid: Grid) -> list[Band]:
    runs = [r for r in find_axis_runs(grid) if is_valid_axis(grid, r)]
    seeds = sorted((r for r in runs if len(r) >= 12), key=lambda r: r.start)
    bands: list[Band] = []
    for run in seeds:
        for band in bands:
            if band.overlaps(run):
                band.add(run)
                break
        else:
            band = Band()
            band.add(run)
            bands.append(band)
    # attach shorter fragments (e.g. an axis with one missing cell)
    for run in (r for r in runs if 4 <= len(r) < 12):
        for band in bands:
            if band.overlaps(run) and run.col not in band.axis_cols:
                band.add(run)
                break
    return bands

# ----------------------------------------------------------------------------
# header discovery within a band
# ----------------------------------------------------------------------------

PROMEDIO_RE = re.compile(r"promed")     # matches the 'Promeido' typo too


def is_corrupt_title(s) -> bool:
    return not isinstance(s, str) or not re.search(r"[A-Za-zÀ-ÿ0-9]{2}", s)


def find_meas_row(grid: Grid, band: Band):
    """Nearest row above the first hour row that holds header-like text."""
    c_lo = min(band.axis_cols)
    for dr in (1, 2, 3):
        r = band.top - dr
        if r < 1:
            break
        for c in range(c_lo + 1, grid.max_col + 1):
            v = grid.aval(r, c)
            if isinstance(v, str) and v.strip() and not PROMEDIO_RE.search(norm_text(v)):
                return r
    return None


def row_anchors(grid: Grid, r: int, c_from: int):
    """Distinct (anchor_col, text, span) triples of string cells on row r."""
    seen = set()
    out = []
    for c in range(c_from, grid.max_col + 1):
        ar, ac = grid.anchor_of(r, c)
        if ar != r or (ar, ac) in seen:
            continue
        seen.add((ar, ac))
        v = grid.cells.get((ar, ac))
        if isinstance(v, str) and v.strip():
            out.append((ac, v.strip(), grid.col_span(r, ac)))
    return out

# ----------------------------------------------------------------------------
# value classification / normalization
# ----------------------------------------------------------------------------

def unit_hint_for(meas_norm: str) -> str:
    if "pasante" in meas_norm or "p80" in meas_norm:
        return "percent/um"
    if "%" in meas_norm or "cp" in meas_norm.split():
        return "fraction_0_1"
    if "ph" in meas_norm.split() or meas_norm.startswith("ph"):
        return "pH"
    if meas_norm == "hora":
        return "time"
    if "densimetro" in meas_norm:
        return "density"
    return ""


def fmt_raw(v) -> str:
    if isinstance(v, dt.datetime):
        return v.isoformat(sep=" ")
    if isinstance(v, dt.time):
        return v.isoformat()
    return str(v)


def is_percent_meas(meas_norm: str) -> bool:
    """True for measurements expressed as a proportion ('% Solido', '% Humedad',
    'Cp %'), excluding the '% Pasante / P80' composite."""
    if PASANTE_RE.search(meas_norm):
        return False
    return "%" in meas_norm or "cp" in meas_norm.split()


# plausible band for a solids proportion once expressed 0-1
SOLIDO_MIN, SOLIDO_MAX = 0.01, 1.00


def normalize_pct(v: float, meas_norm: str):
    """Express percentage-type measurements as a FRACTION in 0-1.

    The source workbooks mix both conventions in the same column: most cells
    hold 0.55, a handful hold 55. Anything above 1.5 is therefore read as a
    0-100 figure and divided by 100; 1.5 is a safe cut because a proportion
    never legitimately exceeds 1 and the smallest 0-100 reading seen is 17.
    """
    if is_percent_meas(meas_norm) and v > 1.5:
        return round(v / 100.0, 6)
    return v


# Junk characters typed inside an otherwise numeric cell ('55}%', "60'%",
# '6+2%'). ':' and ';' are deliberately NOT here - a colon means the cell is a
# clock time, and stripping it would forge a number ('16:!8' -> 168, '18:071'
# -> 180.71). Those stay 'text'.
JUNK_CHARS = str.maketrans("", "", "}{()[]'\"+_!¡?*· ")
NUMERIC_RE = re.compile(r"^\d+(?:\.\d+)?$")
STOPPED_WORDS = ("detenido", "detencion", "fuera servicio", "sin servicio")


def looks_stopped(s_norm: str) -> bool:
    """Operational states, tolerant of the many misspellings in the source
    ('Dertenido', 'Deteniudo', 'dtenido', 'deenido') and of the 'sin ...'
    family ('sin flujo', 'sin llegada', 'sin recirculacion', 'sin energia')."""
    if s_norm.startswith("sin ") or s_norm.startswith("s/ "):
        return True
    for w in STOPPED_WORDS:
        if w in s_norm:
            return True
    # fuzzy: catches the misspelt 'detenido' variants
    return difflib.SequenceMatcher(None, s_norm, "detenido").ratio() >= 0.75


def repair_number(s: str):
    """Recover a number from a typo'd numeric cell, else None.

    Only unambiguous repairs are accepted: junk characters are dropped, ',' and
    doubled '.' are read as one decimal separator, and a stray letter O is read
    as a zero. Anything still not a plain number (two decimal points, a stray
    '-' or ':') is left alone rather than guessed at.
    """
    t = s.replace("%", "").strip()
    t = t.translate(JUNK_CHARS)
    t = t.replace(",", ".")
    t = re.sub(r"\.{2,}", ".", t)              # '10..8' -> '10.8'
    if re.fullmatch(r"[\d.]*[Oo][\d.]*", t):   # '11.O' -> '11.0'
        t = t.replace("O", "0").replace("o", "0")
    return float(t) if NUMERIC_RE.match(t) else None


def classify_value(raw, meas_norm: str):
    """-> (value, flag, p_pasante, p80).

    flags: ok | repaired | suspect | composite | time | stopped | sentinel | text
    """
    p_pas = p80 = None
    if isinstance(raw, bool):
        return None, "text", p_pas, p80
    if isinstance(raw, (dt.datetime, dt.time)):
        return None, "time", p_pas, p80
    if isinstance(raw, (int, float)):
        return grade(normalize_pct(float(raw), meas_norm), meas_norm, "ok")
    s = str(raw).strip()
    s_norm = norm_text(s)
    if s_norm in SENTINELS:
        return None, "sentinel", p_pas, p80
    if looks_stopped(s_norm):
        return None, "stopped", p_pas, p80
    # composite '% Pasante / P80', tolerating '79(78' for '79/78'
    cs = re.sub(r"[(\[\\|]", "/", s)
    m = COMPOSITE_RE.match(cs)
    if m:
        p_pas = float(m.group(1).replace(",", "."))
        p80 = float(m.group(2).replace(",", "."))
        return None, "composite", p_pas, p80
    if TIMESTR_RE.match(s):
        return None, "time", p_pas, p80
    try:
        v = float(s.replace(",", "."))
    except ValueError:
        v = repair_number(s)
        if v is None:
            return None, "text", p_pas, p80
        return grade(normalize_pct(v, meas_norm), meas_norm, "repaired")
    return grade(normalize_pct(v, meas_norm), meas_norm, "ok")


def grade(value: float, meas_norm: str, flag: str):
    """Demote physically impossible solids proportions to 'suspect' so they are
    captured and auditable without silently entering the analysis."""
    if SOLIDO_RE.match(meas_norm) and not (SOLIDO_MIN <= value <= SOLIDO_MAX):
        return round(value, 6), "suspect", None, None
    return round(value, 6), flag, None, None

# ----------------------------------------------------------------------------
# per-sheet extraction
# ----------------------------------------------------------------------------

class Report:
    def __init__(self):
        self.lines: list[str] = []
        self.date_mismatches: list[str] = []
        self.skipped: list[str] = []
        self.recovered_areas: list[str] = []
        self.fallback_locations = Counter()
        self.unheadered: list[str] = []

    def log(self, msg: str):
        self.lines.append(msg)


class Memory:
    """Cross-sheet memory used to repair corrupt/missing headers."""

    def __init__(self):
        self.area_by_locset: dict[frozenset, Counter] = defaultdict(Counter)
        self.loc_by_area_meas: dict[tuple[str, str], Counter] = defaultdict(Counter)

    def learn_area(self, locs: frozenset, title: str):
        if locs:
            self.area_by_locset[locs][title] += 1

    def recall_area(self, locs: frozenset):
        if locs in self.area_by_locset:
            return self.area_by_locset[locs].most_common(1)[0][0]
        best, best_j = None, 0.0
        for known, titles in self.area_by_locset.items():
            j = len(known & locs) / max(1, len(known | locs))
            if j > best_j:
                best, best_j = titles.most_common(1)[0][0], j
        return best if best_j >= 0.5 else None


def split_area_title(title: str):
    """'MOLIENDA  "Control ..."' -> ('MOLIENDA', 'Control ...')."""
    m = re.search(r'"([^"]*)"', title)
    note = m.group(1).strip() if m else ""
    clean = re.sub(r'"[^"]*"?', "", title).strip().strip(",").strip()
    return clean, note


AREA_CODE_RE = re.compile(r"^([A-Z]{2,3})-0*(\d{1,4})$")


def canon_area(name: str) -> str:
    """Zero-pad equipment codes used as area titles so the same area does not
    split in two: the sheets write both 'BX-23' and 'BX-0023'. Applied to AREA
    titles only - location strings are left exactly as authored.
    """
    m = AREA_CODE_RE.match(name.strip().upper())
    return f"{m.group(1)}-{int(m.group(2)):04d}" if m else name


def extract_sheet(grid: Grid, meta: dict, memory: Memory, report: Report):
    """Extract hourly rows + per-shift summary rows from one sheet grid."""
    hourly: list[dict] = []
    summary: list[dict] = []
    date = meta["date"]

    for band in build_bands(grid):
        meas_row = find_meas_row(grid, band)
        if meas_row is None:
            report.log(f"  ! band rows {band.top}-{band.bottom} in "
                       f"{meta['sheet_name']!r}: no measurement header found; skipped")
            continue
        loc_row, area_row = meas_row - 1, meas_row - 2
        hours = band.hour_map()
        c_lo = min(band.axis_cols)

        # ---- area spans on the area row (string anchors + their col spans)
        area_anchors = row_anchors(grid, area_row, c_lo)

        def area_for(col):
            for ac, text, (c1, c2) in area_anchors:
                if c1 <= col <= c2:
                    return ac, text, (c1, c2)
            return None, None, None

        # ---- measurement anchors on the measurement row
        meas_anchors = row_anchors(grid, meas_row, c_lo + 1)
        covered = set()
        for ac, _t, (c1, c2) in meas_anchors:
            covered.update(range(c1, c2 + 1))

        # fallback: columns with data but no measurement header (seen on
        # 13-01-2026 where the '% Humedad' header of column W was cleared)
        for c in range(c_lo + 1, grid.max_col + 1):
            if c in covered or c in band.axis_cols:
                continue
            if area_for(c)[0] is None:
                continue
            anchors_with_data = {grid.anchor_of(r, c) for r in hours
                                 if grid.aval(r, c) is not None}
            if len(anchors_with_data) >= 3:
                meas_anchors.append((c, "(sin encabezado)", (c, c)))
                report.unheadered.append(
                    f"{meta['source_file']}::{meta['sheet_name']} col "
                    f"{get_column_letter(c)}: data without measurement header")

        # ---- resolve (area, location) per measurement anchor
        groups: dict[object, dict] = {}
        resolved: list[dict] = []
        for ac, meas_text, (c1, c2) in meas_anchors:
            a_col, a_title, a_span = area_for(c1)
            loc_v = grid.aval(loc_row, c1)
            location = loc_v.strip() if isinstance(loc_v, str) and loc_v.strip() else None
            g = groups.setdefault(a_col, {"title": a_title, "span": a_span,
                                          "locs": set(), "items": []})
            if location:
                g["locs"].add(location)
            resolved.append({"meas_col": c1, "meas_end": c2, "meas": meas_text,
                             "area_col": a_col, "location": location})
            g["items"].append(resolved[-1])

        # learn / repair area titles per group
        for a_col, g in groups.items():
            locset = frozenset(g["locs"])
            if g["title"] is not None and not is_corrupt_title(g["title"]):
                memory.learn_area(locset, g["title"])
                g["final_title"] = g["title"]
            else:
                recalled = memory.recall_area(locset)
                if recalled:
                    g["final_title"] = recalled
                    report.recovered_areas.append(
                        f"{meta['source_file']}::{meta['sheet_name']}: corrupt/missing "
                        f"area title {g['title']!r} -> recovered as {recalled!r} "
                        f"(locations {sorted(locset)})")
                else:
                    span = g["span"] or (min(x["meas_col"] for x in g["items"]),
                                         max(x["meas_col"] for x in g["items"]))
                    g["final_title"] = (f"AREA_DESCONOCIDA "
                                        f"[{get_column_letter(span[0])}-{get_column_letter(span[1])}]")
                    report.recovered_areas.append(
                        f"{meta['source_file']}::{meta['sheet_name']}: corrupt/missing "
                        f"area title {g['title']!r} -> synthetic {g['final_title']!r}")

        # split clean name / note; disambiguate duplicates ('RELAVE' x2).
        # The suffix must be STABLE across sheets: columns drift by a row/column
        # between months, so a column-letter suffix would split one physical
        # table into 'RELAVE [P]' and 'RELAVE [Q]'. Key on the block's own
        # location set instead, which does not drift.
        clean_names = Counter()
        for a_col, g in groups.items():
            g["clean"], g["note"] = split_area_title(g["final_title"])
            g["clean"] = canon_area(g["clean"])
            clean_names[g["clean"]] += 1
        for a_col, g in groups.items():
            if clean_names[g["clean"]] > 1:
                tag = (sorted(g["locs"])[0] if g["locs"]
                       else get_column_letter(a_col) if a_col else "?")
                g["clean"] = f"{g['clean']} [{tag}]"

        # location repair: use memory, else nearest header to the left
        for a_col, g in groups.items():
            for item in g["items"]:
                meas_norm = norm_text(item["meas"])
                if item["location"]:
                    memory.loc_by_area_meas[(g["clean"], meas_norm)][item["location"]] += 1
                else:
                    recalled = memory.loc_by_area_meas.get((g["clean"], meas_norm))
                    if recalled:
                        item["location"] = recalled.most_common(1)[0][0]
                        report.fallback_locations["memory"] += 1
                    else:
                        for c in range(item["meas_col"] - 1, c_lo, -1):
                            v = grid.aval(loc_row, c)
                            if isinstance(v, str) and v.strip():
                                item["location"] = v.strip()
                                report.fallback_locations["nearest-left"] += 1
                                break
                        else:
                            item["location"] = ""
                            report.fallback_locations["none"] += 1

        # ---- emit hourly rows
        for a_col, g in groups.items():
            for item in g["items"]:
                meas_norm = norm_text(item["meas"])
                base = {
                    "source_file": meta["source_file"],
                    "sheet_name": meta["sheet_name"],
                    "date": date,
                    "area": g["clean"],
                    "area_note": g["note"],
                    "location": item["location"],
                    "measurement": item["meas"],
                    "is_solido": bool(SOLIDO_RE.match(meas_norm)),
                    "unit_hint": unit_hint_for(meas_norm),
                }
                for r in sorted(hours):
                    raw = grid.aval(r, item["meas_col"])
                    if raw is None:
                        continue
                    uw = hours[r]
                    if uw < 9:                      # plain post-midnight time
                        uw += 24
                    value, flag, p_pas, p80 = classify_value(raw, meas_norm)
                    hourly.append({**base,
                                   "timestamp": dt.datetime.combine(date, dt.time()) +
                                                dt.timedelta(hours=uw),
                                   "hour": f"{uw % 24:02d}:00",
                                   "shift": "dia" if 9 <= uw <= 20 else "noche",
                                   "value_raw": fmt_raw(raw),
                                   "value": value,
                                   "flag": flag,
                                   "p_pasante": p_pas,
                                   "p80": p80})

                # ---- Promedio T Dia / Noche rows just below the band
                for r in range(band.bottom + 1, band.bottom + 4):
                    label = next((grid.aval(r, c) for c in band.axis_cols
                                  if isinstance(grid.aval(r, c), str)
                                  and PROMEDIO_RE.search(norm_text(grid.aval(r, c)))),
                                 None)
                    if label is None:
                        continue
                    raw = grid.aval(r, item["meas_col"])
                    if raw is None:
                        continue
                    value, flag, _pp, _p8 = classify_value(raw, meas_norm)
                    summary.append({
                        "source_file": meta["source_file"],
                        "sheet_name": meta["sheet_name"],
                        "date": date,
                        "block": "promedio_turno",
                        "source": "",
                        "shift": "dia" if "dia" in norm_text(label) else "noche",
                        "area": g["clean"],
                        "location": item["location"],
                        "measurement": item["meas"],
                        "value_raw": fmt_raw(raw),
                        "value": value})

    summary.extend(extract_cp_block(grid, meta))
    return hourly, summary


def extract_cp_block(grid: Grid, meta: dict) -> list[dict]:
    """The 'Uso de Metalurgia' Cp % summary block (top-right, Feb onward)."""
    out = []
    for r in range(1, 8):
        for c in range(10, grid.max_col + 1):
            v = grid.aval(r, c)
            if not (isinstance(v, str) and norm_text(v).startswith("uso de metalurgia")):
                continue
            # header row: >= 3 'Cp %' cells; next row holds the locations
            for hr in range(r, r + 4):
                cp_cols = [cc for cc in range(c, grid.max_col + 1)
                           if isinstance(grid.aval(hr, cc), str)
                           and norm_text(grid.aval(hr, cc)) == "cp %"]
                if len(cp_cols) < 3:
                    continue
                loc_row = hr + 1
                locs = {cc: str(grid.aval(loc_row, cc)).strip() for cc in cp_cols
                        if grid.aval(loc_row, cc) is not None}
                for dr in range(1, 7):
                    rr = loc_row + dr
                    src = grid.aval(rr, c)
                    shift = grid.aval(rr, c + 1)
                    if not (isinstance(src, str) and isinstance(shift, str)):
                        continue
                    for cc, loc in locs.items():
                        raw = grid.aval(rr, cc)
                        if raw is None:
                            continue
                        # 'Cp %' mixes 0.523 and 52.3 forms; classify_value
                        # normalizes both to the 0-1 fraction convention.
                        value, flag, _pp, _p8 = classify_value(raw, "cp %")
                        out.append({
                            "source_file": meta["source_file"],
                            "sheet_name": meta["sheet_name"],
                            "date": meta["date"],
                            "block": "uso_metalurgia",
                            "source": src.strip(),
                            "shift": "dia" if "dia" in norm_text(shift) else "noche",
                            "area": "",
                            "location": loc,
                            "measurement": "Cp %",
                            "value_raw": fmt_raw(raw),
                            "value": value})
                return out
    return out

# ----------------------------------------------------------------------------
# driver
# ----------------------------------------------------------------------------

def process_workbook(path: Path, memory: Memory, report: Report):
    hourly: list[dict] = []
    summary: list[dict] = []
    merges = sheet_merge_map(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    report.log(f"\n=== {path.name}: {len(wb.sheetnames)} sheets")
    for sheet_name in wb.sheetnames:
        try:
            grid = load_grid(wb[sheet_name], merges.get(sheet_name, []))
            name_date = parse_sheet_name_date(sheet_name)
            fecha = find_fecha_date(grid)
            date = fecha or name_date
            if date is None:
                report.skipped.append(f"{path.name}::{sheet_name!r}: no parsable "
                                      f"date (sheet name or FECHA)")
                continue
            if fecha and name_date and fecha != name_date:
                report.date_mismatches.append(
                    f"{path.name}::{sheet_name!r}: sheet-name date {name_date} "
                    f"!= FECHA {fecha} -> using FECHA")
            elif fecha is None:
                report.log(f"  ~ {sheet_name!r}: no FECHA cell, "
                           f"using sheet-name date {name_date}")
            meta = {"source_file": path.name, "sheet_name": sheet_name,
                    "date": date}
            h, s = extract_sheet(grid, meta, memory, report)
            if not h:
                report.skipped.append(f"{path.name}::{sheet_name!r}: no hourly "
                                      f"blocks detected")
            hourly.extend(h)
            summary.extend(s)
        except Exception as exc:                     # never crash on one sheet
            report.skipped.append(f"{path.name}::{sheet_name!r}: ERROR {exc!r}")
    wb.close()
    return hourly, summary


def workbook_sort_key(path: Path):
    """Earliest sheet-name date, so files are processed chronologically and
    header-repair memory is learned before the corrupted sheets appear."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        dates = [d for d in (parse_sheet_name_date(s) for s in wb.sheetnames) if d]
        wb.close()
        return min(dates) if dates else dt.date.max
    except Exception:
        return dt.date.max


def write_report(report: Report, df: pd.DataFrame, dup: pd.DataFrame,
                 out_dir: Path):
    L = report.lines
    txt = ["EXTRACTION REPORT - solidos", "=" * 60]
    txt += L
    txt.append("\n--- sheet-name vs FECHA disagreements "
               f"({len(report.date_mismatches)})")
    txt += ["  " + s for s in report.date_mismatches]
    txt.append(f"\n--- sheets skipped / errors ({len(report.skipped)})")
    txt += ["  " + s for s in report.skipped] or ["  (none)"]
    txt.append(f"\n--- corrupt area titles recovered ({len(report.recovered_areas)})")
    txt += ["  " + s for s in sorted(set(report.recovered_areas))]
    txt.append(f"\n--- data columns without measurement header ({len(report.unheadered)})")
    txt += ["  " + s for s in report.unheadered]
    txt.append("\n--- location fallbacks used: "
               + (", ".join(f"{k}={v}" for k, v in report.fallback_locations.items())
                  or "(none)"))

    if not df.empty:
        txt.append("\n--- areas & locations per workbook")
        for f, sub in df.groupby("source_file"):
            txt.append(f"  {f}:")
            txt.append(f"    areas: {sorted(sub['area'].unique())}")
            txt.append(f"    locations: {sorted(sub['location'].unique())}")
        txt.append("\n--- row counts per (area, location, measurement)")
        cnt = df.groupby(["area", "location", "measurement"]).size()
        txt += [f"  {a} | {l} | {m}: {n}" for (a, l, m), n in cnt.items()]
        txt.append("\n--- value flags")
        txt += [f"  {k}: {v}" for k, v in df["flag"].value_counts().items()]

        dates = sorted(df["date"].unique())
        d0, d1 = dates[0], dates[-1]
        all_days = {d0 + dt.timedelta(days=i) for i in range((d1 - d0).days + 1)}
        missing = sorted(all_days - set(dates))
        txt.append(f"\n--- date coverage: {d0} .. {d1} "
                   f"({len(dates)} days, {len(missing)} missing)")
        txt.append("  missing: " + (", ".join(str(d) for d in missing) or "(none)"))

        txt.append(f"\n--- duplicate (date, area, location, measurement, "
                   f"timestamp) keys: {len(dup)}")
        if not dup.empty:
            txt += ["  " + str(t) for t in
                    dup[["date", "area", "location", "measurement",
                         "timestamp"]].head(50).itertuples(index=False)]
    (out_dir / "extraction_report.txt").write_text("\n".join(txt),
                                                  encoding="utf-8")


def main(argv=None):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Extract tidy long-format data "
                                 "from the daily sampling workbooks.")
    ap.add_argument("--raw", default="data/raw", type=Path,
                    help="directory with the .xlsx workbooks")
    ap.add_argument("--out", default="data/processed", type=Path,
                    help="output directory")
    ap.add_argument("--only-solido", action="store_true",
                    help="keep only '% Solido' family rows in the main output")
    ap.add_argument("--include", action="append", metavar="GLOB",
                    help="glob limiting which workbooks in --raw are read "
                         "(repeatable). Use it to process one rolling file on "
                         "its own; the rolling workbook re-issues the same "
                         "dates, so reading two editions at once double-counts "
                         "the overlap.")
    args = ap.parse_args(argv)

    patterns = args.include or ["*.xlsx"]
    found = {p for pat in patterns for p in args.raw.glob(pat)
             if p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")}
    files = sorted(found, key=workbook_sort_key)
    if not files:
        print(f"No .xlsx files matching {patterns} in {args.raw}",
              file=sys.stderr)
        return 1
    args.out.mkdir(parents=True, exist_ok=True)

    memory, report = Memory(), Report()
    hourly, summary = [], []
    for path in files:
        h, s = process_workbook(path, memory, report)
        report.log(f"  {path.name}: {len(h)} hourly rows, {len(s)} summary rows")
        hourly.extend(h)
        summary.extend(s)

    cols = ["source_file", "sheet_name", "date", "area", "area_note",
            "location", "measurement", "is_solido", "timestamp", "hour",
            "shift", "value_raw", "value", "unit_hint", "flag",
            "p_pasante", "p80"]
    df = pd.DataFrame(hourly, columns=cols)
    if args.only_solido:
        df = df[df["is_solido"]].reset_index(drop=True)
    df = df.sort_values(["date", "area", "location", "measurement",
                         "timestamp"], kind="stable").reset_index(drop=True)

    key = ["date", "area", "location", "measurement", "timestamp"]
    dup = df[df.duplicated(key, keep=False)]

    df.to_csv(args.out / "solidos_long.csv", index=False,
              encoding="utf-8-sig")
    parquet_note = ""
    try:
        df.to_parquet(args.out / "solidos_long.parquet", index=False)
    except Exception as exc:
        parquet_note = f" (parquet skipped: {type(exc).__name__})"

    sdf = pd.DataFrame(summary, columns=["source_file", "sheet_name", "date",
                                         "block", "source", "shift", "area",
                                         "location", "measurement",
                                         "value_raw", "value"])
    sdf.to_csv(args.out / "resumen_turno_cp.csv", index=False,
               encoding="utf-8-sig")

    write_report(report, df, dup, args.out)

    print(f"Files processed : {len(files)}")
    print(f"Hourly rows     : {len(df)}{parquet_note}")
    print(f"  % Solido rows : {int(df['is_solido'].sum())}")
    print(f"Summary rows    : {len(sdf)} -> resumen_turno_cp.csv")
    if len(df):
        print(f"Date coverage   : {df['date'].min()} .. {df['date'].max()} "
              f"({df['date'].nunique()} days)")
        print(f"Areas           : {sorted(df['area'].unique())}")
        print(f"Measurements    : {sorted(df['measurement'].unique())}")
    print(f"Duplicate keys  : {len(dup)}")
    print(f"Sheets skipped  : {len(report.skipped)}  |  date fixes: "
          f"{len(report.date_mismatches)}  (see extraction_report.txt)")
    return 0


if __name__ == "__main__":
    sys.exit(main())

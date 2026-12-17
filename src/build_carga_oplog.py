#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_carga_oplog.py
====================

Second stage of the pipeline. Takes the tidy long table produced by
``extract_solidos.py`` and pivots it into the OpLog upload layout modelled on
``data/template_carga_oplog.xlsx``:

    rows    = 2-hour time windows going down (Date | Hasta | Shift)
    columns = one location per column going right, values as fractions 0-1

    python src/build_carga_oplog.py            -> data/processed/carga_oplog.xlsx

Differences from the colleague's template, as requested
-------------------------------------------------------
* The template only carries the ODD-start windows (07-09, 09-11, ... 05-07).
  We emit ALL 24 two-hour windows per day - i.e. a window starting at every
  hour - and add an autofilter so the ``Ventana`` column can be filtered to
  ``Par`` (even starts: 08-10, 10-12, ...) or ``Impar`` (the colleague's
  original grid).
* Because the windows start every hour but span two hours, CONSECUTIVE WINDOWS
  OVERLAP and a reading is therefore counted in two of them. Filtering
  ``Ventana`` to a single parity restores a clean non-overlapping tiling of the
  day; that is exactly what the filter button is for.
* The single ``BX-0023`` template column is split into two - ``BX-0023
  Llegada`` and ``BX-0023 Recirculacion`` - appended at the end in that order.

Conventions
-----------
* Window membership is half-open, ``[start, end)``: a reading at 10:00 belongs
  to 09:00-11:00 and to 10:00-12:00, never to 08:00-10:00.
* A day block runs 07:00 -> 07:00 of the next day and ``Shift`` follows the
  TEMPLATE's rule: ``Dia`` for windows starting 07:00-18:00, ``Noche``
  otherwise. NOTE this differs from the ``shift`` column in
  ``solidos_long.csv``, which uses the source sheets' own 09:00-20:00 /
  21:00-08:00 split. Readings are placed by their absolute ``timestamp``, so
  the grid is authoritative here.
* Values are FRACTIONS IN 0-1 (0.55 = 55 % solids), matching the convention in
  ``solidos_long.csv``.
* Only usable ``% Solido`` readings are loaded: ``is_solido`` and
  ``flag in ('ok', 'repaired')`` - i.e. clean cells plus typo'd ones recovered
  to an unambiguous number. Sentinels (``-``, ``x``), stopped equipment
  (``Detenido``, ``sin flujo``), unrecoverable text and physically impossible
  ``suspect`` values stay out, leaving the cell blank for the loader.
* When more than one reading falls inside a window the MEAN is written and the
  occurrence is counted in the report.
"""

from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# COLUMN MAPPING  ->  edit here if a stream moves
#
# (template column header, source area, source location, source measurement)
# `area=None` means "match on location + measurement alone".
# A mapping with source_location=None is emitted as an empty column (the
# template asks for it but the source workbooks never carry it).
# ---------------------------------------------------------------------------
MAPPING: list[tuple[str, str | None, str | None, str | None]] = [
    ("Molino SAG",              "MOLIENDA",   "M. SAG",        "% Solido SAG"),
    ("Molino Bolas",            "MOLIENDA",   "M. BOLAS",      "% Solido Bolas"),
    ("OF BHC",                  "MOLIENDA",   "HIDROCICLONES", "% Solido OVER"),
    ("Leach Tank 1",            "LIXIVIACIÓN", "TA-0001",      "%Solido"),
    ("Leach Tank 2",            None,          None,           None),   # TA-0002: absent from source
    ("Leach Tank 3",            "LIXIVIACIÓN", "TA-0003",      "%Solido"),
    ("Leach Tank 4",            "LIXIVIACIÓN", "TA-0004",      "%Solido"),
    ("Detox Tank (TA22/TA14)",  "DETOXIFICACIÓN", "TA-0014",   "%Solido"),
    ("UF TH-0001",              None,          None,           None),   # absent from source
    ("UF TH-0002",              "CCD",        "UNDER TH-0002", "%Solido"),
    ("UF TH-0003",              "CCD",        "UNDER TH-0003", "%Solido"),
    # Confirmed with the process owner: ALIM. -> UF TH-0006, U. -> UF TH-0006_R
    ("UF TH-0006",              None,         "ALIM. TH-06",   "%Solido"),
    ("UF TH-0006_R",            None,         "U. TH-06",      "%Solido"),
    # The template's single BX-0023 column split in two, in this order
    ("BX-0023 Llegada",         "BX-0023",    "LLEGADA",       "%Solido"),
    ("BX-0023 Recirculacion",   "BX-0023",    "RECIRCULACION", "%Solido"),
]

TITLE = "Reporte SI Solidos Metal"
SUBTITLE = "Salares Norte"
DAY_START_HOUR = 7          # a day block runs 07:00 -> 07:00
WINDOW_HOURS = 2
DAY_SHIFT_RANGE = (7, 18)   # window start hours counted as 'Dia'

# ---------------------------------------------------------------------------


# Flags accepted into the upload file. 'repaired' cells are typo'd originals
# recovered to an unambiguous number; 'suspect' ones are physically impossible
# and are deliberately left out (reported on the console instead).
LOAD_FLAGS = ("ok", "repaired")


def load_long(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, encoding="utf-8-sig")
    df["timestamp"] = pd.to_datetime(df["timestamp"])
    usable = df[df["is_solido"] & df["flag"].isin(LOAD_FLAGS)
                & df["value"].notna()]
    return usable.copy()


def build_window_grid(t_min: pd.Timestamp, t_max: pd.Timestamp) -> pd.DataFrame:
    """Continuous grid of 2-hour windows starting every hour, in day blocks
    that run DAY_START_HOUR -> DAY_START_HOUR of the following day."""
    first_day = (t_min - pd.Timedelta(hours=DAY_START_HOUR)).normalize()
    last_day = (t_max - pd.Timedelta(hours=DAY_START_HOUR)).normalize()
    starts = []
    day = first_day
    while day <= last_day:
        base = day + pd.Timedelta(hours=DAY_START_HOUR)
        starts.extend(base + pd.Timedelta(hours=k) for k in range(24))
        day += pd.Timedelta(days=1)
    grid = pd.DataFrame({"start": starts})
    grid["end"] = grid["start"] + pd.Timedelta(hours=WINDOW_HOURS)
    h = grid["start"].dt.hour
    grid["shift"] = ["Día" if DAY_SHIFT_RANGE[0] <= x <= DAY_SHIFT_RANGE[1]
                     else "Noche" for x in h]
    grid["ventana"] = ["Par" if x % 2 == 0 else "Impar" for x in h]
    grid["rango"] = [f"{s:%H:%M} - {e:%H:%M}"
                     for s, e in zip(grid["start"], grid["end"])]
    return grid


def assign_columns(usable: pd.DataFrame):
    """Tag each reading with its template column; return (tagged, unmapped)."""
    frames, used = [], pd.Series(False, index=usable.index)
    for header, area, loc, meas in MAPPING:
        if loc is None:
            continue
        m = usable["location"] == loc
        if meas is not None:
            m &= usable["measurement"] == meas
        if area is not None:
            # area names carry a ' [tag]' suffix for the split RELAVE tables
            m &= usable["area"].str.startswith(area)
        sel = usable[m]
        if len(sel):
            frames.append(sel.assign(col=header))
        used |= m
    tagged = (pd.concat(frames, ignore_index=True) if frames
              else usable.head(0).assign(col=pd.Series(dtype=str)))
    return tagged, usable[~used]


def pivot_to_grid(tagged: pd.DataFrame, grid: pd.DataFrame):
    """Spread readings over the (overlapping) windows they belong to.

    A reading at time t falls inside the windows starting at floor(t) and at
    floor(t) - 1h, given half-open [start, end) membership.
    """
    floors = tagged["timestamp"].dt.floor("h")
    parts = [tagged.assign(start=floors + pd.Timedelta(hours=off))
             for off in (0, -1)]
    exploded = pd.concat(parts, ignore_index=True)
    # keep only windows that exist in the grid
    exploded = exploded[exploded["start"].isin(set(grid["start"]))]

    values = exploded.pivot_table(index="start", columns="col",
                                  values="value", aggfunc="mean")
    counts = exploded.pivot_table(index="start", columns="col",
                                  values="value", aggfunc="size")
    headers = [h for h, *_ in MAPPING]
    values = values.reindex(columns=headers).reindex(grid["start"])
    counts = counts.reindex(columns=headers).reindex(grid["start"]).fillna(0)
    return values.round(4), counts


def trim_empty_edges(grid: pd.DataFrame, values: pd.DataFrame):
    """Drop leading/trailing day blocks that carry no data at all.

    Trimming snaps to whole 24-window day blocks so every block keeps its
    07:00 -> 07:00 shape; interior gaps are kept, since the loader expects a
    continuous grid and a missing day is meaningful.
    """
    nonempty = values.notna().any(axis=1).to_numpy()
    if not nonempty.any():
        return grid, values
    first, last = nonempty.argmax(), len(nonempty) - nonempty[::-1].argmax()
    first -= first % 24                                    # snap down to 07:00
    last += (-last) % 24                                   # snap up to a block end
    return grid.iloc[first:last].reset_index(drop=True), values.iloc[first:last]


# ---------------------------------------------------------------------------
# workbook writing
# ---------------------------------------------------------------------------

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="DDEBF7")
TITLE_FILL = PatternFill("solid", fgColor="1F4E79")


def write_sheet(wb: Workbook, grid: pd.DataFrame, values: pd.DataFrame):
    ws = wb.active
    ws.title = "Carga"
    headers = list(values.columns)
    n_fixed = 3                                  # B=Date, C=Hasta, D=Shift
    first_val_col = 2 + n_fixed                  # E
    last_val_col = first_val_col + len(headers) - 1
    vent_col = last_val_col + 1                  # Ventana helper, far right
    rango_col = vent_col + 1

    # --- title rows, merged like the template
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=rango_col)
    ws.merge_cells(start_row=3, start_column=2, end_row=3, end_column=rango_col)
    for row, text in ((2, TITLE), (3, SUBTITLE)):
        c = ws.cell(row, 2, text)
        c.font = Font(bold=True, size=13 if row == 2 else 11, color="FFFFFF")
        c.fill = TITLE_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")

    # --- row 4: location names ; row 5: Date/Shift labels + unit row
    for i, h in enumerate(headers):
        c = ws.cell(4, first_val_col + i, h)
        c.font = Font(bold=True, size=9)
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
        c.border = BORDER
        u = ws.cell(5, first_val_col + i, "%")
        u.font = Font(bold=True)
        u.alignment = Alignment(horizontal="center")
        u.border = BORDER
    for col, label in ((2, "Date"), (3, "Hasta"), (4, "Shift"),
                       (vent_col, "Ventana"), (rango_col, "Rango")):
        c = ws.cell(5, col, label)
        c.font = Font(bold=True)
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center")
        c.border = BORDER

    # --- data rows
    r0 = 6
    for i, (_, g) in enumerate(grid.iterrows()):
        r = r0 + i
        ws.cell(r, 2, g["start"].to_pydatetime()).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(r, 3, g["end"].to_pydatetime()).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(r, 4, g["shift"])
        ws.cell(r, vent_col, g["ventana"])
        ws.cell(r, rango_col, g["rango"])
        row_vals = values.iloc[i]
        for j, h in enumerate(headers):
            v = row_vals[h]
            c = ws.cell(r, first_val_col + j)
            if pd.notna(v):
                c.value = float(v)
                c.number_format = "0.000"
            c.alignment = Alignment(horizontal="center")

    last_row = r0 + len(grid) - 1
    # the filter "button": header row 5, so the Ventana dropdown is usable
    ws.auto_filter.ref = f"B5:{get_column_letter(rango_col)}{last_row}"
    ws.freeze_panes = "E6"
    ws.column_dimensions["B"].width = 19
    ws.column_dimensions["C"].width = 19
    ws.column_dimensions["D"].width = 8
    for i in range(len(headers)):
        ws.column_dimensions[get_column_letter(first_val_col + i)].width = 12
    ws.column_dimensions[get_column_letter(vent_col)].width = 9
    ws.column_dimensions[get_column_letter(rango_col)].width = 15
    ws.row_dimensions[4].height = 30
    return ws


def write_mapping_sheet(wb: Workbook, unmapped: pd.DataFrame):
    ws = wb.create_sheet("Mapeo")
    ws.append(["Columna plantilla", "Área origen", "Location origen",
               "Measurement origen", "Estado"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = HDR_FILL
    for header, area, loc, meas in MAPPING:
        ws.append([header, area or "", loc or "", meas or "",
                   "sin datos en origen" if loc is None else "mapeada"])
    ws.append([])
    ws.append(["Streams de % Solido presentes en el origen y NO cargados:"])
    ws[ws.max_row][0].font = Font(bold=True)
    ws.append(["Área", "Location", "Measurement", "Lecturas", "Media %"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    if len(unmapped):
        agg = (unmapped.groupby(["area", "location", "measurement"])["value"]
               .agg(["size", "mean"]).round(1).reset_index())
        for _, r in agg.iterrows():
            ws.append([r["area"], r["location"], r["measurement"],
                       int(r["size"]), float(r["mean"])])
    for col, w in zip("ABCDE", (26, 22, 18, 20, 20)):
        ws.column_dimensions[col].width = w
    return ws


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[3])
    ap.add_argument("--long", default="data/processed/solidos_long.csv",
                    type=Path, help="tidy long table from extract_solidos.py")
    ap.add_argument("--out", default="data/processed/carga_oplog.xlsx",
                    type=Path, help="output workbook")
    ap.add_argument("--only", choices=["par", "impar"], default=None,
                    help="write only even- or odd-start windows instead of all")
    args = ap.parse_args(argv)

    if not args.long.exists():
        print(f"missing {args.long} - run src/extract_solidos.py first",
              file=sys.stderr)
        return 1

    usable = load_long(args.long)
    tagged, unmapped = assign_columns(usable)
    grid = build_window_grid(usable["timestamp"].min(), usable["timestamp"].max())
    values, counts = pivot_to_grid(tagged, grid)
    grid, values = trim_empty_edges(grid, values)
    counts = counts.loc[values.index]

    if args.only:
        keep = grid["ventana"].eq("Par" if args.only == "par" else "Impar")
        grid, values = grid[keep].reset_index(drop=True), values[keep.to_numpy()]
        counts = counts[keep.to_numpy()]

    args.out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    write_sheet(wb, grid, values)
    write_mapping_sheet(wb, unmapped)
    wb.save(args.out)

    # ---- console summary
    filled = int(values.notna().sum().sum())
    cells = values.shape[0] * values.shape[1]
    multi = int((counts > 1).sum().sum())
    print(f"Windows written : {len(grid)}  "
          f"({grid['ventana'].eq('Par').sum()} Par / "
          f"{grid['ventana'].eq('Impar').sum()} Impar)")
    print(f"Span            : {grid['start'].min():%Y-%m-%d %H:%M} .. "
          f"{grid['end'].max():%Y-%m-%d %H:%M}")
    print(f"Columns         : {values.shape[1]}")
    print(f"Cells filled    : {filled} / {cells} ({100*filled/cells:.1f}%)")
    print(f"Readings placed : {len(tagged)} "
          f"(each lands in 2 overlapping windows)")
    print(f"Windows w/ >1 reading averaged: {multi}")
    print(f"Unmapped % Solido readings    : {len(unmapped)}")
    print("\nper-column fill (values are fractions 0-1):")
    for h in values.columns:
        n = int(values[h].notna().sum())
        mean, lo, hi = values[h].mean(), values[h].min(), values[h].max()
        if n == 0:
            print(f"  {h:24} {n:5} windows  <-- EMPTY (no source data)")
        else:
            print(f"  {h:24} {n:5} windows  mean {mean:.4f}  "
                  f"range {lo:.2f}-{hi:.2f}")
    print(f"\nWrote {args.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

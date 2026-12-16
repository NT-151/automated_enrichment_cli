"""Final stage: combine the three model files into one workbook.

Sheets: Claude | Gemini | Chat (raw copies) | Matched | Non-Matched | Combined Data |
        Field Match Data | Pivot (real Excel PivotTables).
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import MODELS, REMOVED_COLUMNS, TEMPLATE_COLUMNS
from .pivot import Cache, Pivot, add_pivots
from . import geo
from .xlsx_style import WIDE, write_table

BLOCK_FILL = {"Claude": "F4B183", "Gemini": "9DC3E6", "Chat": "A9D18E"}
THICK = Side(style="medium", color="000000")
THIN = Side(style="thin", color="999999")
BOLD = Font(bold=True)


def _full(df: pd.DataFrame) -> pd.DataFrame:
    df = df.fillna("").astype(str).reset_index(drop=True).drop(columns=REMOVED_COLUMNS, errors="ignore")
    for c in TEMPLATE_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    return geo.fill(df[TEMPLATE_COLUMNS + [c for c in df.columns if c not in TEMPLATE_COLUMNS]])


def make_norm(ignore_case_spaces: bool):
    if ignore_case_spaces:
        return lambda v: re.sub(r"\s+", " ", str(v or "")).strip().casefold()
    return lambda v: str(v or "").strip()  # exact (only leading/trailing spaces trimmed)


@dataclass
class UnifyResult:
    path: Path
    keys_matched: int
    row_counts: pd.DataFrame       # per source: rows, matched, non-matched, check
    field_stats: pd.DataFrame
    pair_stats: pd.DataFrame
    duplicate_keys: int


def unify(frames: dict[str, pd.DataFrame], out_path: Path, match_cols: list[str],
          ignore_case_spaces: bool = False, pivots: bool = True, models: list[str] | None = None) -> UnifyResult:
    """Unify the files of two or three models (default: every model in `frames`)."""
    models = [m for m in MODELS if m in (models or frames)]
    if len(models) < 2:
        raise ValueError("Pick at least two models to unify")
    PAIRS = list(combinations(sorted(models), 2))
    n_models = len(models)
    all_label = f"All {n_models} Match"
    # every model block carries the full template (22 columns, same order), extra columns after
    frames = {m: _full(frames[m]) for m in models}
    for m in models:
        if "Company Name" not in frames[m].columns:
            raise ValueError(f"The {m} file has no 'Company Name' column")
    norm = make_norm(ignore_case_spaces)

    # ---------------------------------------------------------- keys & lines
    name_pos = match_cols.index("Company Name") if "Company Name" in match_cols else None

    def key_of(row):
        """The match key. Blanks are part of it: a column every model left blank counts as agreeing.
        No key (None) when the company name, or every key column, is blank."""
        vals = tuple(norm(row.get(c, "")) for c in match_cols)
        if not any(vals) or (name_pos is not None and not vals[name_pos]):
            return None
        return vals

    by_key: dict[tuple, dict[str, list[int]]] = {}
    incomplete: list[tuple[str, int]] = []
    for m in models:
        for i, row in frames[m].iterrows():
            k = key_of(row)
            if k is None:
                incomplete.append((m, i))
            else:
                by_key.setdefault(k, {mm: [] for mm in models})[m].append(i)

    status = {m: [""] * len(frames[m]) for m in models}
    flags = {m: [""] * len(frames[m]) for m in models}
    matched_lines, other_lines = [], []  # each: (sort name, {model: row idx|None}, sources text, flag)
    dup_keys = 0
    for k, idx in by_key.items():
        present = [m for m in models if idx[m]]
        is_match = len(present) == n_models
        dups = [f"{m}×{len(idx[m])}" for m in models if len(idx[m]) > 1]
        blanks = [c for c, v in zip(match_cols, k) if not v]
        notes = (["Duplicate key: " + ", ".join(dups)] if dups else []) + (
            [("Blank in every model: " if is_match else "Incomplete key (blank: ") + ", ".join(blanks)
             + ("" if is_match else ")")] if blanks else [])
        flag = "; ".join(notes)
        dup_keys += bool(dups)
        for j in range(max(len(idx[m]) for m in models)):
            line = {m: (idx[m][j] if j < len(idx[m]) else None) for m in models}
            first = next(frames[m].at[line[m], "Company Name"] for m in models if line[m] is not None)
            src = ("All three" if n_models == 3 else "Both") if is_match else " + ".join(present)
            (matched_lines if is_match else other_lines).append((first, line, src, flag))
        for m in present:
            for i in idx[m]:
                status[m][i] = "Matched" if is_match else "Non-Matched"
                flags[m][i] = flag
    for m, i in incomplete:
        miss = [c for c in match_cols if not norm(frames[m].at[i, c] if c in frames[m].columns else "")]
        flag = "Incomplete key (blank: " + ", ".join(miss) + ")"
        other_lines.append((frames[m].at[i, "Company Name"], {mm: (i if mm == m else None) for mm in models}, m, flag))
        status[m][i] = "Non-Matched"
        flags[m][i] = flag
    matched_lines.sort(key=lambda t: t[0].casefold())
    other_lines.sort(key=lambda t: (t[0].casefold(), t[2]))

    # ---------------------------------------------------------- per-field agreement (by company)
    comp: dict[str, dict[str, int]] = {}
    comp_name: dict[str, str] = {}
    for m in models:
        for i, row in frames[m].iterrows():
            ck = norm(row["Company Name"])
            if ck:
                comp_name.setdefault(ck, row["Company Name"].strip())
                comp.setdefault(ck, {}).setdefault(m, i)  # first row per source
    all_cols: list[str] = []
    for m in models:
        all_cols += [c for c in frames[m].columns if c not in all_cols]
    fields = [c for c in all_cols if c != "Company Name"]
    fm_rows = []
    for c in fields:
        for ck, rows in comp.items():
            v = {m: norm(frames[m].at[i, c]) if c in frames[m].columns else "" for m, i in rows.items()}
            all3 = int(len(v) == n_models and len(set(v.values())) == 1 and bool(next(iter(v.values()))))
            pair = [int(a in v and b in v and v[a] == v[b] and bool(v[a])) for a, b in PAIRS]
            fm_rows.append([c, comp_name[ck], all3, *pair])
    total = len(comp)
    fm = pd.DataFrame(fm_rows, columns=["Field", "Company", all_label, *[f"{a} & {b}" for a, b in PAIRS]])
    g = fm.groupby("Field", sort=False)
    field_stats = pd.DataFrame({"Companies matching": g[all_label].sum(),
                                "Match rate": g[all_label].mean()}).reset_index()
    field_stats = field_stats.sort_values(["Companies matching", "Field"], ascending=[False, True]).reset_index(drop=True)
    pair_stats = pd.DataFrame({"Field": list(g.groups)})
    for a, b in PAIRS:
        col = f"{a} & {b}"
        pair_stats[f"{col} match"] = pair_stats["Field"].map(g[col].sum())
        pair_stats[f"{col} rate"] = pair_stats["Field"].map(g[col].mean())
    pair_stats = pair_stats.sort_values("Field").reset_index(drop=True)

    # ---------------------------------------------------------- workbook
    wb = Workbook()
    wb.remove(wb.active)
    for m in models:
        write_table(wb.create_sheet(m), list(frames[m].columns), frames[m].values.tolist())
    _block_sheet(wb.create_sheet("Matched"), frames, matched_lines, models)
    _block_sheet(wb.create_sheet("Non-Matched"), frames, other_lines, models)

    combined_hdr = ["Source Model", "Match Status", "Review Flag"] + all_cols  # "Source" is a template column
    combined = [[m, status[m][i], flags[m][i]] + [frames[m].at[i, c] if c in frames[m].columns else "" for c in all_cols]
                for m in models for i in range(len(frames[m]))]
    write_table(wb.create_sheet("Combined Data"), combined_hdr, combined)
    write_table(wb.create_sheet("Field Match Data"), list(fm.columns), fm.values.tolist())

    counts = pd.DataFrame([{
        "Source": m, "Original rows": len(frames[m]),
        "Matched": status[m].count("Matched"), "Non-Matched": status[m].count("Non-Matched"),
    } for m in models])
    counts["Adds up"] = counts["Matched"] + counts["Non-Matched"] == counts["Original rows"]

    ws = wb.create_sheet("Pivot")
    ws["A1"] = "Matches by column — rows where " + _and(models) + " agree (" + (
        "ignoring capitals/extra spaces" if ignore_case_spaces else "exact values") + "; all-blank not counted)"
    ws["A1"].font = Font(bold=True, size=12)
    ws["E2"] = "Pairwise matches by field — rows where each pair of models agree (both-blank not counted)"
    ws["E2"].font = Font(italic=True, size=12)
    n_f = len(field_stats)
    # values are pre-filled so the sheet reads correctly even before Excel refreshes the pivots
    ws.cell(3, 2, "Values")
    ws.cell(3, 6, "Values")
    _fill(ws, 4, 1, ["Row Labels", "Companies matching", "Match rate"], field_stats.values.tolist(), {3})
    _fill(ws, 4, 5, ["Row Labels"] + list(pair_stats.columns[1:]), pair_stats.values.tolist(), {3, 5, 7})
    top_c = 4 + n_f + 4
    ws.cell(top_c - 1, 1, "Rows by source and match status (each source's Matched + Non-Matched = its original row count)").font = Font(bold=True, size=12)
    statuses = [s for s in ("Matched", "Non-Matched") if any(s in status[m] for m in models)]
    rows_c = [[m] + [status[m].count(s) for s in statuses] + [len(frames[m])] for m in models]
    rows_c.append(["Grand Total"] + [sum(r[j] for r in rows_c) for j in range(1, len(statuses) + 2)])
    ws.cell(top_c, 1, "Count of rows")
    ws.cell(top_c, 2, "Column Labels")
    _fill(ws, top_c + 1, 1, ["Row Labels"] + statuses + ["Grand Total"], rows_c, set())
    note = top_c + len(rows_c) + 3
    ws.cell(note, 1, f"{total} companies · {sum(len(frames[m]) for m in models)} source rows · "
                     f"{len(matched_lines)} matched lines on: {', '.join(match_cols)}")
    ws.cell(note + 1, 1, "Row-count check: " + "; ".join(
        f"{r['Source']} {r['Original rows']} = {r['Matched']} + {r['Non-Matched']} {'✓' if r['Adds up'] else '✗'}"
        for r in counts.to_dict("records")))
    for i, w in enumerate([24, 22, 16, 4, 22, 20, 18, 20, 18, 20, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    if pivots and len(fm) and len(combined):
        c_fm = Cache("Field Match Data", list(fm.columns), fm.values.tolist())
        c_cd = Cache("Combined Data", ["Source Model", "Match Status"], [r[:2] for r in combined])
        add_pivots(out_path, "Pivot", [c_fm, c_cd], [
            Pivot("MatchesByColumn", 0, 3, 1, 0, list(field_stats["Field"]),
                  [("Companies matching", 2, "sum", None), ("Match rate", 2, "average", 10)]),
            Pivot("PairwiseMatches", 0, 3, 5, 0, list(pair_stats["Field"]),
                  sum(([(f"{a} & {b} match", 3 + k, "sum", None), (f"{a} & {b} rate", 3 + k, "average", 10)]
                       for k, (a, b) in enumerate(PAIRS)), [])),
            Pivot("RowsBySource", 1, top_c, 1, 0, models, [("Count of rows", 0, "count", None)],
                  col_field=1, col_order=statuses, grand_totals=True),
        ])

    return UnifyResult(out_path, sum(all(v[m] for m in models) for v in by_key.values()), counts,
                       field_stats, pair_stats.rename(columns={"Field": "Row Labels"}), dup_keys)


def _and(names):
    return names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1]


def _fill(ws, top, left, header, rows, pct_cols):
    for j, h in enumerate(header):
        c = ws.cell(top, left + j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r):
            c = ws.cell(top + i, left + j, v)
            if (j + 1) in pct_cols:
                c.number_format = "0.00%"


def _block_sheet(ws, frames, lines, models):
    """Row-wise layout: one row per model's answer, grouped by company, models in the order
    Chat, Claude, Gemini, with a line under each company. The columns never change:
    Model + the template columns (+ extras) + Found In + Review Flag.
    Lines with the same company name are shown in one group, so differing answers sit together.
    A model with no row for that company gets a blank row marked 'Not found by this model'."""
    cols: list[str] = []
    for m in models:
        cols += [c for c in frames[m].columns if c not in cols]
    header = ["Model"] + cols + ["Found In", "Review Flag"]
    for j, h in enumerate(header, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.border = Border(bottom=THICK)
        ws.column_dimensions[get_column_letter(j)].width = WIDE.get(h, 12 if h == "Model" else 24)

    groups: dict[str, dict] = {}  # company -> {"name", "rows": {model: [(idx, src, flag)]}}
    for name, line, src, flag in lines:
        g = groups.setdefault(" ".join(str(name).split()).casefold(), {"name": name, "rows": {m: [] for m in models}})
        for m in models:
            if line[m] is not None:
                g["rows"][m].append((line[m], src, flag))

    order = sorted(models, key=str.casefold)  # Chat, Claude, Gemini
    grey = Font(italic=True, color="999999")
    name_col, found_col, flag_col = header.index("Company Name") + 1, len(header) - 1, len(header)
    r = 2
    for g in groups.values():
        for m in order:
            hits = g["rows"][m]
            if not hits:
                found = " + ".join(x for x in order if g["rows"][x])
                ws.cell(r, 1, m).font = grey
                ws.cell(r, name_col, g["name"]).font = grey
                ws.cell(r, found_col, found).font = grey
                ws.cell(r, flag_col, "Not found by this model").font = grey
                r += 1
                continue
            for i, src, flag in hits:
                row = frames[m].iloc[i]
                ws.cell(r, 1, m)
                for j, c in enumerate(cols, 2):
                    ws.cell(r, j, row.get(c, ""))
                ws.cell(r, found_col, src)
                ws.cell(r, flag_col, flag)
                r += 1
        for j in range(1, len(header) + 1):  # line under each company
            ws.cell(r - 1, j).border = Border(bottom=THICK)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{max(r - 1, 1)}"

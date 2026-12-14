"""Stage after Unify (and after Verification): merge the Matched sheet into one row per company.

Rules for each company (the Matched sheet has one row per model per company):
- Decision      → replaced by one column per model: "Chat Decision", "Claude Decision", "Gemini Decision"
- Service Lines → the longest answer
- Office Locations → offices listed by at least 2 models (all of them if only 2 models were unified),
                  alphabetical, separated by " | "
- Description, Funds Serviced, Employee count, Logo url, Confidence, Verification → left blank
- every other column → only a value every model agrees on (compared ignoring case and extra spaces);
                  if they differ, or a model has no value, the cell stays blank
Output workbook: one sheet per model (its Matched rows), "Merged", "Decision Combos".
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import MODELS, REMOVED_COLUMNS, TEMPLATE_COLUMNS
from .xlsx_style import WIDE, write_table

BLANK_COLUMNS = ["Description", "Funds Serviced", "Employee count", "Logo url", "Headquarters", "Confidence", "Verification"]
DECISION_STYLE = {  # value -> (font colour, fill)
    "true": ("2E7D32", "E2EFDA"), "false": ("C00000", "FCE4E4"), "unsure": ("9C5700", "FFF2CC"),
}


class MergeError(ValueError):
    pass


def read_matched(path: Path) -> pd.DataFrame:
    """The row-wise Matched sheet of a 'Unified Enriched data' workbook."""
    try:
        df = pd.read_excel(path, sheet_name="Matched", dtype=str).fillna("")
    except ValueError:
        raise MergeError(f"{path.name} has no 'Matched' sheet — pick a Unified Enriched data file.") from None
    if "Model" not in df.columns:
        raise MergeError(f"{path.name} uses the old side-by-side layout. Run ③ Unify again to rebuild it.")
    df = df[df["Model"].isin(MODELS) & (df.get("Review Flag", "") != "Not found by this model")]
    df = df.drop(columns=REMOVED_COLUMNS, errors="ignore")
    return df.reset_index(drop=True)


def verification_status(matched: pd.DataFrame) -> dict[str, dict]:
    """Per model: rows and how many have a Decision. Merge needs every model to be verified."""
    out = {}
    for m in [x for x in MODELS if x in set(matched["Model"])]:
        rows = matched[matched["Model"] == m]
        filled = (rows.get("Decision", pd.Series(dtype=str)).astype(str).str.strip() != "").sum()
        out[m] = {"rows": len(rows), "with_decision": int(filled)}
    return out


def _split(v: str) -> list[str]:
    return [p.strip() for p in str(v).split("|") if p.strip()]


def _offices(values: list[str], need: int) -> str:
    seen, spellings = Counter(), {}
    for v in values:
        for k, name in {x.casefold(): x for x in _split(v)}.items():  # count each office once per model
            seen[k] += 1
            spellings.setdefault(k, Counter())[name] += 1
    def best(k):  # most-used spelling, preferring a capitalised one ("London" over "london")
        return max(spellings[k].items(), key=lambda kv: (kv[1], kv[0] != kv[0].lower()))[0]
    keep = [best(k) for k, n in seen.items() if n >= need]
    return " | ".join(sorted(keep, key=str.casefold))


def _agreed(by_model: dict[str, str]) -> str:
    """The value if every model gives the same one (ignoring case / extra spaces), else blank."""
    vals = [str(v).strip() for v in by_model.values()]
    if not vals or any(not v for v in vals):
        return ""
    keys = {" ".join(v.split()).casefold() for v in vals}
    return vals[0] if len(keys) == 1 else ""


def from_model_files(frames: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Per-model files (e.g. the Verification Filled files, built from Matched rows) → the same
    'Model + columns' shape as the Matched sheet. Only companies that every file contains are kept."""
    parts = []
    for m, df in frames.items():
        d = df.fillna("").astype(str).drop(columns=REMOVED_COLUMNS, errors="ignore")
        d.insert(0, "Model", m)
        parts.append(d)
    if not parts:
        return pd.DataFrame(columns=["Model"] + TEMPLATE_COLUMNS)
    allrows = pd.concat(parts, ignore_index=True)
    key = allrows["Company Name"].map(lambda s: " ".join(str(s).split()).casefold())
    in_all = key.groupby(key).transform(lambda k: allrows.loc[k.index, "Model"].nunique()) == len(frames)
    return allrows[in_all & (key != "")].reset_index(drop=True)


def split_matched(matched: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Matched sheet → one frame per model (template columns), e.g. to run Verification on matched firms."""
    out = {}
    for m in [x for x in MODELS if x in set(matched["Model"])]:
        d = matched[matched["Model"] == m].drop(columns=["Model", "Found In", "Review Flag"], errors="ignore")
        out[m] = d.reset_index(drop=True)
    return out


def merge(matched: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Returns (merged rows, decision combinations, models)."""
    models = sorted({m for m in matched["Model"]}, key=str.casefold)  # Chat, Claude, Gemini
    need = 2 if len(models) >= 2 else 1
    dec_cols = [f"{m} Decision" for m in models]
    i = TEMPLATE_COLUMNS.index("Decision")
    columns = TEMPLATE_COLUMNS[:i] + dec_cols + TEMPLATE_COLUMNS[i + 1:]

    key = matched["Company Name"].map(lambda s: " ".join(str(s).split()).casefold())
    rows = []
    for _, g in matched.groupby(key, sort=False):
        first = {m: g[g["Model"] == m].iloc[0] for m in models if (g["Model"] == m).any()}
        rec = {}
        for c in TEMPLATE_COLUMNS:
            vals = {m: r.get(c, "") for m, r in first.items()}
            if c == "Decision" or c in BLANK_COLUMNS:
                continue
            if c == "Service Lines":
                rec[c] = max((str(v).strip() for v in vals.values()), key=len, default="")
            elif c == "Office Locations":
                rec[c] = _offices(list(vals.values()), min(need, len(vals)))
            else:
                rec[c] = _agreed(vals)
        for m in models:
            rec[f"{m} Decision"] = str(first[m].get("Decision", "")).strip() if m in first else ""
        for c in BLANK_COLUMNS:
            rec[c] = ""
        rows.append(rec)
    merged = pd.DataFrame(rows, columns=columns)

    combos = (merged.groupby(dec_cols, dropna=False).size().reset_index(name="Companies")
              .sort_values("Companies", ascending=False).reset_index(drop=True)) if len(merged) else \
        pd.DataFrame(columns=dec_cols + ["Companies"])
    combos["Share"] = combos["Companies"] / max(len(merged), 1)
    return merged, combos, models


def save(matched: pd.DataFrame, merged: pd.DataFrame, combos: pd.DataFrame, models: list[str], path: Path):
    wb = Workbook()
    wb.remove(wb.active)
    for m in models:  # each model's verified Matched rows, for reference
        part = matched[matched["Model"] == m].drop(columns=["Model"], errors="ignore")
        write_table(wb.create_sheet(m), list(part.columns), part.values.tolist())

    ws = wb.create_sheet("Merged")
    cols = list(merged.columns)
    for j, h in enumerate(cols, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.border = Border(bottom=Side(style="medium", color="2E7D32"))
        ws.column_dimensions[get_column_letter(j)].width = WIDE.get(h, 16 if h.endswith("Decision") else 24)
    dec_idx = {j for j, h in enumerate(cols, 1) if h.endswith(" Decision")}
    for r, row in enumerate(merged.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            if j in dec_idx:
                font, fill = DECISION_STYLE.get(str(v).strip().casefold(), ("000000", "FFFFFF"))
                c.font = Font(bold=True, color=font)
                c.fill = PatternFill("solid", fgColor=fill)
                c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(len(merged) + 1, 1)}"

    wc = wb.create_sheet("Decision Combos")
    write_table(wc, list(combos.columns), combos.values.tolist())
    share = list(combos.columns).index("Share") + 1
    for r in range(2, len(combos) + 2):
        wc.cell(r, share).number_format = "0.0%"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)

"""Stage 1: ask each model for a list of firms, then keep the firms all (or N) models named."""
from __future__ import annotations

import re
import unicodedata
from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from .config import MODELS, TEMPLATE_COLUMNS, context, read_prompt, render
from . import geo
from .xlsx_style import write_table

SOURCING_FIELDS = ["Company Name", "Legal Name", "Source", "Source URL", "Source Date"]

OUTPUT_INSTRUCTIONS = """
Output format (required): return ONLY a JSON array, one object per verified firm, no commentary:
[{"Company Name": "<trading name>", "Legal Name": "<legal name of the serving entity>",
  "Source": "<name of the public source that verifies it>", "Source URL": "<url>", "Source Date": "<YYYY-MM-DD>"}]"""


SOURCING_USER = "Start the research now and return the JSON array."


def sourcing_prompt(asset_class: str, provider_type: str, target: int) -> str:
    """System prompt for step 1 (the user message is just SOURCING_USER)."""
    return render(read_prompt("sourcing.md"), context(asset_class, provider_type, target)) + "\n" + OUTPUT_INSTRUCTIONS


def to_frame(items) -> pd.DataFrame:
    """Model JSON -> DataFrame in the standard column template."""
    if isinstance(items, dict):  # some models wrap the list
        items = next((v for v in items.values() if isinstance(v, list)), [])
    rows = []
    for it in items or []:
        if isinstance(it, str):
            it = {"Company Name": it}
        if not isinstance(it, dict):
            continue
        it = {k: v for k, v in it.items()}
        if not it.get("Company Name") and it.get("Trading Name"):
            it["Company Name"] = it["Trading Name"]
        rows.append({c: str(it.get(c) or "").strip() for c in TEMPLATE_COLUMNS})
    df = pd.DataFrame(rows, columns=TEMPLATE_COLUMNS)
    df = geo.fill(df[df["Company Name"] != ""])
    return df.drop_duplicates(subset=["Company Name"]).reset_index(drop=True)


# ---------------------------------------------------------------- matching

_SUFFIXES = {
    "ltd", "limited", "llp", "llc", "lp", "inc", "incorporated", "plc", "corp", "corporation",
    "co", "company", "gmbh", "ag", "sa", "sas", "sarl", "bv", "nv", "spa", "srl", "ab",
    "as", "oy", "pte", "pty", "kg", "se", "the", "pc", "pllc", "lllp",
}


def name_key(name: str) -> str:
    s = unicodedata.normalize("NFKD", str(name)).encode("ascii", "ignore").decode().lower()
    s = s.replace("&", " and ")
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return " ".join(w for w in s.split() if w not in _SUFFIXES)


def merge_lists(lists: dict[str, pd.DataFrame], min_models: int = 3) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Cluster firms across models by normalised trading OR legal name.

    Returns (unified list in the column template, all candidates with who found them).
    """
    entries = [(m, r) for m, df in lists.items() for r in df.to_dict("records")]
    parent = list(range(len(entries)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    seen: dict[str, int] = {}
    for i, (_, row) in enumerate(entries):
        for col in ("Company Name", "Legal Name"):
            k = name_key(row.get(col, ""))
            if not k:
                continue
            if k in seen:
                parent[find(i)] = find(seen[k])
            else:
                seen[k] = i

    clusters: dict[int, list[int]] = {}
    for i in range(len(entries)):
        clusters.setdefault(find(i), []).append(i)

    out = []
    for members in clusters.values():
        models = sorted({entries[i][0] for i in members}, key=MODELS.index)
        rows = [entries[i][1] for i in members]

        def most_common(col):
            vals = [r.get(col, "") for r in rows if r.get(col, "")]
            return Counter(vals).most_common(1)[0][0] if vals else ""

        rec = {c: "" for c in TEMPLATE_COLUMNS}
        rec["Company Name"] = most_common("Company Name")
        rec["Legal Name"] = most_common("Legal Name")
        first = min(members, key=lambda i: MODELS.index(entries[i][0]))  # source from first model in order
        for c in ("Source", "Source URL", "Source Date"):
            rec[c] = entries[first][1].get(c, "")
        rec["_Models"] = len(models)
        rec["_Found By"] = ", ".join(models)
        rec["_Name Variants"] = " | ".join(sorted({r["Company Name"] for r in rows}))
        out.append(rec)

    allc = pd.DataFrame(out)
    if allc.empty:
        return pd.DataFrame(columns=TEMPLATE_COLUMNS), allc
    allc = allc.sort_values(["_Models", "Company Name"], ascending=[False, True],
                            key=lambda s: s.str.casefold() if s.dtype == object else s).reset_index(drop=True)
    unified = (allc[allc["_Models"] >= min_models]
               .sort_values("Company Name", key=lambda s: s.str.casefold())[TEMPLATE_COLUMNS]
               .reset_index(drop=True))
    cand = allc[TEMPLATE_COLUMNS + ["_Models", "_Found By", "_Name Variants"]].rename(
        columns={"_Models": "Models", "_Found By": "Found By", "_Name Variants": "Name Variants"})
    return unified, cand


def save_list(df: pd.DataFrame, path: Path, sheet: str = "List"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet[:31]
    write_table(ws, list(df.columns), df.values.tolist())
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def save_unified(unified: pd.DataFrame, allc: pd.DataFrame, path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Unified List"
    write_table(ws, list(unified.columns), unified.values.tolist())
    ws2 = wb.create_sheet("All Candidates")
    write_table(ws2, list(allc.columns), allc.values.tolist())
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)

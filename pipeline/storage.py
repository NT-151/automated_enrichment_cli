"""Folder / file-name conventions, mirroring the SharePoint library:

    <output dir>/<Asset Class>/<Service Provider Type>/
        1. Chat Banking Sourcing.xlsx
        1. Claude Banking Sourcing.xlsx
        1. Gemini Banking Sourcing.xlsx
        1. Unified Banking List.xlsx
        2. Chat Banking Location Filled.xlsx   (x3)
        3. Chat Banking Status Filled.xlsx     (x3)
        4. Unified Banking Enriched Data.xlsx

Everything is inferred from the file names, so files you edit or drop in by
hand (e.g. synced down from SharePoint) are picked up automatically.
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from .config import REMOVED_COLUMNS

from .config import MODELS

_PREFIX = re.compile(r"^\s*(\d+)\s*\.")


def stage_of(path: Path) -> int:
    m = _PREFIX.match(path.name)
    return int(m.group(1)) if m else 0


def model_of(path: Path) -> str | None:
    n = path.stem.lower()
    if "unified" in n:
        return "Unified"
    if re.search(r"\bchat|gpt|openai", n):
        return "Chat"
    if "claude" in n:
        return "Claude"
    if "gemin" in n:  # also catches typos like 'Geminin'
        return "Gemini"
    return None


def xlsx_files(folder: Path) -> list[Path]:
    if not folder.exists():
        return []
    return sorted((p for p in folder.glob("*.xlsx") if not p.name.startswith(("~$", "."))),
                  key=lambda p: (stage_of(p), p.name.lower()))


def next_stage(folder: Path) -> int:
    return max((stage_of(p) for p in xlsx_files(folder)), default=0) + 1


def latest_for(folder: Path, model: str) -> Path | None:
    """Most recent file for a model; if none past stage 1, the unified list."""
    files = [p for p in xlsx_files(folder) if model_of(p) == model and stage_of(p) >= 2]
    if files:
        return files[-1]
    unified = [p for p in xlsx_files(folder) if model_of(p) == "Unified" and "enriched" not in p.name.lower()]
    return unified[-1] if unified else None


def read_sheet(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=0, dtype=str).fillna("")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, [c for c in df.columns if not c.startswith("Unnamed:") and c not in REMOVED_COLUMNS]]
    return df[(df != "").any(axis=1)].reset_index(drop=True)


def segments(base: Path) -> list[str]:
    if not base.exists():
        return []
    return sorted(p.name for p in base.iterdir() if p.is_dir() and not p.name.startswith("."))


def sourcing_name(n: int, model: str, short: str) -> str:
    return f"{n}. {model} {short} Sourcing.xlsx"


def unified_list_name(n: int, short: str) -> str:
    return f"{n}. Unified {short} List.xlsx"


def enriched_name(n: int, model: str, short: str, label: str) -> str:
    return f"{n}. {model} {short} {label} Filled.xlsx"


def unified_enriched_name(n: int, short: str = "") -> str:
    return f"{n}. Unified Enriched data.xlsx"


__all__ = ["MODELS"]

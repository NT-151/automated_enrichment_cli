"""Region and Sub-region are looked up from Country using prompts/geographic_hierarchy.md
(Region > Sub-region > Country tree). The models only research Country; the lookup does the rest,
so every file uses exactly the values in that list."""
from __future__ import annotations

import re
import unicodedata
from functools import lru_cache
from pathlib import Path

import pandas as pd

from .iso_codes import ISO2

HIERARCHY_FILE = Path(__file__).resolve().parent.parent / "prompts" / "geographic_hierarchy.md"

# common spellings the models use -> the name in the list
ALIASES = {
    "usa": "United States", "us": "United States", "u.s.": "United States", "u.s.a.": "United States",
    "united states of america": "United States", "america": "United States",
    "uk": "United Kingdom", "u.k.": "United Kingdom", "great britain": "United Kingdom", "britain": "United Kingdom",
    "england": "United Kingdom", "scotland": "United Kingdom", "wales": "United Kingdom",
    "northern ireland": "United Kingdom", "england and wales": "United Kingdom",
    "uae": "United Arab Emirates", "u.a.e.": "United Arab Emirates", "dubai": "United Arab Emirates",
    "abu dhabi": "United Arab Emirates",
    "korea": "South Korea", "republic of korea": "South Korea", "korea, republic of": "South Korea",
    "czechia": "Czech Republic", "eswatini": "Swaziland", "ivory coast": "Côte d’Ivoire",
    "cote d'ivoire": "Côte d’Ivoire", "turkiye": "Turkey", "türkiye": "Turkey",
    "hong kong sar": "Hong Kong", "hong kong, china": "Hong Kong", "macao": "Macau",
    "people's republic of china": "China", "prc": "China", "mainland china": "China",
    "brunei": "Brunei Darussalam", "lao pdr": "Laos", "viet nam": "Vietnam", "burma": "Myanmar",
    "russian federation": "Russia", "the netherlands": "Netherlands", "holland": "Netherlands",
    "liechtenstein": "Liechenstein", "bosnia and herzegovina": "Bosnia & Herzegovina",
    "macedonia": "North Macedonia", "bvi": "British Virgin Islands", "cayman": "Cayman Islands",
    "the bahamas": "Bahamas", "republic of ireland": "Ireland", "éire": "Ireland",
    "kingdom of saudi arabia": "Saudi Arabia", "ksa": "Saudi Arabia",
}


def _key(s: str) -> str:
    s = unicodedata.normalize("NFKC", str(s)).replace("’", "'").strip().casefold()
    return re.sub(r"\s+", " ", s)


@lru_cache(maxsize=4)
def _load(mtime: float) -> dict[str, tuple[str, str, str]]:
    """{normalised country: (Country as listed, Region, Sub-region)}"""
    table, region, sub = {}, "", ""
    for line in HIERARCHY_FILE.read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.startswith(("#", "```")):
            continue
        name = re.sub(r"^[\s│├└─]+", "", line).strip()
        depth = (len(line) - len(line.lstrip(" │├└─"))) // 4
        if depth == 0:
            region = name
        elif depth == 1:
            sub = name
        else:
            table[_key(name)] = (name, region, sub)
    return table


def table() -> dict[str, tuple[str, str, str]]:
    return _load(HIERARCHY_FILE.stat().st_mtime) if HIERARCHY_FILE.exists() else {}


def lookup(country: str) -> tuple[str, str, str] | None:
    t, k = table(), _key(country)
    if not k:
        return None
    if k in t:
        return t[k]
    alias = ALIASES.get(k) or ALIASES.get(k.removeprefix("the "))
    if not alias:  # a two-letter code such as 'GB' or 'G.B.'
        alias = ISO2.get(re.sub(r"[^a-z]", "", k).upper()) if len(re.sub(r"[^a-z]", "", k)) == 2 else None
    return t.get(_key(alias)) if alias else None


def countries() -> list[str]:
    return sorted(v[0] for v in table().values())


def fill(df: pd.DataFrame) -> pd.DataFrame:
    """Country spelled as in the list; Region and Sub-region from the list.
    A country that isn't in the list is kept as written, with Region / Sub-region left blank."""
    if "Country" not in df.columns or df.empty or not table():
        return df
    df = df.copy()
    for c in ("Region", "Sub-region"):
        if c not in df.columns:
            df[c] = ""
    for i, v in df["Country"].items():
        hit = lookup(v)
        if hit:
            df.at[i, "Country"], df.at[i, "Region"], df.at[i, "Sub-region"] = hit
        else:
            df.at[i, "Region"] = df.at[i, "Sub-region"] = ""
    return df


def unknown(df: pd.DataFrame) -> list[str]:
    """Countries in a sheet that aren't in the list (to add them, edit the list in ✏️ Prompts)."""
    if "Country" not in df.columns:
        return []
    return sorted({str(v).strip() for v in df["Country"] if str(v).strip() and not lookup(v)})

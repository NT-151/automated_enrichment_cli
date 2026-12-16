"""Stage 2+: each model researches the requested columns for every company in its file.

Cost controls:
- the step's instructions are a fixed system prompt (cached by every provider); only the rows vary;
- only identifying columns are sent with each row, as compact JSON;
- rows whose target columns are already filled are skipped (optional, on by default);
- web searches per request can be capped (API edition: by the cost profile);
- one request per model runs first so the cache is warm before the rest fan out;
- every finished request is stored on disk, so nothing is ever paid for twice;
"""
from __future__ import annotations

import re

import hashlib
import json
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import pandas as pd
from openpyxl import Workbook

from . import llm, usage
from .config import HEADER_LIBRARY, REMOVED_COLUMNS, TEMPLATE_COLUMNS, context, read_prompt, render
from . import geo
from .xlsx_style import write_table

ID_COLUMNS = ["Company Name", "Legal Name", "Website", "Country", "Headquarters"]
# Every researched value must come with the URL of the web page that shows it (saved as "<column> Source URL",
# after the template columns). A value returned without one is discarded, so nothing comes from training data.
SOURCE_EXEMPT = {"Confidence", "Source", "Source URL", "Source Date", "Region", "Sub-region"}
SEARCH_CHECK = "Search Check"  # set when a request ran fewer web searches than it had firms


def source_col(column: str) -> str:
    return f"{column} Source URL"


def needs_source(columns) -> list[str]:
    return [c for c in columns if c not in SOURCE_EXEMPT]


def conform(df: pd.DataFrame) -> pd.DataFrame:
    """Template columns first (added if missing), any extra columns kept after them."""
    df = df.drop(columns=REMOVED_COLUMNS, errors="ignore")
    for c in TEMPLATE_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    return geo.fill(df[TEMPLATE_COLUMNS + [c for c in df.columns if c not in TEMPLATE_COLUMNS]])


def column_definitions(columns: dict[str, str], ctx: dict) -> str:
    return "\n".join(f"{c}: {render(d, ctx) if d else 'Research this field.'}" for c, d in columns.items())


def build_system(template_file: str, asset_class: str, provider_type: str, columns: dict[str, str],
                 require_sources: bool = True) -> str:
    """Everything that is the same for every batch of a step (so it can be cached)."""
    ctx = context(asset_class, provider_type)
    ctx["column_definitions"] = column_definitions(columns, ctx)
    tmpl = read_prompt(template_file)
    body = render(tmpl, ctx)
    formats = "" if "{column_definitions}" in tmpl else f"\nFormats (follow exactly):\n{ctx['column_definitions']}\n"
    sourced = needs_source(columns) if require_sources else []
    keys = [k for c in columns for k in ([c, source_col(c)] if c in sourced else [c])]
    example = "{" + ", ".join(['"id":0'] + [f'"{k}":"..."' for k in keys]) + "}"
    evidence = (f"""
Sources (required): research every row on the web during this request; do not answer from memory.
For each of {", ".join(sourced)} also return "<column> Source URL": the URL of the web page that shows
that value. A value without a source URL is thrown away, so if you cannot find it on the web, leave
both the value and its Source URL as "".""" if sourced else "")
    return f"""{body}
{formats}
The user message contains the rows as JSON. Use the existing values only to identify each company.
{evidence}
Output format (required): return ONLY a compact JSON array (no indentation, no commentary) with one
object per row, keyed by its id, containing only these keys: {", ".join(keys)}.
Use "" where you cannot verify a value.
[{example}, ...]"""


def rows_message(rows: list[dict]) -> str:
    return "Rows:\n" + json.dumps(rows, ensure_ascii=False, separators=(",", ":"))


@dataclass
class Task:
    label: str
    cfg: dict
    system: str
    user: str
    ids: list[int]
    cache: Path
    web: bool
    max_searches: int | None


def cache_path(cache_dir: Path, label: str, cfg: dict, system: str, user: str, web: bool, max_searches) -> Path:
    key = json.dumps([label, cfg, system, user, web, max_searches], sort_keys=True, ensure_ascii=False)
    return cache_dir / f"{label}-{hashlib.sha256(key.encode()).hexdigest()[:24]}.json"


def plan_tasks(jobs: dict[str, dict], columns: dict[str, str], template_file: str, asset_class: str,
               provider_type: str, cache_dir: Path, batch_size: int, searches_per_row: int,
               only_blank: bool = True, web: bool = True) -> list[Task]:
    """jobs: label -> {"df": DataFrame, "cfg": provider settings from the cost profile}."""
    system = build_system(template_file, asset_class, provider_type, columns, require_sources=web)
    tasks = []
    for label, job in jobs.items():
        df = job["df"]
        todo = df
        if only_blank:
            todo = df[(df[list(columns)].astype(str).apply(lambda s: s.str.strip()) == "").any(axis=1)]
        for start in range(0, len(todo), batch_size):
            rows = []
            for i, row in todo.iloc[start:start + batch_size].iterrows():
                item = {"id": int(i)}
                item.update({c: row[c] for c in ID_COLUMNS if c in row and row[c] and c not in columns})
                rows.append(item)
            user = rows_message(rows)
            ms = max(2, searches_per_row * len(rows)) if web and searches_per_row else None  # None = no limit
            tasks.append(Task(label, job["cfg"], system, user, [r["id"] for r in rows],
                              cache_path(cache_dir, label, job["cfg"], system, user, web, ms), web, ms))
    return tasks


def run_tasks(tasks: list[Task], usage_log: Path, step: str, workers_per_model: int = 3,
              progress: Callable[[str, int, int], None] | None = None):
    results: dict[str, dict[int, dict]] = {}
    errors: list[str] = []
    totals: dict[str, int] = {}
    done: dict[str, int] = {}
    for t in tasks:
        results.setdefault(t.label, {})
        totals[t.label] = totals.get(t.label, 0) + 1
        done.setdefault(t.label, 0)

    def collect(t: Task, data):
        searches = None
        if isinstance(data, dict) and "answer" in data:  # cache entry: {"answer": ..., "searches": n}
            data, searches = data["answer"], data.get("searches")
        check = None
        if t.web and searches is not None:
            check = (f"Low search: {searches} web search(es) for {len(t.ids)} firm(s) in this request — check the values"
                     if searches < len(t.ids) else "")
        if isinstance(data, dict):
            data = next((v for v in data.values() if isinstance(v, list)), [data])
        for obj in data or []:
            try:
                rid = int(obj.get("id"))
            except (TypeError, ValueError, AttributeError):
                continue
            if rid in t.ids and isinstance(obj, dict):
                if check is not None:
                    obj["_search_check"] = check
                results[t.label][rid] = obj

    def tick(t):
        done[t.label] += 1
        if progress:
            progress(t.label, done[t.label], totals[t.label])

    live = []
    for t in tasks:  # anything already paid for comes from disk
        if t.cache.exists():
            collect(t, json.loads(t.cache.read_text()))
            tick(t)
        else:
            live.append(t)

    def work(t: Task):
        data, u = llm.ask_json(t.label, t.cfg, t.system, t.user, t.web, t.max_searches,
                               cache_key=t.cache.stem.split("-")[0] + "-" + hashlib.sha256(t.system.encode()).hexdigest()[:16])
        usage.log(usage_log, t.label, step, u)
        t.cache.parent.mkdir(parents=True, exist_ok=True)
        entry = {"answer": data, "searches": u.get("searches")}
        t.cache.write_text(json.dumps(entry, ensure_ascii=False))
        return entry

    # warm-up: one request per model first, so the shared instructions are cached
    # before the parallel requests start (parallel first requests would all miss the cache)
    first = {}
    for t in live:
        first.setdefault(t.label, t)
    rest = [t for t in live if t not in first.values()]
    n_models = max(1, len({t.label for t in live}))
    for wave in (list(first.values()), sorted(rest, key=lambda t: t.ids[0])):
        if not wave:
            continue
        with ThreadPoolExecutor(max_workers=max(1, workers_per_model) * n_models) as pool:
            futs = {pool.submit(work, t): t for t in wave}
            for fut in as_completed(futs):
                t = futs[fut]
                try:
                    collect(t, fut.result())
                except Exception as e:  # noqa: BLE001
                    errors.append(f"{t.label}, sheet rows {t.ids[0] + 2}-{t.ids[-1] + 2}: {e}")
                    usage.log_failure(usage_log, t.label, step, e)
                tick(t)
    return results, errors


def _country_name(text: str) -> str | None:
    hit = geo.lookup(text)
    return hit[0] if hit else None


def tidy_offices(value: str) -> tuple[str, int]:
    """Office Locations as 'City, Country | City, Country', sorted by city, country in the hierarchy list's
    spelling (codes and aliases such as 'US' or 'UK' become full names). Returns (value, offices with no country)."""
    out, missing = [], 0
    for part in (p.strip() for p in str(value).split("|")):
        if not part:
            continue
        if "," in part:
            city, country = (x.strip() for x in part.rsplit(",", 1))
            part = f"{city}, {_country_name(country) or country}" if city and country else part
            missing += not (city and country)
        else:
            missing += 1
        out.append(part)
    out = list({" ".join(x.split()).casefold(): x for x in reversed(out)}.values())  # one per office, first spelling wins
    return " | ".join(sorted(out, key=str.casefold)), missing


def apply_results(df: pd.DataFrame, found: dict[int, dict], columns: dict[str, str],
                  require_sources: bool = True, stats: dict | None = None) -> pd.DataFrame:
    """Write researched values into the requested columns only; an empty answer keeps the old value.
    With require_sources, a value is kept only if the model gave a web URL for it ("<column> Source URL")."""
    df = df.copy()
    sourced = set(needs_source(columns)) if require_sources else set()
    dropped = no_country = 0
    for c in columns:
        if c not in df.columns:
            df[c] = ""
        if c in sourced and source_col(c) not in df.columns:
            df[source_col(c)] = ""
        for i, obj in found.items():
            v = str(obj.get(c, "") or "").strip()
            if v and c in sourced:
                url = str(obj.get(source_col(c), "") or "").strip()
                if not url.lower().startswith(("http://", "https://")):
                    dropped += 1
                    continue
                if i in df.index:
                    df.at[i, source_col(c)] = url
            if "|" in v and "://" not in v:
                v = re.sub(r"\s*\|\s*", " | ", v)  # same "a | b" spacing from every model
            if v and c == "Office Locations":
                v, miss = tidy_offices(v)
                no_country += bool(miss)
            if v and i in df.index:
                df.at[i, c] = v
    flagged = {i: o["_search_check"] for i, o in found.items() if "_search_check" in o and i in df.index}
    if flagged:  # one check column per step, so a later step never clears an earlier step's flag
        check_col = f"{SEARCH_CHECK} ({', '.join(columns)})"
        if check_col not in df.columns:
            df[check_col] = ""
        for i, note in flagged.items():
            df.at[i, check_col] = note
    if stats is not None:
        stats["unsourced_dropped"] = stats.get("unsourced_dropped", 0) + dropped
        stats["offices_no_country"] = stats.get("offices_no_country", 0) + no_country
        stats["low_search_rows"] = stats.get("low_search_rows", 0) + sum(bool(n) for n in flagged.values())
    return df


def column_defs(columns: list[str], custom: dict[str, str] | None = None) -> dict[str, str]:
    d = {c: HEADER_LIBRARY.get(c, "") for c in columns}
    d.update(custom or {})
    return d


def save_frame(df: pd.DataFrame, path: Path, sheet: str):
    df = geo.fill(df)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet[:31]
    write_table(ws, list(df.columns), df.values.tolist())
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)

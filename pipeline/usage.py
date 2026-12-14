"""Token / search usage log (one JSON line per model call) and cost estimates."""
from __future__ import annotations

import json
import threading
from datetime import datetime
from pathlib import Path

import pandas as pd


_lock = threading.Lock()


def estimate_cost(label: str, usage: dict, batch: bool = False) -> float | None:
    """Subscription mode bills nothing per token. Claude Code reports what the call would have cost
    on the API, which is a useful yardstick; the other tools don't report one."""
    return usage.get("api_equivalent_usd")


def log(path: Path, label: str, step: str, usage: dict, batch: bool = False):
    rec = {"time": datetime.now().isoformat(timespec="seconds"), "provider": label, "step": step,
           **usage, "est_cost_usd": estimate_cost(label, usage, batch)}
    path.parent.mkdir(parents=True, exist_ok=True)
    with _lock, path.open("a") as f:
        f.write(json.dumps(rec) + "\n")


def load(path: Path) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame()
    return pd.DataFrame([json.loads(line) for line in path.read_text().splitlines() if line.strip()])


def summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    g = df.groupby(["step", "provider", "model"], sort=False)
    out = g.agg(calls=("model", "size"), input=("input", "sum"), cached=("cached", "sum"),
                cache_write=("cache_write", "sum"), output=("output", "sum"), searches=("searches", "sum"),
                api_equivalent_usd=("est_cost_usd", lambda s: None if s.isna().all() else round(s.sum(), 4)))
    out["cache_hit_%"] = (100 * out["cached"] / (out["input"] + out["cached"] + out["cache_write"]).clip(lower=1)).round(0)
    return out.reset_index()

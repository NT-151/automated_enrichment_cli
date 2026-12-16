"""Token / search usage log (one JSON line per model call) and cost estimates."""
from __future__ import annotations

import json
import threading
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd


_lock = threading.Lock()


def estimate_cost(label: str, usage: dict, batch: bool = False) -> float | None:
    """Subscription mode bills nothing per token. Claude Code reports what the call would have cost
    on the API, which is a useful yardstick; the other tools don't report one."""
    return usage.get("api_equivalent_usd")


SEARCH_LOG = "search_log.jsonl"  # next to usage.jsonl: one line per web search / page open / failed request


def log(path: Path, label: str, step: str, usage: dict, batch: bool = False):
    usage = dict(usage)
    events = usage.pop("events", None) or []
    now = datetime.now().isoformat(timespec="seconds")
    call = uuid.uuid4().hex[:8]
    rec = {"time": now, "provider": label, "step": step, "call": call,
           **usage, "est_cost_usd": estimate_cost(label, usage, batch)}
    path.parent.mkdir(parents=True, exist_ok=True)
    with _lock:
        with path.open("a") as f:
            f.write(json.dumps(rec) + "\n")
        if events:
            with (path.parent / SEARCH_LOG).open("a") as f:
                for e in events:
                    f.write(json.dumps({"time": now, "provider": label, "step": step, "call": call, **e}) + "\n")


def log_failure(path: Path, label: str, step: str, error):
    """A request that failed as a whole (e.g. plan limit reached): one line in the search log."""
    path.parent.mkdir(parents=True, exist_ok=True)
    rec = {"time": datetime.now().isoformat(timespec="seconds"), "provider": label, "step": step,
           "call": uuid.uuid4().hex[:8], "tool": "", "action": "request failed", "target": "", "ok": False,
           "detail": str(error)[:300]}
    with _lock, (path.parent / SEARCH_LOG).open("a") as f:
        f.write(json.dumps(rec) + "\n")


def load_searches(path: Path) -> pd.DataFrame:
    """The search log for the segment whose usage log is `path`."""
    return load(path.parent / SEARCH_LOG)


def search_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Per step and provider: how many searches / page opens / requests worked or failed."""
    if df.empty:
        return df
    d = df.assign(result=df["ok"].map({True: "ok", False: "failed"}))
    out = d.pivot_table(index=["step", "provider"], columns=["action", "result"], values="time",
                        aggfunc="count", fill_value=0)
    out.columns = ["requests failed" if a == "request failed" else f"{a} {r}" for a, r in out.columns]
    return out.reset_index()


def run_line(events: list[dict]) -> str:
    """'12 searches (1 failed) · 30 pages opened (4 failed)' for one call's events."""
    parts = []
    for action, label in (("search", "searches"), ("open page", "pages opened")):
        ev = [e for e in events if e.get("action") == action]
        if ev:
            bad = sum(not e.get("ok") for e in ev)
            parts.append(f"{len(ev)} {label}" + (f" ({bad} failed)" if bad else ""))
    other = [e for e in events if e.get("action") not in ("search", "open page")]
    if other:
        parts.append(f"{len(other)} other tool calls ({sum(not e.get('ok') for e in other)} failed)")
    return " · ".join(parts) or "no web activity reported"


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

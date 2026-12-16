"""Model calls through the providers' official command-line tools, signed in with your
subscriptions instead of API keys:

    Claude  -> Claude Code   (`claude -p`)      Claude Pro / Max plan
    Chat    -> Codex CLI     (`codex exec`)     ChatGPT Plus / Pro plan
    Gemini  -> Antigravity   (`agy -p`)         Google account (Free / AI Pro / Ultra)

Same interface as the API version (ask / ask_json / Reply), so the rest of the app is unchanged.
API-key variables are removed from each tool's environment so it can never fall back to
per-token API billing. Each tool runs in an empty scratch folder with only web tools enabled.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from dataclasses import dataclass, field
from pathlib import Path

from .config import MODELS

WORKDIR = Path(__file__).resolve().parent.parent / ".cli_workdir"  # empty folder the tools run in
TIMEOUT = 20 * 60  # seconds per call

# never let a CLI pick up an API key from the environment (that would bill per token)
API_KEY_VARS = ["ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN", "CLAUDE_API_KEY", "OPENAI_API_KEY", "CHATGPT_API_KEY",
                "CHAT_API_KEY", "GEMINI_API_KEY", "GOOGLE_API_KEY", "GOOGLE_GENAI_USE_VERTEXAI"]

TOOLS = {"Claude": "claude", "Chat": "codex", "Gemini": "agy"}


class LLMError(RuntimeError):
    pass


@dataclass
class Reply:
    text: str
    usage: dict = field(default_factory=dict)  # model, input, cached, cache_write, output, searches


def _usage(model, input=0, cached=0, cache_write=0, output=0, searches=0):
    return {"model": model or "default", "input": int(input or 0), "cached": int(cached or 0),
            "cache_write": int(cache_write or 0), "output": int(output or 0), "searches": int(searches or 0)}


def merge_usage(a: dict, b: dict) -> dict:
    if not a:
        return dict(b)
    out = dict(a)
    for k in ("input", "cached", "cache_write", "output", "searches"):
        out[k] = a.get(k, 0) + b.get(k, 0)
    out["events"] = (a.get("events") or []) + (b.get("events") or [])
    return out


def _event(tool: str, action: str, target, ok: bool, detail="") -> dict:
    """One web action for the search log (usage.log writes these to .cache/search_log.jsonl)."""
    return {"tool": tool, "action": action, "target": str(target or "")[:500], "ok": bool(ok), "detail": str(detail or "")[:300]}


def _find(obj, keys=("url", "query", "Url", "Query", "search_query", "uri")) -> str:
    """First url/query value anywhere in a (nested) tool-call payload."""
    if isinstance(obj, dict):
        for k in keys:
            if isinstance(obj.get(k), str) and obj[k]:
                return obj[k]
        for v in obj.values():
            hit = _find(v, keys)
            if hit:
                return hit
    elif isinstance(obj, list):
        for v in obj:
            hit = _find(v, keys)
            if hit:
                return hit
    return ""


def _env() -> dict:
    env = {k: v for k, v in os.environ.items() if k not in API_KEY_VARS}
    env["NO_COLOR"] = "1"
    return env


def _run(cmd: list[str], stdin: str) -> subprocess.CompletedProcess:
    WORKDIR.mkdir(exist_ok=True)
    try:
        return subprocess.run(cmd, input=stdin, capture_output=True, text=True, cwd=WORKDIR,
                              env=_env(), timeout=TIMEOUT)
    except FileNotFoundError:
        raise LLMError(f"'{cmd[0]}' is not installed — see ⚙ Settings") from None
    except subprocess.TimeoutExpired:
        raise LLMError(f"{cmd[0]} took longer than {TIMEOUT // 60} minutes") from None


def _search_note(max_searches):
    """No search limit is sent to the CLIs (the user removed it); kept so the interface matches the API edition."""
    return ""


# ---------------------------------------------------------------- Claude Code

def _ask_claude(cfg, system, user, web, max_searches) -> Reply:
    cmd = ["claude", "-p", "--output-format", "stream-json", "--verbose", "--no-session-persistence",
           "--strict-mcp-config", "--setting-sources", "",  # no hooks, plugins or MCP servers
           "--system-prompt", system + _search_note(max_searches)]
    tools = "WebSearch,WebFetch" if web else ""
    cmd += ["--tools", tools]
    if tools:
        cmd += ["--allowedTools", tools]
    if cfg.get("model"):
        cmd += ["--model", cfg["model"]]
    if cfg.get("effort"):
        cmd += ["--effort", cfg["effort"]]
    p = _run(cmd, user)
    data, calls, events = None, {}, []
    for line in p.stdout.splitlines():
        try:
            ev = json.loads(line)
        except json.JSONDecodeError:
            continue
        t = ev.get("type")
        if t == "result":
            data = ev
        elif t in ("assistant", "user"):
            for block in (ev.get("message") or {}).get("content") or []:
                if not isinstance(block, dict):
                    continue
                if block.get("type") == "tool_use":
                    calls[block.get("id")] = (block.get("name", ""), block.get("input") or {})
                elif block.get("type") == "tool_result":
                    name, inp = calls.get(block.get("tool_use_id"), ("?", {}))
                    r = ev.get("tool_use_result") if isinstance(ev.get("tool_use_result"), dict) else {}
                    err = bool(block.get("is_error"))
                    if name == "WebFetch":
                        code = r.get("code")
                        ok = not err and isinstance(code, int) and code < 400
                        detail = f"HTTP {code} {r.get('codeText', '')}".strip() if code else str(block.get("content", ""))[:200]
                        events.append(_event("Claude Code", "open page", inp.get("url") or r.get("url"), ok, detail))
                    elif name == "WebSearch":
                        n = sum(len(x.get("content") or []) for x in r.get("results") or [] if isinstance(x, dict))
                        events.append(_event("Claude Code", "search", inp.get("query") or r.get("query"),
                                             not err and n > 0, f"{n} results" if not err else str(block.get("content", ""))[:200]))
                    else:
                        events.append(_event("Claude Code", name or "tool", _find(inp), not err, "" if not err else str(block.get("content", ""))[:200]))
    if data is None:
        raise LLMError(f"Claude Code: {(p.stderr or p.stdout).strip()[-500:]}")
    if data.get("is_error") or data.get("subtype") != "success":
        raise LLMError(f"Claude Code: {data.get('result') or data.get('api_error_status') or data.get('subtype')}")
    mu = data.get("modelUsage") or {}
    model = next(iter(mu), cfg.get("model"))
    u = _usage(model,
               sum(v.get("inputTokens", 0) for v in mu.values()),
               sum(v.get("cacheReadInputTokens", 0) for v in mu.values()),
               sum(v.get("cacheCreationInputTokens", 0) for v in mu.values()),
               sum(v.get("outputTokens", 0) for v in mu.values()),
               sum(v.get("webSearchRequests", 0) for v in mu.values()))
    u["api_equivalent_usd"] = data.get("total_cost_usd")  # what this would have cost on the API; not billed
    u["events"] = events
    return Reply(data.get("result", ""), u)


# ---------------------------------------------------------------- Codex (ChatGPT)

def _ask_codex(cfg, system, user, web, max_searches) -> Reply:
    WORKDIR.mkdir(exist_ok=True)
    fd, out_file = tempfile.mkstemp(suffix=".txt", dir=WORKDIR)
    os.close(fd)
    cmd = ["codex"]
    if web:
        cmd.append("--search")
    # --ignore-user-config: the user's own ~/.codex/config.toml (MCP servers such as browsers, default model)
    # must not leak into research runs; sign-in still comes from CODEX_HOME
    cmd += ["exec", "--skip-git-repo-check", "--ignore-user-config", "--ephemeral", "--sandbox", "read-only",
            "--json", "-o", out_file]
    if cfg.get("model"):
        cmd += ["-m", cfg["model"]]
    if cfg.get("reasoning"):
        cmd += ["-c", f"model_reasoning_effort={cfg['reasoning']}"]
    cmd.append("-")  # prompt from stdin
    try:
        p = _run(cmd, f"{system}{_search_note(max_searches)}\n\n---\n\n{user}")
        text = Path(out_file).read_text() if Path(out_file).exists() else ""
    finally:
        Path(out_file).unlink(missing_ok=True)
    usage, searches, error, events = {}, 0, None, []
    for line in p.stdout.splitlines():
        try:
            ev = json.loads(line)
        except json.JSONDecodeError:
            continue
        t = ev.get("type", "")
        item = ev.get("item") or {}
        if t == "turn.completed":
            usage = ev.get("usage") or {}
        elif t == "item.completed" and "search" in item.get("type", ""):
            searches += 1
            act = item.get("action") or {}
            kind = {"search": "search", "open_page": "open page", "find_in_page": "find in page"}.get(act.get("type"), act.get("type") or "search")
            n = len(item.get("results") or [])
            events.append(_event("Codex", kind, act.get("query") or act.get("url") or item.get("query"), n > 0,
                                 f"{n} results" if kind == "search" else ("opened" if n else "nothing returned")))
        elif t == "item.completed" and item.get("type") in ("mcp_tool_call", "command_execution"):
            ok = item.get("status") == "completed"
            what = item.get("command") or f"{item.get('server')}.{item.get('tool')}"
            err = (item.get("error") or {}).get("message") or item.get("aggregated_output") or item.get("status")
            events.append(_event("Codex", "other tool", what, ok, "" if ok else err))
        elif t in ("error", "turn.failed"):
            error = (ev.get("error") or {}).get("message") or ev.get("message") or line
    if not text.strip():
        raise LLMError(f"Codex: {error or (p.stderr or 'no answer').strip()[:500]}")
    cached = usage.get("cached_input_tokens", 0)
    u = _usage(cfg.get("model"), usage.get("input_tokens", 0) - cached, cached, 0,
               usage.get("output_tokens", 0) + usage.get("reasoning_output_tokens", 0), searches)
    u["events"] = events
    return Reply(text, u)


# ---------------------------------------------------------------- Antigravity CLI (Gemini)

# Per-run permissions (not saved): reading web pages allowed, shell commands and file writes denied.
# In headless mode anything not allowed is skipped, never prompted.
AGY_SETTINGS = {"permissions": {"allow": ["read_url(*)"], "deny": ["command(*)", "write_file(*)"]}}
AGY_SETTINGS_NO_WEB = {"permissions": {"deny": ["command(*)", "write_file(*)", "read_url(*)",
                                                "execute_url(*)", "download_url(*)"]}}


def _ask_antigravity(cfg, system, user, web, max_searches) -> Reply:
    extra = _search_note(max_searches) if web else "\n\nDo not use any tools."
    prompt = f"{system}{extra}\n\n---\n\n{user}"  # agy has no system-prompt flag
    cmd = ["agy", "-p", prompt, "--output-format", "stream-json", "--disable-slash-commands",
           "--print-timeout", f"{TIMEOUT // 60}m",
           "--settings", json.dumps(AGY_SETTINGS if web else AGY_SETTINGS_NO_WEB)]
    if cfg.get("model"):
        cmd += ["--model", cfg["model"]]
    if cfg.get("effort"):
        cmd += ["--effort", cfg["effort"]]
    p = _run(cmd, "")
    result, searches, texts, events = None, 0, [], []
    for line in p.stdout.splitlines():
        try:
            ev = json.loads(line)
        except json.JSONDecodeError:
            continue
        kind = ev.get("event")
        body = ev.get(kind) if isinstance(ev.get(kind), dict) else ev.get("payload", ev)
        if kind == "result":
            result = body if isinstance(body, dict) else ev
        elif kind == "step_update" and isinstance(body, dict):
            state = str(body.get("state") or "")
            if body.get("step_type") == "tool" and state not in ("", "RUNNING", "PENDING", "IN_PROGRESS", "STARTED"):
                name = str(body.get("tool_name") or (body.get("tool_info") or {}).get("name") or "").lower()
                ok = state == "DONE"
                if ("search" in name or "url" in name) and ok:
                    searches += 1
                kind = "search" if "search" in name else "open page" if "url" in name else name or "tool"
                events.append(_event("Antigravity", kind, _find(body), ok,
                                     "" if ok else (body.get("error") or (body.get("tool_info") or {}).get("error") or state)))
            if body.get("step_type") == "agent_response" and body.get("text_delta"):
                texts.append(body["text_delta"])
    if result is None:  # fall back to a plain JSON envelope
        try:
            result = json.loads(p.stdout[p.stdout.find("{"):])
        except (json.JSONDecodeError, ValueError):
            raise LLMError(f"Antigravity: {(p.stderr or p.stdout or 'no output').strip()[-500:]}") from None
    if result.get("status") not in (None, "SUCCESS") or result.get("error"):  # e.g. quota reached
        raise LLMError(f"Antigravity: {result.get('error') or result.get('status')} {p.stderr.strip()[-300:]}")
    text = result.get("response") or "".join(texts)
    u = result.get("usage") or {}
    cached = u.get("cache_read_tokens", 0) or 0
    inp = u.get("input_tokens", 0) or 0
    if inp >= cached:  # agy sometimes reports input including cache reads, sometimes not (was logged negative)
        inp -= cached
    out = _usage(cfg.get("model"), inp, cached, 0,
                 (u.get("output_tokens", 0) or 0) + (u.get("thinking_tokens", 0) or 0), searches)
    out["events"] = events
    return Reply(text, out)


# ---------------------------------------------------------------- dispatch

def _no_retry(e: Exception) -> bool:
    text = str(e).lower()
    return any(w in text for w in ("not installed", "login", "log in", "auth", "limit", "quota", "credit",
                                   "billing", "not found", "unsupported", "invalid"))


def ask(label: str, cfg: dict, system: str, user: str, web: bool = True,
        max_searches: int | None = None, cache_key: str | None = None, attempts: int = 2) -> Reply:
    assert label in MODELS
    fn = {"Claude": _ask_claude, "Chat": _ask_codex, "Gemini": _ask_antigravity}[label]
    last = None
    for i in range(attempts):
        try:
            return fn(cfg, system, user, web, max_searches)
        except Exception as e:  # noqa: BLE001
            last = e
            if _no_retry(e):  # sign-in problems and plan limits won't fix themselves in seconds
                break
            time.sleep(10 * (i + 1))
    raise LLMError(str(last)) from last


REPAIR_SYSTEM = "You convert text into valid JSON. Output only the JSON, nothing else."


def parse_or_repair(label: str, cfg: dict, reply: Reply):
    """Parse the JSON in a reply; if broken, a quick no-search call reformats it (no re-research)."""
    try:
        return extract_json(reply.text), reply.usage
    except ValueError:
        fix = ask(label, cfg, REPAIR_SYSTEM,
                  "Return the data below as a valid JSON array, otherwise unchanged:\n\n" + reply.text, web=False)
        return extract_json(fix.text), merge_usage(reply.usage, fix.usage)


def ask_json(label, cfg, system, user, web=True, max_searches=None, cache_key=None):
    """Returns (parsed JSON, usage)."""
    return parse_or_repair(label, cfg, ask(label, cfg, system, user, web, max_searches, cache_key))


def extract_json(text: str):
    m = re.search(r"```(?:json)?\s*(.*?)```", text, re.S)
    candidates = [m.group(1)] if m else []
    for open_ch, close_ch in (("[", "]"), ("{", "}")):
        a, b = text.find(open_ch), text.rfind(close_ch)
        if a != -1 and b > a:
            candidates.append(text[a:b + 1])
    for c in candidates:
        try:
            return json.loads(c)
        except json.JSONDecodeError:
            continue
    raise ValueError("No JSON found in model reply:\n" + text[:500])


# ---------------------------------------------------------------- setup checks

def tool_status(label: str) -> dict:
    """Installed and which version (sign-in is checked by the Test button, which makes a real call)."""
    exe = TOOLS[label]
    path = shutil.which(exe) or next((str(p) for p in [Path.home() / ".local/bin" / exe] if p.exists()), None)
    if not path:
        return {"installed": False, "version": ""}
    try:
        v = subprocess.run([exe, "--version"], capture_output=True, text=True, timeout=30, env=_env()).stdout.strip()
    except Exception:  # noqa: BLE001
        v = ""
    return {"installed": True, "version": v.splitlines()[0] if v else "", "path": path}


AGY_LEVELS = ("low", "medium", "high", "xhigh")  # Antigravity puts the effort level in the model name
AGY_FALLBACK = [f"gemini-4-{f}-{lv}" for f in ("neon", "hydrogen") for lv in AGY_LEVELS] + \
    [f"gemini-4-carbon-{lv}" for lv in AGY_LEVELS[:3]]


def agy_models() -> list[str]:
    """Model ids the signed-in Antigravity account offers (`agy models`), Gemini ones only; a fixed list if agy fails."""
    try:
        p = subprocess.run(["agy", "models"], capture_output=True, text=True, timeout=60, env=_env(), cwd=WORKDIR)
        names = [ln.split("\t")[0].strip() for ln in p.stdout.splitlines() if "\t" in ln]
        names = [n for n in names if n.startswith("gemini")]
        return names or AGY_FALLBACK
    except Exception:  # noqa: BLE001
        return AGY_FALLBACK


def split_level(name: str) -> tuple[str, str | None]:
    """'gemini-4-neon-high' -> ('gemini-4-neon', 'high'); a name without a level -> (name, None)."""
    m = re.match(r"^(.*)-(%s)$" % "|".join(AGY_LEVELS), name or "")
    return (m.group(1), m.group(2)) if m else (name, None)


def gemini_families(names: list[str]) -> dict[str, list[str]]:
    """{'gemini-4-neon': ['low', 'medium', 'high', 'xhigh'], 'gemini-pro-orchestrator': [], ...}"""
    out: dict[str, list[str]] = {}
    for n in names:
        fam, lv = split_level(n)
        out.setdefault(fam, [])
        if lv:
            out[fam].append(lv)
    return {f: sorted(lv, key=AGY_LEVELS.index) for f, lv in out.items()}


def list_models(label: str) -> list[str]:
    if label == "Gemini":
        return agy_models()
    return {
        "Claude": ["haiku", "sonnet", "opus"],
        "Chat": ["gpt-6.2-sol", "gpt-6.3-astra", "gpt-6.1-terra", "gpt-6-luna"],
    }[label]

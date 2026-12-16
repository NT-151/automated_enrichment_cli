"""Private Capital Service Provider pipeline — Source → Enrich → Unify.

Run with:  ./run.sh   (or: .venv/bin/streamlit run app.py)
"""
from __future__ import annotations

import json
import os
import subprocess
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
import streamlit as st
from dotenv import load_dotenv, set_key

from pipeline import merge as merging
from pipeline import llm, storage, usage
from pipeline.config import (DEFAULT_MATCH_COLUMNS, DEFAULT_PROFILE, HEADER_LIBRARY, MODELS, PROFILES, PROMPTS,
                             PROVIDER_OF, STEPS, TEMPLATE_COLUMNS, definitions)
from pipeline.enrich import (apply_results, build_system, column_defs, conform, plan_tasks, rows_message,
                             run_tasks, save_frame)
from pipeline.sourcing import SOURCING_USER, merge_lists, save_list, save_unified, sourcing_prompt, to_frame
from pipeline.unify import unify

ROOT = Path(__file__).parent
ENV = ROOT / ".env"
ENV.touch(exist_ok=True)
load_dotenv(ENV, override=True)

MODEL_VARS = {m: f"MODEL_{m.upper()}" for m in MODELS}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Provider Research Pipeline (subscriptions)", page_icon="📊", layout="wide")


def profile() -> dict:
    return PROFILES.get(os.getenv("COST_PROFILE") or DEFAULT_PROFILE, PROFILES[DEFAULT_PROFILE])


EFFORT_VARS = {m: f"EFFORT_{m.upper()}" for m in MODELS}
EFFORT_KEY = {"Claude": "effort", "Chat": "reasoning", "Gemini": "effort"}
EFFORT_OPTIONS = {"Claude": ["low", "medium", "high", "xhigh", "max"], "Chat": ["low", "medium", "high", "xhigh"]}
DEFAULT_EFFORT = "(model default)"


@st.cache_data(ttl=3600, show_spinner=False)
def gemini_families() -> dict[str, list[str]]:
    """Antigravity's Gemini models as {family: its effort levels}, from `agy models` (cached for an hour)."""
    return llm.gemini_families(llm.agy_models())


def gemini_choice() -> tuple[str, str | None]:
    """(family, level) for the Gemini slot: the preset's, then the sidebar's choices on top. Antigravity sets the
    effort through the model name (gemini-4-neon-high), so a level the family lacks falls back to its nearest one."""
    fam, lvl = llm.split_level(profile()["Gemini"]["model"])
    if os.getenv(MODEL_VARS["Gemini"]):
        f2, l2 = llm.split_level(os.getenv(MODEL_VARS["Gemini"]))
        fam, lvl = f2, l2 or lvl
    if os.getenv(EFFORT_VARS["Gemini"]) and os.getenv(EFFORT_VARS["Gemini"]) != DEFAULT_EFFORT:
        lvl = os.getenv(EFFORT_VARS["Gemini"])
    levels = gemini_families().get(fam)
    if levels is not None:
        if not levels:
            lvl = None
        elif lvl not in levels:
            want = llm.AGY_LEVELS.index(lvl) if lvl in llm.AGY_LEVELS else 1
            lvl = min(levels, key=lambda x: abs(llm.AGY_LEVELS.index(x) - want))
    return fam, lvl


def cfg(m: str) -> dict:
    """Provider settings from the preset profile, with the model and effort chosen in the sidebar on top."""
    c = dict(profile()[m])
    if m == "Gemini":
        fam, lvl = gemini_choice()
        c["model"] = f"{fam}-{lvl}" if lvl else fam
        c.pop("effort", None)
        return c
    if os.getenv(MODEL_VARS[m]):
        c["model"] = os.getenv(MODEL_VARS[m])
    eff = os.getenv(EFFORT_VARS[m])
    if eff == DEFAULT_EFFORT:
        c.pop(EFFORT_KEY[m], None)
    elif eff:
        c[EFFORT_KEY[m]] = eff
    return c


def effort_of(m: str) -> str:
    return (gemini_choice()[1] if m == "Gemini" else cfg(m).get(EFFORT_KEY[m])) or DEFAULT_EFFORT


def model_options(m: str) -> list[str]:
    """Models offered in the sidebar: the presets' models, the known names, then the current one.
    Gemini lists Antigravity's model families; the level is picked in the Effort box."""
    if m == "Gemini":
        return list(dict.fromkeys(list(gemini_families()) + [gemini_choice()[0]]))
    names = [p[m]["model"] for p in PROFILES.values()] + llm.list_models(m) + [cfg(m)["model"]]
    return list(dict.fromkeys(n for n in names if n and not n.startswith("(")))


def effort_options(m: str) -> list[str]:
    if m == "Gemini":
        return gemini_families().get(gemini_choice()[0]) or [DEFAULT_EFFORT]
    return [DEFAULT_EFFORT] + EFFORT_OPTIONS[m]


def apply_preset():
    """Choosing a preset resets every model's model and effort to the preset's."""
    save_env("COST_PROFILE", st.session_state["sb-prof"])
    for m in MODELS:
        save_env(MODEL_VARS[m], "")
        save_env(EFFORT_VARS[m], "")
    for k in [k for k in st.session_state if str(k).startswith(("sb-model-", "sb-eff-"))]:
        st.session_state.pop(k, None)


def set_model(m: str):
    v = (st.session_state[f"sb-model-{m}"] or "").strip()
    preset = llm.split_level(profile()[m]["model"])[0] if m == "Gemini" else profile()[m]["model"]
    save_env(MODEL_VARS[m], "" if v == preset else v)


def set_effort(m: str, key: str):
    v = st.session_state[key]
    preset = (llm.split_level(profile()[m]["model"])[1] if m == "Gemini" else profile()[m].get(EFFORT_KEY[m])) \
        or DEFAULT_EFFORT
    save_env(EFFORT_VARS[m], "" if v == preset else v)


@st.cache_data(ttl=60)
def tool_ok(m: str) -> bool:
    return llm.tool_status(m)["installed"]


def money(v) -> str:
    return "?" if v is None or pd.isna(v) else f"${v:,.2f}"


def save_env(var: str, value: str):
    set_key(str(ENV), var, value)
    os.environ[var] = value


def download_button(path: Path, key: str):
    st.download_button(f"⬇ {path.name}", path.read_bytes(), file_name=path.name, key=key, mime=XLSX)


MODEL_LABEL = {"Claude": "Claude", "Gemini": "Gemini", "Chat": "ChatGPT"}


def upload_section(folder: Path, key: str, select_keys: str | None = None):
    """Upload .xlsx files into the segment folder; optionally pre-select them in the per-model pickers."""
    with st.expander("📤 Upload files", expanded=not storage.xlsx_files(folder)):
        st.caption("Files are saved to this segment's folder. Put the model in the file name "
                   f"(Claude, Gemini, Chat/GPT), e.g. `3. Claude {short} Status Filled.xlsx`, "
                   "so each file is picked for the right model.")
        ups = st.file_uploader("Drop .xlsx files here", type="xlsx", accept_multiple_files=True, key=f"up-{key}")
        saved = st.session_state.setdefault("uploaded", set())
        new = [f for f in ups or [] if (key, f.name, f.size) not in saved]
        if new:
            folder.mkdir(parents=True, exist_ok=True)
            for f in new:
                (folder / f.name).write_bytes(f.getvalue())
                saved.add((key, f.name, f.size))
                m = storage.model_of(Path(f.name))
                if select_keys and m in MODELS:
                    st.session_state[f"{select_keys}-{m}"] = f.name
            st.rerun()
        for f in ups or []:
            m = storage.model_of(Path(f.name))
            st.write(f"✅ {f.name} → " + (MODEL_LABEL.get(m, m) if m else "no model in the name; pick it below"))


DEFS = definitions()

# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("🎯 Segment")
    asset_class = st.selectbox("Asset class", list(DEFS["asset_classes"]))
    provider_type = st.selectbox("Service provider type", list(DEFS["provider_types"]))
    short = st.text_input("Name used in file names", DEFS["provider_types"][provider_type].get("short", provider_type),
                          help="e.g. 'Legal' → '1. Claude Legal Sourcing.xlsx'")

    st.header("🤖 Models")
    active = st.multiselect("Models to use", MODELS, MODELS, format_func=MODEL_LABEL.get, key="active_models",
                            help="Used by Source lists, Enrich & verify and Unify.")
    if not active:
        st.error("Pick at least one model.")

    st.success("Subscription mode: runs through Claude Code, Codex and Antigravity. No API keys, no per-token bills.")
    st.header("⚡ Usage profile")
    names_p = list(PROFILES)
    cur = os.getenv("COST_PROFILE") or DEFAULT_PROFILE
    st.selectbox("Preset", names_p, names_p.index(cur) if cur in names_p else 0, key="sb-prof", on_change=apply_preset,
                 help="Economy = lightest models, so your plan's usage limits last longest. Best quality = flagship models. "
                      "Picking a preset resets the model and effort below; then change any of them per model.")
    for m in active:
        c = cfg(m)
        opts = model_options(m)
        cur_model = gemini_choice()[0] if m == "Gemini" else c["model"]
        effs = effort_options(m)
        cur_eff = effort_of(m)
        if cur_eff not in effs:
            effs.append(cur_eff)
        eff_key = f"sb-eff-{m}" + (f"-{cur_model}" if m == "Gemini" else "")  # Gemini's levels depend on the family
        c1, c2 = st.columns([3, 2])
        c1.selectbox(f"{MODEL_LABEL[m]} model", opts, opts.index(cur_model) if cur_model in opts else 0,
                     key=f"sb-model-{m}", on_change=set_model, args=(m,), accept_new_options=m != "Gemini",
                     help=("Gemini models your Antigravity account offers (`agy models`); the Effort box shows the "
                           "levels each one has." if m == "Gemini" else "Pick one or type another model name."))
        c2.selectbox("Effort", effs, effs.index(cur_eff), key=eff_key, on_change=set_effort, args=(m, eff_key),
                     help=("Antigravity runs this as " + f"`{c['model']}`." if m == "Gemini" else
                           "Claude: --effort · ChatGPT: reasoning effort (model_reasoning_effort)."))
    changed = [MODEL_LABEL[m] for m in active if os.getenv(MODEL_VARS[m]) or os.getenv(EFFORT_VARS[m])]
    if changed:
        st.caption("✏️ Changed from the preset: " + ", ".join(changed))

    st.header("📁 Where files are saved")
    out_dir = st.text_input(
        "Output folder", os.getenv("OUTPUT_DIR") or str(ROOT / "output"),
        help="Point this at your OneDrive-synced SharePoint folder and every file is uploaded to SharePoint automatically.")
    if out_dir != os.getenv("OUTPUT_DIR"):
        save_env("OUTPUT_DIR", out_dir)
    cloud = Path.home() / "Library" / "CloudStorage"
    synced = [p.name for p in cloud.iterdir() if p.name.startswith(("OneDrive", "SharePoint"))] if cloud.exists() else []
    if synced:
        st.caption("Synced folders found in ~/Library/CloudStorage: " + ", ".join(synced))
    folder = Path(out_dir) / asset_class / provider_type
    st.caption(f"This segment's files: `{folder}`")
    if st.button("Open folder in Finder"):
        folder.mkdir(parents=True, exist_ok=True)
        subprocess.run(["open", str(folder)])

    missing = [MODEL_LABEL[m] for m in active if not tool_ok(m)]
    if missing:
        st.warning("Command-line tool not installed for: " + ", ".join(missing) + " → see ⚙ Settings")

cache_dir = folder / ".cache"
usage_log = cache_dir / "usage.jsonl"

st.title(f"{provider_type} · {asset_class}")
tab_src, tab_enr, tab_uni, tab_merge, tab_files, tab_view, tab_cost, tab_prompts, tab_set = st.tabs(
    ["① Source lists", "② Enrich & verify", "③ Unify", "④ Merge", "📂 Files", "👀 View files", "📈 Usage", "✏️ Prompts", "⚙ Settings"])

# ------------------------------------------------------------------ 1. SOURCE
with tab_src:
    st.subheader("Step 1 — each model builds its own list of verified firms")
    c1, c2, c3 = st.columns(3)
    target = c1.number_input("Aim for at least this many firms", 20, 1000, 100, step=10)
    n_active = len(active)
    min_models = c2.selectbox("Unified list keeps firms named by", list(range(max(n_active, 1), 0, -1)),
                              format_func=lambda n: (f"all {n} models" if n == n_active and n > 1 else
                                                     "any model" if n == 1 else f"at least {n} models"))
    web = c3.checkbox("Web search on (required by the prompt)", True, key="src_web")
    with st.expander("Prompt that will be sent (edit the wording in ✏️ Prompts)"):
        st.code(sourcing_prompt(asset_class, provider_type, target), language="markdown")

    # Only the files this run would write count: the chosen models' lists, plus the unified list when it is rebuilt.
    # Asking only some models (e.g. Gemini, whose list is missing) leaves the other models' lists alone, and the
    # unified list is then not rebuilt from a partial set: use "Build the unified list" below instead.
    other_lists = sorted({MODEL_LABEL[storage.model_of(p)] for p in storage.xlsx_files(folder)
                          if storage.stage_of(p) == 1 and storage.model_of(p) in MODELS and storage.model_of(p) not in active})
    unified1 = folder / storage.unified_list_name(1, short)
    existing1 = [folder / storage.sourcing_name(1, m, short) for m in active]
    existing1 = [p for p in existing1 if p.exists()] + ([unified1] if not other_lists and unified1.exists() else [])
    overwrite = True
    if other_lists:
        st.caption(f"Lists from {', '.join(other_lists)} (not selected in the sidebar) stay as they are. The unified "
                   "list is not rebuilt by this run: afterwards, select all the models in the sidebar and use "
                   "🔁 Build the unified list below.")
    if existing1:
        st.info("This run would replace: " + ", ".join(p.name for p in existing1))
        overwrite = st.checkbox("Overwrite them", False)

    run_src = st.button("🚀 Ask " + " + ".join(MODEL_LABEL[m] for m in active), type="primary",
                        disabled=not overwrite or not active)

    st.markdown("##### 🔁 Build the unified list from files you choose")
    st.caption("Use this after re-running one model, editing a list by hand, or dropping in a list from a chat app "
               "(📂 Files tab). Pick one file per model; the newest file for each model is chosen by default.")
    src_files = [p for p in storage.xlsx_files(folder) if storage.model_of(p) != "Unified"]
    rebuild, rb_picks = False, {}
    if not active:
        st.info("Pick at least one model in the sidebar.")
    elif not src_files:
        st.info("No model files in this folder yet.")
    else:
        def _when(p):
            return datetime.fromtimestamp(p.stat().st_mtime).strftime("%d %b %H:%M")
        rb_cols = st.columns(len(active))
        for col, m in zip(rb_cols, active):
            own = sorted([p for p in src_files if storage.model_of(p) == m], key=lambda p: (storage.stage_of(p) != 1, -p.stat().st_mtime))
            options = own + [p for p in src_files if p not in own]
            rb_picks[m] = col.selectbox(f"{MODEL_LABEL[m]} list", options, key=f"rb-{m}",
                                        format_func=lambda p: f"{p.name} · {_when(p)}")
        unified_now = folder / storage.unified_list_name(1, short)
        if unified_now.exists():
            newer = [MODEL_LABEL[m] for m, p in rb_picks.items() if p.stat().st_mtime > unified_now.stat().st_mtime]
            msg = f"Current {unified_now.name} was built {_when(unified_now)}."
            if newer:
                st.warning(msg + f" The chosen {', '.join(newer)} file(s) are newer, so it is out of date: build it again.")
            else:
                st.caption(msg)
        rebuild = st.button(f"🔁 Build {storage.unified_list_name(1, short)} from these files",
                            help="Overwrites the unified list. The model files are not changed.")

    lists = None
    if run_src:
        prompt = sourcing_prompt(asset_class, provider_type, target)
        with st.status("Researching — each model can take 5–20 minutes…", expanded=True) as status:
            with ThreadPoolExecutor(3) as pool:
                futs = {m: pool.submit(llm.ask_json, m, cfg(m), prompt, SOURCING_USER, web) for m in active}
                lists, failed = {}, {}
                for m, f in futs.items():
                    try:
                        data, u = f.result()
                        usage.log(usage_log, m, "Sourcing", u)
                        lists[m] = to_frame(data)
                        path = folder / storage.sourcing_name(1, m, short)
                        save_list(lists[m], path, f"{m} {short}")
                        st.write(f"✅ {MODEL_LABEL[m]}: {len(lists[m])} firms → {path.name} · "
                                 f"{usage.run_line(u.get('events') or [])}")
                    except Exception as e:  # noqa: BLE001
                        failed[m] = str(e)
                        usage.log_failure(usage_log, m, "Sourcing", e)
                        st.write(f"❌ {MODEL_LABEL[m]} failed")
            status.update(label="Model lists saved" if not failed else
                          f"{len(lists)} of {len(active)} model lists saved — {', '.join(MODEL_LABEL[m] for m in failed)} failed",
                          state="complete" if not failed else "error")
        for m, err in failed.items():  # outside the status box, so it can't be missed
            st.error(f"**{MODEL_LABEL[m]} failed:** {err}")
        if failed:
            st.warning(f"No new list from {', '.join(MODEL_LABEL[m] for m in failed)}, so the unified list was not rebuilt "
                       f"(its old '1.' file, if any, is unchanged). Re-run when the problem is fixed, or untick "
                       f"{', '.join(MODEL_LABEL[m] for m in failed)} in the sidebar and press Rebuild.")
            lists = None

    if rebuild:
        if len(set(rb_picks.values())) < len(rb_picks):
            st.error("The same file is picked for two models. Pick a different file for each model.")
            lists = None
        else:
            lists = {m: to_frame(storage.read_sheet(p).to_dict("records")) for m, p in rb_picks.items()}
            st.caption("Built from: " + " · ".join(f"{MODEL_LABEL[m]}: {p.name}" for m, p in rb_picks.items()))

    if lists and run_src and other_lists:
        st.info("Saved. The unified list was not rebuilt, because the lists from " + ", ".join(other_lists) +
                " were not part of this run. Select all the models in the sidebar and use 🔁 Build the unified list.")
        lists = None
    if lists:
        unified, allc = merge_lists(lists, min_models)
        upath = folder / storage.unified_list_name(1, short)
        save_unified(unified, allc, upath)
        cols = st.columns(len(lists) + 1)
        for col, m in zip(cols, lists):
            col.metric(MODEL_LABEL[m], len(lists[m]))
        cols[-1].metric("Unified list", len(unified))
        st.success(f"Saved {upath.name}. Its 'All Candidates' sheet shows every firm and which models named it.")
        st.dataframe(unified, width="stretch", hide_index=True)

    for p in [p for p in storage.xlsx_files(folder) if storage.stage_of(p) == 1]:
        download_button(p, f"dl1-{p.name}")

# ------------------------------------------------------------------ 2. ENRICH
with tab_enr:
    st.subheader("Step 2 — research columns, each model separately")
    upload_section(folder, "enrich", "in")
    files = storage.xlsx_files(folder)
    if not active:
        st.info("Pick at least one model in the sidebar.")
    elif not files:
        st.info("No files yet — run Step 1 first, or upload your files above.")
    else:
        step = st.radio("Research step", list(STEPS), horizontal=True)
        spec = STEPS[step]
        chosen = st.multiselect("Columns this step fills (only these columns are changed)",
                                TEMPLATE_COLUMNS, spec["columns"], key=f"cols-{step}")
        with st.expander("Add a column that isn't in the template"):
            custom = st.data_editor(pd.DataFrame({"Column": pd.Series(dtype=str), "What it should contain": pd.Series(dtype=str)}),
                                    num_rows="dynamic", width="stretch", key="custom_cols")
        extra = {str(r["Column"]).strip(): str(r.get("What it should contain") or "").strip()
                 for r in custom.to_dict("records") if str(r.get("Column") or "").strip() not in ("", "None", "nan")}
        columns = column_defs(chosen, extra)

        names = [p.name for p in files]
        unified_src = [p for p in files if "unified enriched" in p.name.lower()]
        start_opts = ["Each model's own file", "Matched rows of a Unified Enriched data file"]
        start = st.radio("Start from", start_opts, horizontal=True, key=f"start-{step}",
                         index=1 if step.startswith("Verification") and unified_src else 0,
                         help="Verification normally runs on the Matched firms only: the Unified file built from "
                              "the Status- and Location-filled files. Its Matched rows are split back into one "
                              "input per model.")
        inputs: dict[str, Path] = {}
        matched_frames: dict[str, pd.DataFrame] = {}
        if start == start_opts[1]:
            if not unified_src:
                st.error("No Unified Enriched data file yet: run ③ Unify first.")
                st.stop()
            src_u = st.selectbox("Unified file", unified_src, index=len(unified_src) - 1,
                                 format_func=lambda p: p.name, key=f"srcu-{step}")
            try:
                matched_frames = merging.split_matched(merging.read_matched(src_u))
            except merging.MergeError as e:
                st.error(str(e))
                st.stop()
            missing_m = [MODEL_LABEL[m] for m in active if m not in matched_frames]
            if missing_m or not matched_frames:
                st.error("The Matched sheet has no rows for: " + (", ".join(missing_m) or "any model")
                         + ". Nothing to research — check ③ Unify (or edit files in 👀 View files and re-run it).")
                st.stop()
            st.caption("Matched firms per model: " + ", ".join(f"{MODEL_LABEL[m]} {len(matched_frames[m])}" for m in active))
        else:
            cols = st.columns(len(active))
            for col, m in zip(cols, active):
                if st.session_state.get(f"in-{m}") not in names:
                    default = storage.latest_for(folder, m)
                    st.session_state[f"in-{m}"] = default.name if default and default.name in names else names[0]
                inputs[m] = folder / col.selectbox(f"{MODEL_LABEL[m]} works on", names, key=f"in-{m}")
            st.caption("Each model builds on its own latest file; the first step starts from the unified list.")

        n = storage.next_stage(folder)
        c1, c2, c3 = st.columns(3)
        label = c1.text_input("Label for file names", spec["label"], key=f"label-{step}",
                              help=f"→ '{n}. Claude {short} <label> Filled.xlsx'")
        batch = c2.number_input("Rows per request", 1, 100, 10,
                                help="Smaller batches = more thorough research per firm, but more requests.")
        workers = c3.number_input("Parallel requests per model", 1, 6, 2,
                                  help="Each request starts a CLI session. Plans have usage limits, so keep this low.")
        run_models = active
        c5, c6, c7 = st.columns(3)
        web_e = c5.checkbox("Web search on (required by the prompts)", True, key="enr_web")
        c7.caption("No limit on web searches: every value must come with the URL of the page it was found on.")
        only_blank = c6.checkbox("Only research rows where these columns are still blank", True,
                                 help="Rows already filled (e.g. by an earlier run or by hand) are copied, not paid for again.")

        dfs = {m: conform(matched_frames[m] if matched_frames else storage.read_sheet(inputs[m])) for m in active}
        tasks = plan_tasks({m: {"df": dfs[m], "cfg": cfg(m)} for m in run_models}, columns, spec["template"],
                           asset_class, provider_type, cache_dir, batch, None,
                           only_blank, web_e) if columns else []
        cached = sum(t.cache.exists() for t in tasks)
        st.caption(f"Writes stage **{n}** files · rows: " + ", ".join(f"{MODEL_LABEL[m]} {len(dfs[m])}" for m in active)
                   + f" · {len(tasks)} requests ({cached} already done) · no search limit.")
        if tasks:
            with st.expander("Preview the prompt for the first batch"):
                st.markdown("**Instructions (identical for every batch)**")
                st.code(tasks[0].system, language="markdown")
                st.markdown("**User (the rows)**")
                st.code(tasks[0].user)

        b1, b2 = st.columns(2)
        go = b1.button("🔎 Research with the models", type="primary", disabled=not columns or not run_models)
        manual = b2.button("📝 Just create the next-stage files (I'll research by hand)")

        if go or manual:
            written = []
            if manual:
                for m in active:
                    p = folder / storage.enriched_name(n, m, short, label)
                    save_frame(dfs[m], p, f"{m} {short}")
                    written.append(p)
            else:
                bars = {m: st.progress(0.0, text=f"{m}: starting…") for m in run_models}

                def progress(m, done, total):
                    bars[m].progress(done / total, text=f"{m}: {done}/{total} requests")

                log_start = len(usage.load(usage_log))
                search_start = len(usage.load_searches(usage_log))
                found, errors = run_tasks(tasks, usage_log, step, workers, progress)
                checks = {m: {} for m in run_models}
                out = {m: apply_results(dfs[m], found.get(m, {}), columns, web_e, checks[m]) for m in run_models}
                spent = usage.load(usage_log).iloc[log_start:]
                if not spent.empty:
                    st.info("This run: " + ", ".join(
                        f"{MODEL_LABEL[r.provider]} {int(r.calls)} calls, {int(r.searches)} searches"
                        for r in usage.summary(spent).itertuples()) + " · billed to your subscriptions, not per token")
                new_s = usage.load_searches(usage_log).iloc[search_start:]
                for m in run_models:
                    ev = new_s[new_s["provider"] == m].to_dict("records") if not new_s.empty else []
                    if ev:
                        st.caption(f"{MODEL_LABEL[m]} web activity: {usage.run_line(ev)} (details in 📈 Usage → Search log)")
                for m, df in out.items():
                    p = folder / storage.enriched_name(n, m, short, label)
                    save_frame(df, p, f"{m} {short}")
                    written.append(p)
                for m, c in checks.items():
                    if c.get("low_search_rows"):
                        st.warning(f"{MODEL_LABEL[m]}: {c['low_search_rows']} row(s) came from requests that ran fewer "
                                   "web searches than firms. They are marked in the 'Search Check' column; review them "
                                   "or research them again with a smaller 'Rows per request'.")
                    if c.get("unsourced_dropped"):
                        st.info(f"{MODEL_LABEL[m]}: {c['unsourced_dropped']} value(s) came back without a source URL "
                                "and were discarded (left blank).")
                    if c.get("offices_no_country"):
                        st.warning(f"{MODEL_LABEL[m]}: {c['offices_no_country']} row(s) list an office without its "
                                   "country in Office Locations. Review them, or research Office Locations again.")
                if errors:
                    st.warning(f"{len(errors)} request(s) failed — those rows are blank. "
                               "Delete the new files and press the button again to retry only those.")
                    st.code("\n".join(errors))
                for m, df in out.items():
                    st.write(f"**{m}** filled: " + ", ".join(f"{c} {(df[c].astype(str).str.strip() != '').mean():.0%}" for c in columns))
                    if "Decision" in columns:
                        st.write(df["Decision"].replace("", "(blank)").value_counts().to_dict())
            st.success("Saved: " + ", ".join(p.name for p in written))
            for p in written:
                download_button(p, f"dl2-{p.name}")

# ------------------------------------------------------------------ 3. UNIFY
with tab_uni:
    st.subheader("Step 3 — unify " + " + ".join(MODEL_LABEL[m] for m in active))
    upload_section(folder, "unify", "u")
    files = storage.xlsx_files(folder)
    if len(active) < 2:
        st.info("Unify compares models: pick at least two in the sidebar.")
    elif not files:
        st.info("No files in this folder yet — upload them above.")
    else:
        names = [p.name for p in files]
        cols = st.columns(len(active))
        picks = {}
        for col, m in zip(cols, active):
            if st.session_state.get(f"u-{m}") not in names:
                own = [p for p in files if storage.model_of(p) == m]
                st.session_state[f"u-{m}"] = own[-1].name if own else names[0]
            picks[m] = folder / col.selectbox(f"{MODEL_LABEL[m]} file", names, key=f"u-{m}")
        frames = {m: storage.read_sheet(p) for m, p in picks.items()}
        all_cols = list(dict.fromkeys(c for m in active for c in frames[m].columns))
        match_cols = st.multiselect(f"Matched = all {len(active)} files have a row with exactly the same",
                                    all_cols, [c for c in DEFAULT_MATCH_COLUMNS if c in all_cols], key="u-match")
        loose = st.checkbox("Ignore capitals and extra spaces when comparing", False, key="u-loose",
                            help="Off = exact match (only leading/trailing spaces are trimmed).")
        out_name = st.text_input("Output file name", storage.unified_enriched_name(storage.next_stage(folder)))
        if st.button("🧩 Unify", type="primary", disabled=not match_cols):
            try:
                res = unify(frames, folder / out_name, match_cols, loose, models=active)
            except ValueError as e:
                st.error(str(e))
                st.stop()
            st.metric(f"Matched keys (in all {len(active)})", res.keys_matched)
            st.markdown("**Row-count check** — each source's Matched + Non-Matched must equal its original rows")
            st.dataframe(res.row_counts, hide_index=True)
            if res.duplicate_keys:
                st.warning(f"{res.duplicate_keys} key(s) appear more than once in a file. They're flagged in the "
                           "'Review Flag' column.")
            l, r = st.columns([1, 2])
            l.dataframe(res.field_stats.style.format({"Match rate": "{:.1%}"}), hide_index=True)
            r.dataframe(res.pair_stats.style.format({c: "{:.1%}" for c in res.pair_stats.columns if c.endswith("rate")}),
                        hide_index=True)
            st.success(f"Saved {res.path.name}: {', '.join(active)}, Matched, Non-Matched, Combined Data, "
                       "Field Match Data and Pivot (Excel PivotTables that refresh when the file is opened).")
            download_button(res.path, "dl3")

# ------------------------------------------------------------------ 4. MERGE
with tab_merge:
    st.subheader("Step 4 — merge the Matched firms into one row each (after Verification, or without it)")
    st.caption("Flow: Status + Location filled files → ③ Unify → ② Verification on the **Matched** rows → ④ Merge. "
               "Only matched values are used: a column gets a value when **every model gives the same one**, "
               "otherwise it stays blank · **Service Lines** = the longest answer · **Office Locations** = offices "
               "listed by at least 2 models · **Decision** becomes Chat / Claude / Gemini Decision · Description, "
               "Funds Serviced, Employee count, Logo url, Confidence and Verification stay blank.")
    upload_section(folder, "merge", "mg")
    files = storage.xlsx_files(folder)
    names = [p.name for p in files]
    src_opts = ["Verification Filled files (one per model)", "Matched sheet of a Unified Enriched data file"]
    src_kind = st.radio("Merge from", src_opts, horizontal=True, key="merge-src")
    matched = None
    if src_kind == src_opts[0]:
        if len(active) < 2:
            st.info("Pick at least two models in the sidebar.")
        elif not files:
            st.info("No files yet — upload your verified files above.")
        else:
            cols = st.columns(len(active))
            picks_m = {}
            for col, m in zip(cols, active):
                if st.session_state.get(f"mg-{m}") not in names:
                    own = [p for p in files if storage.model_of(p) == m]
                    ver = [p for p in own if "verif" in p.name.lower()]
                    st.session_state[f"mg-{m}"] = (ver or own or files)[-1].name
                picks_m[m] = folder / col.selectbox(f"{MODEL_LABEL[m]} file", names, key=f"mg-{m}")
            matched = merging.from_model_files({m: storage.read_sheet(p) for m, p in picks_m.items()})
            st.caption(f"{matched['Company Name'].str.casefold().nunique() if len(matched) else 0} companies "
                       "appear in every selected file and will be merged.")
    else:
        unified_files = [p for p in files if "unified enriched" in p.name.lower()]
        if not unified_files:
            st.info("No Unified Enriched data file yet: run ③ Unify on the verified files, or upload one above.")
        else:
            src_m = st.selectbox("Unified file", unified_files, index=len(unified_files) - 1,
                                 format_func=lambda p: p.name, key="merge-unified")
            try:
                matched = merging.read_matched(src_m)
            except merging.MergeError as e:
                st.error(str(e))
    if matched is not None:
        ver = merging.verification_status(matched)
        if ver:
            st.dataframe(pd.DataFrame([{"Model": MODEL_LABEL.get(m, m), "Matched rows": v["rows"],
                                        "With a Decision": v["with_decision"]} for m, v in ver.items()]),
                         hide_index=True)
        not_verified = [MODEL_LABEL.get(m, m) for m, v in ver.items() if v["with_decision"] == 0]
        partial = [MODEL_LABEL.get(m, m) for m, v in ver.items() if 0 < v["with_decision"] < v["rows"]]
        skip_ver = False
        if not matched.empty and not_verified:
            skip_ver = st.checkbox("Merge without a verification decision (Decision columns stay empty)",
                                   value=False, key="merge-noverify",
                                   help="Use this to merge before ② Verification has run. Each model's Decision "
                                        "column is kept but left blank where that model has no Decision.")
        if matched.empty:
            st.error("No matched values: there is nothing to merge. Check ③ Unify (you can edit files in "
                     "👀 View files and re-run it so more firms match).")
        elif not_verified and not skip_ver:
            st.error("Not verified yet: " + ", ".join(not_verified) + ". Run ② Enrich → 'Verification (Decision)' "
                     "starting from the Matched rows, then come back, or tick 'Merge without a verification "
                     "decision' above.")
        else:
            if not_verified:
                st.info("No Decision yet from " + ", ".join(not_verified) + ": their Decision column stays empty.")
            if partial:
                st.warning("Some rows have no Decision yet (" + ", ".join(partial) + "). They'll be merged with a "
                           "blank Decision; re-run Verification on those rows to fill them.")
            n_m = storage.next_stage(folder)
            out_m = folder / f"{n_m}. Merged {short} Data.xlsx"
            st.caption(f"Writes **{out_m.name}** (sheets: one per model, Merged, Decision Combos).")
            if st.button("🧩 Merge", type="primary"):
                merged_df, combos, models_m = merging.merge(matched)
                merging.save(matched, merged_df, combos, models_m, out_m)
                st.success(f"Saved {out_m.name}: {len(merged_df)} companies.")
                st.markdown("**Decision combinations**")
                st.dataframe(combos.style.format({"Share": "{:.0%}"}), hide_index=True)
                st.dataframe(merged_df, hide_index=True, width="stretch")
                download_button(out_m, f"dlm-{out_m.name}")

# ------------------------------------------------------------------ FILES
with tab_files:
    st.subheader(f"Files in {folder}")
    files = storage.xlsx_files(folder)
    for p in files:
        c1, c2 = st.columns([3, 1])
        c1.write(f"**{p.name}** · modified {datetime.fromtimestamp(p.stat().st_mtime):%d %b %H:%M}")
        with c2:
            download_button(p, f"dlf-{p.name}")
    if not files:
        st.info("Nothing here yet.")
    st.markdown("**Bring a file in** (e.g. one you edited by hand). Keep the numbering and model name, "
                f"e.g. `3. Claude {short} Status Filled.xlsx`.")
    up = st.file_uploader("Upload .xlsx", type="xlsx", accept_multiple_files=True)
    if up and st.button("Save uploads to folder"):
        folder.mkdir(parents=True, exist_ok=True)
        for f in up:
            (folder / f.name).write_bytes(f.getvalue())
        st.success("Saved " + ", ".join(f.name for f in up))

# ------------------------------------------------------------------ VIEW FILES
@st.cache_data(show_spinner=False)
def load_book(path: str, mtime: float) -> dict[str, pd.DataFrame]:
    """Every sheet of a workbook as text. Two-row headers (Matched / Non-Matched blocks) become 'Claude · Status'."""
    raw = pd.read_excel(path, sheet_name=None, header=None, dtype=str)
    out = {}
    for name, df in raw.items():
        df = df.fillna("")
        if df.empty:
            out[name] = df
            continue
        r0 = list(df.iloc[0])
        two_row = len(df) > 1 and sum(bool(v) for v in r0) < len(r0) / 2 and r0.count("") < len(r0) and bool(df.iloc[1, 0])
        if two_row:  # block label row + header row
            label, hdr = "", []
            for top, h in zip(r0, df.iloc[1]):
                label = top or label
                hdr.append(f"{label} · {h}" if label and h else h or label)
            body = df.iloc[2:]
        else:
            hdr, body = list(df.iloc[0]), df.iloc[1:]
        seen, cols = {}, []
        for h in hdr:  # unique, non-empty names for the grid
            h = str(h) or "—"
            seen[h] = seen.get(h, 0) + 1
            cols.append(h if seen[h] == 1 else f"{h} ({seen[h]})")
        out[name] = pd.DataFrame(body.values, columns=cols).reset_index(drop=True)
    return out


def rerun_unify(edited: Path):
    """Unify again: the edited file plus the other models' files from the same stage, same match columns."""
    files_now = storage.xlsx_files(folder)
    stage = storage.stage_of(edited)
    picks = {}
    for m in active:
        same = [p for p in files_now if storage.model_of(p) == m and storage.stage_of(p) == stage]
        older = [p for p in files_now if storage.model_of(p) == m and storage.stage_of(p) <= stage]
        picks[m] = edited if storage.model_of(edited) == m else (same or older or [None])[-1]
    if len(active) < 2 or any(p is None for p in picks.values()):
        st.error("Unify needs a file for each of at least two models.")
        return
    frames_r = {m: storage.read_sheet(p) for m, p in picks.items()}
    cols_r = [c for c in (st.session_state.get("u-match") or DEFAULT_MATCH_COLUMNS)
              if all(c in f.columns for f in frames_r.values())]
    out_r = folder / storage.unified_enriched_name(storage.next_stage(folder))
    res = unify(frames_r, out_r, cols_r, bool(st.session_state.get("u-loose")), models=active)
    counts = res.row_counts
    st.success(f"Unify re-run → {out_r.name}: {res.keys_matched} matched firms. "
               + " · ".join(f"{MODEL_LABEL.get(r.Source, r.Source)} {r.Matched} matched / {r._4} non-matched"
                            for r in counts.itertuples()) + f". Files used: {', '.join(p.name for p in picks.values())}")


def edit_file(path: Path, key: str):
    """Edit a one-sheet file in place (a backup is kept in .cache/backups), then optionally re-run Unify."""
    df = storage.read_sheet(path)
    st.caption("Edit cells directly; add or delete rows with the table's controls. Saving overwrites the file "
               "(the previous version is kept in the segment's .cache/backups folder).")
    edited = st.data_editor(df, num_rows="dynamic", width="stretch", hide_index=True, key=f"ed-{key}")
    b1, b2 = st.columns(2)
    if b1.button("💾 Save changes", key=f"save-{key}"):
        backup = folder / ".cache" / "backups"
        backup.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        (backup / f"{path.stem} {stamp}.xlsx").write_bytes(path.read_bytes())
        save_frame(edited.fillna("").astype(str), path, load_workbook(path, read_only=True).sheetnames[0])
        load_book.clear()
        st.success(f"Saved {path.name}.")
    if b2.button("💾 Save and re-run ③ Unify", key=f"saveu-{key}", type="primary"):
        backup = folder / ".cache" / "backups"
        backup.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        (backup / f"{path.stem} {stamp}.xlsx").write_bytes(path.read_bytes())
        save_frame(edited.fillna("").astype(str), path, load_workbook(path, read_only=True).sheetnames[0])
        load_book.clear()
        rerun_unify(path)


UNIFIED_EXTRA = ["Model", "Found In", "Review Flag"]
NOT_FOUND = "Not found by this model"


def frames_from_unified(path: Path, edited_sheet: str, edited: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Matched + Non-Matched rows of a Unified workbook (one sheet replaced by its edited version)
    → one frame per model. Grey 'Not found by this model' rows are dropped unless the user filled them in."""
    parts = [edited if sh == edited_sheet else pd.read_excel(path, sheet_name=sh, dtype=str)
             for sh in ("Matched", "Non-Matched")]
    rows = pd.concat([d.fillna("").astype(str) for d in parts], ignore_index=True)
    to_label = {**{m: m for m in MODELS}, **{v: k for k, v in MODEL_LABEL.items()}}
    rows["Model"] = rows["Model"].str.strip().map(lambda v: to_label.get(v, v))
    content = [c for c in rows.columns if c not in UNIFIED_EXTRA + ["Company Name"]]
    filled = rows[content].apply(lambda c: c.str.strip() != "").any(axis=1)
    rows = rows[~((rows.get("Review Flag", "") == NOT_FOUND) & ~filled)]
    rows = rows[rows["Company Name"].str.strip() != ""]
    return {m: rows[rows["Model"] == m].drop(columns=UNIFIED_EXTRA, errors="ignore").reset_index(drop=True)
            for m in MODELS if (rows["Model"] == m).any()}


def edit_unified(path: Path, sheet: str, key: str):
    """Edit the Matched / Non-Matched rows of a Unified workbook, then unify the edited rows again."""
    df = pd.read_excel(path, sheet_name=sheet, dtype=str).fillna("")
    if "Model" not in df.columns:
        st.warning("This workbook uses the old side-by-side layout. Run ③ Unify again to rebuild it.")
        return
    st.caption("Fix values (e.g. a website, status or country) so the models agree, then re-run Unify. "
               "Firms whose key columns now agree move to Matched. Each row's **Model** says whose answer it is; "
               "to add a firm a model missed, fill in its grey 'Not found by this model' row. "
               "Nothing is overwritten: the edited rows are saved as new per-model files plus a new Unified file "
               "at the next stage number.")
    q = st.text_input("Show only rows containing…", key=f"uq-{key}")
    shown = df[df.apply(lambda r: r.str.contains(q, case=False, regex=False).any(), axis=1)] if q else df
    edited = st.data_editor(shown, num_rows="dynamic", width="stretch", hide_index=True, key=f"ued-{key}-{sheet}",
                            height=min(700, 38 + 35 * max(len(shown) + 1, 1)))
    if st.button("💾 Save edits and re-run ③ Unify", key=f"uerun-{key}", type="primary"):
        full = pd.concat([df.drop(index=shown.index), edited.fillna("").astype(str)], ignore_index=True)
        frames_e = frames_from_unified(path, sheet, full)
        if len(frames_e) < 2:
            st.error("Unify needs rows from at least two models.")
            return
        n = storage.next_stage(folder)
        for m, d in frames_e.items():
            frames_e[m] = conform(d)
            save_frame(frames_e[m], folder / f"{n}. {m} {short} Unify Edits.xlsx", f"{m} {short}")
        cols_r = [c for c in (st.session_state.get("u-match") or DEFAULT_MATCH_COLUMNS)
                  if all(c in f.columns for f in frames_e.values())]
        out_r = folder / storage.unified_enriched_name(n)
        res = unify(frames_e, out_r, cols_r, bool(st.session_state.get("u-loose")), models=list(frames_e))
        load_book.clear()
        before = len(pd.read_excel(path, sheet_name="Matched", dtype=str).pipe(
            lambda d: d[d.get("Review Flag", pd.Series("", index=d.index)).fillna("") != NOT_FOUND]))
        st.success(f"Unify re-run → {out_r.name}: {res.keys_matched} matched firms (match columns: "
                   f"{', '.join(cols_r)}). " + " · ".join(
                       f"{MODEL_LABEL.get(r.Source, r.Source)} {r.Matched} matched / {r._4} non-matched"
                       for r in res.row_counts.itertuples())
                   + f". Matched rows before: {before}. Per-model files saved as "
                   f"'{n}. <Model> {short} Unify Edits.xlsx'. Open {out_r.name} to see the result.")


def show_book(path: Path, key: str):
    try:
        book = load_book(str(path), path.stat().st_mtime)
    except Exception as e:  # noqa: BLE001
        st.error(f"Can't read {path.name}: {e}")
        return
    names = list(book)
    if len(names) == 1 and storage.model_of(path) in MODELS:
        if st.toggle("✏️ Edit this file", key=f"edit-{key}",
                     help="Fix values (e.g. a website or status) so more firms match, then re-run Unify."):
            edit_file(path, key)
            return
    sheet = st.radio("Sheet", names, horizontal=True, key=f"sh-{key}") if len(names) > 1 else names[0]
    if len(names) > 1 and {"Matched", "Non-Matched"} <= set(names):
        if sheet in ("Matched", "Non-Matched"):
            if st.toggle(f"✏️ Edit {sheet} rows and re-run Unify", key=f"uedit-{key}",
                         help="Fix values so more firms match, then re-run Unify from here."):
                edit_unified(path, sheet, key)
                download_button(path, f"dlv-{key}")
                return
        else:
            st.caption("To change what matches, open the Matched or Non-Matched sheet and turn on ✏️ Edit.")
    df = book[sheet]
    q = st.text_input("Filter rows (any column contains…)", key=f"q-{key}")
    if q:
        df = df[df.apply(lambda r: r.astype(str).str.contains(q, case=False, regex=False).any(), axis=1)]
    filled = {c: (df[c].astype(str).str.strip() != "").sum() for c in df.columns}
    st.caption(f"{len(df)} rows · {len(df.columns)} columns · "
               f"empty columns: {', '.join(c for c, n in filled.items() if n == 0) or 'none'}")
    if "Country" in df.columns:
        from pipeline import geo
        odd = geo.unknown(df)
        if odd:
            st.warning("Not in the geographic hierarchy (Region / Sub-region left blank): " + ", ".join(odd)
                       + ". Add them to the list in ✏️ Prompts, or correct the spelling.")
    st.dataframe(df, width="stretch", hide_index=True, height=min(700, 38 + 35 * max(len(df), 1)))
    download_button(path, f"dlv-{key}")


with tab_view:
    files = storage.xlsx_files(folder)
    if not files:
        st.info("No files in this segment yet.")
    else:
        mode = st.radio("View", ["Models side by side (one stage)", "Any single file"], horizontal=True)
        if mode.startswith("Models"):
            stages = sorted({storage.stage_of(p) for p in files if storage.stage_of(p)}, reverse=True)
            n_view = st.selectbox("Stage", stages, format_func=lambda n: f"Stage {n}")
            here = [p for p in files if storage.stage_of(p) == n_view]
            order = {"Claude": 0, "Gemini": 1, "Chat": 2, None: 3}
            here.sort(key=lambda p: (order.get(storage.model_of(p), 3), p.name))
            labels = [f"{MODEL_LABEL.get(storage.model_of(p), 'Unified') if storage.model_of(p) else 'Unified'} · {p.name}"
                      for p in here]
            for t, p in zip(st.tabs(labels), here):
                with t:
                    show_book(p, f"s-{p.name}")
        else:
            pick = st.selectbox("File", files, format_func=lambda p: p.name,
                                index=max(range(len(files)), key=lambda i: files[i].stat().st_mtime))
            show_book(pick, f"f-{pick.name}")

# ------------------------------------------------------------------ USAGE
with tab_cost:
    st.subheader("Usage for this segment")
    st.caption("Everything runs on your Claude / ChatGPT / Google subscriptions: nothing here is billed per token. "
               "Plans have usage limits that reset over time; if a run stops with a limit message, wait and press "
               "Research again — finished requests are kept, so it carries on where it stopped.")
    log_df = usage.load(usage_log)
    if log_df.empty:
        st.info("No model calls logged for this segment yet.")
    else:
        summ = usage.summary(log_df)
        api_eq = summ["api_equivalent_usd"].sum(min_count=1)
        st.metric("Requests", int(summ["calls"].sum()))
        if pd.notna(api_eq):
            st.caption(f"For reference, Claude Code says Claude's share would have cost {money(api_eq)} on the pay-per-token API.")
        st.dataframe(summ, hide_index=True, width="stretch")

    st.markdown("#### 🔎 Search log")
    st.caption("Every web search and page open the models reported, and whether it worked. "
               "Search = a query that returned results; open page = a page the model fetched (failed = an HTTP error "
               "such as 404, or nothing came back); request failed = the whole request failed (e.g. a plan limit). "
               "Recorded from 14 Dec 2026 onwards.")
    s_df = usage.load_searches(usage_log)
    if s_df.empty:
        st.info("No searches logged for this segment yet.")
    else:
        st.dataframe(usage.search_summary(s_df), hide_index=True, width="stretch")
        f1, f2, f3 = st.columns(3)
        prov = f1.multiselect("Model", sorted(s_df["provider"].unique()), key="sl-prov",
                              format_func=lambda m: MODEL_LABEL.get(m, m))
        steps_l = f2.multiselect("Step", list(dict.fromkeys(s_df["step"])), key="sl-step")
        only_bad = f3.checkbox("Only failures", False, key="sl-bad")
        view = s_df
        if prov:
            view = view[view["provider"].isin(prov)]
        if steps_l:
            view = view[view["step"].isin(steps_l)]
        if only_bad:
            view = view[~view["ok"].astype(bool)]
        view = view.assign(result=view["ok"].map({True: "✅ ok", False: "❌ failed"}))
        st.dataframe(view[["time", "provider", "step", "action", "target", "result", "detail", "call"]].iloc[::-1],
                     hide_index=True, width="stretch", height=420,
                     column_config={"target": st.column_config.TextColumn("query / page", width="large")})
        st.download_button("⬇ Download search log (CSV)", view.drop(columns="result").to_csv(index=False).encode(),
                           f"search log {asset_class} {provider_type}.csv", "text/csv", key="sl-dl")

# ------------------------------------------------------------------ PROMPTS
with tab_prompts:
    st.subheader("Edit prompts, definitions and the source list")
    st.caption("Placeholders filled in automatically: {asset_class}, {provider_type}, {provider_definition}, "
               "{service_line_examples}, {asset_class_strategies}, {private_capital}, {sources}, {target}, {column_definitions}. "
               "The app adds the rows and the required JSON output format at the end of each prompt.")
    files = {
        "Sourcing (step 1)": "sourcing.md",
        "Status & Service Lines": "status_service_lines.md",
        "Verification (Decision)": "verification.md",
        "Other columns (Location, Profile, Custom)": "generic_enrichment.md",
        "Source list": "sources.md",
        "Geographic hierarchy (Region > Sub-region > Country)": "geographic_hierarchy.md",
        "Definitions per asset class / provider type (JSON)": "definitions.json",
    }
    which = st.selectbox("File", list(files))
    path = PROMPTS / files[which]
    text = st.text_area(files[which], path.read_text(), height=500, key=f"p-{files[which]}")
    if st.button("💾 Save"):
        if path.suffix == ".json":
            try:
                json.loads(text)
            except json.JSONDecodeError as e:
                st.error(f"Not valid JSON: {e}")
                st.stop()
        path.write_text(text)
        st.success(f"Saved {path.name}")

# ------------------------------------------------------------------ SETTINGS
with tab_set:
    st.subheader("Command-line tools (signed in with your subscriptions)")
    SETUP = {
        "Claude": ("Claude Code", "curl -fsSL https://claude.ai/install.sh | bash", "claude",
                   "Run `claude`, then type `/login` and choose your Claude Pro/Max account (not the API Console)."),
        "Chat": ("Codex CLI", "npm install -g @openai/codex", "codex login",
                 "Choose **Sign in with ChatGPT** (Plus/Pro/Business plan)."),
        "Gemini": ("Antigravity CLI (agy)", "curl -fsSL https://antigravity.google/cli/install.sh | bash", "agy login",
                   "Sign in with your Google account in the browser that opens. Check with `agy login --status`."),
    }
    for m in MODELS:
        name, install, login, how = SETUP[m]
        stat = llm.tool_status(m)
        st.markdown(f"**{MODEL_LABEL[m]} → {name}** " + (f"✅ installed `{stat['version']}`" if stat["installed"] else "❌ not installed"))
        c1, c2, c3 = st.columns([3, 2, 1])
        with c1:
            if not stat["installed"]:
                st.code(install, language="bash")
            st.caption(f"Sign in once in Terminal: `{login}` — {how}")
        c2.caption(f"Model: `{cfg(m)['model'] or 'tool default'}` · effort: `{effort_of(m)}` "
                   "(set in the sidebar)")
        if c3.button("Test", key=f"t-{m}", disabled=not stat["installed"]):
            with st.spinner(f"Asking {name}…"):
                try:
                    reply = llm.ask(m, cfg(m), "You are a test.", "Reply with the single word OK.", web=False, attempts=1)
                    st.success(f"{name} works ({reply.usage.get('model')}): {reply.text.strip()[:50]}")
                except Exception as e:  # noqa: BLE001
                    st.error(str(e))
    st.caption("API keys in the environment are hidden from these tools, so they always use your subscription sign-in.")
    st.markdown("**Usage profiles**")
    st.dataframe(pd.DataFrame([{"Profile": name, **{MODEL_LABEL[m]: ", ".join(f"{k}={v}" for k, v in p[m].items()) for m in MODELS}}
                               for name, p in PROFILES.items()]), hide_index=True, width="stretch")
    st.caption("Column formats sent to the models (edit in pipeline/config.py → HEADER_LIBRARY):")
    st.table(pd.DataFrame({"Column": list(HEADER_LIBRARY), "Format": list(HEADER_LIBRARY.values())}))

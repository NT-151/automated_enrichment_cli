# AGENTS.md: Provider Research Pipeline

This file is a guide for AI coding agents and for people who work on these projects. It explains:

- what the system does;
- how each project is built;
- how the two projects differ;
- the rules that must hold when you change anything.

The same file is in both project roots:

| Project | Path | How it calls the models |
|---|---|---|
| **API edition** | `/Users/non/projects/automated_enrichment` | Official SDKs with API keys, billed per token |
| **Subscription (CLI) edition** | `/Users/non/projects/automated_enrichment_cli` | Official command-line tools signed in with the user's subscriptions, no API keys |

The two projects are the same app. They differ mainly in `pipeline/llm.py`: the API edition calls the APIs, and the CLI edition runs command-line tools. Smaller differences follow from that. They are listed in §9.

---

## 1. What the system does (the business workflow)

The user researches **service providers in private capital**: auditors, fund administrators, law firms and similar. The research is split into **segments**. A segment is one asset class combined with one provider type.

- **Asset classes (4):** Private Credit, Private Equity, Real Estate, Infrastructure.
- **Provider types (14):** these are defined in `prompts/definitions.json` and include Audit, Tax & Accounting, Fund Administration, Legal, and others. Each type has three fields:
  - a `short` name, used in file names (e.g. "Audit");
  - a `definition`;
  - `service_lines` examples.

The manual process this app automates:

1. **Source.** Ask Claude, Gemini and ChatGPT separately for a list of firms in the segment. Each model must back every firm with a public source.
2. **Combine.** Merge the three lists and keep the firms that enough models returned (by default, all three).
3. **Enrich.** Each model researches chosen columns for every firm in its own file: Status and Service Lines, Location, Profile, and Verification.
4. **Unify.** Compare the three enriched files in one workbook, "N. Unified Enriched data.xlsx". It has these sheets:
   - **Matched:** firms where all models agree on the key columns.
   - **Non-Matched:** everything else, aligned side by side.
   - **Pivot:** real Excel PivotTables.
5. **Save every stage** as a numbered file in a folder per segment. The folder can be a SharePoint library synced through OneDrive.

### The column template (21 columns, fixed order)

**Every firm sheet the app writes has all of these columns, in this order**, whatever the stage. Extra columns, if any, come after them. The order is defined in `pipeline/config.py` (`TEMPLATE_COLUMNS`).

```
Company Name | Legal Name | Status | Website | Decision | Type | Region | Sub-region |
Country | Description | Service Lines | Office Locations | Funds Serviced | Employee count |
Logo url | Headquarters | Source | Source URL | Source Date | Confidence | Verification
```

`HEADER_LIBRARY` in `config.py` holds the format rule for each column that is sent to the models. For example:

- multi-value fields use the pipe separator `a | b`;
- Office Locations is `City, Country | City, Country`, the country as its full name in the hierarchy list's spelling. `enrich.tidy_offices()` maps codes and aliases (US, UK) to the list's names, sorts by city and counts offices with no country; the ② tab warns about those rows;
- Headquarters is the full HQ address with commas, ending in the two-letter country code, e.g. `1 Oakcroft Road, Surbiton, England KT9 1BD, GB`. The **Address** column was removed in December 2026; `REMOVED_COLUMNS` in config drops it from older files when they are read;
- Decision is exactly `True`, `False` or `Unsure`;
- Confidence is `High`, `Medium` or `Low`.

### Region and Sub-region are looked up, never researched

`prompts/geographic_hierarchy.md` is the list of allowed values. It is a tree of Region, then Sub-region, then Country, with about 158 countries. It is a copy of `/Users/non/projects/populate/geographic_hierarchy.md`.

- Whenever a firm table is conformed or saved, Country is rewritten to the list's spelling. Common aliases are mapped, e.g. USA → United States, UK or England → United Kingdom, UAE → United Arab Emirates. Region and Sub-region are then filled from the list. Two-letter ISO codes are mapped too (GB → United Kingdom, AE → United Arab Emirates), using `pipeline/iso_codes.py`, which covers exactly the countries in the list; add a code there when you add a country to the list.
- If a country is not in the list, it is kept as written and Region and Sub-region are left blank. The list deliberately does not contain every country; Estonia, Latvia and Lithuania are missing, for example.
- The models are told to leave Region and Sub-region blank and to write Country using the list's spelling. The Location step researches only Headquarters (full address), Country (the country of that address, full name) and Office Locations.
- The two projects implement this in different modules. See §9.

---

## 2. Running the apps

```bash
cd <project> && ./run.sh   # creates .venv on first run, then: streamlit run app.py
```

- The app opens at http://localhost:8501.
- Requirements: Python 3.13 and a venv in `.venv`.
- Main libraries: Streamlit, pandas, openpyxl and python-dotenv. The API edition also needs `anthropic`, `openai` and `google-genai`.
- The `.env` file holds settings and is gitignored. **Never print or commit its values.** When showing it, redact them, e.g. `sed -E 's/=.*/=<hidden>/' .env`. Possible keys:
  - `OUTPUT_DIR`: where segment folders go. The default is `<project>/output`.
  - `COST_PROFILE`: the selected profile.
  - `MODEL_CLAUDE`, `MODEL_CHAT`, `MODEL_GEMINI` and `EFFORT_CLAUDE`, `EFFORT_CHAT`, `EFFORT_GEMINI`: per-model choices from the sidebar, on top of the preset.
  - API edition only: the API keys.

### SharePoint

Neither app calls SharePoint or Graph APIs. Point **Output folder** in the sidebar at a SharePoint document library that OneDrive syncs. On macOS these appear under `~/Library/CloudStorage/`, and the sidebar lists the ones it finds. Files saved there upload automatically.

---

## 3. Folder and file-naming conventions

```
<OUTPUT_DIR>/<Asset class>/<Provider type>/
    1. Claude Audit Sourcing.xlsx          ← stage 1: each model's list
    1. Gemini Audit Sourcing.xlsx
    1. Chat Audit Sourcing.xlsx
    1. Unified Audit List.xlsx             ← sheets: "Unified List", "All Candidates"
    2. Claude Audit Status Filled.xlsx     ← stage 2+: one file per model per research step
    2. Gemini Audit Status Filled.xlsx
    2. Chat Audit Status Filled.xlsx
    3. Claude Audit Location Filled.xlsx
    ...
    N. Unified Enriched data.xlsx          ← the unify output
    .cache/                                ← request cache, usage log, batch state (hidden)
```

`pipeline/storage.py` owns these rules:

- **Stage number:** `stage_of()` reads the leading `N.` of the file name.
- **Model:** `model_of()` decides which model a file belongs to from its name:
  - "unified" means Unified;
  - "chat", "gpt" or "openai" means Chat;
  - "claude" means Claude;
  - "gemin" means Gemini, which also catches typos.
- **Next stage:** `next_stage()` returns the highest stage number in the folder plus one.
- **Inputs:** `latest_for()` picks the newest file for a model, which becomes the default input for the next step.
- **File names:** `sourcing_name`, `unified_list_name`, `enriched_name` and `unified_enriched_name` build the names shown above.

Users may drop in files they edited by hand. As long as the name keeps the stage number and the model name, the app picks them up. The **Upload** expanders and the 📂 Files tab save uploads into the segment folder.

The internal model labels are always `Claude`, `Gemini` and `Chat`, in that order (`MODELS` in config). The UI shows them as Claude, Gemini and ChatGPT (`MODEL_LABEL` in app.py). File names use the internal labels, for example "Chat", not "ChatGPT". **Keep the labels stable**: file detection, sheet names and the column blocks in Unify all depend on them.

---

## 4. Project structure (both editions)

```
app.py                      Streamlit UI (sidebar + 9 tabs)
run.sh                      venv bootstrap + streamlit run
requirements.txt
README.md                   user-facing guide
AGENTS.md                   this file
.env / .env.example         settings (gitignored; .env.example exists in API edition only)
pipeline/
  config.py                 MODELS, PROFILES, TEMPLATE_COLUMNS, HEADER_LIBRARY, STEPS, prompt loading/rendering
  llm.py                    ← THE ONLY FILE THAT REALLY DIFFERS: how a model is called
  sourcing.py               stage 1 prompt, model JSON → DataFrame, cross-model merge, saving lists
  enrich.py                 stage 2+ planning, parallel execution, disk cache, merging answers, saving
  unify.py                  Matched / Non-Matched / Combined Data / Pivot workbook
  pivot.py                  hand-written PivotTable XML injected into the openpyxl workbook
  storage.py                file naming, stage detection, reading sheets
  usage.py                  per-call usage log (JSONL) + summaries
  xlsx_style.py             shared table writer (bold header, widths, freeze panes)
  merge.py                  step ④: Matched rows → one merged row per company
  geography.py | geo.py     Country → Region / Sub-region (name differs per edition, see §9)
  claude_batch.py           API edition only: Claude Message Batches (50% off)
prompts/                    everything the user may edit (also editable in the ✏️ Prompts tab)
  sourcing.md               stage-1 research prompt
  status_service_lines.md   Status & Service Lines prompt
  generic_enrichment.md     prompt for Location / Profile / custom columns
  verification.md           Decision / Verification / Confidence prompt
  sources.md                the long list of allowed public sources
  definitions.json          asset classes (strategies) + provider types (short, definition, service_lines)
  geographic_hierarchy.md   allowed Region / Sub-region / Country values
  prices.json               API edition only: $ per 1M tokens + $ per 1k searches, for estimates
```

### Prompt templating

Prompts are Markdown files with `{placeholders}`. `config.render()` replaces only the keys it knows, which `config.context()` provides. That way, literal braces in prompts, such as JSON examples, are left alone. The known keys are:

- `{asset_class}`
- `{provider_type}`
- `{provider_definition}`
- `{service_line_examples}`
- `{asset_class_strategies}`
- `{private_capital}`: every asset class with its strategies, used by `verification.md`, which checks Private Capital as a whole rather than one asset class
- `{sources}`
- `{target}`
- `{provider_types}`
- `{column_definitions}`, which is built from `HEADER_LIBRARY` for the columns being researched
- `{countries}`, in the CLI edition only

---

## 5. The UI (`app.py`)

### Sidebar

| Section | What it does |
|---|---|
| 🎯 **Segment** | Asset class and provider type dropdowns, plus the short name used in file names |
| 🤖 **Models** | Choose which of Claude, Gemini and ChatGPT take part. Every step works with any subset; Unify needs at least 2 |
| **Profile** | "💰 Cost profile" in the API edition, "⚡ Usage profile" in the CLI edition. A **Preset** (*Economy (cheapest)*, the default, *Balanced* or *Best quality*, saved as `COST_PROFILE`), then one **model** and one **Effort** dropdown per active model. The model box also accepts a typed name. Changes are saved as `MODEL_<LABEL>` and `EFFORT_<LABEL>` in `.env` (only when they differ from the preset; `(model default)` sends no effort setting). Picking a preset clears them. `app.cfg(m)` applies them on top of the preset; `EFFORT_KEY` maps the effort to each provider's setting (Claude `effort`, Chat `reasoning`, Gemini `thinking_level` in the API edition and `effort` → `agy --effort` in the CLI edition) |
| 📁 **Output folder** | Saved as `OUTPUT_DIR`. Shows synced CloudStorage folders and has an "Open in Finder" button |

### Tabs

1. **① Source lists**
   - Asks every active model in parallel for firms, with web search on.
   - Saves `1. <Model> <short> Sourcing.xlsx` for each model, then `1. Unified <short> List.xlsx`.
   - "Overwrite them" is asked only when a file this run would write already exists. If other models (not selected in the sidebar) already have stage-1 lists, they are left alone and the unified list is **not** rebuilt from the partial run; the user selects all models and uses 🔁 Build instead.
   - "Unified list keeps firms named by" sets how many models must agree.
   - **🔁 Build the unified list from files you choose** has one file picker per active model. Each defaults to that model's newest stage-1 file, but any non-Unified file in the folder can be picked. It warns when the current unified list is older than the chosen files, and it rewrites `1. Unified <short> List.xlsx` without changing the model files. Use it after re-running one model, after hand edits, or after dropping in a list.
2. **② Enrich & verify**
   - Pick one input file per model; the defaults are the latest stage files.
   - Pick a research step (`STEPS` in config): Status & Service Lines, Location, Profile, Verification (Decision), or Custom columns. Custom columns take free-text definitions.
   - Other settings: batch size (rows per request), parallel requests, max web searches per firm, web search on/off, and "only research rows where these columns are still blank".
   - Has a prompt preview.
   - **Research** writes stage `N+1` files.
   - **Just create the next-stage files** copies the inputs forward for manual research.
   - API edition only: a 💸 Claude Batch panel with Submit, Status and Collect.
3. **③ Unify**
   - Pick a file per model and the match columns. The defaults are Company Name, Status, Website and Country.
   - Option: ignore case and extra spaces. Off by default, so matching is exact.
   - Writes `N. Unified Enriched data.xlsx` and shows row counts, a check that the rows add up, and per-field match rates.
4. **④ Merge:** see `merge.py` below. It needs a Unified file built from verified files.
5. **📂 Files:** lists the segment's files with download buttons, and has an uploader for hand-edited files.
6. **👀 View files:** a viewer for the workbooks in the browser.
   - *Models side by side:* pick a stage, and each model's file opens in its own tab.
   - *Any single file:* pick any file.
   - In both modes you can switch sheets, filter rows by text, see a list of empty columns, and download the file.
   - The two-row headers of Matched and Non-Matched are flattened to names like "Claude · Status".
   - CLI edition only: it warns about countries that are not in the hierarchy.
7. **💰 Cost / 📈 Usage:** the usage log for the segment, grouped by step, provider and model: calls, tokens, cache hit %, and searches.
   - API edition: estimated dollars, from `prompts/prices.json`.
   - CLI edition: no dollars. Claude Code reports an "API-equivalent" cost, which is shown for reference only.
8. **✏️ Prompts:** edits every file in `prompts/` in place.
9. **⚙ Settings**
   - API edition: API keys, the model and effort in use (chosen in the sidebar), Test button, and listing the models available to the key.
   - CLI edition: whether each tool is installed, install and sign-in commands, the model and effort in use (chosen in the sidebar), and a Test button.
   - Both editions: the profile table and the column-format table.

---

## 6. Pipeline modules in detail

### `sourcing.py` (stage 1)

- **Prompt:** `sourcing_prompt()` renders `prompts/sourcing.md` and appends `OUTPUT_INSTRUCTIONS`, which ask for a JSON array of objects with Trading Name, Legal Name, Source, Source URL and Source Date. This becomes the **system** prompt. The user message is the fixed string `SOURCING_USER`, so the long prompt can be cached.
- **Parsing:** `to_frame()` accepts a list, or a dict that wraps a list, or plain strings. It maps `Trading Name` to `Company Name`, conforms the result to the 21 columns, applies the geography lookup and drops duplicate names.
- **Merging:** `merge_lists(lists, min_models)` clusters firms across models with union-find. Two firms are joined if their normalised Company Name **or** normalised Legal Name is equal. Normalising lowercases the name, strips punctuation and drops legal suffixes such as LLP, Ltd, Inc, S.à r.l. and GmbH.
  - For each cluster it picks the most common names, takes Source from the first model in the order Claude, Gemini, Chat, and counts how many models found the firm.
  - It returns two tables:
    - `unified`: clusters with at least `min_models` models, as the 21 columns.
    - `candidates`: every cluster, as the 21 columns plus `Models`, `Found By` and `Name Variants`.
  - `save_unified` writes these as the "Unified List" and "All Candidates" sheets.

### `enrich.py` (stage 2 and later)

- **`conform(df)`** adds the 21 template columns, puts them first, and applies the geography lookup.
- **`build_system(template, asset_class, provider_type, columns)`** builds a **static** system prompt: the step's prompt, the column definitions, and compact-JSON output rules. It is identical for every batch, which is what makes prompt caching work.
- **`rows_message(rows)`** builds the user message. It contains only `ID_COLUMNS` (Company Name, Legal Name, Website, Country, Headquarters) plus a row `id`, as compact JSON. Long fields like Description are never re-sent.
- **`plan_tasks(jobs, columns, template, asset_class, provider_type, cache_dir, batch_size, searches_per_row, only_blank, web)`** returns `Task` objects, one per batch of rows per model.
  - Rows whose target columns are all filled are skipped when `only_blank` is set.
  - `max_searches` is `max(2, searches_per_row × rows)`.
  - Each task's cache file is `.cache/<sha>.json`. The hash covers the model label, the config, the system prompt, the user message, the web setting and `max_searches`.
- **`run_tasks(tasks, usage_log, step, workers_per_model, progress)`**
  1. Loads cached results from disk; those are free.
  2. Runs one **warm-up** task per model first, so the provider's prompt cache is filled.
  3. Runs the rest in parallel, with a thread pool per model.
  4. Logs usage for every call and writes each result to the cache.
  - It returns `(results{label: {row_id: obj}}, errors)`. **Errors never abort the run.** Re-running redoes only the failed or missing tasks.
- **Sources are required.** When web search is on, `build_system` asks for a `"<column> Source URL"` next to every researched value (except Confidence, Source, Source URL, Source Date and Region/Sub-region; see `SOURCE_EXEMPT`). The URL is saved as an extra column after the 21.
- **`apply_results(df, found, columns, require_sources=True, stats=None)`** writes only the requested columns. A non-empty answer overwrites the cell; an empty answer keeps the old value. **A value without an http(s) source URL is discarded**, so values from a model's memory never reach the file. `stats` gets `unsourced_dropped` and `low_search_rows`, which the ② tab reports.
- **Low-search flag:** each cache entry is `{"answer": ..., "searches": n}`; older entries, and Claude Batch results, are a bare answer and get no flag. If a request ran fewer searches than it had firms, its rows get a note in `Search Check (<columns>)`, one column per step.
  - CLI edition: it also normalises pipe spacing to `a | b`, because Codex tends to write `a|b`.
- **`save_frame()`** applies the geography lookup and writes a styled sheet.

### `llm.py` (the model layer; see §9)

Both editions expose the same interface, so the rest of the code does not care which one it is talking to:

```python
Reply(text: str, usage: dict)      # usage keys: model, input, cached, cache_write, output, searches
ask(label, cfg, system, user, web=True, max_searches=None, cache_key=None, attempts=2) -> Reply
ask_json(label, cfg, system, user, web=True, max_searches=None, cache_key=None) -> (data, usage)
parse_or_repair(label, cfg, reply)  # broken JSON → one cheap no-web "fix this JSON" call
extract_json(text)                  # tolerant: fenced code, first [...] or {...}
merge_usage(a, b); list_models(label)
```

- `label` is one of `Claude`, `Gemini` or `Chat`.
- `cfg` is the per-provider dict from the active profile, e.g. `{"model": ..., "effort": ...}`. The sidebar's per-model model and effort (`MODEL_*`, `EFFORT_*` in `.env`) replace the preset's values; `app.cfg(m)` does this.
- `_no_retry()` stops retries straight away on errors that won't fix themselves: authentication, credit, quota, billing, limits, and not found.

### `unify.py` and `pivot.py` (the unified workbook)

`unify(frames, out_path, match_cols, ignore_case_spaces=False, pivots=True, models=None)`:

- **Input:** every frame is forced to the 21 template columns plus any extras, with geography applied (`_full`).
- **Match key:** the values of `match_cols`. Only `strip()` is applied unless loose matching is on. **A key column that every model left blank counts as agreeing** (e.g. no Website for an inactive firm): the firm goes to Matched with the Review Flag "Blank in every model: Website". A blank in only some models is an incomplete key and goes to Non-Matched. A row with a blank Company Name, or with every key column blank, has no key and goes to Non-Matched. If the same key appears more than once within one model, it is flagged as a duplicate.
- **Sheets, in this order:**
  1. One raw sheet per model: `Claude`, `Gemini`, `Chat`.
  2. **Matched:** keys found in every model, laid out **row-wise**, matching the user's Excel screenshot:
     - one row per model's answer;
     - the rows of each company are grouped in the order Chat, Claude, Gemini, with a thick line under each company;
     - the columns are always the same: `Model`, the 21 template columns (plus any extras), `Found In` and `Review Flag`;
     - blue header row, autofilter, frozen at C2.
  3. **Non-Matched:** the same layout, with the rows grouped **by company name**. Answers that differ in a key column sit together, so the difference is visible. A model with no row for the company gets a grey row marked "Not found by this model". Rows with an incomplete key and duplicate keys carry a Review Flag.
  4. **Combined Data:** one row per original row, with `Source Model`, `Match Status` and `Review Flag`, then all columns. The first column is called **"Source Model"** because "Source" is already a template column.
  5. **Field Match Data:** for each firm and field, whether all models agree and whether each pair agrees.
  6. **Pivot:** summary tables pre-filled with values. They are then overlaid by three **real Excel PivotTables**:
     - `MatchesByColumn`: field match counts and rates;
     - `PairwiseMatches`: agreement for each pair of models;
     - `RowsBySource`: row counts per model, with grand totals.
- **Result:** `UnifyResult` with `row_counts` (each model's rows must equal Matched plus Non-Matched; the UI shows ✓ or ✗), `field_stats`, `pair_stats` and `duplicate_keys`.
- **`pivot.py`** writes the pivot cache definitions (`refreshOnLoad`), the records, the PivotTable XML, the relationships and the content types into the zip that openpyxl saved. Things that were hard to get right:
  - `<workbook>` must declare `xmlns:r` exactly once. It is checked with a regex on the start tag; a duplicate makes Excel refuse the file.
  - A PivotTable with several value fields shows a "Values" caption row. So the layout uses `firstHeaderRow=1` and `firstDataRow=2`, and "Values" is pre-filled on row 3 so the sheet looks the same before and after a refresh.
  - These were checked in real Excel for Mac: no repair prompt, and a refresh gives the same layout. If you change `pivot.py`, open the result in Excel again.

### `merge.py` (step ④ Merge, the last step)

**The intended flow:**

1. Status & Service Lines filled and Location (Headquarters) filled files.
2. ③ Unify.
3. ② Enrich, with **Start from = "Matched rows of a Unified Enriched data file"** and step Verification (Decision). This is the default for that step. `split_matched()` turns the Matched sheet back into one input per model, so the `N. <Model> <short> Verification Filled.xlsx` files contain only matched firms.
4. ④ Merge.

**Inputs, chosen with "Merge from":**

- **Verification Filled files, one per model** (the default). `from_model_files()` keeps only the companies that appear in every selected file.
- **The Matched sheet of a Unified file** (`read_matched()`). The old side-by-side layout is rejected.
- Both can be uploaded through the tab's 📤 Upload expander.

**Guards:**

- No matched rows means nothing to merge, and the tab says so.
- `verification_status()` counts each model's Decision values. Merge is blocked if any model has none, unless **Merge without a verification decision** is ticked; then that model's `<Model> Decision` column stays empty. Partly verified models only produce a warning.

**Rules: one row per company, grouped by Company Name, ignoring case and spaces.**

- **Only matched values are merged.** A column gets a value only when **every** model's answer is the same, ignoring case and extra spaces (`_agreed`). If any model differs or is blank, the cell stays blank. There is no priority fallback; the user asked for this explicitly.
- **Decision** is replaced, in the same position, by `Chat Decision`, `Claude Decision` and `Gemini Decision`.
- **Service Lines:** the longest answer.
- **Office Locations:** offices listed by at least 2 models, compared case-insensitively. Each office is counted once per model, written in the most-used spelling (capitalised preferred), in alphabetical order, separated by " | ".
- **Description, Funds Serviced, Employee count, Logo url, Headquarters, Confidence and Verification** stay blank.

**Output:** `N. Merged <short> Data.xlsx`, with these sheets:

- one sheet per model;
- **Merged:** decision cells are coloured: True green, False red, Unsure amber;
- **Decision Combos:** the number of companies with each combination of decisions, and their share.

### Inline editing and re-running Unify (👀 View files)

- For any one-sheet per-model file (one with the model in its name), **✏️ Edit this file** opens an editable grid (`st.data_editor`, rows can be added and deleted).
- **Save** overwrites the file and first copies the old version to `<segment>/.cache/backups/<name> <timestamp>.xlsx`.
- **Save and re-run ③ Unify** (`rerun_unify(edited)`) unifies the edited file together with the other models' files **from the same stage** (or their latest earlier file). It uses the match columns and the ignore-case setting chosen in ③ Unify (session keys `u-match` and `u-loose`) and writes a new `N. Unified Enriched data.xlsx`.
- **Unified workbooks:** on the Matched or Non-Matched sheet, **✏️ Edit … rows and re-run Unify** (`edit_unified`) opens the sheet in an editable grid. There is an optional row filter, and edits to the filtered rows are merged back. **Save edits and re-run ③ Unify** works like this:
  - `frames_from_unified()` rebuilds one frame per model from Matched plus Non-Matched, using each row's `Model` value. Grey "Not found by this model" rows are dropped unless the user filled them in.
  - It writes `N. <Model> <short> Unify Edits.xlsx` for each model and a new `N. Unified Enriched data.xlsx` at the next stage, using the ③ match settings. Firms whose key columns now agree move to Matched.
  - The original workbook is never rewritten, because that would drop the PivotTables. Merged workbooks are view-only.

### `usage.py`

- **Logging:** `log(path, label, step, usage)` appends one JSON line to `.cache/usage.jsonl`, with a thread lock.
- **Reading:** `load()` reads the log back.
- **Summaries:** `summary()` groups by step, provider and model and adds `cache_hit_%`.
- **API edition:** `estimate_cost()` uses `prompts/prices.json`. An unknown price gives `None`, shown as "?"; batch calls get the 50% discount.
- **CLI edition:** `estimate_cost()` returns Claude Code's `api_equivalent_usd`, or `None` for the other tools.

---

## 7. Cost and usage controls (both editions)

| Lever | Where | Effect |
|---|---|---|
| Profiles (Economy / Balanced / Best) | `config.PROFILES`, sidebar | Which models, the reasoning effort, searches per firm, and the sourcing search cap |
| Static system prompt + warm-up call | `enrich.build_system`, `run_tasks` | The provider caches the long instructions; later calls read them at about 10% of the price |
| Lean rows | `enrich.ID_COLUMNS` | Only 5 identifying columns are sent per firm |
| Skip filled rows | "only blank" checkbox | Rows that are already done are never paid for again |
| Disk cache | `.cache/*.json` | Re-running after an error only redoes what failed |
| JSON repair | `llm.parse_or_repair` | Broken output is fixed by a small call with no search, instead of re-researching |
| Search caps | "Max web searches per firm" | On cheap models, searches cost the most (about $10–14 per 1,000 on the APIs) |
| No useless retries | `llm._no_retry` | Credit, auth and quota errors fail at once |
| Claude Batch API | `claude_batch.py`, API edition only | Half price on Claude tokens; search fees are not discounted |

---

## 8. API edition specifics (`automated_enrichment`)

### `llm.py`

**Claude** (`anthropic` SDK):

- Uses `client.beta.messages.stream`. The system prompt is one block with `cache_control: ephemeral`.
- Tools: `web_search_20260318` with `max_uses` set to the search cap.
- Effort is set with `output_config.effort`.
- Server-side fallbacks (`betas=["server-side-fallback-2026-07-01"]`, `fallbacks="default"`) are sent only for the models in `FALLBACK_MODELS`. Haiku is not one of them.
- `pause_turn` is resumed up to 6 times, reusing the container.
- `claude_params()` builds the request and is shared with the batch code.

**ChatGPT** (`openai` SDK, Responses API):

- Parameters: `instructions` (system), `input` (rows), `prompt_cache_key`, `reasoning.effort`, `max_tool_calls`, and the `web_search` tool with `search_context_size`.
- If the API rejects a parameter, it is dropped and the call retried. As a last resort it falls back to `web_search_preview`.

**Gemini** (`google-genai`):

- `system_instruction` (Gemini caches it implicitly), the `google_search` tool, and `ThinkingConfig(thinking_level=...)`. The thinking setting is dropped if the model rejects it.
- Searches are counted from `grounding_metadata.web_search_queries`.

### Profiles

| Profile | Claude | ChatGPT | Gemini |
|---|---|---|---|
| Economy | `claude-haiku-5-5`, effort low | `gpt-6-luna`, reasoning low | `gemini-3.8-flash` |
| Balanced | `claude-sonnet-5-5` | `gpt-6.1-sol` | `gemini-3.8-flash` |
| Best quality | `claude-opus-5-5` | `gpt-6.3-astra` | `gemini-4-carbon` |

### Other files

- **`claude_batch.py`:**
  - `submit()` sends the Claude tasks that aren't cached or already pending. The `custom_id` is the cache file stem. Batches can't use `fallbacks` or streaming. State is kept in `.cache/claude_batches.json`.
  - `collect()` writes the finished results into the cache, so the next Research run picks them up for free. Paused or failed requests are counted as "redo live".
- **Keys:**
  - `config.apply_key_aliases()` accepts `CLAUDE_API_KEY` for `ANTHROPIC_API_KEY`, `CHATGPT_API_KEY` or `CHAT_API_KEY` for `OPENAI_API_KEY`, and `GOOGLE_API_KEY` for `GEMINI_API_KEY`.
  - The user's `.env` uses the alias names.
- **`prompts/prices.json`:**
  - Prices are in USD per 1M tokens (input, cached input, cache write, output) per model, plus `search_per_1000` per provider and `batch_discount`.
  - `null` means the price is unknown, and the estimate shows "?".
  - Most values came from third-party pricing pages in December 2026. Check them before relying on the estimates.
- **Geography:** `pipeline/geography.py`, which another session wrote. It provides `load_hierarchy()`, `lookup()`, `allowed_values()` and `apply_geography(df)`.
  - `enrich.DERIVED_COLUMNS = ["Region", "Sub-region"]` keeps those two columns out of every model request.
  - When `geographic_hierarchy.md` is saved in ✏️ Prompts, the app reports how many countries it read, which checks that the tree layout is still valid.
- **Known account state, December 2026:**
  - Anthropic: credit ran out ("credit balance is too low").
  - OpenAI: 429, no credits.
  - Gemini: 429, quota exceeded.
  - The API edition cannot make live calls until billing is fixed.

---

## 9. Subscription (CLI) edition specifics (`automated_enrichment_cli`)

### Why it exists

The user wanted to avoid per-token API bills. Automating the consumer websites (claude.ai, chatgpt.com, gemini.google.com) would break their terms of service and is fragile, so it was rejected. Instead, the **official CLIs** run in headless mode, signed in with the user's plans.

| Label | Tool | Invocation (built in `llm.py`) | Sign-in |
|---|---|---|---|
| Claude | Claude Code | `claude -p --output-format stream-json --verbose --no-session-persistence --strict-mcp-config --setting-sources "" --system-prompt <system> --tools WebSearch,WebFetch --allowedTools WebSearch,WebFetch [--model] [--effort]`; the rows are sent on stdin | `claude` → `/login` with a Pro or Max account |
| Chat | Codex CLI | `codex [--search] exec --skip-git-repo-check --ignore-user-config --ephemeral --sandbox read-only --json -o <tmpfile> [-m] [-c model_reasoning_effort=..] -`; the system prompt, `---` and the rows are sent on stdin | `codex login` → Sign in with ChatGPT |
| Gemini | **Antigravity CLI (`agy`)**, not the Gemini CLI, at the user's request | `agy -p <system + rows> --output-format stream-json --disable-slash-commands --print-timeout 20m --settings <json> [--model] [--effort]` | `agy login`; check with `agy login --status` |

### Rules in `llm.py`

- **No API keys reach the tools.** `_env()` removes these variables from each subprocess's environment, so a tool can never fall back to per-token billing:
  - `ANTHROPIC_API_KEY`, `ANTHROPIC_AUTH_TOKEN`, `CLAUDE_API_KEY`;
  - `OPENAI_API_KEY`, `CHATGPT_API_KEY`, `CHAT_API_KEY`;
  - `GEMINI_API_KEY`, `GOOGLE_API_KEY`, `GOOGLE_GENAI_USE_VERTEXAI`.
- **The tools run in an empty folder:** every call runs with `cwd=<project>/.cli_workdir/` (gitignored), so no project instructions or files are picked up. The timeout is 20 minutes per call.
- **Tools are limited to the web:**
  - Claude: only WebSearch and WebFetch.
  - Codex: its read-only sandbox.
  - Antigravity: per-run `--settings`. With web on, `read_url(*)` is allowed and `command(*)` and `write_file(*)` are denied. With web off, all URL actions are denied as well.
    - `unsandboxed(...)` is **not** a valid rule; `agy` warns about it.
    - In headless mode, actions that aren't allowed are skipped, never prompted.
- **No search limit** (the user's choice, December 2026): `_search_note()` returns nothing. The profiles have no `searches_per_row` or `sourcing_searches`, and `plan_tasks` gets `searches_per_row=None`. Quality is enforced by the source-URL rule and the low-search flag in `enrich.py` instead.
- **Codex ignores the user's own `~/.codex/config.toml`** (`--ignore-user-config`). Without it, Codex loaded the user's Playwright and Chrome DevTools MCP servers and tried shell `curl` during research. Sign-in still comes from `CODEX_HOME`.
- **Search log:** each `_ask_*` returns `usage["events"]`, one `{tool, action, target, ok, detail}` per web action. `action` is search, open page, find in page or other tool; a failed page open has e.g. `HTTP 404` in `detail`. `usage.log()` moves the events to `.cache/search_log.jsonl`, tagged with the step and a `call` id shared with the usage line. `usage.log_failure()` adds a `request failed` line when a whole request fails, e.g. on a plan quota. The 📈 Usage tab shows the log with filters and a CSV download. The API edition has no search log yet.
- **How results are read:**
  - **Claude Code** stream-json: `tool_use` blocks give each WebSearch query or WebFetch URL; the matching `tool_result` has `tool_use_result` (`code` for fetches, `results` for searches). The final `result` event gives `result`, `is_error` and `subtype`. `modelUsage` per model gives the token counts and `webSearchRequests`. `total_cost_usd` is kept as `api_equivalent_usd`; the user is not billed it.
  - **Codex** writes JSONL events. `turn.completed.usage` gives `input_tokens`, `cached_input_tokens`, `output_tokens` and `reasoning_output_tokens`. Searches are counted from `item.completed` events whose type contains "search". The answer is read from the `-o` file.
  - **Antigravity** writes stream-json with these events:
    - `init`: lists the tools, including `search_web` and the browser tools.
    - `step_update`: tool steps with `tool_name`. `search_web` and URL reads count as searches.
    - `result`: `status` is SUCCESS or ERROR, plus `response`, `error` and `usage`. Usage has `input_tokens`, `output_tokens`, `thinking_tokens` and `cache_read_tokens`.
  - `agy` has **no system-prompt flag**, so the instructions are put at the start of the prompt.
- **Model names:**
  - Claude Code takes aliases: `haiku`, `sonnet`, `opus`.
  - Antigravity puts the effort level in the model name. The user's account offers (`agy models`, December 2026):
    - `gemini-4-neon-{low,medium,high,xhigh}`
    - `gemini-4-hydrogen-{low,medium,high,xhigh}`
    - `gemini-4-carbon-{low,medium,high}`
    - `gemini-pro-orchestrator`, `-neon`, `-argon` (no level)
    - also Claude Opus/Sonnet 5.5 variants, which are not offered in the Gemini slot.

    Unknown model names exit with status ERROR. `llm.agy_models()` reads the list live (with a fixed fallback), `llm.split_level()` splits `gemini-4-neon-high` into family and level, and `llm.gemini_families()` groups them. In the sidebar the Gemini **model** box lists the families and the **Effort** box only that family's levels; `app.gemini_choice()` joins them back into the model name (a level the family lacks falls back to the nearest one), and no `--effort` flag is sent.
- **`tool_status(label)`** finds the executable (also looking in `~/.local/bin`) and reports its version. The Settings tab uses it.

### Profiles

| Profile | Claude | Chat (Codex) | Gemini (Antigravity) | Searches per firm | Sourcing searches |
|---|---|---|---|---|---|
| Economy | `haiku`, effort low | `gpt-6.2-sol`, reasoning medium | `gemini-4-hydrogen-low` | no limit | no limit |
| Balanced | `sonnet`, effort low | `gpt-6.2-sol`, reasoning medium | `gemini-4-hydrogen-medium` | no limit | no limit |
| Best quality | `opus`, effort medium | `gpt-6.3-astra`, reasoning high | `gemini-4-hydrogen-high` | no limit | no limit |

`gpt-6-luna` was replaced in December 2026: it ran 1–3 searches for 7 firms and gave generic answers.

### Other files

- **Geography:** `pipeline/geo.py`. It provides `table()`, `lookup()`, `countries()`, `fill(df)` and `unknown(df)`. The table is cached and reloaded whenever the file's modification time changes.
  - The `Country` definition in `HEADER_LIBRARY` lists every allowed country through `{countries}`.
  - The Region and Sub-region definitions say "Leave blank: filled automatically".
- **Removed from the API edition:** `claude_batch.py`, `prices.json` and the API SDKs in `requirements.txt`.

### Verified live, December 2026

The test was 3 firms on the Status & Service Lines step:

| Tool | Result | Time |
|---|---|---|
| Claude Code (haiku) | worked; 3 searches | about 21 s, run in parallel with Codex |
| Codex (gpt-6-luna) | worked, but gave almost the same service-line list for every firm, which suggests low research quality on Economy | same run |
| Antigravity (hydrogen-low) | worked; 3 `search_web` calls; 80% cache reads; specific answers for each firm | 15 s |

### Limits

- The plans have usage limits. When a run stops with a limit message, run it again later; the disk cache means it continues where it stopped.
- There is no batch discount.

---

## 10. Differences at a glance

| Area | API edition | CLI (subscription) edition |
|---|---|---|
| Model transport | Anthropic, OpenAI and Google GenAI SDKs | `claude`, `codex` and `agy` subprocesses |
| Gemini slot | Gemini API (`google-genai`) | Antigravity CLI `agy` |
| Billing | Per token plus per search | Included in the subscription plans, which have usage limits |
| Credentials | API keys in `.env` (aliases accepted) | One-time CLI logins; keys are removed from the subprocess environment |
| System prompt | A true system field, explicitly cached | Claude: `--system-prompt`. Codex and agy: put at the start of the prompt |
| Search cap | Enforced: Claude `max_uses`, OpenAI `max_tool_calls` | None (removed); source URLs are required instead |
| Batch discount | Claude Batch API panel | None |
| Cost tab | 💰 Cost: estimated dollars from `prices.json` | 📈 Usage: calls and searches; Claude's API-equivalent cost shown for reference |
| Settings tab | Key fields, model list from the API, Test | Install and login status for each tool, Test |
| Profiles | Exact API model IDs | Claude aliases; Antigravity hydrogen variants; Codex default |
| Geography module | `geography.py` (`apply_geography`, `DERIVED_COLUMNS`) | `geo.py` (`fill`, `{countries}` in the prompt, warning in the viewer) |
| Pipe spacing | As the model returned it | Normalised to `a | b` in `apply_results` |
| Extra deps | anthropic, openai, google-genai | none (just streamlit, pandas, openpyxl, dotenv) |

Everything else is shared and identical in behaviour: the UI flow, file naming, sourcing and merging, enrichment planning and caching, unify and pivots, the viewer, the 21-column rule and the prompts. **When you fix a bug in shared logic, apply it to both projects.** The two copies have already drifted once (the geography modules), so diff the shared files before porting a change:

```bash
diff -r -x .venv -x __pycache__ -x .env -x output -x .cli_workdir \
  /Users/non/projects/automated_enrichment /Users/non/projects/automated_enrichment_cli
```

---

## 11. Rules that must hold (checklist for any change)

1. **All 21 template columns, in order,** on every firm sheet in every file: model lists, the Unified List, All Candidates, stage files, the per-model sheets and blocks in Unify, and Combined Data. Extra columns go after them. Summary sheets (Pivot, Field Match Data) are exempt.
2. **Region and Sub-region come only from `geographic_hierarchy.md`.** Never ask a model for them. Countries not in the list leave both blank.
3. **File names keep the `N. <Model> <short> ... .xlsx` pattern**, so stage and model detection keeps working.
4. **Matching in Unify is exact by default** (strip only). A key column blank in every model counts as agreeing (flagged for review); a blank in only some models, or a blank Company Name, goes to Non-Matched. For every model, row counts must equal Matched plus Non-Matched.
5. **The Pivot sheet must contain real PivotTables** that open in Excel with no repair prompt.
6. **The system prompt stays static per step.** Anything that changes from batch to batch goes in the user message, or caching breaks.
7. **Never lose paid work:** keep the disk cache, keep per-task error isolation, and keep the rule that an empty answer never overwrites a filled cell.
8. **Secrets:**
   - Never print `.env` values or put keys in code, logs or commit messages.
   - In the CLI edition, keep removing API keys from the subprocess environment.
9. **Prompts are the user's.** Wording lives in `prompts/` and is edited in the ✏️ Prompts tab. Don't hard-code prompt text in Python beyond the output-format instructions.
10. **Keep the model labels stable:** `Claude`, `Gemini`, `Chat`.

---

## 12. Testing

There is no formal test suite. The project has been checked in these ways:

- **App smoke test:** `streamlit.testing.v1.AppTest.from_file("app.py").run()` must show no exceptions.
  - Set `OUTPUT_DIR` to a scratch folder when you test.
  - The app writes `OUTPUT_DIR` and `COST_PROFILE` into `.env` when sidebar values change. Afterwards, unset or restore them with `dotenv.unset_key`.
- **Unify:** build synthetic frames, call `unify()`, and check that rows add up, duplicates are flagged, and every firm sheet has all 21 columns.
- **Excel:** open a generated unified workbook in Excel and check there is no repair prompt and that refreshing the pivots keeps the layout. AppleScript automation of Excel on macOS is fragile; see the project history.
- **Model layer without spending anything:**
  - Monkey-patch `pipeline.llm.ask` to return canned `Reply` objects. This tests planning, caching, the warm-up wave, JSON repair and the usage log.
  - For the CLI edition, put a fake executable named `claude`, `codex` or `agy` earlier on `PATH` that prints the documented JSON.
- **Live checks:** keep them tiny, e.g. 3 firms and the Economy profile. API runs cost real money; CLI runs use up plan limits.

---

## 13. Open items and ideas

- Batch or Flex discounts for OpenAI and Gemini in the API edition were not built, because those accounts couldn't be tested.
- Codex quality on Economy looks generic. Consider Balanced or a stronger Codex model for the ChatGPT slot.
- `geographic_hierarchy.md` is missing some countries (e.g. the Baltic states) and spells "Liechenstein" without the second "t". Aliases map "Liechtenstein" to the list's spelling.
- The prices in `prompts/prices.json` came from third-party pages. Check them against the providers' own pricing pages.
- The two editions could share one codebase with a "Run via: API / CLI" switch for each model. For now they are separate copies, as the user asked.

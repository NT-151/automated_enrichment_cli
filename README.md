# Provider Research Pipeline — subscription edition

Same app as `automated_enrichment`, but the models run through their official command-line tools,
signed in with your **subscriptions** instead of pay-per-token API keys:

| Model | Tool | Sign in once (in Terminal) |
|---|---|---|
| Claude | Claude Code (`claude -p`) | `claude` → `/login` → your Claude Pro/Max account |
| ChatGPT | Codex CLI (`codex exec`) | `codex login` → Sign in with ChatGPT |
| Gemini | Antigravity CLI (`agy -p`) | install: `curl -fsSL https://antigravity.google/cli/install.sh \| bash`, then `agy login` |

Start with `./run.sh`. ⚙ Settings shows whether each tool is installed and has a **Test** button.

Notes
- API-key variables are removed from each tool's environment, so they can't fall back to API billing.
- Antigravity runs with per-run rules: web pages may be read; shell commands and file writes are denied.
- Each tool runs in an empty `.cli_workdir/` folder with only web search/fetch allowed (Codex in its read-only sandbox).
- Plans have usage limits. If a run stops with a limit message, wait and press Research again:
  finished requests are kept on disk, so it continues where it stopped.
- "Max web searches" is passed to the tools as an instruction, not a hard cap.
- No Batch API here (that is an API-only discount).

## Segments
Pick an **Asset class** (Private Credit, Private Equity, Real Estate, Infrastructure) and a
**Service provider type** (14 types) in the sidebar. Files are saved to
`<output folder>/<Asset class>/<Service provider type>/`.

## Steps
1. **Source lists**: your sourcing prompt goes to all three models. This saves `1. Claude <Type> Sourcing.xlsx`
   (and the Gemini and Chat versions) plus `1. Unified <Type> List.xlsx`, which holds the firms named by all 3.
   Names are matched on trading OR legal name, ignoring Ltd/LLP/Inc etc. The *All Candidates* sheet shows the near-misses.
2. **Enrich & verify**: choose a step:
   - Status & Service Lines
   - Location
   - Profile
   - Verification (Decision = True/False/Unsure)
   - Custom columns

   Each model researches its own file and saves `N. <Model> <Type> <Label> Filled.xlsx`. Only the step's columns are changed.
3. **Unify**: saves `N. Unified Enriched data.xlsx` with these sheets:
   - Claude, Gemini, Chat: copies of the three input files.
   - Matched and Non-Matched: three side-by-side blocks, with duplicate and incomplete keys flagged.
   - Combined Data and Field Match Data: the data the pivots are built from.
   - Pivot: real Excel PivotTables. They show match rate by column (all three models, and each pair of models), plus rows by source × match status with a row-count check.

All files use the 21-column template (`pipeline/config.py`). Each file's step and model come from its name,
so files you edit by hand or drop into the folder are picked up.

## Editing prompts
Edit them in the **✏️ Prompts** tab, or in `prompts/`:
- `sourcing.md`
- `status_service_lines.md`
- `verification.md`
- `generic_enrichment.md`
- `sources.md`
- `definitions.json`: the definition and example service lines for each provider type, and the strategies for each asset class.

## SharePoint
Set **Output folder** to a SharePoint library that is synced through OneDrive (it appears under `~/Library/CloudStorage/`).
Every saved file then uploads automatically.


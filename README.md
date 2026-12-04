# Gridsmith Studio

**An experimental, 100% offline Excel cleanup prototype for Windows.**

> [!WARNING]
> **Status: experimental and partially working.** This is a personal prototype, not a finished or production-ready tool. Some engines work on the bundled demo and simple real spreadsheets; other paths are incomplete, unreliable, or outright broken. Expect bugs, wrong repairs, and possible crashes. Always work on a copy and keep a backup of the original file.

Gridsmith Studio is an unfinished attempt to repair formulas, clean messy sheets, flag outliers, score data health, and export a new workbook. Some of that works; some of it only partially works. The core engines are designed to run locally, with no API key, internet connection, or telemetry required. An optional BYOK AI plugin adds a sidebar chat and other AI helpers, but those features are experimental too and sometimes fail or return unusable answers.

---

## What it tries to do (and does not always get right)

The table below describes intended behavior, not proven features. Most of it is exercised by the bundled demo workbook. Complex real-world files are much less predictable.

| Engine | Intended capability |
| --- | --- |
| Formula Doctor | Detects syntax typos, unclosed parentheses, mismatched quotes, broken references, off-by-one ranges, unknown functions, dangling references, circular-reference cycles, and hardcoded overrides. Wraps risky formulas in `IFERROR`, expands short aggregate ranges, restores hardcoded cells, and can flatten formulas to cached values. |
| Deep Cleaner | Promotes headers, unmerges and fills merged bands without spraying an ID across unrelated columns, removes ghost rows/columns, repeated header rows, and TOTAL/SUBTOTAL traps, realigns one- and two-column shifted records as whole rows, repairs invisible characters and mojibake, normalizes dates (including Excel serials, relative dates, impossible calendar dates, and ambiguous D/M/Y) without date-parsing ID/code/score columns, currencies/units/emails/phones/names, strips null tokens and live DDE/formula payloads, coerces spelled numbers, deduplicates exact and fuzzy matches, and audits IQR / modified Z-score / negative / duplicate-ID anomalies. |
| Analyzer | Computes a weighted Data Health Score, before/after deltas, a missing-cell map, outlier breakdown, prioritized review list, and executive narrative. |
| Exporter | Produces a styled `.xlsx`. The default export includes cleaned data plus `Executive_Summary`, `Formula_Audit`, `Cleanup_Audit`, and optional pivots, so changes stay visible. **Client-ready mode** is opt-in and writes only cleaned data tabs. Source hidden/very-hidden tab visibility is preserved. Includes filters, frozen headers, column widths, live formulas, and outlier highlighting. |
| Optional AI | Google Gemini, Groq, OpenRouter, OpenAI, or any OpenAI-compatible endpoint (Ollama, LM Studio, DeepSeek). Keys are encrypted with Windows DPAPI. Disabled by default. |

---

## Advanced analysis and deterministic rules

Beyond the baseline cleaner, Gridsmith now carries six advanced groups. Each is surfaced in the UI status line, in the exported audit tabs, and in a deterministic rules pack. All six are offline and run inside the normal **RUN DEEP CLEAN** pass.

| Group | What it does | Where to see it |
| --- | --- | --- |
| Formula AST and symbolic audit | Parses formulas into an AST instead of regex-only checks. Flags symbolic contradictions (for example `=N7=O7` when the units disagree), constant dead branches such as `=IF(1=1,1,2)`, cross-row jumps, division by zero, and precision loss above `1e15` / `2^53`. Detects 1-, 2-, and 3-cell circular chains plus a blast-radius count. When a shifted row is realigned, same-row relative references are rewritten by the column offset, while absolute references are left alone. | `Formula_Symbolic`, `Formula_Audit` |
| Layout and zone detection | Finds stacked tables, side-by-side tables, and transposed matrices. Column boundaries are computed per row band, so a blank spacer column splits side-by-side blocks instead of merging them. An optional normalized/unpivot view turns wide period columns into `Metric` / `Period` / `Value` rows. | `Table_Zones`, `Normalized_View` (opt-in checkbox) |
| Multi-signal entity resolution | Links rows and sheets on normalized email/handle, phone digits, tax/account/entity IDs, exact identifiers, and name tokens across Latin, Bengali, Arabic, and CJK scripts. Matching is conflict-aware: clean groups can merge, while conflicting dates, amounts, names, or IDs are quarantined for review instead of silently overwritten. `1.5 kg` and `1500 g` are treated as equivalent quantities. | `Entity_Matches` |
| Locale-aware dates | Scores DMY vs MDY evidence per column, honours ISO/regional metadata, records confidence for genuinely ambiguous dates, and applies a 2-digit-year pivot (default 1950). Numeric IDs, codes, risk scores, and leading-zero values stay text/numeric and are not date-parsed. The Excel/Lotus `1900-02-29` serial-60 artifact is refused and warned about rather than invented. | `Locale_Evidence` |
| Subtotal, precision, and hidden-sheet forensics | Detects subtotal/grand-total double counting, protects leading zeros and high-precision numbers, and scans both `hidden` and `veryHidden` sheets for DDE payloads, command injection, external links, hardcodes, and circular loops. The scanner never changes sheet visibility. | `Forensics`, `Cleanup_Audit` |
| Rules pack, replay, and proposal guard | Writes a canonical `rules.json` sidecar alongside the workbook: sorted keys, no timestamps, SHA-256 over the canonical body, plus a deterministic cell-level diff and diff hash. Replay refuses a tampered pack and reproduces the same cleaning path. BYOK proposals are accepted only for flagged low-confidence/ambiguous cells; deterministic security, schema, and audit rules remain authoritative. | `Rules`, `Change_Diff`, `<workbook>.rules.json` |

### Headless CI usage

The same engines are available without the UI:

```powershell
# Clean a workbook and emit the rules pack sidecar.
python gridsmith_cli.py clean input.xlsx -o cleaned.xlsx

# Client-ready data-only export (no audit tabs, no rules sidecar).
python gridsmith_cli.py clean input.xlsx -o client.xlsx --client-ready

# Include the normalized/unpivot view.
python gridsmith_cli.py clean input.xlsx -o cleaned.xlsx --unpivot

# Replay a hashed pack and verify zero drift.
python gridsmith_cli.py replay input.xlsx --rules cleaned.rules.json -o replayed.xlsx

# Write a deterministic cell-level diff between two workbooks.
python gridsmith_cli.py diff before.xlsx after.xlsx -o changes.json
```

The exporter writes `<stem>.rules.json` in full-audit mode. Treat that file as the CI contract: keep it with the source, replay it instead of re-tuning heuristics, and fail the job if the SHA-256 check or replay validation fails.

**Client-ready mode is opt-in.** It writes only cleaned data tabs, omits the audit tabs, and does not write the rules sidecar. Full exports keep `Executive_Summary`, `Formula_Audit`, `Cleanup_Audit`, `Table_Zones`, `Normalized_View`, `Locale_Evidence`, `Entity_Matches`, `Forensics`, `Formula_Symbolic`, `Rules`, and `Change_Diff` visible.

---

## Two ways to run it

1. **Direct EXE (recommended):** download `Gridsmith_Studio.exe` from the [latest GitHub release](https://github.com/jawadCircuit/gridsmith-studio/releases/latest) and double-click it. No Python, no git, no install, no administrator rights. The one-file bundle unpacks to a local `.cache\runtime` folder on first launch, so temporary files never fill the C: drive.
2. **From source / git clone:** follow the setup below, then launch with `python main.py`.

> The EXE is unsigned and the project is experimental. Windows SmartScreen may warn; only run the file if its SHA-256 matches the checksum published on the release page.

To build the EXE yourself after cloning, run `build_exe.ps1`; it writes `dist\Gridsmith_Studio.exe`.

---

## System requirements

- Windows 10 or 11 (64-bit)
- Python **3.12** for the source install (the packaged EXE has no Python requirement)
- Microsoft Excel is **not** required to clean files; Excel or LibreOffice is only needed to view the exported workbook
- ~1.5 GB free disk space for the virtual environment and build

---

## Setup from source (step by step)

1. **Install Python 3.12 x64** from [python.org](https://www.python.org/downloads/) and tick *Add python.exe to PATH*.
2. **Open PowerShell** and clone the repo onto the drive you want to use (this guide uses `D:\Gridsmith-Studio`):

   ```powershell
   git clone https://github.com/jawadCircuit/gridsmith-studio.git Gridsmith-Studio
   cd Gridsmith-Studio
   ```

3. **Create and activate a virtual environment:**

   ```powershell
   py -3.12 -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   If PowerShell refuses to activate, run `Set-ExecutionPolicy -Scope Process Bypass` once in that window.

4. **Point temp and pip cache at the same drive** (this matters on small C: drives):

   ```powershell
   $env:TEMP = "D:\Gridsmith-Studio\.cache\tmp"
   $env:TMP = $env:TEMP
   $env:PIP_CACHE_DIR = "D:\Gridsmith-Studio\.pip-cache"
   New-Item -ItemType Directory -Force $env:TEMP, $env:PIP_CACHE_DIR | Out-Null
   ```

5. **Install pinned dependencies:**

   ```powershell
   python -m pip install --upgrade pip
   python -m pip install -r requirements.txt
   ```

6. **Launch the app:**

   ```powershell
   python main.py
   ```

7. Click **Generate Nightmare Demo**, then **RUN DEEP CLEAN** to populate every tab and engine.

---

## Using the app

1. **Load:** drag an `.xlsx` / `.xlsm` onto the drop zone, or click the zone to browse. Clicking always works even if another app is holding the drag-and-drop channel.
2. **Choose sheets:** visible, non-empty sheets are selected by default. Hidden sheets and empty tabs are detected and left unticked; tick them only if you deliberately want them processed. Use the per-sheet dropdown on the Diff Grid tab to review each sheet.
3. **Pick intensity:**
   - **Safe** - conservative repairs and exact dedupe only.
   - **Balanced** - recommended; fuzzy dedupe, date/currency normalization, outlier flags.
   - **Aggressive** - maximum normalization and near-duplicate clustering. Review the audit before you ship the file.
4. **Formula policy:** keep live formulas (default) or flatten to cached values. Restore hardcoded formula cells only when you explicitly opt in.
5. **Date order:** keep **Auto (day first)** for 10/02/2026 -> 2026-02-10, or force **Month first** for US-style sources. The choice applies to ambiguous slash dates only; ISO dates and Excel serials are unaffected.
6. Press **RUN DEEP CLEAN** in the always-visible action bar (the same button is repeated at the bottom of the sidebar), then review:
   - **Diff Grid** - health cards plus before/after rows with teal edits and amber outlier flags.
   - **Formula Audit** - every formula, issue, repair, and hardcoded override, with per-sheet filtering.
   - **Charts & Insights** - health delta, largest blank columns, executive readout, outlier methods.
   - **One-Click Upgrades** - split full names/addresses, inject a live `SUM` row, add pivot tabs.
7. **EXPORT** writes a new `.xlsx`. By default it includes all cleaned data tabs plus **Executive_Summary**, **Formula_Audit**, **Cleanup_Audit**, and optional pivots, so you can always see what changed. Tick **Omit audit tabs (client-ready file)** only when you want a data-only workbook to send straight to a client. Hidden source tabs stay hidden, and your original file is never modified.

### Safeguards and limits (not guarantees)

- Outliers are **intended** to be flagged rather than deleted. Duplicate removal depends on the active intensity policy and can still remove something you wanted to keep.
- Large workbooks are attempted on worker threads with progress updates. This reduces UI freezes but does not prevent every hang or crash. The bundled stress workbook used to hang the app, and it is still only lightly tested.
- The current code attempts hard safety caps: sheets beyond 150,000 rows, 200 columns, or 3 million cells are refused, and files that appear not to fit in available RAM are refused up front. Memory detection is best-effort, not a hard guarantee.
- The cleaner works on an in-memory copy and the exporter writes a new `.xlsx`. The original file should not be modified, but verify that yourself before relying on it.
- No telemetry or remote logging is intentionally included. If you enable the optional AI plugin, prompts are sent to the provider you configured.
- The repository now has a focused regression suite in tests/ for the advanced groups (AST findings, shift rewrites, zones, locale evidence, entities, forensics, rules replay, proposal guard), but there is still no formal correctness guarantee. Some paths are only wired up far enough to work on the demo workbook.

## Known limitations

- Header detection is heuristic. Multi-row corporate headers, merged title banners, and irregular layouts can be detected incorrectly or only partially.
- Formula repair is best-effort. It can change calculation meaning, and cached-value flattening can lose live formulas.
- Some engines and AI tools are incomplete or unreliable on real files, despite working on the demo workbook.
- AI features depend on external providers. Models get retired, endpoints change, and responses can be empty, malformed, or unhelpful.
- The app is Windows-only and tied to the pinned Python 3.12 stack in this repository.
- It is not production-ready, not audited, and has no support or warranty.

---

## Optional BYOK AI plugin

The plugin is **off by default** and is not imported by the cleaning engines. To enable it:

1. Click the **AI: OFF** pill in the top-right corner, or **AI SETUP** on the **ASK AI** sidebar tab.
2. Choose a provider card. Base URL and model are filled in for you, so most people never touch **Advanced settings**:

   | Provider | Default endpoint | Default model |
   | --- | --- | --- |
   | Gemini | `https://generativelanguage.googleapis.com/v1beta/openai/` | `gemini-2.5-flash` |
   | Groq | `https://api.groq.com/openai/v1` | `qwen/qwen3.8-27b` |
   | OpenRouter | `https://openrouter.ai/api/v1` | `openai/gpt-4o-mini` |
   | OpenAI | `https://api.openai.com/v1` | `gpt-4o-mini` |
   | Custom | `http://localhost:11434/v1` | `llama3.2` |

3. Paste one API key. It is encrypted with Windows DPAPI before being written to `config.json` next to the app. The plaintext key is never logged or transmitted anywhere except to the provider you chose.
4. Press **SAVE & TEST**. The chip turns **CONNECTED** when the key works. The key can be removed at any time.

### Sidebar chat

Open the **ASK AI** tab and type a question. The assistant is intended to be workbook-aware whenever context is available, though the AI output itself is still experimental. A context card above the chat shows the text it will receive:

- Before a clean it receives file name, size, every sheet with row/column counts, and a few raw preview rows, so it recognises headers and layout immediately.
- After a clean it also receives the health delta, changed-cell count, priority issues, per-sheet headers, sample rows, structural notes, recent cell fixes, the formula audit, and the **Column Risk Radar**.
- **VIEW** opens the exact text that will be sent. **COPY CONTEXT** puts it on the clipboard.

The context is capped at 14,000 characters and is labelled as trusted application data, which reduces but does not eliminate prompt-injection risk. The workbook file itself is not uploaded by Gridsmith. Two one-click prompts are built in: **Summarize** and **Fix order**.

### AI tools

The **AI TOOLS** menu in the chat panel attempts the remaining features. Treat all of these as experimental:

- **AI Clean-Up Plan** - sends a compact column profile (headers, dtypes, blanks, a few sample values) and receives a short whitelisted plan: normalize category values, fill blanks, trim invisible characters, change case, or replace values. You preview every action and nothing changes until you press Apply.
- **Build New Worksheet from Prompt** - drafts a brand-new sheet from a plain-English brief (3-8 columns, 5-25 rows, optional `=` formulas), shows a preview, then runs the offline cleaner on the approved draft and adds it to the export.
- **Find Bugs with AI** - sends the deterministic audit evidence (formula issues, hardcoded cells, structural counts, outlier samples) and returns a read-only BUGS / RISKS / FIX ORDER report. It never edits cells.
- **Generate Executive Briefing** - adds a plain-English summary under Charts & Insights.
- **Standardize Category** - sends only the selected column values and asks for confirmation before applying the mapping.
- **Generate Formula from Plain English** - describes what you want, returns an Excel formula, and copies it to the clipboard.

Custom/local endpoints (Ollama, LM Studio, vLLM) may not need a key; the Local / Custom provider accepts a blank key. Every AI feature is optional; the cleaner, formulas, auditing, and export remain fully offline.

---

## Build the standalone EXE

From the project root in the activated venv:

```powershell
.\build_exe.ps1
```

Or double-click `build_exe.bat`. The script forces temp, matplotlib cache, and the PyInstaller cache onto the project drive, then runs:

```powershell
python -m PyInstaller --noconfirm --clean Gridsmith_Studio.spec
```

Output:

```
D:\Gridsmith-Studio\dist\Gridsmith_Studio.exe
```

Logs are written to `build_log.txt` and `build_error.txt` in the project root.

### Build troubleshooting

- **No space on C:** - the script already redirects `TEMP`, `TMP`, `MPLCONFIGDIR`, and `PYINSTALLER_CONFIG_DIR` to `build\` and `.pip-cache\` inside the project.
- **EXE exits immediately on a full C: drive** - the one-file runtime unpacks to `D:\Gridsmith-Studio\.cache\runtime`, never to C:. Keep that folder on the D: drive and leave ~500 MB free. The `_MEIxxxx` subfolder is removed when the app exits normally.
- **Antivirus blocks the EXE** - allow-list `dist\Gridsmith_Studio.exe`; unsigned one-file PyInstaller executables are sometimes flagged heuristically.
- **`tkdnd` missing at runtime** - rebuild; the spec uses `collect_all("tkinterdnd2")` so the native `tkdnd` folder ships with the app.
- **`Client.__init__() got an unexpected keyword argument 'proxies'`** - an incompatible `httpx` version. Install the pinned set: `python -m pip install -r requirements.txt`. The pin is `httpx==0.27.2` (OpenAI SDK 1.54 does not support httpx 0.28+).
- **`ModuleNotFoundError: formulas` / `xlcalculator`** - optional engines; they are not required by the shipped spec. Only `requirements.txt` packages are needed.

---

## Project layout

```
Gridsmith-Studio/
  main.py                  CustomTkinter UI and orchestration
  formula_doctor.py        Formula audit and repair engine
  deep_cleaner.py          Structural + content cleaning engine
  analyzer.py              Health scoring and insights
  ai_plugin.py             Optional BYOK plugin (isolated, opt-in)
  exporter.py              Styled multi-tab XLSX writer
  sample_generator.py      Nightmare_Audit_Demo.xlsx generator
  gridsmith_cli.py         Headless clean / replay / diff runner
  tests/                   Regression tests for the advanced groups
  requirements.txt         Pinned Python 3.12 dependencies
  Gridsmith_Studio.spec PyInstaller one-file build
  build_exe.ps1            Reproducible build script
  build_exe.bat            Double-click build wrapper
  assets/                  App icon (ICO + PNG)
  Nightmare_Audit_Demo.xlsx Demo workbook
  dist/Gridsmith_Studio.exe Standalone application
```

---

## Basic smoke test (not a correctness test)

These commands catch syntax errors and start the UI. They do not prove that any repair is correct.

```powershell
python -m py_compile main.py formula_doctor.py deep_cleaner.py analyzer.py ai_plugin.py exporter.py sample_generator.py advanced_engine.py formula_ast.py gridsmith_cli.py
python -m unittest discover -s tests -v
python sample_generator.py
python main.py
```

1. Load `Nightmare_Audit_Demo.xlsx` (on a copy, not on real data).
2. Run **Balanced** with formulas preserved.
3. See whether the tabs populate and whether the health score moves. The score moving is not evidence that the output is correct.
4. Export and open the `.xlsx`; check `Cleaned_Data`, `Executive_Summary`, `Formula_Audit`, and `Cleanup_Audit` by hand.

This smoke test passes on the bundled demo in the current checkout. Real files are where the rough edges show up.

---

Built as a personal experiment in offline Excel cleanup. Use it on copies, expect rough edges, and do not trust it with important data without checking the output yourself.

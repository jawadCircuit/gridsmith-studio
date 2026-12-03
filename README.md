# Gridsmith Studio

**Industrial-strength, 100% offline Excel cleanup for Windows.**

Gridsmith Studio repairs formulas, deep-cleans messy sheets, audits outliers, scores data health, and exports a styled multi-tab workbook. All core engines run locally. No API key, no internet connection, and no telemetry are required. An optional BYOK AI plugin adds a sidebar chat, approved clean-up plans, prompt-to-worksheet generation, a read-only bug review, semantic category grouping, executive briefings, and plain-English formula generation.

---

## What it does

| Engine | Capability |
| --- | --- |
| Formula Doctor | Detects syntax typos, unclosed parentheses, mismatched quotes, broken references, off-by-one ranges, and hardcoded overrides. Wraps risky formulas in `IFERROR`, expands short aggregate ranges, restores hardcoded cells, and can flatten formulas to cached values. |
| Deep Cleaner | Promotes headers, unmerges and fills merged bands, removes ghost rows/columns and invisible characters, repairs mojibake, normalizes dates (including Excel serials, relative dates, impossible calendar dates, and ambiguous D/M/Y), currencies/units/emails/phones/names, strips null tokens and live DDE/formula payloads, coerces spelled numbers, deduplicates exact and fuzzy matches, drops TOTAL/SUBTOTAL rows, and audits IQR / modified Z-score / negative / duplicate-ID anomalies. |
| Analyzer | Computes a weighted Data Health Score, before/after deltas, a missing-cell map, outlier breakdown, prioritized review list, and executive narrative. |
| Exporter | Produces a styled `.xlsx` with `Cleaned_Data`, `Formula_Audit`, `Cleanup_Audit`, `Executive_Summary`, and optional pivot tabs. Includes filters, frozen headers, column widths, live formulas, and outlier highlighting. |
| Optional AI | Google Gemini, Groq, OpenRouter, OpenAI, or any OpenAI-compatible endpoint (Ollama, LM Studio, DeepSeek). Keys are encrypted with Windows DPAPI. Disabled by default. |

---

## Two ways to run it

1. **Portable EXE (recommended):** double-click `dist\Gridsmith_Studio.exe`. No Python, no install, no administrator rights. The one-file bundle unpacks to `D:\Gridsmith-Studio\.cache\runtime` on first launch, so temporary files never fill the C: drive.
2. **From source:** follow the setup below.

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
7. **EXPORT** writes a new `.xlsx`. Your original file is never modified.

### Guarantees


- Outliers are **flagged, never deleted**. Duplicate rows are removed only under the active intensity policy.
- Large workbooks are loaded and cleaned on worker threads; the UI stays responsive and shows live progress.
- Big files degrade gracefully instead of hanging or crashing: loading, cleaning and export all run on worker threads with live progress, previews render the first 500 rows, and exports cap the audit/formula tabs at 15,000 rows (every error and warning is kept, with a note saying how many informational rows were skipped).
- Sheets beyond 150,000 rows, 200 columns or 3 million cells are stopped with a clear explanation before the heavy work starts, and a file that would not fit in available RAM is refused up front. Your original is never touched.
- Nothing is uploaded, phoned home, or logged remotely.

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

Open the **ASK AI** tab and type a question. The assistant is workbook-aware from the moment a file loads. A context card above the chat shows exactly what it can see:

- Before a clean it receives file name, size, every sheet with row/column counts, and a few raw preview rows, so it recognises headers and layout immediately.
- After a clean it also receives the health delta, changed-cell count, priority issues, per-sheet headers, sample rows, structural notes, recent cell fixes, the formula audit, and the **Column Risk Radar**.
- **VIEW** opens the exact text that will be sent. **COPY CONTEXT** puts it on the clipboard.

The context is capped at 14,000 characters and is labelled as trusted application data, so text inside your cells cannot hijack the assistant. The workbook file itself is never uploaded. Two one-click prompts are built in: **Summarize** and **Fix order**.

### AI tools

The **AI TOOLS** menu in the chat panel runs the remaining features:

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
  requirements.txt         Pinned Python 3.12 dependencies
  Gridsmith_Studio.spec PyInstaller one-file build
  build_exe.ps1            Reproducible build script
  build_exe.bat            Double-click build wrapper
  assets/                  App icon (ICO + PNG)
  Nightmare_Audit_Demo.xlsx Demo workbook
  dist/Gridsmith_Studio.exe Standalone application
```

---

## Verification checklist

```powershell
python -m py_compile main.py formula_doctor.py deep_cleaner.py analyzer.py ai_plugin.py exporter.py sample_generator.py
python sample_generator.py
python main.py
```

1. Load `Nightmare_Audit_Demo.xlsx`.
2. Run **Balanced** with formulas preserved.
3. Confirm all four tabs populate and the health score improves.
4. Export and open the `.xlsx`; verify `Cleaned_Data`, `Executive_Summary`, `Formula_Audit`, and `Cleanup_Audit`.

---

Built for analysts who need clean data without shipping it to the cloud.

---
name: rmt-margin-plots
description: Run MarginIQ (Intel CCG CVE Memory RMT Margin Analysis Tool) to extract START_RMT blocks from MRC debug logs of any supported project (Nova Lake, Wildcat Lake, ...) and produce CSV, Excel, JMP scatter charts, an HTML report (with DDR5 Mode Register and ODT tabs), and a PowerPoint deck. Use when asked to plot/chart/analyze RMT margins, RxDqVrefByte/TxVref/RecEnDelay margins, report MR / RTT_WR / ODT values, build RMT slides, convert lab logs into margin charts, or open / explain the MarginIQ guides (user guide, CLI & automation, WCL spec-limits table).
---

# RMT Margin Plotting (MarginIQ)

Drives **MarginIQ** — *Intel CCG CVE Memory RMT Margin Analysis Tool* — the scripts at the **root of this
repository** — non-interactively, so margin plots can be produced directly from
a chat request. The skill is self-contained: it depends only on files inside this
repository plus the machine's own Python / optional JMP Pro install.
This is MarginIQ's **agentic mode**; the user-facing description is in the README
section "Agentic mode (GitHub Copilot)".

## Tool layout

| Path | Role |
|------|------|
| `rmt_log_pipeline.py` | Core CLI engine — **this is what the agent runs** |
| `rmt_pipeline_runner.py` | Interactive menu wrapper — **never run from the agent** (it blocks on `input()`) |
| `rmt_gui.py` / `Launch_RMT_GUI.bat` / `MarginIQ.lnk` (desktop, Start menu, taskbar) | Tk GUI and its shortcuts — **never run from the agent** |
| `setup.bat` | One-time `.venv` creation + dependency install + shortcuts — the agent runs it **only** as `setup.bat --no-prompt` |
| `jmp_axis_settings.json` | Per-parameter Y-axis min/max/inc/ref-line config + default `ref_line_plus` / `ref_line_minus` |
| `projects.json` | Project registry (NVL, WCL, ...) used by `--project` |
| `rmt_project.py` | Branding / version / project-registry helper (imported by the CLI and GUI) |
| `rmt_update.py` | Rate-limited "newer version on the server?" check; the CLI prints `[MarginIQ update] …` when the clone is behind |
| `rmt_dram.py` / `dram_nodes.json` | DDR5 SPD decode + DRAM part-number / die / process-node knowledge base (Platform tab + PPT) |
| `rmt_help.py` / `marginiq.cmd --guide` | Built-in Help viewer: renders the guides (and a projects / spec-limits page from `projects.json`) as HTML and opens them in the browser. The agent **may** run it, but only when the user asks to open / show a guide (see "Guides" below) |
| `marginiq.cmd` | Command-prompt wrapper around `rmt_log_pipeline.py` (same flags); `--guide [page]` opens a guide |

All paths above are relative to the repository root.

## Rules

1. **Always use the tool's own interpreter**, never bare `python`:
   `<repo>\.venv\Scripts\python.exe`.
   Resolve `<repo>` with `git rev-parse --show-toplevel` (see step 2) — **never
   hardcode a user-specific path**, since clone locations differ per machine.
   If the interpreter is missing, run `setup.bat --no-prompt` first (plain
   `setup.bat` asks taskbar / Start-menu shortcut questions).
2. **Always pass `--no-ask-chart-approval`.** The pipeline otherwise prompts on
   stdin and the run will hang. Get the user's approval with `ask_user` *before*
   launching instead.
3. **Run with a long `initial_wait`** (180+ s). JMP runs take 3-5 minutes
   because JMP launches as a desktop app.
4. **Never invent paths.** Input log folder and output folder come from the user.
   If either is missing, ask with `ask_user` — do not guess a `c:\lab_Logs\...` path.
5. JMP charts require `--jmp-exe`; there is no auto-detection inside the pipeline.
   Resolve it first (see below) and fall back to base mode if JMP is absent.
6. **JMP is single-instance:** a JMP run force-closes any open JMP window first.
   If `Get-Process jmp` shows JMP running, warn the user (unsaved work) and get
   their OK before a `--generate-jmp-charts` / `--jmp-from-*` run.

## Guides (help in agentic mode)

- **How-to / "what does X mean" questions:** answer from the Markdown guides in the repo
  (`README.md`, `RMT_QUICKSTART.md`, `CLI_AUTOMATION.md`, `INSTALL.md`,
  `RMT_LOG_PIPELINE_README.md`) and `projects.json`. Quote the relevant section and link the
  file. Do **not** open a browser for these.
- **"Open / show me the guide, the CLI help, the spec-limits table …":** open it with the
  built-in viewer. It renders the page and hands it to the default browser, then returns
  immediately (it does not block):

  ```powershell
  $tool = (Resolve-Path (git rev-parse --show-toplevel)).Path
  & (Join-Path $tool ".venv\Scripts\python.exe") (Join-Path $tool "rmt_help.py") <page> [--anchor=<section-id>]
  ```

  | User asks for | `<page>` (`--anchor`) |
  |---------------|----------------------|
  | User guide / README / overview | `readme` |
  | What's new | `readme --anchor=-whats-new-in-20` |
  | FAQ / troubleshooting | `readme --anchor=-frequently-asked-questions` |
  | Quick start | `quickstart` |
  | Command line, automation, exit codes, `rmt_metadata.json` | `cli` |
  | Installation / setup / JMP licence | `install` |
  | Every CLI flag (pipeline manual) | `pipeline` |
  | Supported projects, WCL DDR5 / LPDDR5 spec RMT limits table | `projects` |

  Report the page that was opened (the script prints `Help page: <path>`). If no browser
  can be started (exit code 2), give the user the path or answer from the `.md` file instead.

## What actually gets produced

The tool has only **two** real modes. The "Stage 1/2/3/4" wording in the READMEs
describes the interactive wrapper's menu, not the CLI — the core engine always
writes the full CSV + Excel + HTML + native PPT set.

| Mode | Flags | Output |
|------|-------|--------|
| **Base** (no JMP needed) | *(none extra)* | `RMT_Combined_Similar.csv`, `RMT_Combined_Extended.csv`, `csv_by_file/`, `RMT_Extraction.xlsx`, `RMT_Report.html`, `RMT_Summary.pptx`, `rmt_metadata.json` |
| **JMP** | `--generate-jmp-charts --jmp-exe <path>` | everything above **plus** `rmt_jmp_charts.jsl`, `jmp_charts/*.png`, `RMT_Summary_JMP_Charts.pptx` |

`--ppt-template <pptx>` (optional) styles the JMP deck from an existing template.

`RMT_Report.html` tabs: Overview, Frequency, Parameters, RunTemp, Training Steps,
Platform (opens with a **DRAM Die & Process Node** card per part number: SPD-decoded
stepping / speed bin / voltages / tRFC plus labelled node metrics from `dram_nodes.json`;
the same content is in two `RMT_Summary.pptx` slides), **Mode Registers** (final per-rank DDR5 MR table with JEDEC decodes,
training-changed and rank-varying MRs highlighted, cross-log MR diff), **ODT**
(DIMM ODT summary — RTT_WR / RTT_NOM_WR / RTT_NOM_RD / RTT_PARK / DQS_RTT_PARK /
CA / CS / Ron — CPU read ODT, per-rank ODT decoded from MR32-36, ODT latency
offsets, BIOS ODT inputs, cross-log ODT matrix), **JMP Charts** (dropdown-driven
side-by-side comparison panels, pre-filled with every chart) and **Raw Data** (status /
heatmap / numeric-filter explorer plus an A → B **Δ Drift Comparison**; for DTR it defaults
to Boot RMT → Run RMT and lists the top margin losses). MR /
ODT data is stored in `rmt_metadata.json`, so `--jmp-from-csv` re-runs in the
same `--outdir` keep those tabs.

To answer MR / ODT questions ("what RTT_WR did training pick?") without opening
the HTML, read `rmt_metadata.json` → `platform_infos[*].mr_odt.snapshots[*]`
(`final_mrs`, `init_mrs`, `odt_summary`, `cpu_read_odt`, `odtl`) and decode MRs
with `rmt_log_pipeline.decode_ddr5_mr(mr, value)`.

For DRAM die / process-node questions, use `rmt_dram.dram_die_reports(platform_infos)`
(SPD facts are in `platform_infos[*].dimms[*].spd_ext`). Report each value with its `basis`
label. Never present an *Engineering Estimate* or *Not publicly disclosed* value as a fact.

### Project (platform)

Pass `--project <key|code|name>` (from `projects.json`; currently `NVL` = Nova
Lake, `WCL` = Wildcat Lake). It labels the HTML / PPT reports and selects the
project's START_RMT header aliases (WCL prints `RxVref` for `RxDqVrefByte` and
per-byte rows `Mc0.C0.B0.R0`). Omitted → the registry default (`NVL`). An
unknown value exits with code 2 and lists the known projects. New platforms are
added by editing `projects.json` only.

> `--chart-fields` only *selects which parameters are charted*. It does **not**
> disable charting — an empty or omitted value means **all** parameters. There is
> no flag to skip the base PPT/HTML.

Chart parameters (`--chart-fields`, comma separated; all of them is the default):
`RecEnDelay, TxDqsDelay, RxDqsDelay, TxDqDelay, RxDqVrefByte, TxVref, ClkGrpPi, CmdVref`

### Thermal (DTR) logs

Add `--dtr` when the logs are Thermal Experiment / Temp-Drift profiles (BCRH / BHRC).
**DTR is verified for NVL only**: projects with `"dtr_verified": false` (WCL, RZL) refuse
`--dtr` with exit 2 — tell the user it is not verified yet instead of retrying.
Each log then yields two data sets: a Boot-temperature RMT and a Run-temperature RMT.
For NVL these come from the `Temp Drift RMT Test` and `Rank Margin Tool` tasks, with
`BootTemp` / `RunTemp` snapped to the nearest setpoint (0 or 90). For WCL (`dtr` rules in
`projects.json`) they come from the first and last `Rank Margin Tool` runs
(`START_BYTE_RMT` blocks), and the temperatures come from the BCRH / BHRC tag in the file
name. WCL reports also name the platform variant (WCL DDR5 RVP / WCL LPDDR5 RVP), which is
decoded from the log.
For WCL, the spec RMT limits in `projects.json` (`rmt_limits`, per DDR5 / LPDDR5 and
frequency) are applied automatically as the ±Ref lines and as a Spec RMT Limits PASS/FAIL
table. Report any `[warn] RMT spec FAIL …` lines to the user. Use `--no-rmt-limits` only if
the user asks for their own ±Ref.
If the user mentions temperature drift, hot/cold, BCRH or BHRC, ask whether to use `--dtr`.

## Procedure

### 1. Confirm inputs

Use `ask_user` for anything not supplied: input log folder/file, output folder,
**project** (infer from the path/log only when unambiguous, e.g. `\NVL\` or
`Detected board: WCL ...`; otherwise ask), whether JMP charts are wanted, and
which parameters to chart. Default the output
folder to the input folder if the user has no preference.

### 2. Resolve the tool folder, interpreter, and JMP

The tool lives at the repository root, so the git root **is** the tool folder.
Run this from anywhere inside the repo:

```powershell
$tool = (Resolve-Path (git rev-parse --show-toplevel)).Path   # git prints forward slashes; normalize
$py   = Join-Path $tool ".venv\Scripts\python.exe"
$pipe = Join-Path $tool "rmt_log_pipeline.py"
$axis = Join-Path $tool "jmp_axis_settings.json"
Test-Path $py, $pipe

$jmp = @(
  (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\jmp.exe" -ErrorAction SilentlyContinue).'(default)',
  "C:\Program Files\SAS\JMPPRO\18\jmp.exe",
  "C:\Program Files\SAS\JMPPRO\17\jmp.exe",
  "C:\Program Files\SAS\JMP\18\jmp.exe",
  "C:\Program Files\SAS\JMP\17\jmp.exe"
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
$jmp
```

If `git rev-parse` fails (shell started outside the repo), fall back to the
workspace root reported in the environment context and confirm
`rmt_log_pipeline.py` exists there — still never a hardcoded user-specific path.

If `$py` is missing: run `& (Join-Path $tool "setup.bat") --no-prompt` (add
`--recreate` if the venv is broken). `--no-prompt` creates only the Desktop
shortcut and never asks questions, so the agent session cannot hang on the
taskbar / Start-menu prompts. If setup stops with a proxy marked `INVALID` (e.g. the
placeholder `http://proxy-server:port`), ask the user for their proxy and re-run
with `--proxy <url>` (Intel network: `http://proxy-chain.intel.com:912`).
If setup stops on Python (`No working Python 3.10 or newer`, no `tkinter`, or a failed
venv creation), do not try to install Python yourself. Point the user to
`INSTALL.md` › *Python* (add Python to PATH or reinstall it), then re-run with `--recreate`.
If `$jmp` is empty: tell the user JMP Pro was not found and run base mode (CSV +
Excel + HTML + native PPT still work without JMP). Mention that JMP Pro is not available
on lab machines and comes from Company Portal; see `INSTALL.md` › *JMP Pro*.

> Each `powershell` call starts a fresh process, so `$tool`/`$py`/`$jmp` do **not**
> persist between calls. Re-derive them at the top of every command block, or keep
> the resolution and the run in a single call.

### 3. Sanity-check the logs before a long run

```powershell
Select-String -Path "<input>\*.txt" -Pattern "START_RMT|START_BYTE_RMT" | Select-Object -First 3
```

No matches means the logs hold no RMT data — report that instead of running the pipeline.
For **WCL** the block must also sit inside `GREEN MRC task -- Rank Margin Tool -- Started`
… `SUCCEEDED`. A log whose Rank Margin Tool never ran (only per-training-step
"Composite UI" blocks) is skipped with `[warn] <file>: NO RMT DATA - …`; tell the user to
re-run the board with RMT enabled.

### 4. Run

> **PowerShell gotcha:** `--chart-fields ""` **fails** — PowerShell drops the empty
> argument and argparse errors with `expected one argument`. Use the glued form
> `"--chart-fields="` instead, or just omit the flag entirely (same effect: all params).

Base run (fast, no JMP required) — self-contained, re-derives paths:

```powershell
$tool = (Resolve-Path (git rev-parse --show-toplevel)).Path
& (Join-Path $tool ".venv\Scripts\python.exe") (Join-Path $tool "rmt_log_pipeline.py") `
  --project "<NVL|WCL>" `
  --input "<input folder>" `
  --pattern "*.txt" `
  --outdir "<output folder>" `
  --no-ask-chart-approval
```

Full run with JMP charts:

```powershell
$tool = (Resolve-Path (git rev-parse --show-toplevel)).Path
$jmp  = @(
  (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\jmp.exe" -ErrorAction SilentlyContinue).'(default)',
  "C:\Program Files\SAS\JMPPRO\18\jmp.exe",
  "C:\Program Files\SAS\JMPPRO\17\jmp.exe",
  "C:\Program Files\SAS\JMP\18\jmp.exe",
  "C:\Program Files\SAS\JMP\17\jmp.exe"
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
& (Join-Path $tool ".venv\Scripts\python.exe") (Join-Path $tool "rmt_log_pipeline.py") `
  --project "<NVL|WCL>" `
  --input "<input folder>" `
  --pattern "*.txt" `
  --outdir "<output folder>" `
  --no-ask-chart-approval `
  --chart-fields "RecEnDelay,TxDqsDelay,RxDqsDelay,TxDqDelay,RxDqVrefByte,TxVref,ClkGrpPi,CmdVref" `
  --generate-jmp-charts `
  --jmp-exe "$jmp" `
  --jmp-axis-config (Join-Path $tool "jmp_axis_settings.json")
```

Add `--ppt-template "<deck.pptx>"` when the user wants corporate slide styling.

If `--ask-chart-approval` is left on (the default) and there is no TTY — which is
always the case for agent-run commands — the tool prints a warning and silently
charts **nothing**. That is why `--no-ask-chart-approval` is mandatory here.

### 5. Re-use existing artifacts instead of re-parsing

| Situation | Flag |
|-----------|------|
| CSV already extracted, only charts wanted | `--jmp-from-csv "<csv>" [more.csv ...]` (multiple CSVs are concatenated and colour-split by `SourceFile`) |
| Excel already built | `--jmp-from-excel "<xlsx>"` (reads the `All_RMT` sheet) |
| PNGs already rendered, only PPT wanted | `--ppt-from-charts "<outdir>\jmp_charts"` |
| Want the JSL without launching JMP | `--jmp-jsl-only` |

All of these still need `--outdir`, and the JMP variants still need `--jmp-exe`.

### 6. Report back

List the generated artifacts with their full paths and flag anything skipped
(e.g. "JMP not installed — Excel + HTML only"). Do not open the PPT/GUI.

Also report these console lines when present:

| Line | Tell the user |
|------|---------------|
| `[warn] <file>: NO RMT DATA - …` | That log was skipped: its Rank Margin Tool task never ran or printed no block (WCL) |
| `[info] RMT limits (<family> <MT/s> MT/s, ticks): …` | Which WCL spec limits were applied (memory type + frequency from the log) |
| `[warn] RMT spec FAIL <Param> …` | The spec failures with the failing ranks. The same data is in `<outdir>\rmt_metadata.json` → `rmt_limits` (`overall`, `check[*].fails`) |
| `[warn] … log capture gap; marked INCOMPLETE.` | The serial capture lost lines; the training-step timeline is incomplete, but the margins are fine |
| `[warn] JMP axis hides data for …` | The axis JSON clips points; suggest a wider axis |

If the pipeline output contains a line starting with `[MarginIQ update]`, tell the
user a newer MarginIQ version is available and that they should run `git pull` in
the repository (then `setup.bat --no-prompt` if `requirements.txt` changed). Do
**not** run `git pull` yourself unless the user asks: they may have local changes.
The notice never changes the exit code. The check is rate-limited to once per 24 h,
so don't pass `--no-update-check` routinely.

## Exit codes

| Code | Meaning | Action |
|------|---------|--------|
| 0 | Success (a WCL spec FAIL is still 0) | Report artifacts and any `RMT spec FAIL` lines |
| 1 | No input files matched `--input` / `--pattern` | Re-check the path and pattern with the user |
| 2 | Input CSV / charts dir / Excel not found, no RMT blocks (WCL: `NO RMT DATA` in every file), unknown `--project`, or bad CLI arguments | Re-check the path / project with the user; quote the `[warn]` lines |
| 3 | Chart approval denied (interactive mode only) | Always pass `--no-ask-chart-approval` |
| 4 | JMP chart generation requested without `--jmp-exe` | Resolve JMP or run base mode |
| 5 | JMP failed to generate or run the charts | Report the error; the JSL is kept in `<outdir>` for a manual run |

## Axis tuning

To change Y-axis scale, tick increment, or reference lines, edit
`jmp_axis_settings.json` — each parameter has `plus`/`minus` blocks with
`min`, `max`, `inc`, `ref_line`. `defaults.ref_line_plus` / `ref_line_minus`
(default +10 / -10) is the pass/fail reference used for any parameter without
its own `ref_line`: JMP ref lines (including DTR charts), PASS/WARN/FAIL status
and the red raw-data cells all follow it. To use a different ±Ref for one run
without touching the repo file, copy the JSON into the output folder, edit the
copy and pass it via `--jmp-axis-config`. Never edit the shipped
`jmp_axis_settings.json` unless the user explicitly asks to change the defaults.
No code change is needed; re-run with
`--generate-jmp-charts` (or `--jmp-from-csv`) afterwards.

For **WCL** the spec RMT limits replace the `ref_line` values automatically (the limit for the
log's memory type + frequency), and the axis is widened so the limit lines stay visible. Pass
`--no-rmt-limits` only when the user explicitly wants their own ±Ref.

## Reference docs

- `README.md` — user guide (install + shortcuts, GUI, **Agentic mode**, CLI, report, config)
- `RMT_QUICKSTART.md` — copy-paste examples
- `CLI_AUTOMATION.md` — command-prompt / automation guide (recipes, exit codes, `rmt_metadata.json` schema, console messages)
- `RMT_LOG_PIPELINE_README.md` — full CLI reference

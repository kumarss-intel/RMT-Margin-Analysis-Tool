# MarginIQ - Quick Start Guide

*Intel CCG CVE Memory RMT Margin Analysis Tool*

📖 **See Also:** [Main README](README.md) · [Installation Guide](INSTALL.md) · [Agentic mode](README.md#-agentic-mode-github-copilot) · [Full CLI reference](RMT_LOG_PIPELINE_README.md)

## Step 0: One-time setup (everyone)

**Before you start** (full details in the [Installation Guide](INSTALL.md)):

- **Python 3.10+** (3.14 recommended) with *tcl/tk and IDLE*. Run `py -0p` and `where.exe python` first. If
  `python` is not on `PATH`, or the install looks broken, follow [INSTALL.md › Python](INSTALL.md#1-python).
  Reinstalling Python is usually the quickest fix.
- **JMP Pro** (only for JMP charts / JMP PPT). It is **not available on lab machines**, so install MarginIQ
  on your laptop. Get **JMP Pro** from **Company Portal** (search *JMP*). For licence errors, see
  [INSTALL.md › JMP Pro](INSTALL.md#2-jmp-pro).

Clone the repository (use `git clone` rather than Download ZIP, so `git pull` works later):

```powershell
git clone https://github.com/kumarss-intel/RMT-Margin-Analysis-Tool.git
cd RMT-Margin-Analysis-Tool
```

If the clone fails with `Unsupported proxy syntax in 'proxy-server:port'`, see
[Cloning behind a broken proxy](README.md#cloning-behind-a-broken-proxy).

Then double-click **`setup.bat`** in the cloned folder, or run it from PowerShell:

```powershell
.\setup.bat
```

This creates the local `.venv`, installs all Python dependencies and puts a **MarginIQ** icon on
your Desktop. It then asks two questions (each defaults to **N** after 30 s):

```
[6/6] Creating MarginIQ shortcuts...
      The Desktop shortcut is always created. Optional extras:
      Pin MarginIQ to the taskbar [Y,N]?
      Add MarginIQ to the Start menu and Quick Launch toolbar [Y,N]?
```

Windows 10 (1809+) and 11 do not let programs pin themselves to the taskbar. If you answered
**Y**, finish with one click: right-click *Start ▸ All apps ▸ MarginIQ* ▸ *Pin to taskbar*.
Use `.\setup.bat --all-shortcuts` to say yes to everything, or `--no-shortcuts` to skip shortcuts.

You only do this once per machine.
Behind the Intel network, add a proxy: `.\setup.bat --proxy http://proxy-chain.intel.com:912`.
If setup reports an `INVALID` proxy (e.g. `http://proxy-server:port`), see
[Setup fails with a proxy error](README.md#setup-fails-with-a-proxy-error).
JMP Pro is not installed by setup — it must already exist as a Windows application; setup just reports where it found it.

**Staying up to date:** when a newer version is on the server, MarginIQ shows an amber banner in
the GUI (and a `[MarginIQ update]` line in CLI output). Close MarginIQ and run `git pull` in the
tool folder; if `requirements.txt` changed, also run `.\setup.bat --no-prompt`. The check runs at
most once a day. See [Staying up to date](README.md#staying-up-to-date).

## Option A: GUI (recommended)

1. Double-click the **MarginIQ** desktop icon (or `Launch_RMT_GUI.bat` / `MarginIQ.lnk` in the tool folder).
2. **Tab 1 · Input & Workflow:** choose the **Project** (e.g. *Nova Lake (NVL)* or
   *Wildcat Lake (WCL)*) and the **Profile** (*Thermal Experiment (DTR)* for BCRH / BHRC logs).
   *Add Folder…* your logs, then click **Generate CSV & Continue →**.
3. **Tab 2 · Parameters & Axis:** tick the parameters. Min / Max / Inc are already
   recalculated from this log's data when the tab opens (click **↻ Recalculate from data**
   again after editing the file list). For **WCL**, ±Ref is already set to the spec RMT limit
   for the log's memory type (DDR5 / LPDDR5) and frequency. Untick *Spec RMT limits as ±Ref*
   to use your own. Otherwise set the default **± Ref** (*Apply ±Ref to all*). Optionally click
   **▶ Open** under *JMP Graph Builder* to tune the charts live in JMP.
4. **Tab 3 · Preview & Run:** click **▶ Run Pipeline**, then **Open HTML Report**.
5. Next batch? Click **↺ Analyze Another Log** (or `Ctrl+N`). Tab 1 is greyed out from
   *Run Pipeline* until you do; it is then reset to *Boot / MRC logs*.

## Option B: Agentic (GitHub Copilot)

1. Open the tool folder in VS Code and switch Copilot Chat to **Agent** mode.
2. Ask, for example:
   - *"Plot RMT margins for the NVL logs in C:\lab\NVL\run1 into C:\lab\NVL\run1\out"*
   - *"Build the thermal DTR report with JMP charts for C:\lab\NVL\DTR\test"*
   - *"Which RTT_WR and RTT_PARK did training choose in these logs?"*
3. The agent asks for anything missing (paths, project, JMP yes/no), runs the pipeline and lists
   the generated files. Details: [README › Agentic mode](README.md#-agentic-mode-github-copilot).

## Option C: Interactive command-line menu

The steps below use the text-menu wrapper (`rmt_pipeline_runner.py`).

### Step 1: Open PowerShell

Open Windows PowerShell or PowerShell Terminal and change into the cloned repository folder:

```powershell
cd C:\path\to\RMT-Margin-Analysis-Tool
```

### Step 2: Run the User-Friendly Wrapper

Copy and paste this command:

```powershell
& ".\.venv\Scripts\python.exe" ".\rmt_pipeline_runner.py"
```

Then press **Enter**.

### Step 3: Follow the Interactive Menu

The script will ask you questions:

```
Select Workflow Stage:

  1) 📄 CSV Only
     Extracts all START_RMT blocks to CSV files.
     Output: RMT_Combined_Similar.csv, RMT_Combined_Extended.csv, csv_by_file/

  2) 📊 CSV + Excel
     Adds a multi-sheet Excel workbook (one sheet per frequency + combined).
     Output: above + RMT_Extraction.xlsx

  3) 🎨 CSV + Excel + JMP Charts
     Generates per-parameter scatter charts in JMP.
     Output: above + jmp_charts/*.png  (one PNG per parameter + dashboard)

  4) 📑 CSV + Excel + JMP Charts + PPT  ← default
     Everything in stage 3, plus assembles the JMP PNGs into a PowerPoint.
     Output: above + RMT_Summary_JMP_Charts.pptx

Enter stage number (1-4) [default: 4]:
```

**For most users:** just press **Enter** to accept the default (Stage 4 — full report).

Next the menu asks for the platform and profile:

```
Project (platform the logs come from):
  1) Nova Lake (NVL)  ← default
  2) Wildcat Lake (WCL)
Select project [1-2, default: NVL]: 2

Experiment profile:
  1) Non-Thermal (single boot)  ← default
  2) Thermal Experiment (DTR, BCRH / BHRC logs)  -> adds --dtr
Select profile [1-2, default: 1]:

Use the WCL spec RMT limits (per memory type + frequency) as ±Ref? (y/n) [default: y]:
```

The last question appears only for projects with spec limits (WCL).

### Step 4: Provide Paths

The script will ask for:

```
Enter input folder or file path:
```

Example:
```
C:\path\to\logs
```

```
Enter output directory path [default: C:\path\to\logs]:
```

Press **Enter** to save outputs alongside your input logs, or type a different path.

### Done!

The script will start processing your files and show progress. When finished, check the output folder for:
- ✅ CSV files (data tables)
- ✅ Excel workbook (pivot-ready sheets)
- ✅ JMP chart PNGs — one per parameter (`jmp_charts/`) *if stage 3+*
- ✅ JMP script (`rmt_jmp_charts.jsl`) *if stage 3+*
- ✅ PowerPoint from JMP charts (`RMT_Summary_JMP_Charts.pptx`) *if stage 4*

---

## For Automation: Quick Copy-Paste Commands

Use these to run the same extraction repeatedly without prompts. **`marginiq.cmd`** (repository
root) works from any folder in Command Prompt or PowerShell and returns the pipeline exit code.
The complete guide for scripts, schedulers and CI is [CLI_AUTOMATION.md](CLI_AUTOMATION.md).
`.venv\Scripts\python.exe rmt_pipeline_runner.py --cmds` prints ready-made commands with your
paths.

### Simplest (CSV + Excel + HTML + native PPT, no JMP):

```bat
marginiq.cmd --project NVL --input "C:\path\to\logs" --pattern "*.log" --outdir "C:\path\to\output" --no-ask-chart-approval
```

### Wildcat Lake (DDR5 or LPDDR5 RVP; memory type, frequency and spec limits come from the log):

```bat
marginiq.cmd --project WCL --input "C:\path\to\wcl_logs" --pattern "*.log" --outdir "C:\path\to\output" --no-ask-chart-approval
```

### Thermal DTR (BCRH / BHRC), NVL only:

```bat
marginiq.cmd --project NVL --dtr --input "C:\path\to\dtr_logs" --pattern "*.log" --outdir "C:\path\to\output" --no-ask-chart-approval
```

> Thermal DTR is **not verified yet** for WCL and RZL: `--dtr` is refused (exit 2) and the GUI
> profile is greyed out until it is validated.

Replace `C:\path\to\…` with your folders. Check the result with `echo %ERRORLEVEL%`
(0 = OK, 1 = no files, 2 = error / no RMT data, 4 = `--jmp-exe` missing, 5 = JMP failed).

---

## Real-World Examples

### Example 1: Daily Log Analysis
Extract new logs every morning and save with timestamp:

```powershell
$date = Get-Date -Format "yyyyMMdd"
python "rmt_pipeline_runner.py"
# Then enter: c:\lab_Logs\daily_run
# Then enter: c:\results\rmt_$date
```

### Example 2: Batch Processing Multiple Folders
Analyze all runs from a week:

```powershell
.venv\Scripts\python.exe "rmt_log_pipeline.py" `
  --project NVL `
  --input "c:\lab_Logs\Week47_Run1" "c:\lab_Logs\Week47_Run2" `
  --outdir "c:\results\week47_summary" `
  --no-ask-chart-approval `
  --chart-fields "RxDqVrefByte,TxVref"
```

### Example 3: Automated with JMP for Reporting
Scheduled daily extraction with full charts:

```powershell
$outdir = "c:\reports\$(Get-Date -Format 'yyyy-MM-dd')"
New-Item -ItemType Directory -Path $outdir -Force | Out-Null

.venv\Scripts\python.exe "rmt_log_pipeline.py" `
  --project NVL `
  --input "E:\validation_logs" `
  --pattern "rmt_*.txt" `
  --outdir $outdir `
  --no-ask-chart-approval `
  --chart-fields "RecEnDelay,TxDqsDelay,RxDqsDelay,TxDqDelay,RxDqVrefByte,TxVref,ClkGrpPi,CmdVref" `
  --generate-jmp-charts `
  --jmp-exe "C:\Program Files\SAS\JMPPRO\17\jmp.exe" `
  --ppt-template "C:\path\to\template.pptx" `
  --jmp-axis-config ".\jmp_axis_settings.json"

Write-Host "Results saved to: $outdir"
```

---

### With PowerPoint (Stage 4 — JMP Charts + PPT):

```powershell
.venv\Scripts\python.exe ".\rmt_log_pipeline.py" `
  --project NVL `
  --input "C:\path\to\logs" `
  --pattern "*.txt" `
  --outdir "C:\path\to\output" `
  --no-ask-chart-approval `
  --chart-fields "RecEnDelay,TxDqsDelay,RxDqsDelay,TxDqDelay,RxDqVrefByte,TxVref,ClkGrpPi,CmdVref" `
  --generate-jmp-charts `
  --jmp-exe "C:\Program Files\SAS\JMPPRO\17\jmp.exe" `
  --ppt-template "C:\path\to\template.pptx" `
  --jmp-axis-config ".\jmp_axis_settings.json"
```

> **Tip:** To change Y-axis scale, tick increments, or reference lines, edit `jmp_axis_settings.json` in the repository root (or use GUI Tab 2) — no code changes needed. `defaults.ref_line_plus` / `ref_line_minus` set the default ±Ref used for any parameter without its own `ref_line`.
>
> **Thermal (DTR) logs:** add `--dtr`. **Wildcat Lake:** use `--project WCL`; the spec RMT
> limits for the log's memory type and frequency become the ±Ref lines (`--no-rmt-limits`
> to switch off). The HTML report always includes the **Mode Registers** and **ODT** tabs.

---

## Troubleshooting

### "Command not found" error

Use the full path to the script:

```powershell
python ".\rmt_pipeline_runner.py"
```

### "No rows extracted"

Check that your input files contain `START_RMT` and lines like `Mc0.C0.R0: -32.0 32.0 ...`

```powershell
Select-String -Path "c:\logs\*.txt" -Pattern "START_RMT" | Select-Object -First 5
```

### Excel or PowerPoint not generated

```powershell
.\setup.bat --recreate
```

### JMP executable not found

```powershell
Test-Path "C:\Program Files\SAS\JMPPRO\17\jmp.exe"
```

If not installed, use Stage 2 (CSV + Excel) instead.
```powershell
Start-Process PowerShell -Verb RunAs
```

Or specify an output folder you have write access to:
```powershell
python rmt_pipeline_runner.py
# Enter: c:\users\YourName\rmt_output
```

### Charts not appearing in PowerPoint

Various reasons charts may not appear:

1. **No data in logs** - Verify log contains START_RMT and rank data
2. **Approval denied** - Script exits before generating PPT if you deny approval
3. **Missing python-pptx** - Re-run `.\setup.bat --recreate` from the tool folder
4. **Empty chart fields** - Use `--chart-fields "RxDqVrefByte,TxVref"` or similar

---

### Need help?

**Quick Reference:** [README.md](README.md#-frequently-asked-questions)

**Full Documentation:** [RMT_LOG_PIPELINE_README.md](RMT_LOG_PIPELINE_README.md#troubleshooting)

**See Examples:** Scroll up to [Real-World Examples](#real-world-examples) section

---

## Command Cheat Sheet

| Task | Command |
|------|---------|
| Interactive mode | `python rmt_pipeline_runner.py` |
| Quick mode | `python rmt_pipeline_runner.py --quick` |
| Print cmd.exe commands | `python rmt_pipeline_runner.py --cmds` |
| Open a guide in the browser | `marginiq.cmd --guide quickstart` (also `readme`, `cli`, `install`, `pipeline`, `projects`) or menu option 8 |
| Non-interactive run | `marginiq.cmd --project WCL --input … --outdir … --no-ask-chart-approval` |
| Thermal (DTR) logs | add `--dtr` |
| WCL own ±Ref instead of spec limits | add `--no-rmt-limits` |
| CSV only | `"--chart-fields="` |
| CSV + Excel | `"--chart-fields="` |
| CSV + Excel + PPT | `--chart-fields "RxDqVrefByte,TxVref,ClkGrpPi"` |
| Add JMP charts | `--generate-jmp-charts --jmp-exe "C:\...\jmp.exe"` |

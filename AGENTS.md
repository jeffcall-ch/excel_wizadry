> **CRITICAL:** Read the script folder's README first, before code or `--help`.
> If the README exists and documents the CLI, do not read script code; read code only if the README is missing or contradicts `--help`.
> Always use `C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe` by absolute path for wrapper and child.
> Start `C:\Users\szil\Repos\excel_wizadry\tools\run_monitored.py` with the terminal tool in BACKGROUND mode (`isBackground=true`). Never wait for completion in the same tool call or append `; exit $LASTEXITCODE` or anything else that blocks.
> Right after starting, post `Started at HH:MM:SS, log: <full log path>`. Every 20–30 seconds read the last 15 log lines with `Get-Content -Tail 15` and post exactly one status: `[mm:ss] <last meaningful output line> | new output: yes/no`. Ignore `[HB]` as meaningful output but use fresh heartbeats to confirm the process is alive. Continue until `[END]` and take its exit code and duration; apply the stall/timeout rules below.
> Prefer `/run <input file> [script folder, optional if the script is attached] [extra args]` as the entry point.

# Agent instructions

## Language

Answer in the language the user writes in.

## Running a script on a file ("run the script on this file")

1. Select the script in this priority order:
   1. A `.py`, `.ps1`, or `.bat` script file attached to the chat as context: select that script and use its containing folder as the script folder.
   2. A script folder named in the message: select its script.
   3. The input file's containing folder, if it contains a script and `README.md`: select its script.
   4. Otherwise, ask which script to run.

   If more than one candidate exists at the same priority level, ask rather than guess. In a folder with multiple possible entry points, use its README to identify the entry point; if it does not identify one, ask. If an attached script and a typed folder name contradict each other, ask.
2. Read the selected script folder's README.md FIRST for how to run it, before reading any code, even if the script is attached. It is the primary source for arguments, input/output, sheet names and options. If the README exists and documents the CLI, do not read script code. Read code only if the README is missing or contradicts `--help`; tell the user about any discrepancy and propose a README fix, without silently editing it.
3. Use `C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe` by absolute path for both wrapper and child. Never rely on Activate.ps1: terminal calls may use fresh shells and activation may be blocked.
4. Before starting, report in 2–4 lines: the selected script's full path and why it was selected, the full input path and size in MB, the exact command, and the output location expected from the README. Verify the input exists. Check for `~$<filename>` beside it; if found, warn that Excel probably has it open and ask whether to continue. Never overwrite the original input: if the script writes in place, create a timestamped backup next to it, say so, and run on a separate working copy instead.
5. Snapshot the expected output folder's file paths, sizes and modification times before the run. Use a unique timestamped log path. Start the `run_monitored.py` command with the terminal tool in BACKGROUND mode (`isBackground=true`). Never wait for completion in the same tool call. Never append `; exit $LASTEXITCODE` or anything else that blocks.

   ```powershell
   & "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "C:\Users\szil\Repos\excel_wizadry\tools\run_monitored.py" --log "C:\Users\szil\Repos\excel_wizadry\.agent_runs\<yyyyMMdd_HHmmss>_<script>.log" -- "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "<script path>" <args>
   ```

   Right after starting, post `Started at HH:MM:SS, log: <full log path>`.
6. Monitoring is mandatory: never go silent while the script runs. Wait 20–30 seconds (for example, `Start-Sleep -Seconds 25`), then read the last 15 log lines with `Get-Content -Tail 15`. After EVERY read, post exactly one chat status: `[mm:ss] <last meaningful output line> | new output: yes/no`. Ignore `[HB]` lines as meaningful output, but use fresh heartbeats to confirm the process is alive; if no meaningful output exists yet, say so. Repeat until `[END]` appears in the log, subject to the stall/timeout rules. If only heartbeats appear for over 5 minutes, explicitly report how long there has been no real output and whether the process is alive; keep polling. If there is no real output for over 15 minutes or total runtime exceeds 60 minutes, stop polling, report the situation, and ask whether to keep waiting or stop. Never kill the process without asking. If the interface cannot support periodic chat updates or background monitoring, say so before starting and do not start.
7. On `[END]`, take the exit code and total duration from it and report them; compare the output folder with the snapshot and list created or modified files with full paths and sizes; report warnings/errors and the log path. For a traceback, show relevant lines, explain the probable cause and suggest a fix; do not modify the script unless asked. Retry automatically at most once, only for an obvious usage error such as a wrong argument or path.
8. Optionally verify Excel output cheaply with `openpyxl` in `read_only=True` mode, listing sheet names and row counts. Skip files over 50 MB unless asked.

## Conventions for new or modified scripts

- Print progress with `print(..., flush=True)` at major steps such as loading, each sheet, periodic row counts, and saving.
- For long loops, report progress such as `row 12000/85000` at sensible intervals.
- Keep a README.md in each script folder covering purpose, exact run command with the absolute venv Python, arguments, input/output, and typical runtime. Update it in the same change when the CLI changes.

## Safety

- Never modify or delete original input data files. Keep company data local; do not `git add` data files (xlsx, csv, pdf, docs).
- Do not commit or push unless asked.

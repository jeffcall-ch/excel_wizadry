---
description: Run a repository script on an input file with monitored progress
agent: agent
argument-hint: <input file> [script folder, optional if the script is attached] [extra args]
---

# Run a script on a file

Invocation: `/run <input file> [script folder, optional if the script is attached] [extra args]`

1. Identify the input file, optional script folder, and extra arguments. Select the script in this priority order:
   1. A `.py`, `.ps1`, or `.bat` script file attached to the chat as context: select that script and use its containing folder as the script folder.
   2. A script folder named in the message: select its script.
   3. The input file's containing folder, if it contains a script and `README.md`: select its script.
   4. Otherwise, ask which script to run.

   If more than one candidate exists at the same priority level, ask rather than guess. In a folder with multiple possible entry points, use its README to identify the entry point; if it does not identify one, ask. If an attached script and a typed folder name contradict each other, ask.
2. Read the selected script folder's README.md FIRST, before reading any code, even when the script is attached. Use it as the primary source for how to run the selected script, including arguments, input/output, sheet names, and options. If the README exists and documents the CLI, do not read script code. Read code only if the README is missing or contradicts `--help`; tell the user about any discrepancy and propose a README fix without silently editing it.
3. Use only `C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe` as the absolute interpreter for both wrapper and child, even if the script folder has its own environment. Never use a relative interpreter path or Activate.ps1.
4. Verify the input exists and determine its size in MB. Check beside it for `~$<filename>`; if found, warn that Excel probably has it open and ask whether to continue. Never overwrite the original input: if the script writes in place, create a timestamped backup next to it and run on a separate working copy. Before starting, post a pre-flight summary with the selected script's full path and why it was selected, the full input path and size, lock-file result, exact command, expected output location, and any backup and working-copy paths.
5. Snapshot the expected output folder's file paths, sizes, and modification times. Pick a unique timestamped log path in `C:\Users\szil\Repos\excel_wizadry\.agent_runs\`. Start the `run_monitored.py` command with the terminal tool in BACKGROUND mode (`isBackground=true`). Never wait for completion in the same tool call. Never append `; exit $LASTEXITCODE` or anything else that blocks.

   ```powershell
   & "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "C:\Users\szil\Repos\excel_wizadry\tools\run_monitored.py" --log "C:\Users\szil\Repos\excel_wizadry\.agent_runs\<yyyyMMdd_HHmmss>_<script>.log" -- "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "<script path>" <args>
   ```

   Replace the placeholders with the actual absolute script path and arguments. Never run the script directly or in the foreground. If the interface cannot support background monitoring and periodic chat updates, say so before starting and do not start. Right after starting, post `Started at HH:MM:SS, log: <full log path>`.
6. Wait 20–30 seconds (for example, `Start-Sleep -Seconds 25`), then read the last 15 log lines with `Get-Content -Tail 15`. After EVERY read, post exactly one chat status line: `[mm:ss] <last meaningful output line> | new output: yes/no`. Ignore `[HB]` lines as meaningful output, but use fresh heartbeats to confirm the process is alive; if no meaningful output exists yet, say so. Repeat until `[END]` appears in the log, subject to the next step; take the exit code and duration from `[END]`.
7. If only heartbeats appear for over 5 minutes, report how long there has been no real output and whether the process is alive; keep polling. If there is no real output for over 15 minutes or total runtime exceeds 60 minutes, stop polling, report the situation, and ask whether to keep waiting or stop. Never stop a run without the user's agreement; if they agree to stop, run `taskkill /PID <child pid from latest [HB] line> /T /F`. If they choose to wait, resume polling and status updates.
8. On `[END]`, report the exit code and total duration; compare the output folder with the snapshot and list created or modified files with full paths and sizes; report errors, warnings, and the full log path. For a traceback, show the relevant lines, explain the probable cause, and suggest a fix; do not modify the script unless asked.
9. Retry automatically at most once, and only for an obvious usage error such as a wrong argument or path. Use a new log and repeat the pre-flight and monitoring steps.
10. Optionally verify Excel output cheaply with `openpyxl` in `read_only=True` mode, listing sheet names and row counts. Skip files over 50 MB unless asked.

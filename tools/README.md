# Monitored command runner

Run a command while streaming its combined stdout and stderr to the console and
a timestamped local log. Python children receive unbuffered UTF-8 output settings.

```powershell
& "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "C:\Users\szil\Repos\excel_wizadry\tools\run_monitored.py" --heartbeat 15 --log "C:\Users\szil\Repos\excel_wizadry\.agent_runs\example.log" -- "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "<script path>" <args>
```

`--heartbeat` is a positive interval in seconds (default 15). `--log` specifies
the log file; a bare filename or an omitted option uses the repository's
`.agent_runs` folder. Omission generates a timestamped filename. An existing log
at the specified path is overwritten. Arguments after `--` are the command and
its arguments. Runtime depends on that command. The wrapper returns its exit
code, or 130 on a handled interruption.

Child output is streamed by line; partial lines are not shown until completed.
Ctrl+C and handled termination signals stop the direct child and log an
interrupted end. Windows forced termination (such as Task Manager's End task)
cannot be caught, so it cannot guarantee child cleanup or an end record.
Processes started independently by the child are not managed.

# Slow monitoring fixture

## Purpose

Test the `/run` monitoring procedure using a small input file.

## How to run

Run with absolute paths:

```powershell
& "C:\Users\szil\Repos\excel_wizadry\.venv\Scripts\python.exe" "C:\Users\szil\Repos\excel_wizadry\tools\selftest_slow\slow.py" "C:\Users\szil\Repos\excel_wizadry\tools\selftest_slow\dummy_input.txt"
```

For the monitored procedure, use `/run` with the same input file and this
script's folder.

## Output

None. Input modified in place: no.

Runtime is approximately 100 seconds. Progress output: yes, with a deliberate
40-second silent gap before the final message.

## Known limitations

The fixture checks the input's size but does not read or process its contents.

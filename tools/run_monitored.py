#!/usr/bin/env python3
"""Run a command with timestamped output, heartbeats, and a persistent log."""

import argparse
import datetime
import os
from pathlib import Path
import queue
import signal
import subprocess
import sys
import threading
import time


ROOT = Path(__file__).resolve().parent.parent


def duration(seconds):
    hours, remainder = divmod(int(seconds), 3600)
    minutes, seconds = divmod(remainder, 60)
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"


def interrupt(signum, frame):
    raise KeyboardInterrupt


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--log", type=Path, help="log path; bare names go in .agent_runs")
    parser.add_argument("--heartbeat", type=float, default=15, help="interval in seconds")
    parser.add_argument("command", nargs=argparse.REMAINDER, help="command after --")
    args = parser.parse_args()
    if not 0 < args.heartbeat < float("inf"):
        parser.error("--heartbeat must be a positive finite number")
    if not args.command or args.command[0] != "--" or len(args.command) < 2:
        parser.error("provide a command after --")
    command = args.command[1:]
    log_path = args.log
    if log_path is None:
        log_path = ROOT / ".agent_runs" / (
            datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".log"
        )
    elif log_path.parent == Path("."):
        log_path = ROOT / ".agent_runs" / log_path
    log_path.parent.mkdir(parents=True, exist_ok=True)

    start = time.monotonic()
    child = None
    previous_handlers = {}
    with log_path.open("w", encoding="utf-8", buffering=1) as log:
        def emit(message):
            log.write(message + "\n")
            log.flush()
            print(message, flush=True)

        def read_output():
            try:
                for line in child.stdout:
                    output.put(line.rstrip("\r\n"))
            finally:
                output.put(None)

        for sig in (signal.SIGINT, signal.SIGTERM, getattr(signal, "SIGBREAK", None)):
            if sig is not None:
                previous_handlers[sig] = signal.signal(sig, interrupt)
        try:
            emit(
                f"[START] command={subprocess.list2cmdline(command)} "
                f"cwd={os.getcwd()} start_time={datetime.datetime.now().isoformat(timespec='seconds')}"
            )
            env = os.environ.copy()
            env["PYTHONUNBUFFERED"] = "1"
            env["PYTHONIOENCODING"] = "utf-8"
            child = subprocess.Popen(
                command,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                env=env,
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
            )
            output = queue.Queue()
            threading.Thread(target=read_output, daemon=True).start()
            last_output = start
            next_heartbeat = time.monotonic() + args.heartbeat
            while True:
                now = time.monotonic()
                if now >= next_heartbeat:
                    emit(
                        f"[HB] elapsed={duration(now - start)} "
                        f"last_output={int(now - last_output)}s_ago pid={child.pid}"
                    )
                    next_heartbeat = now + args.heartbeat
                try:
                    line = output.get(timeout=max(0, next_heartbeat - time.monotonic()))
                except queue.Empty:
                    continue
                if line is None:
                    break
                last_output = time.monotonic()
                emit(f"[{datetime.datetime.now():%H:%M:%S}] {line}")
            exit_code = child.wait()
            emit(f"[END] exit_code={exit_code} duration={duration(time.monotonic() - start)}")
            return exit_code
        except KeyboardInterrupt:
            if child is not None and child.poll() is None:
                child.terminate()
                child.wait()
            emit(f"[END] exit_code=INTERRUPTED duration={duration(time.monotonic() - start)}")
            return 130
        except OSError as exc:
            if child is not None and child.poll() is None:
                child.terminate()
                child.wait()
            print(f"run_monitored: {exc}", file=sys.stderr, flush=True)
            emit(f"[END] exit_code=1 duration={duration(time.monotonic() - start)}")
            return 1
        finally:
            for sig, handler in previous_handlers.items():
                signal.signal(sig, handler)


if __name__ == "__main__":
    sys.exit(main())

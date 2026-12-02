import argparse
import time
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description="Exercise monitored progress reporting.")
    parser.add_argument("input_file", type=Path)
    args = parser.parse_args()

    print(f"start, input size: {args.input_file.stat().st_size}", flush=True)
    for step in range(1, 7):
        time.sleep(10)
        print(f"step {step}/6", flush=True)
    time.sleep(40)
    print("step 7/7 done", flush=True)


if __name__ == "__main__":
    main()

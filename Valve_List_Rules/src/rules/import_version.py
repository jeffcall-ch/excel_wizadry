"""Verify an immutable candidate; never promote it.

Call: python src\\rules\\import_version.py "Ball" C:\\path\\to\\chat_files
Requires the five iteration deliverables; compares every JSON value, with no
tolerance. Failure is reported in VERIFY and exits nonzero, leaving current alone.
REPORT_SHARE.md is stored under versions\\v<N>\\ to avoid overwriting old reports.
"""
import argparse
from datetime import date
import json
import re
import subprocess
import sys
from pathlib import Path

from export_iterate import ROOT, current_version, exclusive_copy, family_paths


def differences(expected, actual, prefix=""):
    if isinstance(expected, dict) and isinstance(actual, dict):
        result = []
        for key in sorted(expected.keys() | actual.keys()):
            path = f"{prefix}.{key}" if prefix else key
            if key not in expected or key not in actual:
                result.append(f"{path}: missing in {'chat' if key not in expected else 'local'}")
            else:
                result.extend(differences(expected[key], actual[key], path))
        return result
    if type(expected) is not type(actual) or expected != actual:
        return [f"{prefix}: chat={expected!r}; local={actual!r}"]
    return []


def delta_table(old, new):
    rows = ["| Metric | Baseline | Candidate | Delta |", "|---|---:|---:|---:|"]
    def flatten(value, prefix=""):
        result = {}
        for key, item in value.items():
            name = f"{prefix}.{key}" if prefix else key
            if isinstance(item, dict):
                result.update(flatten(item, name))
            elif isinstance(item, (int, float)) and not isinstance(item, bool):
                result[name] = item
        return result
    before, after = flatten(old), flatten(new)
    for key in sorted(before.keys() | after.keys()):
        a, b = before.get(key), after.get(key)
        delta = f"{b-a:+.6f}".rstrip("0").rstrip(".") if a is not None and b is not None else "n/a"
        rows.append(f"| {key} | {a if a is not None else 'absent'} | {b if b is not None else 'absent'} | {delta} |")
    return "\n".join(rows)


def import_candidate(family, source):
    family, folder = family_paths(family)
    source = Path(source).resolve(strict=True)
    current = current_version(folder)
    pointer = folder / "CURRENT.md"
    original_pointer = pointer.read_bytes()
    versions = folder / "versions"
    used = [int(m.group(1)) for p in versions.iterdir()
            if (m := re.search(r"_v(\d+)", p.name))]
    number = max([current, *used]) + 1
    names = [f"RULEBOOK_v{number}.md", f"rules_v{number}.yaml",
             f"CHANGELOG_v{number}.md", f"METRICS_v{number}.json", "REPORT_SHARE.md"]
    for name in names:
        if not (source / name).is_file():
            raise FileNotFoundError(source / name)
    chat = json.loads((source / f"METRICS_v{number}.json").read_text(encoding="utf-8-sig"))
    baseline = json.loads((versions / f"METRICS_v{current}.json").read_text(encoding="utf-8-sig"))
    import yaml
    candidate = yaml.safe_load((source / f"rules_v{number}.yaml").read_text(encoding="utf-8-sig"))
    if candidate.get("version") != number or candidate.get("rulebook") != "ball_valve":
        raise ValueError(f"Candidate YAML must declare Ball version {number}")
    destinations = [versions / names[0], versions / names[1], versions / names[2],
                    versions / f"METRICS_v{number}_chat.json", versions / f"v{number}" / "REPORT_SHARE.md"]
    run_folder = versions / f"RUN_v{number}"
    verify = versions / f"VERIFY_v{number}.md"
    local_metrics = versions / f"METRICS_v{number}.json"
    for path in [*destinations, run_folder, verify, local_metrics]:
        if path.exists():
            raise FileExistsError(f"Immutable version artifact already exists: {path}")
    # A new report directory reserves this version before copying any artifacts.
    destinations[-1].parent.mkdir()
    for name, destination in zip(names, destinations):
        exclusive_copy(source / name, destination)
    command = [sys.executable, str(Path(__file__).with_name("run_rules.py")),
               str(versions / names[1]), str(ROOT / "output" / "all_valves_merged_w_ATEX_zone.xlsx"),
               str(run_folder), "--family", family]
    process = subprocess.run(command, capture_output=True, text=True)
    report = [f"# Verify v{number}", f"Date: {date.today().isoformat()}",
              f"Family: {family}; baseline: v{current}; active pointer unchanged.", ""]
    problems = []
    if process.returncode:
        problems.append(f"Reference runner failed (exit {process.returncode}):\n{process.stdout}\n{process.stderr}")
    else:
        local = json.loads((run_folder / "metrics.json").read_text(encoding="utf-8-sig"))
        exclusive_copy(run_folder / "metrics.json", local_metrics)
        problems = differences(chat, local)
        report.extend(["## Baseline -> candidate delta (all numeric metrics)", delta_table(baseline, local), ""])
    report.extend(["## Chat verification", "IDENTICAL (all keys, values and types)." if not problems else "FAILED\n\n" + "\n".join(problems)])
    if pointer.read_bytes() != original_pointer:
        problems.append("CURRENT.md changed concurrently; status registration refused.")
        report.append(problems[-1])
        with verify.open("x", encoding="utf-8") as handle:
            handle.write("\n".join(report) + "\n")
        raise RuntimeError(problems[-1])
    state = "rejected" if problems else "candidate"
    with verify.open("x", encoding="utf-8") as handle:
        handle.write("\n".join(report) + "\n")
    with pointer.open("a", encoding="utf-8") as handle:
        handle.write(f"\nv{number} | {date.today().isoformat()} | {state} | versions/RULEBOOK_v{number}.md; versions/rules_v{number}.yaml; versions/VERIFY_v{number}.md\n")
    if problems:
        raise RuntimeError(f"Candidate v{number} rejected; see {verify}")
    print(f"v{number}: candidate; chat metrics IDENTICAL; current remains v{current}. Verification: {verify}")
    return verify


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("family")
    parser.add_argument("folder")
    args = parser.parse_args()
    import_candidate(args.family, args.folder)

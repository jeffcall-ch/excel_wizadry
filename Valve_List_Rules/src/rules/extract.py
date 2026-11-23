"""Extract rows for one valve type + DN from the merged valve list.

Usage: python src/rules/extract.py "Ball Valve" 10
Writes output/rules/extracts/<type>_DN<xx>_rows.csv and ..._grouped.csv.
Mechanical step only - no analysis. Reads the parquet copy of
output/all_valves_merged.xlsx (same data, much faster to load).
"""
import json
import re
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
XLSX = ROOT / "output" / "all_valves_merged_w_ATEX_zone.xlsx"
CACHE = ROOT / "output" / "rules" / "source_cache.parquet"
OUT = ROOT / "output" / "rules" / "extracts"


def load_project_exceptions():
    path = ROOT / "config" / "local_names.json"
    try:
        return json.loads(path.read_text(encoding="utf-8"))["project_exceptions"]
    except FileNotFoundError as exc:
        raise FileNotFoundError(f"Local names configuration not found: {path}") from exc


# Column names contain a degree sign; match "[" prefixes to be encoding-safe.
ROW_COLS = [
    "Project", "KKS", "TAG Description short", "Medium", "T op. [", "TS [",
    "P op. [", "PS [", "DN", "PN", "Pipe Class", "Connection Type",
    "Manufacturer Valve", "Type Valve", "Order Code Valve",
    "Continuous Control", "Actuator", "Manufacturer Actuator",
    "Type Actuator", "Order Code Actuator", "Typical", "Manufacturer Positioner", "Type Positioner",
    "Manufacturer Limit Switch", "Type Limit Switch", "Order Code Limit Switch", "Casing Material",
    "Casing EN No. Material", "ATEX ZONE",
]


def load_source():
    if not CACHE.exists() or CACHE.stat().st_mtime < XLSX.stat().st_mtime:
        CACHE.parent.mkdir(parents=True, exist_ok=True)
        pd.read_excel(XLSX, dtype=str).to_parquet(CACHE, index=False)
    return pd.read_parquet(CACHE)


def resolve(df, names):
    out = []
    for n in names:
        hits = [c for c in df.columns if c == n or (n.endswith("[") and c.startswith(n) and "__num" not in c)]
        if not hits:
            raise SystemExit(f"Column not found: {n}")
        out.append(hits[0])
    return out


def kks_system(kks):
    """System letters of the KKS, e.g. 'M0 HCH10 AA120' / '11 HCH11 AA150' -> 'HCH'."""
    m = re.match(r"^\s*\S+\s+([A-Za-z]{3})\d{2}", str(kks))
    return m.group(1).upper() if m else ""


LOCK_WORDS = re.compile(r"lock|looked|^local$")  # "looked open" is a typo in the source lists


def _clean(value):
    v = str(value).strip().lower()
    return "" if v in ("", "-", "nan", "none") else v


def lock_kind(row):
    """Lock text can sit in Actuator, Type Actuator or Order Code Actuator.

    Returns 'locked open', 'locked closed', 'lock (unspecified)' or '' (no lock).
    """
    texts = [_clean(row[c]) for c in ("Actuator", "Type Actuator", "Order Code Actuator")]
    texts = [t for t in texts if LOCK_WORDS.search(t)]
    if not texts:
        return ""
    joined = " ".join(texts)
    if "close" in joined:
        return "locked closed"
    if "open" in joined:
        return "locked open"
    return "lock (unspecified)"


def actuator_class(row):
    """'lock' / 'yes' / 'no'. A bare actuator KKS without any actuator data is 'no'
    (decision 2026-11-17)."""
    if lock_kind(row):
        return "lock"
    if _clean(row["Actuator"]) == "":
        return "no"
    data = [_clean(row[c]) for c in ("Manufacturer Actuator", "Type Actuator", "Order Code Actuator")]
    return "yes" if any(data) else "no"


def main(vtype, dn):
    load_project_exceptions()
    df = load_source()
    sel = df[(df["Base Object (editable)"] == vtype) & (df["DN"].astype(str).str.strip() == f"DN {dn}")]
    if sel.empty:
        raise SystemExit(f"No rows for {vtype} DN {dn}")
    rows = sel[resolve(sel, ROW_COLS)].copy()
    rows.insert(rows.columns.get_loc("KKS") + 1, "KKS System", rows["KKS"].map(kks_system))
    # Derived input fields: Lock (kind) and Actuator required (yes/no, locks count as no)
    rows.insert(rows.columns.get_loc("Actuator") + 1, "Lock", rows.apply(lock_kind, axis=1))
    rows["Actuator required"] = rows.apply(lambda r: "yes" if actuator_class(r) == "yes" else "no", axis=1)
    OUT.mkdir(parents=True, exist_ok=True)
    stem = f"{vtype.lower().replace(' ', '_')}_DN{dn}"
    rows.to_csv(OUT / f"{stem}_rows.csv", index=False, encoding="utf-8-sig")

    g = rows.copy()
    g["Actuator present"] = g.apply(actuator_class, axis=1)
    ts, ps = resolve(g, ["TS [", "PS ["])
    keys = ["ATEX ZONE", "Pipe Class", "KKS System", "Medium", ts, ps, "Connection Type", "Manufacturer Valve",
            "Type Valve", "Order Code Valve", "Continuous Control", "Actuator present", "Lock",
            "Manufacturer Actuator", "Type Actuator", "Order Code Actuator", "Typical"]
    g[keys] = g[keys].fillna("")
    grouped = (
        g.groupby(keys, dropna=False)
        .agg(Count=("KKS", "size"), Projects=("Project", lambda s: "; ".join(sorted(set(s)))))
        .reset_index()
        .sort_values("Count", ascending=False)
    )
    grouped.to_csv(OUT / f"{stem}_grouped.csv", index=False, encoding="utf-8-sig")
    print(f"rows={len(rows)} combinations={len(grouped)}")
    print("projects:", "; ".join(sorted(rows["Project"].unique())))


if __name__ == "__main__":
    if len(sys.argv) != 3 or not re.fullmatch(r"\d+", sys.argv[2]):
        raise SystemExit('Usage: extract.py "<valve type>" <DN number>')
    main(sys.argv[1], sys.argv[2])


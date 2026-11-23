# Purpose: standalone reference executor, derived from the COMMON comparison run_proc.py.
# Call: python run_rules.py rules_v3.yaml all_valves.xlsx out_v3 [--family Ball]
# Requires pandas, openpyxl, PyYAML. YAML expressions are evaluated in a restricted
# expression language (no calls, attributes, imports, or builtins).
# Results include every routed family row, including scope-gate MANUAL rows.
# Metrics use scope.base_object + scope.dn; family_valves/out_of_scope expose gates.
# Manufacturer: ignore case/whitespace, Proball = Klinger Schoenenberg.
# Codes: ignore case/whitespace and the historical accessory suffix after "+".
# Historical Proball KH3TM/NC is grouped with Ballo-A KHA-G, as in the
# earlier analysis (an INFERRED comparison alias, not a catalogue equivalence).
# MANUAL never matches history. Coverage = match_both / all rows in the group,
# percent rounded to 6 decimals; projects counts all represented projects.
# Lowest project coverage = minimum match_both percentage in a step's projects.
# Other flags = valves with any flag other than MANUAL, CHECK connection/type.
# COMMON prose preparations retain the original runner semantics. An "=" prefixed
# preparation value is an executable override, in YAML insertion order.
import argparse
import ast
import json
import re
from pathlib import Path

import pandas as pd
import yaml


def expression(text, env):
    tree = ast.parse(text, mode="eval")
    allowed = (
        ast.Expression, ast.BoolOp, ast.And, ast.Or, ast.UnaryOp, ast.Not,
        ast.USub, ast.UAdd, ast.BinOp, ast.Add, ast.Sub, ast.Mult, ast.Div,
        ast.Mod, ast.Compare, ast.Eq, ast.NotEq, ast.Lt, ast.LtE, ast.Gt,
        ast.GtE, ast.In, ast.NotIn, ast.Is, ast.IsNot, ast.Name, ast.Load,
        ast.Constant, ast.List, ast.Tuple, ast.Set, ast.Dict, ast.IfExp,
        ast.Subscript,
    )
    if any(not isinstance(node, allowed) for node in ast.walk(tree)):
        raise ValueError(f"Unsupported YAML expression: {text}")
    return eval(compile(tree, "<rules>", "eval"), {"__builtins__": {}}, env)


def merge_yaml(paths):
    merged = {}
    for path in paths:
        for block in re.findall(r"```yaml\s*\n(.*?)\n```", Path(path).read_text(encoding="utf-8-sig"), re.S):
            for key, value in yaml.safe_load(block).items():
                if key in ("rulebook", "version", "scope"):
                    merged[key] = value
                elif isinstance(value, dict):
                    merged.setdefault(key, {}).update(value)
                elif isinstance(value, list) and value and isinstance(value[0], dict) and "id" in value[0]:
                    entries = merged.setdefault(key, {})
                    for entry in value:
                        entries.setdefault(entry["id"], {}).update(entry)
                else:
                    merged[key] = value
    return merged


def num(value):
    try:
        return float(str(value).replace(",", "."))
    except ValueError:
        return None


def clean(value):
    value = str(value).strip().lower()
    return "" if value in ("", "-", "nan", "none") else value


def lock_kind(row):
    texts = [clean(row[c]) for c in ("Actuator", "Type Actuator", "Order Code Actuator")]
    joined = " ".join(t for t in texts if re.search(r"lock|looked|^local$", t))
    if not joined:
        return ""
    return "locked closed" if "close" in joined else "locked open" if "open" in joined else "lock (unspecified)"


def normalize(value, manufacturer=False):
    value = re.sub(r"\s+", "", str(value).split("+", 1)[0].lower())
    if manufacturer and value in ("proball", "klingerschönenberg", "klingerschoenenberg"):
        return "klinger"
    if not manufacturer and value == "proballkh3tm/nc":
        return "ballo-akha-g"
    return value


def route_family(row, routing):
    base = clean(row["Base Object (editable)"])
    mfr, typ = clean(row["Manufacturer Valve"]), clean(row["Type Valve"])
    if base == "solenoid valve":
        return "Solenoid"
    if base in ("diaphragm valve", "shut-off valve") and (mfr in ("bürkert", "burkert") or typ == "magnetic valve 2/2 way"):
        return "Solenoid"
    if base == "diaphragm valve":
        return "Diaphragm" if mfr in ("", "gemü", "gemu") else "Out"
    if base == "pressure control valve":
        return "Pressure reducer"
    if base == "compressed air pressure regulator":
        return "Pressure reducer" if mfr == "berluto" or typ == "pressure reducer" else "Compressed air"
    if base in ("shut-off valve", "globe valve"):
        return "Out"
    return routing.get(base, "Unknown")


def records(rules, frame, family):
    steps = rules["steps"]
    steps = list(steps.values()) if isinstance(steps, dict) else steps
    checks = rules["checks"]
    if isinstance(checks, list):
        checks = {c["id"]: c for c in checks}
    pkg, oc = rules["actuator_package"], rules["order_code"]
    mg = rules["preparation"]["material_group"]
    ss, cs = set(mg["SS"]), set(mg["CS"])
    routing = {k.lower().strip(): v for k, v in rules.get("routing", {}).get("base_objects", {"Ball Valve": "Ball"}).items()}
    sel = frame[frame.apply(lambda r: route_family(r, routing).lower() == family.lower(), axis=1)]
    columns = []
    for prefix in ("TS [", "PS ["):
        matches = [c for c in sel.columns if c.startswith(prefix) and "__num" not in c]
        if len(matches) != 1:
            raise ValueError(f"Expected one column for {prefix}, found {matches}")
        columns.append(matches[0])
    ts_c, ps_c = columns
    vpn_tab = checks["C2"]["valve_pn"]
    c5 = checks["C5"]
    nl = c5.get("not_lockable") or [s.strip() for s in re.search(r"series in \[(.*?)\]", c5["rule"]).group(1).split(",")]
    rows = []
    for idx, r in sel.iterrows():
        s = lambda c: str(r[c]).strip()
        digits = re.search(r"\d+", s("DN"))
        dn = int(digits.group()) if digits else None
        medium, kks = s("Medium").lower(), s("KKS")
        system = re.match(r"^\s*\S+\s+([A-Za-z]{3})\d{2}", kks)
        ks = system.group(1).upper() if system else ""
        tail = kks.split()[-1] if kks.split() else ""
        instr = bool(re.fullmatch(r"AA8\d\d", tail))
        atex = s("ATEX ZONE").upper() == "YES"
        cb = s("Pipe Class").upper().split("-")[0].strip()
        mgrp = "SS" if cb in ss else "CS" if cb in cs else "unknown"
        tsv = num(r[ts_c])
        tsu = tsv if tsv is not None and tsv >= 10 else None
        hot = (tsu is not None and tsu >= 120) or (tsu is None and ks in {"HBK", "HHL", "HLA", "HNA", "HNF", "HSD"})
        bottom = medium == "bottom ash water"
        w15 = medium in ("fuel oil", "ammonia water", "natural gas") or (tsu is not None and tsu > 100) or cb == "EHFD"
        w2050 = medium in ("fuel oil", "ammonia water", "natural gas", "nitrogen", "urea solution") or (tsu is not None and tsu > 100) or cb == "EHFD"
        lock = lock_kind(r)
        actuated = not lock and bool(clean(r["Actuator"])) and any(clean(r[c]) for c in ("Manufacturer Actuator", "Type Actuator", "Order Code Actuator"))
        cc = s("Continuous Control").lower() in ("yes", "ja")
        env = dict(dn=dn, medium=medium, kks_system=ks, kks_tail=tail, instrumentation=instr, atex=atex, class_base=cb,
                   material_group=mgrp, ts_usable=tsu, hot=hot, bottom_ash=bottom, weld_trigger_15=w15, weld_trigger_2050=w2050,
                   lock=lock or "none", actuated=actuated, continuous_control=cc)
        for key, value in rules["preparation"].items():
            if isinstance(value, str) and value.startswith("="):
                env[key] = expression(value[1:], env)
        dn, medium, ks, instr, atex, cb, mgrp, tsu, hot, bottom, w15, w2050, actuated, cc = (
            env[k] for k in ("dn", "medium", "kks_system", "instrumentation", "atex", "class_base", "material_group",
                            "ts_usable", "hot", "bottom_ash", "weld_trigger_15", "weld_trigger_2050", "actuated", "continuous_control"))
        lock = "" if env["lock"] == "none" else env["lock"]
        branch = "le15" if dn is not None and dn <= 15 else "ge20"
        hit = next((st for st in steps if st["branch"] in ("all", branch) and expression(st["if"], env)), None)
        in_scope = clean(r["Base Object (editable)"]) == clean(rules["scope"]["base_object"]) and dn in rules["scope"]["dn"]
        if clean(r["Base Object (editable)"]) != clean(rules["scope"]["base_object"]):
            hit = dict(id="S1", result="MANUAL", reason="Base Object not covered by this rule book")
        if hit is None:
            raise ValueError(f"No terminal step for input row {idx}: {kks}")
        def val(v):
            return expression(v[1:], env) if isinstance(v, str) and v.startswith("=") else v
        flags = {k: [] for k in ("MANUAL", "conn", "type", "act", "pt", "lock", "data")}
        conn_in = s("Connection Type").lower()
        out = dict(manufacturer="", type_valve="", order_code="MANUAL", casing="", exp_conn="", act_type="", act_code="", limit="")
        if "result" in hit:
            flags["MANUAL"].append(f"MANUAL: {hit['reason']}")
        else:
            out["manufacturer"] = val(hit["manufacturer"])
            out["type_valve"] = val(hit["type_valve"])
            # Preserve run_proc.py output verbatim, including its unevaluated
            # Klinger casing expression. Changing it would break baseline parity.
            out["casing"] = hit["casing"]
            exp = val(hit["exp_conn"])
            out["exp_conn"] = exp
            series = val(hit["series"]) if "series" in hit else None
            if "order_code" in hit:
                out["order_code"] = val(hit["order_code"])
            else:
                if series.startswith("ZK"):
                    d = oc["size_digits_zk_flanged"].get(dn)
                else:
                    used = conn_in if conn_in in ("threaded", "welded") else (exp if exp in ("threaded", "welded") else "threaded")
                    d = (oc["size_digits_threaded"] if used == "threaded" else oc["size_digits_welded"]).get(dn)
                out["order_code"] = f"{series[:4]}10{d}" if d else "MANUAL"
            if hit["id"] == "S11" and conn_in == "welded":
                out["order_code"] = "MANUAL"
            if conn_in and conn_in != exp:
                reason = ("class EHFD" if cb == "EHFD" else "weld trigger" if (w2050 if dn >= 20 else w15) else "other") if exp == "welded" else f"expected {exp}"
                flags["conn"].append(f"CHECK connection: input {conn_in}, expected {exp} ({reason})")
            tv = s("Type Valve")
            if tv and re.sub(r"\s", "", tv.lower()) != re.sub(r"\s", "", out["type_valve"].lower()):
                flags["type"].append(f"CHECK type: draft {tv}, proposed {out['type_valve']}")
            if "actuator" in hit:
                out["act_type"] = pkg["type_actuator"][dn]
                out["act_code"] = pkg["order_code_actuator"].get(s("Typical"), "MANUAL")
                out["limit"] = pkg["limit_switch"]
                for fld, drafts, expd in (("Type Actuator", s("Type Actuator"), out["act_type"]), ("Order Code Actuator", s("Order Code Actuator"), out["act_code"])):
                    if drafts and drafts != expd:
                        flags["act"].append(f"CHECK actuator: {fld} draft {drafts}, expected {expd}")
                ls = " ".join(x for x in (s("Manufacturer Limit Switch"), s("Type Limit Switch"), s("Order Code Limit Switch")) if x not in ("", "-"))
                if ls and re.sub(r"\s", "", ls) != re.sub(r"\s", "", out["limit"]):
                    flags["act"].append(f"CHECK actuator: Limit switch draft {ls}, expected {out['limit']}")
            if hit["id"] != "S9":
                if out["manufacturer"].startswith("Klinger"):
                    vpn, end = vpn_tab["Klinger SS" if mgrp == "SS" else "Klinger other"], False
                else:
                    end = True
                    sr = series[:4]
                    if sr in ("ZA31", "MA31"):
                        vpn = vpn_tab["ZA31, MA31"]
                    elif sr.startswith("ZK"):
                        vpn = vpn_tab["ZK31, ZK45"]
                    else:
                        vpn = vpn_tab["ZE31, ZE45 DN 10 to 25"] if dn <= 25 else vpn_tab["ZE31, ZE45 DN 32 to 50"]
                bad = []
                pn = re.search(r"\d+", s("PN"))
                if pn:
                    p = int(pn.group())
                    p = 64 if p == 63 else p
                    if p > (64 if vpn == 63 else vpn):
                        bad.append("PN")
                psv = num(r[ps_c])
                if psv is not None:
                    psv = round(psv, 3)
                    lim = vpn * (180 - tsu) / 100 if (end and tsu is not None and tsu > 80) else vpn
                    if psv > lim:
                        bad.append("PS")
                if tsu is not None and tsu > (180 if end else 300):
                    bad.append("TS")
                if bad:
                    flags["pt"].append("CHECK pressure/temperature: " + ", ".join(bad))
            sname = "Hesch Fig. 4703" if hit["id"] == "S9" else series
            if lock and sname is not None and (sname[:4] in nl or sname in nl):
                flags["lock"].append(f"CHECK lock: {sname[:4] if sname[:2] in ('ZE', 'ZK') else sname} not described as lockable")
        d = []
        if tsu is None:
            d.append("TS")
        if num(r[ps_c]) is None:
            d.append("PS")
        if not medium:
            d.append("Medium")
        if not re.search(r"\d", s("PN")):
            d.append("PN")
        if not conn_in:
            d.append("Connection Type")
        if not ks:
            d.append("KKS")
        if actuated and s("Typical") in ("", "-"):
            d.append("Typical")
        if mgrp == "unknown":
            d.append("Pipe Class")
        if s("Actuator") not in ("", "-") and not lock and not actuated:
            d.append("actuator KKS")
        flags["data"] = ["data issue: " + x for x in d]
        fl = "; ".join(f for k in flags for f in flags[k])
        manual = out["order_code"] == "MANUAL"
        mm = not manual and normalize(out["manufacturer"], True) == normalize(s("Manufacturer Valve"), True)
        mc = not manual and normalize(out["order_code"]) == normalize(s("Order Code Valve"))
        rows.append(dict(project=s("Project"), kks=kks, dn=dn, step=hit["id"], **out, lock=lock, flags=fl, in_scope=in_scope,
                         historical_manufacturer=s("Manufacturer Valve"), historical_order_code=s("Order Code Valve"),
                         historical_type_valve=s("Type Valve"), historical_casing=s("Casing EN No. Material"),
                         match_manufacturer=mm, match_order_code=mc, match_both=mm and mc,
                         historical_connection=s("Connection Type"), historical_act_type=s("Type Actuator"),
                         historical_act_code=s("Order Code Actuator"), historical_limit=" ".join(
                             s(c) for c in ("Manufacturer Limit Switch", "Type Limit Switch", "Order Code Limit Switch") if s(c) not in ("", "-"))))
    if not rows:
        raise ValueError(f"No valves routed to family {family}")
    return pd.DataFrame(rows)


def metrics(results):
    family_valves = len(results)
    results = results[results["in_scope"]]
    def summary(group):
        n = len(group)
        return dict(valves=n, match_both=int(group["match_both"].sum()),
                    coverage=round(100 * int(group["match_both"].sum()) / n, 6))
    overall = dict(in_scope=len(results), family_valves=family_valves, out_of_scope=family_valves-len(results),
                   match_manufacturer=int(results["match_manufacturer"].sum()),
                   match_order_code=int(results["match_order_code"].sum()), match_both=int(results["match_both"].sum()),
                   MANUAL=int(results["order_code"].eq("MANUAL").sum()),
                   CHECK_connection=int(results["flags"].str.contains("CHECK connection:", regex=False).sum()),
                   CHECK_type=int(results["flags"].str.contains("CHECK type:", regex=False).sum()),
                   other_flags=int(results["flags"].map(lambda f: any(
                       not part.startswith(("MANUAL:", "CHECK connection:", "CHECK type:"))
                       for part in f.split("; ") if part)).sum()))
    per_step = {}
    for step, group in results.groupby("step", sort=True):
        projects = [summary(g) for _, g in group.groupby("project", sort=True)]
        per_step[step] = dict(**summary(group), projects=len(projects),
                              lowest_project_coverage=min(p["coverage"] for p in projects))
    return dict(overall=overall, per_step=per_step,
                per_project={p: summary(g) for p, g in results.groupby("project", sort=True)})


def run(rules_path, data_path, out_folder, family="Ball"):
    rules = yaml.safe_load(Path(rules_path).read_text(encoding="utf-8-sig"))
    if family.lower() != "ball" or rules.get("rulebook") != "ball_valve":
        raise ValueError("This runner supports the Ball YAML schema only; no rule book is implemented for another family.")
    frame = pd.read_excel(data_path, dtype=str, keep_default_na=False).fillna("")
    result = records(rules, frame, family)
    measured = metrics(result)
    folder = Path(out_folder)
    folder.mkdir(parents=True, exist_ok=True)
    result.to_csv(folder / "results.csv", index=False, encoding="utf-8-sig")
    (folder / "metrics.json").write_text(json.dumps(measured, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return measured


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__ or "Execute the reference Ball selection procedure.")
    parser.add_argument("rules")
    parser.add_argument("data")
    parser.add_argument("out_folder")
    parser.add_argument("--family", default="Ball")
    args = parser.parse_args()
    print(json.dumps(run(args.rules, args.data, args.out_folder, args.family)["overall"]))

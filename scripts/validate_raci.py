#!/usr/bin/env python3
"""Structural checks R1 to R5 on the canonical RACI matrix (data/raci_matrix.json).

Rules (wording as in the workbook, tab Introduction, cell B7):
  R1 Single accountability: exactly one A per activity.
  R2 Single responsibility: exactly one R per activity.
  R3 Atomic cell values: each filled cell holds exactly one of R, A, C, I.
  R4 Independent assurance: the role with A is not in the third line.
  R5 First-line delivery: if a first-line role has R, the role with A is in the
     first line or in a governance body.

The checks show structure only. They do not show that any assignment is correct.
R1 to R5 are implemented here in code. They are NOT JSON Schema checks.
The optional --schema flag runs a separate, shape-only JSON Schema check.

Uses the Python standard library only (jsonschema is needed only for --schema).
Exit code: 0 all checks pass, 1 at least one check fails, 2 usage or input error.

Examples (from the repository root):
  python scripts/validate_raci.py
  python scripts/validate_raci.py --expected reports/expected_validation_report.json
  python scripts/validate_raci.py --workbook-counts data/json/worksheets/08_validation.json
  python scripts/validate_raci.py --report out.json
"""
import argparse
import hashlib
import json
import platform
import sys
from pathlib import Path

VALIDATOR_VERSION = "1.0.0"
CODES = ("R", "A", "C", "I")
RULES = [
    ("R1", "Single accountability (checks = activities)"),
    ("R2", "Single responsibility (checks = activities)"),
    ("R3", "Atomic cell values (checks = filled cells)"),
    ("R4", "Independent assurance (checks = activities)"),
    ("R5", "No second-line accountability for first-line delivery (checks = activities)"),
]
# Rule names above are the row labels used in the workbook tab Validation.


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def check_rows(rows, line_of):
    """Return {rule: {"checks": n, "pass": n, "fail": n, "failures": [ids]}}."""
    res = {r: {"checks": 0, "pass": 0, "fail": 0, "failures": []} for r, _ in RULES}

    def record(rule, ok, ident):
        res[rule]["checks"] += 1
        if ok:
            res[rule]["pass"] += 1
        else:
            res[rule]["fail"] += 1
            if ident not in res[rule]["failures"]:
                res[rule]["failures"].append(ident)

    for row in rows:
        ident, cells = row["id"], row["raci"]
        a_roles = [r for r, v in cells.items() if v == "A"]
        r_roles = [r for r, v in cells.items() if v == "R"]
        record("R1", len(a_roles) == 1, ident)
        record("R2", len(r_roles) == 1, ident)
        for role, v in cells.items():           # R3 counts filled cells
            record("R3", v in CODES, f"{ident}:{role}")
        record("R4", not any(line_of[r] == "Third" for r in a_roles), ident)
        first_line_r = any(line_of[r] == "First" for r in r_roles)
        if first_line_r:
            a_ok = sum(1 for r in a_roles if line_of[r] in ("First", "Governance"))
            record("R5", a_ok == len(a_roles), ident)
        else:
            record("R5", True, ident)
    return res


def preconditions(data, line_of):
    """Input sanity checks. They are not rules R1 to R5."""
    out, role_ids = [], set(line_of)

    def add(name, ok, detail=""):
        out.append({"check": name, "ok": bool(ok), "detail": detail})

    for key, ids in (("lifecycle_activities", "lifecycle_role_ids"),
                     ("governance_responsibilities", "governance_role_ids")):
        rows = data[key]
        idl = [r["id"] for r in rows]
        add(f"{key}: ids are unique", len(idl) == len(set(idl)))
        unknown = sorted({r for row in rows for r in row["raci"]} - role_ids)
        add(f"{key}: every role id exists in roles[]", not unknown, ", ".join(unknown))
        outside = sorted({r for row in rows for r in row["raci"]} - set(data[ids]))
        add(f"{key}: roles used are listed in {ids}", not outside, ", ".join(outside))
    add("roles[].line values are allowed", all(r["line"] in data["role_lines"] for r in data["roles"]))
    return out


def load(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError) as e:
        print(f"ERROR: cannot read {path}: {e}", file=sys.stderr)
        sys.exit(2)


def workbook_counts(path):
    """Counts stored in the workbook (tab Validation, cached values)."""
    d = load(path)
    v = d["views"]
    out = {}
    for layer, key in (("lifecycle", "lifecycle_rule_counts"), ("governance", "governance_rule_counts")):
        out[layer] = {r["Rule"]: {"checks": r["Checks"], "pass": r["Pass"], "fail": r["Fail"]}
                      for r in v[key]["records"]}
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", default="data/raci_matrix.json", help="canonical matrix (default: %(default)s)")
    ap.add_argument("--report", help="write the JSON report to this path")
    ap.add_argument("--expected", help="compare the results with this report (e.g. reports/expected_validation_report.json)")
    ap.add_argument("--workbook-counts", help="compare with the counts in the workbook tab Validation "
                                              "(data/json/worksheets/08_validation.json)")
    ap.add_argument("--schema", help="also run a shape-only JSON Schema check (needs the jsonschema package)")
    ap.add_argument("--version", action="version", version=f"validate_raci.py {VALIDATOR_VERSION}")
    a = ap.parse_args()

    data = load(a.input)
    line_of = {r["id"]: r["line"] for r in data["roles"]}

    schema_status = None
    if a.schema:
        try:
            import jsonschema
        except ImportError:
            print("ERROR: --schema needs the jsonschema package (pip install jsonschema)", file=sys.stderr)
            return 2
        errors = list(jsonschema.Draft202012Validator(load(a.schema)).iter_errors(data))
        schema_status = {"schema": a.schema, "shape_errors": len(errors)}
        for e in errors[:10]:
            print(f"SCHEMA ERROR at {'/'.join(map(str, e.absolute_path))}: {e.message}", file=sys.stderr)

    pre = preconditions(data, line_of)
    layers = {
        "lifecycle": check_rows(data["lifecycle_activities"], line_of),
        "governance": check_rows(data["governance_responsibilities"], line_of),
    }
    report = {
        "validator": {"name": "validate_raci.py", "version": VALIDATOR_VERSION},
        "input": {"file": a.input.replace("\\", "/"), "sha256": sha256(a.input),
                  "schema_version": data.get("schema_version")},
        "rules": {k: v for k, v in RULES},
        "scope_note": "Structure only. The checks do not show that any assignment is correct.",
        "input_preconditions": pre,
        "results": layers,
        "all_rules_pass": all(v["fail"] == 0 for layer in layers.values() for v in layer.values())
                          and all(p["ok"] for p in pre),
    }

    # ---- human-readable output
    print(f"validate_raci.py {VALIDATOR_VERSION}  (Python {platform.python_version()})")
    print(f"Input: {report['input']['file']}  sha256={report['input']['sha256']}")
    for p in pre:
        print(f"  [{'ok' if p['ok'] else 'FAIL'}] precondition: {p['check']}" + (f" ({p['detail']})" if p["detail"] else ""))
    for layer, res in layers.items():
        print(f"\n{layer.capitalize()} layer")
        print(f"  {'Rule':<5}{'Checks':>8}{'Pass':>7}{'Fail':>6}  Name")
        for rule, name in RULES:
            x = res[rule]
            print(f"  {rule:<5}{x['checks']:>8}{x['pass']:>7}{x['fail']:>6}  {name}")
            if x["failures"]:
                print(f"        failing: {', '.join(x['failures'])}")
    print(f"\nResult: {'ALL RULES PASS' if report['all_rules_pass'] else 'FAILURES FOUND'}")

    ok = report["all_rules_pass"]

    if schema_status:
        print(f"Schema shape check (separate from R1-R5): {schema_status['shape_errors']} error(s)")
        ok = ok and schema_status["shape_errors"] == 0

    if a.workbook_counts:
        wb = workbook_counts(a.workbook_counts)
        diffs = []
        for layer in layers:
            for rule, _ in RULES:
                got = {k: layers[layer][rule][k] for k in ("checks", "pass", "fail")}
                if wb[layer].get(rule) != got:
                    diffs.append(f"{layer} {rule}: json={got} workbook={wb[layer].get(rule)}")
        print("Workbook tab Validation counts: " + ("MATCH" if not diffs else "DIFFER"))
        for d in diffs:
            print("  " + d)
        ok = ok and not diffs

    if a.expected:
        exp = load(a.expected)
        same = exp.get("results") == report["results"] and exp.get("input_preconditions") == report["input_preconditions"]
        same_in = exp.get("input", {}).get("sha256") == report["input"]["sha256"]
        print("Expected report: " + ("MATCH" if same and same_in else "DIFFER"))
        if not same_in:
            print("  input file checksum differs from the one in the expected report")
        ok = ok and same and same_in

    if a.report:
        Path(a.report).parent.mkdir(parents=True, exist_ok=True)
        with open(a.report, "w", encoding="utf-8", newline="\n") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
            f.write("\n")
        print(f"Report written to {a.report}")

    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())

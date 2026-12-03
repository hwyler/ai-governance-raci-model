#!/usr/bin/env python3
"""Export AI_Governance_RACI_Model_v2.xlsx to JSON.

Re-creates everything under data/ from the archived workbook:

  data/json/worksheets/NN_<tab>.json   lossless export of each worksheet
  data/raci_matrix.json                canonical matrix (input to validate_raci.py)
  data/iso42001_annex_a_crosswalk.json separate ISO/IEC 42001 Annex A crosswalk
  data/manifest.json                   tab-to-JSON manifest with SHA-256 checksums
  data/data_dictionary.json / .md      data dictionary

Only the format changes. Text is copied from the workbook cell by cell and is
never reworded, trimmed or normalised. Formulas are kept next to their cached
values. Output is deterministic (no timestamps), so repeated runs give
identical files.

Requires: Python 3.9+, openpyxl (tested with 3.1.5).

Usage (from the repository root):
  python scripts/export_xlsx_to_json.py
"""
import argparse
import datetime
import hashlib
import json
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

EXPORTER_VERSION = "1.0.0"
SCHEMA_VERSION = "1.0.0"
DEFAULT_XLSX = "data/source/AI_Governance_RACI_Model_v2.xlsx"

SHEETS = [  # (exact tab name, file stem)
    ("Introduction", "01_introduction"),
    ("RACI Lifecycle", "02_raci_lifecycle"),
    ("ISO42001 Reconciliation ", "03_iso42001_reconciliation"),  # trailing space is in the workbook
    ("Governance Layer", "04_governance_layer"),
    ("Roles", "05_roles"),
    ("Stages", "06_stages"),
    ("ISO42001 RACI Crosswalk", "07_iso42001_raci_crosswalk"),
    ("Validation", "08_validation"),
]


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def clean(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.isoformat()
    return v


def is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")


class Book:
    def __init__(self, xlsx):
        self.wf = openpyxl.load_workbook(xlsx)              # formulas
        self.wv = openpyxl.load_workbook(xlsx, data_only=True)  # cached values

    def val(self, sheet, ref):
        return clean(self.wv[sheet][ref].value)

    def formula(self, sheet, ref):
        v = self.wf[sheet][ref].value
        return v if is_formula(v) else None

    # ---- generic structured views ------------------------------------
    def table(self, sheet, header_row, first, last, c1="A", c2=None, drop_empty=True):
        """Rows first..last as records keyed by the header text of header_row."""
        wf, wv = self.wf[sheet], self.wv[sheet]
        c2 = c2 or get_column_letter(wf.max_column)
        cols = []
        for idx in range(openpyxl.utils.column_index_from_string(c1),
                         openpyxl.utils.column_index_from_string(c2) + 1):
            letter = get_column_letter(idx)
            h = clean(wv[f"{letter}{header_row}"].value)
            cols.append((letter, h if h not in (None, "") else f"col_{letter}"))
        if drop_empty:
            keep = []
            for letter, key in cols:
                if any(wv[f"{letter}{r}"].value is not None for r in range(header_row, last + 1)):
                    keep.append((letter, key))
            cols = keep
        records = []
        for r in range(first, last + 1):
            if all(wv[f"{l}{r}"].value is None for l, _ in cols):
                continue
            rec = {"_row": r}
            fx = {}
            for letter, key in cols:
                rec[key] = clean(wv[f"{letter}{r}"].value)
                f = self.formula(sheet, f"{letter}{r}")
                if f:
                    fx[key] = f
            if fx:
                rec["_formulas"] = fx
            records.append(rec)
        return {
            "header_row": header_row,
            "columns": [{"cell_column": l, "key": k} for l, k in cols],
            "records": records,
        }

    def text_rows(self, sheet, rows, label_col="A", text_col="C"):
        out = []
        for r in rows:
            lab = self.val(sheet, f"{label_col}{r}")
            txt = self.val(sheet, f"{text_col}{r}")
            if lab is None and txt is None:
                continue
            out.append({"_row": r, "label": lab, "text": txt})
        return out

    def cells(self, sheet):
        wf, wv = self.wf[sheet], self.wv[sheet]
        out = []
        for row in wf.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                item = {"ref": c.coordinate, "row": c.row, "col": c.column_letter}
                if is_formula(c.value):
                    item["formula"] = c.value
                    item["value"] = clean(wv[c.coordinate].value)
                else:
                    item["value"] = clean(c.value)
                out.append(item)
        return out


def sheet_export(bk, name, stem, xlsx_name, xlsx_hash, views):
    ws = bk.wf[name]
    nform = sum(1 for row in ws.iter_rows() for c in row if is_formula(c.value))
    return {
        "source_workbook": xlsx_name,
        "source_workbook_sha256": xlsx_hash,
        "sheet_name": name,
        "sheet_state": ws.sheet_state,
        "dimensions": ws.dimensions,
        "merged_ranges": sorted(str(m) for m in ws.merged_cells.ranges),
        "formula_cell_count": nform,
        "note": "cells[] is the complete lossless export (formula plus cached value). "
                "views{} regroups the same cells into tables; it adds no content.",
        "views": views,
        "cells": bk.cells(name),
    }


def build(root, xlsx_rel):
    xlsx = root / xlsx_rel
    xlsx_hash = sha256(xlsx)
    bk = Book(xlsx)
    names = bk.wf.sheetnames
    assert names == [n for n, _ in SHEETS], f"unexpected worksheets: {names}"
    S_INTRO, S_LC, S_REC, S_GOV, S_ROLES, S_STAGES, S_XW, S_VAL = names

    # ------------------------------------------------------------ views
    lc_last = 163
    gov_last = 32
    views = {}

    views[S_INTRO] = {
        "title": bk.val(S_INTRO, "A1"),
        "key_value": [{"_row": r, "label": bk.val(S_INTRO, f"A{r}"), "text": bk.val(S_INTRO, f"B{r}")}
                      for r in range(3, 9)],
    }

    lc_roles = []
    for col in range(9, 27):  # I..Z
        L = get_column_letter(col)
        lc_roles.append({"cell_column": L, "id": bk.val(S_LC, f"{L}5"), "name": bk.val(S_LC, f"{L}4")})
    group_hdr = {ref: bk.val(S_LC, ref) for ref in ("I3", "Q3", "X3", "Y3", "AA3")}
    views[S_LC] = {
        "title": bk.val(S_LC, "A1"),
        "note": bk.val(S_LC, "A2"),
        "group_headers": group_hdr,
        "role_columns": lc_roles,
        "matrix": bk.table(S_LC, 5, 6, lc_last, "A", "AF"),
    }

    views[S_REC] = {
        "title": bk.val(S_REC, "A1"),
        "text_blocks": bk.text_rows(S_REC, range(3, 6), "A", "B"),
        "mapping_table": bk.table(S_REC, 7, 8, bk.wf[S_REC].max_row, "A", "H"),
    }

    gov_roles = []
    for col in range(3, 23):  # C..V
        L = get_column_letter(col)
        gov_roles.append({"cell_column": L, "id": bk.val(S_GOV, f"{L}5"), "name": bk.val(S_GOV, f"{L}4")})
    views[S_GOV] = {
        "title": bk.val(S_GOV, "A1"),
        "note": bk.val(S_GOV, "A2"),
        "group_headers": {ref: bk.val(S_GOV, ref) for ref in ("C3", "K3", "R3", "S3", "U3", "W3", "AB3")},
        "role_columns": gov_roles,
        "matrix": bk.table(S_GOV, 5, 6, gov_last, "A", "AF"),
    }

    views[S_ROLES] = {"title": bk.val(S_ROLES, "A1"), "roles": bk.table(S_ROLES, 3, 4, 23, "A", "I")}
    views[S_STAGES] = {"title": bk.val(S_STAGES, "A1"), "stages": bk.table(S_STAGES, 3, 4, 14, "A", "C")}

    xw = S_XW
    views[xw] = {
        "titles": {f"A{r}": bk.val(xw, f"A{r}") for r in (1, 9, 12, 21, 64, 65, 86, 98, 114, 123, 312)},
        "document_properties": bk.text_rows(xw, range(3, 7)),
        "contents": [bk.val(xw, f"{c}7") for c in "CDEFGHI"],
        "description": bk.val(xw, "A10"),
        "method": bk.text_rows(xw, range(13, 20)),
        "table_1_note": bk.val(xw, "A22"),
        "table_1_control_matrix": bk.table(xw, 23, 24, 61, "A", "N"),
        "role_codes_note": bk.val(xw, "A62"),
        "table_2_metrics": bk.table(xw, 66, 67, 84, "A", "F"),
        "table_3_by_control_area": bk.table(xw, 87, 88, 96, "A", "J"),
        "table_4_by_stage_or_layer": bk.table(xw, 99, 100, 110, "A", "J"),
        "final_analysis": bk.text_rows(xw, range(115, 122)),
        "table_5_note": bk.val(xw, "A124"),
        "table_5_reverse_trace": bk.table(xw, 125, 126, 310, "A", "N"),
        "annex_b": bk.text_rows(xw, range(313, 319)),
    }

    views[S_VAL] = {
        "title": bk.val(S_VAL, "A1"),
        "note": bk.val(S_VAL, "A2"),
        "lifecycle_rule_counts_title": bk.val(S_VAL, "A4"),
        "lifecycle_rule_counts": bk.table(S_VAL, 5, 6, 10, "A", "E"),
        "governance_rule_counts_title": bk.val(S_VAL, "A12"),
        "governance_rule_counts": bk.table(S_VAL, 13, 14, 18, "A", "E"),
        "atomicity_screen_title": bk.val(S_VAL, "A21"),
        "atomicity_screen_note": bk.val(S_VAL, "B22"),
        "atomicity_screen_hits": [
            {"_row": r, "id": bk.val(S_VAL, f"A{r}"), "statement": bk.val(S_VAL, f"B{r}"),
             "flag": bk.val(S_VAL, f"C{r}")} for r in range(23, 29)],
    }

    # ---------------------------------------------------- worksheet JSON
    out = root / "data" / "json" / "worksheets"
    manifest_tabs = []
    for i, (name, stem) in enumerate(SHEETS):
        obj = sheet_export(bk, name, stem, xlsx.name, xlsx_hash, views[name])
        p = out / f"{stem}.json"
        write_json(p, obj)
        manifest_tabs.append({
            "order": i + 1,
            "tab_name": name,
            "tab_name_note": "exact name, including any trailing space" if name != name.strip() else "exact name",
            "json_file": p.relative_to(root).as_posix(),
            "dimensions": obj["dimensions"],
            "non_empty_cells": len(obj["cells"]),
            "formula_cells": obj["formula_cell_count"],
            "merged_ranges": len(obj["merged_ranges"]),
            "sha256": sha256(p),
        })

    # ------------------------------------------------- canonical matrix
    roles = []
    for rec in views[S_ROLES]["roles"]["records"]:
        roles.append({"id": rec["ID"], "name": rec["Role"], "line": rec["Line"], "description": rec["Description"]})
    role_line = {r["id"]: r["line"] for r in roles}
    # column headers in both matrices must agree with the Roles tab
    name_of = {r["id"]: r["name"] for r in roles}
    for rc in lc_roles + gov_roles:
        assert name_of[rc["id"]] == rc["name"], (rc, name_of[rc["id"]])

    stages = [{"id": r["ID"], "name": r["Stage"]}
              for r in views[S_STAGES]["stages"]["records"] if r["ID"] is not None]

    lifecycle = []
    for rec in views[S_LC]["matrix"]["records"]:
        raci = {rc["id"]: rec[rc["id"]] for rc in lc_roles if rec.get(rc["id"]) is not None}
        lifecycle.append({
            "id": rec["ID"],
            "stage": rec["Stage"],
            "activity": rec["Activity"],
            "artifacts_documentation": rec["Artifacts / documentation"],
            "filter_predictive_ai_ml": rec["Predictive AI (ML) filter"],
            "filter_generative_ai": rec["Generative AI filter"],
            "filter_agentic_ai": rec["Agentic AI filter"],
            "explanation": rec["Explanation"],
            "raci": raci,
            "notes": rec["Notes"],
        })

    governance = []
    for rec in views[S_GOV]["matrix"]["records"]:
        raci = {rc["id"]: rec[rc["id"]] for rc in gov_roles if rec.get(rc["id"]) is not None}
        governance.append({
            "id": rec["ID"],
            "responsibility": rec["Responsibility"],
            "raci": raci,
            "legacy": {"a": rec["Legacy A"], "r": rec["Legacy R"], "c": rec["Legacy C"], "i": rec["Legacy I"]},
            "mapping_note": rec["Mapping note"],
        })

    canonical = {
        "schema_version": SCHEMA_VERSION,
        "title": bk.val(S_LC, "A1"),
        "source_workbook": {"file": xlsx.name, "sha256": xlsx_hash},
        "codes": {"R": "Responsible", "A": "Accountable", "C": "Consulted", "I": "Informed"},
        "role_lines": ["First", "Second", "Third", "Governance", "External"],
        "roles": roles,
        "lifecycle_role_ids": [rc["id"] for rc in lc_roles],
        "governance_role_ids": [rc["id"] for rc in gov_roles],
        "stages": stages,
        "lifecycle_activities": lifecycle,
        "governance_responsibilities": governance,
    }
    p = root / "data" / "raci_matrix.json"
    write_json(p, canonical)
    canonical_entry = {"json_file": "data/raci_matrix.json", "sha256": sha256(p),
                       "counts": {"roles": len(roles), "stages": len(stages),
                                  "lifecycle_activities": len(lifecycle),
                                  "governance_responsibilities": len(governance)}}

    # ----------------------------------------------------- crosswalk JSON
    xwv = views[xw]
    crosswalk = {
        "schema_version": SCHEMA_VERSION,
        "source_workbook": {"file": xlsx.name, "sha256": xlsx_hash},
        "source_tabs": [S_XW, S_REC],
        "standard": "ISO/IEC 42001:2023, Annex A",
        "note": "Content of the tabs 'ISO42001 RACI Crosswalk' and 'ISO42001 Reconciliation ' regrouped "
                "as tables. Wording is unchanged. Formula text and cached values are both kept. "
                "Control wording is third-party material (see LICENSE-DATA.md).",
        "crosswalk_tab": {k: v for k, v in xwv.items()},
        "reconciliation_tab": {
            "title": views[S_REC]["title"],
            "text_blocks": views[S_REC]["text_blocks"],
            "mapping_table": views[S_REC]["mapping_table"],
        },
    }
    p = root / "data" / "iso42001_annex_a_crosswalk.json"
    write_json(p, crosswalk)
    crosswalk_entry = {"json_file": "data/iso42001_annex_a_crosswalk.json", "sha256": sha256(p),
                       "annex_a_controls": len(xwv["table_1_control_matrix"]["records"]),
                       "reverse_trace_rows": len(xwv["table_5_reverse_trace"]["records"])}

    # ------------------------------------------------------ dictionary
    dd = data_dictionary()
    write_json(root / "data" / "data_dictionary.json", dd)
    (root / "data" / "data_dictionary.md").write_text(render_dd(dd), encoding="utf-8", newline="\n")

    # --------------------------------------------------------- manifest
    manifest = {
        "manifest_version": "1.0.0",
        "exporter": {"script": "scripts/export_xlsx_to_json.py", "version": EXPORTER_VERSION,
                     "openpyxl": openpyxl.__version__},
        "source_workbook": {"file": xlsx_rel, "sha256": xlsx_hash, "tabs": len(SHEETS)},
        "tab_to_json": manifest_tabs,
        "derived_files": {
            "canonical_matrix": canonical_entry,
            "crosswalk": crosswalk_entry,
            "data_dictionary": {"json_file": "data/data_dictionary.json",
                                "markdown_file": "data/data_dictionary.md",
                                "sha256": sha256(root / "data" / "data_dictionary.json")},
        },
        "checksums_file": "SHA256SUMS",
    }
    write_json(root / "data" / "manifest.json", manifest)
    print(f"Exported {len(SHEETS)} worksheets, canonical matrix "
          f"({len(lifecycle)} activities, {len(governance)} governance responsibilities), "
          f"crosswalk ({crosswalk_entry['annex_a_controls']} controls), manifest.")


def data_dictionary():
    return {
        "dictionary_version": "1.0.0",
        "codes": {"R": "Responsible", "A": "Accountable", "C": "Consulted", "I": "Informed"},
        "lines": {"First": "First line (operational management)", "Second": "Second line (specialized support)",
                  "Third": "Third line", "Governance": "Governance bodies", "External": "External context"},
        "files": {
            "data/raci_matrix.json": {
                "description": "Canonical input to validate_raci.py. Built from the tabs RACI Lifecycle, "
                               "Governance Layer, Roles and Stages. Rule-check columns (formulas) are not copied; "
                               "they are recomputed by the validator.",
                "fields": {
                    "schema_version": "Version of this JSON layout (string).",
                    "title": "Cell A1 of tab RACI Lifecycle.",
                    "source_workbook": "File name and SHA-256 of the workbook this file was built from.",
                    "codes": "The four allowed cell codes.",
                    "role_lines": "Allowed values of roles[].line.",
                    "roles": "Array. One object per role: id, name, line, description (tab Roles, columns A-D).",
                    "lifecycle_role_ids": "Role ids in the column order of tab RACI Lifecycle (I to Z).",
                    "governance_role_ids": "Role ids in the column order of tab Governance Layer (C to V).",
                    "stages": "Array of {id, name} (tab Stages, columns A-B).",
                    "lifecycle_activities": "Array, one object per row 6-163 of tab RACI Lifecycle.",
                    "lifecycle_activities[].id": "Column A, ID.",
                    "lifecycle_activities[].stage": "Column B, Stage.",
                    "lifecycle_activities[].activity": "Column C, Activity.",
                    "lifecycle_activities[].artifacts_documentation": "Column D, Artifacts / documentation.",
                    "lifecycle_activities[].filter_predictive_ai_ml": "Column E, Predictive AI (ML) filter (Yes or Conditional).",
                    "lifecycle_activities[].filter_generative_ai": "Column F, Generative AI filter.",
                    "lifecycle_activities[].filter_agentic_ai": "Column G, Agentic AI filter.",
                    "lifecycle_activities[].explanation": "Column H, Explanation (null when empty).",
                    "lifecycle_activities[].raci": "Object role id -> code. Only filled cells (columns I-Z) are present; an absent role means an empty cell.",
                    "lifecycle_activities[].notes": "Column AF, Notes (null when empty). Not machine-checked.",
                    "governance_responsibilities": "Array, one object per row 6-32 of tab Governance Layer.",
                    "governance_responsibilities[].id": "Column A, ID.",
                    "governance_responsibilities[].responsibility": "Column B, Responsibility.",
                    "governance_responsibilities[].raci": "Object role id -> code, columns C-V (includes BOARD and CEO).",
                    "governance_responsibilities[].legacy": "Columns AB-AE: Legacy A, R, C, I (free text, as in the workbook).",
                    "governance_responsibilities[].mapping_note": "Column AF, Mapping note.",
                },
            },
            "data/iso42001_annex_a_crosswalk.json": {
                "description": "Separate ISO/IEC 42001 Annex A crosswalk. Regroups tabs 'ISO42001 RACI Crosswalk' and "
                               "'ISO42001 Reconciliation ' into tables; each table has columns[] (key = header text) and records[]. "
                               "Each record has _row (worksheet row) and, where the cell holds a formula, _formulas{key: formula}; "
                               "the record value is the cached value stored in the workbook.",
                "fields": {
                    "crosswalk_tab.table_1_control_matrix": "38 Annex A controls (rows 24-61).",
                    "crosswalk_tab.table_2_metrics": "Coverage and integrity metrics (rows 67-84).",
                    "crosswalk_tab.table_3_by_control_area": "Coverage by Annex A area (rows 88-96).",
                    "crosswalk_tab.table_4_by_stage_or_layer": "Control-type activities by stage or layer (rows 100-110).",
                    "crosswalk_tab.table_5_reverse_trace": "Reverse trace of every RACI activity and governance responsibility (rows 126-310).",
                    "crosswalk_tab.method / final_analysis / annex_b": "Text blocks, label + text, in worksheet order.",
                    "reconciliation_tab.mapping_table": "Tab 'ISO42001 Reconciliation ' rows 8 onward, columns A-H (header row 7). Column keys col_E to col_H have no header in the workbook.",
                },
            },
            "data/json/worksheets/*.json": {
                "description": "One file per worksheet; see manifest.json for the tab-to-file map.",
                "fields": {
                    "sheet_name": "Exact worksheet name (tab 3 ends with a space).",
                    "dimensions": "Used range as reported by the workbook.",
                    "merged_ranges": "Merged cell ranges.",
                    "formula_cell_count": "Number of formula cells in the tab.",
                    "cells[]": "Every non-empty cell: ref, row, col, value (cached value for formulas), formula (when present).",
                    "views": "The same cells regrouped as tables. No added content.",
                },
            },
            "data/manifest.json": {
                "description": "Tab-to-JSON manifest: workbook checksum, one entry per worksheet with its JSON file, "
                               "dimensions, cell counts and SHA-256, plus entries for the derived files.",
                "fields": {},
            },
            "reports/expected_validation_report.json": {
                "description": "Expected output of validate_raci.py for data/raci_matrix.json (deterministic; no timestamps).",
                "fields": {},
            },
        },
        "rules": {
            "R1": "Single accountability: exactly one A per activity.",
            "R2": "Single responsibility: exactly one R per activity.",
            "R3": "Atomic cell values: each filled cell holds exactly one of R, A, C, I.",
            "R4": "Independent assurance: the role with A is not in the third line.",
            "R5": "First-line delivery: if a first-line role has R, the role with A is in the first line or in a governance body.",
            "note": "Rules are implemented in scripts/validate_raci.py. They are not JSON Schema checks.",
        },
    }


def render_dd(dd):
    L = ["# Data dictionary", "",
         "Generated by `scripts/export_xlsx_to_json.py`. Edit the script, not this file.", "",
         "## Codes", ""]
    for k, v in dd["codes"].items():
        L.append(f"- `{k}`: {v}")
    L += ["", "## Role lines", ""]
    for k, v in dd["lines"].items():
        L.append(f"- `{k}`: {v}")
    L += ["", "## Structural rules (R1 to R5)", ""]
    for k, v in dd["rules"].items():
        L.append(f"- **{k}**: {v}" if k != "note" else f"\n{v}")
    L += ["", "## Files", ""]
    for f, d in dd["files"].items():
        L += [f"### `{f}`", "", d["description"], ""]
        if d["fields"]:
            L += ["| Field | Meaning |", "|---|---|"]
            for k, v in d["fields"].items():
                L.append(f"| `{k}` | {v} |")
            L.append("")
    return "\n".join(L) + "\n"


def write_checksums(root):
    lines = []
    for p in sorted(root.rglob("*")):
        rel = p.relative_to(root).as_posix()
        if p.is_dir() or rel == "SHA256SUMS" or rel.startswith(".git/") or "__pycache__" in rel:
            continue
        lines.append(f"{sha256(p)}  {rel}")
    (root / "SHA256SUMS").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(f"Wrote SHA256SUMS ({len(lines)} files)")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--root", default=".", help="repository root (default: current directory)")
    ap.add_argument("--xlsx", default=DEFAULT_XLSX, help="workbook path relative to root")
    ap.add_argument("--checksums", action="store_true", help="also (re)write SHA256SUMS for the whole repository")
    a = ap.parse_args()
    root = Path(a.root).resolve()
    build(root, a.xlsx)
    if a.checksums:
        write_checksums(root)


if __name__ == "__main__":
    sys.exit(main())

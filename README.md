# AI Governance RACI Model: supporting data, JSON exports and validator

Supporting material for the AI Governance RACI Model (lifecycle matrix, governance layer, and the ISO/IEC 42001 Annex A control reconciliation and traceability matrix). It holds the original Excel workbook, a JSON export of every worksheet, the canonical `raci_matrix.json`, the validator for the structural rules R1 to R5, and the expected validation report.

Only the format of the workbook content was changed. Wording is copied cell by cell.

| | |
|---|---|
| Author | Hernan Huwyler |
| Release analysed in the paper | `v1.0.0` (the commit is shown on the GitHub release page) |
| Archived DOI (cite this) |  https://zenodo.org/records/24779774 |
| Working repository | https://github.com/YOUR-GITHUB-USERNAME/ai-governance-raci-model |
| Licence | Code: MIT (`LICENSE`). Data and documentation: CC BY 4.0 (`LICENSE-DATA.md`) |

> **Replace before publication:** `YOUR-GITHUB-USERNAME` and ` https://zenodo.org/records/24779774X` are placeholders. Run `grep -rn "YOUR-GITHUB-USERNAME" .` to find every one.

## Contents

```
README.md                      this file
CITATION.cff, .zenodo.json     citation and archive metadata
LICENSE, LICENSE-DATA.md       licences
SHA256SUMS                     checksum of every file in the release
data/
  source/AI_Governance_RACI_Model_v2.xlsx      original workbook (unchanged)
  json/worksheets/01_..08_*.json               one JSON file per worksheet (lossless)
  raci_matrix.json                             canonical matrix: input to the validator
  iso42001_annex_a_crosswalk.json              separate ISO/IEC 42001 Annex A crosswalk
  manifest.json                                tab-to-JSON manifest with SHA-256 checksums
  data_dictionary.json / data_dictionary.md    data dictionary
schema/raci_matrix.schema.json                 JSON Schema 1.0.0, shape only (see below)
scripts/
  validate_raci.py                             checks R1 to R5
  export_xlsx_to_json.py                       rebuilds data/ from the workbook
reports/
  expected_validation_report.json              expected result (JSON, deterministic)
  expected_validation_output.txt               expected console output
```

The tab-to-JSON map is in `data/manifest.json`:

| # | Worksheet (exact name) | JSON file |
|---|---|---|
| 1 | Introduction | `data/json/worksheets/01_introduction.json` |
| 2 | RACI Lifecycle | `data/json/worksheets/02_raci_lifecycle.json` |
| 3 | ISO42001 Reconciliation (name ends with a space) | `data/json/worksheets/03_iso42001_reconciliation.json` |
| 4 | Governance Layer | `data/json/worksheets/04_governance_layer.json` |
| 5 | Roles | `data/json/worksheets/05_roles.json` |
| 6 | Stages | `data/json/worksheets/06_stages.json` |
| 7 | ISO42001 RACI Crosswalk | `data/json/worksheets/07_iso42001_raci_crosswalk.json` |
| 8 | Validation | `data/json/worksheets/08_validation.json` |

Each worksheet file lists every non-empty cell (`cells[]`, with the formula and its cached value) and regroups the same cells as tables (`views`). Field meanings are in `data/data_dictionary.md`.

## Reproduce the structural checks

**Environment.** Python 3.13.18 (the version used for the reported results). The validator uses the standard library only, so there is nothing to install. The scripts use no syntax newer than Python 3.9, but only 3.13 was tested.

**Command** (run from the repository root):

```bash
python scripts/validate_raci.py --input data/raci_matrix.json \
  --expected reports/expected_validation_report.json \
  --workbook-counts data/json/worksheets/08_validation.json
```

Exit code 0 means every rule passes, the result equals the expected report, and the counts equal those stored in the workbook tab Validation.

**Expected output** (`reports/expected_validation_output.txt`; the Python version on the first line depends on your machine):

```
Input: data/raci_matrix.json  sha256=30b6e1922cf05caaec2dbb32ec30cb8f49062ade13238bba8aadfbb2f9063660

Lifecycle layer
  Rule   Checks   Pass  Fail  Name
  R1        158    158     0  Single accountability (checks = activities)
  R2        158    158     0  Single responsibility (checks = activities)
  R3        852    852     0  Atomic cell values (checks = filled cells)
  R4        158    158     0  Independent assurance (checks = activities)
  R5        158    158     0  No second-line accountability for first-line delivery (checks = activities)

Governance layer
  Rule   Checks   Pass  Fail  Name
  R1         27     27     0  Single accountability (checks = activities)
  R2         27     27     0  Single responsibility (checks = activities)
  R3         85     85     0  Atomic cell values (checks = filled cells)
  R4         27     27     0  Independent assurance (checks = activities)
  R5         27     27     0  No second-line accountability for first-line delivery (checks = activities)

Result: ALL RULES PASS
Workbook tab Validation counts: MATCH
Expected report: MATCH
```

(The real output also lists seven input preconditions, all `ok`.)

### The rules

- **R1** Single accountability: exactly one A per activity.
- **R2** Single responsibility: exactly one R per activity.
- **R3** Atomic cell values: each filled cell holds exactly one of R, A, C, I.
- **R4** Independent assurance: the role with A is not in the third line.
- **R5** First-line delivery: if a first-line role has R, the role with A is in the first line or in a governance body.

The checks show structure only. They do not show that any assignment is correct. Role lines (First, Second, Third, Governance, External) come from the `line` field of `roles[]` in `raci_matrix.json`. R3 compares codes exactly, so a lower-case `r` fails here, whereas Excel's COUNTIF ignores case.

### JSON Schema is not the validator

R1 to R5 are implemented in `scripts/validate_raci.py`. They are **not** JSON Schema checks. `schema/raci_matrix.schema.json` (version 1.0.0, JSON Schema 2020-12) only checks the shape of the input (required fields and types). It is optional: `python scripts/validate_raci.py --schema schema/raci_matrix.schema.json` (needs `jsonschema`, tested with 4.26.0).

### Rebuild the JSON from the workbook (optional)

```bash
pip install -r requirements-optional.txt     # openpyxl 3.1.5
python scripts/export_xlsx_to_json.py --checksums
git status                                   # no changes expected
```

The export is deterministic, so a clean rebuild produces files identical to the release. `sha256sum -c SHA256SUMS` verifies the archive.

## Notes on the source workbook (archived unchanged)

- The tab Introduction mentions further tabs "Decision Log" and "Review Flags" and a source-workbook block in Validation. This version of the workbook has eight tabs and does not contain them.
- In tab "ISO42001 Reconciliation ", the alignment comment of the first row (A.2.2) is in column H, not column D.
- The atomicity screen in the tab Validation is a heuristic for review by hand. It is exported but not re-run by the validator.

## How to cite

Use the DOI of the archived release, not the GitHub address:

> Huwyler, H. (2026). *ISO/IEC 42001 Annex A to AI Governance RACI Model: Control Reconciliation and Traceability Matrix* (supporting data and validation code) (Version 1.0.0) [Data set and software]. Zenodo. https://doi.org/10.5281/zenodo.XXXXXXX

Machine-readable metadata is in `CITATION.cff`.

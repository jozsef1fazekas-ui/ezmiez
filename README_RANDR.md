# Gage R&R Builder — README

**Project:** `randr_builder_checked` · Windows executable: `randr_builder.exe`

Imports a fixed 10-folder × 10-DCL measurement study into Excel workbooks,
with up to 50 characteristics per workbook. The builder retains the existing
template's statistical formulas rather than implementing a new R&R method.

## 1. Quick start

```text
RR_study\
    randr_builder.exe
    tolerance_config.json
    01\
        repeat01.dcl ... repeat10.dcl
    02\
        repeat01.dcl ... repeat10.dcl
    ...
    10\
        repeat01.dcl ... repeat10.dcl
```

Use folders `1`–`10` or `01`–`10`, not both aliases for the same folder.
Each must contain exactly 10 DCLs for a normal run. Double-click the EXE or
run in PowerShell:

```powershell
.\randr_builder.exe --check
.\randr_builder.exe
```

The first command validates and writes audits only; inspect those before
running generation. Debug lines are enabled by default and the executable
asks for ENTER on exit unless `--no-pause` is supplied.

The input/output root defaults to the script/EXE directory. Only DCLs
directly in the numbered folders are read; this is not a recursive search.
Run the chroma splitter first if the files contain combined X_Y pairs.

## 2. COMMAND-LINE CONFIGURATION — quick reference

These are executable arguments (flags), not native PowerShell cmdlets.
Examples use PowerShell. Quote paths containing spaces.

| Argument | Default | Effect |
| --- | --- | --- |
| **`--root PATH`** | EXE/script directory | Select the parent of numbered folders; outputs also go here. |
| **`--template PATH`** | NAS `base_rr.xlsx` | Use a different R&R template. |
| **`--tolerance-config PATH`** | Auto-discovery | Load a specific tolerance JSON. |
| **`--check`** | Off | Validate inputs and write three CSV audits; no XLSX or intermediate TXT files generated. Does not verify the actual template. |
| **`--allow-incomplete`** | Off | Allow fewer than 10 files per folder, leaving trailing slots blank. Import preview only. |
| **`--accept-inferred`** | Off | Allow reviewed, unresolved zero-width limits to remain in the output. Does not make their tolerance-based statistics valid. |
| **`--quiet`** | Off | Suppress `[DEBUG]` messages; summaries and warnings remain. |
| **`--no-pause`** | Off | Skip ENTER prompt, especially in automation. |
| **`--help`** / **`-h`** | — | Display usage. |

**R&R is strict by default.** There is no `--strict-limits` option and no
option to automatically discard mismatching DCLs or change the 10×10 layout.
`--allow-incomplete` does not bypass signature, unit or tolerance validation,
and does not permit more than 10 files per folder.

### Copy/paste commands

**Validate a study without producing workbooks:**

```powershell
.\randr_builder.exe --check
```

**Select a study directory:**

```powershell
.\randr_builder.exe --root "C:\RR\Study 01"
```

**Use a local template:**

```powershell
.\randr_builder.exe --template "C:\Templates\base_rr.xlsx"
```

**Choose the tolerance configuration:**

```powershell
.\randr_builder.exe --tolerance-config "C:\Configs\product_a.json"
```

**Preview incomplete input (not a completed statistical study):**

```powershell
.\randr_builder.exe --check --allow-incomplete
.\randr_builder.exe --allow-incomplete
```

**Only after reviewing intentional zero-width limits:**

```powershell
.\randr_builder.exe --accept-inferred
```

**Automated validation with explicit configuration:**

```powershell
.\randr_builder.exe --root "C:\RR\Study 01" --tolerance-config "C:\Configs\product_a.json" --check --quiet --no-pause
$LASTEXITCODE
```

**Automated workbook generation:**

```powershell
.\randr_builder.exe --root "C:\RR\Study 01" --template "C:\Templates\base_rr.xlsx" --tolerance-config "C:\Configs\product_a.json" --quiet --no-pause
$LASTEXITCODE
```

**Help / Python execution:**

```powershell
.\randr_builder.exe --help --no-pause
python .\main.py --check --no-pause
```

Success returns exit code 0; caught fatal errors return 1; invalid CLI
arguments normally return 2.

## 3. Build / installation

Project files: `main.py`, `tolerance_policy.py`, `tolerance_config.json`.
From the project directory on Windows:

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder main.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
```

Place the EXE and JSON beside numbered folders, or use `--root` from a
central installation. Keep the console build. Changes to Python source
require recompilation; external JSON edits do not.

Default template:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\base_rr.xlsx
```

Use a clean template with worksheet `FICHIER DE MESU`, and without a
preexisting reserved `RR NONMEASUREMENT` worksheet.

## 4. Fixed study layout and validation

- Reference: first available DCL, ordered by numbered folder and then
  case-insensitive filename sort. Every other DCL must match characteristic
  name/order, record count, nominal and raw tolerance strings.
- Unlike Cpk, mismatches and conflicting units stop the run; no DCL is dropped
  or shifted to fill a missing position.
- `--allow-incomplete` pads each numbered folder at the end. The program cannot
  infer the identity of a missing middle repeat. Use a genuine study with
  confirmed part/operator/repeat mapping, not arbitrary production samples.

| Setting | Fixed value in source |
| --- | --- |
| `FOLDER_COUNT` | 10 |
| `FILES_PER_FOLDER` | 10 |
| `GROUP_SIZE` | 50 characteristics per workbook |
| `SHEET_NAME` | `FICHIER DE MESU` |
| `FIRST_COL` | F |
| `FIRST_ROW` | 5 |

Template layout: row 1 characteristic name, rows 2/3 LSL/USL, row 4 template
units, rows 5–104 observations; columns F–BC for up to 50 characteristics.
Changing these constants requires coordinated template/formula changes, not just
a JSON edit. The actual study design is not inferred by the program.

## 5. Non-measurement and chroma treatment

| Characteristic | Numerical input sheet | Original observations |
| --- | --- | --- |
| Genuine numerical measurement | Retained with calculated limits | Retained |
| Recognized process step with zero nominal / zero-width placeholder | Name retained; limits and observations blank | `RR NONMEASUREMENT` and `merged.txt` |
| `VTAEPN[]` with equal nonnumeric expected identifiers and `nom_nom` | Name retained; limits and observations blank | `RR NONMEASUREMENT` and `merged.txt` |
| Split chroma X/Y without limits | Numeric observations retained, limits blank | Retained |
| Unknown zero-width specification | Fatal by default; `--accept-inferred` retains limits | Retained if generated |
| Other text or missing observations | Text preserved or blank, flagged in audit | Retained as raw text in intermediates |

The 47 process names match the Cpk builder. Genuine nonzero-width limits
are not hidden merely because a name is listed. Some classifications were
inferred from source data and require engineering confirmation.

In the separate `RR NONMEASUREMENT` worksheet, observations occupy the same
row/column positions as the input sheet; missing tokens are normalized to blank.
The `merged.txt` file retains original raw text. Split coordinate R&R may
be suitable for variation-based analysis; tolerance-based R&R requires a
valid tolerance interval. The template's handling of blank input columns and
missing limits has not been verified on the actual NAS template.

## 6. Output files and eligibility audit

| Output | Purpose |
| --- | --- |
| `generated__rr_1_50.xlsx`, `generated__rr_51_100.xlsx`, … | One workbook per block of up to 50 characteristics. |
| `rr_sources.csv` | 100 fixed Excel observation rows with folder, repeat slot and DCL filename. |
| `rr_limit_audit.csv` | Raw/calculated limits and review reasons. |
| `rr_characteristic_audit.csv` | Numeric observation counts, missing/text counts, eligibility and workbook/column mapping. |
| `merged.txt` | Raw observations for all characteristic rows and all fixed slots. |
| `limits.txt` | Transposed raw and calculated specification metadata. |
| `output_multi_col.txt` | Per-folder raw observation matrix, inside each existing numbered folder. |

`--check` produces the three CSV audits once DCL collection succeeds. It may
still fail on unresolved limit review after writing those audits. It does not
write the TXT intermediates or open the Excel template.

| `import_status` | Interpretation |
| --- | --- |
| `NUMERIC_CANDIDATE` | Complete numerical observations and two-sided limits. Not proof of a valid R&R study. |
| `EXCLUDED_NONMEASUREMENT` | Recognized process step / categorical identifier. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Complete numeric observations without a full tolerance interval. |
| `INCOMPLETE_OR_NONNUMERIC` | Missing slots, missing readings or text readings. |
| `REVIEW_LIMITS` | Limits need review (when not already excluded/incomplete). |

Workbooks are staged before publication, but replacement is atomic per file,
not across the whole report set. Old output files may remain after a failed
or shorter run. Check exit status, timestamps and audits. No DCL is modified.

## 7. Shared tolerance configuration — `tolerance_config.json`

Both projects use identical `tolerance_policy.py` and `tolerance_config.json` files.
The Python module is bundled when compiling. Keep the JSON external and editable;
JSON-only changes do not require recompilation.

**Configuration file precedence (highest first):**

1. `--tolerance-config "PATH\file.json"`
2. `tolerance_config.json` in the input root (`--root`)
3. `tolerance_config.json` beside the script or executable
4. Built-in defaults (percentage mode with the same three absolute patterns)

Only one configuration is loaded; files are not merged. An explicitly selected missing
or invalid file causes an error. Read the console's `Tolerance configuration:` line
to verify which policy is active.

### Shipped JSON (unchanged)

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

### Editable keys

| JSON key | Accepted values / purpose |
| --- | --- |
| **`default_numeric_mode`** | `"relative"` (alias `"percent"`), `"absolute"` or `"require_explicit"`. Applies to numeric nominals not otherwise classified. |
| **`absolute_patterns`** | List of regex patterns for characteristics whose raw limits are actual LSL/USL values. |
| **`relative_patterns`** | List of regex patterns for percentage tolerances. |
| **`name_overrides`** | Object mapping exact characteristic names to `"absolute"` or `"relative"`/`"percent"`. Case-insensitive. Applies to every occurrence of that name. |
| **`index_overrides`** | Object mapping quoted, positive, 1-based DCL record positions to `"absolute"` or `"relative"`/`"percent"`. The header is not a record. |

**Precedence inside the policy:** index override → name override → regex pattern →
`nom_nom` convention (absolute) → numeric default. An explicit `%` marker selects
percentage mode, but conflicts with any already selected absolute mode (including
the `nom_nom` convention). Matching both pattern lists is an error unless an
index/name override already resolves the mode. Patterns are case-insensitive
full matches, not substring searches.

### Example: an alternative, explicitly selected JSON

This is illustrative, **not a recommended change to your engineering tolerances**.
Only use overrides confirmed by the test specification.

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {"EXAMPLE_VOLTAGE": "absolute"},
  "index_overrides": {"80": "relative"}
}
```

JSON requires double quotes, doubled backslashes in regex strings, no comments
and no trailing commas. Index overrides refer to the current DCL layout, so
recheck them after chroma splitting, a test-program revision or a change in
record order. Do not copy index overrides blindly between products.

### Interpretation of limits

| Nominal / raw lower / raw upper | Mode | Calculated LSL / USL |
| --- | --- | --- |
| `100 / 5 / 10` | Relative | `95 / 110` |
| `100 / 95 / 110` | Absolute | `95 / 110` |
| `nom_nom / 7.225e-07 / 9.775e-07` | Absolute by convention | `7.225e-07 / 9.775e-07` |
| `100 / -1 / 10` | Relative | blank / `110` |
| `0 / 10 / 10` | Relative | `0 / 0` (zero-width; review or known process step) |

Relative formula: `LSL = nominal - abs(nominal) × lower/100`;
`USL = nominal + abs(nominal) × upper/100`.

Missing tokens are blank, `-`, `nan`, `n/a`, `none`, and `null` (case-insensitive).
The numeric `-1` is a no-limit sentinel **only in percentage mode**; in absolute
mode it is a real numeric limit. Missing or nonnumeric observations do not become
zero. Unknown invalid limit syntax, reversed limits and conflicting units are
not silently corrected.

`require_explicit` is a useful diagnostic mode when engineering tolerance modes
need to be classified: unclassified numeric tolerance cases raise an error.
It does not disable existing patterns or the `nom_nom` convention.
Neither JSON file configures sample selection, process-step names, Excel layouts,
or statistical formulas; those are implemented in each builder's `main.py`.

## 8. Troubleshooting / verification notes

| Symptom | Action |
| --- | --- |
| Expected 10 files | Complete the numbered folder; use `--allow-incomplete` only for preview. |
| Characteristic mismatch | Correct the input study; do not remove samples just to make the study pass. |
| Zero-width review error | Review `rr_limit_audit.csv`; use `--accept-inferred` only for intentional limits. |
| Template not found / missing sheet | Check NAS access and the required `FICHIER DE MESU` worksheet. |
| Output replacement error | Close workbooks in Excel and check permissions. |
| Unexpected eligibility | Inspect `rr_characteristic_audit.csv` and check measurement/part mapping. |

The checked project's prior regression tests used a synthetic 100-file study and
a stand-in template, as well as production data for import checks. Actual
`base_rr.xlsx`, a genuine designed 10×10 study, Excel formula recalculation and
Windows EXE execution have not been verified. This README was checked against
the current source, JSON and Python CLI help; no source or JSON was changed.

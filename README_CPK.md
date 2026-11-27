# Cpk Builder — README

**Project:** `cpk_builder_checked` · Windows executable: `cpk_gecc.exe`

Converts one folder of DCL measurements into `gen_cpk.xlsx`, using the first
alphabetically sorted DCL as the authoritative specification reference.
The builder is **not recursive**.

## 1. Quick start

```text
4032 - FCT\
    cpk_gecc.exe
    tolerance_config.json
    sample01.dcl
    sample02.dcl
    ...
```

Double-click `cpk_gecc.exe` or run from PowerShell in its directory:

```powershell
.\cpk_gecc.exe
```

Debug lines are enabled by default. The console asks for ENTER to exit after
success or failure (unless `--no-pause` is supplied). The default input/output
root is the executable's directory, not the current shell directory.

Run the DCL splitter and then the recursive chroma splitter beforehand if
necessary. Run Cpk separately for each worksheet/product folder.

## 2. COMMAND-LINE CONFIGURATION — quick reference

These are executable arguments (flags), not native PowerShell cmdlets.
Examples below use PowerShell; quote paths containing spaces.
Options can be combined unless explicitly noted.

| Argument | Default | Effect |
| --- | --- | --- |
| **`--root PATH`** | EXE/script directory | Read DCLs directly in this folder and write outputs there. |
| **`--template PATH`** | NAS `base_cpk.xlsx` | Use a different Excel template. |
| **`--tolerance-config PATH`** | Auto-discovery | Load a specific tolerance JSON. |
| **`--strict-limits`** | Off | Stop when a specification requires review, including unresolved zero-width limits. |
| **`--accept-inferred`** | Off | Legacy compatibility option; zero-width rows still have blank capability indices. Not required for normal runs. |
| **`--quiet`** | Off | Suppress `[DEBUG]` messages; warnings and summaries remain. |
| **`--no-pause`** | Off | Do not wait for ENTER; useful in automation. |
| **`--help`** / **`-h`** | — | Display available arguments. |

**Do not combine `--strict-limits` with `--accept-inferred`.** They are mutually
exclusive. There is no `--check`, `--allow-incomplete`, `--recursive` or
minimum-sample-count option in this version.

### Copy/paste commands

**Select an input folder:**

```powershell
.\cpk_gecc.exe --root "C:\CPK\4032 - FCT"
```

**Use a local Excel template instead of the NAS:**

```powershell
.\cpk_gecc.exe --template "C:\Templates\base_cpk.xlsx"
```

**Select a product-specific tolerance configuration:**

```powershell
.\cpk_gecc.exe --tolerance-config "C:\Configs\product_a.json"
```

**Strict specification validation (still generates a workbook if valid):**

```powershell
.\cpk_gecc.exe --strict-limits
```

**Automated run with combined options:**

```powershell
.\cpk_gecc.exe --root "C:\CPK\4032 - FCT" --template "C:\Templates\base_cpk.xlsx" --tolerance-config "C:\Configs\product_a.json" --quiet --no-pause
$LASTEXITCODE
```

**View help or run source directly:**

```powershell
.\cpk_gecc.exe --help --no-pause
python .\main.py --root "C:\CPK\4032 - FCT" --no-pause
```

A successful run returns exit code 0; a caught fatal error returns 1;
invalid CLI arguments normally return 2.

## 3. Build / installation

Project files: `main.py`, `tolerance_policy.py`, `tolerance_config.json`.
From the project directory on Windows:

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc main.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
```

Copy `dist\cpk_gecc.exe` and its JSON to the intended input folder, or keep
them centrally and use `--root`. Do not use `--windowed`; it removes the
debug console and ENTER prompt. Python policy changes require recompilation.

Default template:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\base_cpk.xlsx
```

The template must have enough rows and columns for the accepted data.
Do not use `gen_cpk.xlsx` itself as the template.

## 4. Sample validation and analysis

- Files are sorted case-insensitively by filename; the first is authoritative.
- Each subsequent DCL must match record count, characteristic names/order,
  nominal values and raw tolerance strings. Even differently formatted raw
  limits can count as a mismatch.
- Incompatible samples are excluded as whole files; neither tolerances nor
  measurements are averaged across incompatible samples. DCL files are never deleted.
- Malformed DCLs and conflicting units are fatal rather than silently ignored.
- Fewer than 30 matching samples triggers an advisory warning, not a blocking rule.
  One sample cannot provide a sample standard deviation or a capability index.

| Characteristic | Sample values | Numeric limits | Analysis |
| --- | --- | --- | --- |
| Genuine numerical measurement | Retained | Calculated | Available when defined |
| Recognized process step with zero nominal and zero-width placeholder | Retained | Blank | Blank |
| `VTAEPN[]` with `nom_nom` and equal nonnumeric expected identifiers | Retained | Blank | Blank |
| Unqualified split chroma X/Y | Retained as numeric | Blank | Blank |
| Other zero-width specification | Retained | Retained for review | Descriptive statistics only; capability blank |
| Unsplit chroma pair | Retained as text | As defined | Warning; split first |

The code has 47 explicit process-step names (including PROGRAMMING, LIN_DIAG
and capture commands). Nonzero-width numerical limits on these names are not
automatically suppressed. Constant readings alone are not a reason to remove limits.
Some process-step classifications were inferred and need engineering confirmation.

The existing formula convention is preserved: `STDEV` uses overall sample
standard deviation (closer to Pp/Ppk without a within-subgroup estimator),
and negative Cpk is clamped to zero. Do not treat these as changed statistical
methods. Excel formulas ignore text/missing values in numerical statistics.

## 5. Output files

| Output | Purpose |
| --- | --- |
| `gen_cpk.xlsx` | Report, with analysis A–L and inputs M–O / Q onward (first data row 5). |
| `cpk_dcl_filter_audit.csv` | Reference, accepted/rejected files and first mismatch details. |
| `cpk_limit_audit.csv` | Raw and calculated tolerances, mode and review reason. |
| `cpk_sources.csv` | Accepted sample filename → Excel column mapping. |
| `merged.txt` | Original observations of accepted DCLs, transposed by characteristic. |
| `limits.txt` | Reference characteristic metadata and calculated limits. |

Review the reference filename and acceptance counts first; then inspect the limit audit.
Existing workbooks are replaced only after successful saving. A failed run can leave
an old report or a mixture of old/new audit files. Verify exit code and timestamps.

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
| No DCL files found | Verify `--root` and that the DCLs are directly in that folder. |
| Many files rejected | Open `cpk_dcl_filter_audit.csv`; first file, not majority bin, determines the population. |
| Template not found | Verify NAS access or pass `--template`. |
| Zero-width warning | Review `cpk_limit_audit.csv`; do not invent nonzero limits. |
| Workbook cannot be replaced | Close the output in Excel and check write permissions. |
| Unexpected tolerance mode | Check the selected JSON path and override precedence. |

The checked project includes a prior regression report for 14 real-data Python runs.
The actual Windows EXE and Excel formula recalculation were not verified.
This README was checked against the current source, JSON and executable-argument
help output (Python invocation); no program source or configuration was changed.

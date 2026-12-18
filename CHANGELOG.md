# Changelog

All notable changes prepared for the Ezmiez Cpk and Gage R&R tools are recorded below.

## [Unreleased] – 2026-12-18

### Summary

- Moved ownership of conditional formatting entirely into the Excel BASE templates.
- Standardized formatting coverage for 1,000 characteristics across all seven templates.
- Replaced the R&R synthetic-test workflow with a read-only, metric-level audit and interactive corrective-action planning.
- Removed the former ABERLINK method label from the R&R templates and standardized it as `A2/D3/D4` without changing the statistical method.
- Updated all seven Markdown documentation files to match the prepared replacement scripts and templates.

### Added

#### R&R metric-level audit (`rr_measurement_audit.py`)

- Independently evaluates applicable metrics instead of relying on a single overall GRR decision.
- Reports MSA4 EV, AV and GRR study variation, tolerance variation and contribution; legacy QS9000 results; NDC; Xbar/R control-chart signals; specification violations; EMP operator bias, repeatability and part discrimination; DR and SICC; and configurable capability-target diagnostics where applicable.
- Checks measurement completeness, literal finite readings, formula-valued inputs, specification ordering and optional engineering inputs. Characteristics marked `_NA` are presented for applicability review, not silently excluded.
- Records the characteristic, column, cell reference, value, criterion, status, recommended action and supporting detail for each metric.
- Compares independently recalculated numeric results with available Excel formula caches and reports discrepancies or unavailable caches.
- Distinguishes `PASS`, `FLAG`, `REVIEW`, `UNDEFINED`, `N/A` and `INFO` statuses. Metrics without an approved acceptance limit remain descriptive unless a threshold is explicitly configured.
- Provides an interactive corrective-action workflow: accept suggested actions individually or by characteristic, defer, enter a custom action, or stop and retain the recorded plan.
- Supports English and Hungarian R&R reports, both fixed and configurable target templates, and both `A2/D3/D4` and `3 sigma` control-chart methods.
- Supports a single report or recursive folder discovery, list-only mode, configurable thresholds and non-interactive execution.

Default audit criteria include EV/AV/GRR study and tolerance percentages below 10%, contribution below 1% at the default R&R limit, NDC of at least 5, no range-limit violations, and no operator bias or repeatability signals. Part discrimination uses the template's configured threshold (normally 50%). These strict audit checks are separate from the template's own 10–30% review classification.

Output files:

| File suffix | Contents |
| --- | --- |
| `_FULL_AUDIT.csv` | All calculated metrics, diagnostics and statuses |
| `_FLAGS.csv` | Metrics with `FLAG`, `REVIEW` or `UNDEFINED` status |
| `_ACTION_PLAN.csv` | User-selected or deferred corrective actions in interactive mode |

### Changed

#### Python generators

| File | Change |
| --- | --- |
| `rr_layout.py` | Removed `resize_result_formatting()` and its call. Retained dynamic layout expansion, formula translation, ordinary styles and chart selection. |
| `rrmain.py` | Removed conditional formatting manipulation in `guard_legacy_results()` and the unused import. Retained report generation, measurement handling and formula configuration. |
| `cpkmain.py` | Removed rule creation, deletion and resizing from `configure_report()` and `extend_report_capacity()`, together with unused formatting imports and script-defined evaluation colours/threshold rules. Retained report generation and layout expansion. |
| `rr_measurement_audit.py` | Replaced the previous synthetic-generation workflow with the metric-level audit and corrective-action workflow described above. |

Conditional formatting rules, formulas, ranges, differential styles, colours and priorities are now maintained in Excel. Python continues to handle measurement import, tolerance validation, layout, ordinary cell styles, formulas, chart configuration and numerical auditing. Audit outcomes do not depend on Excel cell colours.

#### R&R templates

Updated all four original BASE filenames:

- `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

Extended six native conditional formatting ranges in each template:

| Worksheet | Previous range | Updated range |
| --- | --- | --- |
| FICHIER DE MESU | `F5:BC104` | `F5:ALQ104` |
| RECAPITULAT | `K8:K57` | `K8:K1007` |
| RECAPITULAT | `L8:L57` | `L8:L1007` |
| CAPA VALEO | `D30:D1990` | `D30:D39990` |
| CAPA VALEO | `F30:F1990` | `F30:F39990` |
| CAPA QS9000 | `I7:I987` | `I7:I19987` |

Existing wider ranges, including `CAPA VALEO!D13:M39985` and full-width MSA4/EMP result rules, were retained. The 1,000-characteristic formatting coverage is not a new R&R calculation limit. For larger reports, extend the applicable ranges in the BASE workbook and validate the generated report.

The `FICHIER DE MESU!D281` method selector now uses `A2/D3/D4` and `3 sigma`. Updated related dropdown entries, formula conditions and explanatory text. The existing factors and statistical calculations were retained. The audit still accepts the old method label when reading historical reports.

#### Cpk templates

Updated all three original BASE filenames:

- `base_Cpk_6sigma_EN.xlsx`
- `base_Cpk_configurable_target_EN.xlsx`
- `base_Cpk_configurable_target_HU.xlsx`

Extended the native conditional formatting ranges from 996 to 1,000 characteristic rows, starting at row 5:

| Purpose | Previous range | Updated range |
| --- | --- | --- |
| Cpk evaluation | `B5:B1000` | `B5:B1004` |
| Cp, Cpl, Cpu | `C5:E1000` | `C5:E1004` |
| Raw measurements (200 samples) | `Q5:HH1000` | `Q5:HH1004` |

The fixed template retains its Excel-defined threshold of 1.67. Both configurable templates use the target in `Characteristic chart!B8` for capability evaluation; the default remains 1.67.

### Fixed

- Corrected incomplete conditional formatting coverage beyond the original 50-characteristic R&R layout and the final four Cpk characteristic rows.
- Removed two conflicting hardcoded 1.67 conditional formatting rules from `base_Cpk_configurable_target_EN.xlsx` that could override the selected target. The Hungarian configurable template did not contain these conflicting rules.
- Removed inconsistent method branding from all four R&R templates while retaining historical-report compatibility in the audit. No actual external workbook links were found in the original R&R templates.
- Corrected outdated documentation describing Python-controlled formatting, superseded R&R audit commands and the case-sensitive manual link.

### Removed / compatibility notes

- Python-side conditional formatting manipulation in the three generator/layout files.
- Previous synthetic R&R workbook-generation options in the replacement `rr_measurement_audit.py`. Existing automation using that interface must be updated; this is a breaking CLI/workflow change.
- The Cpk synthetic-test workflow (`cpk_measurement_audit.py`), shared tolerance policy (`tolerance_policy.py`, `tolerance_config.json`) and wide/HVCH converter were not changed as part of this update.
- No original measurement values are modified by the new R&R audit. Corrective actions are recorded separately and require actual investigation and, where appropriate, remeasurement.

### Documentation

| File | Main update |
| --- | --- |
| `README.md` | Architecture, deployment, template coverage and distinct audit workflows |
| `README_CPK.md` | Excel-owned formatting, target rules and Cpk capacity |
| `README_RANDR.md` | R&R method terminology, metric checks, CLI and corrective-action planning |
| `README_TEMPLATES.md` | Exact formatting ranges, threshold ownership and template maintenance |
| `ABBREVIATIONS.md` | Statistical glossary, CF terminology, method names and audit statuses |
| `MANUAL.md` | Updated commands, execution modes, deployment and troubleshooting |
| `README_WIDE_EXPORT.md` | Wide-export workflow, updated template and audit instructions |

The Hungarian documentation was retained and updated. Existing replacement filenames are unchanged.

### Validation

The prepared Python files pass syntax parsing. The three updated generator/layout files contain no direct conditional-formatting API calls. Earlier individual template checks reported preserved formulas, chart definitions, cached values, printing configuration and formatting colours; the only intended formatting changes were the range extensions and removal of two conflicting Cpk rules.

The saved metric-level audit results for the supplied sample workbooks are summarized below (default thresholds):

| Sample | Characteristics | With attention signals | FLAG rows | REVIEW rows | UNDEFINED rows | Numeric cache matches |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `RR_123.xlsx` | 859 | 777 | 4,654 | 396 | 240 | Not available |
| `RR_123hu.xlsx` | 859 | 750 | 4,502 | 396 | 224 | Not available |
| `RR_5DH KAIZEN COMMAND SWEET400.xlsx` | 860 | 778 | 4,656 | 396 | 240 | 130,030 |

The original SWEET400 report had zero recorded numeric cache mismatches. The two newer samples lacked numeric formula caches for the comparisons; they require recalculation and saving in Excel before a saved-result comparison. Flag counts are metric-level records, may overlap for a single characteristic, and do not represent numbers of measurements requiring alteration. The configurable and fixed target templates also have different applicable metrics.

### Known issues / pending verification

- Complete integrated regression testing with the actual DCL inputs, shared tolerance configuration, updated generators and all seven updated templates remains pending.
- Desktop Excel recalculation, visual conditional formatting checks, configurable-target switching and Windows EXE build testing remain pending.
- The four R&R templates have a pre-existing legacy issue with 54 of 55 defined names containing `#REF!`. These names were retained pending dependency analysis rather than removed without validation.
- The prepared replacements have not been committed to GitHub in this conversation. This entry is intentionally marked **Unreleased**, with no assumed version number or release tag.

### Upgrade instructions

Replace the four Python files, seven Excel templates and seven existing Markdown files together, retaining their original names. Add this `CHANGELOG.md` to the repository root. Do not mix the updated generators with older short-range templates without checking formatting coverage. Rebuild any distributed EXEs after replacing their Python sources and run the pending integration checks before production deployment.

Example audit commands:

```powershell
python rr_measurement_audit.py RR_123.xlsx
python rr_measurement_audit.py RR_123hu.xlsx --non-interactive
python rr_measurement_audit.py --list-only
python rr_measurement_audit.py . --max-rr 10 --min-ndc 5 --non-interactive
```

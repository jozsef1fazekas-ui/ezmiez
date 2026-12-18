# Ezmiez — What to do next

**Status:** Unreleased · **Prepared:** 2026-12-18  
**Scope:** Cpk, Gage R&R (MSA4/QS9000/EMP), Excel templates, DCL import, audits and Windows deployment.  
**Related documents:** [CHANGELOG.md](CHANGELOG.md), [MANUAL.md](MANUAL.md), [README_TEMPLATES.md](README_TEMPLATES.md).

The 18 replacement files have been prepared and individually checked as described in the changelog. They have not yet been verified as a single integrated release. This is a proposed execution checklist, not a record of completed testing. Keep all open items unchecked until their acceptance criteria are met.

## P0 — Release blockers

### 1. Stage the complete update in Git

- [ ] Create a working branch from the current repository and retain a known-good rollback commit or tag.
- [ ] Replace the four scripts using their original filenames: `rr_measurement_audit.py`, `rr_layout.py`, `rrmain.py`, `cpkmain.py`.
- [ ] Replace all seven BASE workbooks with the **final Excel-only formatting versions**, not the earlier originals or intermediate cleaned copies.
  - `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
  - `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`
  - `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
  - `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`
  - `base_Cpk_6sigma_EN.xlsx`
  - `base_Cpk_configurable_target_EN.xlsx`
  - `base_Cpk_configurable_target_HU.xlsx`
- [ ] Replace `README.md`, `README_CPK.md`, `README_RANDR.md`, `README_TEMPLATES.md`, `ABBREVIATIONS.md`, `MANUAL.md` and `README_WIDE_EXPORT.md`; add `CHANGELOG.md` and this `TODO.md`.
- [ ] Retain the shared `tolerance_policy.py` and `tolerance_config.json`; confirm their versions are compatible with both generators.
- [ ] Check BAT files, build scripts, scheduled tasks and external callers for the old R&R synthetic-audit CLI. Update affected callers before release. Leave the Cpk synthetic audit unchanged unless a separate issue is found.
- [ ] Check that no old BASE workbook in a shared/NAS directory silently takes precedence over the new templates. Do not commit production measurements, audit exports or temporary workbooks to a public repository.

Suggested starting commands (PowerShell, from the repository root):

```powershell
git status --short
git switch -c release/excel-only-formatting
python -m pip install openpyxl
python -m py_compile rr_layout.py rrmain.py cpkmain.py rr_measurement_audit.py tolerance_policy.py
python rrmain.py --help
python cpkmain.py --help
python rr_measurement_audit.py --help
```

**Acceptance:** one coherent, reviewable branch; all expected files present; no obsolete or mixed template versions; existing filenames preserved.

### 2. Run integrated generator regression tests

Use a separate test directory and copies of approved DCL inputs. Generate reports from every updated BASE template using the actual shared tolerance policy. Use clearly identified synthetic fixtures for boundary tests; do not treat them as measurement evidence.

| Test | R&R | Cpk |
| --- | --- | --- |
| Minimal report | 1 characteristic | 1 characteristic |
| Seed boundary | 49, 50, 51 characteristics | Last populated seed row and next row |
| Large report | 859, 1,000 characteristics | 1,000 characteristics |
| Beyond CF coverage | 1,001 characteristics: explicit review of formatting limitation | 1,001 characteristics: verify supported-limit handling |
| Study/sample size | 10 parts × 3 trials × 3 operators | Small sample and 200 samples; verify handling above 200 |
| Template variants | All four, EN/HU, fixed/configurable | All three, EN/HU, fixed/configurable |
| Invalid inputs | Missing readings, duplicate/mismatched IDs, malformed DCL, invalid limits | Missing/invalid samples, characteristic mismatch, invalid limits |

- [ ] Check measurement ordering, IDs, units, nominal values, limits and report counts against DCL sources.
- [ ] Test explicit template paths, menu selection, folder discovery and noninteractive generator options where supported.
- [ ] Test shared tolerance resolution: relative percentages, absolute patterns, `nom_nom`, one-sided/missing limits, overrides, conflicts, zero-width and reversed limits.
- [ ] Verify `--check` in `rrmain.py` and strict/review behaviour in both generators. Do not bypass unresolved specification reviews just to generate a workbook.
- [ ] Compare old and new report calculations for identical inputs after Excel recalculation. Investigate every unexpected formula or numeric difference; the formatting change should not alter statistics.
- [ ] Check layouts, merged cells, chart series and selectors, data validation, hidden rows/columns, A4 printing and legacy report blocks.

Example commands (replace paths with test paths; run one selected template at a time in separate output workspaces):

```powershell
python rrmain.py --root .\test_rr --template .\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx --tolerance-config .\tolerance_config.json --check --no-pause
python rrmain.py --root .\test_rr --template .\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx --tolerance-config .\tolerance_config.json --no-pause
python cpkmain.py --root .\test_cpk --template .\base_Cpk_configurable_target_EN.xlsx --tolerance-config .\tolerance_config.json --no-pause
```

**Acceptance:** all seven templates generate usable reports; source values and approved limits are retained; all intended numerical comparisons match within justified rounding tolerance; invalid input is rejected or explicitly reviewed.

### 3. Prove Excel-only conditional formatting end to end

- [ ] Scan production Python source for CF creation, deletion and resizing, including `conditional_formatting`, `FormulaRule`, `CellIsRule` and differential-style manipulation. Review matches manually; ordinary cell style copying and read-only tests are not violations.
- [ ] Compare BASE vs generated report CF ranges, rule formulas, priorities, stop-if-true settings and resolved differential styles. Style IDs may be renumbered; compare their meaning rather than IDs alone.
- [ ] Open generated workbooks in desktop Excel. Check first/last rows and columns, seed boundary and characteristic 1,000; check the final legacy VALEO/QS9000 blocks for gaps or off-by-one errors.
- [ ] Confirm blank cells do not misleadingly display pass/fail colours, and one-sided specifications and missing measurements are handled correctly.
- [ ] Test Cpk targets 1.33, 1.67 and 2.00 in configurable templates using values below, at and above each target. Confirm fixed Cpk template remains fixed at 1.67; ensure no stale fixed-threshold rule overrides the configurable target.
- [ ] Switch R&R method selector `FICHIER DE MESU!D281` between `A2/D3/D4` and `3 sigma`, recalculate and confirm consistent chart/metric behaviour. Check historical reports using the former method label remain readable by the audit.
- [ ] Verify Excel opens without repair prompts and save/reopen retains formatting and charts.

Expected extended ranges (other existing wider ranges remain unchanged):

| Template family / worksheet | Expected ranges |
| --- | --- |
| R&R — FICHIER DE MESU | `F5:ALQ104` |
| R&R — RECAPITULAT | `K8:K1007`, `L8:L1007` |
| R&R — CAPA VALEO | `D30:D39990`, `F30:F39990` |
| R&R — CAPA QS9000 | `I7:I19987` |
| Cpk — report | `B5:B1004`, `C5:E1004`, `Q5:HH1004` |

**Acceptance:** generated reports inherit Excel's CF unchanged, and all expected visual evaluations agree with Excel rules. The 1,000-characteristic R&R CF coverage is not a statistical calculation limit. If larger reports are required, extend the BASE rules in Excel; consider a clear non-formatting warning in the generator.

### 4. Validate the R&R metric-level audit

Run against copies of the three supplied reports, as well as freshly generated and recalculated reports from all four BASE variants.

```powershell
python rr_measurement_audit.py '.\samples\RR_123.xlsx' --non-interactive --output-dir .\test_audits\en
python rr_measurement_audit.py '.\samples\RR_123hu.xlsx' --non-interactive --output-dir .\test_audits\hu
python rr_measurement_audit.py '.\samples\RR_5DH KAIZEN COMMAND SWEET400.xlsx' --non-interactive --output-dir .\test_audits\sweet400
python rr_measurement_audit.py '.\samples\RR_123.xlsx' --output-dir .\test_audits\interactive
python rr_measurement_audit.py .\samples --list-only
```

Previously recorded baseline, using default thresholds (before any new recalculation or corrections):

| Workbook | Characteristics | With attention signals | FLAG | REVIEW | UNDEFINED |
| --- | ---: | ---: | ---: | ---: | ---: |
| `RR_123.xlsx` | 859 | 777 | 4,654 | 396 | 240 |
| `RR_123hu.xlsx` | 859 | 750 | 4,502 | 396 | 224 |
| `RR_5DH KAIZEN COMMAND SWEET400.xlsx` | 860 | 778 | 4,656 | 396 | 240 |

- [ ] Reproduce the baseline; compare metric identities and values, not just totals. Explain differences from changed inputs/settings rather than forcing counts to match.
- [ ] Recalculate and save copies of `RR_123.xlsx` and `RR_123hu.xlsx` in Excel; compare all applicable cached metrics with independently recalculated results. SWEET400 previously had 130,030 numeric matches and zero mismatches.
- [ ] Build a metric-to-formula/threshold checklist covering MSA4, QS9000, EMP, NDC, DR, SICC, control charts, applicability, completeness and configurable capability diagnostics. Verify every applicable metric is evaluated, including undefined results; leave metrics without approved limits diagnostic unless a limit is supplied.
- [ ] Test thresholds immediately below, at and above their boundaries; test constant readings, narrow part variation, missing/zero-width specifications, `_NA` and instrument sentinel readings. Confirm the sentinel's meaning with equipment documentation before introducing exclusion rules.
- [ ] Test every interactive choice (accept one, accept all, custom action, defer and stop), plus noninteractive and recursive folder modes. Verify `_FULL_AUDIT.csv`, `_FLAGS.csv` and `_ACTION_PLAN.csv` are consistent. Test duplicate workbook basenames in different folders to avoid CSV overwrite.
- [ ] Verify the source workbook hash is identical before and after each audit; no measurement, formula or limit is changed. Verify Excel colours have no effect on audit results.
- [ ] Independently review the strict audit thresholds versus the template's review classifications. Obtain quality-owner approval for the thresholds and corrective-action wording.
- [ ] Verify the unchanged Cpk synthetic-test audit still operates against the updated Cpk templates; keep generated test data clearly separate from production data.

**Acceptance:** no unexplained numerical discrepancies; every applicable metric has the correct status and useful corrective-action prompt; no input changes; all outputs traceable to their source report. A flag is a request for investigation, not an instruction to adjust actual readings until the report passes.

### 5. Investigate legacy broken defined names

All four R&R templates were previously reported to contain 54 of 55 defined names with `#REF!`. This is pre-existing, not a confirmed regression.

- [ ] Inventory broken names, scope and definitions in each template and generated report.
- [ ] Trace dependencies in worksheet formulas, other names, charts, CF, data validation, print definitions and external workflows. Review indirect/dynamic references that simple text searches may miss.
- [ ] Repair names that are required; remove only those proven unused, on copies first. Do not blanket-delete names.
- [ ] Repeat Excel open/save, formula recalculation, charts, printing, selector, and CF regression checks after changes.
- [ ] Decide whether any unresolved names block release; document a justified exception if they are verified harmless.

**Acceptance:** no unresolved broken references affecting workbook functionality; documented disposition of any remaining legacy names.

### 6. Build, smoke-test and release on Windows

- [ ] Record tested Python/openpyxl/PyInstaller versions and Windows/Excel versions.
- [ ] Rebuild distributed executables using the replacement sources. Confirm templates and tolerance configuration are found when launched from the EXE directory, a different working directory and shared/NAS paths.
- [ ] Test BAT launchers, paths with spaces and Hungarian characters, permissions, cancellation, exit codes and error reporting. Check whether any other distributed executable needs rebuilding because its dependencies changed.
- [ ] Run a small real DCL-to-report-to-audit workflow, including the wide/HVCH converter, on the target environment.
- [ ] Review documentation examples against actual CLI and output filenames; verify links and deployment instructions.
- [ ] Obtain quality-owner/user sign-off, commit the verified changes, choose a version and update the Unreleased changelog entry. Retain the rollback version and promote scripts/templates together.

Example build commands from `MANUAL.md`:

```powershell
python -m pip install pyinstaller
python -m PyInstaller --onefile --console --name cpkmain .\cpkmain.py
python -m PyInstaller --onefile --console --name rrmain .\rrmain.py
python -m PyInstaller --onefile --console --name rr_measurement_audit .\rr_measurement_audit.py
```

**Acceptance:** target Windows installation runs successfully, including templates and policy discovery; reproducible release and rollback procedure; no open release-blocking defects.

## P1 — Recommended follow-up engineering

These are proposed enhancements, not existing implemented features. Start after release blockers are resolved, or promote an item to P0 if testing demonstrates a defect.

| Priority | Task | Acceptance criterion |
| --- | --- | --- |
| P1 | Add automated regression tests and CI | Syntax, tolerance policy, layout boundaries, audit metrics, source immutability and CF preservation checked on each change. |
| P1 | Add a read-only template validator | Reports missing sheets/constants, invalid/broken references, CF coverage and conflicting rules without altering Excel. |
| P1 | Create a metric and threshold registry | Explicit units, formula/source, boundary semantics and approved criteria; distinguish template decisions from stricter audit flags. No dependency on colours. |
| P1 | Improve audit usability for large studies | Summaries by metric and characteristic; filter/group findings; preserve every individual flag and action; support resuming an action plan. |
| P1 | Standardize provenance | Include template variant, method, selected thresholds, source identity/hash, script version and cache availability in audit metadata. |
| P1 | Add format-coverage checks | Warn clearly when a report exceeds the native CF coverage; never create or modify CF from Python. |
| P1 | Resolve applicability and sentinel handling | Document instrument-specific meaning, approved exclusion rules and how non-applicable inputs appear in every metric. |
| P1 | Benchmark large reports | Measure runtime, memory and output size for 50, 859 and 1,000 characteristics; improve performance without altering formulas or formatting. |
| P2 | Make bilingual user-facing outputs consistent | Review EN/HU prompts, reports and documentation for equivalent meaning. |
| P2 | Improve release automation | Reproducible dependency versions, EXE build scripts, version metadata and template checksums. |
| P2 | Review legacy compatibility | Decide whether to retire or retain old method-label support and whether a separately named, explicitly synthetic R&R fixture generator is needed for testing. |

## Verification record template

For each test, record the Git commit, template filename/hash, input identifier (sanitized), policy/configuration, environment, expected result, actual result, pass/fail, evidence location and defect reference. Store production evidence in an approved location, not in the public Git repository. Keep fixture results separate from actual quality records.

## Definition of done

- [ ] All P0 acceptance criteria satisfied or formally waived with a documented reason and owner.
- [ ] No Python production script creates, deletes or resizes conditional formatting.
- [ ] All seven Excel templates and generated reports pass numerical and visual regression checks.
- [ ] R&R audit flags every applicable problematic metric independently, provides actionable prompts and preserves originals.
- [ ] Documentation, executables, template distribution and repository version are synchronized.
- [ ] Release approval, evidence and rollback point are recorded.

**Immediate next action:** stage the final replacements in one test branch, then run the integrated DCL generator and template regression matrix (sections 1–3). Do not begin production deployment or mark the changelog released before the remaining P0 checks are complete.

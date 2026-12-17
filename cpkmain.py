from pathlib import Path
import csv
import argparse
from dataclasses import replace
from copy import copy
from datetime import date
# Defer dependency errors to main(), so a console EXE can display them and pause.
DEPENDENCY_ERROR = None
try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.workbook.properties import CalcProperties
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.worksheet.page import PageMargins
    from tolerance_policy import (Spec, calculate_spec, scalar, MISSING, resolve_policy,
                                  write_limit_audit, check_review)
except ImportError as exc:
    DEPENDENCY_ERROR = exc
import re
import sys
import traceback
import os
import tempfile


# ==========================================================
# ROOT DIRECTORY
# Works as .py and PyInstaller .exe
# ==========================================================

if getattr(sys, "frozen", False):
    ROOT = Path(sys.executable).resolve().parent
else:
    ROOT = Path(__file__).resolve().parent

SHARED_TEMPLATE_DIR = Path(
    r"\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic"
)
TEMPLATE_NAMES = (
    "base_Cpk_6sigma_EN.xlsx",
    "base_Cpk_configurable_target_EN.xlsx",
    "base_Cpk_configurable_target_HU.xlsx",
)


# ==========================================================
# DEBUG
# ==========================================================

DEBUG = True
MAX_SAMPLES = 200
MAX_CHARACTERISTICS = 1000
FIRST_DATA_ROW = 5
SEED_LAST_ROW = 1000
LAST_DATA_ROW = FIRST_DATA_ROW + MAX_CHARACTERISTICS - 1
CHART_SHEET = "Characteristic chart"


def select_template(explicit=None, template_dir=SHARED_TEMPLATE_DIR):
    """Select a BASE workbook once per run; NAS first, visible local fallback."""
    template_dir = Path(template_dir).expanduser()

    def locate(name):
        for folder in (template_dir, ROOT, ROOT / "templates"):
            candidate = folder / name
            try:
                if candidate.is_file():
                    return candidate.resolve()
            except OSError:
                continue
        return None

    if explicit is not None:
        explicit = Path(explicit).expanduser()
        # An explicit existing path wins. A bare supported filename also works.
        if explicit.is_file():
            selected = explicit.resolve()
        elif explicit.parent == Path(".") and explicit.name in TEMPLATE_NAMES:
            selected = locate(explicit.name)
        else:
            selected = None
        if selected is None or selected.suffix.lower() != ".xlsx":
            raise ValueError(f"Excel template not found: {explicit}")
        print(f"Selected template: {selected}")
        return selected

    candidates = [locate(name) for name in TEMPLATE_NAMES]
    print("\n" + "=" * 70 + "\nSELECT CPK TEMPLATE\n" + "=" * 70)
    print(f"Template directory: {template_dir}")
    for i, (name, path) in enumerate(zip(TEMPLATE_NAMES, candidates), 1):
        print(f"  {i}. {name}  [{path if path else 'NOT FOUND'}]")
    if not any(candidates):
        raise ValueError("No supported Excel templates found. Check the NAS connection, "
                         "use --template-dir, or specify --template PATH.")
    while True:
        try:
            answer = input("Select template number (Q = cancel): ").strip().casefold()
        except (EOFError, OSError):
            print("No template selected. Use --template for unattended execution.")
            return None
        if answer == "q":
            print("Template selection cancelled; no report generated.")
            return None
        if answer in {str(i) for i in range(1, len(candidates) + 1)}:
            selected = candidates[int(answer) - 1]
            if selected is not None:
                print(f"Selected template: {selected}")
                return selected
        print("Choose the number of an available template, or Q to cancel.")



def log(msg):
    if DEBUG:
        print(f"[DEBUG] {msg}")


# ==========================================================
# HELPERS
# ==========================================================
def prompt_required(prompt):
    """Collect nonempty report metadata as literal text."""
    while True:
        value = input(prompt).strip()
        if value and not re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", value):
            return value
        print("Please enter a nonempty value without invalid control characters.")


def report_names(product_designation):
    """Build Windows-compatible filenames and Excel-compatible sheet names."""
    filename_product = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", product_designation)
    # Keep the filename component within Windows' 255 UTF-16-unit limit,
    # including the Cpk_ prefix and .xlsx extension.
    filename_product = (filename_product.encode("utf-16-le")[:246 * 2]
                        .decode("utf-16-le", errors="ignore").rstrip(" ."))
    filename_product = filename_product or "Product"

    sheet_name = re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", product_designation)
    # Excel limits sheet titles to 31 characters and disallows leading/trailing apostrophes.
    sheet_name = (sheet_name.encode("utf-16-le")[:31 * 2]
                  .decode("utf-16-le", errors="ignore").strip(" '")) or "Product"
    if sheet_name.casefold() == "history":
        sheet_name += "_"  # Reserved by Excel.
    return f"Cpk_{filename_product}.xlsx", sheet_name


def select_report_worksheet(wb):
    """Find the source sheet by its table, regardless of the active Excel tab."""
    matches = [ws for ws in wb.worksheets if "CpkSource" in ws.tables]
    if len(matches) != 1:
        raise ValueError(
            f"Expected exactly one worksheet containing table CpkSource; "
            f"found {len(matches)}. Available sheets: {wb.sheetnames!r}"
        )
    ws = matches[0]
    if ws.tables["CpkSource"].ref != "M1:N2":
        raise ValueError("CpkSource table must occupy M1:N2 in the report template")
    expected_labels = {
        "A2": ("Product number / Designation of the product:", "Termékszám / termék megnevezése:"),
        "A3": ("Identification number of the measuring equipment:", "Mérőeszköz azonosítója:"),
        "H3": ("Date :", "Dátum:"),
        "M4": ("Parameter", "Jellemző"), "N4": ("LSL",), "O4": ("USL",),
    }
    for address, expected in expected_labels.items():
        actual = ws[address].value
        if not isinstance(actual, str) or actual.strip() not in expected:
            raise ValueError(
                f"Unexpected report template layout in {ws.title!r}: "
                f"{address} expected {expected!r}, found {actual!r}"
            )
    for address in ("C2", "C3", "I3"):
        for merged in ws.merged_cells.ranges:
            if address in merged and address != merged.start_cell.coordinate:
                raise ValueError(
                    f"Report header {ws.title!r}!{address} is not the writable "
                    f"anchor of merged range {merged}"
                )
    if CHART_SHEET not in wb.sheetnames:
        raise ValueError(f"Missing chart sheet {CHART_SHEET!r}")
    graph = wb[CHART_SHEET]
    if not graph._charts or not any(str(v.sqref) == "B3" for v in graph.data_validations.dataValidation):
        raise ValueError("Missing characteristic chart or B3 dropdown")
    if [c.name for c in ws.tables["CpkSource"].tableColumns] != ["Product ID", "Worksheet name"]:
        raise ValueError("CpkSource internal column names must remain unchanged")
    log(f"Active template sheet: {wb.active.title!r}")
    log(f"Selected report sheet: {ws.title!r} (CpkSource)")
    return ws


def populate_report_header(ws, product_designation, equipment_id, sheet_name):
    # The chart resolves its source by product ID or the report worksheet name.
    # Reject a collision rather than accidentally pointing the chart at itself.
    if any(other is not ws and other.title.casefold() == sheet_name.casefold()
           for other in ws.parent.worksheets):
        raise ValueError(f"Product worksheet name {sheet_name!r} conflicts with an existing template tab")
    ws.title = sheet_name
    # The template's merged header cells are anchored at C2, C3 and I3.
    ws["C2"] = product_designation
    ws["C2"].data_type = "s"
    ws["C3"] = equipment_id
    ws["C3"].data_type = "s"
    ws["I3"] = date.today()
    ws["I3"].number_format = "yyyy-mm-dd"
    # Avoid CELL("filename") depending on a previous save or unsaved workbook.
    ws["N2"] = sheet_name
    ws["N2"].data_type = "s"


# A single numeric measurement, optionally followed by a unit.
# Do not extract the first half of composite values such as 0.59_0.41.
def extract_numeric(text):
    return scalar(text)[0]


def read_dcl(file):
    """Parse every record exactly once; never silently drop a test."""
    records = []
    with file.open("r", encoding="utf-8-sig", newline="") as fin:
        reader = csv.reader(fin, skipinitialspace=True, strict=True)
        if not any(next(reader, [])):
            raise ValueError(f"Empty DCL: {file.name}")
        for fields in reader:
            parts = [x.strip() for x in fields]
            if not any(parts):
                continue
            if len(parts) != 6 or not parts[1]:
                raise ValueError(
                    f"{file.name}:{reader.line_num}: expected six DCL fields "
                    f"and a nonempty test name, got {parts!r}"
                )
            records.append(tuple(parts))
    if not records:
        raise ValueError(f"No test records in {file.name}")
    return records


class ReviewCancelled(Exception):
    """The user deliberately stopped generation; not a processing failure."""


def choose_characteristic_action(mode):
    """Continue safely, skip a row, or stop the run without a fatal error."""
    if mode != "ask":
        return mode
    while True:
        try:
            answer = input(
                "  Continue? [Y/I] Include raw only / [S] Skip characteristic / "
                "[N] Stop run (Enter = Skip): "
            ).strip().lower()
        except (EOFError, OSError):
            print("  Input unavailable; skipping reviewed characteristic.")
            return "skip"
        if answer in ("y", "yes", "i", "include"):
            return "include"
        if answer in ("", "s", "skip"):
            return "skip"
        if answer in ("n", "no", "q", "quit", "stop", "cancel"):
            return "cancel"
        print("  Enter Y, I, S or N.")


def review_characteristic_mismatches(samples, signature_of, measurement_of,
                                     gravir_predicate, auto_gravir, mode, audit_path,
                                     validate_spec=None):
    """Review aligned metadata changes and invalid specs once per characteristic."""
    reference_path, reference = samples[0]
    decisions = {}
    with audit_path.open("w", encoding="utf-8-sig", newline="") as fout:
        writer = csv.writer(fout)
        writer.writerow(["index", "characteristic", "decision", "file",
                         "reference_file", "reference_nominal", "reference_lsl",
                         "reference_usl", "actual_nominal", "actual_lsl", "actual_usl",
                         "raw_measurement", "metadata_differs", "issue"])
        for idx, ref in enumerate(reference, 1):
            expected = signature_of(ref)
            observed = [(path, data[idx-1], signature_of(data[idx-1]))
                        for path, data in samples]
            # Callers validate names, ordering and counts before this review.
            if any(actual[0] != expected[0] for _, _, actual in observed):
                raise ValueError(f"Characteristic #{idx}: inconsistent name/order")
            differences = [(path, record, actual) for path, record, actual in observed
                           if actual != expected]
            if differences:
                limit_differences = sum(actual[2:] != expected[2:]
                                        for _, _, actual in observed)
                issue = ("Inconsistent raw LSL/USL between DCLs" if limit_differences
                         else "Inconsistent nominal between DCLs")
                path, _, actual = differences[0]
                # Prefer an actual limit mismatch in the example, if one exists.
                if limit_differences:
                    path, _, actual = next(item for item in differences
                                           if item[2][2:] != expected[2:])
                print(f"\n[REVIEW] Characteristic #{idx}: {expected[0]}")
                print(f"  {issue}")
                print(f"  Reference ({reference_path}): nominal={expected[1]!r}, "
                      f"LSL={expected[2]!r}, USL={expected[3]!r}")
                print(f"  Example   ({path}): nominal={actual[1]!r}, "
                      f"LSL={actual[2]!r}, USL={actual[3]!r}")
                print(f"  {len(differences)}/{len(samples)} files differ in nominal or raw limits; "
                      f"{limit_differences} differ in raw LSL/USL.")
            else:
                if validate_spec is None:
                    continue
                try:
                    validate_spec(ref, idx)
                except ValueError as exc:
                    # A characteristic-level specification error is recoverable
                    # only by excluding this row from numerical evaluation.
                    issue = f"Invalid specification: {exc}"
                    print(f"\n[REVIEW] Characteristic #{idx}: {expected[0]}")
                    print(f"  {issue}")
                    print(f"  Reference ({reference_path}): nominal={expected[1]!r}, "
                          f"LSL={expected[2]!r}, USL={expected[3]!r}")
                else:
                    continue
            print("  Include = raw text only (no numeric limits/statistics); Skip = blank position.")
            if (mode == "ask" and differences and auto_gravir
                    and all(gravir_predicate(record) for _, record, _ in observed)):
                choice = "include"
            else:
                choice = choose_characteristic_action(mode)
            decisions[idx] = choice
            for path, record, actual in observed:
                writer.writerow([idx, expected[0], choice.upper(), str(path),
                                 str(reference_path), *expected[1:], *actual[1:],
                                 measurement_of(record), "YES" if actual != expected else "NO", issue])
            if choice == "cancel":
                print(f"  [DECISION] #{idx}: STOP; see {audit_path.name}.")
                raise ReviewCancelled(f"Stopped at characteristic #{idx} {expected[0]}")
            print(f"  [DECISION] #{idx}: {choice.upper()}; excluded from numeric analysis.")
    if decisions:
        print(f"Characteristic mismatch audit: {audit_path.name}; "
              f"included raw: {sum(v == 'include' for v in decisions.values())}, "
              f"skipped: {sum(v == 'skip' for v in decisions.values())}")
    return decisions


def is_gravir_identifier(record):
    """Recognize the observed GRAVIR text identifier with placeholder limits."""
    _, name, _, nominal, lower, upper = record
    return (name == "[GRAVIR]" and lower == upper == "0"
            and re.fullmatch(r"[A-Za-z0-9]+", nominal) is not None
            and re.search(r"[A-Za-z]", nominal) is not None
            and re.search(r"[0-9]", nominal) is not None)


def signature(record):
    # Keep repeated test names as separate rows. Nominal and raw
    # tolerances must also agree at each position across all files.
    return (record[1], record[3], record[4], record[5])


# Exact characteristic names observed as process commands or status steps
# in the supplied FCT samples. Do not suppress a genuine numeric tolerance
# merely because the nominal is zero or the readings happen to be constant.
PROCESS_STEP_NAMES = frozenset({
    "ARDUINO_COMM_CLOSE",
    "ARDUINO_COMM_OPEN",
    "BOUNDARY_SCAN",
    "CAPTURE_COLOR_STOP",
    "CAPTURE_COLOR_TI",
    "CAPTURE_INTENS_FEASA2_STOP",
    "CAPTURE_INTENS_FEASA3_TI",
    "CAPTURE_INT_STOP",
    "CAPTURE_TAIL",
    "CAPTURE_TAIL_INTE",
    "CAPTURE_TAIL_WAVE",
    "CAPTURE_TAIL_WAVE1",
    "GET_INTENSITY_FEASA1_TAIL",
    "GET_INTENSITY_FEASA2_TAIL",
    "GET_WSI_FEASA1_TAIL",
    "GET_WSI_FEASA2_TAIL",
    "PROGRAMMING_U3",
    "PROGRAMMING_U7",
    "CAPTURE_TI",
    "CAPTURE_XY_TI",
    "COPY_LOG",
    "EMPTY_LOG",
    "FEASA_BUSC",
    "FEASA_BUSC_COLOR",
    "FEDEL_NYIT",
    "GET_INTENSITY_FEASA3_TAIL",
    "GET_INTENSITY_FEASA4_TAIL",
    "GET_WSI_FEASA3_TAIL",
    "GET_WSI_FEASA4_TAIL",
    "HAMEG_OFF",
    "HAMEG_STOPON",
    "HAMEG_TAILON",
    "HAMEG_TION",
    "LIMITS_INTENSITY_TAIL",
    "LIN_DIAG",
    "LIN_READ_BIN",
    "LIN_READ_TRACE_DATA",
    "LIN_SW",
    "LIN_SWITCH",
    "LIN_SWITCH_OFF",
    "LIN_WRITE_BIN",
    "LIN_WRITE_TRACE_DATA",
    "PROGRAMMING",
    "RESET",
    "TRI13V5_STOP",
    "TRI13V5_TAIL",
    "TRI13V5_TI",
})


def non_measurement_spec(record, index=1, policy=None, ignore_gravir_identifier=False):
    """Return a spec and classification; preserve original metadata in audit."""
    _, name, _, nominal, lower, upper = record
    if ignore_gravir_identifier and is_gravir_identifier(record):
        return Spec("none", None, None,
                    "GRAVIR text identifier; placeholder zero limits suppressed"), "categorical"
    # ICT part/program identifier: equal, nonnumeric expected identifiers
    # are categorical, not lower/upper engineering specification limits.
    if (name.casefold() == "vtaepn[]"
            and nominal.casefold() == "nom_nom"
            and lower == upper and lower.casefold() not in MISSING
            and scalar(lower)[0] is None):
        return Spec("none", None, None,
                    "categorical identifier; raw expected text retained"), "categorical"
    spec = calculate_spec(index, name, nominal, lower, upper, policy)
    # Recognized command with placeholder zero-width limits. If a future
    # record carries genuine nonzero-width limits, do not silently hide them.
    if (name.upper() in PROCESS_STEP_NAMES and scalar(nominal)[0] == 0
            and spec.lsl == 0 and spec.usl == 0):
        return Spec("none", None, None,
                    "process step; placeholder zero-width limits suppressed"), "process"
    return spec, ""


def record_spec(record, index=1, policy=None):
    _, what, _, nominal, lcl, ucl = record
    try:
        return non_measurement_spec(record, index, policy)[0]
    except ValueError as e:
        raise ValueError(f"Characteristic #{index} {what}: {e}") from e


def calculate_limits(record, index=1, policy=None):
    spec = record_spec(record, index, policy)
    return spec.lsl, spec.usl, spec.mode


def measurement_value(raw):
    num = extract_numeric(raw)
    if num is not None:
        return num
    # Keep PASS/FAIL and other nonnumeric measurements as text.
    return raw if raw.strip().lower() not in MISSING else None



# Split coordinates are ordinary scalar DCL records created by the separate
# dcl_coordinate_check.py tool. Only the analysis display is special here.
SPLIT_COORDINATE_PATTERN = re.compile(
    r"(?:^|_)(?:CIEX|CHROMACITY|CHROMATICITY)_[XY]$", re.IGNORECASE
)
RAW_COORDINATE_PATTERN = re.compile(
    r"(?:^|_)(?:CIEX|CHROMACITY|CHROMATICITY)$", re.IGNORECASE
)


def write_coordinate_formulas(ws, r):
    # Name only for coordinates, categorical identifiers, and process steps.
    # Raw sample values remain in the input matrix; analysis fields stay blank.
    ws.cell(r, 1).value = f'=IF(M{r}="","",M{r})'
    for c in range(2, 13):
        ws.cell(r, c).value = None

def write_formulas(ws, r, last_col, suppress_capability=False):
    """Original Cpk layout with guards for undefined/non-numeric results."""
    data = f"Q{r}:{last_col}{r}"
    present = f'M{r}<>""'
    good = f'{present},COUNT({data})=COLUMNS({data}),ISNUMBER(G{r}),G{r}>0'
    widths = (f'AND(OR(N{r}="",ISNUMBER(N{r})),OR(O{r}="",ISNUMBER(O{r})),'
              f'OR(N{r}="",O{r}="",O{r}>N{r}))')
    formulas = {
        1: f'=IF({present},M{r},"")',
        2: f'=IF(COUNT(D{r}:E{r})=0,"",MIN(D{r}:E{r}))',
        3: f'=IF(AND({good},ISNUMBER(N{r}),ISNUMBER(O{r}),O{r}>N{r}),(O{r}-N{r})/(6*G{r}),"")',
        4: f'=IF(AND({good},ISNUMBER(N{r}),ISNUMBER(F{r}),{widths}),(F{r}-N{r})/(3*G{r}),"")',
        5: f'=IF(AND({good},ISNUMBER(O{r}),ISNUMBER(F{r}),{widths}),(O{r}-F{r})/(3*G{r}),"")',
        6: f'=IF(AND({present},COUNT({data})>0),AVERAGE({data}),"")',
        7: f'=IF(AND({present},COUNT({data})>1),STDEV({data}),"")',
        8: f'=IF(AND({present},COUNT({data})>0),MAX({data}),"")',
        9: f'=IF(AND({present},COUNT({data})>0),MIN({data}),"")',
        10: f'=IF(AND({present},COUNT({data})>0),H{r}-I{r},"")',
        11: f'=IF(AND({present},ISNUMBER(N{r})),N{r},"")',
        12: f'=IF(AND({present},ISNUMBER(O{r})),O{r},"")',
    }
    if suppress_capability:
        # A zero-width specification cannot yield a meaningful capability
        # index. Keep descriptive statistics and both limits for review.
        for c in range(2, 6):
            formulas[c] = None
    for c, formula in formulas.items():
        ws.cell(r, c).value = formula



def extend_report_capacity(ws):
    """Extend the existing 996-row BASE in memory; never modify the BASE file."""
    # Copy styles (not values or formulas) from the last preformatted row.
    # The import loop writes all formulas and values, including the new rows.
    for r in range(SEED_LAST_ROW + 1, LAST_DATA_ROW + 1):
        if SEED_LAST_ROW in ws.row_dimensions and r not in ws.row_dimensions:
            dimension = copy(ws.row_dimensions[SEED_LAST_ROW])
            dimension.index = r
            ws.row_dimensions[r] = dimension
        for c in range(1, 16 + MAX_SAMPLES + 1):
            destination = ws.cell(r, c)
            if not destination.has_style:
                destination._style = copy(ws.cell(SEED_LAST_ROW, c)._style)
    # Preserve the BASE differential styles, formulas, and rule priorities.
    # Only the recognized characteristic ranges need to be resized.
    ranges = {f"{a}5:{b}{SEED_LAST_ROW}": f"{a}5:{b}{LAST_DATA_ROW}"
              for a, b in (("B", "B"), ("C", "E"), ("Q", "HH"))}
    cf = ws.conditional_formatting
    original = list(cf._cf_rules.items())
    cf._cf_rules.clear()
    for key, rules in original:
        target = ranges.get(str(key.sqref))
        if target is not None:
            key = copy(key)
            key.sqref = target
        cf._cf_rules.setdefault(key, []).extend(rules)


def configure_report(wb, ws, limits_data, merged_data, excluded_rows, last_row):
    """Refresh dropdown, bind chart to generated tab, and configure A4 output."""
    graph = wb[CHART_SHEET]
    graph["B4"] = '=IFERROR(INDEX(CpkSource[Worksheet name],1)&"","")'
    # Number each entry so duplicate names and wildcard characters are unambiguous.
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        graph[f"AA{r}"] = (f'=IFERROR(IF(INDIRECT($Q$4&"M"&ROW())="","",'
                              f'TEXT(ROW()-4,"0000")&" | "&INDIRECT($Q$4&"M"&ROW())),"")')
        graph[f"AB{r}"] = f'=IF(AA{r}="",0,ROW()-4)'
    for validation in graph.data_validations.dataValidation:
        if str(validation.sqref) == "B3" and validation.type == "list":
            validation.formula1 = f'OFFSET($AA$5,0,0,MAX(1,MAX($AB$5:$AB${LAST_DATA_ROW})),1)'
    graph["Q3"] = ('=IFERROR(IF(AND($B$3<>"",VALUE(LEFT($B$3,4))>=1,'
                   f'VALUE(LEFT($B$3,4))<={MAX_CHARACTERISTICS},$B$3=INDEX($AA$5:$AA${LAST_DATA_ROW},'
                   'VALUE(LEFT($B$3,4)))),VALUE(LEFT($B$3,4))+4,""),"")')
    selected = next((i for i, row in enumerate(merged_data) if i not in excluded_rows
                     and sum(isinstance(x, (int,float)) for x in row) >= 2), None)
    if selected is None:
        selected = next((i for i in range(len(limits_data)) if i not in excluded_rows), None)
    graph["B3"] = None if selected is None else f"{selected+1:04d} | {limits_data[selected][0]}"
    if selected is not None:
        graph["B3"].data_type = "s"
    # Invalidate old plot caches; Excel regenerates them from the unchanged references.
    for chart in graph._charts:
        for series in chart.series:
            for source in (series.val, series.cat, series.xVal, series.yVal):
                if source is not None:
                    for refname, cachename in (("numRef", "numCache"), ("strRef", "strCache"), ("multiLvlStrRef", "multiLvlStrCache")):
                        ref = getattr(source, refname, None)
                        if ref is not None:
                            setattr(ref, cachename, None)
    # Match the report warning threshold to the configurable target when present.
    # INDIRECT is used because Excel conditional-format expressions cannot directly
    # reference another worksheet in older Excel versions.
    configurable = graph["B8"].value is not None and graph["D8"].data_type == "f"
    threshold = 'INDIRECT("\'Characteristic chart\'!$B$8")' if configurable else '1.67'
    key = f"B5:B{LAST_DATA_ROW}"
    try:
        del ws.conditional_formatting[key]
    except KeyError:
        pass
    # Preserve the three result states even when the BASE used older rules.
    for formula, fill_color, font_color in (
        (f'IFERROR(AND($M5<>"",ISNUMBER(B5),ISNUMBER({threshold}),{threshold}>0,B5<{threshold}),FALSE)', "FFFFC7CE", "FF9C0006"),
        (f'IFERROR(AND($M5<>"",ISNUMBER(B5),ISNUMBER({threshold}),{threshold}>0,B5>={threshold}),FALSE)', "FFE2F0D9", "FF375623"),
        (f'AND($M5<>"",IFERROR(OR(NOT(ISNUMBER(B5)),NOT(ISNUMBER({threshold})),{threshold}<=0),TRUE))', "FFE7E6E6", "FF595959"),
    ):
        ws.conditional_formatting.add(key, FormulaRule(
            formula=[formula], fill=PatternFill("solid", fgColor=fill_color),
            font=Font(color=font_color), stopIfTrue=True))
    for sheet, area, height in ((graph, "A1:L31", 1), (ws, f"A1:L{last_row}", 0)):
        sheet.print_area = area
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = height
        sheet.page_setup.scale = None
        sheet.page_margins = PageMargins(left=.25, right=.25, top=.35, bottom=.35, header=.15, footer=.15)
        sheet.print_options.horizontalCentered = True
        sheet.print_options.gridLines = False
    ws.print_title_rows = "1:4"
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True


# ==========================================================
# MAIN
# ==========================================================
def main(argv=None):
    global DEBUG
    if DEPENDENCY_ERROR is not None:
        raise RuntimeError("Cpk dependencies could not be imported") from DEPENDENCY_ERROR
    parser = argparse.ArgumentParser(description="DCL to Cpk builder; processes the root and all subfolders independently")
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--template", type=Path, help="BASE XLSX path or supported filename; omit for menu")
    parser.add_argument("--template-dir", type=Path, default=SHARED_TEMPLATE_DIR, help="Directory containing BASE templates")
    parser.add_argument("--tolerance-config", type=Path, help="Shared tolerance JSON; searches each folder, then scan root, then script/EXE directory")
    review_options = parser.add_mutually_exclusive_group()
    review_options.add_argument("--accept-inferred", action="store_true",
                                help="Legacy compatibility; zero-width rows are retained without capability indices")
    review_options.add_argument("--strict-limits", action="store_true",
                                help="Stop workbook generation when any specification requires review")
    parser.add_argument("--ignore-gravir-identifier", action="store_true",
                        help="Allow changing [GRAVIR] alphanumeric identifiers with raw 0/0 limits; audit and exclude from capability")
    parser.add_argument("--characteristic-mismatch", choices=("ask", "include", "skip"),
                        default="ask", help="Review aligned nominal/limit differences and invalid specifications: ask (default; include, skip or stop), include raw text only, or skip the characteristic")
    parser.add_argument("--no-pause", action="store_true")
    parser.add_argument("--quiet", action="store_true", help="Suppress debug messages")
    args = parser.parse_args(argv)
    DEBUG = not args.quiet
    root = args.root.resolve()
    if not root.is_dir():
        raise FileNotFoundError(root)
    try:
        args.template = select_template(args.template, args.template_dir)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    if args.template is None:
        return
    # Each directory is an independent Cpk data set (root first, then descendants).
    scan_root = root
    found = 0
    completed = 0
    failures = []

    def scan_error(exc):
        failures.append(str(exc))
        print(f"[ERROR] Cannot scan folder: {exc}")

    for directory, subfolders, filenames in os.walk(scan_root, onerror=scan_error):
        subfolders.sort(key=lambda name: (name.casefold(), name))
        folder = Path(directory)
        if not any(Path(name).suffix.lower() == ".dcl" and
                   (folder / name).is_file() for name in filenames):
            continue
        found += 1
        print(f"\nProcessing folder: {folder}")
        try:
            generate_folder(args, folder, scan_root)
            completed += 1
        except ReviewCancelled as exc:
            print(f"[CANCELLED] {folder}: {exc}")
            print("No new report was generated for this folder; any existing report is unchanged.")
            print(f"Folder summary: {completed}/{found} generated successfully before cancellation.")
            return
        except Exception as exc:
            failures.append(f"{folder}: {exc}")
            print(f"[ERROR] {folder}: {exc}")
            traceback.print_exc()

    if not found and not failures:
        raise ValueError(f"No DCL files found in {scan_root} or its subfolders")
    print(f"Folder summary: {completed}/{found} generated successfully.")
    if failures:
        raise RuntimeError(f"{len(failures)} folder/scan error(s); see messages above.")


def generate_folder(args, root, scan_root):
    input_folder = root
    merged_file = root / "merged.txt"
    limits_file = root / "limits.txt"
    base_cpk_file = args.template.resolve()
    print("=" * 70)
    print("CPK GENERATOR")
    print("=" * 70)
    if not input_folder.exists():
        raise FileNotFoundError(f"Input folder not found:\n{input_folder}")

    # Every DCL folder is an independent report with its own header.
    product_designation = prompt_required("Product designation: ")
    equipment_id = prompt_required("Measurement equipment ID: ")
    output_filename, sheet_name = report_names(product_designation)
    output_cpk_file = root / output_filename
    if (output_cpk_file.resolve() == base_cpk_file or
            (output_cpk_file.exists() and base_cpk_file.exists()
             and output_cpk_file.samefile(base_cpk_file))):
        raise ValueError("Selected template is also the output filename; choose a different product name or template.")

    config_path = args.tolerance_config
    if config_path is None and not (root / "tolerance_config.json").exists():
        scan_config = scan_root / "tolerance_config.json"
        adjacent = ROOT / "tolerance_config.json"
        if scan_config.is_file():
            config_path = scan_config
        elif adjacent.is_file():
            config_path = adjacent
    policy = resolve_policy(root, config_path)
    log(f"FROZEN           = {getattr(sys, 'frozen', False)}")
    if output_cpk_file.exists():
        print(f"NOTICE: an existing {output_cpk_file.name} will be replaced only on successful workbook save. "
              "If this run fails, do not use the older report as current.")

    for name, path in (
        ("ROOT", root), ("INPUT_FOLDER", input_folder),
        ("MERGED_FILE", merged_file), ("LIMITS_FILE", limits_file),
        ("BASE_CPK_FILE", base_cpk_file), ("OUTPUT_CPK_FILE", output_cpk_file)
    ):
        log(f"{name:16} = {path}")

    dcl_files = sorted((f for f in input_folder.iterdir()
                        if f.is_file() and f.suffix.lower() == ".dcl"),
                       key=lambda f: (f.name.casefold(), f.name))
    amount_of_dcl = len(dcl_files)
    print(f"DCL files found directly in folder: {amount_of_dcl}")
    if not dcl_files:
        raise ValueError(f"No DCL files found directly in {input_folder}")

    # Validate file structure first; only aligned samples are eligible for review.
    reference_file = dcl_files[0]
    reference = read_dcl(reference_file)
    expected = [signature(r) for r in reference]
    print(f"Reference DCL: {reference_file.name}")
    aligned = []
    audit = []
    for file in dcl_files:
        records = reference if file == reference_file else read_dcl(file)
        if len(records) != len(reference):
            reason = f"Record count differs: expected {len(reference)}, actual {len(records)}"
            audit.append((file.name, "REJECTED", reference_file.name,
                          len(records), "", "", "", "", reason))
            print(f"[SKIP] {file.name}: {reason}")
            continue
        wrong_names = [(i, exp, signature(rec)) for i, (rec, exp)
                       in enumerate(zip(records, expected), 1) if rec[1] != exp[0]]
        if wrong_names:
            i, exp, actual = wrong_names[0]
            reason = "Characteristic name/order differs; no automatic realignment"
            audit.append((file.name, "REJECTED", reference_file.name, len(records),
                          len(wrong_names), i, repr(exp), repr(actual), reason))
            print(f"[SKIP] {file.name}: record {i}: {reason}")
            continue
        aligned.append((file, records))
    mismatch_choices = review_characteristic_mismatches(
        aligned, signature, lambda rec: rec[2], is_gravir_identifier,
        args.ignore_gravir_identifier, args.characteristic_mismatch,
        root / "cpk_mismatch_audit.csv",
        validate_spec=lambda record, index: non_measurement_spec(
            record, index, policy, args.ignore_gravir_identifier))
    accepted_files = []
    all_measurements = []
    units = [set() for _ in reference]
    for file, records in aligned:
        differences = [(i, exp, signature(record))
                       for i, (record, exp) in enumerate(zip(records, expected), 1)
                       if signature(record) != exp]
        for i, record in enumerate(records, 1):
            if i in mismatch_choices or (args.ignore_gravir_identifier and is_gravir_identifier(record)):
                continue  # Raw-only or skipped characteristics have no numeric units.
            for raw in (record[2], record[3]):
                _, unit = scalar(raw)
                if unit:
                    units[i-1].add(unit)
            if len(units[i-1]) > 1:
                raise ValueError(f"{file.name}: characteristic #{i} {record[1]}: "
                                 f"conflicting units {sorted(units[i-1])}; normalize at source")
        accepted_files.append(file)
        all_measurements.append(["" if mismatch_choices.get(i) == "skip" else rec[2]
                                 for i, rec in enumerate(records, 1)])
        if differences:
            i, exp, actual = differences[0]
            reason = "; ".join(f"record {j}: {mismatch_choices[j]}" for j, _, _ in differences)
            audit.append((file.name, "ACCEPTED", reference_file.name, len(records),
                          len(differences), i, repr(exp), repr(actual), reason))
        else:
            audit.append((file.name, "REFERENCE" if file == reference_file else "ACCEPTED",
                          reference_file.name, len(records), 0, "", "", "", ""))
        log(f"{file.name}: {len(records)} records validated")
    with (root / "cpk_dcl_filter_audit.csv").open(
            "w", encoding="utf-8-sig", newline="") as fout:
        writer = csv.writer(fout)
        writer.writerow(["file", "status", "reference_file", "record_count",
                         "mismatch_count", "first_mismatch_record",
                         "expected_signature", "actual_signature", "reason"])
        writer.writerows(audit)

    rejected_count = len(dcl_files) - len(accepted_files)
    dcl_files = accepted_files
    amount_of_dcl = len(dcl_files)
    print(f"DCL files accepted: {amount_of_dcl}")
    print(f"DCL files rejected: {rejected_count}")
    print("DCL filter audit: cpk_dcl_filter_audit.csv")
    if rejected_count:
        print("WARNING: rejected DCL files are excluded from the report; "
              "original files remain unchanged.")
    if amount_of_dcl < 2:
        print("WARNING: only one matching DCL; capability indices are undefined.")
    elif amount_of_dcl < 30:
        print("WARNING: fewer than 30 matching DCLs; capability estimates may be unstable.")

    # One input DCL record = one output characteristic.
    # Coordinate preprocessing is deliberately external. Unprocessed pairs
    # remain literal text (as before), not partially parsed numeric values.
    limits_data = []
    merged_raw = list(zip(*all_measurements))
    coordinate_rows = set()
    process_rows = set()
    categorical_rows = set()
    skipped_rows = {i-1 for i, choice in mismatch_choices.items() if choice == "skip"}
    unsplit = 0
    specs = []
    modes = {"absolute": 0, "percent": 0, "none": 0}
    for idx, (record, values) in enumerate(zip(reference, merged_raw)):
        _, what, _, nominal, lcl, ucl = record
        try:
            if idx + 1 in mismatch_choices:
                choice = mismatch_choices[idx+1]
                spec = Spec("none", None, None, f"Characteristic review: {choice}; no numeric analysis (cpk_mismatch_audit.csv)")
                classification = "categorical" if choice == "include" else "skipped"
            else:
                spec, classification = non_measurement_spec(
                    record, idx + 1, policy, args.ignore_gravir_identifier)
        except ValueError as e:
            raise ValueError(f"Characteristic #{idx + 1} {what}: {e}") from e
        if classification == "process":
            process_rows.add(idx)
        elif classification == "categorical":
            categorical_rows.add(idx)
        specs.append(spec)
        calc_lcl, calc_ucl, mode = spec.lsl, spec.usl, spec.mode
        modes[mode] += 1
        limits_data.append((what, nominal, lcl, ucl, calc_lcl, calc_ucl))
        if (SPLIT_COORDINATE_PATTERN.search(what)
                and calc_lcl is None and calc_ucl is None):
            coordinate_rows.add(idx)
        if RAW_COORDINATE_PATTERN.search(what) and any("_" in v for v in values):
            unsplit += 1

    merged_data = [
        [None] * len(row) if i in skipped_rows
        else list(row) if (mismatch_choices.get(i+1) == "include"
                          or (args.ignore_gravir_identifier and is_gravir_identifier(reference[i])))
        else [measurement_value(raw) for raw in row]
        for i, row in enumerate(merged_raw)
    ]
    assert len(limits_data) == len(merged_data) == len(reference)
    if unsplit:
        print(f"WARNING: {unsplit} unsplit optical characteristics preserved as text. "
              "Run the chroma splitter before building to split them.")
    print(f"Source records  : {len(reference)}")
    print(f"Pre-split coordinate rows: {len(coordinate_rows)}")
    print(f"Non-measurement process rows (blank limits): {len(process_rows)}")
    print(f"Categorical rows (blank numeric limits): {len(categorical_rows)}")

    print(f"Characteristics : {len(limits_data)}")
    print(f"Merged rows     : {len(merged_data)}")
    print(f"Absolute limits : {modes['absolute']}")
    print(f"Percent limits  : {modes['percent']}")
    print(f"No numeric spec : {modes['none']}")

    # Do not infer replacement tolerances or discard the measurements.
    # Equal numeric limits are retained, flagged, and excluded from
    # capability calculations. Other review reasons remain fatal unless
    # explicitly accepted through the existing policy.
    zero_width_rows = {
        i for i, spec in enumerate(specs)
        if spec.lsl is not None and spec.usl is not None and spec.lsl == spec.usl
    }
    audit_specs = [
        replace(spec, review=True, reason=spec.reason +
                ("; strict mode: workbook blocked" if args.strict_limits
                 else "; capability indices suppressed (Cp/Cpk/Cpl/Cpu)"))
        if i in zero_width_rows else spec
        for i, spec in enumerate(specs)
    ]
    write_limit_audit(root / "cpk_limit_audit.csv",
                      ((r[1], r[3], r[4], r[5]) for r in reference), audit_specs)
    print(f"Limit modes requiring review: {sum(s.review for s in audit_specs)} (cpk_limit_audit.csv)")
    if args.strict_limits:
        check_review(audit_specs, False)
    else:
        check_review([s for i, s in enumerate(specs) if i not in zero_width_rows],
                     args.accept_inferred)
    if zero_width_rows:
        print(f"WARNING: {len(zero_width_rows)} zero-width specifications; "
              "measurements and limits retained, capability indices left blank. "
              "Review cpk_limit_audit.csv.")
    if base_cpk_file == output_cpk_file.resolve():
        raise ValueError("The Cpk template is also the output filename")
    if not base_cpk_file.exists():
        raise FileNotFoundError(f"Template not found:\n{base_cpk_file}")
    wb = load_workbook(base_cpk_file)
    ws = select_report_worksheet(wb)
    populate_report_header(ws, product_designation, equipment_id, sheet_name)
    start_row = 5
    last_row = start_row + len(limits_data) - 1
    last_col_no = 16 + amount_of_dcl
    last_col = get_column_letter(last_col_no)

    if len(limits_data) > MAX_CHARACTERISTICS or amount_of_dcl > MAX_SAMPLES:
        wb.close()
        raise ValueError(f"Template supports at most {MAX_CHARACTERISTICS} characteristics "
                         f"and {MAX_SAMPLES} samples; got {len(limits_data)} and {amount_of_dcl}.")
    # Explicit fixed capacities are required: sparsely saved templates may not
    # expose the complete preallocated range in openpyxl's max_row/max_column.
    extend_report_capacity(ws)
    max_row = max(ws.max_row, LAST_DATA_ROW)
    max_col = max(ws.max_column, 16+MAX_SAMPLES)
    # Clear old input values only, retaining template formatting,
    # headers and column P. This also allows a previously filled
    # workbook to serve as a test template without stale measurements.
    for row in ws.iter_rows(min_row=start_row, min_col=13,
                            max_row=max_row, max_col=max_col):
        for cell in row:
            if cell.column != 16 and cell.value is not None:
                cell.value = None

    incomplete_rows = {i for i, row in enumerate(merged_data)
                       if any(not isinstance(value, (int, float)) for value in row)}
    with (root / "cpk_characteristic_audit.csv").open("w", encoding="utf-8-sig", newline="") as fout:
        writer = csv.writer(fout)
        writer.writerow(["index", "characteristic", "numeric_count", "missing_or_text_count", "status"])
        for i, row in enumerate(merged_data):
            numeric = sum(isinstance(x, (int,float)) for x in row)
            status = ("SKIPPED_BY_REVIEW" if i in skipped_rows else
                      "INCLUDED_RAW_ONLY" if mismatch_choices.get(i+1) == "include" else
                      "EXCLUDED_NONMEASUREMENT" if i in coordinate_rows | process_rows | categorical_rows else
                      "ZERO_WIDTH" if i in zero_width_rows else
                      "INCOMPLETE_OR_NONNUMERIC" if i in incomplete_rows else
                      "INSUFFICIENT_OR_CONSTANT" if numeric < 2 or len(set(row)) == 1 else
                      "NO_NUMERIC_SPEC" if specs[i].lsl is None and specs[i].usl is None else "NUMERIC_CANDIDATE")
            writer.writerow([i+1, limits_data[i][0], numeric, len(row)-numeric, status])
    if incomplete_rows:
        print(f"WARNING: {len(incomplete_rows)} characteristic(s) contain text or missing data; capability suppressed for these rows.")
    for r, (limit_row, measurements) in enumerate(
            zip(limits_data, merged_data), start=start_row):
        if r - start_row in skipped_rows:
            # Leave the original position blank; never shift the following rows.
            for c in range(1, 13):
                ws.cell(r, c).value = None
            continue
        what, _, _, _, calc_lcl, calc_ucl = limit_row
        ws.cell(r, 13).value = what
        ws.cell(r, 13).data_type = "s"  # Test names are literal text.
        # Explicitly store real numbers, not formatted strings.
        for c, value in ((14, calc_lcl), (15, calc_ucl)):
            cell = ws.cell(r, c)
            cell.value = value
            fmt = ("0.000000E+00" if value is not None and 0 < abs(value) < 0.0001
                   else "0.000000")
            cell.number_format = fmt
            ws.cell(r, c - 3).number_format = fmt
        for c, value in enumerate(measurements, start=17):
            cell = ws.cell(r, c)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"
        if r - start_row in coordinate_rows | process_rows | categorical_rows:
            write_coordinate_formulas(ws, r)
        else:
            write_formulas(ws, r, last_col,
                           suppress_capability=(r - start_row in zero_width_rows | incomplete_rows))

    # Guard unused analysis rows without changing the sheet layout.
    # Do not calculate capability for rows with no test name.
    for r in range(last_row + 1, max_row + 1):
        # A previously filled template can contain literal stale analysis values.
        # Clear these as well as input values; preserve the template's styles.
        for c in range(1, 13):
            ws.cell(r, c).value = None

    # Keep existing semicolon-separated intermediate file structure.
    # Raw tolerances stay in columns 3/4; missing calculated specs
    # are blank. Preserve full numeric precision, not six-place rounding.
    with limits_file.open("w", encoding="utf-8", newline="") as fout:
        writer = csv.writer(fout, delimiter=";", lineterminator="\n")
        writer.writerow(["what", "nominal", "lcl", "ucl", "calc_lcl", "calc_ucl"])
        writer.writerows(limits_data)
    with merged_file.open("w", encoding="utf-8", newline="") as fout:
        writer = csv.writer(fout, delimiter=";", lineterminator="\n")
        writer.writerows(merged_raw)

    configure_report(wb, ws, limits_data, merged_data,
                     coordinate_rows | process_rows | categorical_rows | skipped_rows | incomplete_rows, last_row)
    # Do not destroy an existing report if saving the new workbook fails.
    # Stage a regular file in the output directory, not a dot-prefixed
    # file or a temporary subdirectory (which may be restricted on SMB).
    temp_name = None
    try:
        fd, temp_name = tempfile.mkstemp(prefix="cpk_stage_", suffix=".xlsx", dir=root)
        os.close(fd)
        wb.save(temp_name)
        try:
            os.replace(temp_name, output_cpk_file)
        except PermissionError as exc:
            raise PermissionError(
                f"Cannot replace {output_cpk_file}. Close it in Excel, check write "
                "permissions, and run again. The existing report was not replaced."
            ) from exc
    finally:
        try:
            wb.close()
        finally:
            if temp_name is not None:
                try:
                    Path(temp_name).unlink(missing_ok=True)
                except OSError as exc:
                    # Do not let a cleanup failure obscure the save/replace error.
                    print(f"WARNING: could not remove temporary file {temp_name}: {exc}",
                          file=sys.stderr)
    print(f"Created: {limits_file.name}")
    print(f"Created: {merged_file.name}")
    print(f"Created: {output_cpk_file.name}")
    with (root / "cpk_sources.csv").open("w", encoding="utf-8", newline="") as fout:
        writer = csv.writer(fout)
        writer.writerow(["excel_column", "file"])
        writer.writerows((get_column_letter(i), path.name) for i, path in enumerate(dcl_files, 17))
    print(f"Measurement cells written: {len(limits_data) * amount_of_dcl}")
    print("Done.")


# ==========================================================
# ENTRY POINT
# ==========================================================
def cli():
    exit_code = 0
    try:
        main()
    except SystemExit as exc:
        # argparse --help or an invalid argument.
        exit_code = exc.code
    except Exception as exc:
        print()
        print("=" * 70)
        print("FATAL ERROR")
        print("=" * 70)
        print(f"Type    : {type(exc).__name__}")
        print(f"Message : {exc}")
        traceback.print_exc()
        exit_code = 1
    finally:
        if "--no-pause" not in sys.argv and (
                getattr(sys, "frozen", False) or
                (sys.stdin is not None and sys.stdin.isatty())):
            try:
                input("\nPress ENTER to exit...")
            except (EOFError, KeyboardInterrupt, OSError):
                pass
    return exit_code


if __name__ == "__main__":
    sys.exit(cli())

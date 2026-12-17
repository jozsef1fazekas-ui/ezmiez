"""All-in-one DCL -> Gage R&R builder, revision 4.1 — dynamic characteristics, fixed part slots (Python 3.9+, openpyxl).

Run from any working directory. Input folders 1..10 (or 01..10) are next to the script
(or executable), unless --root is supplied. Run --help for options.
"""
from pathlib import Path
from dataclasses import dataclass, replace
from copy import copy
from datetime import date
import argparse
import csv
import sys
import traceback
import os
import tempfile
import re

DEPENDENCY_ERROR = None
try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from rr_layout import SEED_CHARACTERISTICS, check_count, resize_workbook
    from openpyxl.workbook.properties import CalcProperties
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.pagebreak import RowBreak, ColBreak
    from openpyxl.styles import Alignment, Font
    from tolerance_policy import (Spec, calculate_spec, scalar, MISSING, resolve_policy,
                                  write_limit_audit, check_review)
except ImportError as exc:
    DEPENDENCY_ERROR = exc

ROOT = (Path(sys.executable) if getattr(sys, "frozen", False)
        else Path(__file__)).resolve().parent

SHARED_TEMPLATE_DIR = Path('\\\\nas1\\minbizt4\\!Felhasználók\\Fazekas\\cpk&randr\\to_be_used\\current___dynamic')
TEMPLATE_NAMES = ('base_RR_6sigma_MSA4_A4_EMP_EN.xlsx', 'base_RR_6sigma_MSA4_A4_EMP_HU.xlsx', 'base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx', 'base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx')

SHEET_NAME = "FICHIER DE MESU"
RECAP_SHEET = "RECAPITULAT"
GRAPH_SHEET = "GRAPHIQUES MSA"
EMP_INPUT_ROWS = (288, 320, 324)


def select_template(explicit=None, template_dir=SHARED_TEMPLATE_DIR):
    """Select a BASE workbook once per run; NAS first, visible local fallback."""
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
    print(f"\nTemplate directory: {template_dir}")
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


FOLDER_COUNT = 10
FILES_PER_FOLDER = 10                 # 10 ordered parts per trial block; 10th block is extra
CORE_SLOTS = 9 * FILES_PER_FOLDER
PART_SLOT_NAME = re.compile(r"(?:0[1-9]|10)\.dcl", re.IGNORECASE)
FIRST_COL = 6                         # F
FIRST_ROW = 5
DEBUG = True

def log(msg):
    if DEBUG:
        print(f"[DEBUG] {msg}")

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

SPLIT_COORDINATE_PATTERN = re.compile(
    r"(?:^|_)(?:CIEX|CHROMACITY|CHROMATICITY)_[XY]$", re.I
)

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


def is_gravir_identifier(rec):
    """Recognize the same GRAVIR text identifier as the Cpk builder."""
    return (rec.name == "[GRAVIR]" and rec.lower == rec.upper == "0"
            and re.fullmatch(r"[A-Za-z0-9]+", rec.nominal) is not None
            and re.search(r"[A-Za-z]", rec.nominal) is not None
            and re.search(r"[0-9]", rec.nominal) is not None)


def classify_spec(rec, index, policy, ignore_gravir_identifier=False):
    """Match the checked Cpk classification without changing shared policy."""
    if ignore_gravir_identifier and is_gravir_identifier(rec):
        return Spec("none", None, None,
                    "GRAVIR text identifier; placeholder zero limits suppressed"), "categorical"
    if (rec.name.casefold() == "vtaepn[]"
            and rec.nominal.casefold() == "nom_nom"
            and rec.lower == rec.upper and rec.lower.casefold() not in MISSING
            and scalar(rec.lower)[0] is None):
        return Spec("none", None, None,
                    "categorical identifier; raw expected text retained"), "categorical"
    spec = calculate_spec(index, rec.name, rec.nominal, rec.lower, rec.upper, policy)
    if (rec.name.upper() in PROCESS_STEP_NAMES and scalar(rec.nominal)[0] == 0
            and spec.lsl == 0 and spec.usl == 0):
        return Spec("none", None, None,
                    "process step; placeholder zero-width limits suppressed"), "process"
    if (SPLIT_COORDINATE_PATTERN.search(rec.name)
            and spec.lsl is None and spec.usl is None):
        return spec, "coordinate"
    return spec, "measurement"

@dataclass(frozen=True)
class Record:
    name: str
    measurement: str
    nominal: str
    lower: str
    upper: str

    @property
    def signature(self):
        return self.name, self.nominal, self.lower, self.upper

def measurement(raw):
    n, _ = scalar(raw)
    if n is not None:
        return n
    return None if raw.strip().lower() in MISSING else raw

def read_dcl(path):
    """Single header record; never discard the first measurement."""
    records = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f, skipinitialspace=True, strict=True)
        if not any(next(reader, [])):
            raise ValueError(f"{path}: empty file")
        for fields in reader:
            fields = [x.strip() for x in fields]
            if not any(fields):
                continue
            if len(fields) != 6 or not fields[1]:
                raise ValueError(
                    f"{path}:{reader.line_num}: expected six fields "
                    f"(status, name, measured, nominal, LCL, UCL); got {fields!r}"
                )
            records.append(Record(*fields[1:]))
    if not records:
        raise ValueError(f"{path}: no measurement records")
    return records

def write_table(path, rows, delimiter=";"):
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f, delimiter=delimiter, lineterminator="\n")
        writer.writerows(rows)

def set_cell(ws, r, c, value):
    cell = ws.cell(r, c)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"          # literal text, not an Excel formula

@dataclass(frozen=True)
class ReportHeader:
    product_name: str
    product_id: str
    measurement_tool: str
    report_date: date


def prompt_required(prompt):
    while True:
        value = input(prompt).strip()
        if value and not re.search(r"[\x00-\x1f]", value):
            return value
        print("Please enter a nonempty value without invalid control characters.")


def prompt_report_header():
    return ReportHeader(
        prompt_required("Product name: "),
        prompt_required("Product ID: "),
        prompt_required("Measurement tool name: "),
        date.today(),
    )


def report_filename(product_name):
    if product_name is None:
        return "RR_<product>.xlsx"
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", product_name)
    available = 255 - len("RR_.xlsx")
    safe = (safe.encode("utf-16-le")[:available * 2]
            .decode("utf-16-le", errors="ignore").rstrip(" .")) or "Product"
    return f"RR_{safe}.xlsx"


def existing_reports(root):
    return {p for p in root.iterdir() if p.is_file() and
            re.fullmatch(r"(?:generated__rr_\d+_\d+|RR_.+)\.xlsx",
                         p.name, re.IGNORECASE)
            and not p.name.casefold().startswith("rr_stage_")}


def populate_report_header(recap, header):
    for r, value in enumerate((header.product_name, header.product_id,
                               header.measurement_tool, header.report_date), 1):
        set_cell(recap, r, 11, value)
    recap["K4"].number_format = "yyyy-mm-dd"


def numbered_folder(root, folder_no):
    plain = root / str(folder_no)
    padded = root / f"{folder_no:02d}"
    if plain != padded and plain.is_dir() and padded.is_dir():
        raise ValueError(f"Both {plain} and {padded} exist; keep one directory for each sample number")
    return plain if plain.is_dir() else padded if padded.is_dir() else plain


def discover(root, allow_incomplete):
    slots = []
    for folder_no in range(1, FOLDER_COUNT + 1):
        folder = numbered_folder(root, folder_no)
        files = []
        # Windows is case in-sensitive; also recognize uppercase extension on Linux.
        if folder.is_dir():
            files = sorted((x for x in folder.iterdir()
                            if x.is_file() and x.suffix.lower() == ".dcl"),
                           key=lambda x: (x.name.casefold(), x.name))
        print(f"Folder {folder_no:2} ({folder.name}): {len(files)} DCL files")
        if len(files) > FILES_PER_FOLDER:
            raise ValueError(f"{folder}: more than {FILES_PER_FOLDER} files")
        if len(files) != FILES_PER_FOLDER and not allow_incomplete:
            raise ValueError(
                f"{folder}: expected {FILES_PER_FOLDER} files for the 10x10 "
                "template. Use --allow-incomplete to retain missing slots."
            )
        # The grouper names files by physical part slot, not by their rank
        # among the files present. Never compact a missing middle position.
        numbered = [f for f in files if PART_SLOT_NAME.fullmatch(f.name)]
        if len(numbered) == len(files):
            by_slot = {}
            for f in numbered:
                part = int(f.stem)
                if part in by_slot:
                    raise ValueError(f"{folder}: duplicate part slot {part:02d}")
                by_slot[part] = f
            slots.extend(by_slot.get(part) for part in range(1, FILES_PER_FOLDER + 1))
        elif numbered:
            raise ValueError(f"{folder}: mixed part-slot and legacy filenames; use 01.dcl..10.dcl consistently")
        elif len(files) == FILES_PER_FOLDER:
            # Backward compatibility: complete legacy folders use sorted order.
            slots.extend(files)
        else:
            raise ValueError(f"{folder}: missing part positions cannot be established from legacy filenames. "
                             "Regroup or name the remaining files 01.dcl..10.dcl by their actual part slots.")
    if not any(slots):
        raise ValueError("No DCL files found in numbered folders 1..10")
    return slots

def collect(slots, policy=None, ignore_gravir_identifier=False, gravir_audit=None,
            mismatch_mode="ask", mismatch_audit_path=None):
    reference = None
    reference_path = None
    parsed = []
    aligned = []
    for path in slots:
        if path is None:
            parsed.append(None)
            continue
        data = read_dcl(path)
        if reference is None:
            reference, reference_path = data, path
            print(f"Reference DCL: {path}")
        if len(data) != len(reference):
            raise ValueError(f"{path}: {len(data)} tests, expected {len(reference)} "
                             f"from {reference_path}; no padding or shifting of tests")
        for idx, (rec, ref) in enumerate(zip(data, reference), 1):
            if rec.name != ref.name:
                raise ValueError(f"{path}: characteristic #{idx} name/order mismatch\n"
                                 f"Expected {ref.signature!r}\nFound {rec.signature!r}")
        parsed.append(data)
        aligned.append((path, data))
    if not aligned:
        raise ValueError("No DCL measurements")
    if mismatch_audit_path is None:
        mismatch_audit_path = reference_path.parent / "rr_mismatch_audit.csv"
    mismatch_choices = review_characteristic_mismatches(
        aligned, lambda rec: rec.signature, lambda rec: rec.measurement,
        is_gravir_identifier, ignore_gravir_identifier, mismatch_mode, mismatch_audit_path,
        validate_spec=lambda rec, index: classify_spec(
            rec, index, policy, ignore_gravir_identifier=ignore_gravir_identifier))
    units = [set() for _ in reference]
    for path, data in aligned:
        for idx, (rec, ref) in enumerate(zip(data, reference), 1):
            gravir = (ignore_gravir_identifier and is_gravir_identifier(rec)
                      and is_gravir_identifier(ref))
            if idx in mismatch_choices or gravir:
                if (gravir and rec.signature != ref.signature and gravir_audit is not None
                        and mismatch_choices.get(idx) == "include"):
                    gravir_audit.append([str(path), idx, rec.name, str(reference_path),
                                         ref.nominal, rec.nominal, rec.measurement,
                                         rec.lower, rec.upper])
                continue
            _, unit = scalar(rec.measurement)
            _, nom_unit = scalar(rec.nominal)
            if unit:
                units[idx-1].add(unit)
            if nom_unit:
                units[idx-1].add(nom_unit)
            if len(units[idx-1]) > 1:
                raise ValueError(f"{path}: #{idx} {rec.name}: conflicting units "
                                 f"{sorted(units[idx-1])}; normalize at source")
        log(f"{path.parent.name}/{path.name}: {len(data)} records validated")
    raw = [[data[i].measurement if data is not None and mismatch_choices.get(i+1) != "skip" else ""
            for data in parsed] for i in range(len(reference))]
    values = [
        [None] * len(row) if mismatch_choices.get(i) == "skip"
        else [x if x else None for x in row]
        if (mismatch_choices.get(i) == "include" or (ignore_gravir_identifier and is_gravir_identifier(rec)))
        else [measurement(x) for x in row]
        for i, (rec, row) in enumerate(zip(reference, raw), 1)
    ]
    specs = []
    classifications = []
    for i, rec in enumerate(reference, 1):
        try:
            if i in mismatch_choices:
                choice = mismatch_choices[i]
                spec = Spec("none", None, None, f"Metadata mismatch: {choice}; reviewed metadata or invalid specification; no numeric analysis")
                classification = "categorical" if choice == "include" else "skipped"
            else:
                spec, classification = classify_spec(
                    rec, i, policy, ignore_gravir_identifier=ignore_gravir_identifier)
            specs.append(spec)
            classifications.append(classification)
        except ValueError as e:
            raise ValueError(f"Characteristic #{i} {rec.name}: {e}") from e
    return reference, raw, values, specs, classifications


def write_audit(root, slots, records, specs):
    write_table(root/"rr_sources.csv", [
        ["excel_row", "folder", "repeat_slot", "file"],
        *[[FIRST_ROW+i, i//FILES_PER_FOLDER+1, i%FILES_PER_FOLDER+1,
           str(path.relative_to(root)) if path else ""]
          for i, path in enumerate(slots)]
    ], ",")
    write_limit_audit(root/"rr_limit_audit.csv",
                      ((r.name, r.nominal, r.lower, r.upper) for r in records), specs)

def write_characteristic_audit(root, records, values, specs, classifications, slots, product_name=None):
    """Distinguish numeric-study candidates from excluded/preview columns."""
    rows = []
    present = [i for i, path in enumerate(slots) if path is not None]
    core = [i for i in present if i < CORE_SLOTS]
    supplementary = [i for i in present if i >= CORE_SLOTS]
    supplementary_slots = FOLDER_COUNT * FILES_PER_FOLDER - CORE_SLOTS
    for i, (rec, vals, spec, kind) in enumerate(zip(records, values, specs, classifications)):
        numeric = sum(isinstance(vals[j], (int, float)) for j in present)
        missing = sum(vals[j] is None for j in present)
        text = len(present) - numeric - missing
        core_numeric = sum(isinstance(vals[j], (int, float)) for j in core)
        supp_numeric = sum(isinstance(vals[j], (int, float)) for j in supplementary)
        core_status = "COMPLETE_NUMERIC" if core_numeric == CORE_SLOTS else "INCOMPLETE_OR_NONNUMERIC"
        supp_status = "COMPLETE_NUMERIC" if supp_numeric == supplementary_slots else "INCOMPLETE_OR_NONNUMERIC"
        if kind == "skipped":
            status = "SKIPPED_BY_REVIEW"
        elif kind == "categorical" and spec.reason.startswith("Metadata mismatch:"):
            status = "INCLUDED_RAW_ONLY"
        elif kind in ("process", "categorical"):
            status = "EXCLUDED_NONMEASUREMENT"
        elif core_status != "COMPLETE_NUMERIC":
            status = "INCOMPLETE_OR_NONNUMERIC"
        elif spec.review:
            status = "REVIEW_LIMITS"
        elif spec.lsl is None or spec.usl is None:
            status = "NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE"
        else:
            status = "NUMERIC_CANDIDATE"
        rows.append([i+1, rec.name, kind, status, numeric, missing, text,
                     len(slots)-len(present), spec.lsl, spec.usl,
                     report_filename(product_name), FIRST_COL+i,
                     len(core), core_numeric, CORE_SLOTS-len(core), core_status,
                     len(supplementary), supp_numeric, supplementary_slots-len(supplementary), supp_status])
    write_table(root/"rr_characteristic_audit.csv", [
        ["index", "characteristic", "classification", "import_status",
         "numeric_observations", "missing_observations", "text_observations",
         "empty_file_slots", "lsl", "usl", "workbook", "excel_column_number",
         "core_files_present", "core_numeric_observations", "core_empty_file_slots", "core_status",
         "supplementary_files_present", "supplementary_numeric_observations", "supplementary_empty_file_slots", "supplementary_status"],
        *rows], ",")
    return rows


def write_intermediates(root, records, raw, specs):
    # Keep the original transposed limits format, and merged test rows.
    columns = [
        ("what", [r.name for r in records]),
        ("nominal", [r.nominal for r in records]),
        ("lsl", [r.lower for r in records]),
        ("usl", [r.upper for r in records]),
        ("calc_lsl", [s.lsl for s in specs]),
        ("calc_usl", [s.usl for s in specs]),
    ]
    write_table(root/"limits.txt", ([name, *values] for name, values in columns))
    write_table(root/"merged.txt", raw)
    for j in range(FOLDER_COUNT):
        folder = numbered_folder(root, j+1)
        if folder.is_dir():
            a, b = j*FILES_PER_FOLDER, (j+1)*FILES_PER_FOLDER
            write_table(folder/"output_multi_col.txt", (row[a:b] for row in raw))

def resolved_units(records, raw, ignore_gravir_identifier=False, classifications=None):
    """Resolve units from actual readings and nominal values; no unit conversion."""
    result = []
    for i, (rec, readings) in enumerate(zip(records, raw)):
        if ((classifications is not None and classifications[i] in ("categorical", "skipped"))
                or (ignore_gravir_identifier and is_gravir_identifier(rec))):
            result.append(None)
            continue
        units = {unit for value in (rec.nominal, *readings)
                 for _, unit in (scalar(value),) if unit}
        if len(units) > 1:
            raise ValueError(f"{rec.name}: conflicting units {sorted(units)}")
        result.append(next(iter(units), None))
    return result


def validate_template(wb):
    """Check the known BASE layout before clearing characteristic-specific cells."""
    required = {SHEET_NAME, RECAP_SHEET, GRAPH_SHEET, "CAPA VALEO", "CAPA QS9000"}
    missing = required.difference(wb.sheetnames)
    if missing:
        raise ValueError(f"Template missing worksheets: {sorted(missing)}")
    ws = wb[SHEET_NAME]
    if any(ws.cell(r, c).data_type != "f" for r in (111, 112, 127, 129, 138)
           for c in (FIRST_COL, FIRST_COL+SEED_CHARACTERISTICS-1)):
        raise ValueError("Unrecognized BASE calculation layout; expected 50 characteristics in F:BC")
    emp = ws["F290"].data_type == "f"
    if emp:
        if ws["BC290"].data_type != "f" or "F288" not in str(ws["F116"].value):
            raise ValueError("Unrecognized EMP layout; cannot safely reset optional inputs")
        if any(ws.cell(r, c).data_type == "f" for r in EMP_INPUT_ROWS
               for c in range(FIRST_COL, FIRST_COL+SEED_CHARACTERISTICS)):
            raise ValueError("EMP optional input rows contain formulas; use an unmodified BASE template")
    elif ws["D281"].value is not None:
        raise ValueError("Unknown EMP settings layout; use one of the supported BASE templates")
    return emp


def clear_chart_caches(graph):
    """Remove old template chart data caches, not source formulas or chart formatting."""
    for chart in graph._charts:
        for component in chart._charts:
            for series in component.series:
                for name in ("cat", "val", "xVal", "yVal", "bubbleSize", "tx"):
                    source = getattr(series, name, None)
                    for ref_name, cache_name in (("numRef", "numCache"),
                                                 ("strRef", "strCache"),
                                                 ("multiLvlStrRef", "multiLvlStrCache")):
                        ref = getattr(source, ref_name, None)
                        if ref is not None and getattr(ref, "f", None):
                            setattr(ref, cache_name, None)


def merge_print_note(graph, row, text, height=28):
    """Merge only known unused cells on a report note row, not chart data."""
    if any(graph.cell(row, c).value is not None for c in (2, 3)):
        raise ValueError(f"Unexpected contents in graph print note row {row}")
    graph.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    cell = graph.cell(row, 1)
    cell.value = text
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    graph.row_dimensions[row].height = max(graph.row_dimensions[row].height or 15, height)


def configure_graph_print(graph, emp, configurable, has_preview_columns):
    """A4 portrait, separate print regions, matching the original A4 chart layout.

    Fixed scale (rather than fitting the whole sheet) keeps each report region
    readable. Chart source tables and dropdown helper columns are not printed.
    """
    if not emp and graph.print_area:
        return  # preserve an original A4 template's own layout
    areas = ["A1:C31", "A32:C60", "U1:AD44", "U45:AD88",
             "U89:AD132", "U133:AD175"]
    if emp:
        hungarian = graph["A3"].value == "Jellemző"
        label = "Jellemző: " if hungarian else "Characteristic: "
        # EMP summary occupies its own page, without the A262:I265 source table.
        # Original EMP rows were 30 pt each; compact single-line rows so both
        # EMP charts and the summary fit a single A4 page per print region.
        for row in range(230, 261):
            label_text = str(graph.cell(row, 1).value or "")
            graph.row_dimensions[row].height = 30 if len(label_text) > 40 or row in (235, 250, 251, 252) else 18
        for row in (230, 231, 234):
            merge_print_note(graph, row, graph.cell(row, 1).value, 30 if row == 231 else 23)
        notes = "\n".join(str(graph.cell(r, 1).value) for r in (266, 267, 268))
        merge_print_note(graph, 261, notes, 58)
        graph["C232"] = f'="{label}"&$B$7'
        graph["C232"].alignment = Alignment(wrap_text=True, vertical="center")
        graph.row_dimensions[232].height = 30
        # Use the chart page's otherwise empty header/footer rows. Chart anchors
        # are unchanged and end before the bottom boundary of each print region.
        graph.merge_cells("U229:AD229")
        graph["U229"] = f'="EMP | {label}"&$B$7'
        graph["U229"].font = Font(name="Arial", bold=True, size=12)
        graph.row_dimensions[229].height = 21
        areas.extend(["A230:C261", "U229:AD268"])
        if configurable:
            graph.merge_cells("U290:AD290")
            graph["U290"] = f'="{label}"&$B$7'
            graph["U290"].font = Font(name="Arial", bold=True, size=12)
            graph.row_dimensions[290].height = 21
            areas.append("U269:AD291")
    graph.print_area = areas
    graph.print_title_rows = None
    graph.print_title_cols = None
    graph.row_breaks = RowBreak()
    graph.col_breaks = ColBreak()
    setup = graph.page_setup
    setup.paperSize = graph.PAPERSIZE_A4
    setup.orientation = graph.ORIENTATION_PORTRAIT
    setup.scale = 85
    setup.fitToWidth = None
    setup.fitToHeight = None
    setup.id = None
    setup.usePrinterDefaults = False
    graph.sheet_properties.pageSetUpPr.fitToPage = False
    graph.sheet_properties.pageSetUpPr.autoPageBreaks = False
    graph.page_margins = PageMargins(left=.35, right=.35, top=.45, bottom=.45,
                                     header=.2, footer=.2)
    graph.print_options.horizontalCentered = True
    graph.print_options.verticalCentered = False
    graph.print_options.gridLines = False
    graph.print_options.headings = False
    graph.oddFooter.right.text = "&P / &N"
    graph.oddFooter.right.size = 9
    if has_preview_columns:
        graph.oddFooter.left.text = "Ellenőrizendő oszlopok / Review columns: rr_characteristic_audit.csv"
        graph.oddFooter.left.size = 8


def guard_legacy_results(wb, n, excluded=()):
    """Keep valid legacy estimators, but do not turn missing inputs into zeros.

    Apply in the generated report after layout expansion; the BASE is read-only.
    The legacy tolerance ratios require 90 numeric core readings, nonconstant
    readings and two ordered numeric limits. Descriptive EV/AV/PV statistics
    do not need an engineering tolerance. The modern study/EMP formulas are
    independent of this legacy guard.
    """
    ws, valeo, qs, recap = (wb[name] for name in
                           (SHEET_NAME, "CAPA VALEO", "CAPA QS9000", RECAP_SHEET))
    excluded = set(excluded)
    def guard(cell, condition):
        if cell.data_type == "f":
            cell.value = f'=IFERROR(IF({condition},{cell.value[1:]},""),"")'
    def numeric_link(cell):
        if cell.data_type == "f":
            ref = cell.value[1:]
            cell.value = f'=IFERROR(IF(ISNUMBER({ref}),{ref},""),"")'
    for i in range(n):
        if i in excluded:
            continue
        col = get_column_letter(FIRST_COL + i)
        vb, qb, rr = 40*i, 20*i, 8+i
        src = f"'{SHEET_NAME}'!${col}$"
        core = f"{src}5:${col}$94"
        complete = f'COUNT({core})={CORE_SLOTS}'
        width = f'AND(ISNUMBER({src}2),ISNUMBER({src}3),{src}3>{src}2)'
        valid = f'AND({complete},{width},MAX({core})>MIN({core}))'
        # Do not present an absent engineering limit as zero in the legacy header.
        for r in (7, 8):
            numeric_link(valeo.cell(vb+r, 8))
        guard(valeo.cell(vb+9, 8), width)
        raw_rows = {13,14,15,18,19,20,23,24,25}
        for r in range(13, 33):
            for cell in next(valeo.iter_rows(min_row=vb+r, max_row=vb+r, min_col=2, max_col=26)):
                if r in raw_rows and 4 <= cell.column <= 13:
                    numeric_link(cell)
                elif r == 30 and cell.column in (4, 6, 26):
                    if cell.column == 4:
                        numeric_link(cell)
                    else:
                        guard(cell, f'ISNUMBER(D{vb+30})')
                else:
                    guard(cell, complete)
        for r in (3, 5, 7, 9):
            guard(qs.cell(qb+r, 9), valid)
        for r in (4, 6, 8, 10, 12):
            guard(qs.cell(qb+r, 5), complete)
        numeric_link(qs.cell(qb+12, 9))
        for c in (3, 4, 6, 7, 8, 9, 10, 11):
            numeric_link(recap.cell(rr, c))
        guard(recap.cell(rr, 12), f'ISNUMBER(K{rr})')
        # Specification-based counts and configurable capability results must
        # not treat equal limits as a valid one-point tolerance. Keep one-sided
        # specifications and the explicitly entered EMP width override intact.
        engineering = (f'AND(OR(ISNUMBER({col}2),ISNUMBER({col}3)),'
                       f'OR(NOT(ISNUMBER({col}2)),NOT(ISNUMBER({col}3)),{col}3>{col}2))')
        for r in (153, 311, *((265, 266, 267, 269, 270, 271, 272, 273)
                               if ws.cell(267, FIRST_COL+i).data_type == "f" else ())):
            guard(ws.cell(r, FIRST_COL+i), engineering)
    # The harmonised BASE has this 1,000-characteristic raw-data CF range.
    # Extend it when a larger study is generated; preserve its relative origin.
    cf = valeo.conditional_formatting
    original = list(cf._cf_rules.items())
    cf._cf_rules.clear()
    for key, rules in original:
        if str(key.sqref) == "D13:M39985":
            key = copy(key)
            key.sqref = f"D13:M{40*(n-1)+25}"
        cf._cf_rules.setdefault(key, []).extend(rules)


def generate_workbooks(root, template, records, values, specs, classifications, staged_files, header, units=None):
    outputs = []
    if units is None:
        units = [scalar(rec.nominal)[1] or None for rec in records]
    if not (len(records) == len(values) == len(specs) == len(classifications) == len(units)):
        raise ValueError("Characteristic data arrays have different lengths")
    if any(len(row) != FOLDER_COUNT*FILES_PER_FOLDER for row in values):
        raise ValueError("Each characteristic must have exactly 100 fixed measurement slots")
    check_count(len(records))
    start, end = 0, len(records)
    wb = load_workbook(template)
    try:
        emp = validate_template(wb)
        resize_workbook(wb, end)
        ws = wb[SHEET_NAME]
        graph = wb[GRAPH_SHEET]
        configurable = isinstance(graph["B2"].value, (int, float)) and ws["F267"].data_type == "f"
        # Keep raw values of excluded process/categorical records outside
        # the calculation input sheet; keep characteristic positions fixed.
        raw_sheet = None
        title = "RR NONMEASUREMENT"
        if title in wb.sheetnames:
            raise ValueError(f"Template already contains reserved sheet {title!r}; use clean base_rr.xlsx")
        if any(k in ("process", "categorical") for k in classifications[start:end]):
            raw_sheet = wb.create_sheet(title)
            raw_sheet.cell(1, 1, "Excluded from numeric R&R; same row/column positions as input.")
            raw_sheet.cell(4, 1, "Repeat slot")
            for slot in range(FOLDER_COUNT * FILES_PER_FOLDER):
                raw_sheet.cell(FIRST_ROW+slot, 1, slot+1)
        # Clear old data even when reusing a previously populated template.
        # Reset all characteristic-specific inputs, including units and EMP overrides.
        # Preserve global constants, formatting, formulas and the target Cpk.
        clear_rows = (*range(1, FIRST_ROW+FOLDER_COUNT*FILES_PER_FOLDER),
                      *(EMP_INPUT_ROWS if emp else ()))
        for c in range(FIRST_COL, FIRST_COL+end):
            for r in clear_rows:
                ws.cell(r,c).value = None
        for c, i in enumerate(range(start,end), FIRST_COL):
            if classifications[i] == "skipped":
                continue  # Already blanked; preserve the original column index.
            spec = specs[i]
            for r, v in enumerate((records[i].name, spec.lsl, spec.usl, units[i]), 1):
                set_cell(ws, r, c, v)
            if classifications[i] in ("process", "categorical"):
                set_cell(raw_sheet, 2, c, records[i].name)
                set_cell(raw_sheet, 3, c, classifications[i])
                for r, v in enumerate(values[i], FIRST_ROW):
                    set_cell(raw_sheet, r, c, v)
            else:
                for r, v in enumerate(values[i], FIRST_ROW):
                    set_cell(ws, r, c, v)

        # Number recap rows by global characteristic position.
        recap = wb[RECAP_SHEET]
        populate_report_header(recap, header)
        reviewed = {i for i in range(start, end)
                    if specs[i].reason.startswith("Metadata mismatch:")
                    or classifications[i] in ("categorical", "skipped")}
        for i in reviewed:
            col = FIRST_COL + i
            for row in ws.iter_rows(min_row=FIRST_ROW + FOLDER_COUNT*FILES_PER_FOLDER,
                                    max_row=ws.max_row, min_col=col, max_col=col):
                for cell in row:
                    if cell.data_type == "f":
                        cell.value = None
            for name, stride in (("CAPA VALEO", 40), ("CAPA QS9000", 20)):
                legacy = wb[name]
                for row in legacy.iter_rows(min_row=i*stride+1, max_row=(i+1)*stride):
                    for cell in row:
                        if cell.data_type == "f":
                            cell.value = None
            for col in range(1, 13):
                recap.cell(8+i, col).value = None
            if classifications[i] != "skipped":
                set_cell(recap, 8+i, 1, records[i].name)
                set_cell(recap, 8+i, 12, "CSAK NYERS ADAT" if graph["A3"].value == "Jellemző"
                         else "RAW DATA ONLY")
            # Keep the fixed helper position but do not offer it as a chart item.
            graph.cell(5+i, 18).value = None
        guard_legacy_results(wb, end, excluded=reviewed)
        for offset in range(end):
            recap.cell(8 + offset, 13).value = (
                start + offset + 1 if start + offset < end and classifications[start+offset] != "skipped" else None)

        # Select the first complete numeric characteristic, or the first imported one.
        candidates = [i for i in range(start, end)
                      if classifications[i] not in ("process", "categorical", "skipped")
                      and all(isinstance(v, (int, float)) for v in values[i][:CORE_SLOTS])]
        selected = candidates[0] if candidates else next(
            (i for i in range(start, end) if i not in reviewed and classifications[i] != "skipped"), None)
        if selected is None:
            graph.cell(3, 2).value = None
        else:
            set_cell(graph, 3, 2, f"{selected-start+1:02d} | {records[selected].name}")
        # Generated report names occupy contiguous positions. Exclude unused trailing slots.
        for validation in graph.data_validations.dataValidation:
            if str(validation.sqref) == "B3" and validation.type == "list":
                validation.formula1 = f"$R$5:$R${4 + end - start}"

        preview = any(classifications[i] in ("process", "categorical") or
                      not all(isinstance(v, (int, float)) for v in values[i])
                      for i in range(start, end))
        configure_graph_print(graph, emp, configurable, preview)
        clear_chart_caches(graph)
        if wb.calculation is None:
            wb.calculation = CalcProperties()
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcOnSave = True
        output = root / report_filename(header.product_name)
        # Stage individual files in the output directory, not in a private
        # temporary subdirectory (which can be inaccessible on SMB shares).
        fd, temp_name = tempfile.mkstemp(prefix="rr_stage_", suffix=".xlsx", dir=root)
        staged = Path(temp_name)
        staged_files.append((staged, output))
        os.close(fd)
        wb.save(staged)
        outputs.append(output)
        log(f"Prepared: {output.name} ({end-start} characteristics)")
    finally:
        wb.close()
    for staged, output in staged_files:
        try:
            os.replace(staged, output)
        except PermissionError as exc:
            raise PermissionError(
                f"Cannot replace {output}. Close the report in Excel and check write permissions. "
                "The existing report was not replaced.") from exc
        print(f"Created: {output.name}")
    return outputs

def limit_review_specs(specs, strict=False):
    """Match the Cpk default without discarding reviewed limits or observations."""
    zero_width = {i for i, spec in enumerate(specs)
                  if spec.lsl is not None and spec.usl is not None and spec.lsl == spec.usl}
    audit_specs = [replace(spec, review=True, reason=spec.reason +
                    ("; strict mode: workbook blocked" if strict else
                     "; engineering tolerance-based indices suppressed unless a positive independent EMP override is entered"))
                   if i in zero_width else spec for i, spec in enumerate(specs)]
    return zero_width, audit_specs


def enforce_limit_review(specs, zero_width, audit_specs, strict, accept_inferred):
    if strict:
        check_review(audit_specs, False)
    else:
        check_review([s for i, s in enumerate(specs) if i not in zero_width], accept_inferred)
    if zero_width:
        print(f"WARNING: {len(zero_width)} zero-width specifications; measurements and limits "
              "retained, engineering tolerance-based indices suppressed. Review rr_limit_audit.csv.")


def main(argv=None):
    global DEBUG
    if DEPENDENCY_ERROR is not None:
        raise RuntimeError("R&R dependencies could not be imported") from DEPENDENCY_ERROR
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--template", type=Path, help="BASE XLSX path or supported filename; omit for menu")
    parser.add_argument("--template-dir", type=Path, default=SHARED_TEMPLATE_DIR, help="Directory containing BASE templates")
    parser.add_argument("--tolerance-config", type=Path, help="Shared tolerance JSON; searches input root, then script/EXE directory")
    parser.add_argument("--allow-incomplete", action="store_true",
                        help="Allow missing samples in fixed part slots; missing core readings are preview only")
    review_options = parser.add_mutually_exclusive_group()
    review_options.add_argument("--accept-inferred", action="store_true",
                        help="Legacy compatibility; zero-width rows are retained without tolerance-based indices")
    review_options.add_argument("--strict-limits", action="store_true",
                        help="Stop workbook generation when any specification requires review")
    parser.add_argument("--ignore-gravir-identifier", action="store_true",
                        help="Allow changing [GRAVIR] alphanumeric identifiers with raw 0/0 limits; audit and exclude from numeric R&R")
    parser.add_argument("--characteristic-mismatch", choices=("ask", "include", "skip"),
                        default="ask", help="Review aligned nominal/limit differences and invalid specifications: ask (default; include raw, skip or stop), include raw text only, or skip the characteristic")
    parser.add_argument("--no-pause", action="store_true")
    parser.add_argument("--quiet", action="store_true", help="Suppress debug messages")
    parser.add_argument("--check", action="store_true", help="Validate inputs and write audits without generating workbooks")
    args = parser.parse_args(argv)
    DEBUG = not args.quiet
    root = args.root.resolve()
    if not root.is_dir():
        raise FileNotFoundError(root)
    print("="*70 + "\nRR GENERATOR - ALL IN ONE\n" + "="*70)
    template = None
    if not args.check:
        try:
            template = select_template(args.template, args.template_dir)
        except (ValueError, OSError) as exc:
            parser.error(str(exc))
        if template is None:
            return []
    header = None if args.check else prompt_report_header()
    config = args.tolerance_config
    if config is None and not (root/"tolerance_config.json").exists():
        adjacent = ROOT/"tolerance_config.json"
        if adjacent.is_file():
            config = adjacent
    policy = resolve_policy(root, config)
    log(f"ROOT             = {root}")
    log(f"FROZEN           = {getattr(sys, 'frozen', False)}")
    log(f"TEMPLATE         = {template}")
    log(f"EXPECTED SLOTS   = {FOLDER_COUNT} x {FILES_PER_FOLDER}")
    print("Study mapping: folders 1-3=A, 4-6=B, 7-9=C; folder 10=extra readings.")
    print("Use 01.dcl..10.dcl for fixed part positions; complete legacy folders use sorted order.")
    log(f"MODE             = {'CHECK' if args.check else 'GENERATE'}")
    if existing_reports(root):
        print("NOTICE: existing R&R reports may be from an earlier run; check completion and timestamps.")
    print(f"Searching numbered folders in: {root}")
    slots = discover(root, args.allow_incomplete)
    gravir_audit = []
    try:
        records, raw, values, specs, classifications = collect(
            slots, policy, ignore_gravir_identifier=args.ignore_gravir_identifier,
            gravir_audit=gravir_audit, mismatch_mode=args.characteristic_mismatch,
            mismatch_audit_path=root / "rr_mismatch_audit.csv")
    except ReviewCancelled as exc:
        print(f"[CANCELLED] {exc}. No new workbook generated; existing reports unchanged.")
        print("Review decisions recorded in rr_mismatch_audit.csv.")
        return []
    finally:
        if args.ignore_gravir_identifier:
            write_table(root / "rr_gravir_audit.csv", [
                ["file", "characteristic_index", "characteristic", "reference_file",
                 "reference_nominal", "actual_nominal", "actual_measurement",
                 "raw_lsl", "raw_usl"],
                *gravir_audit
            ], ",")
            print(f"GRAVIR differences allowed during validation: {len(gravir_audit)} "
                  "(rr_gravir_audit.csv)")
    check_count(len(records))
    units = resolved_units(records, raw, ignore_gravir_identifier=args.ignore_gravir_identifier,
                           classifications=classifications)
    zero_width, audit_specs = limit_review_specs(specs, args.strict_limits)
    write_audit(root, slots, records, audit_specs)
    audit_rows = write_characteristic_audit(
        root, records, values, specs, classifications, slots,
        header.product_name if header else None)
    for kind in ("process", "categorical", "coordinate", "skipped"):
        print(f"{kind.capitalize()} characteristics: {classifications.count(kind)}")
    print("Characteristic eligibility audit: rr_characteristic_audit.csv")
    if any(k in ("process", "categorical") for k in classifications):
        print("NOTICE: on workbook generation, nonmeasurement observations are retained "
              "in merged.txt and RR NONMEASUREMENT; calculation input observations are blank.")
    if any(row[3] != "NUMERIC_CANDIDATE" for row in audit_rows):
        print("WARNING: review rr_characteristic_audit.csv; not every column is eligible "
              "for tolerance-based numerical R&R. Template formulas may not handle blank inputs.")

    count = sum(x is not None for x in slots)
    review = [(i,r,s) for i,(r,s) in enumerate(zip(records,audit_specs),1) if s.review]
    print(f"DCL files: {count} | Characteristics: {len(records)} | "
          f"Measurement positions imported: {count*len(records)}")
    core_count = sum(path is not None for path in slots[:CORE_SLOTS])
    supplementary_count = count - core_count
    print(f"Core files: {core_count}/{CORE_SLOTS} | Supplementary files: {supplementary_count}/{FILES_PER_FOLDER}")
    print(f"Limit modes requiring review: {len(review)} (rr_limit_audit.csv)")
    for i,r,s in review:
        print(f"REVIEW #{i} {r.name}: {s.mode} -> {s.lsl}, {s.usl} ({s.reason})")
    for mode in ('absolute', 'percent', 'none'):
        print(f'{mode} limits: {sum(s.mode == mode for s in specs)}')
    enforce_limit_review(specs, zero_width, audit_specs, args.strict_limits, args.accept_inferred)
    if args.check:
        print("Check complete: no workbooks generated and no DCL files changed.")
        return []
    if not template.is_file():
        raise FileNotFoundError(f"Template not found: {template}")
    planned = [root / report_filename(header.product_name)]
    if template in [path.resolve() for path in planned]:
        raise ValueError("The template is also an output filename. Copy it to "
                         "base_rr.xlsx or select a separate template path.")
    if core_count != CORE_SLOTS:
        print("WARNING: incomplete 90-reading core study; generated workbook is an import preview only.")
    if supplementary_count != FILES_PER_FOLDER:
        print("WARNING: incomplete supplementary round; results requiring all 100 readings must be reviewed.")
    non_numeric = sum(x is not None and not isinstance(x,(int,float))
                      for row in values for x in row)
    if non_numeric:
        print(f"WARNING: {non_numeric} text observations preserved; "
              "not valid for numerical Gage R&R.")
    write_intermediates(root, records, raw, specs)
    staged_files = []
    try:
        outputs = generate_workbooks(root, template, records, values, specs,
                                     classifications, staged_files, header, units=units)
    finally:
        for staged, _ in staged_files:
            try:
                staged.unlink(missing_ok=True)
            except OSError as exc:
                # Cleanup must not hide the original workbook error.
                print(f"WARNING: could not remove temporary file {staged}: {exc}",
                      file=sys.stderr)
    stale = existing_reports(root) - set(outputs)
    if stale:
        print("WARNING: older R&R workbooks remain in the directory: "
              + ", ".join(x.name for x in sorted(stale)))
    print(f"Done. {len(outputs)} workbook(s).")
    return outputs

if __name__ == "__main__":
    exit_code = 0
    try:
        main()
    except Exception as exc:
        print("\n" + "="*70 + "\nFATAL ERROR\n" + "="*70, flush=True)
        print(f"Type    : {type(exc).__name__}", flush=True)
        print(f"Message : {exc}", flush=True)
        traceback.print_exc()
        exit_code = 1
    finally:
        if "--no-pause" not in sys.argv and (getattr(sys, "frozen", False)
                or (sys.stdin is not None and sys.stdin.isatty())):
            try:
                input("\nPress ENTER to exit...")
            except (EOFError, OSError, KeyboardInterrupt):
                pass
    sys.exit(exit_code)

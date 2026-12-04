"""All-in-one DCL -> Gage R&R builder (Python 3.9+, openpyxl).

Run from any working directory. Input folders 1..10 (or 01..10) are next to the script
(or executable), unless --root is supplied. Run --help for options.
"""
from pathlib import Path
from dataclasses import dataclass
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
    from tolerance_policy import (Spec, calculate_spec, scalar, MISSING, resolve_policy,
                                  write_limit_audit, check_review)
except ImportError as exc:
    DEPENDENCY_ERROR = exc

ROOT = (Path(sys.executable) if getattr(sys, "frozen", False)
        else Path(__file__)).resolve().parent
TEMPLATE_FILE = Path(r"\\nas1\minbizt4\!Felhasználók\Fazekas\base_rr.xlsx")
SHEET_NAME = "FICHIER DE MESU"
RECAP_SHEET = "RECAPITULAT"
GROUP_SIZE = 50                       # characteristics per workbook
FOLDER_COUNT = 10
FILES_PER_FOLDER = 10                 # sample template uses 100 fixed slots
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

def classify_spec(rec, index, policy):
    """Match the checked Cpk classification without changing shared policy."""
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


def report_filename(product_name, first, last):
    # The characteristic range remains in the filename because each workbook
    # holds at most 50 characteristics. Limit Windows filename component length.
    if product_name is None:
        # --check has no report header; this is a pattern, not an actual file.
        return f"RR_<product>_{first}_{last}.xlsx"
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", product_name)
    suffix = f"_{first}_{last}.xlsx"
    available = 255 - len("RR_" + suffix)
    safe = (safe.encode("utf-16-le")[:available * 2]
            .decode("utf-16-le", errors="ignore").rstrip(" .")) or "Product"
    return f"RR_{safe}{suffix}"


def existing_reports(root):
    # Recognize both the previous and the new naming convention.
    return {p for p in root.iterdir() if p.is_file() and
            re.fullmatch(r"(?:generated__rr_\d+_\d+|RR_.+_\d+_\d+)\.xlsx",
                         p.name, re.IGNORECASE)}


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
                "template. Use --allow-incomplete only for import previews."
            )
        slots.extend(files + [None]*(FILES_PER_FOLDER-len(files)))
    if not any(slots):
        raise ValueError("No DCL files found in numbered folders 1..10")
    return slots

def collect(slots, policy=None):
    reference = None
    reference_path = None
    parsed = []
    units = []
    for path in slots:
        if path is None:
            parsed.append(None)
            continue
        data = read_dcl(path)
        if reference is None:
            reference, reference_path = data, path
            print(f"Reference DCL: {path}")
            units = [set() for _ in reference]
        if len(data) != len(reference):
            raise ValueError(f"{path}: {len(data)} tests, expected {len(reference)} "
                             f"from {reference_path}; no padding or shifting of tests")
        for idx, (rec, ref) in enumerate(zip(data, reference), 1):
            if rec.signature != ref.signature:
                raise ValueError(f"{path}: characteristic #{idx} mismatch\n"
                                 f"Expected {ref.signature!r}\nFound {rec.signature!r}")
            _, unit = scalar(rec.measurement)
            _, nom_unit = scalar(rec.nominal)
            if unit:
                units[idx-1].add(unit)
            if nom_unit:
                units[idx-1].add(nom_unit)
            if len(units[idx-1]) > 1:
                raise ValueError(f"{path}: #{idx} {rec.name}: conflicting units "
                                 f"{sorted(units[idx-1])}; normalize at source")
        parsed.append(data)
        log(f"{path.parent.name}/{path.name}: {len(data)} records validated")
    raw = [[data[i].measurement if data is not None else ""
            for data in parsed] for i in range(len(reference))]
    values = [[measurement(x) for x in row] for row in raw]
    specs = []
    classifications = []
    for i, rec in enumerate(reference, 1):
        try:
            spec, classification = classify_spec(rec, i, policy)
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
    for i, (rec, vals, spec, kind) in enumerate(zip(records, values, specs, classifications)):
        numeric = sum(isinstance(vals[j], (int, float)) for j in present)
        missing = sum(vals[j] is None for j in present)
        text = len(present) - numeric - missing
        if kind in ("process", "categorical"):
            status = "EXCLUDED_NONMEASUREMENT"
        elif len(present) != FOLDER_COUNT * FILES_PER_FOLDER or missing or text:
            status = "INCOMPLETE_OR_NONNUMERIC"
        elif spec.review:
            status = "REVIEW_LIMITS"
        elif spec.lsl is None or spec.usl is None:
            status = "NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE"
        else:
            status = "NUMERIC_CANDIDATE"
        start = i // GROUP_SIZE * GROUP_SIZE
        rows.append([i+1, rec.name, kind, status, numeric, missing, text,
                     len(slots)-len(present), spec.lsl, spec.usl,
                     report_filename(product_name, start+1, min(start+GROUP_SIZE,len(records))),
                     FIRST_COL+i%GROUP_SIZE])
    write_table(root/"rr_characteristic_audit.csv", [
        ["index", "characteristic", "classification", "import_status",
         "numeric_observations", "missing_observations", "text_observations",
         "empty_file_slots", "lsl", "usl", "workbook", "excel_column_number"],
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

def generate_workbooks(root, template, records, values, specs, classifications, staging, header):
    outputs = []
    for start in range(0, len(records), GROUP_SIZE):
        end = min(start + GROUP_SIZE, len(records))
        wb = load_workbook(template)
        try:
            if SHEET_NAME not in wb.sheetnames:
                raise ValueError(f"Template has no sheet {SHEET_NAME!r}")
            ws = wb[SHEET_NAME]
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
            # Preserve styles, labels, row 4 units, and the other sheets/formulas.
            for c in range(FIRST_COL, FIRST_COL+GROUP_SIZE):
                for r in (1, 2, 3, *range(FIRST_ROW, FIRST_ROW+FOLDER_COUNT*FILES_PER_FOLDER)):
                    ws.cell(r,c).value = None
            for c, i in enumerate(range(start,end), FIRST_COL):
                spec = specs[i]
                for r, v in enumerate((records[i].name, spec.lsl, spec.usl), 1):
                    set_cell(ws, r, c, v)
                if classifications[i] in ("process", "categorical"):
                    set_cell(raw_sheet, 2, c, records[i].name)
                    set_cell(raw_sheet, 3, c, classifications[i])
                    for r, v in enumerate(values[i], FIRST_ROW):
                        set_cell(raw_sheet, r, c, v)
                else:
                    for r, v in enumerate(values[i], FIRST_ROW):
                        set_cell(ws, r, c, v)
                        
            # Number recap rows to match the generated workbook filename.
            recap = wb[RECAP_SHEET]
            populate_report_header(recap, header)
            for offset in range(GROUP_SIZE):
                recap.cell(8 + offset, 13).value = (
                    start + offset + 1 if start + offset < end else None)
                
            if wb.calculation is not None:
                wb.calculation.fullCalcOnLoad = True
                wb.calculation.forceFullCalc = True
            output = root / report_filename(header.product_name, start+1, end)
            wb.save(staging / output.name)
            outputs.append(output)
            log(f"Prepared: {output.name} ({end-start} characteristics)")
        finally:
            wb.close()
    for output in outputs:
        os.replace(staging / output.name, output)
        print(f"Created: {output.name}")
    return outputs

def main(argv=None):
    global DEBUG
    if DEPENDENCY_ERROR is not None:
        raise RuntimeError("R&R dependencies could not be imported") from DEPENDENCY_ERROR
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--template", type=Path, default=TEMPLATE_FILE)
    parser.add_argument("--tolerance-config", type=Path, help="Shared tolerance JSON; searches input root, then script/EXE directory")
    parser.add_argument("--allow-incomplete", action="store_true",
                        help="Allow missing samples, leaving their fixed slots blank; preview only")
    parser.add_argument("--accept-inferred", action="store_true",
                        help="Retain intentional zero-width specifications after reviewing audit")
    parser.add_argument("--no-pause", action="store_true")
    parser.add_argument("--quiet", action="store_true", help="Suppress debug messages")
    parser.add_argument("--check", action="store_true", help="Validate inputs and write audits without generating workbooks")
    args = parser.parse_args(argv)
    DEBUG = not args.quiet
    root = args.root.resolve()
    template = args.template.resolve()
    if not root.is_dir():
        raise FileNotFoundError(root)
    print("="*70 + "\nRR GENERATOR - ALL IN ONE\n" + "="*70)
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
    log(f"MODE             = {'CHECK' if args.check else 'GENERATE'}")
    if existing_reports(root):
        print("NOTICE: existing R&R reports may be from an earlier run; check completion and timestamps.")
    print(f"Searching numbered folders in: {root}")
    slots = discover(root, args.allow_incomplete)
    records, raw, values, specs, classifications = collect(slots, policy)
    write_audit(root, slots, records, specs)
    audit_rows = write_characteristic_audit(
        root, records, values, specs, classifications, slots,
        header.product_name if header else None)
    for kind in ("process", "categorical", "coordinate"):
        print(f"{kind.capitalize()} characteristics: {classifications.count(kind)}")
    print("Characteristic eligibility audit: rr_characteristic_audit.csv")
    if any(k in ("process", "categorical") for k in classifications):
        print("NOTICE: on workbook generation, nonmeasurement observations are retained "
              "in merged.txt and RR NONMEASUREMENT; calculation input observations are blank.")
    if any(row[3] != "NUMERIC_CANDIDATE" for row in audit_rows):
        print("WARNING: review rr_characteristic_audit.csv; not every column is eligible "
              "for tolerance-based numerical R&R. Template formulas may not handle blank inputs.")

    count = sum(x is not None for x in slots)
    review = [(i,r,s) for i,(r,s) in enumerate(zip(records,specs),1) if s.review]
    print(f"DCL files: {count} | Characteristics: {len(records)} | "
          f"Measurement positions imported: {count*len(records)}")
    print(f"Limit modes requiring review: {len(review)} (rr_limit_audit.csv)")
    for i,r,s in review:
        print(f"REVIEW #{i} {r.name}: {s.mode} -> {s.lsl}, {s.usl} ({s.reason})")
    for mode in ('absolute', 'percent', 'none'):
        print(f'{mode} limits: {sum(s.mode == mode for s in specs)}')
    check_review(specs, args.accept_inferred)
    if args.check:
        print("Check complete: no workbooks generated and no DCL files changed.")
        return []
    if not template.is_file():
        raise FileNotFoundError(f"Template not found: {template}")
    planned = [root / report_filename(header.product_name, start+1,
                                      min(start+GROUP_SIZE,len(records)))
               for start in range(0,len(records),GROUP_SIZE)]
    if template in [path.resolve() for path in planned]:
        raise ValueError("The template is also an output filename. Copy it to "
                         "base_rr.xlsx or select a separate template path.")
    if count != len(slots):
        print("WARNING: incomplete study; generated workbooks are import previews only.")
    non_numeric = sum(x is not None and not isinstance(x,(int,float))
                      for row in values for x in row)
    if non_numeric:
        print(f"WARNING: {non_numeric} text observations preserved; "
              "not valid for numerical Gage R&R.")
    write_intermediates(root, records, raw, specs)
    with tempfile.TemporaryDirectory(prefix=".rr_stage_", dir=root) as tmp:
        outputs = generate_workbooks(root, template, records, values, specs,
                                     classifications, Path(tmp), header)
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

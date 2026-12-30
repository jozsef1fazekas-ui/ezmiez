"""Recursively split known optical X_Y DCL records into two scalar records.

Python 3.9+; standard library only. Default: apply in place, no backups.
--check validates and writes audits only. --backup retains original changed
files as .dcl.bak. Unknown composite measurements are reported, never split.
"""
from pathlib import Path
from dataclasses import dataclass, field
import argparse
import csv
from collections import Counter, defaultdict
from decimal import Decimal
import math
import os
import re
import shutil
import sys
import tempfile
import traceback

ROOT = (Path(sys.executable) if getattr(sys, "frozen", False)
        else Path(__file__)).resolve().parent
DEBUG = True
BOM = b"\xef\xbb\xbf"
COORDINATE = re.compile(r"(?:^|_)(?:CIEX|CHROMACITY|CHROMATICITY)$", re.I)
SPLIT_NAME = re.compile(r"(?:^|_)(?:CIEX|CHROMACITY|CHROMATICITY)_([XY])$", re.I)
NUMBER = r"[-+]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][-+]?[0-9]+)?"
PAIR = re.compile(rf"({NUMBER})\s*_\s*({NUMBER})")
SCALAR = re.compile(NUMBER)

AUDIT_HEADER = ("file", "line", "characteristic", "measured", "x", "y",
                "action", "reason", "raw_nominal", "raw_lcl", "raw_ucl")
SUMMARY_HEADER = ("file", "records_before", "combined_pairs",
                  "already_split_axes", "unknown_numeric_pairs",
                  "warnings", "errors", "records_proposed", "action", "normalized_axes")


def log(message):
    if DEBUG:
        print(f"[DEBUG] {message}")


def missing_spec(text, nominal=False):
    # Retain the established DCL convention: -1 is an optical placeholder.
    text = text.strip().lower()
    return (text in ("", "-") or (nominal and text == "nom_nom")
            or (SCALAR.fullmatch(text) is not None and Decimal(text) == -1))


def finite_number(text):
    return SCALAR.fullmatch(text) is not None and math.isfinite(float(text))


def range_warning(x, y):
    # Diagnostic only. Do not repair, clamp, round or reject physical outliers.
    # Decimal avoids binary-float rounding at the x+y=1 boundary.
    x, y = Decimal(x), Decimal(y)
    if not (0 <= x <= 1 and 0 <= y <= 1 and x+y <= 1):
        return "Outside normalized CIE xy domain (x>=0, y>=0, x+y<=1)"
    return ""


@dataclass
class Inspection:
    original: bytes
    proposed: bytes = b""
    records: int = 0
    pairs: int = 0
    axes: int = 0
    normalized: int = 0
    unknown: int = 0
    warnings: int = 0
    errors: int = 0
    audit: list = field(default_factory=list)

    def note(self, line, name, measured, action, reason, x="", y="", specs=("", "", "")):
        self.audit.append((line, name, measured, x, y, action, reason, *specs))
        self.warnings += action == "WARNING"
        self.errors += action == "ERROR"


def inspect_file(path, *, split_names=None):
    """CLI default processes all axes. A set selects exact names and preserves existing axes."""
    raw = path.read_bytes()
    result = Inspection(raw)
    bom = BOM if raw.startswith(BOM) else b""
    text = raw[len(bom):].decode("utf-8", errors="strict")
    # Split on real DCL line endings only, preserving mixed endings and BOM.
    lines = re.findall(r"[^\r\n]*(?:\r\n|\r|\n|$)", text)
    if lines and lines[-1] == "":
        lines.pop()
    if not lines or not lines[0].strip():
        raise ValueError("Missing DCL header")
    default_eol = next((m.group() for line in lines
                        if (m := re.search(r"\r\n$|\n$|\r$", line))), "\r\n")
    out = list(lines)
    parsed = []
    for line_no, line in enumerate(lines[1:], 2):
        body = line.rstrip("\r\n")
        if not body.strip():
            continue
        result.records += 1
        # The XLSX splitter writes plain six-field DCLs. Quoted CSV can be
        # interpreted by the builders, but not safely rewritten by this tool.
        fields = body.split(",")
        if (len(fields) != 6 or not fields[1].strip()
                or '"' in body or "\x00" in body):
            result.note(line_no, "", body, "ERROR",
                        "Expected six unquoted DCL fields and nonempty name, no NUL")
            continue
        status = fields[0]  # retain its original text/whitespace
        name, measured, nominal, lower, upper = (x.strip() for x in fields[1:])
        parsed.append((line_no, status, name, measured, nominal, lower, upper))
    if result.records == 0:
        result.note(1, "", "", "ERROR", "No measurement records")
    names = {row[2].casefold() for row in parsed}
    # Validate X/Y adjacency without rejecting legitimate repeated test names.
    for i, (line_no, status, name, measured, nominal, lower, upper) in enumerate(parsed):
        specs = (nominal, lower, upper)
        axis = SPLIT_NAME.search(name)
        if axis:
            result.axes += 1
            if not finite_number(measured):
                result.note(line_no, name, measured, "ERROR",
                            "Already-split coordinate is not a finite scalar", specs=specs)
            base = name[:-2]
            is_x = axis.group(1).upper() == "X"
            partner_i = i+1 if is_x else i-1
            partner = parsed[partner_i] if 0 <= partner_i < len(parsed) else None
            expected = (base + ("_Y" if is_x else "_X")).casefold()
            if partner is None or partner[2].casefold() != expected:
                result.note(line_no, name, measured, "ERROR",
                            "Already-split axis has no adjacent matching partner", specs=specs)
            elif is_x:
                y = partner[3]
                if partner[1].strip() != status.strip():
                    result.note(line_no, name, measured, "WARNING",
                                "Existing X and Y have different status fields", measured, y, specs)
                if finite_number(measured) and finite_number(y):
                    warning = range_warning(measured, y)
                    if warning:
                        result.note(line_no, name, measured, "WARNING",
                                    warning, measured, y, specs)
            if not all(missing_spec(v, nominal=j==0) for j,v in enumerate(specs)):
                result.note(line_no, name, measured, "WARNING",
                            "Existing axis specifications preserved unchanged", specs=specs)
            elif split_names is None and any(v != "-" for v in specs):
                # Same established placeholder convention as for an unsplit
                # pair. Avoid NOM_NOM + -1/-1 becoming a false zero-width spec.
                line=lines[line_no-1]
                eol=line[len(line.rstrip("\r\n")):]
                out[line_no-1]=f"{status}, {name}, {measured}, -, -, -{eol}"
                result.normalized += 1
                result.note(line_no,name,measured,"NORMALIZE",
                            "Existing optical placeholders normalized to '-'",specs=specs)
            continue
        if not COORDINATE.search(name):
            if "_" in measured:
                if PAIR.fullmatch(measured):
                    result.unknown += 1
                    result.note(line_no, name, measured, "WARNING",
                                "Unknown numeric pair; not split", specs=specs)
                else:
                    result.note(line_no, name, measured, "IGNORED",
                                "Underscore in a non-optical measurement", specs=specs)
            continue
        m = PAIR.fullmatch(measured)
        reason = ""
        if m is None or not all(finite_number(v) for v in m.groups()):
            reason = "Expected two finite numeric coordinates separated by one underscore"
        elif not all(missing_spec(v, nominal=j==0) for j,v in enumerate(specs)):
            reason = "Existing nominal or tolerance; refusing to discard specification"
        elif any(f"{name}_{a}".casefold() in names for a in ("X", "Y")):
            reason = "Combined record and preexisting axis name in the same file"
        if reason:
            result.note(line_no, name, measured, "ERROR", reason, specs=specs)
            continue
        x, y = m.groups()
        if split_names is not None and name not in split_names:
            result.note(line_no, name, measured, "KEPT", "Not selected", x, y, specs)
            warning = range_warning(x, y)
            if warning:
                result.note(line_no, name, measured, "WARNING", warning, x, y, specs)
            continue
        result.pairs += 1
        result.note(line_no, name, measured, "SPLIT",
                    "No specifications (optical placeholders normalized to '-')", x, y, specs)
        warning = range_warning(x, y)
        if warning:
            result.note(line_no, name, measured, "WARNING", warning, x, y, specs)
        line = lines[line_no-1]
        eol = line[len(line.rstrip("\r\n")):]
        out[line_no-1] = (f"{status}, {name}_X, {x}, -, -, -{eol or default_eol}"
                          f"{status}, {name}_Y, {y}, -, -, -{eol}")
    result.proposed = bom + "".join(out).encode("utf-8")
    return result


def discover(root):
    if root.is_file() and root.suffix.lower() == ".dcl":
        return root.parent, [root]
    if not root.is_dir():
        raise ValueError("--root must be an existing directory or .dcl file")
    def fail(error):
        raise error
    paths = []
    for folder, dirs, names in os.walk(root, onerror=fail, followlinks=False):
        for name in names:
            path = Path(folder) / name
            if path.suffix.lower() == ".dcl" and not path.is_symlink() and path.is_file():
                paths.append(path)
    return root, sorted(paths, key=lambda p: (str(p).casefold(), str(p)))


def replace_file(path, data):
    fd, tmp = tempfile.mkstemp(prefix=".dcl_split_", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        shutil.copymode(path, tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def write_csv(path, header, rows):
    # Keep audit output atomic as well.
    fd, tmp = tempfile.mkstemp(prefix=".dcl_audit_", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(header)
            writer.writerows(rows)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def main(argv=None):
    global DEBUG
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT,
                        help="Directory (recursive) or a single DCL")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true", help="Audit only; no DCL changes")
    mode.add_argument("--apply", action="store_true", help="Apply (default)")
    parser.add_argument("--backup", action="store_true",
                        help="Retain changed original files as .dcl.bak; never overwrite")
    parser.add_argument("--quiet", action="store_true", help="Suppress [DEBUG] messages")
    parser.add_argument("--no-pause", action="store_true")
    args = parser.parse_args(argv)
    DEBUG = not args.quiet
    root = args.root.resolve()
    print("="*70 + "\nCHROMA SPLITTER - DCL X/Y\n" + "="*70)
    log(f"ROOT          = {root}")
    log(f"FROZEN        = {getattr(sys, 'frozen', False)}")
    log(f"MODE          = {'CHECK' if args.check else 'APPLY'}")
    log(f"BACKUP        = {args.backup}")
    base, paths = discover(root)
    print(f"DCL files found: {len(paths)}")
    if not paths:
        print("No DCL files to process.")
        return 0
    audit, summary, pending = [], [], []
    totals = Counter()
    folders = defaultdict(Counter)
    for path in paths:
        relative = str(path.relative_to(base))
        try:
            result = inspect_file(path)
        except Exception as exc:
            audit.append((relative, "", "", "", "", "", "ERROR", str(exc), "", "", ""))
            summary.append((relative, "", "", "", "", 0, 1, "", "ERROR", 0))
            totals["errors"] += 1
            print(f"ERROR: {relative}: {exc}")
            continue
        backup = path.with_name(path.name+".bak")
        changed=result.proposed!=result.original
        if not args.check and args.backup and changed and os.path.lexists(backup):
            result.note("", "", "", "ERROR", f"Backup already exists: {backup}")
        totals.update(records=result.records, pairs=result.pairs, axes=result.axes,
                      unknown=result.unknown, warnings=result.warnings, errors=result.errors,
                      affected=int(changed), normalized=result.normalized)
        folders[str(path.parent.relative_to(base))].update(
            files=1, records=result.records, pairs=result.pairs, axes=result.axes,
            affected=int(changed), errors=result.errors)
        audit.extend((relative, *row) for row in result.audit)
        action = "ERROR" if result.errors else "TO_SPLIT" if result.pairs else "TO_NORMALIZE" if changed else "UNCHANGED"
        summary.append((relative, result.records, result.pairs, result.axes, result.unknown,
                        result.warnings, result.errors, result.records+result.pairs, action, result.normalized))
        log(f"{relative}: {result.records} records | {result.pairs} pairs | "
            f"{result.axes} existing axes | {result.warnings} warnings | {result.errors} errors")
        for row in result.audit:
            if row[5] in ("ERROR", "WARNING"):
                print(f"{row[5]}: {relative}:{row[0]} {row[1]}: {row[6]}")
        if changed:
            pending.append((path, result))
    write_csv(base/"dcl_audit.csv", AUDIT_HEADER, audit)
    write_csv(base/"dcl_chroma_summary.csv", SUMMARY_HEADER, summary)
    for folder, counts in sorted(folders.items()):
        log(f"Folder {folder}: {counts['files']} DCLs, {counts['pairs']} pairs, "
            f"{counts['axes']} existing axes, {counts['affected']} affected")
    print(f"Records before          : {totals['records']}")
    print(f"Combined pairs to split : {totals['pairs']}")
    print(f"Existing split axes     : {totals['axes']}")
    print(f"Existing axes to normalize: {totals['normalized']}")
    print(f"Proposed records after  : {totals['records']+totals['pairs']}")
    print(f"Files requiring changes : {totals['affected']}")
    print(f"Unknown numeric pairs   : {totals['unknown']}")
    print(f"Warnings / errors       : {totals['warnings']} / {totals['errors']}")
    print(f"Audits: {base/'dcl_audit.csv'} and dcl_chroma_summary.csv")
    if totals["errors"]:
        print("PRECHECK FAILED: no DCL files changed.")
        return 1
    if args.check:
        print("CHECK ONLY: no DCL files changed.")
        return 0
    # Guard against source edits since preflight. Atomicity is per file,
    # not across the entire batch (e.g. power loss or a locked file).
    for path, result in pending:
        if path.read_bytes() != result.original:
            raise RuntimeError(f"Source changed during preflight: {path}")
    completed = 0
    try:
        for path, result in pending:
            if path.read_bytes() != result.original:
                raise RuntimeError(f"Source changed before write: {path}")
            if args.backup:
                with path.with_name(path.name+".bak").open("xb") as stream:
                    stream.write(result.original)
            replace_file(path, result.proposed)
            completed += 1
            log(f"Updated {completed}/{len(pending)}: {path.relative_to(base)}")
    except Exception:
        print(f"WRITE FAILED: {completed}/{len(pending)} DCL replacements completed. "
              "Earlier replacements are not rolled back; inspect files and rerun.")
        raise
    print("="*70)
    print(f"FINISHED: updated {completed} DCLs; {len(paths)-completed} unchanged.")
    print("Backups enabled." if args.backup else "No backups created.")
    print("="*70)
    return 0


def entrypoint():
    code = 0
    try:
        code = main()
    except SystemExit as exc:
        code = exc.code
    except Exception as exc:
        print("\n" + "="*70 + "\nFATAL ERROR\n" + "="*70, flush=True)
        print(f"Type    : {type(exc).__name__}", flush=True)
        print(f"Message : {exc}", flush=True)
        traceback.print_exc()
        code = 1
    finally:
        if "--no-pause" not in sys.argv and (
                getattr(sys, "frozen", False) or
                (sys.stdin is not None and sys.stdin.isatty())):
            try:
                input("\nPress ENTER to exit...")
            except (EOFError, KeyboardInterrupt):
                pass
    return code


if __name__ == "__main__":
    sys.exit(entrypoint())

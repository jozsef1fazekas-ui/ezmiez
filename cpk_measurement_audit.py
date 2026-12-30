#!/usr/bin/env python3
"""Interactive Cpk audit and synthetic testing confined to a separate worksheet.

Install: python -m pip install openpyxl lxml
Original workbook sheets, values, formulas, charts, notes and print settings
are preserved in the output copy. Synthetic values are never written into
production measurement cells. All audit results are on SYNTHETIC TEST AUDIT.
"""
import argparse
import hashlib
import math
import os
import posixpath
import random
import re
import secrets
import statistics as st
import sys
import zipfile
from collections import Counter
from decimal import Decimal
from pathlib import Path

from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

BANNER = "SYNTHETIC TEST AUDIT — SIMULATED VALUES ARE NOT ACTUAL MEASUREMENTS — NOT FOR PRODUCT RELEASE"
AUDIT_TITLE = "SYNTHETIC TEST AUDIT"
HEADERS = ["Characteristic", "Row", "Formula range", "Original Cpk",
           "Target minimum", "Synthetic Cpk", "Status", "Notes"]


def number(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(value) else None
    return None


def resolution(values):
    """Maximum stored decimal precision across one characteristic."""
    return max(0, max(-Decimal(str(x)).normalize().as_tuple().exponent for x in values))


def stored_round(value, digits):
    """Quantize before validation, using Excel's numeric serialization."""
    return float(format(round(value, digits), ".16g"))


def precision_note(cells, digits):
    formats = Counter(cell.number_format for cell in cells)
    return (f"{digits} stored decimal places (maximum); original Excel number "
            "format(s): " + ", ".join(f"{fmt} ({n} cells)" for fmt, n in formats.items()))


def batch_options(parser):
    parser.add_argument("--batch", action="store_true",
                        help="Process all eligible characteristics and reports. Ask once for bounds if omitted.")
    parser.add_argument("--range", "--batch-range", dest="band", nargs=2, metavar=("LOW", "HIGH"),
                        help="Synthetic output interval. Implies --batch. Input acceptance limits stay unchanged.")


def read_band(parser, args, percent=False):
    if len(sys.argv) == 1 and sys.stdin is not None and sys.stdin.isatty():
        try:
            choice = input("Enter = normal audit | B = batch synthetic tests | Q = quit: ").strip().lower()
        except (KeyboardInterrupt, EOFError):
            parser.exit(0)
        if choice in ("q","quit"):
            parser.exit(0)
        if choice not in ("", "b", "batch"):
            parser.error("Choose Enter, B or Q.")
        args.batch = bool(choice)
    if args.list_only or (not args.batch and args.band is None):
        return
    args.batch = True
    bounds = args.band
    if bounds is None:
        try:
            unit = "GRR percentage (e.g. 5 9)" if percent else "Cpk index (e.g. 1.70 2.00)"
            bounds = input(f"SYNTHETIC TEST ONLY | {unit}, minimum and maximum: ").split()
        except (EOFError, KeyboardInterrupt):
            parser.error("Supply --range LOW HIGH for unattended batch mode.")
    try:
        def parse(text):
            text = text.strip().replace(",", ".")
            return float(text.removesuffix("%") if percent else text)
        low, high = map(parse, bounds)
    except ValueError:
        parser.error("Enter two numeric bounds separated by a space.")
    if not (math.isfinite(low) and math.isfinite(high) and 0 < low < high):
        parser.error("Use finite positive bounds with LOW < HIGH.")
    args.band = low, high


def planned_trials(args, jobs, rng, *, study=False):
    """Offer only eligible rows to an optional UI. Use Excel positions as unique keys."""
    selector = getattr(args, "choose_ranges", None)
    # The chosen metric can pass even if a different diagnostic needs review.
    args.conforming_keys = {job[0][1] for job in jobs if job[0][6] in ("PASS", "REVIEW")}
    candidates = [(job[0][1], job[0][0], job[0][3]) for job in jobs]
    ranges = selector(candidates, args.band) if selector and jobs else None
    if selector and ranges is None:
        raise ValueError("No selection received")
    pending, passing = [], []
    for job in jobs:
        row = job[0]
        conforming = row[1] in args.conforming_keys
        band = args.band if ranges is None else ranges.get(row[1])
        if band is None:
            if not conforming:
                row[6] = "SKIPPED"
            row[7] += " | Excluded from test by user"
            continue
        low, high = map(float, band)
        if not (0 < low < high and math.isfinite(high)) or (study and high >= 100):
            raise ValueError("Invalid characteristic target range")
        if conforming:
            passing.append((row[1],row[0],row[3],low,high))
        pending.append((job,(low,high),conforming))
    confirm = getattr(args, "confirm_conforming", None)
    approved = bool(passing and confirm and confirm(passing) is True)
    groups = {}
    for job, band, conforming in pending:
        row = job[0]
        if conforming:
            row[7] += " | Original metric PASS"
            if not approved:
                row[7] += " | Simulation declined"
                continue
            row[7] += " | Simulation explicitly confirmed"
        groups.setdefault(band, []).append(job)
    for band, group in groups.items():
        for job, aim in zip(group, batch_targets(len(group), band, rng)):
            if selector:
                job[0][7] += f" | Test range [{band[0]}, {band[1]}]"
            yield job, band, aim


def batch_targets(count, band, rng):
    """Shuffle evenly distributed random targets across the requested interval."""
    low, high = band
    aims = [low + (high-low)*((i+rng.uniform(.15,.85))/count) for i in range(count)]
    rng.shuffle(aims)
    return aims


def batch_rng(seed, digest):
    # A single run seed remains reproducible without repeating the sequence across inputs.
    return random.Random(f"{seed}:{digest}")


def separate_summary(source, dest, digest, sheets):
    """Build a clean workbook from just the new audit XML, without loading source sheets."""
    from io import BytesIO
    from openpyxl import Workbook
    if hashlib.sha256(source.read_bytes()).hexdigest() != digest:
        raise RuntimeError("Source changed during audit")
    book = Workbook()
    book.remove(book.active)
    parts = {}
    for i, (name, data) in enumerate(sheets, 1):
        book.create_sheet(name)
        parts[f"xl/worksheets/sheet{i}.xml"] = data
    stream = BytesIO()
    book.save(stream)
    with dest.open("xb") as file:
        try:
            with zipfile.ZipFile(stream) as template, zipfile.ZipFile(file, "w") as out:
                for info in template.infolist():
                    out.writestr(info, parts.pop(info.filename) if info.filename in parts
                                 else template.read(info.filename))
            if parts or hashlib.sha256(source.read_bytes()).hexdigest() != digest:
                raise RuntimeError("Could not verify audit export")
        except BaseException:
            file.close()
            dest.unlink(missing_ok=True)
            raise
    return " + ".join(name for name, _ in sheets)


def peer_family(name):
    """Conservative component recognition. Do not mix unknown measurement families."""
    s = str(name).casefold()
    if re.search(r'(?:^|[^a-z])na(?:$|[^a-z])|_na', s):
        return None
    if re.search(r'flux|fényáram|fenyaram|lumen', s):
        return "LED flux"
    if re.search(r'capacit|kapacit|kondenz|(?:^|[^a-z0-9])c[ #_-]*\d', s):
        return "Capacitance"
    if re.search(r'resistan|ellenáll|ellenall|ohm|Ω|(?:^|[^a-z0-9])r[ #_-]*\d', s):
        return "Resistance"
    return None


def peer_warnings(entries):
    """One-sided, leave-one-out heuristic. Never changes pass/fail or sample selection."""
    groups = {}
    for key, name, metric, value, context in entries:
        family = peer_family(name)
        if family and number(value) is not None:
            groups.setdefault((family, metric, context), []).append((key, name, value))
    for (family, metric, context), group in groups.items():
        if len(group) < 5:
            continue
        for key, name, value in group:
            peers = [v for k, _, v in group if k != key]
            if len(peers) < 4:
                continue
            median = st.median(peers)
            mad = st.median(abs(v - median) for v in peers)
            ceiling = median + max(abs(median), 4.4478 * mad, 1e-9)
            if value > ceiling:
                yield dict(key=key, name=name, family=family, metric=metric, value=value,
                           median=median, count=len(peers), ceiling=ceiling)


def peer_note(w):
    return (f"PEER REVIEW: {w['family']} / {w['metric']} {w['value']:.6g}, "
            f"median {w['median']:.6g} (n={w['count']}), alert above {w['ceiling']:.6g}. "
            "Check units, limits, resolution and source readings.")


def cpk_stats(values, lo, hi, chart_target=None):
    """Metrics with a meaningful direction. Negated losses are better when larger."""
    mean, sd = st.mean(values), st.stdev(values)
    if sd <= 0:
        return {}
    result = {"Cpk": capability(values, lo, hi), "-SD": -sd,
              "-range": min(values)-max(values),
              "-moving range": -st.mean(abs(a-b) for a,b in zip(values, values[1:]))}
    if lo is not None:
        result["Cpl"] = (mean-lo)/(3*sd)
    if hi is not None:
        result["Cpu"] = (hi-mean)/(3*sd)
    if lo is not None and hi is not None:
        result["Cp"] = (hi-lo)/(6*sd)
    distance = min(d for d in (mean-lo if lo is not None else None,
                               hi-mean if hi is not None else None) if d is not None)
    result["CQ"] = distance-3*sd
    half = distance/chart_target if chart_target else 3*sd
    if half > 0:
        result["-chart signals"] = -sum(abs(x-mean)>half for x in values)
    return result


def preserves_cpk(before, trial, lo, hi, chart_target=None):
    after = cpk_stats(trial, lo, hi, chart_target)
    return bool(before) and all(k in after and math.isfinite(after[k]) and
        (after[k] >= v or math.isclose(after[k], v, rel_tol=1e-12))
        for k, v in before.items())


def batch_sample(values, lo, hi, digits, band, aim, rng, chart_target=None, *, allow_loss=False):
    """Accept only rounded samples whose independently computed Cpk lies in band."""
    low, high = band
    step = 10.0 ** (-digits)
    if lo is not None and hi is not None and hi-lo < step:
        return None
    best = None
    before = cpk_stats(values, lo, hi, chart_target)
    if not before or (not allow_loss and high < before["Cpk"]):
        return None
    for attempt in range(80):
        if lo is not None and hi is not None:
            center = lo + (hi-lo)*rng.uniform(.40, .60)
            margin = min(center-lo, hi-center)
        else:
            bound = lo if lo is not None else hi
            margin = max(abs(st.mean(values)-bound), st.stdev(values), 10*step)*rng.uniform(.8, 1.2)
            center = bound+margin if lo is not None else bound-margin
        target = aim if attempt < 20 else rng.uniform(low, high)
        z = [rng.gauss(0, 1) if attempt < 10 else rng.uniform(-1, 1) for _ in values]
        mean, sd = st.mean(z), st.stdev(z)
        if not sd:
            continue
        scale = margin / (3*target) / sd
        if not math.isfinite(scale):
            continue
        sample_values = [stored_round(center + (x-mean)*scale, digits) for x in z]
        if not all(map(math.isfinite, sample_values)):
            continue
        if (lo is not None and min(sample_values)<lo) or (hi is not None and max(sample_values)>hi):
            continue
        achieved = capability(sample_values, lo, hi)
        if achieved is None or not low <= achieved <= high:
            continue
        if not allow_loss and not preserves_cpk(before, sample_values, lo, hi, chart_target):
            continue
        if best is None or abs(achieved-aim) < abs(best[0]-aim):
            best = achieved, sample_values
        if abs(achieved-aim) <= (high-low)*.01:
            break
    return best


def args_for(description):
    p = argparse.ArgumentParser(description=description)
    p.add_argument("input", nargs="?", type=Path,
                   help="Original .xlsx report or root folder (default: current working directory)")
    p.add_argument("--list-only", action="store_true", help="List matching original reports without writing workbooks.")
    p.add_argument("--output-dir", type=Path, help="Output directory (preserve subfolders in batch mode)")
    p.add_argument("--seed", type=int, default=None, help="Reproduce a synthetic run; default is a fresh random seed.")
    batch_options(p)
    return p


def eligible_file(path):
    name = path.name.casefold()
    return (path.suffix.casefold() == ".xlsx" and not name.startswith("~$")
            and not any(x in name for x in ("synthetic_test_only", "synthetic test only", "synthetic-test-only"))
            and not path.is_symlink())


def matches_report(path):
    name = path.stem.casefold()
    return "cpk" in name and not name.startswith(("base_", "cpk_stage_"))


def discover_reports(root):
    if root.is_file():
        if root.suffix.lower() != ".xlsx" or root.name.startswith("~$") or root.is_symlink():
            raise ValueError("Expected an .xlsx report.")
        return [root]
    if not root.is_dir():
        raise ValueError(f"Not a file or directory: {root}")
    found = []
    def scan_error(exc):
        print(f"WARNING: Could not scan {exc.filename}: {exc.strerror}", file=sys.stderr)
    for folder, dirs, names in os.walk(root, followlinks=False, onerror=scan_error):
        dirs.sort(key=str.casefold)
        for name in sorted(names, key=str.casefold):
            path = Path(folder) / name
            if eligible_file(path) and matches_report(path):
                found.append(path)
    return sorted(found, key=lambda p: (str(p.relative_to(root)).casefold(), str(p)))


def output_path(source, args, root):
    folder = source.parent
    if args.output_dir is not None:
        folder = args.output_dir.expanduser().resolve()
        if root.is_dir():
            folder = folder / source.parent.relative_to(root)
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / (source.stem + "_SYNTHETIC_TEST_ONLY.xlsx")
    while dest.exists():
        dest = folder / (source.stem + "_SYNTHETIC_TEST_ONLY_" + secrets.token_hex(5) + ".xlsx")
    return dest


def run_batch(args):
    try:
        root = (args.input or Path.cwd()).expanduser().resolve(strict=True)
        sources = discover_reports(root)
    except (OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    print(f"Scan root: {root}")
    print(f"Found {len(sources)} matching Cpk .xlsx report(s).")
    for i, source in enumerate(sources, 1):
        label = source.relative_to(root) if root.is_dir() else source.name
        print(f"  [{i}/{len(sources)}] {label}")
    if args.list_only or not sources:
        return 0
    print("Audit and simulated data are stored on the extra sheet only. Original reports will not be modified.")
    if args.batch and args.seed is None:
        args.seed = secrets.randbits(64)
    counts = Counter()
    failures = []
    for i, source in enumerate(sources, 1):
        print(f"\n=== Report {i}/{len(sources)}: {source} ===")
        try:
            if root.is_dir() and not args.batch:
                while True:
                    choice = input("Process this report? [Enter/skip/quit]: ").strip().casefold()
                    if choice in ("", "y", "yes", "skip", "quit", "q"):
                        break
                    print("Press Enter, or type skip or quit.")
                if choice in ("quit", "q"):
                    counts["not processed"] += len(sources) - i + 1
                    break
                if choice == "skip":
                    counts["skipped"] += 1
                    continue
            dest = output_path(source, args, root)
            process_report(args, source, dest)
            counts["completed"] += 1
        except (KeyboardInterrupt, EOFError):
            print("\nBatch stopped by user. Previously saved copies are unchanged.")
            counts["not processed"] += len(sources) - i + 1
            break
        except (Exception, SystemExit) as exc:
            counts["failed"] += 1
            failures.append((source, str(exc)))
            print(f"ERROR: {source}: {exc}", file=sys.stderr)
            print("Continuing to the next report.")
    print("\nBatch summary:", dict(counts))
    for source, reason in failures:
        print(f"  Failed: {source} — {reason}")
    return 1 if failures else 0


def ask_target(label, default, low, high, warning):
    while True:
        raw = input(f"{label} [{default:g}] or skip: ").strip().lower()
        if raw == "skip":
            return None
        try:
            target = default if not raw else float(raw.rstrip("%").replace(",", "."))
        except ValueError:
            print("Enter a numeric target or skip.")
            continue
        if not math.isfinite(target) or not low < target < high:
            print(f"Enter a value between {low:g} and {high:g} (exclusive).")
            continue
        text = warning(target)
        if text:
            print("WARNING:", text)
            if input("Use this target for simulation anyway? [y/N]: ").strip().lower() not in ("y", "yes"):
                continue
        return target


# Direct OOXML append: keep every existing worksheet, chart, note, style and
# relationship part byte-for-byte identical. Only workbook registration and
# the new audit worksheet are written. No VML, comments or cache changes.
_X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_P = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def q(ns, name):
    return f"{{{ns}}}{name}"


def xml_bytes(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def child(parent, ns, name, attrs=None, **kw):
    return ET.SubElement(parent, q(ns, name), attrib=attrs or {}, **kw)


def rel_path(part):
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def add_rel(rels, typ, source, target):
    ids = {r.get("Id") for r in rels}
    i = 1
    while f"rId{i}" in ids:
        i += 1
    rid = f"rId{i}"
    child(rels, _P, "Relationship", {"Id": rid, "Type": _R + "/" + typ,
          "Target": posixpath.relpath(target, posixpath.dirname(source))})
    return rid


def add_override(ct, part, content):
    if not any(n.get("PartName") == "/" + part for n in ct):
        child(ct, _CT, "Override", {"PartName": "/" + part, "ContentType": content})


def audit_xml(records, headers, seed, lineage, source_digest, description=None):
    sheet = ET.Element(q(_X, "worksheet"), nsmap={None: _X})
    rows = [[BANNER],
            ["Original report sheets are unchanged. Only this worksheet contains audit and simulated values.",
             f"Random seed: {seed} | Source SHA-256: {source_digest}"],
            [description or "Original Cpk is calculated from stored readings. Simulated Cpk is a test result, not a product approval."],
            headers, *records]
    summary_end = len(rows)
    rows += [[], ["CELL-LEVEL TRACEABILITY — SYNTHETIC TEST ONLY"],
             ["Worksheet", "Cell", "Original value", "Synthetic value", "Note"], *lineage]
    if len(rows) > 1048576:
        raise ValueError("Audit exceeds Excel's worksheet row limit.")
    last_col = get_column_letter(len(headers))
    child(sheet, _X, "dimension", {"ref": f"A1:{last_col}{len(rows)}"})
    views = child(sheet, _X, "sheetViews")
    # Do not change the original active/selected tab state.
    view = child(views, _X, "sheetView", {"workbookViewId": "0"})
    child(view, _X, "pane", {"xSplit": "2", "ySplit": "4", "topLeftCell": "C5", "activePane": "bottomRight", "state": "frozen"})
    child(view, _X, "selection", {"pane": "bottomRight", "activeCell": "C5", "sqref": "C5"})
    child(sheet, _X, "sheetFormatPr", {"defaultRowHeight": "15"})
    cols = child(sheet, _X, "cols")
    for i, width in enumerate((42, 18, 22, 21, 65, 20, 26, 75), 1):
        child(cols, _X, "col", {"min": str(i), "max": str(i), "width": str(width), "customWidth": "1"})
    data = child(sheet, _X, "sheetData")
    for i, rec in enumerate(rows, 1):
        row = child(data, _X, "row", {"r": str(i)})
        for j, val in enumerate(rec, 1):
            if val is None:
                continue
            c = child(row, _X, "c", {"r": f"{get_column_letter(j)}{i}"})
            if isinstance(val, (float, int)) and math.isfinite(val):
                child(c, _X, "v").text = str(val)
            else:
                c.set("t", "inlineStr")
                t = child(child(c, _X, "is"), _X, "t")
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                t.text = str(val)
    child(sheet, _X, "autoFilter", {"ref": f"A4:{last_col}{summary_end}"})
    merges = child(sheet, _X, "mergeCells", {"count": "1"})
    child(merges, _X, "mergeCell", {"ref": f"A1:{last_col}1"})
    child(sheet, _X, "pageMargins", {"left": "0.3", "right": "0.3", "top": "0.4", "bottom": "0.4", "header": "0.2", "footer": "0.2"})
    child(sheet, _X, "pageSetup", {"paperSize": "9", "orientation": "landscape"})
    hf = child(sheet, _X, "headerFooter")
    child(hf, _X, "oddFooter").text = "&C&8&K9C0006SYNTHETIC TEST ONLY / SZINTETIKUS TESZT"
    return xml_bytes(sheet)


def marked_copy(wb, measurement_sheet, records, headers, dest, seed, source, lineage=()):
    return append_summary(source, dest, wb._audit_source_digest, AUDIT_TITLE,
                          audit_xml(records, headers, seed, lineage, wb._audit_source_digest))


def append_summary(source, dest, expected_digest, title, worksheet):
    """Append one isolated summary. Keep all existing worksheet parts intact."""
    source_digest = hashlib.sha256(source.read_bytes()).hexdigest()
    if source_digest != expected_digest:
        raise RuntimeError("Source workbook changed while being audited; no copy generated.")
    with zipfile.ZipFile(source) as original:
        names = set(original.namelist())
        if any(n.startswith("_xmlsignatures/") for n in names):
            raise ValueError("Digitally signed workbooks are not supported; signature would be invalidated.")
        wpart = "xl/workbook.xml"
        wrp = rel_path(wpart)
        book = ET.fromstring(original.read(wpart))
        rels = ET.fromstring(original.read(wrp))
        ct = ET.fromstring(original.read("[Content_Types].xml"))
        sheets = book.find(q(_X, "sheets"))
        if sheets is None or not len(sheets):
            raise ValueError("Missing workbook sheet registration.")
        used = {sh.get("name", "").casefold() for sh in sheets}
        base, number = title, 1
        while title.casefold() in used:
            number += 1
            title = f"{base} {number}"
        idx = 1
        while f"xl/worksheets/auditSummary{idx}.xml" in names:
            idx += 1
        auditpart = f"xl/worksheets/auditSummary{idx}.xml"
        rid = add_rel(rels, "worksheet", wpart, auditpart)
        sheetid = max(int(sh.get("sheetId")) for sh in sheets) + 1
        child(sheets, _X, "sheet", {"name": title, "sheetId": str(sheetid), q(_R, "id"): rid})
        add_override(ct, auditpart, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
        parts = {auditpart: worksheet,
                 wpart: xml_bytes(book), wrp: xml_bytes(rels),
                 "[Content_Types].xml": xml_bytes(ct)}
        # Keep the existing source metadata and settings as well. The output
        # name and visible audit title/banner identify the simulation clearly.
        with dest.open("xb") as f:
            try:
                with zipfile.ZipFile(f, "w", compression=zipfile.ZIP_DEFLATED) as out:
                    for info in original.infolist():
                        out.writestr(info, parts.pop(info.filename) if info.filename in parts else original.read(info.filename))
                    for name, data in parts.items():
                        out.writestr(name, data)
            except BaseException:
                f.close()
                dest.unlink(missing_ok=True)
                raise
    # Detect a source change during the actual copy, not just during analysis.
    if hashlib.sha256(source.read_bytes()).hexdigest() != source_digest:
        dest.unlink(missing_ok=True)
        raise RuntimeError("Source workbook changed during copying; output discarded.")

    return title

def capability(values, lo, hi):
    if len(values) < 2 or (lo is None and hi is None) or (lo is not None and hi is not None and hi <= lo):
        return None
    sd = st.stdev(values)
    if sd <= 0:
        return None
    mean = st.mean(values)
    limits = []
    if lo is not None:
        limits.append((mean - lo) / (3 * sd))
    if hi is not None:
        limits.append((hi - mean) / (3 * sd))
    return min(limits)


def sample(values, lo, hi, digits, target, rng, chart_target=None):
    """Existing target-based simulation; output is used only on the audit tab."""
    n = len(values)
    if n < 2 or (lo is None and hi is None) or (lo is not None and hi is not None and hi <= lo):
        return None
    band = 0.03
    aim = target + rng.uniform(0.002, 0.027)
    if lo is not None and hi is not None:
        mid = (lo + hi) / 2
        half = (hi - lo) / 2
        center = mid + rng.uniform(-0.15, 0.15) * half
        margin = min(center - lo, hi - center)
    else:
        bound = lo if lo is not None else hi
        margin = max(abs(st.mean(values) - bound), st.stdev(values), 10.0 ** (-digits) * 10)
        margin *= rng.uniform(0.85, 1.15)
        center = bound + margin if lo is not None else bound - margin
    scale = margin / (3 * aim)
    best = None
    before = cpk_stats(values, lo, hi, chart_target)
    def consider(v):
        nonlocal best
        if resolution(v) > digits:
            return
        if (lo is not None and min(v) < lo) or (hi is not None and max(v) > hi):
            return
        c = capability(v, lo, hi)
        if c is not None and c >= target and preserves_cpk(before, v, lo, hi, chart_target):
            key = lambda score: (score > target + band, abs(score - aim))
            if best is None or key(c) < key(best[0]):
                best = (c, v)
    for attempt in range(160):
        z = [rng.gauss(0, 1) for _ in range(n)]
        zm, zs = st.mean(z), st.stdev(z)
        if not zs:
            continue
        for factor in (1.0, 0.999, 1.001, 0.995, 1.005, 0.99, 1.01, 0.98, 0.95, 0.90, 0.8, 0.65, 0.5, 0.3, 0.1):
            v = [stored_round(center + (x - zm) / zs * scale * factor, digits) for x in z]
            consider(v)
            if best and best[0] <= target + band and abs(best[0] - aim) <= 0.0015:
                return best
        if attempt >= 15 and best and best[0] <= target + band:
            return best
    step = 10.0 ** (-digits)
    a = stored_round(center, digits)
    for b in (stored_round(a - step, digits), stored_round(a + step, digits)):
        for count in range(1, n):
            v = [a] * (n - count) + [b] * count
            rng.shuffle(v)
            consider(v)
    return best


def bounds_from_formula(formula, row):
    match = re.search(r"STDEV(?:\.S)?\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)", str(formula), re.I)
    if not match or int(match[2]) != row or int(match[4]) != row or match[1].upper() != "Q":
        raise ValueError(f"Unrecognized STDEV input range in G{row}: {formula}")
    start, end = column_index_from_string(match[1]), column_index_from_string(match[3])
    if end < start or end > 16384:
        raise ValueError(f"Invalid STDEV input range in G{row}: {formula}")
    return start, end


def process_report(args, source, dest):
    seed = args.seed if args.seed is not None else secrets.randbits(64)
    rng = random.Random(seed)
    print(f"Synthetic simulation seed: {seed}")
    source_digest = hashlib.sha256(source.read_bytes()).hexdigest()
    wb = load_workbook(source)
    raw = None
    try:
        wb._audit_source_digest = source_digest
        raw = load_workbook(source, read_only=True, data_only=True)
        candidates = [s for s in wb.worksheets if "CpkSource" in s.tables
                      and s.tables["CpkSource"].ref == "M1:N2"
                      and [s.cell(4, c).value for c in (13, 14, 15)] in
                      (["Parameter", "LSL", "USL"], ["Jellemző", "LSL", "USL"])]
        if args.sheet:
            candidates = [s for s in candidates if s.title == args.sheet]
        if len(candidates) != 1:
            raise ValueError("Could not uniquely identify Cpk worksheet. Use --sheet.")
        ws = candidates[0]
        graph = wb["Characteristic chart"] if "Characteristic chart" in wb.sheetnames else None
        configurable = graph is not None and graph["D8"].data_type == "f" and graph["B8"].value is not None
        workbook_target = number(graph["B8"].value) if configurable else 1.67
        if workbook_target is None or workbook_target <= 0:
            raise ValueError("Invalid workbook target at Characteristic chart!B8")
        threshold = args.threshold if args.threshold is not None else workbook_target
        default_target = args.default_target if args.default_target is not None else threshold + 0.02
        records, jobs, lineage = [], [], []
        args.pass_rule = f"Cpk ≥ {threshold:g}"
        allow_pass = args.batch and callable(getattr(args, "confirm_conforming", None))
        peers = []
        chart_target = workbook_target if configurable else None
        extra_limits = getattr(args, "extra_limits", {})
        print(f"\n{source.name} | Cpk non-conformity: < {threshold:g}")
        print("SYNTHETIC TEST ONLY. Simulation values go to the extra audit sheet, never to the report's measurement cells.")
        rws = raw[ws.title]
        max_col = max(15, rws.max_column or ws.max_column)
        for row, cells in enumerate(rws.iter_rows(min_row=5, max_col=max_col, values_only=True), 5):
            name = cells[12]
            if name is None or str(name).strip() == "":
                continue  # Unused or explicitly skipped positions remain untouched.
            lo, hi = number(cells[13]), number(cells[14])
            if any(v not in (None, "") and number(v) is None for v in cells[13:15]):
                records.append([str(name), row, "", None, None, None, "NOT_EVALUABLE", "Nonnumeric specification limit."])
                continue
            if ws.cell(row, 2).data_type != "f" or ws.cell(row, 7).data_type != "f":
                records.append([str(name), row, "", None, None, None, "NOT_EVALUABLE", "Capability suppressed by builder; raw-only, categorical, or excluded characteristic."])
                continue
            try:
                start, end = bounds_from_formula(ws.cell(row, 7).value, row)
            except ValueError as exc:
                records.append([str(name), row, "", None, None, None, "NOT_EVALUABLE", str(exc)])
                continue
            span = f"{get_column_letter(start)}{row}:{get_column_letter(end)}{row}"
            indices = [c for c in range(start, min(end, len(cells)) + 1) if number(cells[c-1]) is not None]
            vals = [number(cells[c-1]) for c in indices]
            if (end > ws.max_column or len(indices) != end - start + 1
                    or any(ws.cell(row, c).data_type == "f" for c in indices)):
                records.append([str(name), row, span, None, None, None, "NOT_EVALUABLE",
                                "Incomplete, nonnumeric or formula input."])
                continue
            original = capability(vals, lo, hi)
            rec = [str(name), row, span, original, None, None,
                   "NOT_EVALUABLE" if original is None else "PASS" if original >= threshold else "PENDING",
                   f"Audit threshold={threshold:g}; workbook target={workbook_target:g}"]
            if original is not None:
                peers.append((row, name, "Cpk", original, (lo, hi, len(vals))))
                if extra_limits:
                    stats = cpk_stats(vals, lo, hi, chart_target)
                    for metric, minimum in extra_limits.items():
                        value = stats.get(metric)
                        if value is None:
                            rec[7] += f" | {metric} N/A"
                        else:
                            failed = value < minimum
                            rec[7] += f" | {metric}={value:.6g} min={minimum:g} " + ("FLAG" if failed else "PASS")
                            if failed and rec[6]=="PASS":
                                rec[6]="REVIEW"
            records.append(rec)
            if rec[6] == "PENDING" or (allow_pass and rec[6] in ("PASS", "REVIEW")):
                jobs.append((rec, indices, vals, lo, hi))
        alerts = list(peer_warnings(peers))
        by_row = {r[1]: r for r in records}
        for alert in alerts:
            by_row[alert["key"]][7] += " | " + peer_note(alert)
        args.peer_alerts = alerts
        if alerts:
            print("High peer results for review:", len(alerts))
        raw.close()
        raw = None
        print(f"Found {len(jobs)} candidates among {len(records)} characteristics.")
        if getattr(args, "audit_only", False):
            for rec, *_ in jobs:
                rec[6] = "FLAG"
            jobs.clear()
        if args.batch:
            rng = batch_rng(seed, source_digest)
            for (rec, indices, vals, lo, hi), band, aim in planned_trials(args, jobs, rng):
                low, high = band
                digits = resolution(vals)
                result = batch_sample(vals, lo, hi, digits, band, aim, rng, chart_target)
                degraded = False
                confirm_loss = getattr(args, "confirm_loss", None)
                if result is None and callable(confirm_loss):
                    candidate = batch_sample(vals, lo, hi, digits, band, aim, rng, chart_target, allow_loss=True)
                    if candidate:
                        before = cpk_stats(vals, lo, hi, chart_target)
                        after = cpk_stats(candidate[1], lo, hi, chart_target)
                        losses = []
                        for key, old in before.items():
                            if key not in after or not math.isfinite(after[key]):
                                break
                            new = after[key]
                            if new < old and not math.isclose(new, old, rel_tol=1e-12):
                                sign = -1 if key.startswith("-") else 1
                                losses.append(f"{key.lstrip('-')}: {sign*old:.9g} → {sign*new:.9g}")
                        else:
                            if not losses or confirm_loss(rec[1], rec[0], losses) is True:
                                result = candidate
                                if losses:
                                    degraded = True
                                    rec[7] += " | CONFIRMED SYNTHETIC DEGRADATION: " + "; ".join(losses)
                            else:
                                rec[7] += " | Degradation declined"
                                rec[6] = "SKIPPED"
                                continue
                rec[4] = aim
                rec[7] += f"; synthetic Cpk range [{low}, {high}]; {digits} decimal places"
                if result is None:
                    rec[6] = "NO_VALID_SAMPLE"
                    rec[7] += "; no in-range sample retained at source precision without worsening protected statistics"
                    continue
                achieved, generated = result
                rec[5:7] = achieved, ("SYNTHETIC_DEGRADED" if degraded else "SYNTHETIC_VALIDATED")
                for c, old, value in zip(indices, vals, generated):
                    lineage.append([ws.title, f"{get_column_letter(c)}{rec[1]}", old, value,
                                    f"SYNTHETIC TEST ONLY. Cpk [{low}, {high}]; {rec[0]}"])
            jobs.clear()
        for i, (rec, indices, vals, lo, hi) in enumerate(jobs, 1):
            name, row, span, original = rec[:4]
            digits = resolution(vals)
            print(f"\n[{i}/{len(jobs)}] {name} | row {row} | {span} | Cpk={original:.6g} | n={len(vals)} | decimals={digits}")
            choose_target = getattr(args, "choose_target", None)
            retry = False
            while True:
                if choose_target:
                    target = choose_target(name, row, original, default_target, threshold, retry)
                    if target is not None and (not math.isfinite(target) or target <= 0):
                        raise ValueError("Invalid minimum Cpk target.")
                else:
                    target = ask_target("Minimum Cpk target", default_target, 0, float("inf"),
                                        lambda x: "Cpk target is below 1.33." if x < 1.33 else
                                        f"Target is below the audit limit {threshold:g}." if x < threshold else "")
                if target is None:
                    rec[6] = "SKIPPED"
                    break
                result = sample(vals, lo, hi, digits, target, rng, chart_target)
                if result is None:
                    retry = True
                    print("No validated sample at this precision. Choose another target or skip.")
                    continue
                achieved, generated = result
                if achieved > target + 0.03 and callable(getattr(args, "confirm_overshoot", None)):
                    if args.confirm_overshoot(name, row, target, achieved) is not True:
                        rec[6] = "SKIPPED"
                        rec[7] += "; simulation above preferred target band declined"
                        break
                # The audit trace is the ONLY destination of synthetic values.
                for c, old, value in zip(indices, vals, generated):
                    lineage.append([ws.title, f"{get_column_letter(c)}{row}", old, value,
                                    f"SYNTHETIC TEST ONLY. Target Cpk >= {target:g}; {name}."])
                rec[4:] = [target, achieved, "SYNTHETIC_VALIDATED",
                           precision_note([ws.cell(row, c) for c in indices], digits) +
                           f"; minimum target met; audit threshold={threshold:g}; workbook target={workbook_target:g}"]
                if achieved > target + 0.03:
                    print("Note: rounded sample exceeds the preferred target band; minimum still met.")
                print(f"Validated synthetic Cpk: {achieved:.6g} | target margin: +{achieved-target:.6g}")
                break
        if not records:
            raise ValueError("No characteristics found.")
        if args.batch or getattr(args, "audit_only", False) or getattr(args, "choose_target", None):
            headers = HEADERS.copy()
            if args.batch:
                headers[4] = "Random aim"
            if getattr(args, "choose_target", None):
                label = "Individual synthetic Cpk minimum targets."
            elif not args.batch:
                label = "Audit only. No simulated measurements."
            elif getattr(args, "choose_ranges", None):
                label = "Synthetic Cpk intervals in Notes."
            else:
                label = f"Synthetic Cpk interval [{args.band[0]}, {args.band[1]}]."
            scope = ("Conforming trials require confirmation." if allow_pass else
                     f"Original Cpk below {threshold:g} only.")
            description = (f"{label} {scope} "
                           "PASS rows use original data. SYNTHETIC_DEGRADED requires explicit approval. See Notes for changes.")
            xml = audit_xml(records, headers, seed, lineage, source_digest,
                            f"{source.name} | {description}")
            if getattr(args, "separate", False):
                title = separate_summary(source, dest, source_digest, [(AUDIT_TITLE, xml)])
            else:
                title = append_summary(source, dest, source_digest, AUDIT_TITLE, xml)
        else:
            title = marked_copy(wb, ws, records, HEADERS, dest, seed, source, lineage)
        print("\nResult:", dict(Counter(r[6] for r in records)))
        print("Audit copy:", dest)
        print(f"Original report sheets unchanged. Open {title!r} for audit results and simulated values.")
    finally:
        if raw is not None:
            raw.close()
        wb.close()


def main():
    parser = args_for(__doc__)
    parser.add_argument("--threshold", type=float, default=None, help="Override workbook Cpk target; otherwise use B8 or 1.67")
    parser.add_argument("--default-target", type=float, default=None)
    parser.add_argument("--sheet")
    args = parser.parse_args()
    if not all(x is None or (math.isfinite(x) and x > 0) for x in (args.threshold, args.default_target)):
        parser.error("Threshold and default target must be positive finite values.")
    read_band(parser, args)
    if args.batch and args.default_target is not None:
        parser.error("--default-target is for individual prompts only.")
    return run_batch(args)


if __name__ == "__main__":
    sys.exit(main())

"""Apply the interactive characteristic review to the existing GitHub checkout.
Run from the repository root. Both source files are validated before writing.
"""
from pathlib import Path
import argparse
import difflib

HELPER = '''def review_characteristic_mismatches(samples, signature_of, measurement_of,
                                     gravir_predicate, auto_gravir, mode, audit_path):
    """Review aligned metadata changes once per characteristic, never pool specs."""
    reference_path, reference = samples[0]
    decisions = {}
    with audit_path.open("w", encoding="utf-8-sig", newline="") as fout:
        writer = csv.writer(fout)
        writer.writerow(["index", "characteristic", "decision", "file",
                         "reference_file", "reference_nominal", "reference_lsl",
                         "reference_usl", "actual_nominal", "actual_lsl", "actual_usl",
                         "raw_measurement", "metadata_differs"])
        for idx, ref in enumerate(reference, 1):
            expected = signature_of(ref)
            observed = [(path, data[idx-1], signature_of(data[idx-1]))
                        for path, data in samples]
            # Callers validate names, ordering and counts before this review.
            if any(actual[0] != expected[0] for _, _, actual in observed):
                raise ValueError(f"Characteristic #{idx}: inconsistent name/order")
            differences = [(path, record, actual) for path, record, actual in observed
                           if actual != expected]
            if not differences:
                continue
            path, _, actual = differences[0]
            print(f"\\n[REVIEW] Characteristic #{idx}: {expected[0]}")
            print(f"  Reference ({reference_path}): {expected[1:]!r}")
            print(f"  Example   ({path}): {actual[1:]!r}")
            print(f"  {len(differences)}/{len(samples)} files differ in nominal or raw limits.")
            print("  Include = raw text only (no numeric limits/statistics); Skip = blank position.")
            if mode != "ask":
                choice = mode
            elif auto_gravir and all(gravir_predicate(record) for _, record, _ in observed):
                choice = "include"
            else:
                while True:
                    try:
                        answer = input("  [I] Include raw only / [S] Skip (Enter = Skip): ").strip().lower()
                    except (EOFError, OSError):
                        print("  Input unavailable; skipping reviewed characteristics.")
                        mode = "skip"
                        answer = "s"
                    if answer in ("i", "include"):
                        choice = "include"
                        break
                    if answer in ("", "s", "skip"):
                        choice = "skip"
                        break
                    print("  Enter I or S.")
            decisions[idx] = choice
            print(f"  [DECISION] #{idx}: {choice.upper()}; excluded from numeric analysis.")
            for path, record, actual in observed:
                writer.writerow([idx, expected[0], choice.upper(), str(path),
                                 str(reference_path), *expected[1:], *actual[1:],
                                 measurement_of(record), "YES" if actual != expected else "NO"])
    if decisions:
        print(f"Characteristic mismatch audit: {audit_path.name}; "
              f"included raw: {sum(v == 'include' for v in decisions.values())}, "
              f"skipped: {sum(v == 'skip' for v in decisions.values())}")
    return decisions


'''

ARG = '''    parser.add_argument("--characteristic-mismatch", choices=("ask", "include", "skip"),
                        default="ask", help="Review aligned nominal/limit differences: ask (default), include raw text only, or skip the characteristic")
'''


def replace_once(text, old, new):
    if text.count(old) != 1:
        raise ValueError(f"Expected exactly one source anchor: {old[:110]!r}")
    return text.replace(old, new, 1)


def replace_between(text, first, last, new):
    start = text.index(first)
    end = text.index(last, start)
    return text[:start] + new + text[end:]


def common(text):
    if 'def review_characteristic_mismatches(' in text:
        raise ValueError('Mismatch review already installed')
    text = replace_once(text, 'def is_gravir_identifier(', HELPER + 'def is_gravir_identifier(')
    return replace_once(text, '    parser.add_argument("--no-pause", action="store_true")',
                        ARG + '    parser.add_argument("--no-pause", action="store_true")')


def patch_cpk(text):
    text = common(text)
    text = replace_between(text, '    # The first DCL in the existing filename sort order is authoritative.',
        '    with (root / "cpk_dcl_filter_audit.csv").open(', '''    # Validate file structure first; only aligned samples are eligible for review.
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
        root / "cpk_mismatch_audit.csv")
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
''')
    text = replace_once(text, '    categorical_rows = set()', '''    categorical_rows = set()
    skipped_rows = {i-1 for i, choice in mismatch_choices.items() if choice == "skip"}''')
    text = replace_once(text, '''            spec, classification = non_measurement_spec(
                record, idx + 1, policy, args.ignore_gravir_identifier)''', '''            if idx + 1 in mismatch_choices:
                choice = mismatch_choices[idx+1]
                spec = Spec("none", None, None, f"Metadata mismatch: {choice}; no numeric analysis")
                classification = "categorical" if choice == "include" else "skipped"
            else:
                spec, classification = non_measurement_spec(
                    record, idx + 1, policy, args.ignore_gravir_identifier)''')
    text = replace_once(text, '''        list(row) if args.ignore_gravir_identifier and is_gravir_identifier(reference[i])
        else [measurement_value(raw) for raw in row]''', '''        [None] * len(row) if i in skipped_rows
        else list(row) if (mismatch_choices.get(i+1) == "include"
                          or (args.ignore_gravir_identifier and is_gravir_identifier(reference[i])))
        else [measurement_value(raw) for raw in row]''')
    text = replace_once(text, '            status = ("EXCLUDED_NONMEASUREMENT" if i in coordinate_rows | process_rows | categorical_rows else', '''            status = ("SKIPPED_BY_REVIEW" if i in skipped_rows else
                      "INCLUDED_RAW_ONLY" if mismatch_choices.get(i+1) == "include" else
                      "EXCLUDED_NONMEASUREMENT" if i in coordinate_rows | process_rows | categorical_rows else''')
    text = replace_once(text, '        what, _, _, _, calc_lcl, calc_ucl = limit_row', '''        if r - start_row in skipped_rows:
            # Leave the original position blank; never shift the following rows.
            for c in range(1, 13):
                ws.cell(r, c).value = None
            continue
        what, _, _, _, calc_lcl, calc_ucl = limit_row''')
    text = replace_once(text, 'coordinate_rows | process_rows | categorical_rows | incomplete_rows, last_row)', 'coordinate_rows | process_rows | categorical_rows | skipped_rows | incomplete_rows, last_row)')
    return text


def patch_rr(text):
    text = common(text)
    text = replace_between(text, 'def collect(slots, policy=None, ignore_gravir_identifier=False, gravir_audit=None):',
                           'def write_audit(', '''def collect(slots, policy=None, ignore_gravir_identifier=False, gravir_audit=None,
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
                raise ValueError(f"{path}: characteristic #{idx} name/order mismatch\\n"
                                 f"Expected {ref.signature!r}\\nFound {rec.signature!r}")
        parsed.append(data)
        aligned.append((path, data))
    if not aligned:
        raise ValueError("No DCL measurements")
    if mismatch_audit_path is None:
        mismatch_audit_path = reference_path.parent / "rr_mismatch_audit.csv"
    mismatch_choices = review_characteristic_mismatches(
        aligned, lambda rec: rec.signature, lambda rec: rec.measurement,
        is_gravir_identifier, ignore_gravir_identifier, mismatch_mode, mismatch_audit_path)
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
                spec = Spec("none", None, None, f"Metadata mismatch: {choice}; no numeric analysis")
                classification = "categorical" if choice == "include" else "skipped"
            else:
                spec, classification = classify_spec(
                    rec, i, policy, ignore_gravir_identifier=ignore_gravir_identifier)
            specs.append(spec)
            classifications.append(classification)
        except ValueError as e:
            raise ValueError(f"Characteristic #{i} {rec.name}: {e}") from e
    return reference, raw, values, specs, classifications


''')
    text = replace_once(text, '        if kind in ("process", "categorical"):\n            status = "EXCLUDED_NONMEASUREMENT"', '''        if kind == "skipped":
            status = "SKIPPED_BY_REVIEW"
        elif kind == "categorical" and spec.reason.startswith("Metadata mismatch:"):
            status = "INCLUDED_RAW_ONLY"
        elif kind in ("process", "categorical"):
            status = "EXCLUDED_NONMEASUREMENT"''')
    text = replace_once(text, 'def resolved_units(records, raw, ignore_gravir_identifier=False):', 'def resolved_units(records, raw, ignore_gravir_identifier=False, classifications=None):')
    text = replace_once(text, '''    for rec, readings in zip(records, raw):
        if ignore_gravir_identifier and is_gravir_identifier(rec):''', '''    for i, (rec, readings) in enumerate(zip(records, raw)):
        if ((classifications is not None and classifications[i] in ("categorical", "skipped"))
                or (ignore_gravir_identifier and is_gravir_identifier(rec))):''')
    text = replace_once(text, '''        for c, i in enumerate(range(start,end), FIRST_COL):
            spec = specs[i]''', '''        for c, i in enumerate(range(start,end), FIRST_COL):
            if classifications[i] == "skipped":
                continue  # Already blanked; preserve the original column index.
            spec = specs[i]''')
    # The legacy VALEO/QS9000 blocks do not all guard blank input. Remove
    # formulas only for reviewed columns, and blank their recap result cells.
    # Strides and recap rows follow the repository's rr_layout.py.
    text = replace_once(text, '        populate_report_header(recap, header)', '''        populate_report_header(recap, header)
        reviewed = {i for i in range(start, end)
                    if specs[i].reason.startswith("Metadata mismatch:")}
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
            graph.cell(5+i, 18).value = None''')
    text = replace_once(text, 'start + offset + 1 if start + offset < end else None)', 'start + offset + 1 if start + offset < end and classifications[start+offset] != "skipped" else None)')
    text = replace_once(text, 'if classifications[i] not in ("process", "categorical")', 'if classifications[i] not in ("process", "categorical", "skipped")')
    text = replace_once(text, '''        selected = candidates[0] if candidates else start
        set_cell(graph, 3, 2, f"{selected-start+1:02d} | {records[selected].name}")''', '''        selected = candidates[0] if candidates else next(
            (i for i in range(start, end) if i not in reviewed and classifications[i] != "skipped"), None)
        if selected is None:
            graph.cell(3, 2).value = None
        else:
            set_cell(graph, 3, 2, f"{selected-start+1:02d} | {records[selected].name}")''')
    text = replace_once(text, '''            gravir_audit=gravir_audit)''', '''            gravir_audit=gravir_audit, mismatch_mode=args.characteristic_mismatch,
            mismatch_audit_path=root / "rr_mismatch_audit.csv")''')
    text = replace_once(text, '    units = resolved_units(records, raw, ignore_gravir_identifier=args.ignore_gravir_identifier)', '''    units = resolved_units(records, raw, ignore_gravir_identifier=args.ignore_gravir_identifier,
                           classifications=classifications)''')
    text = replace_once(text, 'for kind in ("process", "categorical", "coordinate"):', 'for kind in ("process", "categorical", "coordinate", "skipped"):')
    return text


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root', type=Path, default=Path.cwd())
    parser.add_argument('--apply', action='store_true', help='Write changes; without this flag only print diffs')
    args = parser.parse_args()
    changes = []
    for name, patch in [('cpkmain.py', patch_cpk), ('rrmain.py', patch_rr)]:
        path = args.root / name
        before = path.read_text(encoding='utf-8-sig')
        after = patch(before)
        compile(after, str(path), 'exec')
        changes.append((path, before, after))
    for path, before, after in changes:
        if not args.apply:
            print(''.join(difflib.unified_diff(before.splitlines(True), after.splitlines(True),
                                              fromfile=path.name, tofile=path.name)), end='')
        else:
            backup = path.with_suffix(path.suffix + '.bak')
            if backup.exists():
                raise FileExistsError(f'Backup already exists: {backup}')
    if args.apply:
        for path, before, after in changes:
            path.with_suffix(path.suffix + '.bak').write_bytes(path.read_bytes())
        for path, before, after in changes:
            path.write_text(after, encoding='utf-8')
            print(f'Updated {path}')


if __name__ == '__main__':
    main()

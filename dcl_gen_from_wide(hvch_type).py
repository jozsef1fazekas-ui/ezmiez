#!/usr/bin/env python3
"""Convert a wide tester XLSX export into one DCL per source measurement row.
No external dependencies. Does not group measurements or modify source data.
"""
import sys
import csv
import re
import posixpath
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

# ===== USER CONFIGURATION =====
# Change SOURCE_EXCEL to the fixed location of the source workbook.
# For a different directory, use e.g. Path(r"C:\Measurements\src.xlsx").
# ROOT points to the script directory (or executable directory when frozen).
ROOT = (Path(sys.executable) if getattr(sys, 'frozen', False)
        else Path(__file__)).resolve().parent
SOURCE_EXCEL = ROOT / "te29812e_rr_Renault HVCH TE29812 E.xlsx"
OUTPUT_DIR = ROOT / "hvch_dcl"
SHEET_NAME = None  # Set to an exact worksheet name for a multi-sheet workbook.
# ==============================

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def colnum(address):
    n = 0
    for c in re.match(r'[A-Z]+', address).group():
        n = n * 26 + ord(c) - 64
    return n


def read_rows(path, sheet_name=None):
    with zipfile.ZipFile(path) as z:
        book = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = book.findall('m:sheets/m:sheet', NS)
        if sheet_name is None and len(sheets) != 1:
            raise ValueError('Specify --sheet for a multi-sheet workbook')
        sheet = next((s for s in sheets if sheet_name is None or s.get('name') == sheet_name), None)
        if sheet is None:
            raise ValueError('Worksheet not found')
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        target = next(r.get('Target') for r in rels if r.get('Id') == sheet.get(REL))
        target = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            strings = [''.join(t.text or '' for t in s.findall('.//m:t', NS))
                       for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
        props = book.find('m:workbookPr', NS)
        epoch = datetime(1904, 1, 1) if props is not None and props.get('date1904') in ('1', 'true') else datetime(1899, 12, 30)
        rows = []
        for row in ET.fromstring(z.read(target)).findall('m:sheetData/m:row', NS):
            values = {}
            for c in row.findall('m:c', NS):
                typ = c.get('t', 'n')
                value = c.findtext('m:v', namespaces=NS)
                if c.find('m:f', NS) is not None:
                    raise ValueError(f'Formula not accepted as raw source data: {c.get("r")}')
                if typ == 's' and value is not None:
                    value = strings[int(value)]
                elif typ == 'inlineStr':
                    value = ''.join(t.text or '' for t in c.findall('.//m:t', NS))
                elif typ == 'e':
                    raise ValueError(f'Excel error at {c.get("r")}')
                if value is not None and value != '':
                    values[colnum(c.get('r'))] = value
            if values:
                rows.append((int(row.get('r')), values))
        return sheet.get('name'), epoch, rows


def num(value):
    d = Decimal(value)
    if not d.is_finite():
        raise ValueError(f'Nonfinite numeric value: {value}')
    return d


def field(value):
    value = str(value)
    if any(c in value for c in ',"\r\n\x00'):
        raise ValueError(f'Unrepresentable DCL field: {value!r}')
    return value


def convert(source, output, sheet_name=None):
    sheet, epoch, rows = read_rows(source, sheet_name)
    if not rows or rows[0][0] != 1:
        raise ValueError('Expected headers in row 1')
    headers = rows[0][1]
    if headers.get(2) != 'Azonosito' or headers.get(5) != 'TestTime':
        raise ValueError('Expected Azonosito in B and TestTime in E')
    if len(set(headers.values())) != len(headers):
        raise ValueError('Duplicate column names')
    lookup = {name: col for col, name in headers.items()}
    triples = []
    for col, name in sorted(headers.items()):
        if name + '_MIN' in lookup and name + '_MAX' in lookup:
            triples.append((field(name), lookup[name + '_MIN'], col, lookup[name + '_MAX']))
    used = {c for _, lo, m, hi in triples for c in (lo, m, hi)}
    if not triples or any(c not in used for c, name in headers.items() if c > 16):
        raise ValueError('Unmatched measurement columns after metadata (A:P)')
    planned, audit, seen, ids, ops = [], [], set(), Counter(), Counter()
    signatures, zero_width = set(), set()
    for rownum, row in rows[1:]:
        part = field(row[2]).strip()
        if not re.fullmatch(r'[0-9]+', part):
            raise ValueError(f'Expected digit-only ID in B{rownum}; got {part!r}')
        serial = num(row[5])
        micros = int((serial * Decimal(86400000000)).to_integral_value(rounding=ROUND_HALF_UP))
        timestamp = epoch + timedelta(microseconds=micros)
        filename = f'{part}__{timestamp:%Y-%m-%d_%H-%M-%S}.{timestamp.microsecond:06d}.dcl'
        if filename.casefold() in seen:
            raise ValueError(f'Duplicate ID/timestamp at row {rownum}; no files generated')
        seen.add(filename.casefold())
        lines, sig, oos = [], [], 0
        for name, lo, m, hi in triples:
            lower, measured, upper = [row.get(c, '') for c in (lo, m, hi)]
            l, x, u = map(num, (lower, measured, upper))
            if l > u:
                raise ValueError(f'Reversed limits at row {rownum}: {name}')
            if l == u:
                zero_width.add(name)
            outside = not l <= x <= u
            oos += outside
            # DCL status is derived from bounds, not an original per-test status.
            lines.append(', '.join(('1' if outside else '0', name, measured, 'nom_nom', lower, upper)))
            sig.append((name, lower, upper))
        signatures.add(tuple(sig))
        header = ['placeholder'] * 23
        header[0] = 'FAIL' if oos else 'PASS'
        header[4] = part
        header[5] = timestamp.strftime('%Y%m%d')
        header[6] = timestamp.strftime('%H%M%S')
        content = ','.join(header) + '\n' + '\n'.join(lines) + '\n'
        planned.append((filename, content))
        audit.append((rownum, row.get(1,''), part, row.get(3,''), timestamp.isoformat(sep=' '), row.get(6,''), row.get(7,''), filename, len(triples), oos))
        ids[part] += 1
        ops[row.get(3,'')] += 1
    if not planned:
        raise ValueError('No measurements')
    if output.exists():
        raise FileExistsError(f'Output already exists: {output}')
    output.mkdir(parents=True)
    for filename, content in planned:
        (output / filename).write_text(content, encoding='utf-8', newline='\n')
    with (output / 'conversion_manifest.csv').open('w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(('excel_row','GenericResultID','Azonosito','Felhasznalo','TestTime','ParameterCollectionID','ErrorCode','dcl_filename','characteristics','out_of_limits'))
        w.writerows(audit)
    with (output / 'part_counts.csv').open('w', encoding='utf-8-sig', newline='') as f:
        w=csv.writer(f); w.writerow(('Azonosito','measurement_count')); w.writerows(sorted(ids.items()))
    print(f'{len(planned)} DCLs; {len(triples)} characteristics each; {len(signatures)} distinct specification signatures; {len(zero_width)} zero-width specifications')
    print('Part counts:', dict(ids)); print('User counts:', dict(ops))
    if len(planned) != 100 or len(ids) != 10 or any(n != 10 for n in ids.values()):
        print('WARNING: source does not match the existing 100-slot, 10-part R&R grouping design. No rows removed or grouped.')
    return planned, audit


def main():
    source = SOURCE_EXCEL.resolve()
    output = OUTPUT_DIR.resolve()
    print(f"Source: {source}")
    print(f"Output: {output}")
    try:
        if not source.is_file() or source.suffix.lower() != '.xlsx':
            raise FileNotFoundError(f"Expected an existing .xlsx source: {source}")
        convert(source, output, SHEET_NAME)
    except (OSError, ValueError, KeyError, ArithmeticError, zipfile.BadZipFile, ET.ParseError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())

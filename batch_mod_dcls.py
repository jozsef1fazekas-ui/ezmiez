#!/usr/bin/env python3
"""Preview and apply literal DCL replacements; one header record is protected.
Compatible with the Cpk and R&R builders. Backups are mandatory on apply.
"""
import argparse
import csv
import io
import os
import re
import sys
import tempfile
from pathlib import Path

ROOT = (Path(sys.executable) if getattr(sys, 'frozen', False) else Path(__file__)).resolve().parent


def split_header(text):
    # Builders consume one CSV header record, which may contain quoted newlines.
    lines = text.splitlines(keepends=True)
    reader = csv.reader(lines, strict=True, skipinitialspace=True)
    if not any(next(reader, [])):
        raise ValueError('Missing DCL header')
    return ''.join(lines[:reader.line_num]), ''.join(lines[reader.line_num:])


def validate_body(body):
    rows = [tuple(x.strip() for x in r) for r in csv.reader(io.StringIO(body, newline=''), strict=True, skipinitialspace=True) if any(x.strip() for x in r)]
    if not rows or any(len(r) != 6 or not r[1] or any('\x00' in v for v in r) for r in rows):
        raise ValueError('Expected nonempty six-field DCL measurement records')
    return rows


def propose(raw, replacements, allow_measurement_edits=False):
    bom = b'\xef\xbb\xbf' if raw.startswith(b'\xef\xbb\xbf') else b''
    header, body = split_header(raw[len(bom):].decode('utf-8', errors='strict'))
    before = validate_body(body)
    counts = []
    for old, new in replacements:
        counts.append(body.count(old))
        body = body.replace(old, new)
    after = validate_body(body)
    if len(before) != len(after):
        raise ValueError('Replacement changes number of measurement records')
    if not allow_measurement_edits and any(a[2] != b[2] or a[0] != b[0] for a,b in zip(before, after)):
        raise ValueError('Replacement changes status or measured values. Use --allow-measurement-edits only for authorized data conversion.')
    return bom + (header + body).encode('utf-8'), counts


def atomic_replace(path, raw):
    fd, name = tempfile.mkstemp(prefix='dcl_stage_', dir=path.parent)
    try:
        with os.fdopen(fd, 'wb') as out:
            out.write(raw); out.flush(); os.fsync(out.fileno())
        os.chmod(name, path.stat().st_mode)
        os.replace(name, path)
    finally:
        Path(name).unlink(missing_ok=True)


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--root', type=Path, default=ROOT)
    p.add_argument('--replace', nargs=2, action='append', metavar=('FIND','REPLACE'))
    p.add_argument('--check', action='store_true', help='Preview only')
    p.add_argument('--allow-measurement-edits', action='store_true')
    p.add_argument('--no-pause', action='store_true')
    args = p.parse_args(argv)
    root=args.root.resolve()
    if not root.is_dir(): raise ValueError(f'Not a directory: {root}')
    pairs=args.replace or []
    if not pairs:
        while True:
            old=input('Find text (Enter to finish): ').strip()
            if not old: break
            pairs.append((old,input('Replace with: ')))
    if not pairs: return 0
    if any(not old for old,_ in pairs): raise ValueError('Empty search text')
    paths=sorted((f for f in root.rglob('*') if f.is_file() and not f.is_symlink() and f.suffix.lower()=='.dcl'),key=lambda f:(str(f).casefold(),str(f)))
    pending=[]
    for path in paths:
        raw=path.read_bytes()
        try: new, counts=propose(raw,pairs,args.allow_measurement_edits)
        except (ValueError,UnicodeError,csv.Error) as e: raise ValueError(f'{path}: {e}; no files changed') from e
        if raw!=new:
            pending.append((path,raw,new)); print(f'{path}: {sum(counts)} sequential replacements')
            for (old,replacement),count in zip(pairs,counts):
                if count: print(f'  {old!r} -> {replacement!r}: {count}')
    print(f'{len(paths)} files checked; {len(pending)} to modify. First CSV record preserved.')
    if args.check or not pending: return 0
    for path,raw,new in pending:
        if path.with_name(path.name+'.bak').exists(): raise FileExistsError(f'Backup already exists: {path}. Move backups before another apply.')
        if path.read_bytes()!=raw: raise RuntimeError(f'Source changed: {path}')
    if input('Apply changes with mandatory .dcl.bak backups? [y/N]: ').strip().lower() not in ('y','yes'): return 0
    done=0
    try:
        for path,raw,new in pending:
            if path.read_bytes()!=raw: raise RuntimeError(f'Source changed: {path}')
            with path.with_name(path.name+'.bak').open('xb') as f: f.write(raw)
            atomic_replace(path,new); done+=1
    except Exception:
        print(f'{done} files already updated; backups retained. Batch is not transactional.',file=sys.stderr)
        raise
    print(f'Updated {done} files; original backups retained.')
    return 0


if __name__=='__main__':
    try: code=main()
    except (OSError,ValueError,RuntimeError,KeyboardInterrupt,EOFError,csv.Error) as e:
        print(f'ERROR: {e}',file=sys.stderr); code=1
    if '--no-pause' not in sys.argv and (getattr(sys,'frozen',False) or sys.stdin.isatty()):
        try: input('Press Enter to exit...')
        except (EOFError,KeyboardInterrupt): pass
    sys.exit(code)

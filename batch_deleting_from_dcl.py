from pathlib import Path
import re

# Configuration
ROOT_DIR = Path(r"C:\Your\Root\Directory")

# Match # followed by one or more digits
pattern = re.compile(rb"#[0-9]+")

files_scanned = 0
files_modified = 0
total_removals = 0

if not ROOT_DIR.is_dir():
    raise SystemExit(f"Invalid directory: {ROOT_DIR}")

for file in ROOT_DIR.rglob("*"):
    if not file.is_file() or file.suffix.lower() != ".dcl":
        continue

    files_scanned += 1

    try:
        original = file.read_bytes()
        modified, count = pattern.subn(b"", original)

        if count > 0:
            file.write_bytes(modified)

            files_modified += 1
            total_removals += count

            print(f"[MODIFIED] {file} | Removed: {count}")
        else:
            print(f"[UNCHANGED] {file}")

    except OSError as e:
        print(f"[ERROR] {file}: {e}")

print("\n" + "=" * 50)
print(f"Files scanned:  {files_scanned}")
print(f"Files modified: {files_modified}")
print(f"Total removals: {total_removals}")
print("=" * 50)

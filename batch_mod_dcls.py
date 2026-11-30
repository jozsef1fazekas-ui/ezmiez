from pathlib import Path
import sys

# Root = folder where the EXE (or script) is located
if getattr(sys, "frozen", False):
    ROOT_DIR = Path(sys.executable).parent
else:
    ROOT_DIR = Path(__file__).resolve().parent

search_text = input("Text to find: ")
replace_text = input("Replace with (leave blank to delete): ")

print("\n" + "=" * 50)
print(f"Root folder : {ROOT_DIR}")
print(f"Find        : '{search_text}'")
print(f"Replace with: '{replace_text}'")
print("=" * 50)

confirm = input("Proceed? (Y/N): ").strip().lower()
if confirm not in ("y", "yes"):
    print("Operation cancelled.")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

files_scanned = 0
files_modified = 0
total_replacements = 0

for file in ROOT_DIR.rglob("*.dcl"):
    files_scanned += 1

    try:
        content = file.read_text(encoding="utf-8", errors="ignore")

        count = content.count(search_text)
        if count > 0:
            modified = content.replace(search_text, replace_text)
            file.write_text(modified, encoding="utf-8")

            files_modified += 1
            total_replacements += count

            print(f"[MODIFIED] {file} | Replacements: {count}")
        else:
            print(f"[UNCHANGED] {file}")

    except OSError as e:
        print(f"[ERROR] {file}: {e}")

print("\n" + "=" * 50)
print(f"Files scanned:      {files_scanned}")
print(f"Files modified:     {files_modified}")
print(f"Total replacements: {total_replacements}")
print("=" * 50)

input("\nPress Enter to exit...")

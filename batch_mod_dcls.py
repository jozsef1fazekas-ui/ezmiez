from pathlib import Path
import sys
import re

# ============================================================
# Root = folder where the EXE (or script) is located
# ============================================================
if getattr(sys, "frozen", False):
    ROOT_DIR = Path(sys.executable).parent
else:
    ROOT_DIR = Path(__file__).resolve().parent

# ============================================================
# Collect replacement pairs
# ============================================================
replacements = []

print("Enter find/replace pairs.")
print("Leave 'Find text' empty when finished.\n")

while True:
    find_text = input("Find text: ").strip()

    if not find_text:
        break

    replace_text = input(
        "Replace with (leave blank to delete): "
    )

    replacements.append((find_text, replace_text))
    print()

if not replacements:
    print("No replacement pairs entered.")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

# ============================================================
# Initial summary
# ============================================================
print("\n" + "=" * 60)
print(f"Root folder : {ROOT_DIR}")
print("\nReplacement list:")

for i, (find_text, replace_text) in enumerate(replacements, start=1):
    print(f"{i}. '{find_text}' -> '{replace_text}'")

print("=" * 60)

# ============================================================
# Preview scan
# ============================================================
files_scanned = 0
preview_changes = []
total_hits = 0

print("\nScanning files...\n")

for file in ROOT_DIR.rglob("*.dcl"):
    files_scanned += 1

    try:
        content = file.read_text(
            encoding="utf-8",
            errors="ignore"
        )

        file_changes = []

        for find_text, replace_text in replacements:
            count = content.count(find_text)

            if count:
                snippet = ""

                match = re.search(
                    re.escape(find_text),
                    content
                )

                if match:
                    start = max(0, match.start() - 40)
                    end = min(
                        len(content),
                        match.end() + 40
                    )

                    snippet = (
                        content[start:end]
                        .replace("\n", " ")
                        .replace("\r", " ")
                    )

                file_changes.append({
                    "find": find_text,
                    "replace": replace_text,
                    "count": count,
                    "snippet": snippet
                })

                total_hits += count

        if file_changes:
            preview_changes.append(
                (file, file_changes)
            )

    except OSError as e:
        print(f"[ERROR] {file}: {e}")

# ============================================================
# Preview results
# ============================================================
print("\n" + "=" * 60)
print("PREVIEW")
print("=" * 60)

if not preview_changes:
    print("No matches found.")
    print(f"\nFiles scanned: {files_scanned}")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

for file, changes in preview_changes:

    print(f"\nFILE: {file}")

    for change in changes:

        print(
            f"  '{change['find']}' "
            f"-> "
            f"'{change['replace']}' "
            f"({change['count']} occurrences)"
        )

        if change["snippet"]:
            print(
                f"     Example: "
                f"...{change['snippet']}..."
            )

print("\n" + "=" * 60)
print(f"Files scanned:         {files_scanned}")
print(f"Files to modify:       {len(preview_changes)}")
print(f"Total replacements:    {total_hits}")
print("=" * 60)

confirm = input(
    "\nApply these changes? (Y/N): "
).strip().lower()

if confirm not in ("y", "yes"):
    print("Operation cancelled.")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

# ============================================================
# Apply changes
# ============================================================
files_modified = 0
total_replacements = 0

print("\nApplying changes...\n")

for file, _ in preview_changes:

    try:
        content = file.read_text(
            encoding="utf-8",
            errors="ignore"
        )

        modified = content
        file_replacements = 0

        for find_text, replace_text in replacements:

            count = modified.count(find_text)

            if count:
                modified = modified.replace(
                    find_text,
                    replace_text
                )
                file_replacements += count

        if file_replacements:

            file.write_text(
                modified,
                encoding="utf-8"
            )

            files_modified += 1
            total_replacements += file_replacements

            print(
                f"[MODIFIED] {file} | "
                f"Replacements: {file_replacements}"
            )

    except OSError as e:
        print(f"[ERROR] {file}: {e}")

# ============================================================
# Final summary
# ============================================================
print("\n" + "=" * 60)
print("COMPLETE")
print("=" * 60)
print(f"Files scanned:      {files_scanned}")
print(f"Files modified:     {files_modified}")
print(f"Total replacements: {total_replacements}")
print("=" * 60)

input("\nPress Enter to exit...")

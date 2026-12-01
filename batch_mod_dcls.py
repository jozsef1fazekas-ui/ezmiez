from pathlib import Path
import sys
import re

# ============================================================
# CONFIGURATION
# ============================================================

# First 2 lines are treated as header and are NEVER modified
HEADER_LINES = 2

# ============================================================
# Root = folder where the EXE (or script) is located
# ============================================================

if getattr(sys, "frozen", False):
    ROOT_DIR = Path(sys.executable).parent
else:
    ROOT_DIR = Path(__file__).resolve().parent

# ============================================================
# COLLECT REPLACEMENT PAIRS
# ============================================================

replacements = []

print("Enter find/replace pairs.")
print("Leave 'Find text' blank when finished.\n")

while True:
    find_text = input("Find text: ").strip()

    if not find_text:
        break

    replace_text = input(
        "Replace with (leave blank to delete): "
    )

    replacements.append(
        (find_text, replace_text)
    )

    print()

if not replacements:
    print("No replacement pairs entered.")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

# ============================================================
# SHOW SETTINGS
# ============================================================

print("\n" + "=" * 60)
print("SETTINGS")
print("=" * 60)
print(f"Root folder       : {ROOT_DIR}")
print(f"Protected header  : First {HEADER_LINES} lines")

print("\nReplacement pairs:")

for idx, (find_text, replace_text) in enumerate(
    replacements,
    start=1
):
    print(
        f"{idx}. '{find_text}' -> '{replace_text}'"
    )

print("=" * 60)

# ============================================================
# PREVIEW SCAN
# ============================================================

files_scanned = 0
files_to_modify = 0
total_hits = 0

preview_changes = []

print("\nScanning .dcl files...\n")

for file in ROOT_DIR.rglob("*.dcl"):

    files_scanned += 1

    try:

        content = file.read_text(
            encoding="utf-8",
            errors="ignore"
        )

        lines = content.splitlines(
            keepends=True
        )

        header = "".join(
            lines[:HEADER_LINES]
        )

        body = "".join(
            lines[HEADER_LINES:]
        )

        file_changes = []

        for find_text, replace_text in replacements:

            count = body.count(find_text)

            if count:

                snippet = ""

                match = re.search(
                    re.escape(find_text),
                    body
                )

                if match:

                    start = max(
                        0,
                        match.start() - 40
                    )

                    end = min(
                        len(body),
                        match.end() + 40
                    )

                    snippet = (
                        body[start:end]
                        .replace("\r", " ")
                        .replace("\n", " ")
                    )

                file_changes.append({
                    "find": find_text,
                    "replace": replace_text,
                    "count": count,
                    "snippet": snippet
                })

                total_hits += count

        if file_changes:

            files_to_modify += 1

            preview_changes.append({
                "file": file,
                "changes": file_changes
            })

    except OSError as e:

        print(
            f"[ERROR] {file}: {e}"
        )

# ============================================================
# PREVIEW RESULTS
# ============================================================

print("\n" + "=" * 60)
print("PREVIEW")
print("=" * 60)

if not preview_changes:

    print(
        "No matches found in any file."
    )

    print(
        f"\nFiles scanned: {files_scanned}"
    )

    input("\nPress Enter to exit...")
    raise SystemExit(0)

for item in preview_changes:

    print(
        f"\nFILE: {item['file']}"
    )

    for change in item["changes"]:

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
print(f"Files to modify:       {files_to_modify}")
print(f"Total replacements:    {total_hits}")
print("=" * 60)

# ============================================================
# CONFIRM
# ============================================================

confirm = input(
    "\nApply these changes? (Y/N): "
).strip().lower()

if confirm not in (
    "y",
    "yes"
):
    print("Operation cancelled.")
    input("\nPress Enter to exit...")
    raise SystemExit(0)

# ============================================================
# APPLY CHANGES
# ============================================================

files_modified = 0
total_replacements = 0

print("\nApplying changes...\n")

for item in preview_changes:

    file = item["file"]

    try:

        content = file.read_text(
            encoding="utf-8",
            errors="ignore"
        )

        lines = content.splitlines(
            keepends=True
        )

        header = "".join(
            lines[:HEADER_LINES]
        )

        body = "".join(
            lines[HEADER_LINES:]
        )

        modified_body = body
        file_replacements = 0

        for find_text, replace_text in replacements:

            count = modified_body.count(
                find_text
            )

            if count:

                modified_body = (
                    modified_body.replace(
                        find_text,
                        replace_text
                    )
                )

                file_replacements += count

        if file_replacements:

            modified_content = (
                header +
                modified_body
            )

            file.write_text(
                modified_content,
                encoding="utf-8"
            )

            files_modified += 1
            total_replacements += file_replacements

            print(
                f"[MODIFIED] {file} | "
                f"Replacements: "
                f"{file_replacements}"
            )

    except OSError as e:

        print(
            f"[ERROR] {file}: {e}"
        )

# ============================================================
# SUMMARY
# ============================================================

print("\n" + "=" * 60)
print("COMPLETE")
print("=" * 60)
print(f"Files scanned:      {files_scanned}")
print(f"Files modified:     {files_modified}")
print(f"Total replacements: {total_replacements}")
print("=" * 60)

input("\nPress Enter to exit...")

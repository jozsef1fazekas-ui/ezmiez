"""DCL grouper – R&R körmappák, interaktív időrend és extra archívum."""
from pathlib import Path
from datetime import datetime
from collections import defaultdict
import re
import sys
import argparse
import csv
import shutil

MEASUREMENTS_PER_PRODUCT = 10
MAX_PRODUCTS = 10


def creation_time(path):
    stat = path.stat()
    # Python 3.12+: Windows creation time. Older Windows Python: st_ctime.
    if hasattr(stat, "st_birthtime_ns"):
        return stat.st_birthtime_ns
    if sys.platform == "win32":
        return stat.st_ctime_ns
    raise RuntimeError("A létrehozási dátum szerinti rendezés Windowst igényel.")


def discover(root):
    return [
        path for path in root.iterdir()
        if path.suffix.lower() == ".dcl" and not path.is_symlink()
        and path.is_file()
    ]


# Két ismert névforma:
#   azonosító.dcl / azonosító (2).dcl
#   azonosítóPASS123456.dcl / azonosítóFAIL123456.dcl
NUMBERED_STEM = re.compile(r"^(?P<base>.+?)\s*\((?P<number>[0-9]+)\)$")
STATUS_STEM = re.compile(
    r"^(?P<id>[0-9]+)(?P<status>PASS|FAIL)(?P<clock>[0-9]{6})$",
    re.IGNORECASE,
)
DIGITS = re.compile(r"([0-9]+)")
TRACE_STEM = re.compile(r"^(?P<id>.+)__(?P<date>\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.\d{1,9})$")


def filename_parts(path):
    match = NUMBERED_STEM.fullmatch(path.stem)
    base = match.group("base").rstrip() if match else path.stem
    number = int(match.group("number")) if match else 1
    trace = TRACE_STEM.fullmatch(base)
    if trace:
        return trace.group("id"), trace.group("date"), number, True
    status = STATUS_STEM.fullmatch(base)
    if status:
        try:
            datetime.strptime(status.group("clock"), "%H%M%S")
        except ValueError:
            status = None
    if status:
        return status.group("id"), status.group("clock"), number, True
    return base, "", number, False


def natural_key(text):
    return tuple(
        (1, int(part)) if part.isascii() and part.isdigit() else (0, part.casefold())
        for part in DIGITS.split(text)
    )


def filename_key(path):
    base, clock, number, _ = filename_parts(path)
    return natural_key(base), clock, number, natural_key(path.name), path.name.casefold(), path.name


def chronological_order(files, time_key=creation_time):
    # A dátum mindig elsődleges; az azonosító és a sorszám csak holtversenyt bont.
    return sorted(files, key=lambda path: (time_key(path), filename_key(path)))


def header_fields(path):
    with path.open("rb") as stream:
        return stream.readline(16384).rstrip(b"\r\n").split(b",")


def measurement_time(path):
    """A támogatott DCL-fejlécben tárolt mérési idő, helyi idő szerint."""
    fields = header_fields(path)
    if (len(fields) < 7 or not re.fullmatch(rb"[0-9]{8}", fields[5])
            or not re.fullmatch(rb"[0-9]{6}", fields[6])):
        raise ValueError(f"Nem felismerhető mérési dátum: {path.name}")
    try:
        return datetime.strptime((fields[5] + fields[6]).decode("ascii"),
                                 "%Y%m%d%H%M%S")
    except ValueError as error:
        raise ValueError(f"Érvénytelen mérési dátum: {path.name}") from error


def header_id(path):
    """Az ismert DCL-fejléc azonosítója, ha olvasható és felismerhető."""
    fields = header_fields(path)
    if (len(fields) < 7 or fields[0].upper() not in (b"PASS", b"FAIL")
            or not re.fullmatch(rb"[0-9]{8}", fields[5])
            or not re.fullmatch(rb"[0-9]{6}", fields[6])):
        return None
    try:
        return fields[4].decode("ascii").strip() or None
    except UnicodeDecodeError:
        return None


def filename_time(path):
    """Original measurement timestamp in ID__YYYY-MM-DD_HH-MM-SS.fraction.dcl."""
    match = TRACE_STEM.fullmatch(path.stem)
    if not match:
        raise ValueError(f"Nincs teljes fájlnév-időbélyeg: {path.name}")
    stamp, fraction = match.group("date").split(".")
    # Validate calendar/time fields and keep all nine fractional digits.
    datetime.strptime(stamp, "%Y-%m-%d_%H-%M-%S")
    return stamp + "." + fraction.ljust(9, "0")


def time_keys():
    return {"header": measurement_time, "mtime": lambda p: p.stat().st_mtime_ns,
            "creation": creation_time, "filename": filename_time}


def choose_time_source(files):
    # Offer filename time only when EVERY file has a valid full timestamp.
    available = {}
    for source in ("header", "filename"):
        try:
            available[source] = bool(files) and all(
                time_keys()[source](p) is not None for p in files)
        except (OSError, ValueError):
            available[source] = False
    default = "4" if available["filename"] else "3" if available["header"] else "1"
    print("\nDátumforrás (elsődleges rendezési kulcs):")
    print("   1 - Windows létrehozási idő")
    print("   2 - Fájl módosítási idő (ZIP-ből kibontva is hasznos)")
    print("   3 - DCL-fejléc mérési idő" + ("" if available["header"] else " (nem elérhető minden fájlnál)"))
    print("   4 - Fájlnév mérési idő (ID__ÉÉÉÉ-HH-NN_óó-pp-mm.törtmásodperc.dcl)"
          + (" [ajánlott Excel exporthoz]" if available["filename"] else " (nem elérhető minden fájlnál)"))
    options = {"1": "creation", "2": "mtime"}
    if available["header"]:
        options["3"] = "header"
    if available["filename"]:
        options["4"] = "filename"
    while True:
        answer = input(f"Válassz dátumforrást [Enter = {default}]: ").strip() or default
        if answer in options:
            return options[answer]
        print("Hibás vagy nem elérhető választás.")


def choose_time_key(files):
    return time_keys()[choose_time_source(files)]


def product_count(files):
    count, remainder = divmod(len(files), MEASUREMENTS_PER_PRODUCT)
    if not files:
        raise ValueError("Nem található DCL-fájl a munkakönyvtárban.")
    if remainder:
        raise ValueError(
            f"A fájlok száma ({len(files)}) nem osztható "
            f"{MEASUREMENTS_PER_PRODUCT}-zel. Ellenőrizd a méréseket."
        )
    if not 1 <= count <= MAX_PRODUCTS:
        raise ValueError(f"A termékek száma csak 1–{MAX_PRODUCTS} lehet (most: {count}).")
    return count


def make_plan(root, files, mode):
    count = product_count(files)
    if mode not in (1, 2):
        raise ValueError("Érvénytelen mód.")
    return [
        (source, root / str(
            index // MEASUREMENTS_PER_PRODUCT + 1
            if mode == 1 else index % count + 1
        ) / source.name)
        for index, source in enumerate(files)
    ]


def identify_groups(files):
    """Teljes névazonosító-csoportok, vagy None, ha nincs elég bizonyíték.

    Ismert, de hiányos azonosítók esetén nem engedünk csendben kevert
    termékcsoportokat létrehozni.
    """
    count = product_count(files)
    groups = defaultdict(list)
    explicit = False
    for path in files:
        base, _, _, status = filename_parts(path)
        groups[base.casefold()].append(path)
        explicit |= status

    complete = len(groups) == count and all(
        len(group) == MEASUREMENTS_PER_PRODUCT for group in groups.values()
    )
    repeated = sum(len(group) > 1 for group in groups.values())
    # Egyetlen közös generikus alapnév (pl. meres (1)..(100)) önmagában
    # nem termékazonosító. Több ismétlődő alapnév már figyelmeztető jel.
    confirmed = explicit or repeated >= 2
    for base, group in groups.items():
        for path in group:
            actual = header_id(path)
            _, _, _, status = filename_parts(path)
            if actual is not None and actual.casefold() == base and len(group) > 1:
                confirmed = True
            if (actual is not None and actual.casefold() != base
                    and (status or (base.isascii() and base.isdigit()
                                    and len(group) > 1))):
                raise ValueError(
                    f"A fájlnév és a DCL-fejléc azonosítója eltér: {path.name} "
                    f"(fejléc: {actual})."
                )
    if complete:
        return dict(groups)
    if confirmed:
        details = ", ".join(f"{base}: {len(group)}" for base, group in groups.items())
        raise ValueError(
            "A felismert azonosítók nem alkotnak teljes, 10 méréses "
            f"termékcsoportokat. Ellenőrizd a fájlokat: {details}"
        )
    return None


def make_id_plan(root, files, groups=None):
    if groups is None:
        groups = identify_groups(files)
    if groups is None:
        return None
    # A csoportok az első mérésük időrendjében kapnak mappaszámot.
    folders = {base: str(index) for index, base in enumerate(groups, 1)}
    return [(path, root / folders[filename_parts(path)[0].casefold()] / path.name)
            for path in files]


def mixed_folders(plan, groups):
    ids_by_path = {path: base for base, paths in groups.items() for path in paths}
    by_folder = defaultdict(set)
    for source, target in plan:
        by_folder[target.parent].add(ids_by_path[source])
    return {folder: ids for folder, ids in by_folder.items() if len(ids) != 1}


def select_plan(root, files, groups):
    """A felhasználó mindig választ módot; az ID-k nem írják felül csendben."""
    while True:
        mode = choose_mode()
        if mode is None:
            return None
        plan = make_plan(root, files, mode)
        if groups is None:
            print("\nNem található teljes, megbízható névazonosító-csoport.")
            print("A választott mód a dátum és fájlnév szerinti sorrendet használja.")
            return plan
        mixed = mixed_folders(plan, groups)
        if not mixed:
            print("\nA választott sorrendet a fájlnév-azonosítók is igazolják.")
            return plan
        print(f"\nFIGYELEM: a választott mód {len(mixed)}/{len(groups)} "
              "célmappában különböző termékazonosítókat keverne.")
        print("Lehetséges ok: eltérő körsorrend, megszakítás vagy párhuzamos mérés.")
        print("   I - csoportosítás azonosító szerint (a sorrend felülbírálása)")
        print("   M - másik mérési mód választása")
        print("   Enter - megszakítás, fájlmozgatás nélkül")
        while True:
            answer = input("Választás [I/M/Enter]: ").strip().casefold()
            if answer == "i":
                return make_id_plan(root, files, groups)
            if answer == "m":
                break
            if not answer:
                return None
            print("Hibás választás.")


def validate_plan(plan):
    # Do not mix new measurements with any existing output data.
    for folder in {target.parent for _, target in plan}:
        if folder.is_symlink() or getattr(folder, "is_junction", lambda: False)():
            raise ValueError(f"A célmappa hivatkozás: {folder}")
        if folder.exists() and (not folder.is_dir() or any(folder.iterdir())):
            raise ValueError(f"A célmappa nem üres, vagy nem mappa: {folder}")
    for source, target in plan:
        if source.is_symlink() or not source.is_file():
            raise ValueError(f"A forrásfájl nem érhető el: {source}")
        if target.exists() or target.is_symlink():
            raise ValueError(f"A célfájl már létezik: {target}")


def move_plan(plan):
    validate_plan(plan)
    created = []
    moved = []
    try:
        for folder in sorted({target.parent for _, target in plan}):
            if not folder.exists():
                folder.mkdir()
                created.append(folder)
        for source, target in plan:
            if target.exists() or target.is_symlink():
                raise FileExistsError(str(target))
            # On Windows rename refuses to overwrite an existing target.
            source.rename(target)
            moved.append((source, target))
    except (OSError, KeyboardInterrupt) as error:
        failures = []
        for source, target in reversed(moved):
            try:
                if source.exists() or source.is_symlink():
                    raise FileExistsError(str(source))
                target.rename(source)
            except OSError as rollback_error:
                failures.append(f"{target} -> {source}: {rollback_error}")
        for folder in reversed(created):
            try:
                folder.rmdir()
            except OSError:
                pass
        if failures:
            raise RuntimeError(
                f"A mozgatás megszakadt: {error}\n"
                "A következő fájlok visszahelyezése sikertelen:\n"
                + "\n".join(failures)
            ) from error
        raise RuntimeError(
            f"A mozgatás megszakadt: {error}. "
            "Az addig áthelyezett fájlok visszakerültek."
        ) from error


def choose_mode():
    print("\n1. mód – termékenkénti / növekvő sorrend (incrementing):")
    print("   T1_M1, T1_M2, ..., T1_M10, T2_M1, T2_M2, ...")
    print("\n2. mód – körönkénti sorrend (round-robin / round table):")
    print("   T1_M1, T2_M1, ..., Tn_M1, T1_M2, T2_M2, ...")
    while True:
        answer = input("\nVálassz módot (1 vagy 2, Enter = megszakítás): ").strip()
        if answer in ("1", "2"):
            return int(answer)
        if not answer:
            return None
        print("Hibás választás. Csak 1 vagy 2 adható meg.")


def show_plan(plan, groups):
    by_folder = defaultdict(list)
    for source, target in plan:
        by_folder[target.parent].append(source)
    print("\nTervezett csoportosítás:")
    for folder in sorted(by_folder, key=lambda p: int(p.name)):
        paths = by_folder[folder]
        id_text = f" | ID: {filename_parts(paths[0])[0]}" if groups is not None else ""
        print(f"   {folder.name}. mappa: {len(paths)} fájl{id_text}")
        print(f"      Első: {paths[0].name}")
        print(f"      Utolsó: {paths[-1].name}")


def rr_groups(files, time_key):
    groups = defaultdict(list)
    for path in files:
        base, _, _, explicit = filename_parts(path)
        actual = header_id(path)
        if actual is not None and actual.casefold() != base.casefold():
            raise ValueError(f"Eltérő fájlnév/fejléc ID: {path.name} ({actual})")
        groups[base.casefold()].append(path)
    return {base: chronological_order(groups[base], time_key)
            for base in sorted(groups, key=natural_key)}


def print_counts(groups):
    print("\nMérések azonosítónként (elvárt: 10):")
    for i, (base, paths) in enumerate(groups.items(), 1):
        print(f"{i:2}. {base:24} {len(paths):3} ({len(paths)-10:+d})")


def numbers(prompt, maximum, expected):
    while True:
        answer = input(prompt).strip()
        if answer.casefold() in ("q", "quit"):
            raise ValueError("Megszakítva; nincs másolás.")
        try:
            values = [int(x) for x in re.split(r"[,;\s]+", answer) if x]
            if len(values) == expected and len(set(values)) == expected and all(1 <= x <= maximum for x in values):
                return sorted(values)
        except ValueError:
            pass
        print(f"Pontosan {expected} különböző sorszámot adj meg (1–{maximum}), vagy Q.")


def print_runs(base, paths, time_key):
    print(f"\nID: {base}")
    for i, path in enumerate(paths, 1):
        print(f" {i:2}. {path.name} | {time_key(path)}")


def resolve_rounds(groups, time_key, interactive):
    """Select study parts/runs explicitly and keep all surplus files for archiving."""
    print_counts(groups)
    irregular = len(groups) != 10 or any(len(g) != 10 for g in groups.values())
    if len(groups) < 10:
        raise ValueError("Kevesebb mint 10 fizikai termék; a kiválasztott vizsgálati tervhez 10 szükséges.")
    if irregular and not interactive:
        raise ValueError("Eltérő darabszám. Interaktív feloldás: --check --resolve (előnézet), vagy normál futtatás.")
    selected = list(groups)
    extras = []
    if len(selected) > 10:
        removed = numbers(f"Extra mappába kerülő {len(selected)-10} termék sorszáma (nem törlés; Q = kilépés): ", len(selected), len(selected)-10)
        rejected = [selected[i-1] for i in removed]
        for part, base in enumerate(rejected, MAX_PRODUCTS+1):
            extras.extend((path, base, "PART_EXCLUDED_BY_USER", part) for path in groups[base])
        selected = [base for base in selected if base not in rejected]
    assignments = {}
    for part, base in enumerate(selected, 1):
        print(f"\nR&R termékhely: {part} | ID: {base}")
        paths = groups[base]
        if len(paths) > 10:
            print_runs(base, paths, time_key)
            removed = numbers(f"Extra mappába kerülő {len(paths)-10} mérés sorszáma (Q = kilépés): ", len(paths), len(paths)-10)
            extras.extend((path, base, "EXTRA_RUN_EXCLUDED_BY_USER", part) for i,path in enumerate(paths,1) if i in removed)
            paths = [path for i,path in enumerate(paths,1) if i not in removed]
        keys = [time_key(path) for path in paths]
        if len(set(keys)) != len(keys):
            raise ValueError(f"Azonos mérési idő: {base}; válassz pontosabb időforrást.")
        missing = []
        if len(paths) < 10:
            print_runs(base, paths, time_key)
            print("1–3=A1–A3, 4–6=B1–B3, 7–9=C1–C3, 10=kiegészítő mérési kör.")
            print("A hiány helye nem következtethető ki a darabszámból. Ellenőrizd a tényleges mérési sorrendet.")
            missing = numbers(f"Melyik {10-len(paths)} kör hiányzik? (1–10, Q = kilépés): ",10,10-len(paths))
        # All surviving runs keep chronological order; holes are explicit.
        iterator = iter(paths)
        assignments[base] = {r: None if r in missing else next(iterator) for r in range(1,11)}
    return selected, assignments, extras


def rr_repetition_plan(root, files, time_key, interactive=False):
    groups = rr_groups(files, time_key)
    selected, assignments, extras = resolve_rounds(groups, time_key, interactive)
    plan=[]
    for repeat in range(1,11):
        for part,base in enumerate(selected,1):
            path = assignments[base][repeat]
            plan.append((path, root/str(repeat)/f"{part:02d}.dcl", base, repeat, part))
    extra_plan = [(path, root / "extra" / str(part) / path.name, base, reason, part)
                  for path, base, reason, part in extras]
    return plan, extra_plan


def rr_main(argv):
    p=argparse.ArgumentParser(description="R&R 10×10 körmappák, eredeti fájlok megtartásával. Régi termék szerinti mód: --legacy-product-layout (Windows).")
    p.add_argument("--rr-layout",action="store_true",help="R&R round layout (default)")
    p.add_argument("--root",type=Path,default=(Path(sys.executable) if getattr(sys,"frozen",False) else Path(__file__)).resolve().parent)
    p.add_argument("--output",type=Path)
    p.add_argument("--time-source",choices=("auto","header","mtime","creation","filename"),default=None,
                   help="Időforrás; argumentum nélkül interaktív választás (ellenőrzéskor auto).")
    p.add_argument("--check",action="store_true")
    p.add_argument("--resolve",action="store_true",help="Darabszámeltérés interaktív kezelése --check módban is.")
    p.add_argument("--no-pause",action="store_true")
    a=p.parse_args(argv)
    source=a.root.resolve(); output=a.output.resolve() if a.output else source/"rr_rounds"
    if output==source or output.exists():
        raise ValueError("Új, még nem létező célmappa szükséges.")
    files=discover(source)
    if not files:
        raise ValueError("Nem található DCL-fájl a munkakönyvtárban.")
    if a.time_source is None:
        a.time_source = "auto" if a.check or a.no_pause else choose_time_source(files)
    if a.time_source=="auto":
        if files and all(TRACE_STEM.fullmatch(f.stem) for f in files):
            a.time_source="filename"
        else:
            try:
                for f in files: measurement_time(f)
                a.time_source="header"
            except (OSError,ValueError):
                raise ValueError("Nincs igazolt beágyazott mérési idő. Válassz explicit --time-source mtime vagy creation módot, és ellenőrizd a körök sorrendjét.")
    print(f"Dátumforrás: {a.time_source}")
    key=time_keys()[a.time_source]
    interactive = a.resolve or (not a.check and not a.no_pause)
    plan, extra_plan = rr_repetition_plan(output,files,key,interactive)
    # Each source must appear exactly once in the study or the surplus archive.
    planned_sources = [row[0] for row in plan if row[0] is not None] + [row[0] for row in extra_plan]
    if len(planned_sources) != len(files) or set(planned_sources) != set(files):
        raise ValueError("A terv nem tartalmaz minden forrásfájlt pontosan egyszer.")
    targets = [row[1] for row in plan] + [row[1] for row in extra_plan]
    if len({str(t).casefold() for t in targets}) != len(targets):
        raise ValueError("Ismétlődő célfájlnév a tervben.")
    print("R&R: 1–3=A, 4–6=B, 7–9=C; 10=kiegészítő mérési kör. Az extra/ mappa nem része a vizsgálatnak. Fájlsorrend minden mappában: 01..10 azonos termékek.")
    for src,dst,base,repeat,part in plan:
        print(f"{src.name if src else 'HIÁNYZIK'} -> {dst.relative_to(output)} | ID={base}")
    missing = [row for row in plan if row[0] is None]
    included = len(plan)-len(missing)
    primary_missing = sum(row[3] <= 9 for row in missing)
    print(f"\nForrás: {len(files)} | kiválasztott: {included} | extra mappába: {len(extra_plan)} | üres hely: {len(missing)}")
    if missing:
        print(f"FIGYELEM: {primary_missing} hiányzó MSA4 hely. Hiányos import csak ellenőrzésre, rrmain.py --allow-incomplete használatával.")
    for path,dst,base,reason,part in extra_plan:
        print(f"EXTRA: {path.name} -> {dst.relative_to(output)} | ID={base} | {reason}")
    if a.check: return 0
    if input("Igazolt az ID, kizárás, hiány és operátor-/ismétlési sorrend? Másolás indulhat? [I/N]: ").strip().casefold() not in ("i","y","yes"): return 0
    output.mkdir(parents=True,exist_ok=False)
    try:
        for repeat in range(1,11):
            (output/str(repeat)).mkdir()
        (output/"extra").mkdir()
        for folder in {row[1].parent for row in extra_plan}:
            folder.mkdir()
        for src,dst,base,repeat,part in plan:
            if src is None:
                continue
            with dst.open("xb") as out,src.open("rb") as inp: shutil.copyfileobj(inp,out)
        for src,dst,base,reason,part in extra_plan:
            with dst.open("xb") as out,src.open("rb") as inp: shutil.copyfileobj(inp,out)
        with (output/"rr_grouping_manifest.csv").open("x",encoding="utf-8-sig",newline="") as out:
            writer=csv.writer(out);writer.writerow(["folder","part_slot","part_id","original_file","output_file","operator_round","status"])
            for src,dst,base,repeat,part in plan:
                writer.writerow([repeat,part,base,src.name if src else "",dst.relative_to(output).as_posix(),f"{chr(65+(repeat-1)//3)}{(repeat-1)%3+1}" if repeat<10 else "EXTRA", "INCLUDED" if src else "MISSING"])
        with (output/"rr_exclusions.csv").open("x",encoding="utf-8-sig",newline="") as out:
            writer=csv.writer(out);writer.writerow(["part_id","original_file","reason","part_slot","output_file"])
            for src,dst,base,reason,part in extra_plan:
                writer.writerow([base,src.name,reason,part,dst.relative_to(output).as_posix()])
    except BaseException:
        shutil.rmtree(output);raise
    print(f"{included} R&R + {len(extra_plan)} extra DCL másolva: {output}; eredeti fájlok érintetlenek.")
    return 0


def main():
    root = (Path(sys.executable) if getattr(sys, "frozen", False)
            else Path(__file__)).resolve().parent
    print("=" * 60)
    print("DCL GROUPER – legacy termék szerinti mappák")
    print("FIGYELEM: ez NEM az R&R builder körönkénti bemenete. Használd a --rr-layout módot R&R-hez.")
    print("=" * 60)
    print(f"Munkakönyvtár: {root}")
    try:
        if sys.platform != "win32":
            raise RuntimeError("Ez a program Windowsra készült.")
        files = discover(root)
        count = product_count(files)
        print(f"Talált DCL-fájlok: {len(files)}")
        print(f"Termékek / létrehozandó mappák: {count}")
        print(f"Mérések termékenként: {MEASUREMENTS_PER_PRODUCT}")
        time_key = choose_time_key(files)
        files = chronological_order(files, time_key)
        groups = identify_groups(files)
        if groups is not None:
            print(f"Felismert teljes termékazonosító-csoportok: {len(groups)}")
        plan = select_plan(root, files, groups)
        if plan is None:
            print("Megszakítva. Nem történt fájlmozgatás.")
            return 0
        validate_plan(plan)
        show_plan(plan, groups)
        if input("\nIndulhat a fájlok mozgatása? [I/N, Enter = N]: ").strip().casefold() != "i":
            print("Megszakítva. Nem történt fájlmozgatás.")
            return 0
        move_plan(plan)
        for source, target in plan:
            print(f"{source.name} -> {target.parent.name}. mappa")
        print(f"\nKész: {len(plan)} fájl, {count} mappa.")
        return 0
    except (OSError, ValueError, RuntimeError, KeyboardInterrupt, EOFError) as error:
        print(f"\nHIBA: {error}")
        return 1


if __name__ == "__main__":
    try:
        result = main() if "--legacy-product-layout" in sys.argv else rr_main(sys.argv[1:])
    except (OSError, ValueError, RuntimeError, EOFError, KeyboardInterrupt) as exc:
        print(f"HIBA: {exc}", file=sys.stderr)
        result=1
    try:
        if "--no-pause" not in sys.argv:
            input("\nNyomj Entert a kilépéshez...")
    except (EOFError, KeyboardInterrupt):
        pass
    sys.exit(result)

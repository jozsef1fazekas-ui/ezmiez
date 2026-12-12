"""DCL-fájlok termékenkénti csoportosítása Windows alatt."""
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
        return stream.readline(16384).split(b",")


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


def choose_time_key(files):
    # Egy futáson belül mindig egyetlen dátumforrást használunk.
    try:
        embedded = {path: measurement_time(path) for path in files}
    except (OSError, ValueError):
        embedded = None
    default = "3" if embedded is not None else "1"
    print("\nDátumforrás (elsődleges rendezési kulcs):")
    print("   1 - Windows létrehozási idő")
    print("   2 - Fájl módosítási idő (ZIP-ből kibontva is hasznos)")
    if embedded is not None:
        print("   3 - DCL-fejléc mérési idő (ajánlott, kibontástól független)")
    else:
        print("   A DCL-fejléc dátuma nem minden fájlban felismerhető.")
    while True:
        answer = input(f"Válassz dátumforrást [Enter = {default}]: ").strip() or default
        if answer == "1":
            return creation_time
        if answer == "2":
            return lambda path: path.stat().st_mtime_ns
        if answer == "3" and embedded is not None:
            return embedded.__getitem__
        print("Hibás választás.")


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


def rr_repetition_plan(root, files, time_key):
    """Map ten physical part IDs to 10 rounds in a fixed filename order.

    Round 1..9 = A1,A2,A3,B1,B2,B3,C1,C2,C3; round 10 = extra.
    Actual operator/repetition order must be confirmed from study records.
    """
    if len(files)!=100:
        raise ValueError("R&R builderhez pontosan 100 DCL szükséges (10 termék × 10 kör).")
    ordered=chronological_order(files,time_key)
    groups=identify_groups(ordered)
    if groups is None or len(groups)!=10:
        raise ValueError("Nincs 10 igazolt termékazonosító-csoport; R&R sorrend nem következtethető ki.")
    plan=[]
    for part,base in enumerate(sorted(groups,key=natural_key),1):
        runs=chronological_order(groups[base],time_key)
        keys=[time_key(p) for p in runs]
        if len(set(keys))!=len(keys):
            raise ValueError(f"Azonos mérési idő: {base}; a körök sorrendje nem igazolható.")
        for repeat,path in enumerate(runs,1):
            plan.append((path,root/str(repeat)/f"{part:02d}.dcl",base,repeat,part))
    return sorted(plan,key=lambda x:(x[3],x[4]))


def rr_main(argv):
    p=argparse.ArgumentParser(description="R&R 10×10 körmappák, eredeti fájlok megtartásával. Régi termék szerinti mód: --legacy-product-layout (Windows).")
    p.add_argument("--rr-layout",action="store_true",help="R&R round layout (default)")
    p.add_argument("--root",type=Path,default=(Path(sys.executable) if getattr(sys,"frozen",False) else Path(__file__)).resolve().parent)
    p.add_argument("--output",type=Path)
    p.add_argument("--time-source",choices=("auto","header","mtime","creation","filename"),default="auto")
    p.add_argument("--check",action="store_true")
    p.add_argument("--no-pause",action="store_true")
    a=p.parse_args(argv)
    source=a.root.resolve(); output=a.output.resolve() if a.output else source/"rr_rounds"
    if output==source or output.exists():
        raise ValueError("Új, még nem létező célmappa szükséges.")
    files=discover(source)
    def filename_time(path):
        m=TRACE_STEM.fullmatch(path.stem)
        if not m: raise ValueError(f"Nincs teljes Tracey időbélyeg: {path.name}")
        # Fixed 9-digit fraction preserves chronology even with ns precision.
        stamp,frac=m.group("date").split(".")
        return stamp+"."+frac.ljust(9,"0")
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
    key={"header":measurement_time,"mtime":lambda x:x.stat().st_mtime_ns,"creation":creation_time,"filename":filename_time}[a.time_source]
    plan=rr_repetition_plan(output,files,key)
    print("R&R: 1–3=A, 4–6=B, 7–9=C; 10=extra. Fájlsorrend minden mappában: 01..10 azonos termékek.")
    for src,dst,base,repeat,part in plan:
        print(f"{src.name} -> {dst.relative_to(output)} | ID={base}")
    if a.check: return 0
    if input("Igazolt az operátor- és ismétlési sorrend? Másolás indulhat? [I/N]: ").strip().casefold() not in ("i","y","yes"): return 0
    output.mkdir(parents=True,exist_ok=False)
    try:
        for src,dst,base,repeat,part in plan:
            dst.parent.mkdir(exist_ok=True)
            with dst.open("xb") as out,src.open("rb") as inp: shutil.copyfileobj(inp,out)
        with (output/"rr_grouping_manifest.csv").open("x",encoding="utf-8-sig",newline="") as out:
            writer=csv.writer(out);writer.writerow(["folder","part_slot","part_id","original_file","output_file","operator_round"])
            for src,dst,base,repeat,part in plan:
                writer.writerow([repeat,part,base,src.name,str(dst.relative_to(output)),f"{chr(65+(repeat-1)//3)}{(repeat-1)%3+1}" if repeat<10 else "EXTRA"])
    except BaseException:
        shutil.rmtree(output);raise
    print(f"100 DCL másolva: {output}; eredeti fájlok érintetlenek.")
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

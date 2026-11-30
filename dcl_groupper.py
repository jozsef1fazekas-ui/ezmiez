"""DCL-fájlok termékenkénti csoportosítása Windows alatt."""
from pathlib import Path
import sys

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


def chronological_order(files, time_key=creation_time):
    dated = sorted((time_key(path), path) for path in files)
    for (first_time, first), (second_time, second) in zip(dated, dated[1:]):
        if first_time == second_time:
            raise ValueError(
                "Azonos létrehozási idő; a mérési sorrend nem állapítható meg:\n"
                f"  {first.name}\n  {second.name}"
            )
    return [path for _, path in dated]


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
    print("\n1. mód – termékenkénti sorrend:")
    print("   T1_M1, T1_M2, ..., T1_M10, T2_M1, T2_M2, ...")
    print("\n2. mód – mérési körönkénti sorrend:")
    print("   T1_M1, T2_M1, ..., Tn_M1, T1_M2, T2_M2, ...")
    while True:
        answer = input("\nVálassz módot (1 vagy 2): ").strip()
        if answer in ("1", "2"):
            return int(answer)
        print("Hibás választás. Csak 1 vagy 2 adható meg.")


def main():
    root = (Path(sys.executable) if getattr(sys, "frozen", False)
            else Path(__file__)).resolve().parent
    print("=" * 60)
    print("DCL GROUPER")
    print("=" * 60)
    print(f"Munkakönyvtár: {root}")
    try:
        if sys.platform != "win32":
            raise RuntimeError("Ez a program Windowsra készült.")
        files = discover(root)
        count = product_count(files)
        files = chronological_order(files)
        print(f"Talált DCL-fájlok: {len(files)}")
        print(f"Termékek / létrehozandó mappák: {count}")
        print(f"Mérések termékenként: {MEASUREMENTS_PER_PRODUCT}")
        mode = choose_mode()
        plan = make_plan(root, files, mode)
        move_plan(plan)
        for source, target in plan:
            print(f"{source.name} -> {target.parent.name}. mappa")
        print(f"\nKész: {len(plan)} fájl, {count} mappa.")
        return 0
    except (OSError, ValueError, RuntimeError, KeyboardInterrupt, EOFError) as error:
        print(f"\nHIBA: {error}")
        return 1


if __name__ == "__main__":
    result = main()
    try:
        input("\nNyomj Entert a kilépéshez...")
    except (EOFError, KeyboardInterrupt):
        pass
    sys.exit(result)

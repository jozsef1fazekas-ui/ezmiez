# Wide / HVCH export – XLSX → DCL

[Főoldal](README.md) · [Cpk](README_CPK.md) · [R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md)

## 1. Mikor használandó?

A [dcl_gen_from_wide(hvch_type)](dcl_gen_from_wide%28hvch_type%29) a horizontális tester-exportot dolgozza fel, nem a függőleges Tracey formátumot. Minden adatforrássor egy DCL mérési futás. A konverter nem rendez R&R-köröket, és nem módosítja a forrásméréseket.

| Mező | Elvárt szerkezet |
| --- | --- |
| 1. sor | Egyedi oszlopnevek |
| B | `Azonosito` – csak számjegyekből álló darabazonosító; a DCL név alapja |
| E | `TestTime` – numerikus Excel dátum/idő |
| A:P | Metaadatok |
| Q-tól | Jellemzőhármasok a fejlécnevek alapján: `<név>_MIN`, `<név>`, `<név>_MAX` |

A három jellemzőoszlopot a program név szerint párosítja, nem egyszerűen három oszloponként. A MIN és MAX abszolút műszaki határ, nem a mintából számolt szélsőérték. A formátum nem általános XLSX importáló: a fejléc, a metaadatszerkezet, a számformátum és az időmező ellenőrzött.

## 2. Beállítás és futtatás

A repository fájlneve jelenleg nem végződik `.py`-ra. Töltsd le a fenti fájlt és mentsd helyben `dcl_from_wide_export_static.py` néven. Python 3.10+ ajánlott, külső Python-csomag nem szükséges.

A fájl elején lévő három változót szerkeszd:

```python
SOURCE_EXCEL = Path(r"C:\Measurements\src.xlsx")
OUTPUT_DIR = Path(r"C:\Measurements\hvch_dcl")
SHEET_NAME = None
```

A repository alapértéke egy konkrét HVCH XLSX a program mellett, kimenete `ROOT / "hvch_dcl"`. A `ROOT` a script, EXE esetén az EXE könyvtára. Többlapos workbook esetén állítsd a `SHEET_NAME` értékét a pontos lapnévre. Nincs `--sheet`, `--input`, `--output` argumentum ennél a statikus változatnál, még ha egy hibaüzenet `--sheet`-re is hivatkozik. A fájlnévnek nem kell `src`-t tartalmaznia; ez a Tracey konverter automatikus keresésének feltétele.

```powershell
python .\dcl_from_wide_export_static.py
# opcionálisan EXE:
python -m PyInstaller --clean --onefile dcl_from_wide_export_static.py
```

A célmappa még nem létezhet. A már meglévő output nem íródik felül. A konverter ellenőrzi a duplikált azonosító/idő párokat, a nem numerikus, hiányzó vagy fordított határokat, a hibás jellemzőhármasokat és a képletet tartalmazó forráscellákat. Értékeket tartalmazó exportot adj meg, ne képletes riportot.

## 3. DCL szerkezet

Példa szemléltető névvel és értékkel:

```text
0, Voltage, 12.02, nom_nom, 11.5, 12.5
```

A `nom_nom` a közös tűréspolitikában abszolút határt jelöl, amennyiben nincs ezt felülíró név/index konfiguráció. A konverter az eredeti Excelben tárolt numerikus szöveget viszi tovább; a státuszt a határokhoz képest képezi, nem eredeti tesztstátuszként olvassa. A fejlécben szerepel a sorozatszám és az idő (másodperc pontossággal). A fájlnév törtmásodpercet is tartalmaz:

```text
123456789012__2026-12-14_09-01-06.000000.dcl
```

A `conversion_manifest.csv` követhetővé teszi az Excel-sor, azonosító, idő és eredményfájl kapcsolatát. A `part_counts.csv` az azonosítónkénti futások számát tartalmazza. Eltérő nyers specifikációk esetén a builder szerkezetellenőrzése később megállhat; a konverter nem egységesíti önkényesen a határokat.

## 4. R&R feldolgozás

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename
```

A fájlnév időbélyegét válaszd (interaktív menü 4.), mert a konverzió és a másolás fájlrendszer-időpontjai nem feltétlenül mérési időpontok. A rendező a tíz fizikai darab tíz körét alakítja ki; a többletek a `rr_rounds/extra/<darabhely>/` mappában maradnak, az eredeti fájlok érintetlenek. Ellenőrizd a manifestet, a valódi operátori sorrendet, és az esetleges hiányzó vagy felesleges köröket. A darabszám nem elég az érvényes vizsgálathoz: tíz mérés között is lehet idegen futás és hiányzó kör.

A [R&R útmutató](README_RANDR.md#3-riport-generálása) leírja a `--allow-incomplete` és `--accept-inferred` használatát. Közbenső hiány esetén a 2026-12-14-én megtekintett GitHub builder még eltolja a darabhelyeket; használj pozíciót megőrző verziót az ilyen adatokhoz. Az első kilenc körben 90 korrekt, valódi mérés szükséges a hagyományos MSA4 számításhoz. A tizedik kör kiegészítő adat; az `extra/` nem a számítás bemenete.

## 5. Egyenlő MIN/MAX értékek

Digitális állapotok, kommunikációs válaszkódok és szoftververziók gyakran egyetlen megengedett értékkel szerepelnek. Ezeket a konverter változtatás nélkül megőrzi. Az R&R builder az egyenlő alsó és felső határokat felülvizsgálandóként jelöli. A `rr_limit_audit.csv` ellenőrzése után, csak szándékos nulla szélességnél használható `--accept-inferred`. Az ilyen jellemzőnél a toleranciaarány nem értelmezhető, és a státuszvizsgálat nem helyettesíthető egy folytonos Gage R&R mutatóval. Ne módosítsd a határt azért, hogy a program elfogadja.

## 6. Cpk feldolgozás

A wide konverter önálló termelési mintákból is előállíthat DCL-t, ekkor külön Cpk adatkönyvtárba írd a fájlokat. A Cpk rekurzívan keres, ezért az R&R nyers, rendezett és többletadatait tartsd másik gyökér alatt. Lásd [Cpk](README_CPK.md).

A dokumentáció a megtekintett statikus forrásváltozathoz készült; nem új konverziós vagy Excel-validálási tanúsítvány.

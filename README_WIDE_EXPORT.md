# Egy sorban van az egész mérés. Hogy lesz ebből DCL?

**Ezmiez 1.0** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Nyisd meg az exportot. Ha a Q oszloptól ilyen hármasokat látsz egymás mellett, hogy `Voltage_MIN`, `Voltage`, `Voltage_MAX`, jó helyen jársz. Ha ugyanannak a darabnak a mérései egymás alatt vannak, nézd meg inkább a [Tracey leírását](README_CPK.md).

## Két cellát rögtön nézz meg

A B2-ben mondjuk `000123` látszik. Kattints rá. Ha a szerkesztőlécen csak `123` van, a nullákat az Excel rajzolta elé. Kérd le szövegként az azonosítót, különben a fájlnévben már hiányozhatnak. Az E2-ben viszont valódi Excel-időpont kell. Attól, hogy egy szöveg dátumnak látszik, még szöveg marad.

| Hely | Követelmény |
| --- | --- |
| 1. sor | Egyedi oszlopfejlécek |
| B | `Azonosito`: számsorozatként megadott darabazonosító |
| E | `TestTime`: numerikus Excel-időbélyeg |
| A:P | Kísérőadatok |
| Q-tól | Jellemzőnként `<név>_MIN`, `<név>`, `<név>_MAX` oszlop |

## Hova írjam az útvonalat?

Nyisd meg a [konvertert](dcl_gen_from_wide%28hvch_type%29.py), és a fájl elején írd át a következő beállításokat. A célmappát hagyd a programra. Ha már létrehoztad, még üresen is útban lesz.

```python
SOURCE_EXCEL = Path(r"C:\Measurements\src.xlsx")
OUTPUT_DIR = Path(r"C:\Measurements\hvch_dcl")
SHEET_NAME = None
```

| Beállítás | Jelentés |
| --- | --- |
| `SOURCE_EXCEL` | A bemeneti XLSX teljes útvonala. |
| `OUTPUT_DIR` | Új kimeneti mappa. Még nem létezhet. |
| `SHEET_NAME` | Több munkalap esetén a kiválasztott lap pontos neve. Egylapos fájlnál `None`. |

Ha több lapod van, a `None` helyére például `"Meres"` kerül, amennyiben tényleg ez a lap neve. Ezt a programot kapcsolók nélkül indítsd a saját mappájából. Az idézőjel a fájlnévben lévő zárójelek miatt kell.

```powershell
python '.\dcl_gen_from_wide(hvch_type).py'
```

Ha EXE-t készítesz belőle, az útvonalak módosítása után építsd újra.

```powershell
python -m PyInstaller --clean --onefile '.\dcl_gen_from_wide(hvch_type).py'
```

## Megállt. Hol keressem a hibát?

- A Q oszloptól végig három oszlop jut minden mérésre? A nevekben a szóközöket is nézd meg.
- Mindhárom helyen szám van? A minimum kisebb vagy egyenlő a maximummal?
- Ugyanahhoz a darabhoz kétszer szerepel pontosan ugyanaz az időpont? Ellenőrizd az eredeti exportot. A mérés idejét ne írd át, hogy átmenjen az ellenőrzésen.

A program kiírás előtt végignézi a bemenetet. Ha írás közben fogyott el a hely vagy megszakadt a hálózat, a félkész mappából ne indíts riportot. Új célmappával próbáld meg ismét.

## Nézz bele az első DCL-be

Ha 12,02 V-ot mértél, és 11,5–12,5 V a megengedett tartomány, ilyen sort keress.

```text
0, Voltage, 12.02, nom_nom, 11.5, 12.5
```

A `nom_nom` miatt a közös alapbeállítás a két számot kész határként olvassa. Ha a riportban mégis százalékként jelennek meg, nézd meg a [tűrésbeállítást](tolerance_config.json). A konverter külön nem kerekít.

Az azonosító és a mérés ideje bekerül a fájlnévbe. A fejléc másodpercig, a fájlnév mikroszekundumig mutatja az időt. A program az Excel 1900-as és 1904-es dátumrendszerét is kezeli.

```text
123456789012__2026-12-14_09-01-06.000000.dcl
```

| Kiegészítő fájl | Ellenőrzési cél |
| --- | --- |
| `conversion_manifest.csv` | Forrássor, azonosító, kezelő, időpont, kimeneti fájlnév, jellemzők száma és határon kívüli mérések száma. További kísérőadatok. |
| `part_counts.csv` | Mérési futások száma az egyes azonosítókhoz. |

## A MIN és MAX is 1. Most mi legyen?

Lehet, hogy ez csak annyit mond, hogy a kapcsolónak bekapcsolva kell lennie. Nézd meg a tesztleírást. Az 1 és 1 maradjon a fájlban. Ebből a két számból nincs használható tűrésszélesség. Ha ugyanerre a lépésre másik fájlban más határ van, a riportkészítő rákérdezhet, mit tegyen.

| Válasz | Jelentés |
| --- | --- |
| `Y` / `I` | Nyers érték megőrzése szövegként, numerikus kiértékelés nélkül. |
| `S` / Enter | Jellemző kihagyása, a pozíció megtartásával. |
| `N` | Megszakítás, az adott meglévő riport felülírása nélkül. |

## Ugyanazt a tíz darabot mértétek többször?

A `part_counts.csv`-ben kezdd. Ha a tíz azonosítóhoz tíz-tíz mérés tartozik, az már jó jel. Az időpontokból önmagukban még nem derül ki, ki volt a műszernél. Vesd össze őket a mérési tervvel.

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename
```

Az első parancs csak ellenőriz. A második után nézd meg, minden körben ugyanaz-e a negyedik darab, majd ellenőrizd a többit is.

| Kör | Szerep |
| --- | --- |
| 1–3 | A operátor |
| 4–6 | B operátor |
| 7–9 | C operátor |
| 10 | Kiegészítő mérési kör |

Ha már eleve körökbe rendezted a fájlokat, a rendezőt nyugodtan hagyd ki. Innen a köröket tartalmazó mappát add meg.

```powershell
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx
```

Az [R&R útmutatóban](README_RANDR.md) megtalálod a két összesítőt és az auditot.

## Különböző gyártási darabokat mértél?

Tedd a gyártási mintákat külön mappába. A példában ez a `CPK\hvch_dcl`. Az R&R köröket tartsd máshol, mert a program az almappákat is végigjárja.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\hvch_dcl" --template .\templates\base_Cpk_configurable_target_HU.xlsx
```

Egy mappába legfeljebb 200 minta, a riportba legfeljebb 1000 jellemző fér. A [Cpk útmutatóban](README_CPK.md) megtalálod a határok és a mintaszám ellenőrzését. A színezés a [sablon](README_TEMPLATES.md) dolga. Csak Excelben változtass rajta.

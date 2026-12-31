# Wide Excel – egy sor, egy panel, jobbra meg a világ összes oszlopa

**Ezmiez rev1.1** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Nyisd meg az exportot. A Q oszloptól `Voltage_MIN`, `Voltage`, `Voltage_MAX`, aztán ugyanez még huszonötször más néven? Akkor ez a Wide.

| Mit látsz? | Mit válassz? |
| --- | --- |
| Egy sor egy teljes mérés, jobbra sorakoznak a MIN, érték, MAX hármasok | **Mért adatok → + Excel • automatikus felismerés** |
| Egy panelnél lefelé kell görgetni a méréseket, a fejlécben SORSZAM, MI, MENNYI szerepel | **Mért adatok → + Excel • automatikus felismerés** |
| Pontosvesszős CSV, a fejlécben ID1, ID2, Measure, Value és a két határ | **CSV-próba → + CSV hozzáadása**. Ez szimuláció. |

## Összekeveri, ha mind a kettőt betallózom?

A **RIPORT KÉSZÍTÉSE** alatt válaszd ki a Cpk-t vagy az R&R-t. Ha hozzáadsz egy Tracey meg egy Wide Excelt, mindkettőt látod, és külön dolgozza fel őket. A **Wide lap (opció)** mezőt hagyd üresen, ha több lapot szeretnél. Indításkor kijelölheted a szükséges lapokat. Mindegyikből külön riport készül.

A CSV-próbának saját listája van. Ha átkattintottál, és eltűnt az Excel, menj vissza a **Mért adatok** gombra. Ott lesz.

## B2 és E2. Ezt a kettőt nézd meg, mielőtt nekiesünk.

B2-ben `000123` van. Kattints bele. Mi van fent a szerkesztőlécen? Ha `123`, akkor a három nullát az Excel csak odarajzolta neked. A fájlnévből már hiányozhatnak. Kérd le a gyári számot szövegként.

E2-ben pont fordítva járhatsz. Ránézésre szép dátum meg időpont, közben meg szöveg az egész. A teszt ideje ide valódi Excel-dátumként és időként kell.

| Hely | Követelmény |
| --- | --- |
| 1. sor | Egyedi oszlopfejlécek |
| B | `Azonosito`: számsorozatként megadott darabazonosító |
| E | `TestTime`: numerikus Excel-időbélyeg |
| A:P | Kísérőadatok |
| Q-tól | Jellemzőnként `<név>_MIN`, `<név>`, `<név>_MAX` oszlop |

## Hova írjam az útvonalat?

Ha az ablakból indítod, tallózd be az Excelt. Ha külön futtatod a [konvertert](dcl_gen_from_wide%28hvch_type%29.py), nyisd meg a fájlt, és az elején írd át az alábbi beállításokat. A célmappát majd ő megcsinálja magának. Ha szorgalomból előre megcsináltad, még üresen is útban lesz.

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

Mértél 12,02 V-ot. Alul 11,5 V a határ, felül 12,5 V. Nyiss meg egy .dcl-t, és keresd meg benne ezt a sort. Igen, itt már tizedespont van.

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

Mi volt a feladat? Hogy be van-e kapcsolva a kapcsoló? Akkor az 1 és 1 akár teljesen jó is lehet. Nézz bele a tesztleírásba. A fájlban hagyd meg mindkét egyest. Azért, hogy legyen miből Cpk-t számolni, ne találjunk ki hozzá tűrést. Ha a következő fájlban ugyanerre a lépésre más határ van, a riportkészítő rákérdezhet, mi legyen vele.

| Válasz | Jelentés |
| --- | --- |
| `Y` / `I` | Nyers érték megőrzése szövegként, numerikus kiértékelés nélkül. |
| `S` / Enter | Jellemző kihagyása, a pozíció megtartásával. |
| `N` | Megszakítás, az adott meglévő riport felülírása nélkül. |

## Ugyanazt a tíz darabot mértétek többször?

Nyisd meg a `part_counts.csv`-t. Tíz gyári szám, mindegyik mellett tíz mérés. Eddig jó. Most jön a kérdés, hogy ki mikor mért. A fájlnévben ott az időpont, az viszont nincs ráírva, mikor adta át A a helyét B-nek. Vedd elő a mérési tervet is.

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

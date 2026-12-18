# Wide / HVCH export – XLSX → DCL

[Főoldal](README.md) · [Cpk](README_CPK.md) · [R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [Kézikönyv](MANUAL.md)

## 1. Mikor használd?

A [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) a vízszintes teszterexport minden nem üres mérési sorából külön DCL-t készít. A forrásfájl változatlan marad. A konverter nem csoportosítja a méréseket, nem számít képességmutatókat, és nem készít Excel-riportot. A függőleges Tracey-export feldolgozásához a [dcl_from_traceymain.py](dcl_from_traceymain.py) használható.

### Bemeneti szerkezet

| Hely | Követelmény |
| --- | --- |
| 1. sor | Egyedi oszlopfejlécek |
| B | `Azonosito`: számsorozatként megadott darabazonosító |
| E | `TestTime`: numerikus Excel-időbélyeg |
| A:P | Kísérőadatok |
| Q-tól | Jellemzőnként `<név>_MIN`, `<név>`, `<név>_MAX` oszlop |

Például egy feszültségmérés három fejléce: `Voltage_MIN`, `Voltage`, `Voltage_MAX`. A párosítás a teljes fejlécnév alapján történik; a mért érték oszlopának helye határozza meg a jellemző sorrendjét a DCL-ben. A MIN/MAX oszlopok műszaki határértékeket jelentenek (LSL/USL), nem a mintából számított minimumot és maximumot.

Az azonosító kezdő nulláit szövegként tárold; a számformátum önmagában nem őrzi meg őket. A méréseket és a határértékeket véges számként add meg. A konverter a forrás munkalapon található képleteket és Excel-hibaértékeket elutasítja. Cpk- és R&R-riportot ne használj wide forrásként.

## 2. Beállítás és futtatás

A fájl neve a jelenlegi repositoryban `dcl_gen_from_wide(hvch_type).py`; átnevezés nem szükséges. A konverterhez Python 3.10 vagy újabb ajánlott; kizárólag a standard könyvtárat használja. A riportkészítők és az auditok külön függőségeit a [főoldal](README.md) ismerteti.

A Python-fájl konfigurációs részében állítsd be például:

```python
SOURCE_EXCEL = Path(r"C:\Measurements\src.xlsx")
OUTPUT_DIR = Path(r"C:\Measurements\hvch_dcl")
SHEET_NAME = None
```

| Beállítás | Jelentés |
| --- | --- |
| `SOURCE_EXCEL` | A bemeneti XLSX teljes útvonala. |
| `OUTPUT_DIR` | Új kimeneti mappa; még nem létezhet. |
| `SHEET_NAME` | Több munkalap esetén a kiválasztott lap pontos neve; egylapos fájlnál `None`. |

A gyári beállítás a program mappájában található konkrét HVCH-exportot keresi, és a `hvch_dcl` almappába írna. A `ROOT` a script, illetve a lefordított EXE könyvtára. Nem szükséges `src` a wide fájl nevében. A konverternek nincs parancssori `--input`, `--output` vagy `--sheet` kapcsolója: a többlapos fájlra vonatkozó `--sheet` hibaüzenet esetén is a `SHEET_NAME` változót kell átírni.

PowerShell, a program könyvtárából:

```powershell
python '.\dcl_gen_from_wide(hvch_type).py'
```

EXE készítése telepített PyInstallerrel:

```powershell
python -m PyInstaller --clean --onefile '.\dcl_gen_from_wide(hvch_type).py'
```

A konverter a teljes bemenetet ellenőrzi a kiírás előtt. Hibás vagy hiányos jellemzőhármas, nem numerikus adat, fordított határ, illetve ismétlődő azonosító–időbélyeg pár esetén leáll. A korábbi kimeneti könyvtárat nem írja felül. Fájlrendszerhiba miatt maradhat félkész kimenet: ilyenkor ne folytasd azzal a riportkészítést.

## 3. Milyen DCL-fájlok készülnek?

Szemléltető DCL-mérési rekord:

```text
0, Voltage, 12.02, nom_nom, 11.5, 12.5
```

A konverter az Excelből kiolvasott számreprezentációkat továbbítja külön kerekítés nélkül. A `nom_nom` az abszolút határok jelölése, amelyet az explicit közös tűréskonfiguráció felülbírálhat. A mérési státusz `0`, ha LSL ≤ mérés ≤ USL; egyébként `1`. A teljes DCL fejlécének `PASS`/`FAIL` értéke ezekből származik, nem a berendezés eredeti minősítésének másolata.

Példa az azonosítót és a mérési időt tartalmazó fájlnévre:

```text
123456789012__2026-12-14_09-01-06.000000.dcl
```

A DCL fejlécében a mérési idő másodperces, a fájlnévben mikroszekundumos felbontású. A konverter az Excel 1900-as és 1904-es dátumrendszerét kezeli.

| Kiegészítő fájl | Ellenőrzési cél |
| --- | --- |
| `conversion_manifest.csv` | Forrássor, azonosító, kezelő, időpont, kimeneti fájlnév, jellemzők száma és határon kívüli mérések száma; további kísérőadatok. |
| `part_counts.csv` | Mérési futások száma az egyes azonosítókhoz. |

A konzol jelzi a specifikációs összeállítások, a nulla szélességű tűréssel érintett jellemzők és a kezelői futások számát. A 10 darab × 10 futás mintától eltérő készlet figyelmeztetést eredményez, nem automatikus törlést, pótlást vagy csoportosítást.

## 4. R&R feldolgozás és sablonválasztás

A DCL-ekből először a [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) segítségével alakítsd ki a mérési köröket. A wide fájlnevek megőrzik a mérési időt; ehhez a `filename` dátumforrást (menüben 4) használd, ne a konvertáláskor vagy másoláskor keletkező fájlrendszer-időt.

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename
```

Az első parancs ellenőrző futás, nem hozza létre a rendezett DCL-eket. A második futásban az eltérésekkel kapcsolatos döntéseket ismét meg kell adni. A rendezett fájlok alapértelmezett helye `hvch_dcl/rr_rounds`; a `--output` más, még nem létező célkönyvtárat jelölhet ki. Az eredeti DCL-ek megmaradnak; a kizárt futások az `extra/<darabhely>/` könyvtárba kerülnek.

| Kör | Szerep |
| --- | --- |
| 1–3 | A operátor |
| 4–6 | B operátor |
| 7–9 | C operátor |
| 10 | Kiegészítő mérési kör |

Az egyes körökben a `01.dcl`–`10.dcl` azonos fizikai darabokhoz tartozzon. Az időrend önmagában nem bizonyítja az operátori hozzárendelés helyességét; vesd össze a tényleges mérési tervvel, a `conversion_manifest.csv`, `rr_grouping_manifest.csv` és `rr_exclusions.csv` adataival.

Az `rrmain.py` megőrzi a számozott darabhelyeket akkor is, ha egy fájl hiányzik. A `--allow-incomplete` csak a hiányos adatok megjelenítését teszi lehetővé: a teljes MSA4 vizsgálathoz 90 valós, a terv szerinti mérés szükséges. Ha a 10. kör hiányzik, külön ellenőrizd a 100 mérést igénylő legacy eredményeket.

### R&R-sablonok

| Fájl | Nyelv és grafikonmód |
| --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN, mért szórásból számított 6σ |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU, mért szórásból számított 6σ |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN, beállítható cél-Cpk |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU, beállítható cél-Cpk |

Mindegyik MSA4 és EMP felépítésű; a frissített sablonokban a `FICHIER DE MESU!D281` alapértéke `A2/D3/D4`, a másik mód `3 sigma`. A konverterhez nem kell BASE fájl. A generátor tölti be a nyers értékeket a `FICHIER DE MESU` lapra.

```powershell
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx
```

A `--check` nem igényel sablont; a generáláskor a `--template` elhagyása választómenüt jelenít meg. A mérési terv, indítás és az EMP-beállítások részletei: [R&R útmutató](README_RANDR.md).

## 5. Mi történik, ha a MIN és a MAX egyenlő?

A számmal kódolt digitális állapotokhoz tartozhat egyetlen megengedett érték. Az ilyen specifikációt a konverter megőrzi: $TW=USL-LSL=0$. Az egyenlő határok nem teszik érvényessé a tűrésmezővel osztó képességmutatókat. A tűréstől független MSA4/EMP eredmények a megfelelő mérési terv esetén továbbra is értékelhetők. A külön, jóváhagyott pozitív EMP-tűrésmező más számítási alap, nem az eredeti terméktűrés módosítása.

A riportkészítők alapbeállításban megtartják a nulla szélességű határokat, jelzik őket a `cpk_limit_audit.csv` vagy az `rr_limit_audit.csv` fájlban, és nem igényelnek emiatt `--accept-inferred` kapcsolót. A `--strict-limits` szigorúbb ellenőrzésre szolgál; a két kapcsoló együtt nem használható. A BASE fájlban a nem értékelhető mérés vizuális jelzése szürke lehet. Ez különbözik a konverter határok alapján meghatározott DCL-státuszától.

### Eltérő vagy hibás specifikációk

A wide konverter soronként a saját MIN/MAX értékeket továbbítja; a hiányzó vagy fordított határ azonban bemeneti hiba. Az eltérő, de önmagukban érvényes specifikációk később külön felülvizsgálatra kerülhetnek a generátorban. Az egymásnak megfelelő DCL-jellemzők specifikációs eltérésére az alapértelmezett `--characteristic-mismatch ask` mód döntést kér:

| Válasz | Jelentés |
| --- | --- |
| `Y` / `I` | Nyers érték megőrzése szövegként, numerikus kiértékelés nélkül. |
| `S` / Enter | Jellemző kihagyása, a pozíció megtartásával. |
| `N` | Megszakítás, az adott meglévő riport felülírása nélkül. |

Az `include` és `skip` mód automatikusan választ. Az `--ignore-gravir-identifier` csak az erre felismert azonosítók külön kezelésére szolgál. A wide konverter számszerű mérési értéket vár, ezért ez a kapcsoló jellemzően más DCL-forrásoknál hasznos. A döntéseket a `cpk_mismatch_audit.csv` vagy az `rr_mismatch_audit.csv` dokumentálja. A jellemzőnév, sorrend, darabszám és mértékegység szerkezeti egyezését is ellenőrizni kell.

Ne igazítsd a műszaki határokat vagy a tényleges mérési eredményeket a kívánt Cpk/GRR minősítéshez. Hibás forrásadat esetén az eredeti, visszakövethető adat alapján javíts, vagy végezz új mérést.

## 6. Cpk feldolgozás és sablonválasztás

Cpk-hoz önálló, a gyártást reprezentáló darabok exportját használd. A kimeneti mappa például `C:\Measurements\CPK\hvch_dcl`. A `cpkmain.py` rekurzívan keres DCL-eket, ezért az ismételt R&R-mérések, körmappák és kizárt futások ne kerüljenek a Cpk gyökér alá.

| Fájl | Változat |
| --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | EN, 6σ; fix 1,67-es minősítési küszöb |
| `base_Cpk_configurable_target_EN.xlsx` | EN, állítható cél-Cpk |
| `base_Cpk_configurable_target_HU.xlsx` | HU, állítható cél-Cpk |

A sablonok adatlapja `trial5`, a grafikonlap `Characteristic chart`. A generátor az adatlapot átnevezheti. A két konfigurálható BASE-ban a minősítés a `Characteristic chart!B8` célértékét követi. Az angol konfigurálható sablon korábbi, ezzel ütköző fix szabályait a frissített változat nem tartalmazza.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\hvch_dcl" --template .\templates\base_Cpk_configurable_target_HU.xlsx
```

A két riportkészítő a közös sablonkönyvtárban, a program saját könyvtárában, majd a `templates/` almappában keres. A `--template-dir` segítségével más közös könyvtár adható meg. A `--root` mindig a mérési bemenet helye. A hálózati alapértelmezés és a teljes keresési sorrend a [sablonútmutatóban](README_TEMPLATES.md) található.

### Feltételes formázás és kapacitás

A frissített rendszerben a feltételes formázás szabályait, képleteit, színeit, prioritását és alkalmazási tartományait kizárólag az Excel BASE fájlok kezelik. A Python-generátorok nem hozzák létre, nem törlik és nem méretezik át ezeket a szabályokat. A normál cellastílusok és a számítási blokkok kezelése ettől külön feladat. A wide konverter sem hoz létre Excel-formázást.

| Riport | Kapacitás / formázási lefedettség |
| --- | --- |
| Cpk | Legfeljebb 1000 jellemző, mappánként 200 minta; `B5:B1004`, `C5:E1004`, `Q5:HH1004` |
| R&R | Dinamikusan bővülő számítási elrendezés; a korábban rövidebb feltételes formázási tartományok 1000 jellemzőig előre definiáltak. |

Az R&R rövidebb tartományainak pontos listája a [sablonútmutatóban](README_TEMPLATES.md) található. 1000 felett a szükséges formázási tartományokat Excelben bővítsd; ez nem új számítási határ. A wide konverternek nincs a Cpk-riportkészítőével azonos 1000/200 kapacitáskorlátja.

A frissített `cpkmain.py`, `rrmain.py`, `rr_layout.py` és a hét frissített BASE fájl együtt telepítendő. Régebbi BASE használatakor a generátor nem fogja pótolni a rövid formázási tartományokat.

## 7. Ellenőrzés a felhasználás előtt

A DCL-eket és az ellenőrző CSV-ket vesd össze az eredeti exporttal: azonosító, időrend, kezelő, mértékegység, nyers érték és műszaki határ. A riportot nyisd meg Excelben, számoltasd újra, mentsd, majd ellenőrizd a grafikonokat, a minősítéseket és a nyomtatási képet. A cella színe önmagában nem statisztikai bizonyíték.

### R&R: mutatónkénti audit és intézkedési terv

A frissített [rr_measurement_audit.py](rr_measurement_audit.py) az eredeti riportot csak olvassa. A nyers adatokból újraszámított mutatókat és a rendelkezésre álló mentett Excel-értékeket ellenőrzi; hiányzó képlet-cache esetén a teljes Excel-egyezés nem igazolható. A jelzésekhez intézkedési javaslatot ad, amely elfogadható, elhalasztható vagy saját intézkedéssel helyettesíthető. Nem módosítja a méréseket, határértékeket, képleteket vagy feltételes formázást.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx"
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx" --non-interactive
```

Az útvonal példa; add meg a tényleges riportot. Az alapértelmezett auditküszöb `--max-rr 10`, `--min-ndc 5`. Az audit a különböző mutatók jelzéseit elkülöníti; a hibajelzés nem automatikusan hibás mérés vagy elutasított Excel-minősítés. Az audit részletes kritériumai: [R&R útmutató](README_RANDR.md).

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Minden ellenőrzött mutató, állapot és rendelkezésre álló összehasonlítás. |
| `<riport>_FLAGS.csv` | Intézkedést vagy felülvizsgálatot igénylő, illetve nem definiált eredmények. |
| `<riport>_ACTION_PLAN.csv` | Interaktív futás során rögzített döntések és intézkedések. |

A `--non-interactive` az első két CSV-t készíti el, intézkedési kérdések nélkül. A `--output-dir` másik kimeneti könyvtárat ad meg. Az intézkedés elfogadása csak tervet rögzít, nem igazolja annak végrehajtását.

### Cpk: elkülönített szintetikus szoftverteszt

A [cpk_measurement_audit.py](cpk_measurement_audit.py) továbbra is külön, `_SYNTHETIC_TEST_ONLY.xlsx` jelölésű munkafüzetet készíthet; a szimulált adatok helye a `SYNTHETIC TEST AUDIT` lap. Ez a munkafolyamat nem azonos a frissített R&R audittal. A szimulált értékek nem használhatók valódi mérésként, termékfelszabadításhoz vagy új DCL-forrásként. A tesztfájlokat külön tárold.

---

Dokumentációs állapot: 2026-12-18. A konverter és a rendező működése a repository forráskódja, a riportkészítés és az audit a frissítéshez elkészített helyi cserefájlok alapján szerepel. A konverter fájlneve és beállítási felülete nem változott. A leírás az új generátorok, audit és Excel-sablonok együttes telepítését feltételezi; új HVCH-konverziós és asztali Excel-teszt nem történt ebben a dokumentációs lépésben.

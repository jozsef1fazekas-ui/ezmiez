# Olvass el, mielőtt nekiesel a méréseknek

**Ezmiez 1.0** · [Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Rövidítések](ABBREVIATIONS.md)

Kaptál egy csomó fájlt, holnapra kell az Excel, úgyhogy gondolom, a matekot most kihagynád. Rendben. **Egy dolgot viszont még a program indítása előtt deríts ki. Ugyanazt a darabot hányszor mérték meg?**

Ha minden fájl másik darabhoz tartozik, indulj a Cpk-val. Ha ugyanaz a tíz panel járt körbe a mérőhelyen, ugorj az R&R-hez. Ha a fájlnévből nem derül ki, nézz bele a DCL első sorába, és vesd össze a gyártási számmal meg a mérési naplóval.

## Mit hova másoljak?

A példában a programokat a `C:\Ezmiez` mappába tettem. Nálad lehetnek máshol. A PowerShellt ott nyisd meg, ahol a programok vannak. A `--root` után annak a mappának a nevét írd, ahol a mérések vannak.

- A `cpkmain.py` és az `rrmain.py` mellé tedd oda a `tolerance_policy.py` és a `tolerance_config.json` fájlt. Az R&R-hez az `rr_layout.py` is kell.
- Az `rr_measurement_audit.py` és a `cpk_measurement_audit.py` fájlt együtt másold át. Az R&R is használja a Cpk-program egyik függvényét.
- A `templates` mappába a kibontott XLSX-ek kerülnek. A [fájlneveket itt tudod ellenőrizni](README_TEMPLATES.md).
- A DCL-ekről legyen egy érintetlen példányod. Az átalakítást és a rendezést másolaton próbáld ki.

Ha Pythonból futtatod, első alkalommal telepítsd a csomagokat. Ha EXE-t kaptál, ezt ugord át.

```powershell
python -m pip install openpyxl pandas lxml
```

Ha egyetlen nagy Excelt kaptál, nézd meg, merre sorakoznak a mérések. Ha egy sor egy tesztfutás, és jobbra ismétlődik a MIN, az érték és a MAX, [innen folytasd](README_WIDE_EXPORT.md). A függőleges Tracey fájlhoz a [Tracey-átalakító](dcl_from_traceymain.py) kell.

## Melyik bázist válasszam?

A BASE az az Excel, amiből a program a riportot készíti. Először nézd meg a menüben a fájl **teljes útvonalát**. Hiába cserélted ki a saját gépeden, ha a program a hálózatról vette elő a régit.

| Cpk-menü | Sablonfájl |
| ---: | --- |
| 1 | `base_Cpk_6sigma_EN.xlsx` |
| 2 | `base_Cpk_configurable_target_EN.xlsx` |
| 3 | `base_Cpk_configurable_target_HU.xlsx` |

| R&R-menü | Sablonfájl |
| ---: | --- |
| 1 | `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` |
| 2 | `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` |
| 3 | `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` |
| 4 | `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` |

Ha arra vagy kíváncsi, mekkora a mért szórás, válaszd a fix változatot. Ha azt néznéd meg, mekkora szórással férnél bele az előírt Cpk-ba, válaszd a beállíthatót. A magyar és az angol változatban ugyanazt számolod.

## Cpk, ha minden fájl egy másik panel

1. Másold az azonos termékhez és tesztprogramhoz tartozó DCL-eket a `C:\Measurements\CPK\DEMO_LED` mappába. Ha két gyártást külön akarsz látni, legyen két külön mappád.
2. Nézd meg, nincs-e alatta egy `mentés` mappa a tegnapi fájlokkal. A program oda is benéz.
3. Futtasd a következő parancsot. A termék nevéhez a példában `DEMO_LED` kerül. A mérőeszköz azonosítóját a gépről vagy a naplóból vedd.
4. A `Cpk_DEMO_LED.xlsx` mellett nyisd meg a `cpk_sources.csv` fájlt. Ha 50 darabot mértél, itt is 50 elfogadott fájlt keress. Ha kevesebb van, a `cpk_dcl_filter_audit.csv` megmondja, mi maradt ki.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\DEMO_LED" --template ".\templates\base_Cpk_configurable_target_HU.xlsx"
```

A `Characteristic chart` lapon a B3-ban válassz egy ismerős alkatrészt. B7 és D7 a két tűréshatár. B5 a kapott Cpk. A beállítható sablonon B8 az elvárt érték. Ha B8-at átírod, a cél változik. A tegnap legyártott ötven panel ettől pont olyan marad, amilyen volt.

## R&R, ha ugyanaz a tíz panel jár körbe

Írd rá a darabokra, hogy 1, 2, …, 10. A kilences a harmadik körben is a kilences legyen. Ha közben valaki megfordította a tálcát, jobb most észrevenni, mint a riportból kitalálni, mitől lett ekkora a szórás.

| Könyvtár | Kör | Fájlok |
| ---: | --- | --- |
| 1 | A1 | `01.dcl`–`10.dcl` |
| 2 | A2 | `01.dcl`–`10.dcl` |
| 3 | A3 | `01.dcl`–`10.dcl` |
| 4 | B1 | `01.dcl`–`10.dcl` |
| 5 | B2 | `01.dcl`–`10.dcl` |
| 6 | B3 | `01.dcl`–`10.dcl` |
| 7 | C1 | `01.dcl`–`10.dcl` |
| 8 | C2 | `01.dcl`–`10.dcl` |
| 9 | C3 | `01.dcl`–`10.dcl` |
| 10 | Kiegészítő | `01.dcl`–`10.dcl` |

**A mappa a kör, a fájl a darab.** A `3\09.dcl` az A kezelő harmadik körében a kilences darab mérése. Ha már rendezve kaptad a fájlokat, nézz bele ugyanannak a darabnak három fejlécébe. Régi fájlneveknél a program teljes kör esetén név szerint rendez. A sorszámot ilyenkor az azonosítóval is ellenőrizd.

Ha még egy kupacban van minden, használd a [rendezőt](dcl_groupper_for_randr.py). Az alábbi példa akkor jó, ha a fejlécben szereplő mérési idő megbízható. Ha wide exportból indultál, használd a `filename` beállítást.

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\RR\DEMO_LED" --time-source header --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\RR\DEMO_LED" --time-source header
```

Nézd át az `rr_grouping_manifest.csv` és az `rr_exclusions.csv` fájlt. Az `extra` mappába félretett fájlokat a program nem számolja bele a tizedik körbe.

### Előbb egy próba

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --check --no-pause
```

Ha minden megvan, `90/90` alapmérést és `10/10` kiegészítő mérést látsz. A `--check` után ne keresd az új Excelt, mert ilyenkor csak az ellenőrző fájlok készülnek el. Az `rr_sources.csv` mutatja meg, melyik fájl melyik sorba kerül.

### Most jöhet a riport

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --template ".\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx"
```

Add meg a termék nevét, azonosítóját és a mérőeszköz nevét. Ha a terméknév `DEMO_LED`, a riport `RR_DEMO_LED.xlsx` lesz.

| Hova kattints? | Mit nézz meg? |
| --- | --- |
| `RECAPITULAT MSA4` | A K oszlopban a 6σ-s tűrésarány, mellette az értékelés. |
| `RECAPITULAT` | Ugyanannak a jellemzőnek a régi VALEO/QS9000 eredménye. |
| `FICHIER DE MESU` | A kiválasztott oszlop 5–94. sorában a 90 alapmérés, alatta a plusz tíz. |
| `GRAPHIQUES MSA` | B3-ban válaszd ki a jellemzőt. Azonos névnél a sorszám dönt. |
| `RR NONMEASUREMENT` | Ha létrejött, itt találod például a szövegként megtartott azonosítókat. |

## Miért kérdez rá a tűrésre?

Tegyük fel, hogy az egyik fájlban 5,2 Ω áll, a másikban 5,6 Ω, a jellemző neve pedig ugyanaz. Lehet, hogy közben másik termékre álltatok át. Nézd meg a rajzot és a tesztprogram verzióját, mielőtt választasz.

| Válasz | Hatás |
| --- | --- |
| `Y` / `I` | Megtartás nyers adatként. Nincs numerikus minősítés az eltérő jellemzőre. |
| `S` / Enter | Jellemző kihagyása, eredeti pozíció megőrzésével. |
| `N` | Az aktuális riportkészítés leállítása. |

A `[GRAVIR]` sorban gyakran maga a felirat változik darabonként. Ha ellenőrizted, hogy tényleg azonosító, a `--ignore-gravir-identifier` kapcsolóval megőrizheted szövegként. Az ellenállások tűrését ettől még ugyanúgy nézd át.

| Kapcsoló | Hatás |
| --- | --- |
| `--root PATH` | Mérési gyökérkönyvtár. |
| `--template PATH` | Sablon kiválasztása menü nélkül. |
| `--template-dir PATH` | Elsődleges sablonkönyvtár. |
| `--tolerance-config PATH` | Egyedi tűréskonfiguráció. |
| `--characteristic-mismatch ask` | Interaktív döntés (alapértelmezett). |
| `--characteristic-mismatch include` | Eltérő jellemző megtartása nyers adatként. |
| `--characteristic-mismatch skip` | Eltérő jellemző kihagyása. |
| `--ignore-gravir-identifier` | Felismert GRAVIR-azonosító nyers megtartása. |
| `--accept-inferred` | Korábbi futtatásokkal kompatibilis kapcsoló. |
| `--strict-limits` | Leállítás felülvizsgálandó specifikációnál. |
| `--check` | Csak R&R: bemeneti ellenőrzés riport nélkül. |
| `--allow-incomplete` | Csak R&R: hiányzó mérési helyek engedése. |
| `--quiet` | Hibakeresési üzenetek csökkentése. |
| `--no-pause` | Nincs külön várakozás kilépéskor. Az interaktív kérdések megmaradnak. |
| `--help` | Az adott verzió tényleges kapcsolói. |

## Mit kezdjek azzal, ha jelez az audit?

A kész Excelt nyisd meg, nyomj `Ctrl+Alt+F9`-et, mentsd, majd zárd be. Ha csak listázni szeretnél, kezdd az első paranccsal. A második már kérdezni is fog.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
python .\rr_measurement_audit.py "C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx"
```

Az auditnak közvetlenül add meg a fájlt vagy a mappát. A `--root` a riportkészítőhöz tartozik. Ha csak az eredmények kellenek, a `--non-interactive` kihagyja az intézkedési kérdéseket.

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_AUDITED.xlsx` | Másolat új `RR AUDIT` lappal. A jelzéseket, javaslatokat és döntéseket tartalmazza. |
| `<riport>_FULL_AUDIT.csv` | Összes számított/diagnosztikai mutató, állapot, feltétel, cella, mentett érték és összehasonlítás. |
| `<riport>_FLAGS.csv` | A FLAG, REVIEW és UNDEFINED jelzések szűrt listája. |
| `<riport>_ACTION_PLAN.csv` | Interaktív döntések és dokumentált intézkedések. |

Az új másolatban nyisd meg az `RR AUDIT` lapot. Ha ugyanarra az alkatrészre több sor jutott, nézd meg a mutató nevét is. Könnyen lehet, hogy a tűrésbe beleférsz, de két majdnem egyforma darabot már nem tudsz megbízhatóan megkülönböztetni.

| Jellemzőszintű válasz | Hatás |
| --- | --- |
| `a` | Összes felkínált intézkedés tervezettként rögzítése. |
| `s` | Összes jelzés halasztása. |
| Enter | Egyedi jelzésenkénti döntés. |
| `q` | Az adott riport kérdéseinek befejezése. |

Egyedi döntésnél az Enter elfogadja a javaslatot, `c` után beírhatod a sajátodat, `s` elhalasztja, `q` lezárja a kérdéssort. Ami kimaradt, `UNREVIEWED` marad. Attól, hogy felírtad a tervbe a befogó ellenőrzését, még ki kell menni a géphez és meg kell nézni.

### Ha a programot akarod kipróbálni

Indítsd el az egyik auditot kapcsolók nélkül egy interaktív terminálban. Enterrel a szokásos ellenőrzés indul, B-vel egyszer kér két számot, Q-val kilépsz. Ha több riportod van, az alábbi példákban a határokat már megadtuk.

```powershell
python rr_measurement_audit.py "C:\Measurements\RR" --range 5 9 --basis tolerance --seed 42
python cpk_measurement_audit.py "C:\Measurements\CPK" --range 1.70 2.00 --seed 42
```

Az R&R-nél 5–9% a próbához kért tartomány. A Cpk-nál 1,70–2,00 az index. Az új értékeket a `RR SYNTHETIC TEST` vagy a `SYNTHETIC TEST AUDIT` lapon keresd. Ezekkel a programot ellenőrzöd. A mérést a gépnél tudod megismételni.

## Ha PyCharmból vagy EXE-ből indítod

PyCharmban a Run → Edit Configurations alatt külön beállítást készíts a két programhoz. A Parameters mezőbe a fenti parancsból csak a fájlnév utáni részt másold.

| Mező | Beállítás |
| --- | --- |
| Name | `Cpk – DEMO_LED` |
| Script path | `C:\Ezmiez\cpkmain.py` |
| Python interpreter | A telepített projektkörnyezet |
| Working directory | `C:\Ezmiez` |
| Parameters | `--root "C:\Measurements\CPK\DEMO_LED"` |

| Mező | Beállítás |
| --- | --- |
| Name | `R&R – DEMO_LED` |
| Script path | `C:\Ezmiez\rrmain.py` |
| Python interpreter | A projekt Python-környezete |
| Working directory | `C:\Ezmiez` |
| Parameters | `--root "C:\Measurements\RR\DEMO_LED\rr_rounds"` |

Ha EXE-t készítesz, a források mappájában futtasd ezeket. A `dist` mappába került EXE-k mellé másold a közös JSON-t és a `templates` mappát is.

```powershell
python -m pip install pyinstaller
python -m PyInstaller --onefile --console --name cpkmain .\cpkmain.py
python -m PyInstaller --onefile --console --name rrmain .\rrmain.py
python -m PyInstaller --onefile --console --name rr_measurement_audit .\rr_measurement_audit.py
python -m PyInstaller --onefile --console --name cpk_measurement_audit .\cpk_measurement_audit.py
```

Frissítés után próbáld ki a `--help` kapcsolót azon az EXE-n, amelyiket a parancsikon indítja. Ha a `--range` hiányzik az audit súgójából, még a régi verzió fut.

### Windows-parancsikon

A parancsikon Tulajdonságok → Cél mezőjében az EXE útvonala legyen idézőjelezve, a kapcsolók az idézőjel után kerüljenek.

```text
"C:\Ezmiez\dist\cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

```text
"C:\Ezmiez\dist\rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

### Ha BAT-fájlból indítanád

`Start_Cpk.bat`:

```bat
@echo off
"%~dp0cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier --no-pause
pause
```

`Start_RR.bat`:

```bat
@echo off
"%~dp0rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier --no-pause
pause
```

A `%~dp0` a BAT helyét jelenti. A példában az EXE mellette van. A `pause` azért került a végére, hogy legyen időd elolvasni, mit írt ki.

## Ha elakadtál

| Mi történt? | Mit nézz meg először? |
| --- | --- |
| `NOT FOUND` | Megvan a kibontott XLSX az eredeti nevén? Próbáld teljes elérési úttal. |
| Nem tud menteni | Zárd be a régi riportot, és próbálj létrehozni egy fájlt a célmappában. |
| Nem stimmel a darabszám | Nézd meg a forráslistát. Ellenőrizd az almappákat és a kihagyott fájlokat is. |
| Üres az eredmény | Van elég szám? Van szórás? Jó a határ? Mentetted az Excelt újraszámolás után? |
| Az 51. jellemzőtől eltűnik az összesítés | Ellenőrizd együtt az `rrmain.py`, az `rr_layout.py` és a sablon verzióját. |
| Van szám, csak nincs szín | Nézd meg az Excelben, meddig ér a szabály. A [sablonleírásban](README_TEMPLATES.md) ott vannak a tartományok. |
| A mappában még ott a tegnapi Excel | Nézd meg a módosítás idejét és a futás utolsó sorát. Egy új CSV mellett is maradhat régi riport. |

## Mielőtt továbbküldöd

- [ ] A megfelelő termék, műszer, dátum és darabszám szerepel a riporton.
- [ ] Legalább egy sor tűrését és mértékegységét összevetetted a jóváhagyott adatlappal.
- [ ] R&R-nél a darabsorrendet és a kezelők beosztását a mérési napló is igazolja.
- [ ] Megnézted, mi maradt ki, és miért. A `FAIL` eredményeket is megőrizted.
- [ ] Újraszámoltad, mentetted és újranyitottad a fájlt. A nyomtatási képen a megfelelő jellemző látszik.
- [ ] A mért adatokból készült riportot választottad ki. A `SYNTHETIC_TEST_ONLY` példány a tesztmappában maradt.

# Használati útmutató – Cpk és Gage R&R a gyakorlatban

[Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Rövidítések](ABBREVIATIONS.md)

Ez a kézikönyv a DCL-fájlok előkészítésétől a riportok ellenőrzéséig vezeti végig a felhasználót, beleértve a PyCharm- és Windows EXE-indítást is. A példatermék `DEMO_LED`, termékazonosítója `DEMO-001`, mérőeszköze `ICT-01`. A példákban szereplő elérési utak, adatok és célértékek szemléltető jellegűek.

## 1. Előkészítés

A példák a `C:\Ezmiez` projektkönyvtárból indulnak. A teljes eszközkészlethez Python 3.10 vagy újabb ajánlott. A kiválasztott Python-környezetben telepítsd a függőségeket:

```powershell
python -m pip install openpyxl pandas lxml
```

Windows EXE előállításához ezenfelül:

```powershell
python -m pip install pyinstaller
```

A két riportgenerátor a `tolerance_policy.py` modult használja, az R&R elrendezéséért az `rr_layout.py` felel. Ezek nem önálló felhasználói indítóprogramok. A `tolerance_config.json` tartalmazza a DCL-tűrések értelmezésének beállításait. Jóváhagyott konfigurációt használj; egyedi fájl a `--tolerance-config` kapcsolóval választható ki.

Példa a projekt és a mérési állományok elkülönítésére:

```text
C:\Ezmiez\
    cpkmain.py
    rrmain.py
    rr_layout.py
    tolerance_policy.py
    tolerance_config.json
    cpk_measurement_audit.py
    rr_measurement_audit.py
    templates\
C:\Measurements\
    CPK\DEMO_LED\
    RR\DEMO_LED\raw\
    RR\DEMO_LED\rr_rounds\
    Audit\
C:\Tests\Synthetic\
```

- Cpk: a gyártási folyamatot reprezentáló, különböző darabok mérési eredményei.
- R&R: ugyanazon tíz fizikai darab ismételt mérései három operátorral.
- A Cpk generátor rekurzívan dolgozik; az R&R állományok és a szintetikus tesztek ne kerüljenek a Cpk bemeneti könyvtárába.
- Tracey vagy HVCH export esetén előbb a megfelelő DCL-konvertert használd. A konverterek listája a [főoldalon](README.md), a wide export részletei a [külön útmutatóban](README_WIDE_EXPORT.md) találhatók.

## 2. Excel-sablon kiválasztása

Az alapértelmezett elsődleges sablonkönyvtár:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

A generátor a hálózati könyvtár után a saját script/EXE könyvtárában, majd annak `templates` almappájában keres. A konzol a ténylegesen megtalált útvonalat mutatja. `NOT FOUND` esetén az adott sablon nem használható, `Q` választással megszakítható a menü.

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

A `--root` a mérési adatok helye; a `--template-dir` a sablonok elsődleges keresési helye; a `--template` közvetlenül egy sablont választ. A következő példában a magyar konfigurálható Cpk sablon kerül kiválasztásra menü nélkül:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\DEMO_LED" --template base_Cpk_configurable_target_HU.xlsx
```

### 2.1. Verziók együtt telepítése

A frissített `cpkmain.py`, `rrmain.py`, `rr_layout.py` és a hét Excel-sablon együtt alkotják a formázási módosítás teljes változatát. Az új `rr_measurement_audit.py` külön, numerikus riportauditot biztosít. Tartsd meg a fájlneveket, és a hálózati BASE példányokat is cseréld le, különben a helyi frissítés ellenére régi sablon választható ki.

A Python nem hoz létre, nem töröl, nem módosít és nem méretez át feltételes formázási szabályokat. A színek, prioritások, feltételek és alkalmazási tartományok kizárólag az Excel BASE fájlban karbantartandók. A normál cellastílusok, képletek és a riport szerkezete továbbra is igazíthatók a mérési adatokhoz.

## 3. Cpk-riport készítése – példa

### 3.1. Bemenet

A példavizsgálat 50 különböző gyártott darabhoz tartozó DCL-fájlt használ. Minden fájlban egyezzen a jellemzők azonosítása, sorrendje, mértékegysége és a jóváhagyott specifikáció.

```text
C:\Measurements\CPK\DEMO_LED\
    001.dcl
    002.dcl
    ...
    050.dcl
```

A Cpk generátor mappánként legfeljebb 1000 jellemzőt és 200 mintát kezel. A tényleges mintaszámot a mintavételi terv határozza meg, nem a sablon maximális mérete.

### 3.2. PyCharm-konfiguráció

A Run → Edit Configurations menüben hozz létre Python futtatási konfigurációt:

| Mező | Beállítás |
| --- | --- |
| Name | `Cpk – DEMO_LED` |
| Script path | `C:\Ezmiez\cpkmain.py` |
| Python interpreter | A telepített projektkörnyezet |
| Working directory | `C:\Ezmiez` |
| Parameters | Az alábbi kapcsolók |

```text
--root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

A Parameters mezőben csak a kapcsolók szerepeljenek, a `python` és a script neve ne. A `--root` explicit megadása elkerüli, hogy a program a script vagy az EXE helyén keresse a mérési fájlokat.

PowerShellből ugyanaz a futtatás:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

### 3.3. Interaktív adatok és kimenet

Válaszd például a 3. sablont, a termék megnevezéséhez add meg a `DEMO_LED`, a mérőeszközhöz az `ICT-01` értéket. Az esetleges DCL-eltéréseket az 5. fejezet szerint kezeld. Az elkészült riport várható neve és helye:

```text
C:\Measurements\CPK\DEMO_LED\Cpk_DEMO_LED.xlsx
```

A riport mellett található ellenőrző fájlok a 8. fejezetben szerepelnek. A sikeres mentés nem jelenti automatikusan a termék vagy a folyamat elfogadását.

### 3.4. Excel-ellenőrzés

Nyisd meg a riportot asztali Excelben, számoltasd újra, majd ellenőrizd a nyers adatokat és az értelmezett LSL/USL határokat. A `Characteristic chart!B3` jellemzőválasztó; a konfigurálható sablonban a `B8` a jóváhagyott cél-Cpk értéke (alapértelmezésben 1,67). A fix 6σ sablon elfogadási küszöbe 1,67. A cél módosítása nem változtatja meg a tényleges mérési adatokból számolt képességi mutatót.

Példa: LSL = 9,2, USL = 10,8, öt mérés: 9,8; 9,9; 10,0; 10,1; 10,2. A mintaátlag 10,0, a mintaszórás körülbelül 0,158114. Így:

$$C_{pk}=\min\left(\frac{10-9{,}2}{3\cdot0{,}158114},\frac{10{,}8-10}{3\cdot0{,}158114}\right)\approx1{,}69.$$

A példa nem megfelelő mintaszámú képességvizsgálat, csak számítási illusztráció. A riport teljes mintaszórást alkalmaz, ezért a számított Cpk Ppk jellegű; a negatív eredmény nem cserélendő nullára. Lásd a [Cpk útmutatót](README_CPK.md).

## 4. Gage R&R-riport készítése – példa

### 4.1. A darabok és mérési körök hozzárendelése

Az alapvizsgálat 10 darab × 3 operátor × 3 ismétlés, összesen 90 mérés. A további 10 hely kiegészítő mérési kör; nem egy negyedik operátor és nem része a 90 méréses alap R&R számításnak.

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

A fájl sorszáma azonos fizikai darabot jelentsen minden körben. A [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) segíthet a rendezésben; a darabazonosítókat és operátori köröket a mérési napló alapján ellenőrizni kell. Az időrend önmagában nem elég.

```text
C:\Measurements\RR\DEMO_LED\rr_rounds\
    1\
        01.dcl
        ...
        10.dcl
    2\
        01.dcl
        ...
        10.dcl
    ...
    10\
        01.dcl
        ...
        10.dcl
```

### 4.2. Import előtti vizsgálat

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier --check --no-pause
```

A `--check` nem készít XLSX-riportot és nem kér sablonválasztást. A bemeneti auditok elkészülnek, az `ask` kérdései továbbra is megjelenhetnek. Teljes bemenetnél 90 alap- és 10 kiegészítő mérési hely van. Hiányzó fájlnál az adott darabhely maradjon üres, a többi ne tolódjon el.

A `--allow-incomplete` engedi a hiányos importot; hiányzó alapmérés esetén a riport csak előnézet, nem teljes R&R-vizsgálat. Hiányzó kiegészítő érték esetén a teljes 100 értéket igénylő eredményeket külön ellenőrizd. Ne pótolj hiányzó mérést kitalált adattal.

### 4.3. Futtatás PyCharmból vagy PowerShellből

| Mező | Beállítás |
| --- | --- |
| Name | `R&R – DEMO_LED` |
| Script path | `C:\Ezmiez\rrmain.py` |
| Python interpreter | A projekt Python-környezete |
| Working directory | `C:\Ezmiez` |
| Parameters | Az alábbi kapcsolók |

```text
--root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

A riportgenerálás konfigurációjában ne legyen `--check`. Külön konfiguráció menthető az import előtti ellenőrzéshez.

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

A magyar konfigurálható sablonhoz válaszd a 4. menüpontot. A példában a terméknév `DEMO_LED`, termékazonosító `DEMO-001`, mérőeszköz `ICT-01`. Sikeres generálás esetén:

```text
C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx
```

### 4.4. Az Excel-riport áttekintése

| Lap | Ellenőrzés |
| --- | --- |
| `FICHIER DE MESU` | Mérések, LSL/USL, MSA4 és EMP számítások. |
| `RECAPITULAT` | Jellemzőnkénti összesítő és minősítés. |
| `CAPA VALEO` | Legacy eredmények és bemeneti blokkok. |
| `CAPA QS9000` | Legacy QS9000 mutatók. |
| `GRAPHIQUES MSA` | Kiválasztott jellemző grafikonjai és részletes eredményei. |
| `RR NONMEASUREMENT` (ha létrejön) | Elkülönített, nem numerikus mérési adatok. |

Az eredeti 50 oszlopos BASE elrendezést a generátor és az `rr_layout.py` bővíti. Az 1000. jellemző az ALQ oszlopban, az összesítő 1007. sorában található. A formázás 1000 jellemzőig előre definiált, ez nem az R&R számítási motor általános kapacitáskorlátja.

Az Xbar/R módszerválasztó a `FICHIER DE MESU!D281` cellában van: `A2/D3/D4` (alapértelmezett) vagy `3 sigma`. A konfigurálható R&R változatokban a `GRAPHIQUES MSA!B2` a cél-Cpk; a `FICHIER DE MESU!D264` veszi át. A cél-Cpk és a GRR elfogadási küszöbe különböző fogalom.

Az EV, AV, GRR, NDC, EMP, Xbar/R és QS9000 mutatókat külön értelmezd. A jó tűrésarányos GRR nem feltétlenül jelenti, hogy a vizsgálatban a darabok megfelelően megkülönböztethetők. A számszerű értékelés után használd a 8. fejezet riportauditját. Részletek: [README_RANDR.md](README_RANDR.md).

## 5. DCL-eltérések és tűrésértelmezés

Például egy `R15` jellemző referenciafájljában a névleges érték 100 és a két nyers tűrésmező 5, egy másik fájlban pedig mindkettő 10. A nyers számok jelentését a jóváhagyott tűréskonfiguráció dönti el. Relatív tűrés esetén ezek ±5%, illetve ±10%; abszolút módban határértékek. Az eltérést ne szüntesd meg a forrás önkényes átírásával.

Az `ask` mód interaktív döntési lehetőségei:

| Válasz | Hatás |
| --- | --- |
| `Y` / `I` | Megtartás nyers adatként; nincs numerikus minősítés az eltérő jellemzőre. |
| `S` / Enter | Jellemző kihagyása, eredeti pozíció megőrzésével. |
| `N` | Az aktuális riportkészítés leállítása. |

A `--ignore-gravir-identifier` csak az azonosítóként felismert alfanumerikus `[GRAVIR]` értékekre vonatkozik a nyers 0/0 határokkal. Nem általános felmentés a jellemzőeltérések alól. A strukturális hibákat (eltérő sorrend, darabhely, jellemzőnév, mértékegység) a forrás és a párosítás ellenőrzésével kell megoldani.

### Gyakori generátor-kapcsolók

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
| `--no-pause` | Nincs külön várakozás kilépéskor; az interaktív kérdések megmaradnak. |
| `--help` | Az adott verzió tényleges kapcsolói. |

A `--accept-inferred` és `--strict-limits` egymást kizárják. Nulla szélességű specifikációt (LSL = USL) a generátor alapértelmezésben megtart, de az érvénytelen tűrésalapú mutatókat nem szabad értékelni. A `--strict-limits` mód ilyen felülvizsgálandó esetnél megállítja a generálást. A régi konfigurációkban lévő `--accept-inferred --ignore-gravir-identifier` továbbra is használható, de csak ellenőrzött tűrésértelmezéssel.

## 6. Windows EXE és indítási lehetőségek

### 6.1. Fordítás

A projekt Windows Python-környezetében:

```powershell
python -m PyInstaller --onefile --console --name cpkmain .\cpkmain.py
python -m PyInstaller --onefile --console --name rrmain .\rrmain.py
python -m PyInstaller --onefile --console --name rr_measurement_audit .\rr_measurement_audit.py
```

A kimenet a `dist` mappában található. Az importált Python-modulok legyenek elérhetők fordításkor. A külső JSON-konfiguráció és XLSX-sablonok maradhatnak külső fájlokként; ellenőrizd az EXE-ből történő elérhetőségüket. A PyCharm Parameters mezőjének tartalma nem épül be automatikusan a futtatható fájlba.

### 6.2. PowerShell

```powershell
.\dist\cpkmain.exe --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
.\dist\rrmain.exe --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
.\dist\rr_measurement_audit.exe "C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx" --non-interactive
```

A riportaudit a fájlt vagy könyvtárat pozicionális argumentumként kapja, nem `--root` kapcsolóval. Ellenőrzés:

```powershell
.\dist\cpkmain.exe --help
.\dist\rrmain.exe --help
.\dist\rr_measurement_audit.exe --help
```

### 6.3. Windows-parancsikon

A parancsikon Tulajdonságok → Cél mezőjében az EXE útvonala legyen idézőjelezve, a kapcsolók az idézőjel után kerüljenek.

```text
"C:\Ezmiez\dist\cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

```text
"C:\Ezmiez\dist\rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

Opcionálisan add meg a `--template base_Cpk_configurable_target_HU.xlsx` kapcsolót a Cpk parancsikonhoz. Ez a sablonválasztási menüt váltja ki, nem a fejléc- és eltéréskérdéseket.

### 6.4. BAT-indítófájl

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

A `%~dp0` a BAT-fájl könyvtárát jelenti; a példában az EXE mellette van. A BAT saját `pause` utasítása miatt a generátor `--no-pause` kapcsolóval fut. Forráskód-frissítés után az EXE-t újra kell fordítani, majd a tényleges `--help` kimenetet ellenőrizni. A BAT vagy parancsikon átírása önmagában nem frissíti a régi programot.

## 7. A riport színei és az értékelés

### 7.1. A feltételes formázás felelőse az Excel

| Szín | Általános jelentés |
| --- | --- |
| Zöld `#E2F0D9` | Érvényes specifikáción belüli mérés vagy megfelelő mutató. |
| Piros `#FFC7CE` | Határátlépés vagy nem teljesülő kritérium. |
| Sárga `#FFF2CC` | Felülvizsgálati tartomány vagy külön diagnosztikai jelzés. |
| Szürke `#E7E6E6` | Nem értékelhető, hiányos vagy érvénytelen adat/eredmény. |

A pontos jelentés az adott Excel-szabálytól függ. Egyoldali specifikáció a létező határ szerint ellenőrizhető; a nulla szélességű specifikáció nem érvényes tűréstartomány. A tűréstől független R&R mutatók ilyen esetben is számíthatók, ha az alapadatok megfelelnek.

Az Excel Kezdőlap → Feltételes formázás → Szabályok kezelése menüpontban válaszd a teljes munkalap szabályait. A BASE munkafüzetben ellenőrizd a képleteket, a színeket, a szabályok sorrendjét és az Alkalmazási terület mezőt. Ne írj Python-kódot e tartományok dinamikus módosítására.

### 7.2. Előre definiált lefedettség

A három Cpk sablonban az adatok az 5. sorban indulnak, ezért 1000 jellemző az 1004. sorig tart. A 200 minta Q–HH oszlopba kerül.

| Cpk célterület | Excel-tartomány |
| --- | --- |
| Cpk | `B5:B1004` |
| Cp/Cpl/Cpu | `C5:E1004` |
| Nyers mérések | `Q5:HH1004` |

A négy R&R sablonban az alábbi hat, korábban rövidebb tartomány bővült:

| Munkalap | Excel-tartomány |
| --- | --- |
| `FICHIER DE MESU` | `F5:ALQ104` |
| `RECAPITULAT` | `K8:K1007` |
| `RECAPITULAT` | `L8:L1007` |
| `CAPA VALEO` | `D30:D39990` |
| `CAPA VALEO` | `F30:F39990` |
| `CAPA QS9000` | `I7:I19987` |

A többi, már megfelelő szélességű szabály megmarad, például a VALEO `D13:M39985` és a teljes szélességű MSA4/EMP eredménytartományok. Az 1000 feletti R&R vizsgálat esetén a BASE formázási területét külön ellenőrizni és szükség szerint Excelben bővíteni kell.

### 7.3. Küszöbértékek és auditjelzések

A fix Cpk sablonban 1,67 a küszöb. A két konfigurálható Cpk sablonban a `Characteristic chart!B8` cellát használják a célfüggő szabályok, például `INDIRECT("'Characteristic chart'!$B$8")`. Az angol konfigurálható sablon két korábbi, ezzel ütköző fix 1,67-es szabálya el lett távolítva.

A szokásos sablonbeli GRR-minősítés: <10% alkalmas, 10% és 30% között (30% nélkül) felülvizsgálandó, ≥30% nem alkalmas. A numerikus R&R audit ettől független, alapból már a ≥10%-os mutatót is jelzi. Az audit nem olvassa ki a minősítést a cella háttérszínéből, és nem színezi át a riportot. A zöld GRR-cella mellett is lehet NDC-, EMP-, szabályozókártya- vagy termékspecifikációs probléma.

## 8. Ellenőrző fájlok és riportaudit

### 8.1. Generátorok bemeneti auditjai

| Fájl | Tartalom |
| --- | --- |
| `cpk_dcl_filter_audit.csv` | DCL-befogadás és elutasítás. |
| `cpk_mismatch_audit.csv`, `rr_mismatch_audit.csv` | Eltérések és interaktív döntések. |
| `cpk_limit_audit.csv`, `rr_limit_audit.csv` | Nyers tűrések, értelmezési mód, számított határok és felülvizsgálati ok. |
| `cpk_characteristic_audit.csv`, `rr_characteristic_audit.csv` | Jellemzők értékelhetősége. |
| `rr_gravir_audit.csv` (ha létrejön) | Felismert GRAVIR-azonosítók. |

Ezek az import ellenőrzését dokumentálják. A kész Excel-riport statisztikai auditja külön művelet.

### 8.2. R&R – valós mérések mutatónkénti auditja

A frissített `rr_measurement_audit.py` az EN/HU, fix/konfigurálható MSA4/EMP riportokat olvassa. Újraszámítja a mutatókat a tárolt mérésekből; ahol van mentett numerikus képleteredmény, összehasonlítja vele. Nem módosítja az XLSX-et, nem javít át mért értékeket, nem cserél tűrést, és nem hoz létre szintetikus R&R munkafüzetet.

Egyetlen riport interaktív auditja:

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx"
```

Riportok listázása fájlírás nélkül:

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
```

Könyvtár rekurzív auditja kérdések nélkül, kijelölt kimeneti helyre:

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR" --non-interactive --output-dir "C:\Measurements\Audit"
```

A könyvtári keresés R&R jellegű fájlneveket vár (`rr`, `randr`, `r&r`), kizárja a BASE, ideiglenes és felismert szintetikus tesztfájlokat. Más nevű eredeti riportnál adj meg közvetlen fájlútvonalat. Bemenet nélkül az aktuális munkakönyvtárban keres.

| Auditkapcsoló | Jelentés |
| --- | --- |
| `--list-only` | Lista, nincs CSV-írás. |
| `--output-dir PATH` | CSV-k célkönyvtára; alapból a riport mappája. |
| `--max-rr 10` | Szigorú felső R&R százalékos küszöb, alapból 10. |
| `--min-ndc 5` | Minimális NDC, alapból 5. |
| `--min-dr NUMBER` | Opcionális jóváhagyott DR alsó küszöb. |
| `--min-sicc NUMBER` | Opcionális jóváhagyott SICC alsó küszöb. |
| `--non-interactive` | Nincs intézkedési kérdés és ACTION_PLAN fájl. |
| `--help` | Az audit verziójának kapcsolói. |

Az audit százalékos bemeneteinél a 10% érték `10`, nem `0.1`. A DR/SICC opcionális küszöböket csak jóváhagyott követelmény esetén állítsd be. A hozzájárulási százalék küszöbe a szórásarányos küszöb négyzetéből következik (alapértéknél 1%). Az alkalmazott feltételeket mutatónként a CSV `criterion` mezője rögzíti.

### 8.3. Auditjelzések értelmezése és intézkedések

| Jelzés | Értelmezés / ellenőrzés |
| --- | --- |
| EV, ismételhetőségi jelzés | Mérőeszköz, befogás, felbontás, környezeti stabilitás. |
| AV, operátori eltérés | Mérési eljárás egységessége, operátori módszer és képzés. |
| GRR, legacy R&R | A részmutatók és a tűrésértelmezés vizsgálata. |
| NDC, Xbar megkülönböztetés | Reprezentatív darabválasztás és mérőrendszer felbontása. |
| R határátlépés, EMP jelzés | Az érintett alcsoport, körülmények és operátori hatások kivizsgálása. |
| Specifikáción kívüli mérés | Forrásadat, jóváhagyott határ, termékmegfelelőség; nem automatikusan mérési hiba. |
| Hiányos vagy érvénytelen adat, `_NA` | Alkalmazhatóság, darabhely, műszerjelzés és adatforrás ellenőrzése. |
| Mentett képleteredmény eltérése | Excel újraszámítás, képletek és bemeneti hivatkozások ellenőrzése. |

A teljes kritériumlista a [Gage R&R útmutatóban](README_RANDR.md) szerepel. A különböző jelzések ugyanahhoz a jellemzőhöz tartozhatnak. Az `INFO` nem önálló elfogadási eredmény; a `PASS` adott kritérium teljesülését jelzi; a `FLAG`, `REVIEW` és `UNDEFINED` kivizsgálásra kerülnek. Az `N/A` nem alkalmazható mutatót jelöl.

Interaktív módban a konzol jellemzőnként kiírja a cellahivatkozást, a tényleges értéket, a kritériumot és az ajánlott intézkedést.

| Jellemzőszintű válasz | Hatás |
| --- | --- |
| `a` | Összes felkínált intézkedés tervezettként rögzítése. |
| `s` | Összes jelzés halasztása. |
| Enter | Egyedi jelzésenkénti döntés. |
| `q` | Az adott riport kérdéseinek befejezése. |

Egyedi döntéskor Enter a javasolt intézkedés rögzítése, `s` a halasztás, `c` saját intézkedés bevitele, `q` az adott riport további kérdéseinek leállítása. Az elfogadás csak intézkedési tervet jelent: nem változtatja meg a méréseket és nem igazolja az eltérés megszüntetését.

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Összes számított/diagnosztikai mutató, állapot, feltétel, cella, mentett érték és összehasonlítás. |
| `<riport>_FLAGS.csv` | A FLAG, REVIEW és UNDEFINED jelzések szűrt listája. |
| `<riport>_ACTION_PLAN.csv` | Interaktív döntések és dokumentált intézkedések. |

A teljes és szűrt CSV a kérdések előtt elkészül. Ismételt futásnál a program ütközés esetén időalapú utótagot illeszt a kimenet nevébe. A nem interaktív mód a két audit CSV-t készíti. Korai kilépéskor az intézkedési terv részleges lehet; a fel nem dolgozott jelzéseket a FLAGS fájlban keresd. Könyvtári auditnál a `q` az aktuális riport kérdéseit zárja le, a program továbbléphet a következőre.

Hiányzó Excel-cache esetén a rendelkezésre álló mérésekből továbbra is számíthatók a mutatók, ha a szükséges sablonkonstansok elérhetők. A mentett eredmények egyezése csak tényleges, numerikus cache esetén ellenőrizhető. Nyisd meg az eredeti riportot Excelben, számoltasd újra és mentsd, majd ismételd meg az auditot. A hiányzó cache nem bizonyított számítási eltérés.

### 8.4. Cpk – elkülönített szintetikus szoftverteszt

A meglévő `cpk_measurement_audit.py` eltérő feladatot lát el. A tesztmásolatban külön `SYNTHETIC TEST AUDIT` munkalapon tárolja az auditot és a szimulált adatokat, az eredeti mérési lapokat nem írja át. A kimenet `_SYNTHETIC_TEST_ONLY` jelölésű.

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK\DEMO_LED" --list-only
python .\cpk_measurement_audit.py "C:\Measurements\CPK\DEMO_LED\Cpk_DEMO_LED.xlsx" --output-dir "C:\Tests\Synthetic"
```

A Cpk teszt programját csak elkülönített szoftverellenőrzéshez használd. Szintetikus érték nem tekinthető tényleges mérésnek, nem használható termékfelszabadításhoz, vevői jóváhagyáshoz vagy éles importforrásként. Az R&R intézkedési CSV audit nem állít elő ilyen tesztmásolatot.

## 9. Gyakori problémák

| Tünet | Ellenőrzés / teendő |
| --- | --- |
| `unrecognized arguments` | A megfelelő script/EXE `--help` kimenete; régi EXE újrafordítása. Az R&R riportaudit nem a generátor kapcsolóit használja. |
| `NOT FOUND` / hiányzó BASE | NAS elérhetőség, pontos fájlnév, `--template-dir`, helyi tartalék vagy `--template`. |
| Régi sablon jelenik meg | Ellenőrizd a konzolban a kiválasztott fájl teljes útvonalát. A hálózati példány elsőbbséget élvez. |
| Nincs DCL vagy hibás darabhely | A `--root` és az R&R 1–10 körkönyvtárainak ellenőrzése. |
| `WinError 5` / mentési hiba | Zárd be a célfájlt Excelben, ellenőrizd a jogosultságokat. |
| Eltérő határ vagy mértékegység | Forrás és `tolerance_config.json` ellenőrzése, ne egyesíts eltérő specifikációt. |
| Hiányos R&R alapmérés | Bemeneti audit, darabhely és ismétlés ellenőrzése. Az előnézet nem teljes vizsgálat. |
| Nincs XLSX-riport | `--check` használata, megszakítás vagy mentési hiba ellenőrzése. |
| Üres vagy régi képleteredmények | Excel automatikus számítás, teljes újraszámítás (Ctrl+Alt+F9), mentés, ismételt audit. |
| Az 50. R&R jellemző után nincs összesítés | Ellenőrizd a generátor és az elrendezési modul közös verzióját, valamint a képleteket. |
| Az 50. R&R jellemző után nincs színezés | Ellenőrizd az új BASE sablon Excel feltételes formázási tartományait (7.2.). Ne módosíts Python-szabályokat. |
| A 997–1000. Cpk jellemző nem színeződik | Ellenőrizd, hogy a BASE tartományok az 1004. sorig érnek-e. |
| Cpk színe nem követi a konfigurált célt | Ellenőrizd a `Characteristic chart!B8` értéket, a célfüggő feltételes szabályokat és a régi fix szabályok hiányát. |
| R&R audit sok jelzést ad jó GRR mellett | Nézd meg a FLAGS fájlt mutatónként. Egy jó tűrésarányos GRR nem zárja ki a többi diagnosztikai jelzést. |
| Nincs ACTION_PLAN | A `--non-interactive` mód nem készít ilyen fájlt. Interaktív korai kilépésnél a terv részleges lehet. |
| `#REF!` név a Névkezelőben | A régi R&R sablonokban előforduló örökölt definiált neveket csak a függőségek ellenőrzése után módosítsd; a formázási frissítés nem törölte őket. |

## 10. Ellenőrzőlista a kész riport használata előtt

- [ ] A mérési terv és a forrásadatok jóváhagyottak; a Cpk és R&R adatforrások elkülönülnek.
- [ ] Az R&R tíz fizikai darabja minden körben azonos pozícióban szerepel.
- [ ] A friss generátorok, audit, BASE fájlok és tűréskonfiguráció együtt kerültek telepítésre.
- [ ] A hálózati és helyi sablonverziók megfelelnek; az EXE-k szükség esetén újrafordítva.
- [ ] A bemeneti CSV-kben a kihagyott fájlok, jellemzők és tűrések ellenőrzöttek.
- [ ] A konzol sikeres mentést jelzett; a megfelelő új riportot nyitottam meg.
- [ ] Excelben újraszámoltam a képleteket, ellenőriztem a határokat, mutatókat, grafikonokat és nyomtatási képet.
- [ ] A feltételes formázás teljes kívánt tartományban működik; a konfigurálható cél hatása ellenőrzött.
- [ ] Az R&R FULL_AUDIT és FLAGS eredményeit áttekintettem, az intézkedéseket dokumentáltam.
- [ ] A hiányzó, nem alkalmazható vagy nem értékelhető mutatót nem minősítettem automatikusan megfelelőnek.
- [ ] Az intézkedéseket ténylegesen végrehajtottuk és szükség esetén új, valódi méréssel ellenőriztük.
- [ ] A jóváhagyásra szánt riport nem szintetikus tesztmásolat.

További információ: [Cpk – 101](README_CPK.md), [Gage R&R – 101](README_RANDR.md), [Excel-sablonok](README_TEMPLATES.md), [Rövidítések](ABBREVIATIONS.md).

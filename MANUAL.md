# Használati útmutató – Cpk és Gage R&R a gyakorlatban

[Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Rövidítések](ABBREVIATIONS.md)

Ez az útmutató egy példa alapján mutatja be, hogyan készíthetsz Excel-riportot DCL mérési fájlokból, hogyan állíthatod be a PyCharm futtatási paramétereit, és hogyan használhatod ugyanezeket a kapcsolókat a Windows alatt elkészített EXE-fájlokkal.

A példában a termék neve `DEMO_LED`, az azonosítója `DEMO-001`, a mérőeszköz azonosítója `ICT-01`. A mappák és a számértékek szemléltető adatok; a saját vizsgálatodban a tényleges adatokat és a jóváhagyott követelményeket használd.

## 1. Előkészítés

A példában a GitHubról letöltött projekt a `C:\Ezmiez` mappában van. A teljes eszközkészlethez Python 3.10 vagy újabb ajánlott. A PyCharmban válaszd ki a projekt Python-környezetét, majd a Terminal ablakban futtasd:

```powershell
python -m pip install openpyxl pandas lxml
```

Ha önálló Windows EXE-t is szeretnél készíteni:

```powershell
python -m pip install pyinstaller
```

A `tolerance_policy.py` mindkét generátor közös modulja, az `rr_layout.py` az R&R generátoré. Ezeket nem kell külön elindítani. A `tolerance_config.json` fájlban a jóváhagyott tűrésértelmezés szerepel; ezt tartsd meg a programok mellett, vagy add meg külön a `--tolerance-config` kapcsolóval.

Javasolt mappaszerkezet:

```text
C:\Ezmiez\
    cpkmain.py
    rrmain.py
    rr_layout.py
    tolerance_policy.py
    tolerance_config.json
    templates\             (helyi sablonok, ha szükséges)
C:\Measurements\
    CPK\DEMO_LED\          (különálló gyártott darabok)
    RR\DEMO_LED\raw\       (ismételt mérések eredeti fájljai)
    RR\DEMO_LED\rr_rounds\ (rendezett mérési körök)
```

> [!IMPORTANT]
> A Cpk és az R&R nem ugyanaz a vizsgálat. A Cpk-hoz különálló, a gyártást jól jellemző darabok mérései kellenek. Az R&R-hez ugyanazt a tíz fizikai darabot kell ismételten mérni. Ne tedd az R&R adatait a Cpk gyökérmappája alá, mert a Cpk-program az almappákat is feldolgozza.

Ha a forrás már DCL, nincs szükség konverzióra. Tracey vagy HVCH Excel-export esetén előbb a megfelelő konvertert használd; a részletes lépések a [wide export útmutatóban](README_WIDE_EXPORT.md) és a [főoldalon](README.md) találhatók.

## 2. Excel-sablon kiválasztása

Az alapértelmezett hálózati sablonmappa:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

Ha a hálózati mappában nincs meg a választott fájl, a program a saját `.py` vagy `.exe` fájlja mellett, majd az ottani `templates` almappában keresi. A menü megmutatja a megtalált útvonalat. A `NOT FOUND` jelzésű sablon nem választható ki, a `Q` megszakítja az indítást.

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

A példában mindkét vizsgálathoz magyar, beállítható célértékű sablont választunk. A `--template` kapcsolóval közvetlenül is megadhatod a sablonfájlt, így a menü kimarad. A `--template-dir` csak a sablonok keresési mappáját módosítja. A `--root` mindig a mérési adatok gyökérmappája.

## 3. Cpk-riport készítése – példa

### 3.1. Mérési fájlok

Tegyük fel, hogy a gyártásból 50 különálló darabot mértünk meg, darabonként egy DCL-fájllal. A példában mindegyik fájl ugyanazokat a jellemzőket tartalmazza, azonos sorrendben és jóváhagyott tűrésekkel.

```text
C:\Measurements\CPK\DEMO_LED\
    001.dcl
    002.dcl
    ...
    050.dcl
```

A program legfeljebb 1000 jellemzőt és mappánként 200 mintát kezel. A megfelelő mintaszámot és mintavételi tervet a vizsgálat célja alapján kell meghatározni; az 50 itt csak példa.

### 3.2. Indítás PyCharmból

Nyisd meg a **Run → Edit Configurations…** menüt. Hozz létre egy Python típusú konfigurációt (`+` → Python), vagy módosítsd a meglévőt.

| Mező | Példa |
| --- | --- |
| Name | `Cpk – DEMO_LED` |
| Script path | `C:\Ezmiez\cpkmain.py` |
| Python interpreter | A projekt Python-környezete |
| Working directory | `C:\Ezmiez` |
| Parameters | Az alábbi sor |

A **Parameters** (újabb PyCharm-verziókban esetleg **Script parameters**) mezőbe másold:

```text
--root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

Ne írd elé a `python` parancsot vagy a script nevét. A `--root` külön megadása azért fontos, mert enélkül a generátor a script, illetve EXE saját mappájából indul, nem feltétlenül a PyCharm Working directory mezőjéből.

Kattints az **Apply → OK** gombra, majd indítsd a konfigurációt a Run gombbal.

Ugyanez PowerShellből, a projekt mappájában:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

### 3.3. Mit kell megadni futás közben?

A konzolban a következőket válaszd vagy írd be (rövidített, szemléltető párbeszéd):

```text
Select template number (Q = cancel): 3
Product designation: DEMO_LED
Measurement equipment ID: ICT-01
```

A program ellenőrzi a DCL-fájlokat, a jellemzők sorrendjét, a tűréseket és a mértékegységeket. Ha eltérést talál, az 5. fejezet szerint dönts. Sikeres mentés után a példában ez a fájl készül:

```text
C:\Measurements\CPK\DEMO_LED\Cpk_DEMO_LED.xlsx
```

A mappában ellenőrző CSV-k és köztes szövegfájlok is készülhetnek. A `cpk_dcl_filter_audit.csv` mutatja a fájlok befogadását vagy elutasítását, a `cpk_mismatch_audit.csv` az eltéréseket és a döntéseket, a `cpk_limit_audit.csv` a tűrésértelmezést, a `cpk_characteristic_audit.csv` pedig a jellemzők értékelhetőségét.

### 3.4. Eredmény ellenőrzése Excelben

Nyisd meg az elkészült riportot, és számoltasd újra a képleteket. A `Characteristic chart` lapon a `B3` cellában válassz jellemzőt, a konfigurálható sablonban a `B8` cellában állítsd be a jóváhagyott Cpk-célértéket (például 1,67). Ellenőrizd a nyers adatokat, az LSL/USL értékeket, az eredményeket és a grafikont.

Egy rövid számpélda a mutató megértéséhez: egy jellemző tényleges alsó határa 9,2, felső határa 10,8, öt különálló darab mért értéke pedig 9,8; 9,9; 10,0; 10,1; 10,2. Ezek szemléltető, már értelmezett határok, nem a DCL nyers százalékos mezői.

Az átlag 10,0, a mintaszórás közel 0,1581. Ekkor

$$C_{pk}=\min\left(\frac{10-9{,}2}{3\cdot0{,}1581},\frac{10{,}8-10}{3\cdot0{,}1581}\right)\approx1{,}69.$$

Az eredmény meghaladja az 1,67-es példacélt. Öt mérésből azonban nem szabad megalapozott gyártási képességre következtetni. A riport a teljes minta szórásával számol, ezért a mutató Ppk jellegű; a negatív értékeket is megtartja. A részleteket a [Cpk útmutató](README_CPK.md) tartalmazza.

## 4. Gage R&R-riport készítése – példa

### 4.1. Mérési terv és fájlok rendezése

Jelölj ki tíz különböző fizikai darabot (`P01`–`P10`). Az A, B és C operátor mindegyik darabot háromszor méri meg. Ez 90 alapmérés. A sablon további tíz helyet biztosít a kiegészítő méréseknek. A tizedik kör nem negyedik operátor.

| Mappa | Mérési kör | Darabhelyek |
| --- | --- | --- |
| `1` | A1 | `01.dcl`–`10.dcl` |
| `2` | A2 | `01.dcl`–`10.dcl` |
| `3` | A3 | `01.dcl`–`10.dcl` |
| `4` | B1 | `01.dcl`–`10.dcl` |
| `5` | B2 | `01.dcl`–`10.dcl` |
| `6` | B3 | `01.dcl`–`10.dcl` |
| `7` | C1 | `01.dcl`–`10.dcl` |
| `8` | C2 | `01.dcl`–`10.dcl` |
| `9` | C3 | `01.dcl`–`10.dcl` |
| `10` | Kiegészítő kör | `01.dcl`–`10.dcl` |

A `01.dcl` minden mappában ugyanahhoz a P01 fizikai darabhoz tartozzon, a `02.dcl` mindig P02-höz, és így tovább. A fájlnév a darab helyét jelöli, nem a fájlok érkezési sorrendjét.

Ha az eredeti fájlok még nincsenek körök szerint rendezve, használd a [rendezőprogramot](dcl_groupper_for_randr.py) a [Gage R&R útmutató](README_RANDR.md) szerint. Az automatikus rendezést csak akkor fogadd el, ha a darabazonosítók, időpontok és operátori körök alapján ellenőrizted a párosítást. A puszta fájlsorrend nem bizonyítja, hogy az ismétlések megfelelő helyre kerültek.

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

### 4.2. Előzetes ellenőrzés

A projekt mappájában futtasd:

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier --check --no-pause
```

A `--check` nem kér Excel-sablont és nem készít riportot, de az eltéréseknél kérhet döntést, és elkészíti az ellenőrző CSV-ket. Nézd meg a konzolban a fájlszámokat: teljes vizsgálatnál 90/90 alapmérés és 10/10 kiegészítő mérés szerepel.

Ha például `3\04.dcl` hiányzik, az ötödik darab nem kerülhet a negyedik helyére. A `--allow-incomplete` kapcsolóval megtartható az üres hely, de hiányos 90 méréses alapvizsgálat esetén a munkafüzet csak import-előnézet, nem teljes értékű R&R-vizsgálat. Ha csak a kiegészítő kör hiányos, a 100 mérést igénylő eredményeket külön ellenőrizd. Ne készíts kitalált DCL-t egy hiányzó mérés pótlására.

### 4.3. PyCharm-konfiguráció és riportkészítés

| Mező | Példa |
| --- | --- |
| Name | `R&R – DEMO_LED` |
| Script path | `C:\Ezmiez\rrmain.py` |
| Python interpreter | A projekt Python-környezete |
| Working directory | `C:\Ezmiez` |
| Parameters | Az alábbi sor |

```text
--root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

A riportkészítő konfigurációba ne kerüljön a `--check`, különben Excel-fájl nem készül. Érdemes egy második konfigurációt is elmenteni `R&R – ellenőrzés` néven, az előző fejezet kapcsolóival.

PowerShellből ugyanígy indítható:

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

A példában válaszd a negyedik sablont, és add meg a fejlécadatokat:

```text
Select template number (Q = cancel): 4
Product name: DEMO_LED
Product ID: DEMO-001
Measurement tool name: ICT-01
```

Sikeres futás után a riport:

```text
C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx
```

### 4.4. Mit nézz meg a riportban?

| Munkalap | Ellenőrzés |
| --- | --- |
| `FICHIER DE MESU` | A tényleges mért értékek, darabhelyek és tűrések, valamint MSA4 és EMP eredmények. |
| `RECAPITULAT` | Jellemzőnkénti összesítés, százalékok és minősítések. |
| `CAPA VALEO` | Korábbi módszer szerinti eredmények és bemeneti táblák. |
| `CAPA QS9000` | Korábbi módszer szerinti eredmények. |
| `GRAPHIQUES MSA` | A kiválasztott jellemző grafikonjai és részletes mutatói. |
| `RR NONMEASUREMENT` (ha létrejön) | Szöveges vagy nem mérési jellegű, megtartott adatok. |

A sablon eredeti 50 jellemzője nem felső korlát: a generátor és az `rr_layout.py` együtt bővíti a riportot. Például 1000 jellemzőnél a `RECAPITULAT` összesítése a 8–1007. sorig tart, a mérési mátrix pedig `F5:ALQ104`. A tényleges sebesség és használható méret a géptől és az Excel-környezettől is függ.

A minősítésnél mindig nézd meg, melyik százalékot olvasod: a tűréshez viszonyított és a teljes vizsgálati szóráshoz viszonyított GRR nem ugyanaz. Például 8% GRR kedvező lehet a megfelelő mutató szerint, de ettől még nem biztos, hogy elegendő a megkülönböztethető kategóriák száma (`ndc`). A kiválasztott mérési rendszer elfogadásához a vállalati vagy vevői követelményeket használd. A [Gage R&R útmutató](README_RANDR.md) részletesen ismerteti a számításokat.

## 5. Mit tegyél, ha eltérnek a DCL-ek?

Példa: azonos jellemző, de az egyik DCL nyers alsó és felső határa eltér a referenciafájltól. A rövidített konzolüzenet:

```text
[REVIEW] Characteristic #124: R15
  Inconsistent raw LSL/USL between DCLs
  Reference (001.dcl): nominal='100', LSL='5', USL='5'
  Example   (011.dcl): nominal='100', LSL='10', USL='10'
  Continue? [Y/I] Include raw only / [S] Skip characteristic / [N] Stop run (Enter = Skip):
```

A nyers 5 és 10 a fájlban szereplő mezőérték: a tűrésbeállítás dönti el, hogy százalékot vagy abszolút határt jelentenek. Ne változtasd meg ezeket pusztán azért, hogy az eredmények egyezzenek.

| Válasz | Jelentés |
| --- | --- |
| `Y` vagy `I` | Folytatás. A jellemző nyers adatai megmaradnak, de az eltérő tűrésekből nem számít statisztikai eredményt. |
| `S` vagy Enter | A jellemző kimarad; a helye megmarad, a következő jellemző nem tolódik el. |
| `N` | Leállítás. Az aktuális vizsgálat nem kap új riportot, a meglévő fájl változatlan. |

A `--ignore-gravir-identifier` a felismert alfanumerikus, 0/0 nyers határú `[GRAVIR]` azonosítók eltéréseit automatikusan megtartja nyers adatként. Más eltérésekre az `ask` mód továbbra is kérdez. A Cpk-ban a nyers értékek a mérési adatok között szövegként, az R&R-ben a nem mérési adatok külön munkalapján maradhatnak meg. A döntéseket a két generátor saját `*_mismatch_audit.csv` fájlja rögzíti.

A darabszám, jellemzőnév, sorrend vagy mértékegység szerkezeti hibája nem oldható meg egyszerű Include döntéssel. A Cpk elutasíthatja az érintett DCL-fájlt, az R&R a hibás párosításnál leállhat. Ilyenkor a forrásadatokat kell ellenőrizni.

### Gyakori kapcsolók

| Kapcsoló | Mit csinál? |
| --- | --- |
| `--root "PATH"` | Mérési mappa kiválasztása. |
| `--template "PATH"` | Közvetlen sablonválasztás, menü nélkül. |
| `--template-dir "PATH"` | Másik sablonkeresési mappa. |
| `--tolerance-config "PATH"` | Jóváhagyott tűrésbeállítások megadása. |
| `--characteristic-mismatch ask` | Kérdés eltérésnél; alapértelmezett mód. |
| `--characteristic-mismatch include` | Automatikusan csak nyers adatként tartja meg az eltérő jellemzőket. |
| `--characteristic-mismatch skip` | Automatikusan kihagyja az eltérő jellemzőket. |
| `--ignore-gravir-identifier` | Felismert GRAVIR-azonosító automatikus nyers megtartása az `ask` módban. |
| `--accept-inferred` | Felülvizsgálandó, következtetett tűrésértelmezés elfogadása; korábbi futtatásokkal kompatibilis kapcsoló. |
| `--strict-limits` | Szigorú tűrésellenőrzés, felülvizsgálandó specifikáció esetén leállítás. |
| `--check` | Csak R&R: ellenőrzés riport nélkül. |
| `--allow-incomplete` | Csak R&R: hiányzó mérési helyek megtartása. |
| `--quiet` | Hibakeresési üzenetek csökkentése. |
| `--no-pause` | Kilépéskor nem vár Enterre; nem kapcsolja ki a futás közbeni kérdéseket. |
| `--help` | Az adott verzió által támogatott kapcsolók listája. |

Ha a korábbi PyCharm-konfigurációdban a `--accept-inferred --ignore-gravir-identifier` párost használtad, azt továbbra is megadhatod a megfelelő `--root` mellett. Például a Cpk Parameters mezőben:

```text
--root "C:\Measurements\CPK\DEMO_LED" --accept-inferred --ignore-gravir-identifier
```

Az `ask` mód ilyenkor is az alapértelmezés. A kapcsolókat csak az ellenőrzött tűrésértelmezés mellett használd.

A `--accept-inferred` és a `--strict-limits` nem használható együtt. Nulla szélességű tűrés ($USL=LSL$) alapértelmezett megtartásához már nem szükséges a `--accept-inferred`. Ha ilyen kapcsolót használsz, előbb ellenőrizd, hogy a tűrésértelmezés helyes. Az automatikus `include` sem engedélyezi, hogy különböző tűréseket egy számításba keverjen a program.

## 6. EXE készítése és indítási paraméterek

### 6.1. Fordítás PyCharm Terminalból

A projekt Python-környezetében, Windows alatt futtasd a projekt mappájából:

```powershell
python -m PyInstaller --onefile --console --name cpkmain .\cpkmain.py
python -m PyInstaller --onefile --console --name rrmain .\rrmain.py
```

Az elkészült fájlok alapértelmezett helye `dist\cpkmain.exe` és `dist\rrmain.exe`. A konzolos mód szükséges az interaktív sablonválasztáshoz és a kérdésekhez. A Python által importált helyi moduloknak fordításkor rendelkezésre kell állniuk; a külső JSON-t és Excel-sablonokat nem kell az EXE-be beépíteni. A jóváhagyott `tolerance_config.json` fájlt az EXE mellé is helyezd, illetve biztosítsd a sablonok elérését.

A PyCharm Run/Debug konfiguráció **Parameters** mezője csak az ott elindított futásra érvényes. A PyInstaller nem építi be ezeket az alkalmazáskapcsolókat az EXE-be. Ne tedd a `--root`, `--accept-inferred` vagy `--ignore-gravir-identifier` kapcsolókat a PyInstaller fordítási parancsába.

### 6.2. EXE indítása PowerShellből

```powershell
.\dist\cpkmain.exe --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
.\dist\rrmain.exe --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

Az EXE támogatott kapcsolói ellenőrizhetők:

```powershell
.\dist\cpkmain.exe --help
.\dist\rrmain.exe --help
```

### 6.3. Dupla kattintásra működő Windows-parancsikon

Tegyük fel, hogy a kész EXE-ket és a konfigurációs JSON-t a `C:\Ezmiez\dist` mappában tartod. Jobb kattintás az EXE-n → parancsikon létrehozása → a parancsikon Tulajdonságok → Parancsikon → **Cél**. A program elérési útja idézőjelben legyen, a kapcsolók utána, az idézőjelen kívül.

Cpk-parancsikon Cél mezője:

```text
"C:\Ezmiez\dist\cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

R&R-parancsikon Cél mezője:

```text
"C:\Ezmiez\dist\rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

Ha mindig ugyanazt a sablont szeretnéd használni, például a Cpk parancsikonhoz add hozzá a következőt:

```text
--template base_Cpk_configurable_target_HU.xlsx
```

A támogatott fájlnév önmagában is megadható; a program a szokásos keresési sorrendben keresi. Teljes elérési úttal másik sablont is kiválaszthatsz. A fix sablon csak a menüt iktatja ki, a fejlécadatok és az `ask` mód kérdései megmaradnak.

### 6.4. Alternatíva: BAT-indítófájl

Az EXE-k mellé létrehozhatsz két indítófájlt is. A következő példákban a `%~dp0` az indítófájl saját könyvtára. Ezzel nem kell módosítani a Python-kód alapértelmezéseit.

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

A `--no-pause` miatt a program nem vár külön a kilépéskor; a BAT végén a `pause` gondoskodik arról, hogy az üzenetek olvashatók maradjanak. A példákban a mérések útvonalát szükség szerint át kell írni.

> [!NOTE]
> A Python-forrás frissítése után a korábban elkészült EXE nem frissül automatikusan. Fordítsd újra, és ellenőrizd a `--help` kimenetét. A parancsikon vagy BAT megváltoztatása önmagában nem ad új funkciót egy régi EXE-hez.

## 7. A riport színei és az értékelés

A legutóbb egységesített sablonokban a színek jelentése:

| Szín | Egyedi mérés | Statisztikai eredmény |
| --- | --- | --- |
| Zöld (`#E2F0D9`) | A megadott határokon belül. | Az adott mutató elfogadási feltétele teljesül. |
| Piros (`#FFC7CE`) | Határon kívül. | Nem teljesül az elfogadási feltétel. |
| Sárga (`#FFF2CC`) | Külön sáv- vagy figyelmeztető jelzés, ahol van ilyen. | Köztes R&R minősítés vagy felülvizsgálat. |
| Szürke (`#E7E6E6`) | Hiányzó vagy nem számszerű mérés, érvénytelen vagy nulla szélességű tűrés. | Nem értékelhető mutató. |

Például LSL=9,2 és USL=10,8 esetén a 10,1 érték zöld, a 10,9 piros. Ha mindkét határ 10,0, a 10,0 mérés is szürke. Ha csak az egyik határ hiányzik, a másik érvényes határ alapján az egyedi mérés továbbra is értékelhető. A kihagyott vagy használaton kívüli helyek üresen maradhatnak.

R&R-ben a tűréstől független mutatók a megfelelő mérési adatokból továbbra is kiszámíthatók. A színezés nem helyettesíti a mérési terv, a tűrések és a számítási feltételek ellenőrzését. Az alkalmazott színezés a ténylegesen kiválasztott sablonverziótól is függ.

## 8. Ellenőrző fájlok és elkülönített szoftverteszt

A generátorok CSV-ellenőrző fájljai az eredeti mérések feldolgozását dokumentálják. Ezeket mindig nézd meg, különösen ha jellemzőt vagy teljes fájlt kellett kihagyni. Az R&R esetén az `rr_limit_audit.csv`, `rr_mismatch_audit.csv` és `rr_characteristic_audit.csv` segít az eltérések és a számítási feltételek ellenőrzésében.

A külön `cpk_measurement_audit.py` és `rr_measurement_audit.py` programok ezzel szemben elkülönített tesztmásolatot tudnak készíteni. A forrásriport megkereséséhez előbb használhatod a `--list-only` kapcsolót:

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK\DEMO_LED" --list-only
python .\rr_measurement_audit.py "C:\Measurements\RR\DEMO_LED\rr_rounds" --list-only
```

Csak szoftverteszt céljára, külön tesztmappában például így indíthatók:

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK\DEMO_LED\Cpk_DEMO_LED.xlsx" --output-dir "C:\Tests\Synthetic"
python .\rr_measurement_audit.py "C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx" --output-dir "C:\Tests\Synthetic"
```

A tesztmásolat neve `_SYNTHETIC_TEST_ONLY` jelölést kap. A teszt eredményei, megjegyzései és szimulált adatai kizárólag a `SYNTHETIC TEST AUDIT` munkalapra kerülnek. Az eredeti munkalapokon a mérések, képletek, megjegyzések és grafikonok változatlanok maradnak.

> [!WARNING]
> A szimulált adatok nem tényleges mérések. A tesztmásolat nem használható mérési bizonyítékként, vevői jóváhagyáshoz, termékfelszabadításhoz vagy éles importforrásként.

## 9. Gyakori problémák

| Hiba vagy tünet | Teendő |
| --- | --- |
| `unrecognized arguments` | Ellenőrizd a `--help` kimenetét; lehet, hogy régi EXE-t használsz, vagy a kapcsolót rossz programnak adtad meg. |
| `NOT FOUND` / `Excel template not found` | Ellenőrizd a NAS elérését, a pontos fájlnevet, a helyi `templates` mappát vagy a `--template` útvonalat. |
| Nem talál DCL-fájlt | Ellenőrizd a `--root` útvonalat és a fájlkiterjesztést; az R&R a gyökérmappában a számozott körmappákat keresi. |
| `WinError 5` / `Cannot replace` | Zárd be a célriportot Excelben, ellenőrizd az írási jogosultságokat, majd indítsd újra. |
| Eltérő LSL/USL vagy névleges érték | Az interaktív döntés előtt vizsgáld meg a forrásfájlokat; ne vonj össze eltérő tűréseket. |
| Hibás jellemzősorrend vagy mértékegység | Ellenőrizd az exportot és a forrásadatokat. Ne próbáld automatikusan átrendezni vagy átváltani őket ellenőrzés nélkül. |
| Hiányos R&R kör | Ellenőrizd a darabhelyeket. Szükség esetén `--allow-incomplete`; hiányos alapvizsgálatból ne készíts elfogadási döntést. |
| Nem jelenik meg a riport | Ellenőrizd, nincs-e `--check` vagy megszakított futás, illetve valóban sikeres volt-e a mentés. |
| Üres vagy nem frissülő Excel-eredmények | Nyisd meg asztali Excelben, ellenőrizd az automatikus számítást és számoltasd újra; ellenőrizd a mérési és tűrésadatokat is. |
| 50 után nincs R&R-összesítés vagy színezés | Ellenőrizd a friss `rrmain.py` és `rr_layout.py` együtt használatát, a sablonverziót és az EXE újrafordítását. |

## 10. Ellenőrzőlista a kész riport használata előtt

- [ ] A megfelelő, jóváhagyott mérési adatokból készült a riport.
- [ ] Az R&R-ben minden darab azonos helyen szerepel az ismételt körökben.
- [ ] A kiválasztott sablon és tűréskonfiguráció a megfelelő verzió.
- [ ] Ellenőriztem az elfogadott és kihagyott fájlokat, jellemzőket és tűréseket a CSV-kben.
- [ ] A konzol sikeres mentést jelzett; a riport módosítási ideje az aktuális futáshoz tartozik.
- [ ] Excelben újraszámoltam és ellenőriztem a mérési adatokat, mutatókat, színeket, grafikont és nyomtatási képet.
- [ ] A hiányos, szöveges és nem értékelhető jellemzőket nem tekintettem automatikusan megfelelőnek.
- [ ] Az éles riport nem `_SYNTHETIC_TEST_ONLY` tesztmásolat.

A részletes elméleti háttér és az összes munkalap leírása a [Cpk – 101](README_CPK.md), [Gage R&R – 101](README_RANDR.md), [Excel-sablonok](README_TEMPLATES.md) és [Rövidítések](ABBREVIATIONS.md) dokumentumban található.

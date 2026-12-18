# Excel-sablonok – telepítés, kiválasztás és ellenőrzés

[Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Rövidítések](ABBREVIATIONS.md) · [Kézikönyv](MANUAL.md)

## 1. Sablonok telepítése és felelősségi körök

A BASE munkafüzet a riport kiindulási állománya. Ebben találhatók a számítási képletek, grafikonok, alapstílusok és feltételes formázási szabályok. A Python-generátor a kiválasztott BASE alapján külön riportot készít, beírja a méréseket, a szükséges méretre igazítja az elrendezést és a képlethivatkozásokat. Az eredeti sablon nem kimeneti fájl.

Alapértelmezett hálózati könyvtár:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

A hét XLSX-fájlt az eredeti fájlnevekkel helyezd el a sablonkönyvtárban. A helyi tartalék példányokat is frissítsd. A program kibontott XLSX-fájlokat használ; a korábbi `templates.zip` csomag nem szükséges a futtatáshoz. A meglévő riportot ne használd BASE fájlként. A sablonban lévő mintaértékek és mentett képleteredmények nem igazolják az új vizsgálat eredményét.

### 1.1. Feltételes formázás: kizárólag Excel

| Művelet | Felelős |
| --- | --- |
| DCL beolvasása, tűrések és bemenet ellenőrzése | Python |
| Számítási blokkok, hivatkozások, normál cellastílusok és grafikonválasztó igazítása | Python |
| Feltételes formázási szabályok és alkalmazási tartományok | Excel BASE |
| Szabályprioritás, feltételes háttér- és betűszín | Excel BASE |
| Riportképletek újraszámítása, színek megjelenítése | Excel |
| Numerikus audit és intézkedési javaslatok | Python |

A módosított `cpkmain.py`, `rrmain.py` és `rr_layout.py` nem hoz létre, nem töröl, nem módosít és nem méretez át feltételes formázási szabályokat. Az Excelben előre megadott alkalmazási tartományok a generált riportban is megmaradnak. A normál cellastílusok másolása és a nyomtatási elrendezés beállítása nem feltételes formázás.

A generátorokat és a hét frissített sablont együtt telepítsd. A régi, rövid tartományú BASE példányok nem biztosítják ugyanazt a lefedettséget az új scriptekkel.

## 2. Sablonválasztás

### Cpk

| Menü | Fájlnév | Nyelv | Típus |
| ---: | --- | --- | --- |
| 1 | `base_Cpk_6sigma_EN.xlsx` | EN | Megfigyelt átlag ± 3s, fix 1,67-es küszöb |
| 2 | `base_Cpk_configurable_target_EN.xlsx` | EN | Beállítható cél-Cpk |
| 3 | `base_Cpk_configurable_target_HU.xlsx` | HU | Beállítható cél-Cpk |

A fix 6σ Cpk változatnak nincs külön magyar BASE fájlja. A megfigyelt sáv határai:

$$LCL=\bar{x}-3s,\qquad UCL=\bar{x}+3s$$

A két konfigurálható változat célértéke a `Characteristic chart!B8` cellában van (alapból 1,67). Ha a két határ érvényes és az átlag közöttük található, a közelebbi határ távolsága $d=\min(\bar{x}-LSL,USL-\bar{x})$. Pozitív $T$ célértéknél:

$$s_{\max}=\frac{d}{3T},\qquad LCL_{target}=\bar{x}-3s_{\max},\qquad UCL_{target}=\bar{x}+3s_{\max}$$

Egyoldali tűrésnél a rendelkezésre álló határhoz tartozó pozitív távolság számít. Érvénytelen határ, nem pozitív távolság vagy célérték mellett nincs érvényes célsáv. A cél módosítása a minősítést és a célsávot érinti, nem a mért adatokból számolt tényleges Cpk-t. A sáv nem SPC-szabályozási határ. További részletek: [README_CPK.md](README_CPK.md).

### Gage R&R

| Menü | Fájlnév | Nyelv | Típus |
| ---: | --- | --- | --- |
| 1 | `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Fix 6σ, MSA4, EMP |
| 2 | `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Fix 6σ, MSA4, EMP |
| 3 | `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Beállítható cél-Cpk, MSA4, EMP |
| 4 | `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Beállítható cél-Cpk, MSA4, EMP |

A mérési terv mindegyikben 10 darab × 3 kezelő × 3 ismétlés (90 alapmérés), plusz 10 kiegészítő mérési hely. A kiegészítő értékeket az alap R&R számítás nem használja. A konfigurálható változatokban a `GRAPHIQUES MSA!B2` (alapból 1,67) értékét a `FICHIER DE MESU!D264` veszi át. A cél-Cpk nem a GRR elfogadási határa, és nem módosítja az MSA4 vagy EMP alapmutatóit. A nyersadat-, átlag- és szabályozási sávok értelmezését a [README_RANDR.md](README_RANDR.md) ismerteti.

### 2.1. Keresési sorrend

1. Közös hálózati könyvtár vagy a `--template-dir` paraméterben megadott hely.
2. A script vagy EXE saját mappája.
3. Az előző mappa `templates/` alkönyvtára.

A menü a megtalált elérési utat mutatja; a hiányzó sablon `NOT FOUND` jelzésű. A `Q` megszakítja a választást. A Cpk választása az adott futás összes feldolgozott mérési mappájára érvényes.

### 2.2. Indítás

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template-dir "D:\Approved templates" --template base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

| Kapcsoló | Feladat |
| --- | --- |
| `--root PATH` | Mérési gyökérmappa. |
| `--template PATH` | Közvetlen XLSX útvonal vagy feloldható támogatott fájlnév. |
| `--template-dir PATH` | Elsődleges sablonkeresési mappa. |
| `--check` | R&R: ellenőrzés riportgenerálás nélkül. |
| `--no-pause` | A futás végén nincs billentyűre várás; nem szünteti meg az egyéb kérdéseket. |

A relatív elérési utak az aktuális munkamappához képest értendők. Automatizáláshoz egyértelmű teljes útvonal és az adott bemeneti döntéseket kezelő kapcsolók használata javasolt.

## 3. Cpk BASE felépítése

Mindhárom Cpk sablon két lapja a `trial5` és a `Characteristic chart`. A generált riport adatlapja átnevezhető a program által; az ehhez tartozó belső hivatkozásokat a generátor frissíti.

| Elem | Hely |
| --- | --- |
| Forrásazonosító tábla (`CpkSource`, `Product ID`, `Worksheet name`) | `trial5!M1:N2` |
| Termék, eszköz, dátum | `trial5!C2`, `C3`, `I3` |
| Eredmények, előkészített sorok | `trial5!A5:L1000` |
| Jellemzőnév, LSL, USL | `trial5` M, N, O oszlop |
| Nyers mérési mátrix | `trial5` Q:HH oszlop |
| Kiválasztott jellemző | `Characteristic chart!B3` |
| Kiválasztott Cpk | `Characteristic chart!B5` |
| Sávhatárok | `Characteristic chart!F7`, `H7` |
| Cél-Cpk, megengedett szórás, célértékelés | `Characteristic chart!B8`, `D8`, `F8` (konfigurálható változat) |
| Grafikon nyers adatai | `Characteristic chart!B34:B233` |

A `CpkSource` táblanevet, oszlopneveket, helyet, a grafikonlap nevét és a B3 választót ne változtasd meg.

### 3.1. Kapacitás és Excel-formázási tartományok

A BASE 996 előkészített adatsorát (5–1000) szükség esetén a generátor 1000 jellemzőre egészíti ki; mappánként maximum 200 minta olvasható be. A feltételes formázás már a BASE-ban a teljes kapacitásra érvényes, nem a Python állítja át.

| Feltételes formázás (`trial5`) | Régi BASE | Új BASE és generált riport |
| --- | --- | --- |
| Cpk | `B5:B1000` | `B5:B1004` |
| Cp, Cpl, Cpu érvénytelenségi jelzés | `C5:E1000` | `C5:E1004` |
| Nyers mérések | `Q5:HH1000` | `Q5:HH1004` |

A 997–1000. jellemző az 1001–1004. sorba kerül. Az `extend_report_capacity()` a normál stílusokat és az elrendezést kezeli, nem a feltételes szabályokat. A grafikonválasztó segédsorainak végpontja a generált riportban az 1004. sor (`AA5:AA1004`, `AB5:AB1004`).

### 3.2. Képességmutató és tűrés

A Cpk a használható oldali képességmutatók minimuma; negatív eredmény nem változik nullára. A BASE B5 képlete:

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

$$C_{pl}=\frac{\bar{x}-LSL}{3s},\quad C_{pu}=\frac{USL-\bar{x}}{3s},\quad C_{pk}=\min(C_{pl},C_{pu})$$

A riport a teljes minta szórását használja, ezért a Cpk néven jelzett mutató Ppk jellegű. A képességszámításhoz érvényes tűrés, megfelelő numerikus mintasor és pozitív szórás szükséges; nulla tűrésmező nem ad érvényes képességértéket. Egyoldali tűrésnél az adott oldali mutató értelmezhető. Az eredeti méréseket nem kell törölni, ha a mutató nem értékelhető.

## 4. Gage R&R BASE felépítése

| Munkalap | Szerep |
| --- | --- |
| `FICHIER DE MESU` | 100 mérési hely, MSA4 Average & Range, EMP, választható célmutatók. |
| `CAPA VALEO` | Legacy számítás és mérési blokkok (40 sor/jellemző). |
| `CAPA QS9000` | Legacy számítás (20 sor/jellemző). |
| `RECAPITULAT` | Összesítő (egy sor/jellemző). |
| `GRAPHIQUES MSA` | Grafikonok és jellemzőválasztó. |
| `RR NONMEASUREMENT` | Szükség esetén a generátor által hozzáadott, elkülönített nem mérési adatok. |

Az öt eredeti munkalap nevét és a számítási blokkokat őrizd meg.

### 4.1. Dinamikus méretezés

A kiinduló, 50 jellemzőhöz tartozó elrendezés az F:BC oszlopokat használja. A `rr_layout.resize_workbook()` igazítja a mérési, VALEO, QS9000 és összesítő blokkokat, a képleteket, a normál cellastílusokat és a választó segédtábláját a tényleges jellemzőszámhoz. Az aláírási blokk az összesítő adatsorai mögé kerül.

| Jellemzőszám | Mérési oszlopok | Összesítő sorok | Választó segédlistája |
| ---: | --- | --- | --- |
| 24 | F:AC | 8–31 | R5:R28 |
| 50 | F:BC | 8–57 | R5:R54 |
| 51 | F:BD | 8–58 | R5:R55 |
| 200 | F:GW | 8–207 | R5:R204 |
| 860 | F:AGG | 8–867 | R5:R864 |
| 1000 | F:ALQ | 8–1007 | R5:R1004 |

Az Excel oszlopkorlátja alapján az elméleti felső határ 16 379 jellemző. Ez nem igazolt gyakorlati teljesítményhatár. A memória, fájlméret és az Excel számítási ideje is korlátozhat. Az előre beállított feltételes formázási lefedettség ettől különbözik.

### 4.2. Előre rögzített feltételes formázási tartományok

Mind a négy frissített BASE fájl azonos, 1000 jellemzőre kiterjesztett tartományokat tartalmaz:

| Munkalap | Régi BASE | Új BASE és generált riport |
| --- | --- | --- |
| `FICHIER DE MESU`, mérések | `F5:BC104` | `F5:ALQ104` |
| `RECAPITULAT`, R&R % | `K8:K57` | `K8:K1007` |
| `RECAPITULAT`, minősítés | `L8:L57` | `L8:L1007` |
| `CAPA VALEO`, eredmény | `D30:D1990` | `D30:D39990` |
| `CAPA VALEO`, minősítés | `F30:F1990` | `F30:F39990` |
| `CAPA VALEO`, nyers mérések | `D13:M39985` | `D13:M39985` |
| `CAPA QS9000`, eredmény | `I7:I987` | `I7:I19987` |

A már XFD-ig terjedő MSA4/EMP szabályokat és a grafikonlap feltételes szabályait nem kellett bővíteni. A tartomány nem jelent minden cellára érvényes új minősítést: az eredeti szabályképletek feltételei továbbra is meghatározzák, mikor jelenik meg szín. A hosszabb tartomány nem jelent 1000 előre létrehozott számítási blokkot.

1000 jellemző felett a rövidebb szabályok lefedettségét a BASE munkafüzetben, Excelben kell szükség szerint bővíteni. A `rrmain.py` és a `rr_layout.py` a szabályokat nem igazítja sem lefelé, sem felfelé.

### 4.3. Bemenetek és beállítások

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU`, 1–4. sor | Név, LSL, USL, egység |
| 5–94. sor | 90 alapmérés |
| 95–104. sor | 10 kiegészítő mérési hely |
| `D264` | Cél-Cpk átvétele, konfigurálható változatok |
| `D281` | Szabályozási módszer: `A2/D3/D4` vagy `3 sigma` |
| `D282` | EMP H, 2,38 |
| `D283` | A2, 1,02 |
| `D284` | D4, 2,57 |
| `D285` | Xbar határon kívüli minimális arány, 50% |
| `D286` | NDC szorzó, 1,41 |
| 288. sor | EMP külön tűrésmező |
| 320. sor | Mérőeszköz-felbontás |
| 324. sor | Független termékminta szórása |
| `RECAPITULAT!K1:K4` | Termék, azonosító, mérőeszköz, dátum |
| `RECAPITULAT`, M8-tól | Jellemzősorszám |
| `GRAPHIQUES MSA!B2`, `B3` | Cél-Cpk (konfigurálható BASE), jellemzőválasztó |
| `GRAPHIQUES MSA!B128:B227` | Kiválasztott jellemző 100 mérési helye |

A D281 alapértéke az új BASE fájlokban `A2/D3/D4`; a három ismétléshez D3 = 0. Az elnevezés cseréje nem változtatja meg a statisztikai módszert és konstansokat. A régi riportokkal való auditkompatibilitás megmarad. A 288., 320. és 324. sor jellemzőspecifikus értékeit a generátor új beolvasáskor törli; a közös célbeállítást megőrzi. Az EMP külön tűrésmezője nem írja felül a termék LSL/USL határait.

Hiányos mérési kör esetén a `--allow-incomplete` használatakor a `01.dcl`–`10.dcl` darabazonosító fájlnevek megőrzik a hiányzó darab helyét. A régi, nem sorszámozott állománynevek teljes mérési körben, rendezett sorrendben használhatók. A 90 alapmérés és a 10 kiegészítő hely teljességét külön ellenőrizd.

### 4.4. Legacy eredmények védelme

A `guard_legacy_results()` az elkészült riportban ellenőrző képletekkel védi a korábbi VALEO/QS9000 eredményeket. A legacy tűrésarányhoz 90 numerikus alapmérés, változó mérési sor és megfelelő sorrendű, két numerikus határ szükséges. Hiányzó megfigyelés ne váljon érvényes nullává. A nem számítható eredmény üres; az összesítő is figyelembe veszi a számíthatóságot. A tűréstől független MSA4/EMP mutatók saját feltételeik szerint értékelhetők. Ez képletvédelem, nem feltételes formázás.

## 5. Minősítés és színjelmagyarázat

A színek megjelenítését kizárólag a munkafüzet saját szabályai végzik. A numerikus audit nem a cella háttérszínéből dönti el, hogy egy mutató elfogadható-e.

| Általános jelentés | Háttér |
| --- | --- |
| Megfelelő | Világoszöld `#E2F0D9` |
| Nem megfelelő | Világospiros `#FFC7CE` |
| Felülvizsgálandó, ahol van köztes értékelés | Világossárga `#FFF2CC` |
| Nem értékelhető | Világosszürke `#E7E6E6` |

A jelmagyarázat az egységesített értékelési színekre, nem az összes grafikon- és fejlécstílusra vonatkozik. A normál Arial betűstílusok, kiemelések és oldalkialakítás külön kezelhetők.

### 5.1. Nyers adatok (Cpk és R&R)

A nyers adatok minősítése a tényleges termékspecifikáció alapján történik, nem a képességi cél alapján. Egy érvényes tűréshatárra eső érték még tűrésen belüli.

| LSL | USL | Mérés | Elvárt jelzés |
| ---: | ---: | --- | --- |
| 0 | 10 | 5, 0 vagy 10 | Zöld |
| 0 | 10 | −1 vagy 11 | Piros |
| 0 | 0 | 0 | Szürke |
| 100 | 100 | 100 | Szürke |
| 10 | 0 | 5 | Szürke |
| — | — | 5 | Szürke |
| 0 | 10 | Hiányzik vagy nem numerikus | Szürke |
| — | 10 | 5 / 11 | Zöld / piros |
| 0 | — | −1 | Piros |

A `—` hiányzó specifikáció, nem nulla. A szürke nem elfogadott mérés, hanem nem értékelhető állapot. A név nélküli pozíciók nem kapnak mérési minősítést; a névvel ellátott, de fel nem használt Cpk mintacellák szürkék lehetnek.

### 5.2. Cpk minősítés

A fix BASE küszöbe 1,67. A két konfigurálható változatban a `Characteristic chart!B8` pozitív értéke határozza meg az aktuális célt ($T$). A fő adatlap B oszlopában a célhivatkozás:

```excel
INDIRECT("'Characteristic chart'!$B$8")
```

| Érvényes eredmény | Szín |
| --- | --- |
| Cpk ≥ T | Zöld |
| Cpk < T (negatív érték is) | Piros |
| Nem számítható vagy érvénytelen cél | Szürke |

Az angol konfigurálható BASE-ból két régi, fix 1,67-es szabályt eltávolítottunk, hogy ne írják felül a beállítható cél minősítését. A magyar változatban ilyen ütközés nem volt. A fix sablon saját szabályai változatlanul 1,67-et használnak. A grafikonlap külön sávjelzése nem azonos a termék tűrésminősítésével.

### 5.3. R&R minősítés

| Érvényes GRR | Értékelés | Szín |
| --- | --- | --- |
| < 10% | CAPABLE / ALKALMAS | Zöld |
| ≥ 10%, < 30% | REVIEW REQUIRED / FELÜLVIZSGÁLANDÓ | Sárga |
| ≥ 30% | NOT CAPABLE / NEM ALKALMAS | Piros |
| Nem számítható (vagy az adott mutatónál nincs variáció) | Nem értékelhető | Szürke |

A százalékos Excel-cellákban 10% = 0,1 és 30% = 0,3. A köztes tartomány alkalmazásfüggő felülvizsgálatot igényel. A legacy összesítő és az MSA4/EMP eredmények eltérő számíthatósági feltételekhez kötöttek; hiányzó tűrés esetén nem szükségszerű minden mutató szürke. Az NDC, EMP, teljesség, szabályozókártya és cél-Cpk saját szabályokat követnek. Az audit szigorúbb jelzései nem feltétlenül azonosak a riport GRR minősítési színeivel.

### 5.4. Karbantartás Excelben

A BASE másolatán nyisd meg a **Kezdőlap → Feltételes formázás → Szabályok kezelése** ablakot. A megfelelő munkalap összes szabályát jelenítsd meg. Ellenőrizd az alkalmazási tartományt, relatív és abszolút cellahivatkozásokat, a sorrendet, a leállítási feltételeket és az érvénytelen bemenetek kezelését. Célértékhez kötött sablonnál ne adj hozzá a célhivatkozást felülíró fix küszöböt. A grafikonlap és az adatlap szabályait egyaránt ellenőrizd.

Szín vagy tartomány módosításához nem kell Python-kódot módosítani. Ha a numerikus elfogadási politika változik, külön ellenőrizd az audit küszöbértékeit és a riport minősítési képleteit; a megjelenítés önmagában nem változtatja meg az auditot.

## 6. Eltérő vagy hibás tűrések

A generátorok az egyező szerkezetű DCL-fájlok eltérő jellemzőmetaadatait és hibás tűréseit felülvizsgálatra jelezhetik. Az alapértelmezett `--characteristic-mismatch ask` módban a választás:

| Válasz | Hatás |
| --- | --- |
| Y / I | Nyers megfigyelések megtartása numerikus értékelés nélkül az érintett jellemzőnél. |
| S / Enter | Jellemző kihagyása, pozíció megőrzése. |
| N | Riportkészítés megszakítása. |

Az `include` és `skip` mód automatizálja ezt a döntést. A `--ignore-gravir-identifier` a felismert GRAVIR-azonosítókat az `ask` módban nyers megfigyelésként kezeli. A név, sorrend, darabszám és egység szerkezeti ellenőrzése megmarad. A döntések a `cpk_mismatch_audit.csv` vagy `rr_mismatch_audit.csv` állományban követhetők.

Nulla tűrésmezőnél a generátor alapból megtartja az adatokat és jelzi az esetet a limit-auditban. Szigorú tiltáshoz `--strict-limits` használható; ez nem kombinálható a `--accept-inferred` kapcsolóval. A tűréspolitikát a `tolerance_policy.py` és `tolerance_config.json` kezeli; ez független az Excel színeitől. További információ: [README_CPK.md](README_CPK.md), [README_RANDR.md](README_RANDR.md).

## 7. Újraszámítás és nyomtatás

A generátor a riport újraszámítását kéri az Excel megnyitásakor. A Python nem helyettesíti a teljes Excel számítási motort. A mentett gyorsítótár, diagramadat vagy korábbi megjelenítési állapot nem önmagában érvényes eredmény.

| Riport | Grafikonlap generált nyomtatási beállítása |
| --- | --- |
| Cpk, mindhárom változat | A4 fekvő; `A1:L31`; egy oldalra igazítva |
| R&R fix 6σ, EN/HU | A4 álló, 85%; nyolc tervezett nyomtatási terület |
| R&R konfigurálható, EN/HU | A4 álló, 85%; kilenc tervezett nyomtatási terület |

A Cpk adatlap nyomtatási tartománya az A:L oszlopok és a tényleges eredménysorok szerint alakul. A nyersadat-mátrix nem része ennek a tartománynak. A BASE nyomtatási beállításai eltérhetnek a generált riporttól. A lapok tényleges tördelését az Excel és a nyomtató alapján ellenőrizd, beleértve a legacy táblákat és az összesítőt is.

## 8. Audit és elkülönített tesztelés

### Cpk

A [cpk_measurement_audit.py](cpk_measurement_audit.py) külön szintetikus szoftvertesztelési munkafolyamatot támogat. A tesztadatok nem valódi mérési bizonyítékok; a `_SYNTHETIC_TEST_ONLY` jelölésű másolat és `SYNTHETIC TEST AUDIT` munkalap nem használható termékfelszabadításra vagy vevői mérési jegyzőkönyvként. A tesztet tartsd elkülönítve az éles riportoktól. Részletek: [README_CPK.md](README_CPK.md).

### R&R

A frissített [rr_measurement_audit.py](rr_measurement_audit.py) az eredeti riportot csak olvassa. A nyers mérésekből újraszámított mutatókat egyenként értékeli, és a rendelkezésre álló numerikus Excel-cache értékeket összehasonlítja. A jelzésekhez intézkedési javaslatot és interaktív választási lehetőséget ad. A szín, feltételes formázás, grafikon és mérési bizonyíték nem módosul.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx"
python .\rr_measurement_audit.py "C:\Measurements\RR" --non-interactive
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
```

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Teljes mutatószintű audit. |
| `<riport>_FLAGS.csv` | Eltérések, felülvizsgálandó és nem értékelhető mutatók. |
| `<riport>_ACTION_PLAN.csv` | Interaktív felülvizsgálatkor rögzített intézkedések. |

A `--non-interactive` nem készít intézkedési tervet. A hiányzó Excel-cache nem akadályozza önmagában a mérésekből történő számítást, de az adott érték összevetése nem végezhető el. A teljes küszöb- és kapcsolólista a [README_RANDR.md](README_RANDR.md) dokumentumban van. Az intézkedések célja a mérési rendszer vagy folyamat tényleges javítása és ellenőrzése, nem az eredeti mérési értékek átírása.

## 9. Telepítési és regressziós ellenőrzés

- A három Cpk és négy R&R XLSX fájlt az új generátorokkal együtt telepítsd; a NAS és a helyi példányok verziója egyezzen.
- Excelben nyisd meg, számoltasd újra a próbariportot, és vizsgáld meg a határon lévő, határon kívüli, hiányzó, egyoldali és nulla tűrésmezős méréseket.
- A két konfigurálható Cpk BASE esetén próbálj ki az 1,67 alapértéknél kisebb és nagyobb pozitív B8 célt. Az adatlap és a grafikonlap minősítésének a célt kell követnie; a mért Cpk nem változhat.
- A konfigurálható R&R változatok B2 célját és a D281 módszerválasztót külön teszteld. Ellenőrizd, hogy a célérték nem írja át az MSA4/EMP alapmutatókat.
- R&R: ellenőrizd az 50., 51. és 1000. jellemzőt, a VALEO/QS9000 hivatkozásokat, az összesítőt, a választót és az aláírási blokkot. 1000 felett ellenőrizd és szükség esetén bővítsd a BASE formázási tartományait.
- Cpk: ellenőrizd a 997–1000. jellemzőket az 1001–1004. sorban és a 200. mintát a HH oszlopban.
- Az Excel szabálykezelőjében hasonlítsd össze a BASE és a generált riport feltételes szabályait és alkalmazási tartományait. A generálás nem változtathatja meg őket.
- Ellenőrizd a numerikus audit CSV-ket, a nyomtatási előnézetet és az újranyitást. Zárd be a kimeneti fájlt az újragenerálás előtt.

A generátorok forrásának gyors ellenőrzése PowerShellben (az alábbi keresésnél nem várható találat az eltávolított feltételes formázási kódra):

```powershell
Select-String -Path .\cpkmain.py,.\rrmain.py,.\rr_layout.py -Pattern 'conditional_formatting','FormulaRule','CellIsRule','resize_result_formatting'
```

Ez szöveges ellenőrzés, nem helyettesíti a generálás utáni munkafüzet-összehasonlítást. A régi EXE nem frissül a Python-fájlok cseréjétől; szükség esetén az új modulokkal építsd újra.

### 9.1. Ellenőrzött BASE állományok

A 2026. december 18-i frissítéshez tartozó helyi XLSX-fájlok csomagszerkezete és feltételes formázási definíciói alapján:

| BASE | Feltételes szabályok száma | Grafikonok |
| --- | ---: | ---: |
| `base_Cpk_6sigma_EN.xlsx` | 29 | 1 |
| `base_Cpk_configurable_target_EN.xlsx` | 32 | 1 |
| `base_Cpk_configurable_target_HU.xlsx` | 32 | 1 |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | 111 | 9 |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | 111 | 9 |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | 120 | 10 |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | 120 | 10 |

A hét ellenőrzött BASE nem tartalmaz külső munkafüzet-hivatkozási csomagrészt. A táblázat a helyi frissített fájlokra, nem egy korábbi ZIP vagy a távoli GitHub bináris állományaira vonatkozik. A szabálydefiníciók ellenőrzése nem Excel-renderelési vagy teljes DCL/Windows EXE regressziós teszt; ezeket az éles telepítés előtt külön kell elvégezni.

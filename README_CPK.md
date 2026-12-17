# Cpk – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [R&R](README_RANDR.md)

## 1. Mit vizsgálunk?

A folyamatképesség azt mutatja meg, hogy a gyártás során mért értékek mennyire férnek bele az előírt tűrésbe. Két dolog számít: hol van a mérések átlaga a tűréshatárokhoz képest, és mekkora a szórás. Ehhez olyan darabokat kell mérni, amelyek jól jellemzik a gyártást.

A program a teljes minta szórásával számol. Ezért a riportban Cp és Cpk néven szereplő mutatók a számítás módja alapján Pp és Ppk jellegűek. A klasszikus Cp és Cpk számításához a folyamaton belüli szórást kell megfelelően becsülni.

> [!IMPORTANT]
> A Cpk- és az R&R-méréseket külön mappában tárold. Ugyanannak a darabnak az ismételt mérése elsősorban a mérőrendszer ingadozását mutatja. Ha a darabok közötti különbség kimarad, túl kedvező Cpk-értéket kaphatsz. A program nem ellenőrzi, hogy különálló darabokat mértél-e, hogy megfelelő-e a mintavétel, vagy hogy stabil-e a gyártás.

## 2. Indítás és sablonválasztás

A programhoz Python 3.9 vagy újabb verzió és az `openpyxl` csomag szükséges. A `cpkmain.py` mellett legyen elérhető a `tolerance_policy.py` modul. A program a már rendelkezésre álló `.xlsx` sablonokat használja; nem kell kézzel bővítened őket. A telepítésről és a sablonok előkészítéséről a [főoldalon](README.md) és az [Excel-sablonok útmutatójában](README_TEMPLATES.md) olvashatsz.

| Sablonfájl | Nyelv | Mit mutat a grafikon? |
| --- | --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Angol | A mért átlag körüli ±3 szórásnyi sávot. |
| `base_Cpk_configurable_target_EN.xlsx` | Angol | A beállított Cpk-célértékhez tartozó célsávot. |
| `base_Cpk_configurable_target_HU.xlsx` | Magyar | A beállított Cpk-célértékhez tartozó célsávot. |

A három sablon ugyanúgy számolja a képességmutatókat. A különbség a grafikon határvonalaiban, az értékelési küszöb beállításában és a feliratok nyelvében van.

Sablonválasztó menüvel, illetve közvetlenül megadott sablonnal:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_HU.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_EN.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
```

A program a `--root` kapcsolóval megadott mappában és az összes almappájában keres. Ha nem adsz meg mappát, a program vagy az EXE saját mappájából indul. Minden olyan mappához külön riport készül, amely közvetlenül DCL-fájlokat tartalmaz. Nincs külön `--recursive` vagy `--check` kapcsoló a Cpk-riport készítéséhez. Az archív DCL-másolatokat, az R&R-méréseket és a tesztadatokat tartsd a keresett mappán kívül.

| Korlát | Érték |
| --- | ---: |
| Elfogadott DCL-fájlok száma mappánként | 200 |
| Jellemzők száma DCL-fájlonként | 1000 |
| Elkészült riport | `Cpk_<termék>.xlsx` mappánként |

Egyetlen mérésből nem számítható mintaszórás és képességmutató. A program 2–29 elfogadott minta esetén figyelmeztet. A szükséges mintaszámot azonban a jóváhagyott vizsgálati terv alapján határozd meg. A program nem bontja automatikusan kisebb csoportokra a mintákat. A sablon eredetileg 996 jellemzőhöz tartalmaz előkészített sorokat (5–1000. sor). A frissített generátor ezt a betöltött munkafüzetben 1000 jellemzőre (az 1004. sorig) bővíti: átveszi a sorok formázását, kiterjeszti az ismert feltételes formázási tartományokat és a grafikonválasztót. A forrásként használt sablonfájl nem változik.

A program minden feldolgozott mappánál bekéri a termék megnevezését és a mérőeszköz azonosítóját. Ezek a riport C2 és C3 cellájába kerülnek, a futtatás dátuma pedig az I3 cellába.

### Kapcsolók

| Kapcsoló | Mire való? |
| --- | --- |
| `--root PATH` | Megadja, melyik mappából induljon a keresés. |
| `--template PATH` | Megadja az XLSX-sablon útvonalát vagy a három támogatott fájl egyikének nevét; kimarad a választómenü. |
| `--template-dir PATH` | Másik sablonmappát ad meg a NAS helyett. |
| `--tolerance-config PATH` | Megadja a közös tűrésbeállításokat tartalmazó JSON-fájlt. |
| `--strict-limits` | Megállítja az adott mappa riportkészítését, ha a közös tűréspolitika felülvizsgálatra jelöl egy megmaradt specifikációt (például nulla szélességű tűrés). |
| `--accept-inferred` | Megmaradt kompatibilitási kapcsoló. A nulla szélességű tűrés megtartásához már nem szükséges; nem javítja az eltérő vagy hibás határokat. |
| `--characteristic-mismatch ask` | Eltérő vagy hibás jellemzőadatoknál kérdez (alapértelmezés). |
| `--characteristic-mismatch include` | Az érintett jellemzőt kérdés nélkül csak nyers szöveges adatként tartja meg. |
| `--characteristic-mismatch skip` | Az érintett jellemzőt kérdés nélkül kihagyja. |
| `--ignore-gravir-identifier` | A felismert GRAVIR-azonosítókat numerikus elemzés nélkül tartja meg; `ask` módban az ilyen azonosítók eltéréseit automatikusan elfogadja. |
| `--quiet` | Nem jeleníti meg a hibakereséshez használt üzeneteket. |
| `--no-pause` | Kilépéskor nem vár billentyűnyomásra. |
| `--help` | Megjeleníti a súgót. |

A `--strict-limits` és a `--accept-inferred` nem használható együtt.

### Hol keresi a program a sablont?

Ha nem adsz meg `--template` kapcsolót, a program futtatásonként egyszer megjeleníti a következő választómenüt:

```text
SELECT CPK TEMPLATE
1. base_Cpk_6sigma_EN.xlsx
2. base_Cpk_configurable_target_EN.xlsx
3. base_Cpk_configurable_target_HU.xlsx
Select template number (Q = cancel):
```

A menüben a fájlok tényleges elérési útja is látszik. Ha egy fájl nem található, a program `NOT FOUND` jelzést ad. A választott sablont használja a futtatás során az összes feldolgozott DCL-mappához. `Q` választásával megszakíthatod a futtatást riportkészítés nélkül.

A közös sablonmappa:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

Mindhárom fájlnévhez ugyanaz a keresési sorrend: a közös NAS-mappa (vagy a `--template-dir` mappa), a program/EXE saját mappája, végül annak `templates/` almappája. Ha megadott útvonalon létező XLSX-fájlt adsz át a `--template` kapcsolóval, az elsőbbséget élvez. Ha csak a támogatott fájlnevet adod meg, a program a fenti sorrendben keresi.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template-dir "C:\Templates"
python .\cpkmain.py --root "C:\Measurements\CPK" --template base_Cpk_configurable_target_HU.xlsx
```

A `--root` a mérési adatok helye, a `--template-dir` a sablonoké. A két mappa nem feltétlenül azonos. A `--template` csak a sablonválasztást kapcsolja ki; a termékadatokat és az esetleges eltéréseket a program továbbra is bekéri.

### EXE készítése Windows alatt

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\cpk_gecc.exe --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
```

A JSON-fájl és az Excel-sablon az EXE mellett külön fájlként használható; nem kerülnek automatikusan az EXE-be. A `tolerance_policy.py` modult az EXE tartalmazza. A kilépési kód 0 sikeres futtatáskor vagy szabályos felhasználói megszakításkor, 1 feldolgozási hiba esetén, 2 hibás parancssori beállításnál. Megszakításkor a 0 kód önmagában nem jelenti azt, hogy elkészült az összes riport. Frissítés után az EXE-t újra kell készíteni.

## 3. A DCL-fájlok előkészítése

Ha már megfelelő DCL-fájlokkal rendelkezel, nincs szükség Excel-konverzióra.

### Tracey XLSX → DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) a Tracey-export A:H oszlopát olvassa: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. Minden nem üres munkalaphoz külön almappát készít. A mérési futásokat azonosító, dátum és folyamatszám szerint választja szét. A DCL-fájlnévben szerepel a sorozatszám és a mérés időpontja. A fejlécben lehetnek helykitöltő adatok, ezért az eredeti Excel-exportot is őrizd meg.

```powershell
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --no-pause
```

Az első parancs csak ellenőrzi a bemenetet, a második létrehozza a DCL-fájlokat. `--input` nélkül a `--root` mappában keresi a legutóbb módosított, nevében `src` szöveget tartalmazó XLSX-fájlt. Az alapértelmezett célmappa `dcl__output`. A `--target` alapértéke 50: ez a várt fájlok száma, nem hiányzó adatok pótlására szolgál. Az újbóli exportálás felülírhatja az azonos nyers DCL-fájlokat. A konverter nem számolja ki a tűréshatárokat, nem bontja szét az optikai koordinátákat, és nem fogadja el a megjelölt szintetikus fájlokat vagy auditlapot tartalmazó bemeneteket.

### Wide / HVCH XLSX → DCL

A `dcl_gen_from_wide(hvch_type).py` ([wide konverter útmutatója](README_WIDE_EXPORT.md)) olyan Excel-exportot olvas, amelyben egy sor egy mérési futás, a jellemzők pedig MIN / mért érték / MAX oszlophármasban szerepelnek. A B oszlop a sorozatszám, az E oszlop a mérési időpont. A forrás és a cél útvonalát a program elején kell beállítani; itt nincs Tracey-féle `src` keresés. A DCL `nom_nom` jelölése abszolút tűréshatárokat jelez, ha más beállítás ezt nem írja felül.

Cpk-hoz csak a gyártást jól jellemző, különálló darabok adatait használd. Az R&R újraméréseit és az `extra/` mappában félretett fájlokat ne tedd a Cpk keresési mappájába.

### Kísérőadatok javítása, ha szükséges

```powershell
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --check --no-pause
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --no-pause
```

A csere az almappákra is kiterjed, és több `--replace` is megadható. Az első CSV-rekord védett; alapból a mezők száma, a mérési érték és a státusz sem változhat. Írás előtt a program megerősítést kér, és `.dcl.bak` biztonsági másolatot készít, meglévő mentés felülírása nélkül. Ha a futtatás közben hiba történik, a már elvégzett cseréket nem feltétlenül vonja vissza. A `--allow-measurement-edits` csak engedélyezett formátumátalakításhoz használható, nem a mért eredmények utólagos javításához.

### Optikai koordináták szétválasztása

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --apply --backup --no-pause
```

Az ismert `CIEX`, `CHROMACITY` és `CHROMATICITY` végű jellemzők koordinátapárjaiból külön `_X` és `_Y` rekord készül. A pontosság és az eredeti státusz megmarad. A program egységesíti a felismert optikai hiányjelzőket, de nem töröl valódi tűréshatárt. Ismeretlen vagy idézőjeles összetett rekordot nem ír át bizonytalan módon. A CIE xy tartományon kívüli érték csak figyelmeztetést eredményez, nem automatikus korrekciót. A `--root` fájl vagy mappa is lehet. Mivel az átalakítás az eredeti fájlban történik, használd a `--backup` kapcsolót.

A `dcl_audit.csv` és a `dcl_chroma_summary.csv` fájlban ellenőrizheted az eredményt. A Cpk-riport készítője önmagában nem választja szét az X/Y adatokat.

## 4. Hogyan kerülnek az adatok az Excelbe?

A DCL fejlécét hatmezős rekordok követik: státusz, tesztnév, mért érték, névleges érték, eredeti alsó és felső határ. A program fájlnév szerint rendez, és az első DCL-t használja összehasonlítási alapnak. Az azonos nevű, de külön sorban szereplő jellemzők külön maradnak.

### 4.1. Szerkezeti ellenőrzés

A DCL-ekben a jellemzők száma, neve és sorrendje egyezzen. Ha a fájl szerkezete eltér, a program az egész érintett DCL-t kihagyja; nem próbálja átrendezni a rekordokat. Hibás rekord vagy az elemzésben megtartott jellemzők eltérő mértékegysége az adott mappa feldolgozását megállíthatja. Automatikus mértékegység-átváltás nincs.

### 4.2. Eltérő névleges érték, LSL vagy USL

Ha a jellemzők neve és helye egyezik, de a névleges érték vagy a nyers alsó/felső határ különbözik, már nem kell emiatt az egész DCL-fájlt elutasítani. A program jellemzőnként egyszer kér döntést. Akkor is kérdez, ha az egyébként egyező jellemző specifikációjának kiszámítása `ValueError` hibát ad (például a számított LSL nagyobb az USL-nél).

Példa eltérő határokra, szemléltető adatokkal:

```text
[REVIEW] Characteristic #124: R15
  Inconsistent raw LSL/USL between DCLs
  Reference (001.dcl): nominal='100', LSL='5', USL='5'
  Example   (011.dcl): nominal='100', LSL='10', USL='10'
  Continue? [Y/I] Include raw only / [S] Skip characteristic / [N] Stop run (Enter = Skip):
```

| Válasz | Eredmény |
| --- | --- |
| `Y` vagy `I` | Folytatás: a jellemző neve és nyers mérési értékei szövegként megmaradnak a riportban. A számított tűréshatárok és statisztikai eredmények üresek. |
| `S` vagy Enter | A jellemző kimarad; a helye üres marad, a következő sorok nem tolódnak el. |
| `N` | A teljes futtatás megszakad. Az aktuális mappa meglévő riportja nem változik. A korábban elkészült riportok megmaradnak. |

A döntés és az érintett fájlok nyers adatai a `cpk_mismatch_audit.csv` fájlba kerülnek. A `Y`/`I` nem azt jelenti, hogy az első DCL határait a program minden más mérésre is alkalmazza. Különböző specifikációkból nem számol közös Cpk-t.

A `--characteristic-mismatch include` vagy `skip` kapcsolóval az eltérésekről kérdés nélkül dönthetsz. Az alapértelmezett `ask` módban, ha nincs elérhető konzolbemenet, az érintett jellemző kimarad.

### 4.3. GRAVIR és más azonosítók

A `[GRAVIR]` jellemzőnél előfordulhat, hogy a névleges érték termékazonosító, az alsó és felső nyers határ pedig egyaránt `0`. Az azonosító eltérése önmagában nem numerikus mérési eltérés. Alapból ugyanúgy megjelenik az eltérés kezelése, mint bármely más jellemzőnél.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --ignore-gravir-identifier
```

A kapcsoló azokat a pontosan `[GRAVIR]` nevű rekordokat ismeri fel, amelyek névleges értéke betűket és számokat tartalmaz, és mindkét nyers határa `0`. Az ilyen rekordot a program nyers azonosítóként kezeli; `ask` módban a felismert azonosítók egymás közötti eltéréseinél nem kér külön megerősítést. Az egyéb eltérések kezelése változatlan. Az `include`/`skip` módok továbbra is a felülvizsgált eltérésekhez megadott döntést követik. Más nevű, de hasonló azonosító is kezelhető az általános `I`/`S`/`N` választással.

### A három Cpk-sablon közös felépítése

Érintett sablonok: `base_Cpk_6sigma_EN.xlsx`, `base_Cpk_configurable_target_EN.xlsx`, `base_Cpk_configurable_target_HU.xlsx`.

A három sablon alapelrendezésében két munkalap van: `trial5` és `Characteristic chart`. A riport készítésekor a program a `trial5` helyett a termékhez igazított lapnevet használja.

| Hely a mérési adatlapon | Tartalom |
| --- | --- |
| A:L, 5–1004. sor (generált riport) | Jellemző, Cpk, Cp, Cpl, Cpu, átlag, szórás, maximum, minimum, terjedelem, LSL, USL. |
| M:O, 5–1004. sor (generált riport) | Jellemzőnév és a kiszámított alsó, felső tűréshatár. |
| P | Elválasztó oszlop. |
| Q:HH, 5–1004. sor | Legfeljebb 200 minta; egy oszlop egy minta. |
| M1:N2 | A `CpkSource` tábla (`Product ID`, `Worksheet name`). |

A `CpkSource` tábla alapján találja meg a program a forráslapot. Az új lapnevet az N2 cellában is frissíti. Ne nevezd át kézzel a lapot úgy, hogy az N2 cella ne a tényleges lapnévre mutasson. A táblanevet és az angol belső oszlopneveket a magyar sablonban is meg kell tartani.

| Hely a `Characteristic chart` lapon | Tartalom |
| --- | --- |
| B3 | Jellemzőválasztó: négyjegyű sorszám és jellemzőnév. |
| B4 | A forráslap neve. |
| B5, D5, F5, H5 | Cpk, Cp, Cpl, Cpu. |
| J5, L5 | Numerikus minták száma, tűrésen kívüli értékek száma. |
| B6, D6, F6, H6, J6, L6 | Átlag, szórás, minimum, maximum, terjedelem, tűrésmező szélessége. |
| B7, D7 | LSL, USL. |
| F7, H7 | A választott sablon szerinti alsó és felső sávhatár. |
| J7, L7 | Átlagos mozgó terjedelem és a sávon kívüli mérések száma. |
| B8, D8, F8 | Csak a két beállítható célértékű sablonban: cél-Cpk, megengedett szórás és Cpk-értékelés. |

A B3 cellában válaszd ki a jellemzőt. A sorszám miatt az azonos nevű jellemzők is külön kiválaszthatók. A segédlista az AA5:AA1004 tartományig bővül, a 1000. jellemző így elérhető. A kihagyott jellemzők helyén üres listaelem maradhat; a program induláskor lehetőség szerint értékelhető jellemzőt választ. A grafikon a mérési értékeket, az átlagot, az elérhető tűréshatárokat és a sablonhoz tartozó sávot mutatja.

A szöveges vagy hiányzó mérés nem válik nullává. A felismert folyamatlépések, szöveges azonosítók és tűréshatár nélküli, szétválasztott koordináták számítása kimaradhat. A generált riport hiányos, nem numerikus, állandó mintasorhoz vagy nulla szélességű tűréshez nem ad képességmutatót. Az átlag és más leíró adatok ettől még elérhetők lehetnek.

A sablon önálló, kézi használatánál a képességképletek a kitöltött cellákat ellenőrzik. A program által készített riport ennél szigorúbb: minden elfogadott mintaoszlopban numerikus értéket vár az adott jellemzőhöz. A kézi riportnál ezért külön ellenőrizd a minták hiánytalanságát.

A valódi, tűrésen kívül eső numerikus gyártási méréseket ne töröld csak azért, mert a státuszuk `FAIL`.

## 5. Mit jelentenek a számított értékek?

A következő képességképletek mindhárom sablonra vonatkoznak:

- `base_Cpk_6sigma_EN.xlsx`
- `base_Cpk_configurable_target_EN.xlsx`
- `base_Cpk_configurable_target_HU.xlsx`

### Átlag és mintaszórás

Ha $n$ mérésünk van, és az egyes mért értékek $x_i$-vel vannak jelölve, akkor az átlag:

$$
\bar{x}=\frac{1}{n}\sum_{i=1}^{n}x_i
$$

A mintaszórás:

$$
s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}
$$

Az Excel a `STDEV` függvénnyel a teljes minta szórását számolja. A normális eloszlásnál az átlag körüli $\pm1\sigma$, $\pm2\sigma$ és $\pm3\sigma$ tartományba elméletileg az értékek mintegy 68,27%, 95,45% és 99,73%-a esik. A teljes $6\sigma$ szélesség az átlagtól mindkét irányban $3\sigma$. Ezek elméleti arányok, nem garantált gyártási kihozatali értékek.

### Cp, Cpl, Cpu és Cpk

| Mutató | Képlet | Mit mutat? |
| --- | --- | --- |
| Cp | $C_p=\frac{USL-LSL}{6s}$ | A tűrésmező szélességét a minta szórásához képest. |
| Cpl | $C_{pl}=\frac{\bar{x}-LSL}{3s}$ | Az átlag helyzetét az alsó tűréshatárhoz képest. |
| Cpu | $C_{pu}=\frac{USL-\bar{x}}{3s}$ | Az átlag helyzetét a felső tűréshatárhoz képest. |
| Cpk | $C_{pk}=\min(C_{pl},C_{pu})$ | A kedvezőtlenebb oldali képességmutatót, ha mindkét határ adott. |

Az LSL az alsó, az USL a felső tűréshatár. Cp csak két megfelelő sorrendű határból számítható. Egyetlen megadott határnál a Cpk az elérhető Cpl vagy Cpu értékével egyezik meg. Ha nincs használható határ vagy pozitív szórás, nem számítható képességmutató. Mivel itt a teljes mintaszórás szerepel, a számítás Pp/Ppk jellegű.

### Negatív Cpk – mit jelent?

A három Excel-sablon és a jelenlegi `cpkmain.py` egyaránt megtartja a negatív Cpk-értéket. A riport B5 cellájának képlete:

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

Ha egyik oldali mutató sem számítható, a cella üres marad. A negatív Cpk azt jelenti, hogy a mérések átlaga valamelyik tűréshatáron kívül van. Nem a szórás negatív. A nullára korlátozás elrejtené, hogy az átlag milyen messze került a határtól.

Példa: $LSL=90$, $USL=110$, $s=1$.

| Átlag | Cpk | Az átlag helyzete |
| ---: | ---: | --- |
| 100 | 3,333 | A két határ között. |
| 110 | 0 | A felső határon. |
| 112 | −0,667 | A felső határon kívül. |
| 115 | −1,667 | Még távolabb a felső határtól. |

A korábbi, nullára korlátozott számítást ismertető szöveg már nem felel meg a jelenlegi kódnak. Régebbi sablonban még előfordulhat ilyen felirat. Az elkészült riport B oszlopában a frissített generátor a fenti, előjeles képletet írja be; az auditprogram is előjeles minimumot számol.

### 6σ grafikon – a mért szórás alapján

**Sablon:** `base_Cpk_6sigma_EN.xlsx`

A grafikon a tényleges mért átlag és mintaszórás alapján rajzolja meg az alsó és felső sávhatárt:

$$
LCL=\bar{x}-3s,\qquad UCL=\bar{x}+3s
$$

A határokat a `Characteristic chart!F7` és `H7` cella számolja. A Cpk színezésének rögzített küszöbe 1,67. Ez a küszöb nem módosítja a grafikon sávját. A sablon LCL és UCL néven jelöli a sávot, de az a teljes mintaszórásból készül; nem helyettesít egy megfelelően felépített SPC-szabályozókártyát. A hiányzó tűréshatár nem jelenik meg a grafikonon.

### Beállítható cél-Cpk – a kívánt képesség alapján

**Sablonok:** `base_Cpk_configurable_target_EN.xlsx` és `base_Cpk_configurable_target_HU.xlsx`.

A `Characteristic chart!B8` cellában állítható be a pozitív cél-Cpk, alapértéke 1,67. Jelölje ezt $T$. Ha mindkét tűréshatár ismert, az átlag távolsága a közelebbi határtól:

$$
d=\min(\bar{x}-LSL,USL-\bar{x})
$$

Egyoldali tűrésnél csak a megadott határtól mért távolságot használjuk. Ha $d>0$, az adott célértékhez megengedett legnagyobb szórás (D8):

$$
s_{\max}=\frac{d}{3T}
$$

A grafikon célsávja (F7 és H7):

$$
\bar{x}-\frac{d}{T}\qquad\text{és}\qquad\bar{x}+\frac{d}{T}
$$

Ha nincs tűréshatár, az átlag a határon vagy azon kívül van, illetve a célérték nem pozitív szám, a célsáv üres marad. Az F8 cella a tényleges Cpk-t hasonlítja össze a céllal. Angolul `PASS` / `FAIL`, magyarul `MEGFELEL` / `NEM FELEL MEG` jelenik meg, ha az értékelés számítható.

A célérték módosítása a célsávot, az értékelést és a Cpk színezésének küszöbét változtatja meg. A mérésekből számított Cp és Cpk nem változik. A célsáv nem SPC-szabályozási határ és nem terméktűrés; a célsávon kívüli érték még lehet tűrésen belül.

### Minőségi tartalék (CQ)

A $3s$ sáv és a tűréshatár között fennmaradó távolság:

$$
CQ_U=USL-\bar{x}-3s
$$

$$
CQ_L=\bar{x}-3s-LSL
$$

$$
CQ=\min(CQ_U,CQ_L)
$$

Ezek magyarázó mutatók, nem külön oszlopok a három Cpk-sablonban. A magas Cpk önmagában nem igazolja a folyamat stabilitását.

### Színezés a riportban

A következő szabályok mindhárom egységesített Cpk-sablonra vonatkoznak: `base_Cpk_6sigma_EN.xlsx`, `base_Cpk_configurable_target_EN.xlsx`, `base_Cpk_configurable_target_HU.xlsx`. A generátor a Cpk-eredmények színét maga is beállítja. A többi cella feltételes színezése a kiválasztott XLSX-sablontól függ; az új soroknál az ismert tartományokat bővíti.

| Szín | Háttér | Cpk-eredmény | Egyedi mérési érték |
| --- | --- | --- | --- |
| Zöld | `#E2F0D9` | Eléri vagy meghaladja a célértéket. | Az érvényes tűréshatáron belül vagy pontosan a határon van. |
| Piros | `#FFC7CE` | A célérték alatt van, a negatív Cpk is ide tartozik. | A megadott tűréshatáron kívül van. |
| Szürke | `#E7E6E6` | Nem számítható index vagy érvénytelen célérték. | Hiányzó/nem numerikus mérés, mindkét határ hiánya, fordított vagy nulla szélességű tűrés. |
| Sárga | `#FFF2CC` | Nem külön Cpk-minősítés. | A grafikon külön sávjelzése figyelmeztethet a célsávon vagy a mért sávon kívüli adatra. |

Egyetlen megadott, érvényes határ esetén az egyedi mérés az alapján értékelhető. A nem használt jellemzősorok nem kapnak Cpk-minősítést. A színezés nem helyettesíti a mérési és statisztikai ellenőrzést. A legutóbb egységesített sablonok Arial betűtípust és a normál adatcellákban 10 pontos méretet használnak. Régebbi sablon esetén a nyers adatok vagy a grafikon eltérően jelenhet meg.

A generált riport ismert feltételes formázási tartományai: B5:B1004 (Cpk), C5:E1004 (képességmutatók), Q5:HH1004 (nyers adatok). A grafikon lapon a nyers adatok helye B34:B233. A `Characteristic chart!B8` mindkét konfigurálható változatban a Cpk célértéke; a fix 6σ sablonnál a küszöb 1,67.

## 6. Hogyan számolja a program a tűréshatárokat?

A Cpk- és az R&R-program közös szabályokat használ: [tolerance_policy.py](tolerance_policy.py) és [tolerance_config.json](tolerance_config.json). A Cpk-program először a külön megadott beállításfájlt, majd a DCL-mappában, a keresés kezdőmappájában és a program/EXE mappájában lévő JSON-t keresi. Ha nincs ilyen fájl, a beépített szabályt használja. Egyszerre egy beállításfájllal dolgozik, a fájlokat nem egyesíti.

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

A szabályok sorrendje: jellemző sorszáma (1-től) → pontos név → teljes névre illeszkedő reguláris kifejezés → `nom_nom` jelölés → numerikus névleges értékhez tartozó alapbeállítás. A név összehasonlításánál nem számít a kis- vagy nagybetű. Ütköző abszolút és relatív minták hibát okozhatnak.

A `relative` és a `percent` százalékos tűrést jelöl; az `absolute` közvetlenül megadott határértéket. A `require_explicit` esetén a numerikus névleges értékhez külön meg kell adni az értelmezési módot. A `%` jel százalékos értelmezést választ; az abszolút beállítással való ütközés hiba.

Ha $N$ a névleges érték, $p_L$ az alsó és $p_U$ a felső százalékos eltérés nagysága, akkor:

$$
LSL=N-\frac{\lvert N\rvert p_L}{100},\qquad USL=N+\frac{\lvert N\rvert p_U}{100}
$$

Abszolút módban a megadott határérték változtatás nélkül kerül a riportba. A `-1` csak százalékos módban hiányjelző, abszolút módban valódi szám is lehet. A `-`, üres érték, `nan`, `n/a`, `none`, `null` hiányt jelent. Ha a névleges érték nem numerikus, és nincs megfelelő értelmezési szabály, a program nem állít elő kiszámított tűréshatárt.

| Névleges / alsó / felső | Értelmezés | LSL / USL |
| --- | --- | --- |
| 100 / 5 / 10 | Százalékos | 95 / 110 |
| 100 / 95 / 110 | Abszolút | 95 / 110 |
| nom_nom / 0.1 / 0.2 | Abszolút | 0,1 / 0,2 |
| 100 / -1 / 10 | Százalékos | üres / 110 |
| 0 / 10 / 10 | Százalékos | 0 / 0, ellenőrizni kell |
| - / 890 / 1105 | Nincs külön szabály | nincs számított határ |

### Nulla szélességű, hiányzó és hibás tűrések

Ha $USL=LSL$, a tűrésmező szélessége nulla. A program alapesetben megtartja a numerikus méréseket és a határokat, a `cpk_limit_audit.csv` fájlban jelzi a felülvizsgálat szükségességét, és folytatja a riport készítését. A Cp, Cpk, Cpl és Cpu cella üres marad. A leíró statisztikák, például az átlag és a szórás, számíthatók, ha van hozzájuk elegendő adat. A megfelelő sablonban az ilyen mérések szürke hátterűek.

- Ha csak az egyik határ hiányzik, az elérhető oldali képességmutató számítható. Ha mindkettő hiányzik, nincs képességmutató.
- Ha a számított határok sorrendje fordított, egy határ érvénytelen szám, vagy a százalékos eltérés negatív (a `-1` hiányjelző kivételével), a program az érintett jellemzőről az előző fejezet szerint döntést kér. Nem javítja ki a specifikációt találgatással.
- A `--strict-limits` leállítja az adott mappa riportkészítését, ha a döntések után megmaradt specifikációk között felülvizsgálandó van, így például egy numerikus, nulla szélességű tűrés. Ez a kapcsoló nem helyettesíti az eltérések interaktív kezelését.

A `--accept-inferred` megmaradt, de a nulla szélességű tűrések alapértelmezett megtartásához már nem szükséges. Nem változtatja meg a tűrésszámítást, és nem engedélyezi különböző határok együttes használatát. X/Y szétválasztás után ellenőrizd a sorszám alapján megadott felülírásokat, mert a jellemzők helye megváltozhat.

A [minta DCL](sample%20dcl.dcl) tartalmaz olyan optikai intenzitáshatárokat, amelyekhez nincs névleges érték, és további HAMEG lépéseket is. A jelenlegi alapbeállítás nem mindegyikhez ad értelmezési szabályt. Az abszolút határokat és a folyamatlépések besorolását csak a jóváhagyott teszterbeállítások alapján egészítsd ki. Ne találj ki hiányzó határértéket. Ez az útmutató nem változtat a JSON-fájl tartalmán.

## 7. Elkészült fájlok és ellenőrzés

| Fájl | Mit találsz benne? |
| --- | --- |
| `Cpk_<termék>.xlsx` | Az elkészült Excel-riport. |
| `cpk_sources.csv` | Melyik elfogadott DCL melyik Excel-oszlopba került. |
| `cpk_dcl_filter_audit.csv` | Mely fájlokat fogadta el vagy hagyta ki a program, és miért. |
| `cpk_limit_audit.csv` | Eredeti és számított határok, a számítási mód megjelölésével. |
| `cpk_mismatch_audit.csv` | Jellemzőnkénti Include/Skip/Stop döntés, referencia és tényleges névleges érték, nyers határok, mérés és az eltérés oka. |
| `cpk_characteristic_audit.csv` | A jellemzők besorolása, a mérések száma és a számíthatóság. |
| `merged.txt`, `limits.txt` | Az összegyűjtött mérési és határadatok. |

A jellemzők ellenőrzése során az alábbi jelölésekkel találkozhatsz:

| Jelölés | Jelentés |
| --- | --- |
| `SKIPPED_BY_REVIEW` | Felhasználói vagy automatikus döntés alapján kihagyott jellemző. |
| `INCLUDED_RAW_ONLY` | Csak nyers szöveges adatként megtartott jellemző. |
| `EXCLUDED_NONMEASUREMENT` | Nem numerikus mérési jellemzőként kezelt rekord. |
| `ZERO_WIDTH` | Nulla szélességű tűrés. |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányos vagy nem numerikus mintasor. |
| `INSUFFICIENT_OR_CONSTANT` | Túl kevés adat vagy azonos értékekből álló mintasor. |
| `NO_NUMERIC_SPEC` | Nincs használható numerikus tűréshatár. |
| `NUMERIC_CANDIDATE` | Képességszámításra alkalmasnak jelölt adat; nem termékjóváhagyás. |

Ha egy mappa feldolgozása sikertelen, az ott lévő régi riport megmaradhat az új ellenőrző fájlok mellett. Hiba esetén a program megpróbálja a többi mappát is feldolgozni; szándékos `N` megszakításkor nem folytatja a bejárást. Ellenőrizd a konzol összegzését, a kilépési kódot és a fájlok módosítási időpontját. Ha az XLSX felülírása jogosultsági hibát ad, zárd be a riportot Excelben, ellenőrizd a mappa írási jogosultságát, majd futtasd újra. A program az új riportot ideiglenes fájlba menti, és csak sikeres mentés után próbálja lecserélni a régit.

Nyisd meg a riportot Excelben, számoltasd újra, ellenőrizd a mintaszámot, a tűréshatárokat, a kiválasztott jellemzőt, a képességmutatókat és a grafikon sávját. Nézd meg az A4 fekvő nyomtatási képet is. A 6σ sablonnál a mért szórásból számított sávot, a két beállítható sablonnál a B8 célértéket és a hozzá tartozó célsávot ellenőrizd.

## 8. Riportellenőrzés és külön tesztmásolat

A [cpk_measurement_audit.py](cpk_measurement_audit.py) az elkészült XLSX-riportot ellenőrzi. Az `openpyxl` és az `lxml` szükséges hozzá. A `CpkSource` tábla és a fejléc alapján azonosítja a forráslapot, a `STDEV` képletből pedig a mintaoszlopokat. A kihagyott, képletként megadott vagy hiányos értékeket nem tekinti teljes numerikus mintának.

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK" --list-only
python .\cpk_measurement_audit.py "C:\Measurements\CPK\FCT_A\Cpk_FCT_A.xlsx" --output-dir "C:\Tests\Synthetic"
```

| Kapcsoló | Mire való? |
| --- | --- |
| `input` | Excel-fájl vagy keresési mappa; alapból az aktuális munkamappa. |
| `--list-only` | Fájlok felsorolása megnyitás nélkül. |
| `--output-dir PATH` | Külön mappa a tesztfájlokhoz. |
| `--seed N` | Megismételhető teszt azonos kiinduló beállítással. |
| `--threshold N` | Ellenőrzési küszöb; ennek hiányában a B8 célérték vagy 1,67. |
| `--default-target N` | A felhasználó által indított teszt alapértelmezett célértéke. |
| `--sheet NAME` | A forráslap külön kiválasztása. |

Az ellenőrzőprogram a mérésekből maga számolja újra a Cpk-t. Ha az érték kisebb az ellenőrzési küszöbnél, az elkülönített szimulációhoz célértéket kérhet. A `--threshold` nem változtatja meg a riport B8 celláját. A `--default-target` hiányában a felajánlott cél az ellenőrzési küszöb + 0,02. A kihagyott jellemzők nem jelennek meg az auditban; a csak nyers adatként megőrzött, hiányos és érvénytelen adatok nem kapnak szimulált képességértéket.

Mappás kereséskor az alap sablonfájlokat (`base_`), ideiglenes riportokat és a korábban létrehozott szintetikus tesztfájlokat nem ajánlja fel. A `--list-only` csak fájlneveket sorol fel, nem ellenőrzi a munkafüzet tartalmát.

### Hol jelennek meg az audit adatai?

Az eredeti XLSX-fájl változatlan marad. Az új fájl nevében `_SYNTHETIC_TEST_ONLY` jelölés szerepel. A tesztmásolatban is érintetlen maradnak az eredeti munkalapok, mérési értékek, képletek, cellamegjegyzések, grafikonok és nyomtatási beállítások. **Minden auditadat, megjegyzés és szimulált mérési érték kizárólag a `SYNTHETIC TEST AUDIT` munkalapra kerül.**

| Oszlop | Az auditlap összesítőjének tartalma |
| --- | --- |
| A | Jellemző neve |
| B | Eredeti Excel-sor száma |
| C | A mérési cellák tartománya |
| D | Eredeti Cpk |
| E | A szimulációhoz megadott minimális Cpk-cél |
| F | Szimulált Cpk |
| G | Auditstátusz |
| H | Megjegyzés |

Az összesítő alatt követhető az eredeti munkalap, cellacím, eredeti és szimulált mérési érték. A forrásfájl SHA-256 lenyomata és a szimuláció véletlenszám-kezdőértéke is rögzítve van. A szimulált értékek nem kerülnek a fő mérési táblázatba, ezért az eredeti grafikonok és képletek továbbra is az eredeti adatokat mutatják. Az audit F oszlopában találod a szimuláció eredményét, nem a fő riport B oszlopában.

> [!WARNING]
> A szintetikus tesztfájl nem valódi mérési eredmény. Csak elkülönített szoftverteszteléshez használható, nem termékjóváhagyáshoz vagy éles adatimporthoz. A gyártásban talált problémát valódi méréssel, az ok feltárásával és jóváhagyott javító intézkedéssel kezeld.

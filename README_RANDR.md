# Gage R&R – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [Cpk](README_CPK.md)

## 1. Mit vizsgálunk?

A Gage R&R (Repeatability & Reproducibility) azt mutatja meg, hogy a mért értékek ingadozásából mennyi származik a mérőrendszerből, és mennyi a darabok közötti különbségből.

- **Ismételhetőség (EV):** mennyire térnek el az eredmények, ha ugyanaz a személy ugyanazt a darabot többször megméri, azonos körülmények között?
- **Reprodukálhatóság (AV):** mekkora az eltérés a mérésben részt vevő személyek (operátorok) között?
- **Darabok közötti eltérés (PV):** mennyire különböznek egymástól a vizsgálatba bevont darabok?

Az R&R önmagában nem igazolja, hogy a mérőeszköz pontos vagy megfelelően kalibrált. A gyártás képességét külön Cpk-vizsgálattal, a gyártást jól jellemző darabok méréseiből értékeld. A program nem tiltja meg az R&R-adatok Cpk-hoz való felhasználását, ezért a két vizsgálat adatait neked kell elkülönítened.

### Mérési terv

Mind a négy R&R-sablon ugyanarra a mérési tervre épül: 10 darab, 3 operátor, operátoronként 3 ismétlés. Ez összesen 90 mérés, jellemzőnként további 10 kiegészítő hellyel.

| Mappa | Operátor és mérési kör | Excel-sor |
| ---: | --- | --- |
| 1 | A1 | 5–14 |
| 2 | A2 | 15–24 |
| 3 | A3 | 25–34 |
| 4 | B1 | 35–44 |
| 5 | B2 | 45–54 |
| 6 | B3 | 55–64 |
| 7 | C1 | 65–74 |
| 8 | C2 | 75–84 |
| 9 | C3 | 85–94 |
| 10 | EXTRA | 95–104 |

Minden mérési körben ugyanazt a tíz fizikai darabot kell megmérni. Az `01.dcl` minden körben az első, a `02.dcl` a második darabhoz tartozzon, és így tovább. Ne számozd át a többi fájlt egy hiányzó mérés miatt, és ne pótold a hiányt másolt vagy kitalált mérési adattal.

A 10. kör adatai nem részei a 90 méréses MSA4 és EMP számításnak. A nyers mérési grafikon és a hozzá tartozó számítások azonban a teljes 100 helyet figyelembe vehetik. A Rev. 4.1-ben a jellemzők száma változhat, a mérési terv nem.

## 2. A DCL-fájlok előkészítése és rendezése

A [Cpk útmutató előkészítési fejezete](README_CPK.md#3-a-dcl-fájlok-előkészítése) bemutatja a Tracey és [wide/HVCH export](README_WIDE_EXPORT.md) átalakítását, a kísérőadatok javítását és az optikai X/Y koordináták szétválasztását. Ugyanezeket a lépéseket az R&R-mérések megfelelő sorozatán is elvégezheted.

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --apply --backup --no-pause
```

A repóban található példa 67 rekordot tartalmaz; hét optikai pár szétválasztásával 74 lesz belőle. Ez a fájl szerkezetét mutatja be, nem egy teljes R&R-vizsgálatot. Hiányzó optikai tűréshatárokat ne találj ki a mérésekből. A szétválasztás után ellenőrizd a jellemző sorszámához kötött tűrésbeállításokat.

### A mérési körök kialakítása

Használd a [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) `extra` mappát kezelő változatát. A wide konverter kimeneti mappájában (alapból `hvch_dcl`) rendezheted a fájlokat.

```powershell
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename
```

A célmappa alapból `hvch_dcl/rr_rounds`; a rendezés előtt még ne létezzen. Másolás előtt a program megerősítést kér. Ha a fájlnév tartalmazza a teljes mérési időpontot, ezt érdemes használni (az időforrás menüjében a 4. lehetőség). A DCL-fejléc másodperc pontosságú, a fájl létrehozási vagy módosítási ideje pedig a másolás vagy az exportálás időpontja is lehet.

| Kapcsoló | Mit csinál? |
| --- | --- |
| `--root PATH` | Az itt közvetlenül található DCL-ekkel dolgozik. |
| `--output PATH` | Másik, új célmappa megadása. |
| `--rr-layout` | Mérési körönkénti rendezés (alapértelmezett). |
| `--time-source auto` | Fájlnévben lévő időpont vagy minden fájlban érvényes fejlécidő. |
| `--time-source filename` | A fájlnévben szereplő teljes időpont. |
| `--time-source header` | A DCL-fejléc 6–7. mezőjében lévő dátum és idő. |
| `--time-source mtime` / `creation` | A fájl módosítási / létrehozási ideje. |
| `--check` | Előnézet, másolás nélkül. |
| `--resolve` | Előnézetben is megadhatod, mely mérések hiányoznak vagy feleslegesek. |
| `--no-pause` | Kilépés várakozás nélkül; a kérdésekhez hagyd el, vagy add meg a `--resolve` kapcsolót. |

A rendező tíz fizikai darabot választ ki. Ha több darab van, jelöld meg, melyek maradjanak ki. Ha valamelyikhez tíznél több mérés tartozik, jelöld meg a többletet; ha kevesebb, add meg a hiányzó kör számát. Ha tíz darab sem azonosítható, a program megáll.

```text
rr_rounds/
  1/ ... 10/               # mérési körök: 01.dcl ... 10.dcl
  extra/
    1/                     # az első kiválasztott darab többletmérései
    11/                    # az első kizárt darab összes mérése
    12/                    # a következő kizárt darab, ha van
  rr_grouping_manifest.csv
  rr_exclusions.csv
```

A körönkénti rendezés megtartja a forrásfájlokat. A `rr_grouping_manifest.csv` megmutatja a 100 helyet és a hiányokat, a `rr_exclusions.csv` a kihagyott méréseket és az archiválás helyét. A `10/` mappa kiegészítő mérési helyeket tartalmaz, az `extra/` mappa viszont archívum, amelyet az R&R-riport készítője nem olvas be.

> [!IMPORTANT]
> Az időrend és a fájlok száma nem bizonyítja, hogy melyik operátor melyik körben mért. Pontosan tíz fájl esetén a rendező nem kérdez rá külön a többletre és a hiányra, ezért egy téves pluszmérés elfedhet egy hiányzót. Másolás előtt ellenőrizd a mérési naplót és a fájlok helyét.

A `--legacy-product-layout` a régi Windows-mód, amely termékenként rendez és fájlokat mozgat. Az így kapott mappaszerkezet nem az R&R-riport készítőjének körönkénti bemenete.

## 3. Indítás és sablonválasztás

A négy alábbi BASE Excel-fájl valamelyikére van szükség. A sablonokról bővebben az [Excel-sablonok útmutatójában](README_TEMPLATES.md) olvashatsz. A program az eredeti sablonfájlt nem írja felül.

| Sablonfájl | Nyelv | Grafikonok |
| --- | --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | Angol | A nyers mérések átlaga körüli ±3 szórásnyi sáv. |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Magyar | A nyers mérések átlaga körüli ±3 szórásnyi sáv. |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | Angol | Beállítható cél-Cpk alapján számolt célsávok. |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Magyar | Beállítható cél-Cpk alapján számolt célsávok. |

Mindegyik tartalmazza a régi VALEO és QS9000 számításokat, az MSA4 átlag–terjedelem módszerét és az EMP értékelést. A cél-Cpk beállítása nem változtatja meg az MSA4 R&R számítását.

```powershell
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx
```

A program az `1`–`10` (vagy `01`–`10`) nevű közvetlen almappákat olvassa. Ugyanahhoz a körhöz ne legyen egyszerre `1` és `01` nevű mappa. A keresés nem terjed ki mélyebb almappákra. Ha nem adod meg a `--root` kapcsolót, a program vagy az EXE saját mappájából indul.

A `--check` ellenőrzi a bemeneti adatokat és a tűréseket, elkészíti a CSV-ellenőrző fájlokat, de Excel-sablont nem nyit meg és riportot sem készít. Normál futáskor a program a termék nevét, azonosítóját és a mérőeszköz nevét kéri. Ezek a `RECAPITULAT!K1:K3` cellákba kerülnek, a `K4` cellába pedig a futtatás dátuma. A riport neve `RR_<termék>.xlsx`, helye a vizsgálat gyökérmappája. Sikeres mentéskor az azonos nevű korábbi riportot lecseréli, más nevű régi riportokat nem töröl.

### Hol keresi a program a sablont?

Ha nem adsz meg `--template` kapcsolót, a program induláskor választómenüt jelenít meg:

```text
1. base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
2. base_RR_6sigma_MSA4_A4_EMP_HU.xlsx
3. base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx
4. base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx
```

A menü megmutatja a megtalált fájlok teljes elérési útját és jelzi a hiányzókat. A sorszám megadásával választasz, a `Q` megszakítja az indítást. A választott sablon a teljes riportra vonatkozik. A keresés sorrendje:

1. A hálózati sablonmappa (vagy a `--template-dir` kapcsolóval megadott mappa):

   ```text
   \\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
   ```

2. A Python-program vagy az EXE saját mappája.
3. Az előző mappa `templates/` almappája.

A `--template` kapcsolóval megadott létező XLSX-fájl elsőbbséget élvez, és nem jelenik meg a menü. A négy támogatott fájlnév valamelyikét önmagában is megadhatod; ilyenkor a fenti keresési sorrend érvényes. A `--root` mindig a mérési adatok mappáját jelenti, nem a sablonokét. A `--check` nem igényel sablonválasztást.

| Kapcsoló | Mit csinál? |
| --- | --- |
| `--root PATH` | A számozott mérési köröket tartalmazó mappa. |
| `--template PATH` | A sablon elérési útja vagy a támogatott fájlnév; a választómenü kihagyásával. |
| `--template-dir PATH` | Másik elsődleges sablonmappa. |
| `--tolerance-config PATH` | A közös tűrésbeállításokat tartalmazó JSON-fájl. |
| `--check` | Ellenőrzés és CSV-k készítése, Excel-riport nélkül. |
| `--allow-incomplete` | Hiányzó mérési helyek engedélyezése; hiányos alapmérés csak előnézetre. |
| `--accept-inferred` | Korábbi indításokkal való kompatibilitás; a nulla szélességű tűréshez már nem szükséges. |
| `--strict-limits` | Szigorú tűrésellenőrzés: a megmaradt, felülvizsgálandó specifikációk miatt megáll a futás. A `--accept-inferred` kapcsolóval együtt nem adható meg. |
| `--characteristic-mismatch ask` | Jellemzőnkénti kérdés eltérő vagy hibás specifikációnál (alapértelmezett). |
| `--characteristic-mismatch include` | Az érintett jellemzők nyers adatainak automatikus megtartása, számszerű kiértékelés nélkül. |
| `--characteristic-mismatch skip` | Az érintett jellemzők automatikus kihagyása, az eredeti helyük megtartásával. |
| `--ignore-gravir-identifier` | Az ismert GRAVIR szöveges azonosítók kezelése külön mérési jellemzőként való kiértékelés nélkül; kérdezős módban az ilyen azonosítóeltérést automatikusan megtartja nyers adatként. |
| `--quiet` | Részletes hibakeresési üzenetek nélkül. |
| `--no-pause` / `--help` | Kilépés várakozás nélkül / súgó. |

Alapesetben mind a tíz körben tíz fájl kell. Tíznél több fájl egy körben nem megengedett. A nulla szélességű tűrés önmagában már nem akadályozza a riport készítését; a többi tűrésproblémát az alább ismertetett ellenőrzés kezeli.

### Mi történik, ha hiányzik egy mérés?

A jelenlegi [rrmain.py](rrmain.py) a szabályosan számozott fájlokat a darab sorszáma alapján helyezi el. Ha például `10/04.dcl` hiányzik, a negyedik hely üres marad, az `05.dcl` az ötödik helyre kerül. Ehhez hiányos bemenet esetén a `--allow-incomplete` kapcsoló kell. A régi, nem számozott fájlneveket csak teljes, tízfájlos körben fogadja el rendezett sorrendben. Számozott és régi nevű fájlok keverése, ismétlődő darabhely, illetve hiányos, nem számozott kör hibát okoz.

Ha csak a 10. kör hiányos, a 90 alapmérés még lehet teljes, így az MSA4 és EMP eredmények kiszámíthatók. A 100 helyes nyers elemzés ettől még nem teljes. Az ellenőrző CSV külön jelzi a 90 alapmérés és a 10 kiegészítő mérés teljességét.

### Nulla szélességű és hiányzó tűrések

Ha az alsó és felső határ egyenlő, a tűrésmező szélessége nulla:

$$TW=USL-LSL=0$$

A program alapból megtartja a mérési értékeket és a határokat, figyelmeztetést ír ki, és a `rr_limit_audit.csv` fájlban jelzi a tételt. A nulla tűrésmezőből nem számítható tűrésarány, de az érvényes, tűréstől független MSA4 és EMP mutatók továbbra is rendelkezésre állhatnak. A 288. sorban külön, jóváhagyott pozitív tűrésmező-szélesség megadása lehetővé teheti a modern tűrésarány kiszámítását; ettől az eredeti mérnöki határok nem változnak meg, és a régi tűrésarányokhoz továbbra is két érvényes határ kell.

Egyoldali tűrés esetén a meglévő határ alapján ellenőrizhető az egyedi mérés, de kétoldali tűrésmezőből számolt arány nem képezhető. Ha egyik határ sincs meg, a mérés tűrés szerinti megfelelősége nem ítélhető meg.

A `--strict-limits` a felülvizsgálandó specifikációknál (ideértve a numerikus nulla szélességű tűréseket) megakadályozza az új riport mentését. A `--accept-inferred` nem szükséges a normál nulla szélességű esethez, nem ír át tűrést, és nem jelent automatikus jóváhagyást.

### PyCharm és Windows-parancsikon

PyCharm: Run → Edit Configurations → Parameters. Példa hiányos bemenet ellenőrzéséhez, számozott fájlokkal, Excel-riport nélkül:

```text
--root "C:\Measurements\RR\rr_rounds" --allow-incomplete --check
```

Windows alatt hozz létre parancsikont az EXE-hez. A Parancsikon fül Cél mezőjében az idézőjelbe tett EXE-útvonal után add meg a kapcsolókat. Ez nem az EXE saját Tulajdonságok ablaka. Példa normál futáshoz, sablonválasztással és interaktív eltéréskezeléssel:

```text
"C:\Ezmiez\randr.exe" --root "C:\Measurements\RR\rr_rounds"
```

### EXE készítése Windows alatt

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\randr_builder.exe --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

Fordításkor a `rr_layout.py` és a `tolerance_policy.py` legyen a forrás mellett. Ezeket a PyInstaller az importok alapján csomagolja be, külön EXE nem kell hozzájuk. A JSON és a kibontott XLSX külső fájl marad. Az elkészült EXE-t helyben próbáld ki. Kilépési kód: 0 siker, 1 feldolgozási hiba, 2 hibás kapcsoló.

## 4. Hogyan kerülnek az adatok az Excelbe?

A Rev. 4.1 a [rr_layout.py](rr_layout.py) modult használja, hogy a riport mérete a jellemzők számához igazodjon. A modult nem kell külön elindítani.

```text
DCL-ek beolvasása és ellenőrzése
  → szerkezeti ellenőrzés, eltérések felülvizsgálata
  → tűrések kiszámítása, ellenőrző fájlok
  → jellemzőszám ellenőrzése (check_count)
  → Excel-sablon betöltése és ellenőrzése
  → resize_workbook(wb, jellemzőszám)
  → korábbi mérési adatok törlése, új adatok beírása
  → régi képletek védelme, fejléc, jellemzőválasztó, nyomtatás, újraszámolás beállítása
  → egy RR_<termék>.xlsx mentése
```

`--check` módban a modul betöltődik és a jellemzőszám ellenőrzése megtörténik, de az Excel-fájlt nem méretezi át. A kész riport használatához nincs szükség Pythonra.

| Függvény | Feladata |
| --- | --- |
| `check_count()` | A jellemzők számának ellenőrzése (1–16 379). |
| `resize_workbook()` | Az érintett munkalapok méretének összehangolása. |
| `legacy_resize()` / `shifted_formula()` | A régi számítási blokkok és képlethivatkozások igazítása. |
| `recap_resize()` | Az összesítő és az aláírási rész igazítása. |
| `resize_result_formatting()` | Az ismert, határolt feltételes formázási tartományok igazítása. |
| `configure_selector()` | A jellemzőválasztó és a grafikonok segédtábláinak igazítása. |

Az eredeti sablonok 50 jellemzőnek adnak helyet (`SEED_CHARACTERISTICS = 50`, F:BC). Ez nem a generált riport felső határa. Az Excel oszlopkorlátja alapján az elméleti maximum 16 379 jellemző, de ez nem jelent futásidő- vagy memóriagaranciát. Az elrendezés 1 000 jellemzőre is méretezhető. Nagy vizsgálatnál a memóriaigény és az Excel újraszámolásának ideje nő; a teljes futást a saját környezetedben ellenőrizd.

| Jellemzők száma | `FICHIER DE MESU` oszlopai | `RECAPITULAT` sorai | Riportok száma |
| ---: | --- | --- | ---: |
| 1 | F | 8 | 1 |
| 50 | F:BC | 8–57 | 1 |
| 51 | F:BD | 8–58 | 1 |
| 74 | F:CA | 8–81 | 1 |
| 105 | F:DF | 8–112 | 1 |
| 450 | F:QM | 8–457 | 1 |
| 860 | F:AGG | 8–867 | 1 |
| 1 000 | F:ALQ | 8–1007 | 1 |

A `CAPA VALEO` 40, a `CAPA QS9000` 20 soros blokkokkal bővül jellemzőnként. A `RECAPITULAT` adatsorai a 8. sortól a $7+N$ sorig tartanak ($N$ a jellemzők száma); az aláírási rész az adatsorok utánra kerül. Az ismert feltételes formázási szabályok és a kiválasztó segédtáblája is követik a méretet.

| Terület | 50 jellemző | 1 000 jellemző |
| --- | --- | --- |
| `FICHIER DE MESU`, mérések | `F5:BC104` | `F5:ALQ104` |
| `RECAPITULAT`, adatok | `A8:M57` | `A8:M1007` |
| `RECAPITULAT`, R&R % | `K8:K57` | `K8:K1007` |
| `RECAPITULAT`, minősítés | `L8:L57` | `L8:L1007` |
| `GRAPHIQUES MSA`, választó listája | `R5:R54` | `R5:R1004` |

A táblázat a megfelelő BASE-formázásból kiinduló tartományokat mutatja. A `rr_layout.py` a felismert tartományokat méretezi át, nem hoz létre minden hiányzó színszabályt. A `rrmain.py` a harmonizált VALEO nyersadat-színezés ismert `D13:M39985` tartományát is az aktuális jellemzőszámhoz igazítja. A teljes oszlopszélességű szabályok változatlanok maradhatnak.

Nem készül külön grafikonlap minden jellemzőhöz: a `B3` kiválasztó a jellemző sorszámát is tartalmazza, ezért az azonos nevű jellemzők és a 100. felettiek is kiválaszthatók. A sablon kézi Excel-szerkesztése nem kapcsolja be az automatikus méretezést. Ne cseréld le az eredeti sablont egy már átméretezett riportra.

### A négy R&R-sablon közös felépítése

| Munkalap | Tartalma |
| --- | --- |
| `CAPA VALEO` | Korábbi VALEO számítások. |
| `CAPA QS9000` | Korábbi QS9000 számítások. |
| `RECAPITULAT` | Összesítő, termék- és mérőeszközadatok. |
| `FICHIER DE MESU` | Mérések, MSA4, EMP és beállítások. |
| `GRAPHIQUES MSA` | A kiválasztott jellemző eredményei és grafikonjai. |

| Hely | Tartalma |
| --- | --- |
| `FICHIER DE MESU`, F oszloptól, 1–4. sor | Jellemző neve, LSL, USL, mértékegység. |
| 5–94. sor | 90 R&R mérés. |
| 95–104. sor | 10 kiegészítő mérési hely. |
| 111–158. sor | MSA4 eredmények, minősítések és határértékek. |
| 160–189., 191–220. sor | Alcsoportátlagok és terjedelmek. |
| 222–231. sor | A tíz darab átlaga. |
| 256–259. sor | Nyers átlag, mintaszórás és a nyers grafikon határai. |
| 281–328. sor | EMP-beállítások és -eredmények. |
| `RECAPITULAT`, M8-tól | Jellemző sorszáma. |
| `GRAPHIQUES MSA!B3` | Jellemzőválasztó. |
| `GRAPHIQUES MSA!B2` | Cél-Cpk, csak a beállítható célértékű sablonokban. |

### Eltérő vagy hibás jellemzőadatok

A DCL-ekben a rekordok számának, a jellemzők nevének és sorrendjének egyeznie kell. Szerkezeti hiba, eltérő név vagy sorrend, illetve a numerikusan értékelt jellemzőknél ütköző mértékegység továbbra is megállítja a futást. A program nem rendez át önkényesen rekordokat, nem hagy ki egy egész mintát, és nem vált át más mértékegységre.

Ha a megfelelő helyen lévő jellemző névleges értéke, eredeti LSL/USL adata eltér a DCL-ek között, vagy a specifikáció kiszámítása hibát jelez (például $LSL>USL$), a program alapból egyszer kérdez rá jellemzőnként. Kiírja a jellemző sorszámát, nevét, a referencia és egy eltérő fájl adatait, illetve a hiba okát. Nem használja automatikusan az első fájl határait az összes többihez.

```text
Continue? [Y/I] Include raw only / [S] Skip characteristic / [N] Stop run (Enter = Skip):
```

| Válasz | Mi történik? |
| --- | --- |
| `Y` vagy `I` | Folytatás: az érintett jellemző összes nyers adata a `RR NONMEASUREMENT` lapra kerül, numerikus kiértékelés nélkül. |
| `S` vagy Enter | Az egész érintett jellemző kimarad; a helye megmarad, a következő jellemzők nem csúsznak el. |
| `N` | A futás megszakad. Új Excel-riport nem készül, a korábbi riport változatlan marad. |

Az eljárás bármely megfelelően illeszkedő jellemzőre vonatkozik, nem csak a `[GRAVIR]` mezőre. A `--characteristic-mismatch include` és `skip` előre megadott döntésként használható. Ha nincs elérhető interaktív bemenet, a kérdezős mód az érintett jellemzőt kihagyja. A `rr_mismatch_audit.csv` rögzíti az eredeti és eltérő adatokat, a forrásfájlt, a nyers mérést, a hiba okát és a döntést, a megszakított döntést is.

A `--ignore-gravir-identifier` a felismert `[GRAVIR]` alfanumerikus azonosítókat (nyers 0/0 határral) külön kezeli. Kérdezős módban az ilyen azonosítóeltérés automatikusan nyers adatként marad meg, a többi eltérésnél továbbra is kérdez a program. Ez nem általános tűréshiba-felülírás. A felismert szöveges azonosítók nem számszerű R&R-mérések.

A felismert folyamatlépések és szöveges kategóriák adatai külön `RR NONMEASUREMENT` lapra kerülnek, a számítási bemenet üres marad. A nyers adatként megtartott, felülvizsgált jellemzőknél a program kiüríti a numerikus képleteket, a recap minősítése `RAW DATA ONLY` / `CSAK NYERS ADAT`. A kihagyott jellemző recap sora és a grafikonválasztó hozzá tartozó bejegyzése üres; az eredeti sorszámok nem változnak. Határ nélküli numerikus X/Y koordináták beolvashatók, de tűrésarányhoz megfelelő tűrésadat kell. A szöveges adatból nem lesz nulla. A riport készítésekor a korábbi jellemzőnkénti EMP-bemeneteket (288., 320., 324. sor) is törli a program, a közös beállításokat megtartja.

## 5. Mit jelentenek a számított értékek?

### A régi és az MSA4 számítások

Az alábbi négy sablonban mindkét számítás megtalálható:

- `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

A régi VALEO és QS9000 eredményeket a korábbi riportokkal való összehasonlításhoz megtartottuk. Az új számítás az MSA 4. kiadásának átlag–terjedelem (Average & Range) módszerére épül. Nem ANOVA-számítás, ezért a darab és az operátor kölcsönhatását nem becsüli külön.

A jelölések jelentése:

- $\bar{R}$: a 30 darab–operátor alcsoport terjedelmének átlaga. Egy terjedelem a három ismétlés legnagyobb és legkisebb értékének különbsége.
- $X_{\mathrm{diff}}$: a három operátor átlagából a legnagyobb és legkisebb különbsége.
- $R_p$: a tíz darabátlagból a legnagyobb és legkisebb különbsége.
- $TW$: a tűrésmező szélessége.

| Mutató | Régi számítás (5,15σ) | MSA4 (6σ) |
| --- | --- | --- |
| EV – ismételhetőség | $3{,}05\bar{R}$ | $0{,}5908\bar{R}$ |
| AV – reprodukálhatóság | $\sqrt{\max\left(0,(2{,}70X_{\mathrm{diff}})^2-\frac{EV^2}{30}\right)}$ | $\sqrt{\max\left(0,(0{,}5231X_{\mathrm{diff}})^2-\frac{EV^2}{30}\right)}$ |
| PV – darabok közötti eltérés | $1{,}62R_p$ | $0{,}3146R_p$ |
| GRR – mérőrendszer eltérése | $\sqrt{EV^2+AV^2}$ | $\sqrt{EV^2+AV^2}$ |
| TV – teljes eltérés | $\sqrt{GRR^2+PV^2}$ | $\sqrt{GRR^2+PV^2}$ |
| GRR a tűréshez képest | $\frac{GRR}{TW}\cdot100\%$ | $\frac{6GRR}{TW}\cdot100\%$ |
| GRR a teljes szóráshoz képest | Külön kiszámítható. | $\frac{GRR}{TV}\cdot100\%$ |
| GRR variancia-hozzájárulása | Külön értelmezendő. | $\frac{GRR^2}{TV^2}\cdot100\%$ |
| ndc – megkülönböztethető kategóriák | – | $\max\left(1,\left\lfloor\frac{1{,}41PV}{GRR}\right\rfloor\right)$, ha $GRR>0$ |

A régi EV, AV, GRR, PV és TV egy szélességet jelölnek; az MSA4 ugyanezeket egy szórásnyi értékként adja meg. Az MSA4 tűrésarány ezért hatszoros szórással számol. A két szélességi szorzó aránya $6/5{,}15\approx1{,}165$, így azonos szórás esetén körülbelül 16,5%-kal nagyobb lehet a 6σ alapján számolt tűrésarány. A kerekített konstansok miatt kisebb eltérés lehet. A két eredményt ne cseréld fel.

Az AV gyök alatti kifejezése becslés miatt negatív is lehet. A sablon ilyenkor nullát használ, mert a variancia nem lehet negatív. Ez nem ugyanaz, mint egy negatív Cpk nullára állítása: a negatív Cpk-nak önálló jelentése van.

### Hogyan értékeld az eredményt?

A `FICHIER DE MESU` lapon az első jellemzőhöz az alábbi cellák tartoznak; a többi jellemző ugyanezekben a sorokban, a következő oszlopokban található.

| Cella | Eredmény |
| --- | --- |
| F127–F131 | EV, AV, GRR, PV, TV szórásbecslések. |
| F134 | GRR aránya a teljes vizsgálati szóráshoz képest. |
| F138 | GRR aránya a tűrésmezőhöz képest (6σ). |
| F142 | GRR hozzájárulása a teljes varianciához. |
| F144 | ndc, alapból 1,41-es szorzóval (D286). |
| F145 / F158 | Minősítés a tűrésarány / vizsgálati szórásarány alapján. |

| Százalékos GRR | A sablon minősítése | Jelentése |
| --- | --- | --- |
| 10% alatt | ALKALMAS / CAPABLE | Kedvező eredmény. |
| 10%-tól 30% alattig | FELÜLVIZSGÁLANDÓ / REVIEW REQUIRED | A felhasználás körülményei alapján dönts. |
| 30%-tól | NEM ALKALMAS / NOT CAPABLE | Kedvezőtlen eredmény. |

Az ndc általános célértéke legalább 5. A százalékos GRR mellett ellenőrizd az ndc-t, a darabok megkülönböztethetőségét és a grafikonokat is. Mindig a jóváhagyott követelmény alapján dönts a mérőrendszer elfogadásáról.

A modern tűrésarányhoz két érvényes tűréshatár vagy a 288. sorban megadott, indokolt pozitív tűrésmező-szélesség szükséges. Az új `rrmain.py` a riportban külön védelemmel látja el a régi VALEO, QS9000 és recap képleteket. A régi tűrésarányokhoz 90 numerikus, nem teljesen azonos érték és két rendezett, különböző tűréshatár szükséges. A képletvédelem célja, hogy a hiányzó numerikus adatok ne jelenjenek meg valós nulla mérésként; az érintett, nem értelmezhető eredményeket a képletvédelem üresen hagyja. A modern, tűréstől független mutatókat ez nem tiltja le. Az eredeti BASE képleteket a program nem írja felül, a védelem a kész riportba kerül.

A megfelelő MSA4-sablonokban külön nulla eltérésre vonatkozó minősítés szerepel: `NO VARIATION` / `NINCS VARIÁCIÓ`. Ha minden mért érték azonos, a 0%-os GRR önmagában nem igazolja az alkalmasságot. Ha TV nulla, a vizsgálati szórásarány, ha GRR nulla, a véges ndc nem számítható. A modern MSA4 eredményekhez 90 numerikus mérés szükséges.

### Színezés a riportban

A harmonizált sablonok Arial betűtípust (normál adatcellákban 10 pt) és egységes feltételes színeket használnak. A generátor a meglévő cellastílusokat örökli; az új grafikonfejlécek Arial 12 pt méretűek. A szín nem helyettesíti a képlet ellenőrzését vagy a mérőrendszer jóváhagyását.

| Szín | Nyers mérési érték | R&R minősítés |
| --- | --- | --- |
| Zöld (`#E2F0D9`) | Minden megadott, érvényes határon belül, a határértéket is beleértve. | Kedvező, 10% alatt. |
| Sárga (`#FFF2CC`) | Külön célsáv- vagy figyelmeztető jelzés, ahol van ilyen. | 10%-tól 30% alattig, felülvizsgálat szükséges. |
| Piros (`#FFC7CE`) | A megadott érvényes határon kívül. | 30%-tól, kedvezőtlen. |
| Szürke (`#E7E6E6`) | Hiányzó vagy nem numerikus mérés, hiányzó specifikáció, egyenlő vagy fordított kétoldali határ. | Nem értékelhető eredmény, hiányos vizsgálat vagy nulla variáció, az adott mutatótól függően. |

Egyoldali, érvényes tűrésnél a meglévő határ alapján történik a nyers érték színezése. Nulla szélességű tűrésnél a mérés akkor is szürke, ha éppen a határértékkel egyezik meg. Az üres, kihagyott jellemzőhely nem egy sikertelen mérés. A tűréstől függetlenül számítható GRR study-arány és EMP mutatók nem válnak automatikusan érvénytelenné a tűrés hiányától.

A színleírás a korábban egységesített XLSX-sablonokra vonatkozik. Régebbi vagy másként formázott BASE fájlnál a program nem garantálja ugyanezeket a színeket.

## 6. EMP, grafikonok és cél-Cpk

### Beállítások mind a négy R&R-sablonban

A `FICHIER DE MESU` sárga beállítási celláit csak ellenőrzött értékekkel módosítsd.

| Cella vagy sor | Beállítás | Alapérték |
| --- | --- | --- |
| D281 | Grafikon határainak számítási módja: ABERLINK vagy 3 sigma | ABERLINK |
| D282 | EMP H tényező | 2,38 |
| D283 | A2 tényező | 1,02 |
| D284 | D4 tényező | 2,57 |
| D285 | A szabályozási határon kívüli alcsoportátlagok elvárt legkisebb aránya | 50% |
| D286 | ndc szorzó | 1,41 |
| 288. sor, F-től | Tűrésmező szélességének felülírása | Üres |
| 320. sor, F-től | Mérőeszköz felbontása a mérés egységében | Üres |
| 324. sor, F-től | Független termékminta mintaszórása | Üres |

### Átlag- és terjedelemgrafikonok

Az ABERLINK módban a három ismétlésből képzett alcsoportátlagok határai:

$$
LCL_{\bar{X}}=\bar{\bar{X}}-A_2\bar{R},\qquad UCL_{\bar{X}}=\bar{\bar{X}}+A_2\bar{R}
$$

A terjedelemgrafikon határai:

$$
LCL_R=0,\qquad UCL_R=D_4\bar{R}
$$

A 3 sigma módban ugyanezek a határok az ismételhetőségi szórásból számolódnak (három ismétlés, $d_3=0{,}8884$):

$$
LCL_{\bar{X}}=\bar{\bar{X}}-\frac{3EV}{\sqrt{3}},\qquad UCL_{\bar{X}}=\bar{\bar{X}}+\frac{3EV}{\sqrt{3}}
$$

$$
LCL_R=\max(0,\bar{R}-3d_3EV),\qquad UCL_R=\bar{R}+3d_3EV
$$

A számítások a `FICHIER DE MESU` 146–149. sorában találhatók. A terjedelem nem lehet negatív. Az átlaggrafikonon a határon kívüli pontok azt is jelezhetik, hogy a mérőrendszer képes megkülönböztetni a darabokat; ez nem ugyanaz az értelmezés, mint egy gyártási SPC-kártyán.

### EMP – a mérőrendszer további vizsgálata

Érintett sablonok: `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`, `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`, `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`, `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`.

Az EMP számítás szintén a 90 alapmérést használja. Az ismételt mérésből becsült szórás és variancia (290–291. sor):

$$
\sigma_e=\frac{\bar{R}}{d_2},\qquad V_e=\sigma_e^2,\qquad d_2=1{,}693
$$

Az operátoronkénti 30 mérés átlagának EMP-határai:

$$
L_{\bar{X}_{op}}=\bar{\bar{X}}-\frac{H\sigma_e}{\sqrt{30}},\qquad U_{\bar{X}_{op}}=\bar{\bar{X}}+\frac{H\sigma_e}{\sqrt{30}}
$$

A tíz darabhoz tartozó terjedelmek operátoronkénti átlagának határai:

$$
L_{\bar{R}_{op}}=\max\left(0,\bar{R}-\frac{Hd_3\sigma_e}{\sqrt{10}}\right),\qquad U_{\bar{R}_{op}}=\bar{R}+\frac{Hd_3\sigma_e}{\sqrt{10}}
$$

A termék ingadozásának becslése: ha nincs megadva független termékminta szórása, a sablon a tíz darabátlag mintaszórását ($S_m$) és a darabonkénti mérések számát ($P=9$) használja:

$$
V_{obs}=S_m^2+\frac{P-1}{P}V_e,\qquad V_{true}=\max(0,V_{obs}-V_e)
$$

Ha a 324. sorban pozitív, független termékmintából számolt mintaszórást adsz meg, annak négyzete lesz $V_{obs}$, nem a darabátlagokból számolt becslés. Az ilyen mintát azonos mérési folyamattal kell felvenni, és a gyártást jól kell jellemeznie.

A DR (megkülönböztetési arány) és a SICC (osztályozáson belüli korreláció) képlete:

$$
DR=\sqrt{\max\left(0,\frac{2V_{obs}}{V_e}-1\right)}
$$

$$
SICC=1-\frac{V_e}{V_{obs}}
$$

A DR-hez pozitív $V_e$, a SICC-hez pozitív $V_{obs}$ kell. A SICC negatív értéke megmarad, mert az is fontos jelzés lehet; a DR gyök alatti negatív értékét viszont a sablon nullára állítja. A mutatók becslések, önmagukban nem jelentenek MSA-jóváhagyást.

Ha a 320. sorban megadod a műszer pozitív felbontását ($q$), a 322. sorban a döntési lépésköz is megjelenik:

$$
\Delta=\max(q,1{,}34\sigma_e)
$$

A 321. sorban szereplő $1{,}34\sigma_e$ nem tűréskövetelmény. Az operátorátlagok közötti eltérés pedig relatív eltérés, nem etalonhoz viszonyított pontosság (bias).

### 6σ grafikon – a mért szórás alapján

Sablonok:

- `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`

A nyers grafikon mind a 100 helyen található numerikus mérésből számolja az átlagot ($\bar{x}_{raw}$) és a mintaszórást ($s_{raw}$). Határai a `FICHIER DE MESU` 258–259. sorában:

$$
LCL_{raw}=\bar{x}_{raw}-3s_{raw},\qquad UCL_{raw}=\bar{x}_{raw}+3s_{raw}
$$

Ez a mért adatok ingadozását mutatja, nem a tűrésmezőt. A kiegészítő mérések itt szerepelhetnek, az MSA4 és EMP eredményeiben viszont nem.

### Beállítható cél-Cpk – a kívánt képesség alapján

Sablonok:

- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

A `GRAPHIQUES MSA!B2` cellában állítható be a pozitív cél-Cpk ($T$, alapból 1,67). A `FICHIER DE MESU!D264` cella veszi át a célértéket.

A kétoldali tűrésnél az átlaghoz közelebbi tűréshatár távolsága:

$$
d=\min(\bar{x}-LSL,USL-\bar{x})
$$

Ha csak az egyik tűréshatár adott, az attól mért előjeles távolságot használja a sablon. A célsáv csak pozitív $d$ és $T$ esetén számítható. A megengedett szórás:

$$
s_{\max}=\frac{d}{3T}
$$

A 100 helyről számolt nyers átlaghoz tartozó célsáv (258–259., 265. sor):

$$
\bar{x}_{raw}\pm3s_{\max,raw}=\bar{x}_{raw}\pm\frac{d_{raw}}{T}
$$

A 266. sorban az összevont nyers adatokból számolt Cpk-jellegű mutató jelenik meg:

$$
C_{pk,raw}=\frac{d_{raw}}{3s_{raw}}
$$

Ehhez pozitív mért mintaszórás kell. A negatív eredményt a képlet megtartja; a 267. sor a célértékhez viszonyít, a 268. sor pedig a célsávon kívül eső méréseket számolja, ha van érvényes célsáv. A mért szórásból képzett eredeti határok külön is megmaradnak a 274–275. sorban.

A sablon a 90 alapmérés főátlagával külön megengedett szórást is számol (269. sor). Az ehhez tartozó alcsoport- és operátorátlag-célsávok:

$$
\bar{\bar{X}}\pm\frac{3s_{\max,study}}{\sqrt{3}},\qquad
\bar{\bar{X}}\pm\frac{3s_{\max,study}}{\sqrt{30}}
$$

Ezek a 270–273. sorban találhatók. A nyers és a vizsgálati átlag eltérhet, mert nem azonos méréshalmazból származnak. A célsávok nem SPC-szabályozási határok, és az összevont R&R-mérésekből számolt Cpk nem helyettesíti a gyártási Cpk-vizsgálatot. Az MSA4 és EMP statisztikai határokat továbbra is külön értékeld.

## 7. Tűréshatárok, elkészült fájlok és nyomtatás

A tűrésszámítás részleteit a [Cpk útmutató](README_CPK.md#6-hogyan-számolja-a-program-a-tűréshatárokat) tartalmazza. A program először a `--tolerance-config` kapcsolóval megadott JSON-t használja, ennek hiányában a vizsgálat gyökérmappájában, majd a program/EXE mappájában keres, végül a beépített beállításokkal dolgozik. Az egyes számozott körökben található JSON-fájlokat nem egyesíti. Az optikai abszolút határokat és a HAMEG lépések besorolását a teszter dokumentációja alapján tisztázd.

| Elkészült fájl | Mire való? |
| --- | --- |
| `RR_<termék>.xlsx` | Egyetlen, a jellemzők számához igazított Excel-riport. |
| `rr_sources.csv` | A 100 mérési hely, Excel-sor és forrásfájl ellenőrzése. |
| `rr_limit_audit.csv` | Eredeti és számolt tűréshatárok, ellenőrizendő tételek, nulla szélességű tűrések. |
| `rr_mismatch_audit.csv` | Eltérő vagy hibás jellemzőadatok, eredeti nyers értékek és felhasználói döntések. |
| `rr_gravir_audit.csv` | A GRAVIR azonosítóeltérések külön naplója, ha a `--ignore-gravir-identifier` kapcsoló aktív. |
| `rr_characteristic_audit.csv` | Jellemző sorszáma, besorolása, mérési darabszámok, riport és Excel-oszlop, külön alap- és kiegészítő teljesség. |
| `merged.txt` | A nyers adatok 100 helyes táblázata. |
| `limits.txt` | A tűrésadatok sorokba rendezve. |
| `output_multi_col.txt` | A megtalált körmappákban külön fájl, körönként tíz mérési hely adataival. |

| Importállapot | Mit jelent? |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Nem numerikus mérési jellemző, kimarad a számításból. |
| `INCLUDED_RAW_ONLY` | Felülvizsgálat után csak nyers adatként megtartott jellemző. |
| `SKIPPED_BY_REVIEW` | Felülvizsgálat után kihagyott jellemző; a helye megmarad. |
| `INCOMPLETE_OR_NONNUMERIC` | A 90 alapmérés hiányos vagy nem numerikus. |
| `REVIEW_LIMITS` | A tűréshatárok ellenőrzése szükséges. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Numerikus alapmérés, de nincs kétoldali tűrés. |
| `NUMERIC_CANDIDATE` | Numerikus alapmérés, értékelhető jelölt; nem automatikus megfelelőség. |

A `core_status` a 90 alapmérésre, a `supplementary_status` a tíz kiegészítő mérésre vonatkozik. A CSV-ben az összesített 100 helyes darabszámok is megmaradnak. `--check` módban a tervezett Excel neve `RR_<product>.xlsx`.

Sikertelen vagy megszakított futtatás után egy korábbi Excel-riport megmaradhat, miközben az ellenőrző fájlok már frissek. Ellenőrizd a befejezési üzenetet, a fájlok dátumát és a program kilépési kódját: a szándékos megszakítás nem feldolgozási hiba. Ha az Excel nyitva tartja a célfájlt vagy nincs írási jogosultságod, a mentés hibát jelezhet; zárd be a riportot, ellenőrizd a jogosultságokat, és futtasd újra. Az Excel-képleteket nem a Python számolja ki; a riport megnyitása és újraszámolása után nézd át az eredményeket, valamint a `B3` jellemzőválasztót, különösen az 50. és 100. jellemző felett.

### Nyomtatási beállítások

A jelenlegi `rrmain.py` a riport készítésekor állítja be a `GRAPHIQUES MSA` lap A4 álló tájolását és 85%-os méretezését.

| Sablonfájl | A program által beállított nyomtatási területek száma |
| --- | ---: |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | 8 |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | 8 |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | 9 |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | 9 |

A beállítható változatban a további terület a célértékhez tartozó grafikont tartalmazza. Ezek tervezett oldalak, nem garantált oldalszámok. Nyomtatás előtt ellenőrizd a tényleges oldaltöréseket az Excel nyomtatási képében.

## 8. Riportellenőrzés és külön tesztmásolat

A [rr_measurement_audit.py](rr_measurement_audit.py) a kész Excel-riportot ellenőrzi. Az eredeti fájlt nem módosítja. Pythonból futtatva az `openpyxl` és az `lxml` csomagot használja. A dinamikus változat az F oszloptól keresi az első sorban a jellemzőneveket, nem áll meg a BC oszlopnál. Ellenőrzi a 10 × 3 × 3 mérési tervet és a számítási konstansokat.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR\rr_rounds" --list-only
python .\rr_measurement_audit.py "C:\Measurements\RR\rr_rounds\RR_FCT_A.xlsx" --output-dir "C:\Tests\Synthetic"
```

| Kapcsoló | Mit csinál? |
| --- | --- |
| `input` | Excel-fájl vagy gyökérmappa; alapból az aktuális mappa. |
| `--list-only` | Csak a fájlok listája. |
| `--output-dir PATH` | Külön célmappa. |
| `--seed N` | Megismételhető tesztadat-előállítás. |
| `--max-rr N` | GRR ellenőrzési küszöb százalékban (alapból szigorúan 10% alatt). |
| `--min-ndc N` | Elvárt legkisebb ndc (alapból 5). |
| `--default-target N` | A teszt során felajánlott R&R célérték százalékban (alapból 9,5). |

Az ellenőrzés a 90 alapmérésből számolt MSA4 tűrés- és vizsgálati szórásarányt, a régi QS9000 tűrésarányt, az ndc-t és a mérési eltéréseket vizsgálja. Az EMP és a cél-Cpk külön tájékoztató jelzéseket ad. A szimuláció kizárólag a 90 alapméréssel dolgozik, a 95–104. sor adatait nem szimulálja. Hiányos vagy képletet tartalmazó mérési cellákat a program nem tekint teljes numerikus bemenetnek.

A tesztmásolat fájlnevében `_SYNTHETIC_TEST_ONLY.xlsx` jelölés szerepel. Az összes auditadat, eredeti és szimulált mutató, cellaszintű nyomonkövetés, megjegyzés és szimulált mérési érték kizárólag a **`SYNTHETIC TEST AUDIT`** munkalapra kerül, a forrás SHA-256 lenyomatával együtt. Az eredeti munkalapokon a mérési értékek, képletek, meglévő megjegyzések, grafikonok, formázás és nyomtatási beállítások a másolatban is változatlanok. Nem kerül új megjegyzés az eredeti mérési cellákhoz, és a grafikonok nem a szimulált adatokat mutatják. A szimulált eredmények nem jelentik az eredeti riport javítását. Mappás kereséskor a program kizárja a BASE sablonokat, az ideiglenes fájlokat és a korábbi szintetikus másolatokat. A `--list-only` csak listáz, nem hoz létre másolatot.

> [!WARNING]
> A mesterséges tesztadatok kizárólag szoftver- és riportteszthez valók. Nem használhatók valódi mérőrendszer elfogadására vagy termékfelszabadításra.

## 9. A program verziója és az ellenőrzés határai

A 2026. december 17-én ellenőrzött [rrmain.py](https://github.com/jozsef1fazekas-ui/ezmiez/blob/main/rrmain.py) Rev. 4.1 forrásában megtalálható az interaktív sablonválasztás, az eltérések felülvizsgálata, a nulla szélességű tűrések kezelése, a szigorú kapcsoló és a régi képletek védelme. A [rr_layout.py](rr_layout.py) méretezi át az egyetlen munkafüzetet. A korábbi, 50-es csoportokra bontó Rev. 3 helyett a jelenlegi `rrmain.py`-ból készítsd az EXE-t. A Python-fájlok frissítése nem frissíti a meglévő EXE-t.

Az útmutató a GitHubon elérhető újabb forrásváltozatok, a korábban előkészített helyi programok és a korábbi sablondokumentáció alapján készült. A gyorsítótárazott forrásoldalak eltérő revíziókat mutattak; a pontos commit azonosítása és teljes forrásegyezés ellenőrzése nem történt meg. Az XLSX-csomagot ebben a körben nem vizsgáltuk és nem módosítottuk. A teljes 1 000 jellemzős R&R-futtatást, az Excel újraszámolását, a tényleges nyomtatási tördelést és a Windows EXE-t éles használat előtt helyben ellenőrizd.

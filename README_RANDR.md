# Gage R&R Builder: 101

A `rrmain.py` a mérőrendszer-vizsgálat DCL fájljait rendezi az R&R Excel-sablonba. A mérési tervet, a darabok és ismétlések hozzárendelését, valamint a sablon számításainak helyességét a vizsgálatot végző személy ellenőrzi.

## 1. Gyors indítás

A jelenlegi import **10 számozott mappára és mappánként 10 DCL-re (100 mérési helyre)** épül. A 10 darab × 3 operátor × 3 ismétlés (90 mérés) egy másik vizsgálati terv; nem a builder fix bemeneti kiosztása. A mappák és a fájlok sorrendjét a tényleges mérési tervhez és a sablonhoz kell igazítani.

```text
RR_study/
├── randr_builder.exe
├── tolerance_config.json
├── 01/   (10 DCL)
├── 02/   (10 DCL)
│   ...
└── 10/   (10 DCL)
```

```powershell
.\randr_builder.exe --root "C:\RR\RR_study" --check --no-pause
.\randr_builder.exe --root "C:\RR\RR_study" --template "C:\Templates\base_rr.xlsx"
# Vagy Pythonból:
python .\rrmain.py --root "C:\RR\RR_study" --check --no-pause
```

A gyökér alapból a script vagy EXE saját könyvtára. Az R&R nem rekurzív: csak az 1–10 (vagy 01–10) számú közvetlen alkönyvtárakban levő `.dcl` fájlokat keresi. Ugyanahhoz a számhoz nem lehet egyszerre `1` és `01` mappa. A sablon alapértelmezésben a programban megadott hálózati `base_rr.xlsx`.

### Riportfejléc és fájlnév

Normál generálás elején a program egyszer kéri be a vizsgálat fejlécadatait. Minden létrejövő munkafüzet `RECAPITULAT` lapjára ugyanazt írja:

| Konzol kérdése | Excel-cella |
| --- | --- |
| `Product name:` | K1 – terméknév |
| `Product ID:` | K2 – termékazonosító |
| `Measurement tool name:` | K3 – mérőeszköz neve |
| Automatikus, a futtatás napja | K4 – dátum (`yyyy-mm-dd`) |

A kimenet neve `RR_<terméknév>_<első jellemző>_<utolsó jellemző>.xlsx`. Például 124 jellemző és `FCT_A` terméknév esetén:

```text
RR_FCT_A_1_50.xlsx
RR_FCT_A_51_100.xlsx
RR_FCT_A_101_124.xlsx
```

A fájlok a gyökérbe kerülnek. A régi `generated__rr_*.xlsx` már nem az aktuális elnevezés. A fájlnévben tiltott karakterek helyére aláhúzás kerül, a túl hosszú terméknévrészt a program rövidíti. A fejlécben az eredeti bevitt szöveg szerepel. A termékazonosító és a mérőeszköz neve nem kerül bele a fájlnévbe.

`--check` esetén nincs fejlécbekérés, és az audit munkafüzetoszlopa csak névmintát ad (pl. `RR_<product>_1_50.xlsx`). Generáláskor a tényleges fájlnév kerül az auditba. A `--no-pause` nem szünteti meg a normál futás fejlécbekérését; ahhoz nincs külön CLI-kapcsoló.

## 2. DCL-ek előkészítése

### Ha ömlesztve kapod a DCL-eket

A repo rendezőjének forrása [`dcl_groupper_for:randr.py`](./dcl_groupper_for%3Arandr.py). A Windows nem enged kettőspontot a fájlnévben, ezért egy helyi, Windows-kompatibilis másolatot használj `dcl_grouper.py` néven (a forrás szövegét ilyen néven mentsd el, vagy töltsd le közvetlenül):

```powershell
Invoke-WebRequest -Uri "https://raw.githubusercontent.com/jozsef1fazekas-ui/ezmiez/main/dcl_groupper_for%3Arandr.py" -OutFile .\dcl_grouper.py
python -m pip install pyinstaller
python -m PyInstaller --clean --onefile --console --name dcl_grouper dcl_grouper.py
```

A rendező Windowsra készült, a saját EXE/script könyvtárában keresi a közvetlenül ott lévő DCL-eket. Helyezz ide egy munkapéldányt az ömlesztett mérésekből. Nincs `--root` vagy egyéb parancssori konfiguráció; a választások interaktívak. 10–100 DCL-t kezel, tízzel osztható fájlszám esetén (1–10 termék, termékenként 10 mérés).

**1. Dátumforrás kiválasztása.** Egy futásban az összes fájlhoz ugyanazt az időforrást használja:

| Választás | Elsődleges sorrend |
| --- | --- |
| `1` | Windows fájllétrehozási idő. Másolás után eltérhet a tényleges mérés idejétől. |
| `2` | Fájl utolsó módosításának ideje. ZIP-kibontás esetén hasznos lehet. |
| `3` | DCL első sorában tárolt mérési dátum és idő (6–7. mező: `YYYYMMDD`, `HHMMSS`). Csak akkor elérhető, ha minden fájlban olvasható és érvényes; ilyenkor ez az alapértelmezett. |

Ha a fejlécidő nem minden fájlban felismerhető, az alapválasztás `1`. Azonos időbélyegnél a rendező **nem áll le**: a fájlnevek természetes, számsorrendet is figyelembe vevő kulcsa dönt (azonosító, felismert óra, zárójeles sorszám, teljes fájlnév). Az így feloldott holtverseny nem bizonyítja a tényleges időrendet; ellenőrizd a mérési feljegyzéseket.

**2. Termékazonosítók ellenőrzése.** A program a fájlnevekből csoportokat próbál felismerni. Kezeli például az `azonosító.dcl` / `azonosító (2).dcl`, illetve a `123456PASS142530.dcl` / `123456FAIL142531.dcl` formát. A PASS/FAIL formában az óra csak érvényes `HHMMSS` esetén ismerhető fel. Bizonyos felismerhető azonosítóknál a DCL-fejlécben tárolt ID-t is összeveti a fájlnévvel.

Egy teljes azonosítócsoport pontosan 10 fájlból áll. Az összes csoportnak le kell fednie az elvárt termékszámot. Ha felismerhető azonosítók hiányos vagy kevert csoportokra utalnak, illetve az ellenőrzött fejléc-ID eltér a fájlnévtől, a rendező hibával leállhat. Általános, nem egyértelmű fájlneveknél csak a dátum és fájlnév sorrendjére támaszkodik.

**3. Mérési sorrend kiválasztása.** Az azonosítók nem írják felül automatikusan a választott módot.

| Mód | A mérések eredeti sorrendje |
| --- | --- |
| `1` – termékenként (incrementing) | T1_M1 … T1_M10, majd T2_M1 … T2_M10, stb. |
| `2` – körönként (round-robin) | T1_M1, T2_M1 … Tn_M1, majd T1_M2, T2_M2 … Tn_M2, stb. |

Ha teljes azonosítócsoportok állnak rendelkezésre, de a választott mód eltérő ID-kat tenne egy mappába, három lehetőség jelenik meg: `I` – csoportosítás ID szerint (mappaszám az első mérések rendezett sorrendjében); `M` – másik mód kiválasztása; ENTER – megszakítás.

**4. Előnézet és mozgatás.** A konzolon ellenőrizd a tervezett mappákat, fájlszámokat, első és utolsó fájlokat. A tényleges mozgatás csak a végső `I` jóváhagyás után indul; ENTER vagy más válasz megszakítja. A célmappák `1`, `2`, … alakúak, üresnek vagy nem létezőnek kell lenniük. A script mozgat, nem másol, a fájlneveket nem változtatja meg. Íráshiba vagy megszakítás után megkísérli a már áthelyezett fájlok visszarakását; sikertelen visszaállítást jelez.

> [!IMPORTANT]
> A rendező időpont és természetes fájlnévkulcs szerint csoportosít, az R&R builder viszont a már rendezett mappákban egyszerű, betűmérettől független fájlnévrendezést használ. Például `sample (10).dcl` a `sample (2).dcl` elé kerülhet. A rendező nem ad át ismétlési sorrendet az importálónak. Ha az ismétlési sorrend számít, ellenőrizd és szükség esetén egyértelműsítsd a neveket a munkapéldányon (pl. `01`, `02`, … előtagokkal). Az `rr_sources.csv` legyen a végső ellenőrzés alapja. A teljes vizsgálathoz 100 megfelelő DCL szükséges akkor is, ha a rendező kevesebbet elfogad.

### Ha a LED-es DCL-ben egy sorban van X és Y

A [dcl_checker_chromamain.py](dcl_checker_chromamain.py) ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` végű optikai számpárokat bont két külön `_X` és `_Y` rekordra. Az R&R builder nem bontja őket automatikusan.

```powershell
python .\dcl_checker_chromamain.py --root "C:\RR\RR_study" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\RR\RR_study" --apply --backup --no-pause
```

A keresés rekurzív, de egy DCL-re is futtatható. Olvasd át a `dcl_audit.csv` és a `dcl_chroma_summary.csv` állományokat. A normál mód helyben ír, a `--backup` külön `.dcl.bak` mentést készít és nem ír felül korábbi mentést. Az ismeretlen párok nem változnak. Valódi határ elvesztését okozó bontás hiba; tartományon kívüli koordinátát nem javít automatikusan. Előellenőrzési hiba esetén nincs DCL-módosítás; későbbi íráshibánál a teljes művelet nem gördül vissza.

Tracey XLSX exportálásához és a kézi tömeges szövegcsere korlátaihoz lásd a [Cpk leírás előkészítési fejezetét](README_CPK.md#2-dcl-ek-előkészítése). A Tracey-export mappaszerkezete nem automatikusan R&R vizsgálati terv. A placeholder-fejlécből a rendező nem tud valódi mérési időt kiolvasni; a Tracey fájlnévbe írt időbélyeg sem külön választható elsődleges dátumforrás.

## 3. Kapcsolók és build

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Számozott mappák szülőkönyvtára, a fő kimenetek helye. |
| `--template PATH` | Másik Excel-sablon. |
| `--tolerance-config PATH` | Közös JSON explicit útvonala. |
| `--check` | Adatellenőrzés és auditok, Excel/TXT generálás és sablonellenőrzés nélkül. |
| `--allow-incomplete` | Hiányos vizsgálat import-előnézete; a hiányzó helyek üresek maradnak. |
| `--accept-inferred` | Szándékosan nulla szélességű, átvizsgált specifikáció megtartása; nem helyettesítő tűrés számítása. |
| `--quiet` | Debug-üzenetek kikapcsolása. |
| `--no-pause` | Kilépéskori ENTER-várakozás kikapcsolása. |
| `-h`, `--help` | Súgó. |

Nincs `--strict-limits` kapcsoló, mert az R&R alapból elutasítja a felülvizsgálatra jelölt határokat. A `--allow-incomplete` nem enyhíti a rekord-, egység- vagy tűrésellenőrzést. Egy mappában nem lehet tíznél több DCL; legalább egy fájl szükséges. A hiányos mappa végén maradnak üres helyek, így egy hiányzó középső ismétlést a program nem tud a valódi pozíciójára visszatenni. Teljesen hiányzó mappának mind a tíz helye üres.

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
python .\rrmain.py --help --no-pause
```

Python 3.9 vagy újabb. A `tolerance_policy.py` az EXE-be kerülő importált modul, a JSON külön fájl. A futás visszatérési kódja: 0 siker, 1 futási hiba, 2 hibás argumentum.

A tényleges sablonhoz szükséges a `FICHIER DE MESU` és a `RECAPITULAT` munkalap, az alább megadott kiosztásban, írható cellákkal és megfelelő képletekkel. Nem lehet benne előre `RR NONMEASUREMENT` nevű lap, és a sablon nem lehet egyben a tervezett kimenet is. A `--check` a sablont nem nyitja meg.

## 4. Importálás és Excel-kiosztás

A referencia a számozott mappák és a mappán belüli fájlnévrendezés alapján elsőként megtalált DCL. Az első CSV-rekord fejléc, a többi nem üres rekordnak hat mezőt kell tartalmaznia: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ. A jellemzők száma és sorrendje, a nevek, a névleges adatok és a nyers határok egyezése kötelező. Eltérés, hibás szerkezet vagy ütköző mértékegység esetén az egész R&R import leáll. A Cpk-val ellentétben nem zár ki egy fájlt a folytatás kedvéért. Nincs automatikus egységkonverzió.

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU`, F–BC | Legfeljebb 50 jellemző munkafüzetenként. |
| 1. sor | Jellemzőnév. |
| 2–3. sor | LSL, USL. |
| 4. sor | A sablon eredeti mértékegysége; nem a DCL-ből felülírt egység. |
| 5–104. sor | Fix 100 mérési hely. Az első mappa az 5–14. sor, a második a 15–24. sor, stb. |
| `RECAPITULAT`, K1–K4 | Riportfejléc. |
| `RECAPITULAT`, M8–M57 | A blokk eredeti, egytől számozott jellemzőindexei; az utolsó blokk felesleges sorszámcellái üresek. |

A jellemzők sorszáma az eredeti DCL-pozíciót jelenti, nem egyedi név szerinti összevonást. A builder kitörli a korábbi neveket, határokat és mérési adatokat a fix bemeneti területen, de a sablon egységsorát, egyéb lapjait és képleteit megőrzi. Az eredmény számítása az Excel-sablon feladata; a Python teljes újraszámolást kér a megnyitáskor.

| Rekord | Importálás |
| --- | --- |
| Számos mérés | Az érték és a rendelkezésre álló számolt határok a mérési lapra kerülnek. |
| Felismert folyamatlépés 0 névlegessel és 0/0 számolt határral; vagy `VTAEPN[]` + `nom_nom` + azonos szöveges elvárt azonosító | A jellemző helye megmarad, de a számítási bemenet üres. A megfigyelések a külön `RR NONMEASUREMENT` lapra kerülnek (számként vagy szövegként), a nyers adatok a `merged.txt`-ben maradnak. |
| Bontott chroma tengely, hiányzó LSL és USL | A számérték importálódik, határok nélkül; tűrésalapú kiértékeléshez ez nem elég. |
| Más, azonos LSL/USL | Alapból blokkolja a generálást; `--accept-inferred` esetén a meglévő határ megmarad, de nem válik érvényes tűrésmezővé. |
| Szöveges, bontatlan összetett vagy hiányzó érték | A szöveg megmarad, a hiány üres; nem helyettesíti 0-val. |

## 5. Mit mond az R&R?

- **EV:** a mérőrendszer ismételhetősége, azonos mérési feltételek mellett.
- **AV:** a reprodukálhatóság, például a különböző operátorok közti eltérés.
- **PV:** a darabok közötti változékonyság.
- **GRR / TV:** a szóráskomponens-alapú értelmezésben `GRR = √(EV² + AV²)`, `TV = √(PV² + GRR²)`. A teljes változékonysághoz mért `%GRR = 100 × GRR / TV` különbözik a tűrésmezőhöz viszonyított százaléktól.
- **NDC:** az elkülöníthető kategóriák száma; szokásos kiinduló arány `1,41 × PV / GRR`, a végleges számítási és elfogadási szabályt a vizsgálat módszere határozza meg.

Általános támpontként a 10% alatti GRR kedvező, a 10–30%-os eredmény felhasználástól függően lehet elfogadható, 30% fölött rendszerint intézkedés szükséges. Ezek nem helyettesítik az adott vizsgálat követelményeit. A Python nem számolja önállóan ezeket a mutatókat és nem ellenőrzi, hogy a sablon képletei megfelelően kezelik-e az üres helyeket.

## 6. Kimenetek és auditok

| Fájl | Tartalom |
| --- | --- |
| `rr_sources.csv` | A 100 mérési pozíció Excel-sora, mappaszáma, ismétlésszáma és relatív forrásfájlneve, üres helyekkel együtt. |
| `rr_limit_audit.csv` | Eredeti névleges érték és határ, számolt LSL/USL, választott mód, felülvizsgálat oka. |
| `rr_characteristic_audit.csv` | Jellemzőindex, besorolás, importstátusz, számos/szöveges/hiányzó megfigyelések, üres fájlhelyek, határok, tervezett vagy tényleges munkafüzetnév, numerikus Excel-oszlopindex. |
| `RR_<terméknév>_1_50.xlsx`, … | Excel-riportok, blokkonként legfeljebb 50 jellemzővel. |
| `merged.txt` | Pontosvesszős nyers mérési mátrix a 100 fix helyre. |
| `limits.txt` | Transzponált nyers és számolt határadatok. |
| `output_multi_col.txt` | A meglévő számozott mappák saját, 10 mérési helyes nyers mátrixa. |

Az audit státuszainak prioritása (fentről lefelé az első teljesülő eset):

| `import_status` | Jelentés |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Folyamatlépés vagy kategória, nem számos vizsgálati bemenet. |
| `INCOMPLETE_OR_NONNUMERIC` | Nem mind a 100 fájlhely van betöltve, vagy szöveges/hiányzó mérés található. |
| `REVIEW_LIMITS` | Felülvizsgálandó specifikáció. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Teljes számos adatsor, de egyik vagy mindkét határ hiányzik. |
| `NUMERIC_CANDIDATE` | Teljes számos bemenet két határral, import szempontjából alkalmas jelölt; nem az R&R elfogadása. |

A `--check` sikeres adatgyűjtés után elkészíti a három CSV-auditot; utána még hibát jelezhet a tűrések felülvizsgálata miatt. Nem ír XLSX-et vagy TXT-t, és nem módosítja a DCL-eket. Normál generálásnál a munkafüzetek előbb ideiglenes mappába készülnek, majd egyenként kerülnek a végleges helyükre; a teljes készlet cseréje nem atomi. Az azonos nevű korábbi riportok lecserélhetők, az eltérő nevű régi riportok a helyükön maradnak. A program felismeri és jelzi a korábbi `generated__rr_*.xlsx` és az új `RR_…` elnevezésű régi riportokat, de nem törli őket. Az auditok és a TXT-k frissebbek lehetnek egy sikertelenül lecserélt Excelnél.

Ellenőrizd a visszatérési kódot, az időbélyegeket, a forrásfájl-kiosztást, a tűréseket és a tényleges Excel-eredményeket. Hiányos import csak előnézetként használható.

## 7. Közös tűrésbeállítás: `tolerance_config.json`

Az R&R a teljes vizsgálathoz egyetlen konfigurációt választ, ebben a sorrendben:

1. Explicit `--tolerance-config`.
2. A vizsgálat gyökerében levő JSON.
3. Az EXE vagy script saját mappájának JSON-ja.
4. A beépített szabályok.

A számozott almappák JSON-jai nem számítanak. A konfigurációk nem egyesülnek. A konzolon ellenőrizd a `Tolerance configuration:` sort. Hibás vagy explicit megadott, de nem elérhető JSON-nál a futás leáll.

A repóban található alapkonfiguráció:

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

| Beállítás | Jelentés |
| --- | --- |
| `default_numeric_mode` | `relative` vagy `percent`: százalékos eltérés; `absolute`: közvetlen határ; `require_explicit`: a besorolatlan számos esetek elutasítása. |
| `absolute_patterns`, `relative_patterns` | Teljes tesztnévre illesztett reguláris kifejezések, betűmérettől függetlenül. Kettős illeszkedés hiba, ha nincs magasabb prioritású felülírás. |
| `name_overrides` | Tesztnév szerinti felülírás (kis- és nagybetűtől független). Minden azonos nevű rekordra hat. |
| `index_overrides` | Egytől számozott jellemzőpozíció szerinti felülírás, pl. `"12": "absolute"`. A fejléc és az üres rekordok nem számítanak. |

A prioritás: index → név → minta → `nom_nom` esetén abszolút konvenció → számos névleges értéknél alapmód. A nyers határban szereplő `%` jel százalékos értelmezést kényszerít ki, kivéve ha előzőleg abszolút módot választott a szabály: ez ütközés és hiba. Két hiányzó határból nem lesz specifikáció. Ha nincs kiválasztott mód és a névleges érték nem számos, a nyers adatok megmaradnak, számolt határ nem készül.

A határokat ne a mért mintákból próbáld visszakövetkeztetni. A tesztprogram és az érvényes specifikáció alapján állítsd be őket. Az index alapú felülírásokat minden X/Y bontás és tesztsorrend-változás után ellenőrizd. A JSON módosításához nem kell új EXE-t készíteni.

| Névleges / alsó / felső (nyers) | Értelmezés | LSL / USL |
| --- | --- | --- |
| `100 / 5 / 10` | Százalékos | 95 / 110 |
| `100 / 95 / 110` | Abszolút | 95 / 110 |
| `nom_nom / 7.225e-07 / 9.775e-07` | Abszolút | 7.225e-07 / 9.775e-07 |
| `100 / -1 / 10` | Százalékos | üres / 110 |
| `0 / 10 / 10` | Százalékos | 0 / 0 (felülvizsgálandó, kivéve a felismert helykitöltő folyamatlépéseket) |

Százalékos esetben `LSL = nominal − abs(nominal) × alsó / 100`, `USL = nominal + abs(nominal) × felső / 100`.

> [!IMPORTANT]
> A `-1` csak százalékos módban jelöli a határ hiányát. Abszolút módban a −1 érvényes numerikus határ lehet. Az üres érték, `-`, `nan`, `n/a`, `none`, `null` mindkét módban hiányként kezelendő. A többi negatív százalék, fordított határ, érvénytelen vagy nem véges szám hibát okozhat; az elfogadást engedő kapcsoló ezeket nem javítja.

## 8. Kapcsolódó dokumentáció

- [Cpk Builder: 101](README_CPK.md)
- [Közös tűréslogika](tolerance_policy.py) és [alapkonfiguráció](tolerance_config.json).

Az aktuális EXE-t, az üzemi mérési fájlokat és a tényleges Excel-sablon képleteit egy ismert eredményű vizsgálaton külön is ellenőrizd.

# Cpk – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [R&R](README_RANDR.md)

## 1. Mit vizsgálunk?

A folyamatképességhez a gyártási folyamat reprezentatív mintáira van szükség. Az átlag eltérése a tűrésmező közepétől és a mérések szórása egyaránt számít. A program teljes mintaszórást használ, ezért az Excelben Cpk/Cp néven megjelenő mutatók statisztikailag Ppk/Pp jellegűek. Klasszikus Cpk-hoz megfelelő folyamaton belüli szórásbecslés szükséges.

**A Cpk és R&R adatállomány legyen külön.** Ugyanazon darab ismételt mérései elsősorban a mérés variációját jellemzik, nem a teljes gyártási folyamatot. A Cpk-program nem ellenőrzi a fizikai darabok egyediségét, a folyamat stabilitását vagy a mintavétel reprezentativitását. Nem garantálja, hogy az ismételt mérések szórása kisebb, de a darabok közötti variáció kihagyásával túl kedvező képességi eredmény adódhat.

## 2. Gyors indítás és kapacitás

Python 3.9+ és `openpyxl` szükséges. Bontsd ki a `templates.zip`-et a [sablonútmutató](README_TEMPLATES.md) szerint.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_HU.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
```

A `--root` alapból a program/EXE könyvtára. A bejárás rekurzív; minden közvetlenül DCL-t tartalmazó könyvtár önálló riportot kap. Nincs `--recursive` vagy builder `--check` kapcsoló. A megadott gyökérben ne legyenek R&R fájlok, archív DCL-másolatok vagy tesztadatok.

| Korlát | Érték |
| --- | ---: |
| Elfogadott DCL egy mappában | 200 |
| Jellemző egy DCL-ben | 996 |
| Kimenet | `Cpk_<termék>.xlsx` mappánként |

Az egyetlen mérés nem ad szórásalapú képességet. 2–29 elfogadott minta esetén a builder figyelmeztet; a szükséges darabszámot a jóváhagyott vizsgálati terv határozza meg, nem ez a figyelmeztetési küszöb. Nincs automatikus mintadarabolás.

A konzol termékmegnevezést és mérőeszköz-azonosítót kér minden feldolgozott mappához. Ezek C2 és C3 cellákba kerülnek; I3 a futtatás napja. A `--no-pause` csak a kilépéskori várakozást kapcsolja ki.

### Kapcsolók

| Kapcsoló | Hatás |
| --- | --- |
| `--root PATH` | Bejárás kezdőkönyvtára |
| `--template PATH` | Kibontott XLSX |
| `--tolerance-config PATH` | Explicit közös JSON |
| `--strict-limits` | Felülvizsgálandó specifikáció esetén az adott mappa riportja blokkolt |
| `--accept-inferred` | Szándékosan megtartott nulla szélességű tűrés; képességet nem tesz számíthatóvá |
| `--quiet` | Debug kimenet nélkül |
| `--no-pause`, `--help` | Kilépési várakozás nélkül / súgó |

A két tűréskapcsoló egymást kizárja. A GitHubon megtekintett Cpk-verzió automatikusan a program mellett keresi a magyar konfigurálható, majd a régebbi utótag nélküli konfigurálható sablont; egyébként NAS útvonalat használ. A `templates/` almappában lévő fájlhoz add meg az explicit útvonalat.

EXE-készítés Windows alatt:

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\cpk_gecc.exe --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
```

A JSON és XLSX külső fájl. A `tolerance_policy.py` importként kerül az EXE-be. Kilépési kód: 0 siker, 1 feldolgozási hiba, 2 hibás argumentum.

## 3. DCL-ek előkészítése

### Tracey XLSX → DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) az A:H oszlopokból olvas: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. A nem üres munkalapok külön kimeneti almappákat kapnak; a mérési futások azonosító, dátum és folyamatszám szerint különülnek el. A fájlnév tartalmazza a sorozatszámot és az időbélyeget. A DCL fejlécben helykitöltők lehetnek, ezért az eredeti Tracey forrást is őrizd meg.

```powershell
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --no-pause
```

`--input` nélkül a `--root` könyvtár legfrissebben módosított, nevében `src`-t tartalmazó XLSX-ét keresi. Alapértelmezett kimenet `dcl__output`. A `--target` (alap 50) csak várt fájlszám, nem pótol adatot. A `--check` nem ír kimenetet; újraexportálás a megfelelő nyers DCL-eket lecserélheti. Nem végez tűrésszámítást és optikai bontást. A megjelölt szintetikus fájlokat és az auditlapot tartalmazó bemeneteket elutasítja.

### Wide / HVCH XLSX → DCL

A [wide konverter](README_WIDE_EXPORT.md) külön forrásformátumot kezel: egy sor egy mérési futás, a jellemzőkhöz MIN / mért / MAX oszlopok tartoznak. A B oszlop adja a sorozatszámot, az E az időbélyeget. Nem használja a Tracey `src` automatikus keresését: a forrás és a cél a program elején rögzített útvonal. A DCL `nom_nom` mezője az abszolút határok értelmezését szolgálja (ha nincs felülíró szabály). Csak önálló, reprezentatív gyártási minták wide exportját használd Cpk-hoz; R&R újramérések és az `extra` archívum ne kerüljenek a rekurzív Cpk keresés alá.

### Opcionális metaadat-javítás

```powershell
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --check --no-pause
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --no-pause
```

A szövegcsere rekurzív, több `--replace` megadható. Az első CSV-rekord védett; a mezők száma és a mért érték/státusz alapértelmezésben nem változhat. Írás előtt jóváhagyást kér, és `.dcl.bak` mentést készít; meglévő mentést nem ír felül. A tömeges művelet nem teljes tranzakció. A `--allow-measurement-edits` kizárólag engedélyezett formátumkonverzióhoz való, nem eredmények utólagos javításához.

### Optikai koordináták bontása

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --apply --backup --no-pause
```

A `CIEX`, `CHROMACITY`, `CHROMATICITY` végű ismert koordinátapárokból `_X` és `_Y` rekord készül. A számok pontossága és a státusz megmarad. A bontó a felismert optikai hiányjelzőket egységesíti, de valódi specifikációt nem törölhet; ismeretlen vagy idézőjeles összetett rekordnál nem végez bizonytalan átírást. A CIE xy tartományon kívüli érték diagnosztikai figyelmeztetés, nem automatikus értékmódosítás. `--root` lehet DCL vagy mappa. Alapból helyben ír, ezért használj `--backup`-ot. Az eredmény `dcl_audit.csv` és `dcl_chroma_summary.csv` alapján követhető. A builder nem bont automatikusan X/Y párokat.

## 4. Importálás és Excel

Egy fejléc után hat mezős rekordok következnek: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ. Az első fájlnévrendben lévő DCL a referencia. Azonos rekordpozícióban azonos név, nominal és nyers határ szükséges. Eltérő szerkezetű mintát a Cpk kizár; hibás rekord vagy egységütközés a mappa feldolgozását megszakíthatja. Automatikus mértékegység-átváltás nincs. Az ismétlődő tesztnevek külön sorok maradnak.

| Hely | Tartalom |
| --- | --- |
| A:L, 5. sortól | Név, Cpk, Cp, Cpl, Cpu, átlag, szórás, maximum, minimum, terjedelem, LSL, USL |
| M:O | Név és számolt tűréshatárok |
| P | Nem törölt elválasztó oszlop |
| Q:HH | Legfeljebb 200 minta, a tényleges tartomány szerint |
| `Characteristic chart!B3` | Négyszámjegyű index és jellemzőnév |
| `Characteristic chart!B8` | Konfigurálható cél-Cpk |

A forráslapot a `CpkSource` tábla azonosítja (M1:N2); a program az új lapnevet N2-ben is frissíti. Ne nevezd át kézzel a lapot N2 egyeztetése nélkül. A szöveges és hiányzó mérések nem lesznek nullák. A felismert folyamatlépések, kategorikus azonosítók és specifikáció nélküli bontott koordináták numerikus elemzése elmaradhat. Hiányos vagy állandó mintasor, nulla szélességű határ esetén a képesség nem értelmezhető; leíró statisztika adott esetben megmarad. A gyártásból származó tényleges tűrésen kívüli numerikus mérést ne távolítsd el pusztán a FAIL státusz miatt.

## 5. Statisztikai háttér

A minta átlaga és mintaszórása:

$$\bar x=\frac{1}{n}\sum_{i=1}^{n} x_i,\qquad s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar x)^2}{n-1}}.$$

A normális eloszlásnál az átlag ±1σ, ±2σ és ±3σ tartományának elméleti valószínűsége rendre körülbelül 68,27%, 95,45% és 99,73%. A teljes 6σ szélesség ±3σ. Ezek nem garantált termelési kihozatali arányok, különösen nem instabil vagy nem normális eloszlásnál.

| Mutató | Matematikai képlet a használt s becsléssel |
| --- | --- |
| Cp | (USL − LSL) / (6s) |
| Cpl | (x̄ − LSL) / (3s) |
| Cpu | (USL − x̄) / (3s) |
| Cpk általános definíció | MIN(értelmezhető Cpl, Cpu) |

A Cp-hez két megfelelően rendezett határ kell. Egyoldali specifikációhoz a megfelelő egyoldali index értelmezhető. Pozitív szórás és elegendő adat nélkül nincs képességmutató. A program `STDEV` képlete teljes mintaszórás, ezért az eredmény Ppk/Pp jellegű.

### Negatív Cpk – verziófüggő viselkedés

A 2026-12-14-i forrásellenőrzéskor a `cpk_measurement_audit.py` már előjeles minimumot számolt, de a `cpkmain.py` még nullára korlátozta az Excel képletét. A két eszköz eltérhet, amíg a builder képletírását nem frissítik.

A GitHubon ellenőrizhető `cpkmain.py` `write_formulas()` függvénye még a következő sémát írja a B oszlopba:

```excel
=IF(COUNT(D5:E5)=0,"",MAX(0,MIN(D5:E5)))
```

Ez a negatív indexet 0-ra cseréli. Az általános definíció nem korlátozza az előjelet. LSL=90, USL=110, s=1 esetén:

| Átlag | Standard előjeles Cpk | Nullára korlátozott Cpk |
| ---: | ---: | ---: |
| 100 | 3,333 | 3,333 |
| 110 | 0 | 0 |
| 112 | −0,667 | 0 |
| 115 | −1,667 | 0 |

A negatív érték azt jelzi, hogy az átlag túl van a specifikációs határon. Nem negatív szórás. A nullára korlátozás pozitív elfogadási küszöbnél önmagában nem okoz átminősítést, de eltünteti az eltérés mértékét. A korábban átadott standardizált csomag előjeles képletet használt (`MIN` a külső `MAX` nélkül); a jelenlegi GitHub-forrásból ez nem igazolható. A builder felülírhatja a sablon B oszlopát, ezért a helyi kódot és az audit számítását a generált képletekkel együtt kell ellenőrizni. Ez a dokumentáció nem módosítja őket.

### Grafikonok és célérték

- 6σ mód: megfigyelt sáv `x̄ ± 3s`; a figyelmeztetés alapértéke 1,67.
- Konfigurálható mód: `T` pozitív cél-Cpk (B8), `d` az átlag távolsága a legközelebbi érvényes határtól. Ha `d > 0`, a megengedett szórás `d/(3T)`, a célsáv `x̄ ± d/T`.

A célsáv nem tényleges SPC-szabályozási határ. A Cpk célérték megváltoztatása nem módosítja a mért mintából számolt indexet. A generált konfigurálható riport színezése a célértékhez igazodik. A minőségkapacitás fogalma: `CQU = USL − x̄ − 3s`, `CQL = x̄ − 3s − LSL`, `CQ = min(CQU,CQL)`; ezek nem külön alapriport-oszlopok. Magas képességindex nem bizonyít folyamatstabilitást.

## 6. Közös tűréspolitika

Mindkét builder a [tolerance_policy.py](tolerance_policy.py) és [tolerance_config.json](tolerance_config.json) alapján számol. A Cpk konfigurációkeresése: explicit útvonal → aktuális DCL-mappa → bejárási gyökér → program/EXE könyvtár → beépített szabály. Egy fájlt választ, nem egyesít konfigurációkat.

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

Prioritás: 1-től számozott index → név → teljes névre illesztett regex → `nom_nom` konvenció → numerikus nominal esetén alapértelmezés. A névillesztés kis-/nagybetűtől független; ütköző abszolút és relatív minta hibát okozhat. A `relative` és `percent` azonos jelentésű, az `absolute` közvetlen határt, a `require_explicit` numerikus alapértelmezés explicit osztályozást igényel. A `%` jel százalékos módot választ; abszolút beállítással ütközve hiba.

Százalékos számítás: LSL = n − |n| × alsó/100; USL = n + |n| × felső/100. Abszolút módban a megadott határ közvetlenül kerül be. A `-1` csak százalékos módban hiányjelző; abszolút módban tényleges érték lehet. A `-`, üres, `nan`, `n/a`, `none`, `null` hiányt jelöl. Nem numerikus nominalnál, megfelelő mód nélkül a nyers határ nem lesz számított határ.

| Nominal / alsó / felső | Mód | Számított határ |
| --- | --- | --- |
| 100 / 5 / 10 | relatív | 95 / 110 |
| 100 / 95 / 110 | abszolút | 95 / 110 |
| nom_nom / 0.1 / 0.2 | abszolút | 0.1 / 0.2 |
| 100 / -1 / 10 | relatív | üres / 110 |
| 0 / 10 / 10 | relatív | 0 / 0, felülvizsgálat |
| - / 890 / 1105 | nincs explicit szabály | számított határ nincs |

A fordított határ, érvénytelen szám, negatív százalékos nagyság (`-1` kivételével) hiba. A `--accept-inferred` nem javítja ezeket. X/Y bontás után az indexfelülírásokat ellenőrizni kell.

A [minta DCL](sample%20dcl.dcl) tartalmaz hiányzó nominal mellett numerikus optikai intenzitáshatárokat és további HAMEG lépéseket. Ezeket a jelenlegi alapkonfiguráció nem mind osztályozza. Csak jóváhagyott teszter-specifikáció alapján állíts be abszolút szabályokat vagy folyamatlépés-besorolást; ne pótolj feltételezett határokat. Ez a dokumentáció nem változtat a JSON-on.

## 7. Kimenetek, ellenőrzés

| Fájl | Funkció |
| --- | --- |
| `Cpk_<termék>.xlsx` | Generált riport |
| `cpk_sources.csv` | Elfogadott DCL és Excel mintaoszlop |
| `cpk_dcl_filter_audit.csv` | Kizárt/elfogadott fájl és indok |
| `cpk_limit_audit.csv` | Nyers/számolt határok és mód |
| `cpk_characteristic_audit.csv` | Adatdarabszám, besorolás, értelmezhetőség |
| `merged.txt`, `limits.txt` | Nyers mérési mátrix és határadatok |

Státuszok: `EXCLUDED_NONMEASUREMENT`, `ZERO_WIDTH`, `INCOMPLETE_OR_NONNUMERIC`, `INSUFFICIENT_OR_CONSTANT`, `NO_NUMERIC_SPEC`, `NUMERIC_CANDIDATE`. A numerikus jelölt nem termékjóváhagyás. Hiba esetén az adott mappa régi riportja megmaradhat az új auditok mellett; a builder megpróbálja a többi mappát is feldolgozni. Ellenőrizd az időbélyegeket és a kilépési kódot. Excelben számoltasd újra a munkafüzetet és ellenőrizd az A4 fekvő grafikont.

## 8. Audit és elkülönített tesztelés

A [cpk_measurement_audit.py](cpk_measurement_audit.py) kész XLSX-et ellenőriz; `openpyxl` és `lxml` szükséges. A forráslapot a `CpkSource` és a fejléc alapján azonosítja, a mintatartományt a sor `STDEV` képletéből olvassa. Kizárt, képletes vagy hiányos bemenetet nem kezel teljes numerikus mintaként.

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK" --list-only
python .\cpk_measurement_audit.py "C:\Measurements\CPK\FCT_A\Cpk_FCT_A.xlsx" --output-dir "C:\Tests\Synthetic" 
```

| Kapcsoló | Jelentés |
| --- | --- |
| `input` | XLSX vagy keresési gyökér (alapból aktuális munkakönyvtár) |
| `--list-only` | Fájlnév szerinti lista, megnyitás nélkül |
| `--output-dir PATH` | Külön tesztkönyvtár |
| `--seed N` | Reprodukálható teszt |
| `--threshold N` | Auditküszöb, egyébként B8 vagy 1,67 |
| `--default-target N` | Interaktív teszt célértéke |
| `--sheet NAME` | Forráslap kiválasztása |

Az eredeti fájlt nem írja felül. A tesztmásolat egyedi `_SYNTHETIC_TEST_ONLY.xlsx` névvel és `SYNTHETIC TEST AUDIT` munkalappal készülhet, az eredeti és tesztértékek, cellacímek és forráslenyomat nyomon követésével. Az XLSX képletei és grafikonjai megmaradnak a tervezett tesztfolyamatban; Excel-újraszámolás szükséges. A tesztmásolat nem mérési bizonyíték. A tényleges folyamatproblémát valódi mérés, gyökérok-elemzés és jóváhagyott korrekció alapján kezeld.

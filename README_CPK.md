# Cpk – 101

A Cpk azt mutatja meg, hogy a folyamat mennyire fér el a tűréshatárok között. Lehet, hogy az átlag pontosan a névleges értéken van, de túl nagy a szórás. Az is lehet, hogy kicsi a szórás, viszont az átlag túl közel van az egyik határhoz. Mindkét esetben gond lehet a gyártással.

A program használata mellett azt is megnézzük, mit jelentenek az Excelben látható számok. Az angol és magyar szakkifejezéseket a [rövidítések jegyzékében](ABBREVIATIONS.md) találod.

## 1. Gyors indítás

A gyökér és az összes almappa bejárása automatikus. Minden olyan könyvtár, amelyben közvetlenül DCL található, külön vizsgálat. A `--root` alapértéke a Python-fájl vagy a futtatható EXE saját könyvtára, nem az aktuális terminálmappa. Nincs `--recursive` kapcsoló.

```text
CPK/
├── cpkmain.py
├── tolerance_policy.py
├── tolerance_config.json
├── base_Cpk_configurable_target_HU.xlsx
├── FCT_A/ (DCL-ek)
└── FCT_B/ (DCL-ek)
```

```powershell
python .\cpkmain.py --root "C:\CPK" --template "C:\Templates\base_Cpk_configurable_target_HU.xlsx"
python .\cpkmain.py --root "C:\CPK" --template "C:\Templates\base_Cpk_6sigma_HU.xlsx"
```

### Excel-sablon kiválasztása

| Sablon neve a jelenlegi kiadásban | Nyelv | Grafikon határai |
| --- | --- | --- |
| `base_Cpk_6sigma.xlsx` | EN | Megfigyelt átlag ± 3s |
| `base_Cpk_6sigma_HU.xlsx` | HU | Megfigyelt átlag ± 3s |
| `base_Cpk_configurable_target.xlsx` | EN | Cél-Cpk alapján megengedett sáv |
| `base_Cpk_configurable_target_HU.xlsx` | HU | Cél-Cpk alapján megengedett sáv |

Ha nem adod meg a `--template` kapcsolót, a program először a saját mappájában keresi a `base_Cpk_configurable_target_HU.xlsx`, majd a `base_Cpk_configurable_target.xlsx` fájlt. Ha egyik sincs ott, a beállított NAS-útvonalat használja (`cpk&randr\to_be_used\base_Cpk_configurable_target_EN.xlsx`). Az angol sablon neve `_EN` végződésű is lehet. Ha ilyen fájlod van, vagy a sablon a `templates` almappában található, add meg a pontos útvonalat. A relatív útvonal a terminál aktuális mappájához képest értendő.

### Riportfejléc és fájlnév

Minden feldolgozott DCL-könyvtárhoz külön kér fejlécet:

| Konzol | Riportcella |
| --- | --- |
| `Product designation:` | C2 – termékmegnevezés |
| `Measurement equipment ID:` | C3 – mérőeszköz azonosítója |
| Futtatás napja | I3 – dátum (`yyyy-mm-dd`) |

A kimenet `Cpk_<termékmegnevezés>.xlsx`, az érintett DCL-mappában. A forráslap nevét a program a termék megnevezéséből képezi, tiltott karakterek helyettesítésével és az Excel/Windows hosszkorlátainak figyelembevételével; az eredeti fejlécszöveget megtartja. A `--no-pause` nem váltja ki az adatbekérést. A `Characteristic chart` lap neve nem változik.

## 2. DCL-ek előkészítése

### Ha még nincs kész a DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) a Tracey-export első nyolc oszlopát olvassa: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. Minden nem üres munkalaphoz külön kimeneti almappát készít. A sorozatszám, dátum és folyamatszám alapján külön kezeli az eltérő mérési futásokat. A DCL fájlnevében benne lesz a sorozatszám és az időpont. A `--target` alapértéke 50; ez csak a várt mintaszám, nem egészíti ki a hiányzó méréseket.

```powershell
python -m pip install pandas openpyxl
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --no-pause
```

`--input` nélkül a `--root` (alapból program/EXE mappa) legfrissebben módosított, `src`-t tartalmazó XLSX-ét keresi. Alapértelmezett kimenet: `dcl__output`. További kapcsolók: `--target N`, `--quiet`, `--help`. A `--check` nem ír fájlt. Újraexportálás a megfelelő DCL-eket nyers adatokkal lecserélheti; nem odaillő DCL-eket tartalmazó kimenet esetén leáll. Az előkészítő lépéseket ezután ismételd meg.

A Tracey-exportáló nem számít tűréshatárokat, és nem bontja szét az optikai koordinátákat. Nem dolgozza fel a `SYNTHETIC_TEST_ONLY`, `SYNTHETIC TEST ONLY`, `SYNTHETIC-TEST-ONLY` jelölésű fájlokat, illetve a `SYNTHETIC TEST AUDIT` lapot tartalmazó Excel-fájlokat. A második ellenőrzés akkor is működik, ha a tesztfájlt átnevezték. Ettől még mindig ellenőrizni kell, hogy a bemeneti adatok valódi mérések-e.

### Kézi tömeges szövegcsere (opcionális)

A [batch_mod_dcls.py](batch_mod_dcls.py) a megadott szövegeket az összes érintett DCL-ben lecseréli, az almappákban is. A kis- és nagybetűs fájlkiterjesztéseket egyaránt kezeli. Több `--replace` kapcsolót is megadhatsz, a cseréket a megadott sorrendben végzi el. Kapcsoló nélkül bekéri a keresett és a helyettesítő szöveget.

```powershell
python .\batch_mod_dcls.py --root "C:\CPK\dcl__output" --replace "REGI_NEV" "UJ_NEV" --check --no-pause
python .\batch_mod_dcls.py --root "C:\CPK\dcl__output" --replace "REGI_NEV" "UJ_NEV" --no-pause
```

- A DCL első rekordját, a fejlécet nem módosítja. Az első mérési sor már részt vesz a cserében. Ellenőrzi a UTF-8 kódolást és azt, hogy minden mérési rekordnak hat mezője legyen. A BOM jelölést megőrzi.
- Alapból nem engedi a mért érték vagy a státusz módosítását. A névleges értéket és a tűréseket is csak jóváhagyott adatok alapján javítsd. A `--allow-measurement-edits` kizárólag engedélyezett adatkonverzióhoz használható, nem a mérési eredmény javítására.
- A `--check` csak megmutatja, mi változna. Írás előtt jóváhagyást kér (`y`/`yes`), és kötelező `.dcl.bak` biztonsági másolatot készít. Meglévő mentést nem ír felül. Ha közben hiba történik, az addig sikeresen módosított fájlokat nem állítja automatikusan vissza.

### LED / chroma X és Y szétválasztása

A [dcl_checker_chromamain.py](dcl_checker_chromamain.py) a `CIEX`, `CHROMACITY` és `CHROMATICITY` végű optikai jellemzők X és Y értékeit két külön sorba teszi, `_X` és `_Y` végződéssel. A mért számokat nem változtatja meg. Ha egy már szétválasztott jellemzőnél a névleges érték és mindkét határ hiányt jelöl (például `NOM_NOM, -1, -1`), ezeket egységesen `-` jelre cseréli. Így nem lesz belőlük tévesen nulla szélességű tűrés. Valódi tűrést nem töröl; ha nem tudja biztonságosan elvégezni a bontást, hibát jelez.

```powershell
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --apply --backup --no-pause
```

A `--root` könyvtár vagy DCL-fájl. A bontó a hatmezős, idézőjel nélküli DCL-formátumot kezeli; idézőjeles rekordnál nem kísérel meg bizonytalan átírást. Az ismeretlen számpárokat nem bontja; a CIE xy tartományon kívüli mérés figyelmeztetés, nem automatikus korrekció. Az auditok: `dcl_audit.csv`, `dcl_chroma_summary.csv` (többek között `NORMALIZE`, `TO_NORMALIZE`, `normalized_axes`). Előellenőrzési hibánál nem kezdi meg a DCL-ek átírását.

> [!WARNING]
> A chroma bontó alapból helyben ír, **mentés nélkül**. A `--backup` opcionális, de ajánlott. A már elvégzett cseréket későbbi íráshiba esetén nem vonja vissza. A Cpk program maga nem bont X/Y rekordot.

## 3. Kapcsolók és EXE készítése

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Bejárás gyökere. |
| `--template PATH` | Sablon megadása. |
| `--tolerance-config PATH` | Minden vizsgálathoz ugyanaz a tűréskonfiguráció. |
| `--strict-limits` | Felülvizsgálandó specifikáció esetén az adott mappa riportja nem készül el. |
| `--accept-inferred` | Régi kompatibilitás; a nulla szélességű tűréshez ettől nem készül mutató. |
| `--quiet` | Hibakeresési üzenetek elrejtése. |
| `--no-pause` | Kilépéskori ENTER-várakozás kikapcsolása. |
| `--help` | Súgó. |

A két tűréskapcsoló kölcsönösen kizárja egymást. A Cpk riportkészítő programnak nincs `--check` módja. Kilépési kód: 0 siker, 1 feldolgozási hiba, 2 hibás parancssori argumentum. Python 3.9+; a riportkészítő programhoz `openpyxl` szükséges.

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\cpk_gecc.exe --root "C:\CPK" --template "C:\Templates\base_Cpk_configurable_target_HU.xlsx"
```

A JSON és az XLSX külső fájl marad, a Python-modul importtal kerül az EXE-be. A sablon és a tervezett kimenet útvonala nem lehet azonos.

## 4. Importálás és Excel-kiosztás

Egy DCL-ben az első CSV-rekord a fejléc. A nem üres mérési rekord hat mezőből áll: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ. Mappánként a kis- és nagybetűtől független fájlnévrendben első DCL adja a referenciát. Rekordszám, jellemzősorrend, név, nyers névleges és tűrésmezők egyezése szükséges. Eltérésnél az egész mintafájlt kizárja; hibás rekord vagy mértékegység-ütközés viszont megszakítja az adott mappa feldolgozását. Nincs automatikus egységkonverzió. Az ismétlődő tesztnevek külön sorok maradnak.

Legfeljebb **996 jellemző és 200 elfogadott DCL** fér egy riportba; nincs automatikus darabolás. 1 elfogadott DCL esetén képességmutató nem számítható; 2–29 esetén a program figyelmeztet. Ez nem mintavételi jóváhagyás.

A program nem az éppen megnyitott Excel-lapot keresi, hanem azt, amelyiken a `CpkSource` tábla található. Pontosan egy ilyen tábla lehet, az `M1:N2` tartományban, `Product ID` és `Worksheet name` oszlopnévvel. A sablonban az adatlap neve `trial5`. A program a magyar vagy angol fejlécet, a `Characteristic chart` lapot és a B3 legördülő listát is ellenőrzi. Amikor az adatlap megkapja a termék nevét, N2-ben is frissíti a lapnevet. Ha kézzel nevezed át a lapot, N2-t is javítsd.

| Excel-hely | Tartalom |
| --- | --- |
| A–L, 5. sortól | Elemzés: jellemző, Cpk, Cp, Cpl, Cpu, átlag, szórás, max., min., terjedelem, LSL, USL. |
| M–O | Jellemzőnév, számolt LSL és USL. |
| P | Nem törölt elválasztó oszlop. |
| Q-tól | Mintaadatok, az elfogadott DCL-ek sorrendjében. |
| `Characteristic chart!B3` | Sorszámos jellemzőválasztó (`0001 \| név`), azonos és helyettesítő karaktert tartalmazó nevekhez is. |
| `Characteristic chart!B8` | Konfigurálható sablon cél-Cpk értéke (alapból 1,67). |

A régi adatokat és a nem használt elemzési sorokat törli, a formázást megtartja. A számok számként kerülnek az Excelbe, a szövegek szövegként, a hiányzó adatok helye üres marad. A felismert mértékegységet leválasztja a számról. A határokat a számított pontossággal, külön kerekítés nélkül írja be.

| Rekord | Kezelés |
| --- | --- |
| Ismert folyamatlépés 0 névlegessel és 0/0 határral; speciális `VTAEPN[]` szöveges kategória | Nyers érték megmarad; nincs numerikus elemzés. |
| Bontott chroma tengely, numerikus névleges és számolt határok nélkül | Név és nyers érték megmarad, elemzése üres. |
| Bontatlan X/Y vagy egyéb szöveg | Nyers szöveg megmarad, nem válik nullává. |
| Hiányos vagy nem numerikus mintasor | B–E üres; a rendelkezésre álló számok leíró statisztikája megmaradhat. |
| Azonos LSL és USL | B–E üres, határok és leíró statisztika megmarad; szigorú módban blokkolt riport. |

## 5. Miért számít az átlag és a szórás?

### 5.1. ATH, FTH és a normális eloszlás

- **LSL = ATH**: alsó tűrési határ (Lower Specification Limit).
- **USL = FTH**: felső tűrési határ (Upper Specification Limit).
- **TW**: a tűrésmező szélessége, $USL-LSL$; nem azonos a fél tűréssel.

Példa: 5,2 Ω névleges érték, ±1% tűrés. Az alsó határ 5,148 Ω, a felső 5,252 Ω. A DCL-ben álló `30` viszont lehet százalék vagy abszolút határ. Ezért van a közös tűréskonfiguráció; lásd a 7. fejezetet.

Normális eloszlásnál az átlag körüli szórássávokhoz ismert valószínűségek tartoznak. A teljes 6σ szélesség az átlagtól balra és jobbra 3σ-t jelent, nem ±6σ-t.

![A normális eloszlás és a szórássávok](docs/images/normalis-eloszlas.png)

A standard normális eloszlásnál az átlag 0, a szórás 1. Az általános normális eloszlás sűrűségfüggvénye:

$$
f(x)=\frac{1}{\sigma\sqrt{2\pi}}\exp\left[-\frac{1}{2}\left(\frac{x-\mu}{\sigma}\right)^2\right],\qquad \sigma>0.
$$

| Sáv | Elméleti valószínűség normális eloszlásnál |
| --- | ---: |
| $\mu\pm\sigma$ | 68,27% |
| $\mu\pm2\sigma$ | 95,45% |
| $\mu\pm3\sigma$ | 99,73% |
| $\mu\pm4\sigma$ | 99,9936% |

Ezek az értékek normális eloszlás esetén érvényesek; nem jelentik azt, hogy a gyártásban biztosan ilyen lesz a kihozatal. A centrális határeloszlás tétele az összegek és átlagok eloszlásáról szól, nem arról, hogy minden egyedi mérés normális eloszlású.

<details>
<summary>A centrális határeloszlás tétele</summary>

![Centrális határeloszlás tétele](docs/images/centralis-hatareloszlas.png)

</details>

### 5.2. Szabályozott, illetve megfelelő folyamat – nem ugyanaz

![Szabályozott és szabályozatlan folyamat](docs/images/szabalyozott-folyamat.png)

Egy folyamat lehet stabil, miközben túl nagy a szórása, vagy az átlaga túl közel van a tűréshatárhoz. Fordítva is igaz: egy magas Cpk-érték még nem bizonyítja, hogy a folyamat időben stabil. Ehhez a mérések sorrendjét és a gyártási körülményeket is ellenőrizni kell. A rajzon előírt tűréshatárok nem azonosak a statisztikai szabályozási határokkal.

### 5.3. Korrigált képességi index: az Excelben mit számolunk?

![Korrigált képességi index – eredeti képletek](docs/images/korrigalt-kepessegi-index.png)

Az ábrán szereplő $k$ értéke az Excel számításában 3.

Az átlag `x̄`, a teljes numerikus mintasor mintaszórása `s = STDEV(...)` (n−1 nevező). Ha minden mérés numerikus, a két sablon ugyanazokat a mutatókat számítja:

| Mutató | Képlet |
| --- | --- |
| Cp | `(USL − LSL) / (6s)` |
| Cpl | `(x̄ − LSL) / (3s)` |
| Cpu | `(USL − x̄) / (3s)` |
| Cpk | `MAX(0, MIN(értelmezhető Cpl, Cpu))` |

Ugyanezek a képletek matematikai jelöléssel:

$$
\bar x=\frac{1}{n}\sum_{i=1}^{n}x_i,\qquad s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar x)^2}{n-1}}
$$

$$
C_p=\frac{USL-LSL}{6s},\quad C_{pl}=\frac{\bar x-LSL}{3s},\quad C_{pu}=\frac{USL-\bar x}{3s}
$$

$$
C_{pk,\mathrm{Excel}}=\max\left(0,\min(C_{pl},C_{pu})\right)
$$

A Cp-hez alsó és felső tűréshatár is kell. Ha csak az egyik van megadva, a Cpk-t az adott oldali Cpl vagy Cpu adja. Nulla szórásnál, illetve ha nem számítható szórás, nincs értelmezhető képességmutató. A program a teljes minta szórását használja, ezért a számítás szigorúan véve Pp/Ppk jellegű. Az Excelben a Cpk nem lehet negatív, mert a jelenlegi képlet nullára korlátozza. Ez az Excel saját szabálya, nem a Cpk általános definíciója.

A minőségkapacitás azt mutatja meg, mennyi hely marad az átlag körüli ±3s sáv és a tűréshatárok között. Ha közelebb visszük az átlagot a tűrésmező közepéhez, vagy csökkentjük a szórást, több tartalékunk maradhat. Az Excelben ez jelenleg nem külön számított oszlop.

$$
C_{QU}=USL-\bar x-3s,\qquad C_{QL}=\bar x-3s-LSL,\qquad C_Q=\min(C_{QU},C_{QL}).
$$

<details>
<summary>Minőségkapacitás – képletek és ábrák</summary>

![Minőségkapacitás képletei](docs/images/minosegkapacitas.png)

![A minőségkapacitás célja](docs/images/minosegkapacitas-elmelet.png)

</details>

> [!NOTE]
> A mintaszámot a vevői követelmény, a vizsgálat típusa és a jóváhagyott mérési terv alapján válaszd. Ha például 125 külön darabra van szükség, 125 valóban külön darab mérését kell összegyűjteni. A program nem ellenőrzi ezt a követelményt.

### 5.4. Grafikonok: 6σ vagy cél-Cpk?

- **6σ:** `x̄ ± 3s`; a fő riport figyelmeztetési küszöbe 1,67. Ez megfigyelt szórássáv, nem mozgó terjedelmen alapuló SPC-szabályozókártya.
- **Konfigurálható:** pozitív `T = B8` cél-Cpk. Ha az átlag és a legközelebbi tűréshatár távolsága `d` pozitív, a megengedett szórás `s_allowed = d/(3T)`, a célsáv `x̄ ± d/T`. Egyoldali esetben a rendelkezésre álló határt használja. A riport figyelmeztető színezése is a B8 értékét használja. A célsáv nem tényleges folyamatstabilitási határ. A cél módosítása nem változtatja meg a mért adatokból számolt Cp/Cpk indexet.

A különbség képlettel, ahol $c>0$ a B8-ban beállított cél-Cpk, $d$ pedig az átlaghoz legközelebbi érvényes tűréshatár távolsága:

$$
L_{obs},U_{obs}=\bar x\mp3s,\qquad \sigma_{allowed}=\frac{d}{3c},\qquad L_{target},U_{target}=\bar x\mp\frac{d}{c}.
$$

A célsáv tehát azt mondja meg, mennyi variáció lenne megengedhető az adott célhoz, nem azt, hogy mennyi volt ténylegesen.

### 5.5. A4 nyomtatás

A program beállítja a B3 jellemzőválasztót, a grafikon adatforrását és az Excel újraszámolását. A régi, tárolt grafikonértékeket törli, hogy ne a korábbi adatok jelenjenek meg. A Python nem számolja ki az Excel képleteit.

| Nyomtatási hely | Beállítás |
| --- | --- |
| `Characteristic chart` | A4 fekvő, `A1:L31`, 1 oldal széles × 1 oldal magas. |
| Termék nevű riportlap | A4 fekvő, `A1:L<utolsó sor>`, 1 oldal széles, tetszőleges oldalmagasság; 1–4. sor ismételve. |

A nyers mérési oszlopok nincsenek az alap nyomtatási tartományban. Excelben megnyitás után újraszámolás, mentés, nyomtatási kép ellenőrzése szükséges.

## 6. Kimenetek és ellenőrzés

| Fájl | Tartalom |
| --- | --- |
| `Cpk_<termék>.xlsx` | Az adott mappa riportja. |
| `cpk_dcl_filter_audit.csv` | Referencia, elfogadott és kizárt DCL-ek, eltérés oka. |
| `cpk_limit_audit.csv` | Nyers és számolt specifikáció, mód és felülvizsgálati jelzés. |
| `cpk_characteristic_audit.csv` | Jellemző sorszáma, numerikus, hiányzó és szöveges adatok száma és kiértékelhetőség. |
| `cpk_sources.csv` | Elfogadott DCL-ek Excel-oszlopai Q-tól. |
| `merged.txt`, `limits.txt` | Pontosvesszős nyers mérések és nyers/számolt határok. |

A jellemzőaudit státuszai: `EXCLUDED_NONMEASUREMENT`, `ZERO_WIDTH`, `INCOMPLETE_OR_NONNUMERIC`, `INSUFFICIENT_OR_CONSTANT`, `NO_NUMERIC_SPEC`, `NUMERIC_CANDIDATE`. Az utolsó csak kiértékelési jelölt, nem jóváhagyás.

Ha az egyik mappánál hiba történik, a program megpróbálja feldolgozni a többit, de a végén hibakódot ad. A munkafüzetet először ideiglenes fájlba menti, és csak sikeres mentés után cseréli le a célfájlt. Sikertelen futás után ezért maradhat régi Excel az újabb CSV- és TXT-fájlok mellett. Ellenőrizd a dátumokat, a kihagyott mintákat, a forrásfájlok listáját és a kiszámolt eredményeket.

## 7. Közös tűrésbeállítás

A Cpk-program ebben a sorrendben keresi a tűrésbeállításokat: `--tolerance-config` → aktuális DCL-mappa → bejárási gyökér → program/EXE mappa → beépített szabályok.

A két riportkészítő program ugyanazt a [tolerance_policy.py](tolerance_policy.py) modult és [tolerance_config.json](tolerance_config.json) beállítási fájlt használja. A program egyetlen JSON-fájlt választ, nem fésüli össze a különböző mappákban lévő beállításokat. A konzolon látszik, melyik fájlt használja. Ha a megadott fájl nem található vagy hibás, a program leáll.

Az alapértelmezett beállítás:

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

| Kulcs | Működés |
| --- | --- |
| `default_numeric_mode` | `relative`/`percent`: százalékos eltérés; `absolute`: közvetlen határ; `require_explicit`: hiba, ha nincs megadva a numerikus értékhez tartozó mód. |
| `absolute_patterns`, `relative_patterns` | Teljes tesztnévre illesztett regex, kis- és nagybetűtől függetlenül. Kettős illeszkedés hiba, ha nincs magasabb prioritású szabály. |
| `name_overrides` | Tesztnév alapján abszolút/százalékos felülírás (az ismétlődő nevek mindegyikére). |
| `index_overrides` | Eredeti, 1-től számozott jellemzőpozíció alapján felülírás, pl. `"12": "absolute"`. |

A program először a jellemző sorszámához tartozó beállítást nézi, aztán a nevét, majd a névmintákat. Ha egyik sincs, `nom_nom` esetén abszolút határt használ, numerikus névleges érték esetén pedig az alapértelmezett módot. A `%` jel százalékos tűrést jelent; ha ez ellentmond az abszolút beállításnak, hibát jelez. Ha egyik határ sincs megadva, nem készül számított tűrés. Ha nincs kiválasztott mód és a névleges érték nem szám, szintén nem számol határt.

Százalékos mód: `LSL = n − abs(n) × alsó/100`, `USL = n + abs(n) × felső/100`, ahol `n` a névleges érték. Abszolút mód: a nyers numerikus határ változatlan.

| Nyers névleges / alsó / felső | Mód | LSL / USL |
| --- | --- | --- |
| `100 / 5 / 10` | Százalékos | 95 / 110 |
| `100 / 95 / 110` | Abszolút | 95 / 110 |
| `nom_nom / 7.225e-07 / 9.775e-07` | Abszolút | 7.225e-07 / 9.775e-07 |
| `100 / -1 / 10` | Százalékos | üres / 110 |
| `0 / 10 / 10` | Százalékos | 0 / 0, felülvizsgálat (kivéve felismert folyamatlépés). |

> [!IMPORTANT]
> A `-1` százalékos módban hiányzó határt jelöl, abszolút módban viszont tényleges határérték is lehet. Az optikai ellenőrzőprogram külön kezeli a felismert optikai hiányjelzőket. Az üres érték, `-`, `nan`, `n/a`, `none`, `null` mindkét módban hiányzó adat. Ha az alsó határ nagyobb a felsőnél, hibás vagy nem véges szám szerepel a fájlban, illetve tiltott negatív százalékot talál a program, leáll. Az `--accept-inferred` nem javítja ezeket. X/Y bontás után ellenőrizd a jellemzők sorszáma alapján megadott beállításokat, mert a bontással a sorszámok eltolódhatnak. A JSON módosításához nem kell új EXE-t készíteni.

## 8. Cpk mérési audit és szintetikus tesztmásolat

A [cpk_measurement_audit.py](cpk_measurement_audit.py) a riportot közvetlenül vizsgálja, nem DCL-generátor. `openpyxl` és `lxml` szükséges. A megfelelő forráslapot `CpkSource` alapján, angol/magyar oszlopfejléccel azonosítja. A tényleges mintatartományt az adott sor `STDEV` képletéből olvassa. Kizárt, nem teljesen numerikus, képletet tartalmazó vagy letiltott képességmutatójú sorok nem szimulálhatók.

```powershell
python .\cpk_measurement_audit.py "C:\CPK\FCT_A\Cpk_FCT_A.xlsx" --seed 42
python .\cpk_measurement_audit.py "C:\CPK" --list-only
```

| Kapcsoló | Funkció |
| --- | --- |
| `input` (kapcsoló nélküli argumentum) | Riport vagy könyvtár; alapból az aktuális munkakönyvtár. |
| `--list-only` | Fájlnév szerinti találatok listája megnyitás/írás nélkül. |
| `--output-dir PATH` | Külön célmappa; több riport feldolgozásakor az almappák megmaradnak. |
| `--seed N` | A teszt reprodukálhatóságához; egyébként friss véletlenszám-generálás kezdőértéke. |
| `--threshold N` | Az ellenőrzési küszöb megadása; nem módosítja a sablont. |
| `--default-target N` | Interaktív szimulációs cél alapértéke; egyébként küszöb + 0,02. |
| `--sheet NAME` | Forráslap kiválasztása, ha több megfelelő lap van. |

Ha nem adsz meg másik küszöböt, az audit a cél-Cpk-s riport B8 értékét, a 6σ riportnál pedig az 1,67-et használja. A Cpk-t ugyanúgy számolja, mint a riportkészítő program. A küszöb alatti jellemzőknél külön tesztmásolatot lehet készíteni; a `skip` választásnál az adott jellemző mérései változatlanok maradnak. A teszt nem helyettesíti a tényleges mérést.

### Tesztmásolat és nyomon követhetőség

- Külön `_SYNTHETIC_TEST_ONLY.xlsx` fájl jön létre; meglévő példánynál egyedi név. Az eredeti fájlt nem írja felül. A jelölt fájlnevek és az auditlapot tartalmazó bemenetek elutasításra kerülnek.
- A program az XLSX belső fájljait csak a szükséges helyeken módosítja. Így megmaradnak a lapnevek, a lapok sorrendje, a formázás, a képletek, a grafikonok hivatkozásai és az A4-es nyomtatási beállítások. Csak a kiválasztott mérések változhatnak a tesztmásolatban, a tűrések és konstansok nem. A másolat változatlan eredeti méréseket is tartalmazhat.
- A hozzáfűzött, megnyitáskor aktív `SYNTHETIC TEST AUDIT` lap az eredeti és tesztértékeket, célokat, státuszokat, cellaszintű módosításokat, véletlenszám-generálás kezdőértékét és a forrás SHA-256 lenyomatát rögzíti. A módosított cellák megjegyzést, a nyomtatott oldalak kétnyelvű tesztfigyelmeztetést kapnak.
- Az Excel-újraszámolást a program kéri, de nem végzi el; a gyorsítótárak érvénytelenednek. Megnyitás után ellenőrizd az eredményt és a nyomtatási képet. A tesztmásolat nem használható termékfelszabadításhoz vagy éles DCL-forrásként.

## 9. Kapcsolódó dokumentáció

- [Rövidítések és jelölések – EN/HU](ABBREVIATIONS.md)

- [Sablonok – felépítés, választás és nyomtatás](templates/README.md)
- [Gage R&R – 101](README_RANDR.md)
- [Főoldal](README.md)

A programok ellenőrzése tesztadatokkal történt. Éles mérésnél ellenőrizd a DCL-eket, az Excelben megjelenő eredményeket és a nyomtatási képet is.

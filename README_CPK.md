# Cpk Builder: 101

A `cpkmain.py` feladata, hogy a DCL mérési naplókból a Cpk Excel-sablonba rendezze a méréseket és a specifikációs határokat, valamint előkészítse a képességmutatók képleteit. A riport nem helyettesíti a folyamatstabilitás, a mintavétel és a tűrések szakmai ellenőrzését.

## 1. Gyors indítás

A builder a gyökérkönyvtárban és az összes almappában keres DCL-eket. Minden olyan könyvtár önálló adathalmaz, amely közvetlenül tartalmaz legalább egy `.dcl` fájlt (a kiterjesztés kis- és nagybetűje nem számít). A különböző könyvtárak mintái nem kerülnek egy riportba.

```text
CPK/
├── cpk_gecc.exe
├── tolerance_config.json
├── FCT_A/
│   ├── sample01.dcl
│   └── sample02.dcl
└── FCT_B/
    └── sample01.dcl
```

```powershell
.\cpk_gecc.exe --root "C:\CPK" --template "C:\Templates\base_cpk.xlsx"
# Vagy a Python-forrásból:
python .\cpkmain.py --root "C:\CPK" --template "C:\Templates\base_cpk.xlsx"
```

A `--root` elhagyásakor az EXE vagy a Python-script könyvtára lesz a gyökér, nem a terminál aktuális könyvtára. A rekurzív keresés automatikus, nincs `--recursive` kapcsoló. A sablon alapértelmezésben a programban megadott hálózati `base_cpk.xlsx`; más környezetben add meg a helyi sablon útvonalát.

### Riportfejléc és fájlnév

**Minden DCL-mappánál külön** két adatot kér a program:

| Konzol kérdése | Excel-cella az aktív lapon |
| --- | --- |
| `Product designation:` | C2 – termékmegnevezés |
| `Measurement equipment ID:` | C3 – mérőeszköz azonosítója |
| Automatikus, a futtatás napja | I3 – dátum (`yyyy-mm-dd`) |

Például `FCT_A` termékmegnevezés esetén a fájl neve `Cpk_FCT_A.xlsx`, az aktív munkalap neve `FCT_A`. Az eredmény mindig az adott DCL-mappába kerül. Az eszközazonosító nem része a fájlnévnek.

A megadott szövegek nem lehetnek üresek; a tiltott vezérlőkaraktereket a program visszautasítja. A fájl- és lapnévben nem használható karaktereket aláhúzásra cseréli, a neveket a Windows és az Excel hosszkorlátaihoz igazítja (a munkalapnév legfeljebb 31 UTF-16 kódegység). Az eredeti megnevezés a fejlécben marad, szövegként. A korábbi `gen_cpk.xlsx` már nem az aktuális kimeneti név.

> [!IMPORTANT]
> A `--no-pause` csak a kilépéskori ENTER-várakozást kapcsolja ki. A termék- és eszközadatokat továbbra is be kell vinni; nincs hozzájuk külön parancssori kapcsoló.

## 2. DCL-ek előkészítése

### Ha még nincs kész a DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) Tracey XLSX-exportból készít nyers DCL-eket. Az első nyolc oszlop elvárt sorrendje:

`SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`.

Minden nem üres munkalap saját alkönyvtárat kap a kimenet alatt. A script a sorozatszám, dátum és folyamat száma alapján csoportosít úgy, hogy a külön mérési futásokat ne vonja össze. A fájlnév sorozatszámot és időbélyeget tartalmaz. A `--target` (alapesetben 50) csak ellenőrzési célérték: nem csökkenti vagy növeli a valós mintaszámot.

```powershell
python -m pip install pandas openpyxl
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --no-pause
```

A `--input` nélkül a `--root` könyvtárban (alapból a script mellett) található, nevében `src`-t tartalmazó legutóbb módosított XLSX-et választja. A `--output` alapértéke a gyökér alatti `dcl__output`. További kapcsolók: `--target N`, `--quiet`, `--help`.

Az exportáló ellenőrzéskor nem ír DCL-t. Normál futáskor a megfelelő meglévő fájlokat nyers exporttal lecserélheti; idegen DCL-eket tartalmazó kimeneti könyvtárnál leáll. Az előző exportot szükség esetén archiváld. A fájlok cseréje egyenként történik. Az export nem számol LSL/USL-t és nem bont chroma koordinátát. Újraexportálás után az előkészítést is ismételd meg.

### LED / chroma X és Y szétválasztása

A [dcl_checker_chromamain.py](dcl_checker_chromamain.py) külön script, amely ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` végződésű összetett mérési rekordokból `_X` és `_Y` rekordot készít. A Cpk builder maga nem bont koordinátákat.

```powershell
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --apply --backup --no-pause
```

- A `--root` lehet könyvtár (rekurzív bejárás) vagy egyetlen DCL.
- A `--check` nem módosítja a DCL-eket; az auditok neve `dcl_audit.csv` és `dcl_chroma_summary.csv`.
- A normál üzemmód (`--apply`, egyben az alapmód) helyben ír. A `--backup` az érintett eredetieket `.dcl.bak` néven menti, meglévő mentést nem cserél le.
- Ismeretlen számpárok megmaradnak. Valódi specifikáció elvesztésével járó bontás hiba; a fizikai tartományon kívüli koordináták figyelmeztetést kapnak, nem automatikus korrekciót.
- Sikertelen előellenőrzésnél nem kezdődik meg a DCL-ek cseréje. Későbbi íráshibánál a korábban elkészült módosítások nem kerülnek visszavonásra.

### Kézi tömeges szövegcsere (opcionális)

A [batch_mod_dcls.py](batch_mod_dcls.py) a saját könyvtárából kiindulva rekurzívan keres DCL-eket. Megadott keresés/csere párokat előnézetben mutat, majd `Y`/`yes` jóváhagyásra helyben módosít. Az első két fizikai sort kihagyja a cseréből. Nem mezőszintű DCL-szerkesztő, nincs automatikus mentés vagy teljes visszagörgetés, és az érvénytelen UTF-8 bájtokat olvasáskor eldobhatja. Csak másolaton használd, és ne módosíts mért adatot vagy specifikációt pusztán azért, hogy az import sikerüljön. A cserék egymás után futnak, ezért az előnézeti találatszám eltérhet a ténylegestől.

## 3. Kapcsolók és EXE build

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Bejárás kezdőkönyvtára. |
| `--template PATH` | Az Excel-sablon felülbírálása. |
| `--tolerance-config PATH` | Ugyanaz a konfiguráció minden feldolgozott mappához. |
| `--strict-limits` | A felülvizsgálatra jelölt határok miatt az érintett riport generálása leáll. |
| `--accept-inferred` | Régi kompatibilitási kapcsoló; nem kapcsolja vissza a nulla szélességű tűrések képességmutatóit. |
| `--quiet` | Debug-üzenetek kikapcsolása. |
| `--no-pause` | Kilépéskori várakozás kikapcsolása. |
| `-h`, `--help` | Súgó. |

A `--strict-limits` és a `--accept-inferred` kölcsönösen kizárja egymást. A Cpk builderben nincs `--check`, nincs külön mintaszám-kapcsoló. A visszatérési kód 0 siker, 1 futási hiba, 2 hibás parancssori argumentum esetén.

Windows, a repo gyökeréből (Python 3.9 vagy újabb ajánlott):

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
python .\cpkmain.py --help --no-pause
```

A `tolerance_policy.py` a builder importált modulja, a JSON külső, szerkeszthető konfiguráció. A sablont külön kell biztosítani. Az aktív lapnak elég nagynak kell lennie az elfogadott minták és jellemzők befogadásához; a program nem bővíti automatikusan a sablon kapacitását. A sablon útvonala nem egyezhet a tervezett kimenettel.

## 4. Importálás és szűrés

Az adott mappa első, kis- és nagybetűtől független fájlnévrendezés szerinti DCL-je a referencia. Minden további fájlt ehhez hasonlít. A DCL első rekordját fejlécként átugorja; a további nem üres CSV-rekordoknak hat mezőből kell állniuk: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ.

- A jellemzők száma, helye, neve, névleges értéke és a nyers határok szövege egyezzen. A formailag eltérő számábrázolás is okozhat eltérést.
- Eltérő rekordszám vagy aláírás esetén az egész mintafájlt kizárja. A fájlt nem törli és nem módosítja.
- Hibás DCL-szerkezet vagy elfogadott minták közötti egységütközés az adott mappa feldolgozását megszakítja. A program nem konvertál mértékegységeket.
- Azonos nevű, többször előforduló jellemzők külön sorok maradnak. A DCL-en belüli sorrendet ne változtasd meg.

Egyetlen elfogadott DCL esetén a builder figyelmeztet, hogy képességmutató nem számítható. 2–29 elfogadott mintánál szintén figyelmeztet a becslés bizonytalanságára, de nem tiltja a riportot. Ezek szoftveres küszöbök, nem mintavételi előírások. Egy sikeres futásban is lehetnek kizárt minták.

### Excel-kiosztás

Az adatok az 5. sorban indulnak. A–L az elemzési tartomány; M a jellemző, N az LSL, O az USL, Q-tól az elfogadott DCL-ek mérései következnek. A P oszlopot a bemeneti tartomány ürítése megkíméli. A régi mintákat és a már nem használt elemzési sorokat a program törli a sablonból, a formázásokat megtartja. A nagyon kicsi, nem nulla határértékek tudományos számformátumban jelennek meg.

| Rekord | Kezelés |
| --- | --- |
| Szokásos mérés | Számok, szövegek és hiányzó értékek külön kezelve; statisztika, ha számítható. |
| Ismert folyamatlépés, 0 névleges és számolt 0/0 határ | A név és a mintaadat megmarad, a határok és az elemzési mezők üresek. A név önmagában nem töröl valódi tűrést. |
| `VTAEPN[]`, `nom_nom`, azonos nem számos elvárt azonosító mindkét határban | Kategória; nincs számos határ és statisztikai elemzés. |
| Bontott chroma tengely, számos névleges érték nélkül, mindkét számolt határ hiányzik | Név és bemenet megmarad; az A–L elemzésből csak a név jelenik meg. |
| Bontatlan X/Y mérés | Szövegként importálódik; az ismert bontatlan optikai párokra figyelmeztet. |
| Egyéb azonos LSL/USL | A határ és a leíró statisztika megmarad, B–E (Cpk, Cp, Cpl, Cpu) üres; szigorú módban nincs új riport. |

A számos értékekhez csatolt felismert mértékegység nem lesz a szám része. A `PASS`, `FAIL` és egyéb szöveges érték nem alakul nullává; a hiányzó érték üres cella. A szöveges adatokat az Excel számos függvényei nem veszik figyelembe, így jellemzőnként a tényleges számos mintaszám eltérhet az elfogadott DCL-ek számától.

## 5. Mit számol a Cpk Excel?

A program képleteket ír, nem kész, kiszámolt Excel-eredményeket. Megnyitáskor teljes újraszámolást kér a munkafüzettől.

Legyen `x̄` a számos mérések átlaga, `s` az Excel `STDEV` függvénye szerinti mintaszórás.

| Mutató | Használt képlet / szabály |
| --- | --- |
| Cp | `(USL − LSL) / (6s)` |
| Cpl | `(x̄ − LSL) / (3s)` |
| Cpu | `(USL − x̄) / (3s)` |
| Cpk | A rendelkezésre álló Cpl/Cpu értékek minimuma, legalább 0. |

Szórás nélkül vagy nulla szórásnál nincs képességmutató. Cp-hez két határ kell, az egyoldali mutatókhoz a megfelelő egy határ is elegendő. A nulla szélességű specifikáció külön kivétel: a program az összes képességmutatót letiltja. Az összes megfigyelésből számolt szórás nem alcsoporton belüli szórás, így a mutatók ezen a ponton a Pp/Ppk megközelítéséhez hasonlítanak. A Cpk nullára korlátozása a jelenlegi kód sajátossága; negatív Cpk esetén a riport nem a szokásos negatív értéket adja.

## 6. Kimenetek és ellenőrzés

| Fájl | Tartalom |
| --- | --- |
| `Cpk_<termékmegnevezés>.xlsx` | Az adott mappa riportja, kitöltött fejléc, átnevezett aktív lap. |
| `cpk_dcl_filter_audit.csv` | `REFERENCE`, `ACCEPTED`, `REJECTED` státuszok, rekordszám, eltérések és első eltérő rekord. |
| `cpk_limit_audit.csv` | Eredeti határadatok, számolt határok, mód, felülvizsgálati jelzés. |
| `cpk_sources.csv` | Az Excel-oszlop és az elfogadott forrásfájl összerendelése Q-tól. |
| `merged.txt` | Pontosvesszős nyers mérési mátrix jellemzőnként, elfogadott mintákból. |
| `limits.txt` | Név, névleges érték, eredeti határok és számolt határok, pontosvesszős formátumban. |

A builder mappahiba után folytatja a bejárást, de az egész futás hibakódot ad, ha bármelyik mappánál hiba történt. Az XLSX ideiglenes fájlba készül, és csak sikeres mentés után kerül a célfájl helyére. A korábbi azonos nevű riport, más terméknévvel készült XLSX vagy régi `gen_cpk.xlsx` megmaradhat; a CSV/TXT kimenetek sem egyetlen tranzakcióban készülnek. Ellenőrizd a futási összesítést, a fájlok dátumát, mindkét auditot és a forrástérképet. Zárd be a cél-Excelt, ha a csere nem sikerül.

## 7. Közös tűrésbeállítás: `tolerance_config.json`

A Cpk a konfigurációt mappánként választja ki, ebben a sorrendben:

1. Explicit `--tolerance-config`.
2. Az éppen feldolgozott DCL-könyvtár JSON-ja.
3. A bejárási gyökér JSON-ja.
4. Az EXE vagy script saját mappájának JSON-ja.
5. A beépített szabályok.

A fájlok nem egyesülnek. A konzolon a `Tolerance configuration:` és a `Default numeric tolerance mode:` sorok jelzik a kiválasztást. A hibás JSON vagy hiányzó explicit útvonal hiba, nem automatikus visszaesés.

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

- [Gage R&R Builder: 101](README_RANDR.md)
- [Közös tűréslogika](tolerance_policy.py) és [alapkonfiguráció](tolerance_config.json).

Az éles használat előtt próbáld ki az aktuális Windows EXE-t a tényleges Excel-sablonnal és ismert eredményű mérési adatokkal.

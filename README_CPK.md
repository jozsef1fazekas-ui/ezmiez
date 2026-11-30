# Cpk Builder: 101

Röviden a lényeg: a DCL-ekből Excelbe rakjuk a méréseket, a határokat és a képességmutatókat. Az a kérdés, hogy a folyamat mennyire fér el a tűrések között, nem az, hogy tudunk-e szép számot csinálni az Excelben.

A **Frissítve** és **Pontosítva** jelölés a korábbi leíráshoz képest átírt működést mutatja.

## 1. Gyors indítás

> [!NOTE]
> **Frissítve: a Cpk builder a gyökérmappát és az almappáit is bejárja.** Nem kell minden termékmappában külön elindítani, és nem kell hozzá `--recursive` kapcsoló. Minden olyan mappa külön riportot kap, amelyben közvetlenül vannak `.dcl` fájlok. Külön mappák mérései nem keverednek.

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
```

Ha nincs `--root`, az EXE vagy a script saját mappája a kiindulópont, nem a PowerShell éppen aktuális mappája. Ha simán az EXE mellé rakod a DCL-eket, oda is készül az eredmény. A régi fejléc- és adatkinyerő EXE-k helyett a jelenlegi builder intézi az importot, a határokat és az Excelt.

### Ha még nincs kész a DCL

**Frissítve:** Tracey Excel-exportból először a `dcl_from_traceymain.py` készíti a nyers DCL-eket. Az első nyolc oszlop sorrendje: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. A munkalapok külön almappába kerülnek. Az alap 50 fájl/munkalap csak ellenőrzési célérték, nem vág le és nem gyárt hozzá mintát. Az exportáló nem számol tűrést és nem bontja az X/Y párokat.

```powershell
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\CPK\trace_src.xlsx" --output "C:\CPK\dcl__output" --no-pause
```

Ha nem adsz meg `--input`-ot, a megadott gyökérben (alapesetben a script mellett) a legfrissebb `src`-t tartalmazó `.xlsx`-et keresi. Újraexportálás felülírhatja a megfelelő kimeneteket nyers DCL-lel. Ha a kimenetben nem odaillő DCL van, előbb tedd félre a régi mappát.

**Frissítve:** ha egy LED-es mérésben az X és Y együtt van, a `dcl_checker_chromamain.py` bontja a `CIEX`, `CHROMACITY` vagy `CHROMATICITY` végű ismert rekordokat `_X` és `_Y` sorokra. Maga a Cpk builder nem bontja szét a párt. Először ellenőrizd a bontást, aztán módosítsd a munkapéldányt:

```powershell
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\CPK\dcl__output" --apply --backup --no-pause
```

A bontó `--check` módban DCL-t nem ír, csak `dcl_audit.csv` és `dcl_chroma_summary.csv` auditot. Az alapmód helyben ír, mentés alapból nincs. A `--backup` `.dcl.bak` mentést készít a módosított fájlokról, meglévő mentést nem ír felül. Ha valódi specifikációt kellene eldobnia, hibát jelez. Ismeretlen számpárt nem bont. Az előellenőrzés hibája esetén egy DCL-t sem ír át; egy későbbi íráshibánál a már átírt fájlokat nem görgeti vissza.

## 2. Kapcsolók és build

| Kapcsoló | Mit csinál? |
| --- | --- |
| `--root PATH` | **Frissítve:** a bejárás kezdőmappája; a kimenetek az érintett DCL-mappákba kerülnek. |
| `--template PATH` | Másik sablon használata az alapértelmezett hálózati `base_cpk.xlsx` helyett. |
| `--tolerance-config PATH` | Egy JSON használata minden feldolgozott mappához. |
| `--strict-limits` | A felülvizsgálandó határoknál megállítja az adott mappa Excel-generálását. |
| `--accept-inferred` | Régi kompatibilitási kapcsoló. A nulla szélességű tűréshez ettől még nem lesz képességmutató. |
| `--quiet` / `--no-pause` | Debug sorok elrejtése / nincs ENTER-várakozás kilépéskor. |
| `--help` / `-h` | Súgó. |

A `--strict-limits` és a `--accept-inferred` nem mehet együtt. Nincs `--check` és nincs állítható minimális mintaszám. Automatizálásnál nézd a kilépési kódot: `0` siker, `1` futási hiba, `2` jellemzően hibás kapcsoló.

A repo gyökeréből, Windowson:

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
python .\cpkmain.py --help --no-pause
```

A Tracey-exportolóhoz `pandas` és `openpyxl` kell; a chroma bontó csak a standard könyvtárat használja. A Cpk sablon aktív munkalapja legyen elég nagy a tesztsorokhoz és az elfogadott mérési oszlopokhoz. A `gen_cpk.xlsx` kimenet ne legyen a sablon.

## 3. Melyik DCL kerül be?

**Pontosítva:** mappánként a fájlnév szerint első DCL a referencia (kis- és nagybetűt figyelmen kívül hagyó rendezéssel). A többinél a rekordszámnak, a jellemzők nevének és sorrendjének, a névleges értékeknek és a nyers határoknak egyezniük kell. Még a nyers határ eltérő írásmódja is számít. Eltérésnél az egész fájl kimarad, nem csak az adott sor. Hibás DCL-formátum vagy ütköző mértékegység viszont megállítja a mappa feldolgozását. A builder nem törli és nem módosítja a DCL-eket.

A fájlok rendezése nem ugyanaz, mint a mérések sorrendje egy DCL-en belül: **a rekordokat ne rendezd át**. Ugyanaz a LED-mérésnév két külön munkapontnál is előfordulhat. A pozíció különbözteti meg a kettőt.

| Mit talált? | Mit hagy a munkafüzetben? |
| --- | --- |
| Normál számos mérés | Mért értékek, számítható határok és statisztika. |
| Ismert folyamatlépés, nulla névleges és `0 / 0` helykitöltő | Név és bemeneti érték megmarad, elemzés és számos határ üres. A valódi, nem nulla szélességű határt a név miatt nem dobja el. |
| `VTAEPN[]`, `nom_nom`, azonos, nem számos elvárt azonosító | Név és bemeneti érték megmarad, számos elemzés nincs. |
| Bontott chroma tengely, számos névleges érték és határ nélkül | Számos érték a bemenetben; az elemzésben csak a neve látszik. |
| Bontatlan X/Y pár | Szövegként marad; bontsd előre, ha külön tengelyenként kell. |
| Egyéb azonos LSL és USL | Alapból megmaradnak a határok és a leíró statisztikák, de Cp/Cpk/Cpl/Cpu nincs. Szigorú módban az adott riport nem készül el. |

## 4. A matek röviden

Az LSL az alsó, az USL a felső tűréshatár. Egy 5,2 Ω-os, ±1%-os ellenállás példáján ez 5,148 Ω és 5,252 Ω. A tesztprogram határait ettől még mindig ellenőrizd: ha rossz a kiindulás, a szép Excel csak egy Hundertwasser-ház.

**Pontosítva:** a munkafüzet `STDEV` képlete a teljes mintából számol tapasztalati szórást, nem alcsoporton belüli szórást. Emiatt az eredmény ilyen szempontból közelebb áll a Pp/Ppk megközelítéshez. Cp = `(USL − LSL) / (6s)`; Cpl és Cpu az átlagtól a megfelelő határig mért távolságot osztja `3s`-sel. A munkafüzet Cpk-ja a rendelkezésre álló oldalak kisebb értéke, a negatív eredményt nullára vágja. Pozitív szórás nélkül nincs mutató. A szöveges érték nem lesz nulla.

Egy elfogadott DCL-ből nem lehet mintaszórást számolni. Kettőtől 29-ig figyelmeztet, nem tilt. **Ez a szoftver figyelmeztetése, nem mintavételi előírás.** Éles vizsgálathoz valós mérést és a vizsgálathoz előírt mintaszámot használd. A kimenet egy kalkuláció, nem igazolás arra, hogy a folyamat stabil.

## 5. Mit nézz meg a végén?

| Fájl | Mire nézz rá? |
| --- | --- |
| `gen_cpk.xlsx` | Elemzés A–L, név és határok M–O, minták Q-tól; az első adatsor az 5. |
| `cpk_dcl_filter_audit.csv` | Melyik volt a referencia, mit fogadott el, és mi az első eltérés a kizárt fájlnál. |
| `cpk_limit_audit.csv` | Nyers és számolt határok, mód és felülvizsgálati ok. |
| `cpk_sources.csv` | Melyik elfogadott DCL melyik Excel-oszlopba került. |
| `merged.txt` | Az elfogadott minták nyers mérési értékei, jellemzőnként. |
| `limits.txt` | A referencia nyers adatai és a számolt határok. |

**Frissítve:** egy mappahiba után a builder megpróbálja a többi mappát is feldolgozni, de a futás összességében hibakóddal zárul. Egy régi `gen_cpk.xlsx` ott maradhat; a CSV/TXT fájlok ideje nem feltétlenül egyezik az Excelével. Nézd meg a konzol összesítését, a dátumokat és a két auditot. Ha nem tudja lecserélni az Excelt, zárd be a fájlt és ellenőrizd az írási jogot. Ha a sablont nem találja, add meg `--template`-tel.

**Frissítve: JSON-keresési sorrend mappánként:** `--tolerance-config` → az adott DCL-mappa → a bejárás gyökere (`--root`) → EXE/script mappája → beépített alap. A JSON-okat nem fésüli össze. A konzol `Tolerance configuration:` sora mutatja, honnan olvasott; hibás vagy kifejezetten megadott, de hiányzó JSON-nál ne számíts csendes visszaesésre.

## Közös tűrésbeállítás: `tolerance_config.json`

> [!IMPORTANT]
> **Pontosítva: a `-1` nem mindenhol ugyanaz.** Százalékos módban bármelyik oldalon azt jelenti, hogy nincs határ. Abszolút módban viszont tényleges határérték. Ne cseréld ki csak azért, hogy ne legyen üres a cella.

A tesztlogban a `30` lehet 30% vagy maga a határ. A látott értékekből ezt nem lehet kitalálni. A tesztprogram/specifikáció alapján döntsd el, aztán nézd meg az auditban, mit vett belőle a generátor. A `tolerance_policy.py` bekerül az EXE-be, a JSON maradjon mellette külön: a JSON szerkesztéséhez nem kell új EXE.

### Alap JSON

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

| Kulcs | Mire való? |
| --- | --- |
| `default_numeric_mode` | Alapmód számos névleges értékhez: `relative` (másik neve `percent`), `absolute` vagy `require_explicit`. Az utolsó módban a besorolatlan eset hibát ad. |
| `absolute_patterns` / `relative_patterns` | Reguláris kifejezések, a teljes névre illesztve, kis- és nagybetűtől függetlenül. Ha mindkét lista illeszkedik, felülírás hiányában hiba. |
| `name_overrides` | Pontos jellemzőnévhez rendelt mód. Kis- és nagybetű nem számít. Azonos név esetén minden előfordulásra érvényes. |
| `index_overrides` | A DCL-rekord sorszámához rendelt mód. Az első mérési rekord `"1"`; a fejléc nem számít bele. |

A sorrend: **sorszám → név → minta → `nom_nom` esetén abszolút → számos névleges értéknél alapmód**. Az explicit `%` jel százalékos módot választ; ha a fenti szabály addigra már abszolút módot választott, a kettő együtt hiba. Ha X/Y bontás, tesztprogramcsere vagy sorrendváltozás volt, nézd át újra a sorszám szerinti felülírásokat. JSON-ban dupla idézőjelek kellenek; komment és záró vessző nem mehet bele.

| Névleges / nyers alsó / nyers felső | Mód | Kapott LSL / USL |
| --- | --- | --- |
| `100 / 5 / 10` | Százalékos | `95 / 110` |
| `100 / 95 / 110` | Abszolút | `95 / 110` |
| `nom_nom / 7.225e-07 / 9.775e-07` | Abszolút az alapkonvenció szerint | `7.225e-07 / 9.775e-07` |
| `100 / -1 / 10` | Százalékos | üres / `110` |
| `0 / 10 / 10` | Százalékos | `0 / 0`; nézd meg a besorolást |

Százaléknál: `LSL = nominal - abs(nominal) × alsó / 100`, `USL = nominal + abs(nominal) × felső / 100`. Az üres, `-`, `nan`, `n/a`, `none`, `null` értékek hiányt jelentenek. Fordított vagy hibás határt a program nem javít helyetted. A JSON a határérték értelmezését állítja, nem a mintaválasztást, a munkafüzetet vagy a képleteket.

## 7. Kapcsolódó leírás

- [Gage R&R Builder: 101](README_RANDR.md)
- Alap: `101 cpk.pdf`, `FIGYELEM.pdf`, `Ez is fontos.pdf`. A futtatási rész a repo scriptek működését követi. Az EXE és az Excel újraszámolása ettől még külön ellenőrzés.

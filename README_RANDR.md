# Gage R&R Builder: 101

Röviden a lényeg: a mérőrendszered tényleg meg tudja különböztetni a darabokat, vagy ugyanazt a darabot megmérve is összevissza beszél? A builder a méréseket teszi be a meglévő Excel-sablonba. Ettől még a vizsgálatot neked kell rendesen összerakni.

A **Frissítve** és **Pontosítva** jelölés a korábbi leíráshoz képest átírt működést mutatja.

## 1. Gyors indítás

**Pontosítva:** a PDF-ben szereplő 10 darab × 3 operátor × 3 ismétlés egy mérési terv példája, nem ennek az importnak a kiosztása. A jelenlegi builder **10 számozott mappát és mappánként 10 DCL-t** vár. Ellenőrizd, hogy a mappák és a fájlsorrend megfelelnek a tényleges darab/operátor/ismétlés kiosztásnak. Az importáló ezt nem találja ki helyetted.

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
.\randr_builder.exe --root "C:\RR\RR_study" --check
.\randr_builder.exe --root "C:\RR\RR_study" --template "C:\Templates\base_rr.xlsx"
```

Alapesetben az EXE/script saját könyvtára a gyökér. `1` vagy `01` lehet, de ugyanarra a számra ne legyen mindkettő. Az R&R csak a számozott mappákban közvetlenül lévő DCL-eket olvassa; nincs olyan rekurzív keresés, mint a Cpk-nál.

### Ha ömlesztve kapod a DCL-eket

> [!NOTE]
> **Frissítve: a `dcl_grouper.py` már tudja a két sorrendet.** A rendező Windowson fut, az EXE/script mellé tedd a DCL-eket. A fájlokat a létrehozási idejük szerint sorolja, nem fájlnév szerint. Azonos létrehozási időnél megáll; ilyenkor egyeztesd az eredeti mérési sorrendet, ne tippelj.

| Mód | Ilyen sorrendben jöttek a mérések |
| --- | --- |
| `1` Termékenként | T1 elsőtől a tizedik mérésig, utána T2 elsőtől a tizedikig, és így tovább. |
| `2` Mérési körönként | Az első körben T1, T2, … Tn; utána a második körben újra T1, T2, … Tn. |

A rendező 1–10 terméket kezel, termékenként pontosan 10 fájllal. A kiválasztott mód szerint **mozgat**, nem másol; ezért munkapéldányon futtasd. Csak üres vagy még nem létező célmappába ír. Írási hiba vagy megszakítás esetén megpróbálja visszatenni a már átmozgatott fájlokat. A teljes R&R importhoz a rendező után is kell mind a 10×10 mérés.

**Pontosítva:** a rendező létrehozási idő alapján osztja szét a fájlokat, az R&R builder viszont a mappákon belül **fájlnév szerint** tölti az ismétlési helyeket. Nézd meg az `rr_sources.csv`-t, hogy tényleg az került-e az adott helyre, amire számítottál. A DCL-en belül a tesztrekordokat ne rendezd át: azonos név mögött lehet másik mérés vagy munkapont.

### Ha a LED-es DCL-ben egy sorban van X és Y

**Frissítve:** ezt a `dcl_checker_chromamain.py` bontja, nem az R&R builder. A bontó a megadott mappán belül rekurzívan keres; az ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` végű párból külön `_X` és `_Y` rekordot csinál, ha ezzel nem dob el valódi specifikációt. Kezdd ellenőrzéssel:

```powershell
python .\dcl_checker_chromamain.py --root "C:\RR\RR_study" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\RR\RR_study" --apply --backup --no-pause
```

Nézd meg a `dcl_audit.csv` és a `dcl_chroma_summary.csv` fájlt. Alapból a bontó helyben ír, mentés nélkül. Ismeretlen párokat nem bont; fizikai tartományon kívüli koordinátára figyelmeztet, de nem igazítja meg az értéket. Ellenőrzési hiba esetén egy DCL-t sem módosít. Az XLSX → DCL előkészítéshez lásd a [Cpk leírást](README_CPK.md#ha-még-nincs-kész-a-dcl); a munkalaponkénti export még nem R&R mérési terv.

## 2. Kapcsolók és build

| Kapcsoló | Mit csinál? |
| --- | --- |
| `--root PATH` | A számozott mappák szülőmappája; a fő kimenetek is ide kerülnek. |
| `--template PATH` | Másik sablon az alapértelmezett hálózati `base_rr.xlsx` helyett. |
| `--tolerance-config PATH` | Explicit közös tűrés-JSON. |
| `--check` | Ellenőrzi a bemenetet, és sikeres beolvasás után auditokat ír. Nincs XLSX, nincs köztes TXT és nincs sablonellenőrzés. |
| `--allow-incomplete` | Hiányos import előnézete; a mappán belüli üres helyek a végén maradnak. Tíznél több fájlt nem enged. |
| `--accept-inferred` | Csak átnézett, szándékosan azonos alsó és felső határ megtartásához. Nem teszi értelmezhetővé a tűrésalapú mutatókat. |
| `--quiet` / `--no-pause` | Debug sorok elrejtése / nincs ENTER-várakozás kilépéskor. |
| `--help` / `-h` | Súgó. |

Nincs `--strict-limits`: a felülvizsgálandó határokat alapból nem engedi át. A `--allow-incomplete` nem kapcsolja ki a sorrend-, egyezés-, egység- vagy tűrésellenőrzést. A hiányzó középső ismétlést nem tudja felismerni és a megfelelő helyre beszúrni. Automatizálásnál: `0` siker, `1` futási hiba, `2` jellemzően hibás kapcsoló.

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
python .\rrmain.py --check --no-pause
```

> [!IMPORTANT]
> **Frissítve: a generáláshoz a `FICHIER DE MESU` és a `RECAPITULAT` lap is kell.** A `--check` nem nyitja meg a sablont. Tiszta sablont használj: ne legyen előre benne `RR NONMEASUREMENT` lap, és ne legyen azonos valamelyik kimeneti fájllal.

## 3. Import és Excel-kiosztás

A referencia a számozott mappák sorrendjében az első elérhető DCL, mappán belül fájlnév szerint. A rekordszámnak, a névnek, a sorrendnek, a névleges értéknek és a nyers határoknak egyezniük kell. Eltérés vagy egységütközés esetén az R&R megáll: a Cpk-val ellentétben nem dob ki mintát azért, hogy továbbfusson.

A `FICHIER DE MESU` lapon az 1. sor a jellemző neve, a 2–3. sor az LSL/USL, a 4. sor a sablonban lévő mértékegység, az 5–104. sor a 100 mérési hely. A bemenet az F oszloptól indul, legfeljebb 50 jellemző kerül egy munkafüzetbe (F–BC). **Frissítve:** a `RECAPITULAT` M8-tól kapja az adott blokk eredeti jellemzősorszámait; az utolsó blokk fölös helyeit a program üríti. A számítást továbbra is a sablon képletei adják.

| Milyen rekord? | Mi történik vele? |
| --- | --- |
| Számos mérés | Megy a mérési lapra a kiszámítható határokkal. |
| Ismert folyamatlépés nulla névlegessel és `0 / 0` helykitöltővel; vagy `VTAEPN[]` egyező szöveges határral és `nom_nom`-mal | A jellemző helye megmarad, de a számos elemzés bemenete üres. Az értékek külön `RR NONMEASUREMENT` lapon és nyersen a `merged.txt`-ben is elérhetők. |
| Külön X/Y tengelyek tűrés nélkül | A számos érték megmarad; a határok üresen maradnak. Tűrésalapú R&R-hez ez nem elég. |
| Más, nulla szélességű tűrés | Alapból hiba. Az `--accept-inferred` megtartja az ellenőrzött határt, nem javítja meg. |
| Szöveges vagy hiányzó mérés | A szöveg szöveg marad, a hiány üres; az audit jelzi. |

## 4. Mit mond az R&R?

- **EV (ismételhetőség):** ha ugyanaz az ember ugyanazt a darabot ugyanazzal a mérőrendszerrel méri, mennyit ugrál az érték?
- **AV (reprodukálhatóság):** ha másik ember méri ugyanazt a darabot, ugyanaz jön-e ki?
- **PV (darabok közötti eltérés):** a darabok valódi különbsége. Az almát és az F150-et könnyű megkülönböztetni, a kérdés az, hogy az egymáshoz közeli darabokat is tudod-e.
- **GRR / TV:** a PDF szórásalapú példájában `GRR = √(EV² + AV²)`, `TV = √(PV² + GRR²)`, `%GRR = 100 × GRR / TV`. Ne keverd a teljes szóráshoz és a tűrésmezőhöz viszonyított százalékot.
- **NDC:** nagyjából hány különböző szintet tud a mérőrendszer elkülöníteni. A PDF példája `1,41 × PV / GRR` arányt mutat; elfogadáshoz a konkrét vizsgálat előírását és a használt sablon eredményét nézd.

A PDF gyors támpontja szerint 10% alatt jó, 10–30% között meg kell nézni, mire használod, 30% fölött gond van. Ez nem írja felül a konkrét vizsgálat elfogadási feltételeit. A tényleges mérési adatok és a jó kiosztás fontosabbak, mint hogy minden cella tele legyen.

## 5. Kimenetek: mit ellenőrizz, mielőtt továbbküldöd?

| Fájl | Mire való? |
| --- | --- |
| `rr_sources.csv` | Excel-sor, mappa, ismétlési hely és forrásfájl; az üres hely is látszik. |
| `rr_limit_audit.csv` | Nyers határ, számolt LSL/USL, értelmezési mód és felülvizsgálati ok. |
| `rr_characteristic_audit.csv` | Számos, hiányzó és szöveges értékek, üres fájlhelyek, besorolás, munkafüzet és Excel-oszlop. |
| `generated__rr_1_50.xlsx`, `generated__rr_51_100.xlsx`, … | Excel a jellemzők blokkjaihoz; az utolsó fájlnév a tényleges utolsó jellemzőnél végződik. |
| `merged.txt` / `limits.txt` | Nyers mérések fix helyekkel / nyers és számolt határadatok transzponálva. |
| `output_multi_col.txt` | A nyers mérési mátrix a meglévő számozott mappákban. |

| `import_status` | Mit jelent? |
| --- | --- |
| `NUMERIC_CANDIDATE` | Teljes számos bemenet, kétoldali tűrés. Még nem bizonyíték jó R&R-re. |
| `EXCLUDED_NONMEASUREMENT` | Folyamatlépés vagy kategória, nem számos R&R-bemenet. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Teljes számos bemenet, de nincs teljes kétoldali tűrés. |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányzó fájlhely, érték vagy nem számos mérés. |
| `REVIEW_LIMITS` | Ellenőrzendő határ; az előrébb vizsgált kizárás vagy hiány más státuszt adhat. |

**Pontosítva:** a `--check` a három auditot csak a sikeres adatgyűjtés után írja ki; határ-felülvizsgálati hibát még utána is jelezhet. A munkafüzetek előbb ideiglenes mappába készülnek, aztán fájlonként kerülnek a helyükre; a teljes készlet cseréje nem egyetlen művelet. Rövidebb vagy hibás futásnál régi `generated__rr_*.xlsx` maradhat. Nézd a kilépési kódot, az időbélyegeket és a forrástérképet. A builder nem írja át a DCL-eket.

**JSON-keresési sorrend:** `--tolerance-config` → az R&R gyökér (`--root`) → EXE/script mappája → beépített alap. A számozott almappák itt nem kapnak külön JSON-t. Ellenőrizd a konzol `Tolerance configuration:` sorát. A tűrést a generált Excelben is mindig nézd át; R&R-nél nem mindig olyan feltűnő a rossz határ, mint Cpk-nál.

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

- [Cpk Builder: 101](README_CPK.md)
- Alap: `101 randr.pdf`, `FIGYELEM.pdf`, `Ez is fontos.pdf`. Az import működése nem helyettesíti a valódi vizsgálat, az éles Excel-sablon képletei és a Windows EXE ellenőrzését. Ha idáig eljutottál, pacsi.

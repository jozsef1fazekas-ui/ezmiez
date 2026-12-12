# Gage R&R – 101

Ha minden darabot ellenőrzünk, attól még nem biztos, hogy jól mérünk. Az R&R-vizsgálatnál azt nézzük, mekkora eltérés származik magából a mérésből, és mekkora a darabok közötti valódi különbség. Ha ugyanazt a darabot háromszor megmérjük, a három eredménynek közel kell lennie egymáshoz. Az `rrmain.py` a mérési adatokat írja be az Excelbe; a darabok, az operátorok és az ismétlések helyes sorrendjét nekünk kell biztosítani.

A sablonokban kétféle R&R-számítás található: a régi 5,15σ és a 6σ módszer. Emellett az EMP-vizsgálat is segít megérteni, hogyan viselkedik a mérőrendszer. A [rövidítések jegyzéke](ABBREVIATIONS.md) tartalmazza az angol és magyar elnevezéseket.

## 1. Gyors indítás

A program **10 mappa × 10 DCL = 100 mérési helyet** tölt fel. Az R&R-számítás azonban 10 darab × 3 operátor × 3 ismétlés, vagyis 90 mérés alapján készül. A tizedik mappa további 10 mérése nem része az R&R-nek, de szerepel a nyers mérési grafikonon és egyes összesített szórás- és cél-Cpk-számításokban.

| Mappa | Operátor / ismétlés | Excel-sor |
| --- | --- | --- |
| 1 | A / 1 | 5–14 |
| 2 | A / 2 | 15–24 |
| 3 | A / 3 | 25–34 |
| 4 | B / 1 | 35–44 |
| 5 | B / 2 | 45–54 |
| 6 | B / 3 | 55–64 |
| 7 | C / 1 | 65–74 |
| 8 | C / 2 | 75–84 |
| 9 | C / 3 | 85–94 |
| 10 | Extra (nem R&R ismétlés) | 95–104 |

Minden mappában ugyanaz a tíz fizikai darab legyen, ugyanabban a fájlnév szerinti sorrendben. Az 1., 2. és 3. mappa `01.dcl` fájlja például az A operátor ugyanazon darabjáról készült három mérése. Ha nincs tizedik mérési kör, ne pótold másolással vagy kitalált adatokkal. A program a teljes importhoz 100 fájlt vár; a hiányos mód csak az adatok elhelyezésének ellenőrzésére való.

```text
rr_rounds/
├── 1/ (01.dcl … 10.dcl)
├── 2/ (01.dcl … 10.dcl)
│   ...
├── 10/ (01.dcl … 10.dcl)
└── rr_grouping_manifest.csv (ha a rendező készítette)
```

```powershell
python .\rrmain.py --root "C:\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\RR\rr_rounds" --template "C:\Templates\base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx"
```

A gyökér alapból a program/EXE saját könyvtára. Az import nem rekurzív; kizárólag az 1–10 vagy 01–10 nevű közvetlen alkönyvtárak DCL-jeit olvassa. Ugyanarra a számra ne legyen egyszerre `1` és `01`.

### Excel-sablon kiválasztása

| Sablon neve a jelenlegi kiadásban | Nyelv | Grafikonok |
| --- | --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Statisztikai határok + EMP |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Statisztikai határok + EMP |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Cél-Cpk sávok + statisztikai/EMP diagnosztika |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Cél-Cpk sávok + statisztikai/EMP diagnosztika |

Mind a négy sablonban megtalálható a régi és a 6σ R&R-számítás. Alapból az `rrmain.py` az angol 6σ EMP sablont (`base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`) keresi, először a program mellett, majd a NAS-on a `cpk&randr\to_be_used` mappában. Régebbi sablonra nem vált át automatikusan. Ha másik Excelt szeretnél használni, add meg a `--template` kapcsolóval. A relatív útvonal a terminál aktuális mappájához képest értendő.

### Riportfejléc és fájlnév

A normál futás egyetlen fejlécet kér a teljes vizsgálathoz, melyet minden `RECAPITULAT` lapra beír:

| Konzol | Excel-cella |
| --- | --- |
| `Product name:` | K1 – terméknév |
| `Product ID:` | K2 – termékazonosító |
| `Measurement tool name:` | K3 – mérőeszköz neve |
| Futtatás napja | K4 – dátum (`yyyy-mm-dd`) |

A kimenet a gyökérben készül, blokkonként legfeljebb 50 jellemzővel. Példa 124 jellemzőre: `RR_FCT_A_1_50.xlsx`, `RR_FCT_A_51_100.xlsx`, `RR_FCT_A_101_124.xlsx`. A fájlnév tiltott karaktereit helyettesíti és hosszát korlátozza; a termékazonosító és mérőeszköz neve nem kerül bele a fájlnévbe. `--check` módban nincs fejlécbekérés, a CSV névmintát tartalmaz. Normál módban a `--no-pause` csak a kilépési várakozást kapcsolja ki.

## 2. DCL-ek előkészítése

### Ha ömlesztve kapod a DCL-eket

A GitHub-tárolóban a rendező neve [`dcl_groupper_for:randr.py`](dcl_groupper_for%3Arandr.py). A Windows nem támogatja a kettőspontot fájlnévben, ezért helyben használd a `dcl_groupper_for_randr.py` nevet. A letöltés például:

```powershell
Invoke-WebRequest -Uri "https://raw.githubusercontent.com/jozsef1fazekas-ui/ezmiez/main/dcl_groupper_for%3Arandr.py" -OutFile .\dcl_groupper_for_randr.py
```

A `dcl_groupper_for:randr.py` alapból mérési körönként készít másolatokat. Ehhez 100 DCL szükséges: 10 azonosítható darab, darabonként 10 külön mérési időponttal. A program felismeri a támogatott sorszámos, PASS/FAIL jelölésű és Tracey-fájlneveket (`azonosító__YYYY-MM-DD_HH-MM-SS.törtmásodperc.dcl`). Ha felismeri a DCL-fejléc azonosítóját is, összeveti a fájlnévvel. Darabonként időrendbe teszi a méréseket, majd minden darab első mérését az 1., a másodikat a 2. mappába teszi, és így tovább. A darabok azonosító szerint rendezve `01.dcl`–`10.dcl` nevet kapnak. Az eredeti fájlokat nem mozgatja el.

```powershell
python .\dcl_groupper_for_randr.py --root "C:\RR\raw" --check --no-pause
python .\dcl_groupper_for_randr.py --root "C:\RR\raw" --no-pause
# Ha az automatikus időforrás nem elérhető, igazolt sorrend esetén:
python .\dcl_groupper_for_randr.py --root "C:\RR\raw" --time-source mtime --check --no-pause
```

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Közvetlenül itt lévő DCL-ek (alapból program/EXE mappa). |
| `--output PATH` | Új, még nem létező cél; alapból `<root>/rr_rounds`. |
| `--rr-layout` | Az alapértelmezett körönkénti mód megadása. |
| `--time-source auto` | Minden fájl Tracey-időbélyeggel: fájlnév; különben érvényes DCL-fejléc idő minden fájlhoz. Ha egyik sem elérhető, hiba. |
| `--time-source filename` | Tracey fájlnév teljes időbélyege. |
| `--time-source header` | DCL első sorának 6–7. mezője (`YYYYMMDD`, `HHMMSS`). |
| `--time-source mtime` / `creation` | Módosítási / létrehozási idő; utóbbi platformfüggő. Másolatoknál nem feltétlen a mérési idő. |
| `--check` | Terv kiírása másolás nélkül. A célmappa ekkor sem létezhet. |
| `--no-pause` | Kilépési várakozás kikapcsolása. |

Másolás előtt a program rákérdez, hogy helyes-e a mérési sorrend (`I`, `y` vagy `yes`). A `rr_grouping_manifest.csv` fájlban szerepel a mappa, a darab sorszáma és azonosítója, az eredeti és új fájlnév, valamint a hozzárendelt mérési kör (`A1` … `C3`, `EXTRA`). Ha a másolás sikertelen, megpróbálja eltávolítani az új kimenetet. Az `rrmain.py` ezt a CSV-t nem használja a sorrend ellenőrzésére, hanem fájlnév szerint olvassa be a DCL-eket. Ezért a sorrendet a rendezés után is ellenőrizd.

> [!IMPORTANT]
> A rendező az időpontokból nem tudja megállapítani, ki mérte az adott darabot. Az elvárt sorrend A1, A2, A3, B1, B2, B3, C1, C2, C3, extra. Ha a tényleges sorrend A1, B1, C1, A2… volt, más beosztás szükséges. A sorrendet csak akkor hagyd jóvá, ha megfelel a mérési tervnek. Egy darabon belül azonos időbélyegeknél a rendező leáll. A végén ellenőrizd a `rr_grouping_manifest.csv` és a `rr_sources.csv` fájlokat.

### Régi, termékenkénti rendező

```powershell
python .\dcl_groupper_for_randr.py --legacy-product-layout
```

A régi, Windows alatt használható módban 1–10 terméket lehet rendezni, termékenként 10 méréssel. A program a saját könyvtárából indul. Kiválasztható a dátum forrása és az, hogy a mérések termékenként vagy körönként érkeztek-e; szükség esetén azonosító alapján is lehet rendezni. A DCL-eket az 1…n mappákba mozgatja, a nevüket nem módosítja. Az új mód `--root`, `--output` és `--check` kapcsolóira itt ne hagyatkozz. A régi mód termékenként rendez, az R&R Excel viszont mérési körönként várja az adatokat. A régi kimenetet ne add közvetlenül az `rrmain.py`-nak.

### Ha a LED-es DCL-ben egy sorban van X és Y

A Tracey-exportot, a szövegcserét és az optikai X/Y bontást lásd a [Cpk előkészítési fejezetét](README_CPK.md#2-dcl-ek-előkészítése). A Tracey-export önmagában még nem biztosítja a helyes R&R-sorrendet. A rendező fel tudja használni a Tracey fájlnevek időbélyegét, még ha a DCL fejléce csak helykitöltőket tartalmaz is.

```powershell
python .\dcl_checker_chromamain.py --root "C:\RR\raw" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\RR\raw" --apply --backup --no-pause
```

A program az ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` számpárokat X és Y sorra bontja. A már szétválasztott jellemzőknél a hiányzó tűrések jelölését `-`-ra egységesíti, de valódi tűrést vagy mért értéket nem változtat meg. Ismeretlen párokat nem bont. Az eredmények a `dcl_audit.csv` és `dcl_chroma_summary.csv` fájlban találhatók. Alapból az eredeti fájlokba ír mentés nélkül, ezért használd a `--backup` kapcsolót. Az `rrmain.py` maga nem végzi el az optikai bontást.

## 3. Kapcsolók és EXE készítése

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Számozott körmappák szülője, fő kimenet helye. |
| `--template PATH` | Excel-sablon megadása. |
| `--tolerance-config PATH` | Közös JSON-fájl megadása. |
| `--check` | Adatellenőrzés és CSV auditok; nincs Excel/TXT vagy sablonellenőrzés. |
| `--allow-incomplete` | Hiányos import előnézethez, üresen hagyott helyekkel. |
| `--accept-inferred` | Felülvizsgált, szándékosan azonos LSL/USL megtartása; nem ad értelmes tűrésalapú mutatót. |
| `--quiet` | Hibakeresési üzenetek kikapcsolása. |
| `--no-pause` | ENTER-várakozás kikapcsolása kilépéskor. |
| `--help` | Súgó. |

Normál futáshoz mindegyik mappában 10 DCL kell. A `--allow-incomplete` kapcsolóval a hiányzó fájlok helye a mappa végén üres marad. Ha például az ötödik darab mérése hiányzik, a program nem tudja kitalálni, hová kellene az üres helyet tenni. Ezért hiányos importot csak előnézethez használj. Üres mappánál mind a tíz hely üres; tíznél több DCL nem lehet egy mappában, és legalább egy fájlnak lennie kell. A többi adatellenőrzés továbbra is érvényes. Nincs `--strict-limits` kapcsoló: az R&R-program alapból leáll, ha valamelyik specifikáció felülvizsgálatra szorul.

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\randr_builder.exe --root "C:\RR\rr_rounds" --check --no-pause
```

Python 3.9+ (openpyxl 3.1.x ajánlott). A JSON és a sablon külső fájl. Kilépési kód: 0 siker, 1 futási hiba, 2 hibás argumentum. Tiszta BASE-t használj, ne legyen benne előre `RR NONMEASUREMENT` lap; a sablon és a kimenet nem lehet azonos.

## 4. Importálás és Excel-kiosztás

A program a mappaszám és azon belül a fájlnév szerint halad, a kis- és nagybetűk figyelmen kívül hagyásával. Az első DCL-t veszi alapul. A CSV-fejléc után minden mérési rekord hat mezőből áll: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ (LCL, UCL). Minden fájlban egyeznie kell a rekordok számának, sorrendjének, nevének, névleges értékének és nyers határainak. Ha eltérés van, hibás a fájl vagy eltér a mértékegység, a teljes R&R-vizsgálat leáll. A Cpk-programmal ellentétben nem hagy ki külön mintákat. Mértékegységeket nem vált át.

| Munkalap / cella | Tartalom |
| --- | --- |
| `CAPA VALEO`, `CAPA QS9000` | Régi 5,15σ számítások. |
| `RECAPITULAT!K1:K4`, `M8:M57` | Fejléc és a jellemzők teljes listában elfoglalt sorszámai; a régi összesítés megmarad. |
| `FICHIER DE MESU!F1:BC1` | Legfeljebb 50 jellemző neve. |
| `FICHIER DE MESU!F2:BC3` | LSL, USL. |
| `FICHIER DE MESU!F4:BC4` | DCL-ből felismert egység; nincs régi egység öröklése. |
| `FICHIER DE MESU!F5:BC104` | 100 fix mérési hely; az első 90 az R&R tervhez. |
| `FICHIER DE MESU`, 110. sortól | 6σ R&R, statisztikai és EMP számítások. |
| `GRAPHIQUES MSA!B3` | Jellemzőválasztó, sorszámozott név. |
| `GRAPHIQUES MSA!B2` | Konfigurálható sablon cél-Cpk értéke. |

Az öt eredeti munkalap nevét ne változtasd meg. A program ellenőrzi a sablon ismert képletcelláit és az EMP-s részeket. A korábbi neveket, határokat, mértékegységeket, méréseket és a jellemzőnként megadható EMP-adatokat (288., 320., 324. sor) törli. A közös konstansokat és a cél-Cpk értékét megtartja. A B3 cellában azt az első jellemzőt választja ki, amelyhez 90 megfelelő numerikus mérés tartozik; ha nincs ilyen, az első importált jellemzőt. A régi tárolt grafikonértékeket törli, és beállítja az Excel újraszámolását.

| Adattípus | Kezelés |
| --- | --- |
| Numerikus mérés | Szám és számolt határok. |
| Felismert folyamatlépés 0 névlegessel és 0/0 határral; speciális `VTAEPN[]` kategória | Eredeti pozíció megmarad; a mérési cellák üresek, az értékek a külön `RR NONMEASUREMENT` lapra kerülnek. |
| Optikai tengely határok nélkül | Szám importálva, tűrésalapú mutatóhoz nincs specifikáció. |
| Egyéb azonos LSL/USL | Alapból leállás, `--accept-inferred` esetén megtartott határ. |
| Hiányos vagy szöveges érték | Üres cella vagy szöveg; nem nullára konvertálva. |

> [!WARNING]
> A régi képletek bizonyos üres cellákat nullának vehetnek. Hiányos vagy kizárt jellemzőnél ne fogadd el automatikusan az Excel eredményét. Ellenőrizd, hogy valóban megvannak-e a vizsgálathoz szükséges mérések.

## 5. Hogyan számoljuk az R&R-t?

Gondolj például a telefon közelségérzékelőjére. Annak elég érzékelnie, hogy közel van-e valami a kijelzőhöz. Nem kell milliméteres pontossággal megmérnie a távolságot, hogy kikapcsolja a kijelzőt, amikor a füledhez emeled a telefont. Egy mérőeszköznél mindig az a kérdés, hogy elég jó-e ahhoz a feladathoz, amire használjuk.

### 5.1. A három varianciakomponens

| Jelölés | Mit jelent? | Mit vizsgálunk? |
| --- | --- | --- |
| EV – Equipment Variation | Ismételhetőség, mérőeszköz/eljárás rövid távú eltérése | Ugyanaz a személy ugyanazt a darabot ugyanazzal a műszerrel többször megmérve mekkora eltérést kap? |
| AV – Appraiser Variation | Reprodukálhatóság, operátorok közti eltérés | Különböző operátorok ugyanarra a darabra ugyanazt az eredményt kapják-e? |
| PV – Part Variation | Darabok közti eltérés | Tényleg más a két darab, és meg tudjuk őket különböztetni? |

Az átlag és terjedelem módszernél a teljes varianciát így bontjuk fel:

$$
\sigma_{TV}^{2}=\sigma_{PV}^{2}+\sigma_{EV}^{2}+\sigma_{AV}^{2},\qquad \sigma_{GRR}^{2}=\sigma_{EV}^{2}+\sigma_{AV}^{2}.
$$

A varianciákat adjuk össze, nem a szórásokat. Az operátorok közti eltérés nem feltétlenül személyi hiba: eltérő befogás, eljárás, környezet vagy nem egyértelmű munkautasítás is okozhatja. A kiválasztott tíz darabnak a vizsgálati cél szerint megfelelően kell lefednie a tényleges darabvariációt. Nem az a cél, hogy mesterségesen nagy PV-vel szép legyen az NDC.

```mermaid
flowchart LR
    TV[Teljes eltérés TV] --> GRR[Mérőrendszer GRR]
    TV --> PV[Darabok közti PV]
    GRR --> EV[Ismételhetőség EV]
    GRR --> AV[Reprodukálhatóság AV]
```

### 5.2. A két számítás: 5,15σ és 6σ

A két R&R-számítás ugyanazt a 90 mérést használja, de eltérő szórásskálán számol. `R̄` az egy darabon, egy operátorral végzett ismétlések terjedelmeinek átlaga; `Xdiff` az operátorátlagok legnagyobb és legkisebb értékének különbsége; `Rp` a darabátlagok terjedelme; `TW` a tűrésmező szélessége.

| Mutató | Régi 5,15σ | 6σ módszer, 1σ összetevők |
| --- | --- | --- |
| EV | `3,05 × R̄` | `0,5908 × R̄` |
| AV | `√MAX(0; (2,70 × Xdiff)² − EV²/30)` | `√MAX(0; (0,5231 × Xdiff)² − EV²/30)` |
| PV | `1,62 × Rp` | `0,3146 × Rp` |
| GRR | `√(EV² + AV²)` | `√(EV² + AV²)` |
| TV | `√(GRR² + PV²)` | `√(GRR² + PV²)` |
| %GRR tűréshez | `100 × GRR/TW` | `100 × 6 × GRR/TW` |
| %GRR vizsgálati szóráshoz | Külön származtatható, nem a régi QS9000 tolerancia-százalék | `100 × GRR/TV` |
| NDC | – | `MAX(1; INT(k × PV/GRR))`, ha értelmezhető |

A 6σ számítás matematikai alakban, $p=10$ darab és $r=3$ ismétlés mellett:

$$
EV=0.5908\bar R,\quad AV=\sqrt{\max\left(0,(0.5231X_{diff})^2-\frac{EV^2}{pr}\right)},\quad PV=0.3146R_p.
$$

$$
GRR=\sqrt{EV^2+AV^2},\qquad TV=\sqrt{GRR^2+PV^2}.
$$

$$
\%GRR_{tol}=100\frac{6GRR}{TW},\qquad \%GRR_{study}=100\frac{GRR}{TV},\qquad \%GRR_{contribution}=100\frac{GRR^2}{TV^2}.
$$

$$
ndc=\max\left(1,\left\lfloor k\frac{PV}{GRR}\right\rfloor\right),\quad GRR>0.
$$

Az NDC (Number of Distinct Categories) azt becsüli meg, hány különböző értéktartományt tud a mérőrendszer megkülönböztetni. Az Excel legalább 1-et jelenít meg, de ettől a mérőrendszer nem lesz jobb. Ha a GRR nulla, a képletből nem kapható véges NDC.

A konstansok 10 darabhoz, 3 operátorhoz és 3 ismétléshez tartoznak. Az 5,15σ és 6σ tűrésalapú eredmény eltér, még akkor is, ha a mérések azonosak. A szorzók aránya 6/5,15 ≈ 1,165, és a kerekített konstansok miatt lehet még kisebb különbség. A `CAPA QS9000` és a `RECAPITULAT` a régi számítást, a `GRAPHIQUES MSA` a 6σ számítást mutatja. A variancia-hozzájárulásnál a szórások négyzeteinek arányát nézzük. A módszer az átlagon és terjedelmen alapul, nem ANOVA; az operátor és a darab közötti kölcsönhatást külön nem becsüli.

### 5.3. Felhasználói beállítások (EMP)

A `FICHIER DE MESU` lapon a sárga cellákban lehet módosítani a beállításokat. A rögzített és képlettel számolt konstansok külön jelölést kaptak.

| Cella | Funkció / alapbeállítás |
| --- | --- |
| D281 | Szabályozási határ módszere: `ABERLINK` (alap) vagy `3 sigma`. |
| D282 | EMP H tényező: 2,38 (választható 3). |
| D283 | A2 tényező: 1,02 (választható 1,023). |
| D284 | D4 tényező: 2,57 (választható 2,58). |
| D285 | Alcsoportátlagok határon kívüli minimális hányada (alap 50%). |
| D286 | NDC szorzó (alap 1,41). |
| F288:BC288 | Jellemzőnkénti kézzel megadott tűrésmező-szélesség. |
| F320:BC320 | Opcionális műszerfelbontás. |
| F324:BC324 | Opcionális, független termékszórás. |
| `GRAPHIQUES MSA!B2` | Cél-Cpk, alap 1,67 (csak konfigurálható). |

A program az új riport készítésekor törli a jellemzőnként megadható adatokat. Csak akkor töltsd ki ezeket, ha a megfelelő tűrés, műszerfelbontás vagy független termékszórás ismert. Ha csak az egyik tűréshatár van megadva, a 6σ módszer a tűrésalapú R&R-t csak akkor számolja ki, ha a 288. sorban megadod az érvényes tűrésmező-szélességet. A régi képlet az üres határt nullának veheti. Egy hiányzó határ azonban nem jelent automatikusan nullát. A tűréshez viszonyított jó eredmény mellett a darabok közötti eltérést is tudnia kell mérni a rendszernek; ezt a vizsgálati szóráshoz viszonyított R&R és az NDC segít megítélni.

### 5.4. Statisztikai határok és EMP – mitől jelez a diagram?

Az ABERLINK módban az X̄ határa `x̄ ± A2 × R̄`, a terjedelem felső határa `D4 × R̄`, alsó határa 0. Az eredeti 3σ módban a határok a becsült ismételhetőségi szórásból származnak. Az EMP külön becsüli az újramérési hibát (`R̄/d2`), az operátorátlagok és átlagos terjedelmek jelzéseit, a DR diszkriminációs arányt, a SICC besorolási korrelációt és a döntési lépésközt. Ezek diagnosztikai mutatók, nem egyetlen automatikus elfogadási szabály.

Az Excel `FICHIER DE MESU` lapjának EMP-képletei az első jellemzőnél (F oszlop, a többi jellemző ugyanígy):

$$
\sigma_e=\frac{\bar R}{d_2},\qquad V_e=\sigma_e^2,\qquad d_2=1.693,\quad d_3=0.8884.
$$

$$
L_{\bar X_{op}},U_{\bar X_{op}}=\bar{\bar X}\mp H\frac{\sigma_e}{\sqrt{30}},\qquad L_{\bar R_{op}},U_{\bar R_{op}}=\bar R\mp H\frac{d_3\sigma_e}{\sqrt{10}}.
$$

A terjedelem alsó határa nem lehet negatív. Ha nincs független termékminta (324. sor), az ABERLINK alternatív becslést használja, ahol $S_m$ a 10 darabátlag mintaszórása, $P=9$ mérés/darab:

$$
V_{obs}=S_m^2+\frac{P-1}{P}V_e,\qquad V_{true}=\max(0,V_{obs}-V_e).
$$

Ha a 324. sorban érvényes pozitív független mintaszórás szerepel, annak négyzete kerül $V_{obs}$ helyére. A 300–301. sor képletei:

$$
DR=\sqrt{\max\left(0,\frac{2V_{obs}}{V_e}-1\right)},\qquad SICC=1-\frac{V_e}{V_{obs}}.
$$

A SICC negatív is lehet; ezt nem kell automatikusan nullára cserélni. A számításhoz pozitív nevező szükséges. Ha a műszer felbontását ($q$) megadtuk, a döntési lépésköz $\max(q,1.34\sigma_e)$ (321–322. sor). Az operátorok átlagai közötti eltérés egymáshoz képest mutat különbséget. Nem mondja meg, mennyire pontos a mérés egy ismert etalonhoz képest.

### 5.5. Célsáv, nem SPC-határ

A cél-Cpk-s sablon a megengedett szórást az átlag és a legközelebbi tűréshatár távolságából számolja: `σ_allowed = d/(3 × cél-Cpk)`. Ez a grafikon azt mutatja, hogy a választott célérték mellett mekkora szórás férne el, nem azt, hogy a mérési folyamat ténylegesen stabil-e. A statisztikai határokat és az EMP eredményeit külön ellenőrizd. Az R&R összes 100 méréséből számolt képességarány nem helyettesíti a gyártás önálló Cpk-vizsgálatát.

Az Excel besorolása <10%: alkalmas; 10% ≤ eredmény <30%: felülvizsgálandó; ≥30%: nem alkalmas. A legalább 5 NDC általános támpont; az adott vevői követelmény és a mérési terv az irányadó. Mind a tűrés-, mind a vizsgálati szórásalapú eredményt és a stabilitási jelzéseket ellenőrizd.

### 5.6. A4 nyomtatás

A `GRAPHIQUES MSA` lap az EMP sablonoknál A4 álló, 85%-os fix méretezésű, bal/jobb 0,35 hüvelyk és fent/lent 0,45 hüvelyk margóval. A külön nyomtatási tartományok: `A1:C31`, `A32:C60`, `U1:AD44`, `U45:AD88`, `U89:AD132`, `U133:AD175`, `A230:C261`, `U229:AD268`, továbbá konfigurálható esetben `U269:AD291`. Ez tervezetten 8, illetve 9 oldal a teljes eredménylapra. A segédtáblázatok nem részei a nyomtatási területnek; a program a jellemzőazonosítókat és az oldalszámot is beállítja. Ha nem EMP, eredetileg A4-re beállított régi sablont használ, a meglévő elrendezést megtarthatja.

A program nem nyomtat és nem számolja ki az Excel-képleteket. Nyisd meg Excelben, várd meg az újraszámolást, ellenőrizd a kiválasztott jellemzőt és a nyomtatási képet. A tényleges oldaltörés nyomtatótól és Excel-verziótól is függ.

## 6. Kimenetek és auditok

| Fájl | Tartalom |
| --- | --- |
| `rr_sources.csv` | 100 fix pozíció Excel-sora, mappa, mappán belüli hely, relatív fájlnév. |
| `rr_limit_audit.csv` | Nyers/számolt határok, mód, felülvizsgálat. |
| `rr_characteristic_audit.csv` | Jellemző sorszáma, besorolás, adatdarabszámok, importstátusz, tervezett/tényleges riport, oszlop. |
| `RR_<termék>_1_50.xlsx` stb. | 50 jellemzős blokkonkénti Excel. |
| `merged.txt` | Pontosvesszős nyers mérési mátrix a 100 helyre. |
| `limits.txt` | Transzponált nyers és számolt tűrésadatok. |
| `output_multi_col.txt` | A meglévő körmappák saját 10 helyes nyers mátrixa. |

Importstátuszok prioritási sorrendben: `EXCLUDED_NONMEASUREMENT`, `INCOMPLETE_OR_NONNUMERIC`, `REVIEW_LIMITS`, `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE`, `NUMERIC_CANDIDATE`. A teljes importstátusz 100 fájlhelyet figyel, nem csupán az első 90-et. A numerikus jelölt nem jelent megfelelést.

A `--check` adatellenőrzés után kiírja a CSV-ket, de felülvizsgálandó tűrés miatt még ezután is leállhat. Normál futáskor az Excel-fájlok először ideiglenes néven készülnek el, majd egyenként kerülnek a végleges helyükre. Ha közben hiba történik, nem biztos, hogy az összes riport elkészült. Más nevű régi riportokat a program nem töröl. Sikertelen futás után régi Excel és újabb auditfájl is maradhat a mappában. Ellenőrizd a forrásfájlok listáját, az időbélyegeket és a kilépési kódot.

## 7. Közös tűrésbeállítás

Az R&R-program az egész vizsgálathoz egy tűrésbeállítást választ. A keresés sorrendje: `--tolerance-config` → vizsgálat gyökere → program/EXE mappa → beépített szabályok. A számozott almappák saját JSON-jai nem kerülnek felhasználásra.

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

## 8. R&R mérési audit és szintetikus tesztmásolat

A [rr_measurement_audit.py](rr_measurement_audit.py) a kész XLSX-et ellenőrzi; `openpyxl` és `lxml` szükséges. Az EN/HU mérési fejlécet felismeri; a 10×3×3 tervet, a sablon konstansait és az opcionális EMP mezőket olvassa. Nem módosítja az eredeti fájlt.

```powershell
python .\rr_measurement_audit.py "C:\RR\rr_rounds\RR_FCT_A_1_50.xlsx" --seed 42
python .\rr_measurement_audit.py "C:\RR\rr_rounds" --list-only
```

| Kapcsoló | Funkció |
| --- | --- |
| `input` (kapcsoló nélküli argumentum) | Riport vagy könyvtár; alapból aktuális munkakönyvtár. |
| `--list-only` | Fájlnév szerinti találatok listája, a munkafüzet megnyitása nélkül. |
| `--output-dir PATH` | Külön célmappa; több riport feldolgozásakor az almappák megmaradnak. |
| `--seed N` | Reprodukálható véletlenszám-generálási kezdőérték; egyébként friss véletlenszám-generálás kezdőértéke. |
| `--max-rr N` | Audit felső R&R küszöbe százalékban, alap 10 (szigorúan kisebb eredmény szükséges). |
| `--default-target N` | Interaktív szimulációs R&R cél alapértéke, alap 9,5%. |
| `--min-ndc N` | Audit minimális NDC-je, alap 5. |

Az audit a 6σ study variation és tolerance GRR-t, a régi QS9000 **tűréshez** mért GRR-t, NDC-t, a specifikáción kívüli értékeket és a terjedelem-UCL túllépéseit vizsgálja. A régi study variation külön információként szerepel. Ha nincs értelmezhető tolerancia, a vonatkozó százalék N/A, nem nulla. Az EMP DR/SICC, operátorjelzések és Cpk-cél diagnosztikai információ, nem külön automatikus elfogadási kritérium. Hiányos vagy képletes bemenet nem szimulálható. Eltérésnél az interaktív tesztet `skip`-pel ki lehet hagyni.

A külön tesztmásolatban csak a kiválasztott jellemző 90 R&R-mérése (5–94. sor) változhat. A 95–104. sor további tíz mérése megmarad. A nyers mérési grafikon és a 100 mérésből számolt összesített képesség ezért nem feltétlenül változik ugyanúgy, mint a 90 mérésből számolt R&R. A tűrések és konstansok változatlanok.

Az eredmény új `_SYNTHETIC_TEST_ONLY.xlsx` munkafüzet, benne hozzáfűzött `SYNTHETIC TEST AUDIT` lappal (azonos angol belső név mindkét nyelvnél). A lap az eredeti és szimulált eredményeket, célokat, státuszokat, cellacímeket és értékeket, a véletlenszám-generálás kezdőértékét, valamint a forrás SHA-256 lenyomatát tartalmazza. A program az XLSX belső fájljait csak a szükséges helyeken módosítja. Így megmaradnak az eredeti lapok, sorrendjük, formázásuk, képleteik, grafikonaik és nyomtatási beállításaik. Megnyitáskor az auditlap látszik, a módosított cellákhoz megjegyzés, a nyomtatott oldalakhoz kétnyelvű tesztfigyelmeztetés kerül. A jelölt fájlneveket és az auditlapot tartalmazó bemenetet nem dolgozza fel újra.

> [!WARNING]
> A másolat szintetikus tesztadatokat (és esetleg változatlan eredeti értékeket) tartalmaz. Nem tényleges mérési jegyzőkönyv; termékfelszabadításhoz és éles DCL exporthoz tilos használni. Nyisd meg Excelben újraszámoláshoz és ellenőrizd a nyomtatási képet. A Python nem futtatja a Excel-képleteket.

## 9. Kapcsolódó dokumentáció

- [Rövidítések és jelölések – EN/HU](ABBREVIATIONS.md)

- [Sablonok – képletek, konstansok és nyomtatás](templates/README.md)
- [Cpk – 101](README_CPK.md)
- [Főoldal](README.md)

A programok ellenőrzése tesztadatokkal történt. Éles vizsgálatnál az operátorok valódi sorrendjét, a DCL-eket, az Excel eredményeit és a nyomtatási képet külön ellenőrizd.

# Excel-sablonok – telepítés, kiválasztás és ellenőrzés

[Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Rövidítések](ABBREVIATIONS.md)

## 1. A sablonok előkészítése

A Cpk- és a Gage R&R-program a kiválasztott BASE Excel-fájlból készíti el a riportot. A sablon tartalmazza a kiindulási elrendezést, képleteket, grafikonokat és formázást. A program futás közben tölti be a méréseket, igazítja a méretet és elmenti az új riportot. Az eredeti BASE fájlt nem írja felül.

A közös hálózati sablonmappa:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

A hét alább felsorolt XLSX-fájlt közvetlenül ebben a mappában, vagy a program/EXE saját mappájában, illetve annak `templates/` almappájában lehet tárolni. A [templates.zip](templates.zip) csak terjesztési csomag: a programnak kibontott `.xlsx` fájlra van szüksége, nem a ZIP-re. A ZIP tartalma nem része ennek a felülvizsgálatnak.

A sablonok cseréje előtt készíts biztonsági másolatot. Ne használj egy már elkészült riportot új BASE-ként. Az eredeti sablonokban lehetnek mintamérések és korábban eltárolt képleteredmények; ezek nem az új vizsgálat eredményei.

## 2. Melyik sablont válaszd?

A menüben a sorszámot kell megadni. A két program külön menüt használ, így a sorszámozás mindkettőnél 1-től indul.

### Cpk-sablonok

| Menü | Fájlnév | Nyelv | Grafikon és célérték |
| ---: | --- | --- | --- |
| 1 | `base_Cpk_6sigma_EN.xlsx` | Angol | Megfigyelt átlag ± 3s; fix 1,67-es Cpk-küszöb |
| 2 | `base_Cpk_configurable_target_EN.xlsx` | Angol | Beállítható cél-Cpk és célsáv |
| 3 | `base_Cpk_configurable_target_HU.xlsx` | Magyar | Beállítható cél-Cpk és célsáv |

A hét jelenlegi fájl között nincs magyar nyelvű, fix 6σ Cpk-sablon.

A 6σ változatban a grafikon sávja a megfigyelt átlag és mintaszórás alapján készül:

$$LCL=\bar{x}-3s,\qquad UCL=\bar{x}+3s$$

A két beállítható változatban a célérték a `Characteristic chart!B8` cellában van (alapértéke 1,67). Kétoldali tűrés esetén, ha az átlag szigorúan a határok között van, a közelebbi tűréshatár távolsága:

$$d=\min(\bar{x}-LSL,USL-\bar{x})$$

A pozitív cél-Cpk ($T$) alapján megengedett legnagyobb szórás és az ebből számított célsáv:

$$s_{\max}=\frac{d}{3T}$$

$$LCL_{\mathrm{target}}=\bar{x}-3s_{\max},\qquad UCL_{\mathrm{target}}=\bar{x}+3s_{\max}$$

Egyoldali tűrésnél a meglévő határhoz tartozó pozitív távolságot használja a képlet. Ha nincs használható határ, a távolság nem pozitív, vagy a célérték érvénytelen, a célsáv nem számítható. A cél módosítása nem változtatja meg a tényleges mért adatokból számolt Cpk-t, csak az értékelési küszöböt és a célsávot. Ezek a sávok nem helyettesítik az SPC-szabályozókártyát. A részletes értelmezés a [Cpk útmutatóban](README_CPK.md) található.

### Gage R&R-sablonok

| Menü | Fájlnév | Nyelv | Grafikon és célérték |
| ---: | --- | --- | --- |
| 1 | `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | Angol | 6σ nyersadat-sáv, MSA4, EMP |
| 2 | `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Magyar | 6σ nyersadat-sáv, MSA4, EMP |
| 3 | `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | Angol | Beállítható cél-Cpk, MSA4, EMP |
| 4 | `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Magyar | Beállítható cél-Cpk, MSA4, EMP |

Mind a négy változat ugyanazt a mérési tervet használja: 10 darab, 3 operátor, operátoronként 3 ismétlés (90 alapmérés), valamint 10 kiegészítő mérési hely. A kiegészítő mérések nem részei a 90 értékből számított alap R&R-vizsgálatnak.

A két beállítható R&R-sablonban a cél-Cpk a `GRAPHIQUES MSA!B2` cellában adható meg (alapértéke 1,67). A `FICHIER DE MESU!D264` cella veszi át a célt. A cél-Cpk nem azonos a GRR elfogadási határával, és nem írja át az MSA4 vagy EMP eredményeit. A nyers adatok, alcsoportátlagok és operátorátlagok sávjait, valamint a statisztikai szabályozási határokat külön kell értelmezni. A részleteket a [Gage R&R útmutató](README_RANDR.md) ismerteti.

### 2.1. Hol keresi a program a sablont?

A kiválasztott fájlnévhez mindkét generátor ugyanebben a sorrendben keres:

1. A közös hálózati `current___dynamic` mappában (vagy a `--template-dir` kapcsolóval megadott mappában).
2. A Python-program vagy az EXE saját mappájában.
3. A program saját `templates/` almappájában.

A menüben látszik a megtalált fájl teljes elérési útja, hiányzó fájlnál a `NOT FOUND` felirat. Csak megtalált sablont lehet választani. A `Q` megszakítja a választást; ha nincs egyetlen használható fájl sem, a program hibát jelez. A választás egy futásra szól, a Cpk esetén a futásban feldolgozott összes almappára is.

### 2.2. Indítás és kapcsolók

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
```

Ha nem szeretnél menüből választani, add meg közvetlenül a sablont:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx
```

Másik sablonmappából is választhatsz:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template-dir "D:\Approved templates"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template-dir "D:\Approved templates" --template base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

| Kapcsoló | Mit jelent? |
| --- | --- |
| `--root PATH` | A mérési adatok gyökérmappája, nem a sablonmappa. |
| `--template PATH` | Meglévő XLSX elérési útja; felülírja a menüt. Egy támogatott puszta fájlnév a keresési sorrend alapján is feloldható. |
| `--template-dir PATH` | Másik elsődleges sablonmappa; a helyi tartalék keresés megmarad. |
| `--check` | Csak R&R: bemeneti ellenőrzés, CSV-k készítése, Excel-riport és sablonválasztás nélkül. |
| `--no-pause` | A program végén nem vár billentyűleütésre; a többi interaktív kérdést nem kapcsolja ki. |

A relatív elérési út a parancs futtatásának helyéhez tartozik, nem a `--root` mappához. Automatizált futtatásnál célszerű teljes sablonútvonalat megadni. Az eltérő jellemzőkre vonatkozó kérdések külön szabályozhatók a `--characteristic-mismatch` kapcsolóval.

## 3. A Cpk-sablonok felépítése

Érintett fájlok: `base_Cpk_6sigma_EN.xlsx`, `base_Cpk_configurable_target_EN.xlsx`, `base_Cpk_configurable_target_HU.xlsx`.

Mindhárom feltöltött BASE két munkalapot tartalmaz: `trial5` és `Characteristic chart`.

| Elem | Hely az eredeti BASE-ban |
| --- | --- |
| A forráslap azonosítására szolgáló Excel-tábla | `trial5!M1:N2`, `CpkSource`; oszlopnevek: `Product ID`, `Worksheet name` |
| Termék, mérőeszköz, dátum | `trial5!C2`, `C3`, `I3` |
| Eredmények | `trial5!A5:L1000` |
| Jellemző neve, LSL, USL | `trial5!M`, `N`, `O` oszlop |
| Nyers mérések | `trial5!Q5:HH1000` |
| Jellemzőválasztó | `Characteristic chart!B3` |
| A kiválasztott Cpk | `Characteristic chart!B5` |
| Alsó és felső sávhatár | `Characteristic chart!F7`, `H7` |
| Cél-Cpk, megengedett szórás, célértékelés | `Characteristic chart!B8`, `D8`, `F8` (csak a két beállítható változat) |
| Kiválasztott jellemző nyers adatai | `Characteristic chart!B34:B233` |

A `CpkSource` tábla alapján találja meg a program az adatlapot. A kész riportban a lap neve a termék alapján változhat, a program az N2 cellát is frissíti. A táblanevet, helyét, belső angol oszlopneveit, a grafikonlap nevét és a B3 legördülőt ne módosítsd.

### 3.1. 996 jellemző a BASE-ban, 1000 a kész riportban

A jelenlegi BASE fájlokban az 5–1000. sorban 996 előkészített jellemzőhely van. Az új `cpkmain.py` legfeljebb **1000 jellemzőt és mappánként 200 mintát** kezel. A hiányzó négy sor formázását futás közben a meglévő sablonból másolja, a képleteket és az értékeket pedig a tényleges bemenet alapján írja be. Ehhez nem kell kézzel bővíteni a sablonfájlokat.

| Terület | BASE | Generált riport felső tartománya |
| --- | --- | --- |
| Eredménysorok | A5:L1000 | A5:L1004 |
| Cpk feltételes formázása | B5:B1000 | B5:B1004 |
| Képességmutatók szürke jelzése | C5:E1000 | C5:E1004 |
| Nyers adatok formázása | Q5:HH1000 | Q5:HH1004 |
| Jellemzőválasztó segédsorai | 996 előkészített hely | 1000 hely, AA5:AA1004 és AB5:AB1004 |

### 3.2. A képességmutatók és az érvénytelen tűrések

Mindhárom BASE `trial5!B5` cellájában ez a képlet szerepel:

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

A kisebbik rendelkezésre álló oldali képességmutató megmarad előjelesen:

$$C_{pl}=\frac{\bar{x}-LSL}{3s},\qquad C_{pu}=\frac{USL-\bar{x}}{3s}$$

$$C_{pk}=\min(C_{pl},C_{pu})$$

Ha csak az egyik határ ismert, a hozzá tartozó oldali mutató használható. Ha az átlag kívül esik a tűréshatáron, a Cpk negatív is lehet. A számítás a teljes mintaszórásra épül, ezért a Cpk néven megjelenő érték Ppk jellegű. A generált riport képességszámítása teljes numerikus mintasort és pozitív szórást igényel. Ha a két határ azonos, a képességmutatók üresen maradnak; az eredeti mérések és a leíró statisztikák megmaradhatnak.

## 4. A Gage R&R-sablonok felépítése

Érintett fájlok:

- `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

Mind a négy jelenlegi BASE 50 jellemzőhöz előkészített elrendezést tartalmaz az F–BC oszlopokban. Ez nem a generátor felső korlátja. Ne törölj oszlopokat vagy számítási blokkokat a BASE-ból.

| Munkalap | Feladat |
| --- | --- |
| `FICHIER DE MESU` | 100 mérési hely, MSA4 átlag- és terjedelem-módszer (Average & Range), EMP és opcionális célértékek. |
| `CAPA VALEO` | Korábbi VALEO számítások és nyersadat-táblák, jellemzőnként 40 sor. |
| `CAPA QS9000` | Korábbi QS9000 számítások, jellemzőnként 20 sor. |
| `RECAPITULAT` | Összesítő, jellemzőnként egy sor. |
| `GRAPHIQUES MSA` | Jellemzőválasztó, grafikonok és diagnosztika. |
| `RR NONMEASUREMENT` | Szükség esetén a generátor hozza létre a számításból kizárt nyers megfigyelésekhez. Nem része az öt eredeti BASE munkalapnak. |

### 4.1. Dinamikus méretezés és RECAPITULAT

A Rev. 4.1 `rrmain.py` a sablon ellenőrzése után meghívja a `rr_layout.resize_workbook()` függvényt. Ez a mérési oszlopokat, a VALEO/QS9000 blokkokat, az összesítőt és a grafikonválasztó segédtábláját a tényleges jellemzőszámhoz igazítja. A `RECAPITULAT` 8. sorától kezdődő összesítés képletei, cellastílusai és ismert feltételes formázási szabályai is követik a méretet; az aláírási blokk az adatsorok utánra kerül. Ha közvetlenül Excelben nyitod meg a BASE-t, ez a bővítés nem történik meg magától.

| Jellemzők száma | Mérési oszlopok | `RECAPITULAT` adatsorai | B3 lista forrása |
| ---: | --- | --- | --- |
| 24 | F:AC | 8–31 | R5:R28 |
| 50 | F:BC | 8–57 | R5:R54 |
| 51 | F:BD | 8–58 | R5:R55 |
| 200 | F:GW | 8–207 | R5:R204 |
| 860 | F:AGG | 8–867 | R5:R864 |
| 1000 | F:ALQ | 8–1007 | R5:R1004 |

Az ismert feltételes formázások méretezése 1000 jellemző esetén:

| Munkalap / funkció | BASE tartomány | 1000 jellemző esetén |
| --- | --- | --- |
| `FICHIER DE MESU`, mérések | F5:BC104 | F5:ALQ104 |
| `RECAPITULAT`, R&R % | K8:K57 | K8:K1007 |
| `RECAPITULAT`, minősítés | L8:L57 | L8:L1007 |
| `CAPA VALEO`, eredmény | D30:D1990 | D30:D39990 |
| `CAPA VALEO`, minősítés | F30:F1990 | F30:F39990 |
| `CAPA VALEO`, nyers mérések | D13:M39985 | D13:M39985 |
| `CAPA QS9000`, eredmény | I7:I987 | I7:I19987 |

A `CAPA VALEO` nyersadat-formázása már a BASE-ban 1000 jellemzőig terjed, de ez nem jelent 1000 előre elkészített számítási blokkot. Az új `rrmain.py` a nyersadat-színezés utolsó sorát is a jellemzőszámhoz igazítja, a többi ismert tartományt az `rr_layout.py` kezeli. Az XFD-ig tartó, teljes szélességű szabályok nem igényelnek újabb oszlopbővítést.

A méretezés az Excel oszlopkorlátja alapján elméletileg 16 379 jellemzőig engedélyezett. Ez nem garantált gyakorlati kapacitás; a rendelkezésre álló memória, a fájlméret és az Excel futásideje is korlátozhatja a használatot. A fenti táblázat a kódból és a BASE tartományokból következő méreteket mutatja, nem teljesítményteszt-eredményeket.

### 4.2. Fontos cellák és mérési helyek

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU`, 1–4. sor | Jellemző neve, LSL, USL, mértékegység. |
| `FICHIER DE MESU`, 5–94. sor | 90 alapmérés. |
| `FICHIER DE MESU`, 95–104. sor | 10 kiegészítő mérési hely. |
| `FICHIER DE MESU`, 288. sor | EMP: külön megadható tűrésmező-szélesség. |
| `FICHIER DE MESU`, 320. sor | EMP: a mérőeszköz felbontása. |
| `FICHIER DE MESU`, 324. sor | EMP: független termékminta mintaszórása. |
| `RECAPITULAT!K1:K4` | Terméknév, termékazonosító, mérőeszköz, dátum. |
| `RECAPITULAT`, M8-tól | Jellemző sorszáma. |
| `GRAPHIQUES MSA!B3` | Jellemzőválasztó. |
| `GRAPHIQUES MSA!B2` | Cél-Cpk, csak a két beállítható változatban. |
| `GRAPHIQUES MSA!B128:B227` | A kiválasztott jellemző 100 nyers mérési helye. |

A jellemzőnként megadott EMP-bemeneteket (288., 320., 324. sor) új beolvasáskor törli a program. A közös cél-Cpk-beállítást megtartja. Az EMP külön megadott pozitív tűrésmezője nem változtatja meg a termék eredeti LSL/USL határait.

Hiányos vizsgálatnál a `--allow-incomplete` kapcsolóval és a `01.dcl`–`10.dcl` fájlnevekkel a program megőrzi a darabok helyét. Például egy hiányzó `04.dcl` után az ötödik darab nem csúszik a negyedik helyére. A régi, nem sorszámozott fájlnevek csak teljes mérési kör esetén használhatók rendezett sorrendben. A 90 alapmérés és a 10 kiegészítő mérés hiánytalanságát külön kell ellenőrizni.

### 4.3. A régi VALEO és QS9000 képletek védelme

A BASE fájlokban továbbra is szerepelnek a korábbi számítások. Például a `CAPA QS9000!I7` cellában az eredeti `=(E8)/(I12)` képlet látható. A `rrmain.py` új `guard_legacy_results()` függvénye a kész riportban tesz ezek köré ellenőrző képleteket. Így a régi tűrésarányokhoz 90 numerikus alapmérés, nem állandó mérési sor és két megfelelő sorrendű, numerikus határ szükséges. A hiányzó nyers értékek nem jelenhetnek meg érvényes nullaként a védett hivatkozásokban. A nem számítható legacy eredmények üresen maradnak, az összesítő minősítése is ellenőrzi a kapcsolódó értéket.

A tűréstől független MSA4 és EMP mutatók ettől még értékelhetők, ha saját matematikai feltételeik teljesülnek. A feltételes formázás önmagában nem javítja meg a képleteket; a fenti védelem a generált riport része, nem a változatlanul hagyott BASE fájloké.

## 5. Egységes feltételes formázás

Ez a rész a fent felsorolt mindhárom Cpk- és mind a négy Gage R&R-sablonra vonatkozik. A színek nem kézzel festett eredménycellák: az Excel feltételes formázási képletei állítják be őket az érték és a szükséges bemenetek alapján. A vizsgált szabályok a háttér és a betű színét is kezelik.

| Jelentés | Háttér | HEX |
| --- | --- | --- |
| Megfelelő / elfogadható | Világoszöld | `#E2F0D9` |
| Nem megfelelő | Világospiros | `#FFC7CE` |
| Felülvizsgálandó, ahol van köztes értékelés | Világossárga | `#FFF2CC` |
| Nem értékelhető | Világosszürke | `#E7E6E6` |

### 5.1. Nyers mérési adatok – mindkét vizsgálatban

A nyers mérés megfelelősége az eredeti terméktűréstől függ, nem a Cpk vagy az R&R célértékétől. A határral pontosan megegyező mérés érvényes, pozitív szélességű tűrés esetén még megfelelő. Egyoldali tűrésnél a meglévő határ alapján történik az értékelés.

| LSL | USL | Mérés | Szín |
| ---: | ---: | ---: | --- |
| 0 | 10 | 5 | Zöld |
| 0 | 10 | 0 vagy 10 | Zöld |
| 0 | 10 | -1 vagy 11 | Piros |
| 0 | 0 | 0 | Szürke |
| 100 | 100 | 100 | Szürke |
| 10 | 0 | 5 | Szürke |
| — | — | 5 | Szürke |
| 0 | 10 | Hiányzik vagy nem numerikus | Szürke |
| — | 10 | 5 | Zöld |
| — | 10 | 11 | Piros |
| 0 | — | -1 | Piros |

A `—` hiányzó határt jelent, nem nullát. Ha mindkét határ hiányzik, érvénytelen a tűrés vagy $USL=LSL$, a mérés akkor is szürke, ha számértéke egyébként ismert. A szürke nem elfogadást és nem hibás terméket jelent, hanem azt, hogy az adott feltételekkel nincs érvényes minősítés. A nyersadat-szabályok a megnevezett jellemzőkhöz tartozó cellákat színezik; a kihagyott, név nélküli pozíciók nem kapnak ilyen minősítést. A Cpk 200 előkészített mérési helyén a névvel ellátott sor fel nem használt cellái is szürkék lehetnek.

### 5.2. Cpk eredmények

A fix 6σ sablonban az értékelési küszöb 1,67. Mindkét beállítható sablonban a `Characteristic chart!B8` cella pozitív célértéke ($T$) határozza meg a küszöböt.

| Érték | Minősítés |
| --- | --- |
| $C_{pk}\geq T$ | Zöld |
| $C_{pk}<T$ (a negatív értéket is beleértve) | Piros |
| Nem számítható Cpk vagy érvénytelen célérték | Szürke |

A fő adatlap B oszlopának Cpk-szabályait a generátor újra létrehozza, a nyersadat- és egyéb ismert szabályokat bővíti. A `Characteristic chart` kiválasztott Cpk-értéke, nyers adatai és külön határ-/sávjelzői is tartalmaznak feltételes formázást. A sárga sávjelzés nem jelenti automatikusan a termék tűrésen kívüliségét.

### 5.3. R&R eredmények

A százalékos GRR-értékeknél az adott mutató érvényességi feltételeinek teljesülése esetén:

| GRR | Értékelés | Szín |
| --- | --- | --- |
| 10% alatt | CAPABLE / ALKALMAS | Zöld |
| 10%-tól 30% alatt | REVIEW REQUIRED / FELÜLVIZSGÁLANDÓ | Sárga |
| 30%-tól | NOT CAPABLE / NEM ALKALMAS | Piros |
| Nem értékelhető, illetve a megfelelő mutatónál nincs variáció | Szürke |

Az Excel a 10%-ot 0,1, a 30%-ot 0,3 számértékként kezeli a százalékos formátumú cellákban. A köztes tartomány nem automatikus elfogadás: az alkalmazást és a vevői előírásokat is figyelembe kell venni.

A `RECAPITULAT` legacy értékelése két érvényes határt és teljes, 90 értékből álló alapmérést igényel; ezért hiányzó vagy nulla szélességű tűrésnél ott szürke jelzés várható. A tűréstől független MSA4 és EMP mutatók külön szabályok szerint értékelhetők, így egy hiányzó terméktűrés nem indokolja minden statisztikai eredmény automatikus szürkére váltását. A teljességjelző, NDC, EMP és a cél-Cpk saját minősítési szabályokat használ; a GRR 10/30%-os határa nem vonatkozik minden ilyen mutatóra.

### 5.4. Betűtípus és méret

A hét aktuális BASE cellastílusaiban a betűtípus Arial. A normál adatok és feliratok jellemzően 10 pontosak, a hangsúlyosabb elemek 12 pontosak, a főcímek 16 pontosak; az R&R apróbb megjegyzéseinél 8 pontos méret is előfordul. A táblákban a meglévő félkövér és dőlt kiemelések, szegélyek, igazítások és fejlécszínek megmaradnak. Az új R&R generátor a létrehozott EMP-/célsávoldal címsoraihoz is Arial 12 pontos betűtípust ad meg.

A színjelmagyarázat az egységesített értékelési szabályokra vonatkozik, nem minden grafikon-, fejléc- vagy egyéb díszítőszínre.

## 6. Eltérő vagy hibás tűrések kezelése

Azonos sorrendű jellemzőknél, ha a DCL-fájlok névleges értéke, nyers LSL/USL mezője eltér, vagy a tűrés számítása hibás, a frissített generátorok alapból döntést kérnek:

| Válasz | Eredmény |
| --- | --- |
| `Y` vagy `I` | Folytatás, az adott jellemző nyers adatai megmaradnak, numerikus képesség-/R&R-értékelés nélkül. |
| `S` vagy Enter | A jellemző kihagyása, üres pozíció megtartása. |
| `N` | A riportkészítés megszakítása; az adott vizsgálat korábbi riportja nem kerül felülírásra. |

A `--characteristic-mismatch ask` az alapértelmezés; az `include` és `skip` mód automatikusan választ. A `--ignore-gravir-identifier` a felismert GRAVIR-azonosítókat az `ask` módban automatikusan nyers adatként kezeli. A jellemzők neve, sorrendje, darabszáma és mértékegysége továbbra is szerkezeti ellenőrzés alá esik. A program nem rendel automatikusan egymáshoz különböző jellemzőket.

Ha a két tűréshatár azonos, az új generátorok alapból megtartják a méréseket és a határokat, jelzik az esetet a limit-auditban, és folytatják a futást. A nyersadat-színezés szürke; az ebből a nulla szélességből származó tűrésarány nem érvényes. Szigorú ellenőrzéshez mindkét programban a `--strict-limits` használható. A `--accept-inferred` megmaradt, de a nulla szélességű tűrés alapértelmezett megtartásához nem kell; a két kapcsoló nem használható együtt.

A döntéseket a `cpk_mismatch_audit.csv`, illetve az `rr_mismatch_audit.csv` rögzíti. A CSV-fájlokat a kész riporttal együtt érdemes ellenőrizni.

## 7. Újraszámolás és A4 nyomtatás

A program úgy menti a riportot, hogy az Excel megnyitáskor újraszámolja a képleteket. A Python nem helyettesíti az Excel számítását. A mentett képleteredmény, grafikon-gyorsítótár vagy szín önmagában nem bizonyítja, hogy az aktuális mérésekből már megtörtént a számítás.

| Fájlnév | A feltöltött BASE grafikonlapja | A generált riport grafikonlapja |
| --- | --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 fekvő, A1:L31, egy oldalra igazítva |
| `base_Cpk_configurable_target_EN.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 fekvő, A1:L31, egy oldalra igazítva |
| `base_Cpk_configurable_target_HU.xlsx` | A4 fekvő, A1:L31 | A4 fekvő, A1:L31, egy oldalra igazítva |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 álló, 85%, 8 nyomtatási terület |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 álló, 85%, 8 nyomtatási terület |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 álló, 85%, 9 nyomtatási terület |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Nincs külön mentett nyomtatási terület vagy A4-beállítás | A4 álló, 85%, 9 nyomtatási terület |

A Cpk adatlap nyomtatási területe az A–L oszlopokra és a tényleges eredménysorokra igazodik; a nyersadat-mátrix nem része ennek az alap nyomtatási területnek. A négy R&R-fájlnévben szereplő `A4` a generátorral beállított grafikonlap-elrendezésre utal. A 8, illetve 9 nyomtatási terület tervezett oldalszám, nem garantált oldaltörés. A tényleges tördelés az Excel és a nyomtató beállításaitól függ. A legacy táblák és az összesítő nyomtatási képét külön ellenőrizd.

## 8. Tesztelés és az audit munkalapja

A [cpk_measurement_audit.py](cpk_measurement_audit.py) és az [rr_measurement_audit.py](rr_measurement_audit.py) a generált riporthoz tartozó elkülönített tesztelésre szolgál. Az audit eredményei, megjegyzései és szimulált adatai kizárólag a `SYNTHETIC TEST AUDIT` munkalapra kerülnek a külön `_SYNTHETIC_TEST_ONLY` jelölésű másolatban. A frissített audit nem helyez új cellajegyzeteket a fő munkalapokra, nem cseréli le az ottani méréseket, és nem módosítja az eredeti riport grafikonjait vagy képleteit.

A szimulált adat nem valós mérési bizonyíték. A tesztmásolatot ne használd termékfelszabadításhoz, vevői mérési jegyzőkönyvként vagy éles import alapjaként. A BASE fájlok és a kész riportok maradjanak elkülönítve.

## 9. Ellenőrzés éles használat előtt

- Ellenőrizd a kiválasztott sablon teljes elérési útját; ha a NAS nem érhető el, a helyi tartalék példány eltérő verziójú lehet.
- Nyisd meg az elkészült fájlt Excelben, számoltasd újra, és nézz meg egy megfelelő, egy nem megfelelő, egy hiányzó és egy nulla tűrésmezős mérést. Ellenőrizd az egyoldali tűrést is.
- A két konfigurálható Cpk és a két konfigurálható R&R változatnál módosítsd a célértéket egy elkülönített próbariportban. A célsávnak követnie kell a változást, de az eredeti mérésekből számolt statisztikáknak nem szabad ettől megváltozniuk.
- 50-nél több R&R-jellemzőnél ellenőrizd az 50. és 51. jellemzőt, valamint az utolsót: összesítő, nyersadat-színezés, grafikonválasztó, hivatkozások és aláírási blokk.
- 996-nál több Cpk-jellemzőnél ellenőrizd az utolsó négy új sor képleteit, színezését és a jellemzőválasztót. A 1000. jellemző az 1004. sorba kerül.
- Nézd át a CSV ellenőrző fájlokat, a nyomtatási képet és a mentést. Az Excelben nyitva lévő kimeneti fájl akadályozhatja a felülírást.

A helyi programverzió ellenőrzéséhez például:

```powershell
Select-String -Path .\cpkmain.py -Pattern 'MAX_CHARACTERISTICS','extend_report_capacity','select_template'
Select-String -Path .\rrmain.py -Pattern 'revision 4.1','resize_workbook','guard_legacy_results','PART_SLOT_NAME','strict-limits'
Select-String -Path .\rr_layout.py -Pattern 'resize_result_formatting','K8:K57','L8:L57'
```

A régi EXE nem frissül automatikusan a Python-forrás cseréjével. A módosított forrásokat és a hozzájuk tartozó modulokat együtt használd, az EXE-ket szükség esetén készítsd el újra.

**A felülvizsgálat alapja:** a 2026. december 17-én átadott hét XLSX-fájl belső szerkezete, képletei, feltételes formázása és betűstílusai, valamint a frissített `cpkmain.py`, `rrmain.py` és `rr_layout.py` forrása. A dokumentum megkülönbözteti a BASE fájlokban ténylegesen tárolt elrendezést a generáláskor hozzáadott bővítésektől és képletvédelmektől. Az útmutató elkészítésekor nem módosítottuk a sablonokat, nem ellenőriztük a távoli ZIP bináris tartalmát, és nem futtattunk új teljes Excel-/Windows EXE-tesztet.

# Gage R&R – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [Cpk](README_CPK.md) · [Kézikönyv](MANUAL.md)

## 1. Mit vizsgálunk?

A Gage R&R vizsgálat célja a mérőrendszer ingadozásának elkülönítése a vizsgált darabok tényleges különbségeitől. Az ismételhetőség (EV) az azonos operátor, darab és mérési eljárás mellett jelentkező eltérést, a reprodukálhatóság (AV) az operátorok közötti különbséget jellemzi. A PV a darabok közötti változékonyság becslése. A GRR az EV és AV együttes hatását fejezi ki.

Az R&R nem kalibrálás, nem önálló pontosságvizsgálat és nem gyártási Cpk-vizsgálat. A gyártás képességéhez külön, reprezentatív gyártási mintát használj. Az itt használt MSA4 módszer átlag–terjedelem alapú, nem ANOVA; külön operátor–darab kölcsönhatást nem becsül.

### Mérési terv

Mind a négy sablon 10 darab, 3 operátor, operátoronként 3 ismétlés adatait dolgozza fel. Egy jellemzőhöz 90 alapmérés és 10 kiegészítő hely tartozik.

| Mappa | Mérési kör | Excel-sor |
| --- | --- | --- |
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

Azonos darabsorszámhoz minden körben ugyanaz a fizikai darab tartozzon. A `04.dcl` például mindig a negyedik darab mérése legyen. A hiányzó helyet ne töltsd ki másik darab adatával. A 10. kör nem kerül be az MSA4/EMP alapvizsgálatba, de a 100 helyes nyers grafikon számításaiban szerepelhet.

## 2. A DCL-fájlok előkészítése és rendezése

A [Cpk útmutató](README_CPK.md#3-a-dcl-fájlok-előkészítése) és a [wide export útmutató](README_WIDE_EXPORT.md) ismerteti a konverziót és a DCL metaadatok ellenőrzését. Az optikai X/Y mezők szétválasztása után ellenőrizd a sorszámfüggő tűrésbeállításokat. A hiányzó műszaki határértékeket a jóváhagyott specifikációból pótold, ne a mért adatokból becsüld.

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --apply --backup --no-pause
```

### A mérési körök kialakítása

A [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) használatakor ellenőrizd a darabazonosítókat, a mérési naplót és az időforrást. Az időrend önmagában nem igazolja az operátorok hozzárendelését.

```powershell
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename
```

| Kapcsoló | Használat |
| --- | --- |
| `--root PATH` | A rendezendő DCL-ek mappája. |
| `--output PATH` | Új célmappa. |
| `--rr-layout` | Körönkénti elrendezés. |
| `--time-source auto` / `filename` / `header` | Időforrás kiválasztása. |
| `--time-source mtime` / `creation` | Fájlidő használata; másoláskor megváltozhat. |
| `--check` | Előnézet. |
| `--resolve` | Kérdések kezelése előnézetben. |
| `--no-pause` | Kilépési várakozás nélkül. |

A körönkénti rendezés kimenetében az `1`–`10` mappák a vizsgálati helyeket, az `extra` almappái a kizárt vagy többlet mérések archívumát tartalmazzák. A `rr_grouping_manifest.csv` és a `rr_exclusions.csv` segítségével ellenőrizd a hozzárendeléseket. Az `extra` archívum nem azonos a 10. mérési körrel; a riportgenerátor nem olvassa be. A `--legacy-product-layout` nem az alábbi generátor körönkénti bemenetét állítja elő.

## 3. Indítás és sablonválasztás

### Sablonváltozatok

| BASE fájl | Nyelv | Grafikon típusa |
| --- | --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Mért átlag ±3 mintaszórás |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Mért átlag ±3 mintaszórás |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Beállítható cél-Cpk sáv |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Beállítható cél-Cpk sáv |

Mindegyikben megtalálható a VALEO és QS9000 örökölt számítás, az MSA4 és az EMP. A cél-Cpk nem helyettesíti és nem módosítja az alap MSA4 R&R becslést. A generátor a kiválasztott BASE fájlból külön riportot ment.

```powershell
python -m pip install openpyxl
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

A `--check` a bemeneti ellenőrzésekhez használható; Excel-riportot nem készít és sablonválasztást nem kér. Normál futáskor a termék neve, azonosítója és a mérőeszköz neve a `RECAPITULAT!K1:K3` cellákba kerül, a dátum a `K4` cellába. A generált fájl `RR_<termék>.xlsx` néven a bemenet gyökérmappájában jelenik meg. Az azonos nevű korábbi riportot sikeres mentéskor lecserélheti; más nevű régi riportok megmaradhatnak.

### Hol keresi a program a sablont?

Közvetlen `--template PATH` nélkül a program a négy támogatott fájlnevet kínálja fel. A menü számmal választható, `Q` megszakítja. A keresés sorrendje a közös sablonmappa (vagy `--template-dir`), a program/EXE mappája, majd annak `templates/` almappája. A konkrét létező XLSX-útvonal elsőbbséget élvez. A `--root` a mérési könyvtárat jelöli, nem a sablonok helyét.

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Az `1`–`10` vagy `01`–`10` közvetlen körmappák szülőmappája. |
| `--template PATH` | Konkrét BASE fájl vagy támogatott sablonnév. |
| `--template-dir PATH` | Elsődleges sablonkeresési mappa. |
| `--tolerance-config PATH` | Tűrési JSON kiválasztása. |
| `--check` | Bemeneti ellenőrzés, CSV-k; nincs XLSX-generálás. |
| `--allow-incomplete` | Hiányzó helyek megtartása; hiányos alapvizsgálat csak előnézet. |
| `--strict-limits` | A felülvizsgálandó specifikációk blokkolják a riportmentést. |
| `--accept-inferred` | Korábbi futtatásokkal kompatibilis kapcsoló; `--strict-limits` mellett nem adható meg. |
| `--characteristic-mismatch ask` | Interaktív eltéréskezelés (alapértelmezés). |
| `--characteristic-mismatch include` | Érintett jellemző nyers adatainak megőrzése numerikus kiértékelés nélkül. |
| `--characteristic-mismatch skip` | Érintett jellemző kihagyása, pozíciója megmarad. |
| `--ignore-gravir-identifier` | Felismert GRAVIR azonosítók elkülönítése. |
| `--quiet` | Kevesebb diagnosztikai üzenet. |
| `--no-pause` | Kilépési kérdés nélkül. |
| `--help` | Súgó. |

### Mi történik, ha hiányzik egy mérés?

Egy körben legfeljebb tíz DCL lehet. Az alapértelmezés teljes, 100 helyes bemenetet vár. `--allow-incomplete` esetén a számozott fájlok eredeti darabpozíciója megmarad. Régi, nem sorszámozott fájlnevek esetén csak teljes kör használható, rendezett fájlsorrendben; a kétféle elnevezést ne keverd. Egy körhöz ne legyen egyszerre `1` és `01` nevű mappa. A generátor nem keres rekurzívan a körökön belül.

A hiányos 90 alapmérés nem alkalmas teljes R&R kiértékelésre. Ha csak az EXTRA kör hiányos, a 90 alapmérésből számított eredmény ettől még értékelhető lehet. A 100 helyet használó grafikon és diagnosztika esetében a rendelkezésre álló adatok körét külön ellenőrizd.

### Nulla szélességű és hiányzó tűrések

A tűrésmező szélessége $TW=USL-LSL$. Nulla szélességből nem számolható értelmes tűrésarány. A generátor alapból figyelmeztetéssel megtartja az adatot, míg a `--strict-limits` felülvizsgálandó specifikációnál leáll. A `--accept-inferred` nem jelent tűrésjóváhagyást és nem ír át határértéket.

A modern R&R tűrésarányhoz használható külön jóváhagyott pozitív szélesség a 288. sorban; ez nem cseréli le az LSL/USL műszaki határokat. Egyoldali határnál a meglévő specifikáció alapján ellenőrizhető az adat, de kétoldali szélesség csak két rendezett, különböző határból képezhető. A tűréstől független MSA4/EMP eredmények ettől még használhatók, ha a bemenet teljes.

### PyCharm és Windows-parancsikon

PyCharm Run → Edit Configurations → Parameters mező, például:

```text
--root "C:\Measurements\RR\rr_rounds" --allow-incomplete --check
```

Windows parancsikon Cél mezőjében az EXE után add meg a kapcsolókat:

```text
"C:\Ezmiez\randr_builder.exe" --root "C:\Measurements\RR\rr_rounds"
```

### EXE készítése Windows alatt

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\randr_builder.exe --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

A fordításhoz a `rr_layout.py` és a `tolerance_policy.py` legyen elérhető. A JSON és BASE XLSX külső fájlként használható. A friss Python-forrás nem módosítja a korábban elkészített EXE-t. A generátor kilépési kódja 0 normál befejezés, 1 feldolgozási hiba, 2 hibás parancssori argumentum. A szándékos megszakítás nem igazolja, hogy új riport készült.

## 4. Hogyan kerülnek az adatok az Excelbe?

A [rrmain.py](rrmain.py) a DCL ellenőrzés, tűrésszámítás és felülvizsgálati döntések után a [rr_layout.py](rr_layout.py) segítségével méretezi az egyetlen munkafüzetet. Az alapadatok és egységek beírása mellett frissíti a képlethivatkozásokat, a választót és a nyomtatási elrendezést; az Excel számolja újra a riport képleteit. A generátor nem végez feltételes formázási műveletet.

| Függvény | Feladata |
| --- | --- |
| `check_count()` | Excel oszlopkorlát ellenőrzése. |
| `resize_workbook()` | Munkalapok és számítási blokkok méretezése. |
| `legacy_resize()` / `shifted_formula()` | Legacy blokkok és hivatkozások igazítása. |
| `recap_resize()` | Összesítő és aláírási rész igazítása. |
| `configure_selector()` | Jellemzőválasztó és segédtáblák frissítése. |

A sablon kiinduló elrendezése 50 jellemző (F:BC). Az Excel oszlopkorlátjából adódó elméleti számítási határ 16 379, nem garantált gyakorlati kapacitás. A feltételes formázás rövidebb tartományainak előre beállított lefedettsége 1000 jellemző.

| Jellemzőszám | Mérési oszlopok | Összesítő adatsorok |
| ---: | --- | --- |
| 1 | F | 8 |
| 50 | F:BC | 8–57 |
| 51 | F:BD | 8–58 |
| 74 | F:CA | 8–81 |
| 105 | F:DF | 8–112 |
| 450 | F:QM | 8–457 |
| 860 | F:AGG | 8–867 |
| 1000 | F:ALQ | 8–1007 |

A CAPA VALEO jellemzőnként 40, a CAPA QS9000 20 soros blokkokat használ. Az összesítő az N jellemzőt a 8–(7+N). sorokban tartja. A `GRAPHIQUES MSA!B3` választó sorszámmal különbözteti meg a jellemzőket, így azonos név esetén is a megfelelő oszlop választható. A kiválasztó segédlistája `R5:R(4+N)`. A már generált riportot ne használd BASE sablonként.

### Feltételes formázás – kizárólag az Excelben

A szabályok létrehozása, törlése, módosítása, alkalmazási tartománya, prioritása és színe a BASE munkafüzet része. Sem a `rrmain.py`, sem a `rr_layout.py` nem méretezi át vagy hozza létre ezeket. A normál cellastílusok másolása nem feltételes formázás. Az audit numerikus adatokból dolgozik, a színek nem változtatják meg az auditküszöböket.

A négy frissített sablonban az alábbi tartományok állandóak, függetlenül a riport aktuális jellemzőszámától:

| Munkalap | Korábbi BASE | Frissített BASE |
| --- | --- | --- |
| FICHIER DE MESU | `F5:BC104` | `F5:ALQ104` |
| RECAPITULAT | `K8:K57` | `K8:K1007` |
| RECAPITULAT | `L8:L57` | `L8:L1007` |
| CAPA VALEO | `D30:D1990` | `D30:D39990` |
| CAPA VALEO | `F30:F1990` | `F30:F39990` |
| CAPA VALEO | `D13:M39985` | Változatlan |
| CAPA QS9000 | `I7:I987` | `I7:I19987` |

Az XFD oszlopig terjedő MSA4/EMP szabályok és a grafikonlap meglévő szabályai megmaradtak. A tartomány nem jelent minden cellára új szabályt: a meglévő képletek és a szabályok feltételei változatlanok. 1000 jellemző felett a lefedettséget az Excelben külön ellenőrizd. Az Excel Kezdőlap → Feltételes formázás → Szabályok kezelése ablakában a megfelelő munkalap BASE szabályait módosítsd; a generátorba ne építs vissza színszabályokat.

### A négy R&R-sablon közös felépítése

| Munkalap | Tartalom |
| --- | --- |
| `CAPA VALEO` | Örökölt VALEO eredmények. |
| `CAPA QS9000` | Örökölt QS9000 eredmények. |
| `RECAPITULAT` | Összesítő és riportfejléc. |
| `FICHIER DE MESU` | Nyers adatok, MSA4/EMP, konstansok. |
| `GRAPHIQUES MSA` | Kiválasztott jellemző és grafikonok. |

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU` F-től, 1–4. sor | Név, LSL, USL, mértékegység. |
| 5–94 / 95–104 | Alapmérés / EXTRA. |
| 111–158 | MSA4 eredmények. |
| 160–189 / 191–220 | Alcsoportátlagok / terjedelmek. |
| 222–231 | Darabátlagok. |
| 233–245 | Számítási konstansok és mérési terv. |
| 256–259 | Nyers átlag, mintaszórás, grafikonhatárok. |
| 264–275 | Célértékes sablon további mutatói. |
| 281–328 | EMP beállítások és eredmények. |
| `RECAPITULAT` M8-tól | Jellemző sorszáma. |
| `GRAPHIQUES MSA!B3` | Jellemzőválasztó. |
| `GRAPHIQUES MSA!B2` | Cél-Cpk (csak konfigurálható sablon). |

### Eltérő vagy hibás jellemzőadatok

A DCL jellemzőszámának, sorrendjének és nevének egyeznie kell. Ütköző mértékegység numerikus jellemzőknél nem kezelhető automatikus átváltással. A névleges érték vagy tűrésadat eltérésénél, illetve hibás specifikációnál a generátor jellemzőnként kér döntést.

| Válasz | Hatás |
| --- | --- |
| `Y` / `I` | Megőrzés a `RR NONMEASUREMENT` lapon, numerikus kiértékelés nélkül. |
| `S` / Enter | Kihagyás; a jellemző oszlophelye megmarad. |
| `N` | Megszakítás, nincs új riport. |

Az `include` és `skip` kapcsolóérték előre megadott döntés. Interaktív bemenet hiányában az `ask` mód nem jelent automatikus jóváhagyást. A `--ignore-gravir-identifier` a felismert alfanumerikus, 0/0 határú GRAVIR azonosítók kezelésére szolgál, nem általános eltérésfelülírás. A felülvizsgálat nyoma a `rr_mismatch_audit.csv` fájlban marad. A generátor nem alakítja a szöveges megfigyeléseket nulla méréssé. A jellemzőspecifikus 288., 320. és 324. sor bemenetei új riport létrehozásakor törlődnek; a közös konstansok megmaradnak.

## 5. Mit jelentenek a számított értékek?

### A régi és az MSA4 számítások

Legyen $\bar R$ a 30 darab–operátor alcsoport terjedelmének átlaga, $X_{diff}$ az operátorátlagok terjedelme, $R_p$ a tíz darabátlag terjedelme. Az alcsoport a három ismétlésből áll.

| Mutató | Legacy (5,15σ szélesség) | MSA4 (szórásbecslés) |
| --- | --- | --- |
| EV | $3{,}05\bar R$ | $0{,}5908\bar R$ |
| AV | $\sqrt{\max(0,(2{,}70X_{diff})^2-EV^2/30)}$ | $\sqrt{\max(0,(0{,}5231X_{diff})^2-EV^2/30)}$ |
| PV | $1{,}62 R_p$ | $0{,}3146 R_p$ |
| GRR | $\sqrt{EV^2+AV^2}$ | $\sqrt{EV^2+AV^2}$ |
| TV | $\sqrt{GRR^2+PV^2}$ | $\sqrt{GRR^2+PV^2}$ |
| GRR tűrésarány | $100\,GRR/TW$ | $100\cdot6GRR/TW$ |
| GRR study % | Külön származtatható | $100\,GRR/TV$ |
| GRR contribution % | Külön értelmezés | $100\,GRR^2/TV^2$ |
| NDC | – | $\max(1,\lfloor1{,}41 PV/GRR\rfloor)$, ha GRR > 0 |

A legacy szélességi mutatók és az MSA4 szórásbecslései nem azonos mértékűek. Azonos szórásnál a 6σ és 5,15σ szélességi szorzók aránya körülbelül 1,165; a kerekített konstansok miatt a konkrét eredmény eltérhet. A negatív AV varianciabecslés nullára korlátozása nem azonos a negatív Cpk elnyomásával.

### Hogyan értékeld az eredményt?

| Első jellemző cellája | Mutató |
| --- | --- |
| F127:F131 | EV, AV, GRR, PV, TV |
| F134 | GRR study % |
| F138 | GRR tolerance % |
| F142 | GRR contribution % |
| F144 | NDC |
| F145 / F158 | Tűrésarány / study-arány szerinti minősítés |

| Sablon szerinti GRR | Minősítés |
| --- | --- |
| < 10% | ALKALMAS / CAPABLE |
| 10% ≤ GRR < 30% | FELÜLVIZSGÁLANDÓ / REVIEW REQUIRED |
| ≥ 30% | NEM ALKALMAS / NOT CAPABLE |

A két GRR százalék külön követelményt mér: szűk darabvariáció esetén a study % magas lehet alacsony tolerance % mellett is. Az NDC általános célja legalább 5. Ellenőrizd külön a terjedelemgrafikont, az operátorhatásokat és a megkülönböztethetőséget. A sablon minősítése és az audit szigorúbb jelzése eltérhet; a jóváhagyott követelmény alapján kell dönteni.

A generátor a legacy tűrésarány képleteit teljes, nem konstans 90 numerikus alapmérésre és rendezett pozitív tűrésmezőre korlátozza. A modern tűrésarányhoz jóváhagyott pozitív szélesség is megadható a 288. sorban. A `NO VARIATION` / `NINCS VARIÁCIÓ` nem automatikus alkalmasság: TV = 0 esetén a study %, GRR = 0 esetén a véges NDC nem értelmezhető. A modern alapvizsgálat hiányos mérésnél nem tekinthető teljesnek.

### Színezés a riportban

| Tipikus harmonizált szín | Nyers adat | R&R minősítés |
| --- | --- | --- |
| Zöld `#E2F0D9` | Érvényes specifikáción belül | Kedvező |
| Sárga `#FFF2CC` | Célsáv vagy figyelmeztető jelzés, ahol van | Felülvizsgálandó |
| Piros `#FFC7CE` | Érvényes határon kívül | Kedvezőtlen |
| Szürke `#E7E6E6` | Nem értékelhető vagy hiányzó adat/specifikáció, szabálytól függően | Nem értékelhető |

A konkrét színt a BASE szabálya dönti el. Egyoldali specifikáció esetén a rendelkezésre álló határ alkalmazható, azonos vagy fordított kétoldali határnál a tűrésalapú kiértékelést felül kell vizsgálni. A színt ne használd a mérőrendszer jóváhagyásának egyetlen feltételeként.

## 6. EMP, grafikonok és cél-Cpk

### Beállítások mind a négy R&R-sablonban

| Hely (`FICHIER DE MESU`) | Jelentés | Alapérték |
| --- | --- | --- |
| D281 | Szabályozási határok módszere: `A2/D3/D4` vagy `3 sigma` | `A2/D3/D4` |
| D282 | EMP H | 2,38 |
| D283 | A2 | 1,02 |
| D284 | D4 | 2,57 |
| D285 | Minimális Xbar határon kívüli arány (megkülönböztethetőség) | 50% |
| D286 | NDC szorzó | 1,41 |
| 288. sor | Jóváhagyott tűrésmező-szélesség | Üres |
| 320. sor | Műszerfelbontás | Üres |
| 324. sor | Független termékminta mintaszórása | Üres |

A D281 új, általános statisztikai megnevezése nem változtatja meg a számítási módszert. A három ismétléshez tartozó D3 = 0. Az audit a korábbi módszerjelöléssel készült eredeti riportokat is elfogadja; az új sablonok már az `A2/D3/D4` megnevezést használják. A konstansokat és a jellemzőspecifikus bemeneteket ellenőrzött, indokolt értékekkel állítsd be.

### Átlag- és terjedelemgrafikonok

Az `A2/D3/D4` módszer határai (146–149. sor):

$$LCL_{\bar X}=\bar{\bar X}-A_2\bar R,\quad UCL_{\bar X}=\bar{\bar X}+A_2\bar R$$

$$LCL_R=0,\quad UCL_R=D_4\bar R$$

A `3 sigma` módszer három ismétlésnél, $d_3=0{,}8884$ mellett:

$$LCL_{\bar X}=\bar{\bar X}-3EV/\sqrt{3},\quad UCL_{\bar X}=\bar{\bar X}+3EV/\sqrt{3}$$

$$LCL_R=\max(0,\bar R-3d_3EV),\quad UCL_R=\bar R+3d_3EV$$

A terjedelemhatárt átlépő alcsoportot ismételhetőségi jelzésként vizsgáld. Az Xbar határokon kívüli pontok nagyobb aránya viszont az R&R-ben kedvező darabmegkülönböztetést is jelezhet: ne alkalmazd rá automatikusan a gyártási SPC értelmezést.

### EMP – a mérőrendszer további vizsgálata

Az EMP 90 alapméréssel dolgozik. Az ismételt mérés szórásbecslése és varianciája:

$$\sigma_e=\bar R/d_2,\quad V_e=\sigma_e^2,\quad d_2=1{,}693$$

Az operátorátlagok határpárja:

$$\bar{\bar X}\pm H\sigma_e/\sqrt{30}$$

Az operátoronkénti átlagos terjedelmek felső határa $\bar R+Hd_3\sigma_e/\sqrt{10}$, alsó határa $\max(0,\bar R-Hd_3\sigma_e/\sqrt{10})$.

A darabátlagok mintaszórását $S_m$ jelölve, a kilenc mérés/darab korrekciójával:

$$V_{obs}=S_m^2+\frac{8}{9}V_e,\quad V_{true}=\max(0,V_{obs}-V_e)$$

Pozitív, független termékminta szórás megadása esetén a megadott érték négyzete adja a felhasznált megfigyelt termékvarianciát. A DR és SICC:

$$DR=\sqrt{\max(0,2V_{obs}/V_e-1)},\qquad SICC=1-V_e/V_{obs}$$

A DR pozitív $V_e$, a SICC pozitív $V_{obs}$ mellett számítható. Negatív SICC külön diagnosztikai jel; a DR gyök alatti negatív becslést a sablon nullára korlátozza. A DR és SICC nem önálló alkalmassági bizonyíték. Az operátorátlagok eltérése relatív bias jelzés, nem etalonhoz mért pontosság.

Pozitív műszerfelbontással ($q$, 320. sor) az effektív döntési lépésköz $\Delta=\max(q,1{,}34\sigma_e)$ (322. sor). A 321. sorban lévő $1{,}34\sigma_e$ nem műszaki tűrés.

### 6σ grafikon – a mért szórás alapján

A két fix 6σ változat a 100 mérési hely numerikus adatainak $\bar x_{raw}$ átlagából és $s_{raw}$ mintaszórásából képezi a nyers grafikon sávját:

$$\bar x_{raw}\pm3s_{raw}$$

A sáv a megfigyelt ingadozást mutatja, nem a specifikációt. A 90 alapméréses MSA4/EMP ettől független.

### Beállítható cél-Cpk – a kívánt képesség alapján

A két konfigurálható változatban a `GRAPHIQUES MSA!B2` pozitív célértéke $T$ (alapból 1,67); a `FICHIER DE MESU!D264` veszi át. Kétoldali határnál az átlaghoz közelebbi határ előjeles távolsága:

$$d=\min(\bar x-LSL,USL-\bar x),\qquad s_{max}=d/(3T)$$

Egyoldali határ esetén az adott távolságot használja. A célsáv csak pozitív $d$ és $T$ mellett értelmezhető. A nyers sáv $\bar x_{raw}\pm3s_{max,raw}$. A 266. sor összevont Cpk-jellegű mutatója $d_{raw}/(3s_{raw})$, pozitív mintaszórás mellett; a negatív értéket nem kell nullára állítani. A 267. sor a cél szerinti értékelés, a 268. sor a célsávon kívüli nyers pontok száma. A tényleges nyers szóráshatárok a 274–275. sorban maradnak.

A 90 alapmérés főátlagához tartozó megengedett szórás a 269. sorban található. Az alcsoport- és operátorátlag-célsávok (270–273. sor):

$$\bar{\bar X}\pm3s_{max,study}/\sqrt{3},\qquad \bar{\bar X}\pm3s_{max,study}/\sqrt{30}$$

A célértékes sávok nem statisztikai szabályozási határok. Az összevont R&R mintából számított mutató nem gyártási képességvizsgálat. A cél-Cpk nem írja felül az EMP, NDC vagy GRR követelményeket.

## 7. Tűréshatárok, elkészült fájlok és nyomtatás

A [Cpk tűrési fejezet](README_CPK.md#6-hogyan-számolja-a-program-a-tűréshatárokat) mutatja be a közös [tolerance_policy.py](tolerance_policy.py) működését. A `--tolerance-config` elsőbbséget élvez; nélküle a bemenet gyökérmappájában, majd a program mappájában lévő `tolerance_config.json` használható, végül a beépített alapértelmezés. A relatív vagy abszolút tűrésértelmezést a teszter metaadataival és dokumentációjával egyeztesd.

| Fájl | Funkció |
| --- | --- |
| `RR_<termék>.xlsx` | Generált riport. |
| `rr_sources.csv` | Forrásfájl, kör és Excel-sor megfeleltetése. |
| `rr_limit_audit.csv` | Nyers és számított határok, felülvizsgálati jelzések. |
| `rr_mismatch_audit.csv` | Eltérések és felhasználói döntések. |
| `rr_gravir_audit.csv` | GRAVIR eltérések naplója, megfelelő kapcsolóval. |
| `rr_characteristic_audit.csv` | Jellemzők importállapota, oszlopindexe, teljessége. |
| `merged.txt` | 100 helyes nyers adatok. |
| `limits.txt` | Tűrésadatok. |
| `output_multi_col.txt` | Körönkénti köztes adattábla. |

| `import_status` | Jelentés |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Nem numerikusan értékelt jellemző. |
| `INCLUDED_RAW_ONLY` | Csak nyers adatok megtartása eltérés után. |
| `SKIPPED_BY_REVIEW` | Jellemző kihagyva. |
| `INCOMPLETE_OR_NONNUMERIC` | Az alapmérés nem teljes numerikus bemenet. |
| `REVIEW_LIMITS` | Határérték-felülvizsgálat szükséges. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Numerikus, de nincs kétoldali tűrés. |
| `NUMERIC_CANDIDATE` | Numerikusan értékelhető jelölt, nem jóváhagyás. |

A `core_status` és `supplementary_status` elkülöníti az alap- és kiegészítő méréseket. A megszakított vagy hibás futás után régi XLSX maradhat új CSV-k mellett. Ellenőrizd a fájlidőket, a befejezési üzenetet és a futás eredményét. Mentési hibánál ellenőrizd a jogosultságot és azt, hogy Excelben nincs-e megnyitva a célfájl.

### Nyomtatási beállítások

A `rrmain.py` a `GRAPHIQUES MSA` munkalap A4 álló tájolását és 85%-os méretezését állítja be. A két fix sablonhoz 8, a két konfigurálhatóhoz 9 nyomtatási terület tartozik. Ez területszám, nem garantált oldalszám. Újraszámolás után a B3 választót és a nyomtatási képet is ellenőrizd.

## 8. Riportellenőrzés és intézkedési terv

Az új [rr_measurement_audit.py](rr_measurement_audit.py) csak olvassa az eredeti XLSX riportot. A négy sablontípushoz a nyers mérési értékekből számítja újra a mutatókat; a rendelkezésre álló numerikus Excel-cache értékeket összehasonlítja, és az eltérést külön jelzi. Az audit nem Excel-formázó, nem mérési adatjavító és nem szintetikus R&R adatgenerátor. Python 3.10+ és `openpyxl` szükséges.

### Futtatás

```powershell
# Interaktív audit és intézkedési terv
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx"
# Mappa, kérdések nélkül
python .\rr_measurement_audit.py "C:\Measurements\RR" --non-interactive
# Fájllista, írás nélkül
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
# Egyedi auditküszöbök és külön kimenet
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx" --max-rr 10 --min-ndc 5 --output-dir "C:\Measurements\Audit"
```

| Kapcsoló | Hatás |
| --- | --- |
| `input` | XLSX riport vagy mappa; alapból az aktuális munkamappa. |
| `--output-dir PATH` | CSV-k célmappája; alapból a riport saját mappája. |
| `--list-only` | Csak a találatok listája. |
| `--non-interactive` | Teljes audit és jelzéslista, kérdések és intézkedési terv nélkül. |
| `--max-rr N` | Szigorú felső százalékos küszöb; alapból 10. |
| `--min-ndc N` | Minimális NDC; alapból 5. |
| `--min-dr N` | Opcionális jóváhagyott DR alsó küszöb. |
| `--min-sicc N` | Opcionális jóváhagyott SICC alsó küszöb. |
| `--help` | Súgó. |

Mappás kereséskor a program rekurzívan keresi az R&R névjelölésű XLSX fájlokat, kizárja a BASE, ideiglenes, stage és szintetikus tesztfájlokat. A mérési munkalapon az F oszloptól minden nem üres nevű jellemzőt vizsgál. Ellenőrzi a mérési tervet és konstansokat; a képletből származó megfigyelést nem fogadja el eredeti numerikus mérésként. A korábbi szintetikus R&R tesztkapcsolók (`--seed`, `--default-target`) nem részei ennek a változatnak.

### Mutatónkénti auditkritériumok

Az audit minden számított mutatót a saját sorában közöl. Az alábbi értékek alapbeállítások, nem új kötelező ügyfél- vagy szabványkövetelmények.

| Mutató vagy feltétel | Alap auditkritérium |
| --- | --- |
| EV, AV, GRR study % | < 10% |
| EV, AV, GRR tolerance % | < 10%, ha értelmezhető |
| EV, AV, GRR contribution % | < 1%; `--max-rr` négyzete / 100 |
| Legacy QS9000 EV, AV, GRR tolerance % | < 10%, ha értelmezhető |
| NDC | ≥ 5 |
| GRR sablonminősítés (145., 158. sor) | Külön 10%/30%-os kategóriák; nem változik `--max-rr` hatására |
| Alcsoportterjedelmek UCL/LCL jelzései | 0 határátlépés |
| Xbar határon kívüli alcsoportátlagok aránya | Legalább D285 (alapból 50%) |
| Alapmérések specifikáción kívüli darabszáma | 0, ha van értelmezhető határ |
| EMP relatív operátor-bias / terjedelem jelzés | 0 jelzés |
| EMP darabmegkülönböztetés | D285 szerinti megfelelő arány |
| DR / SICC | Diagnosztika vagy megadott opcionális küszöb |
| Összevont nyers képességmutató | Konfigurálható sablonnál legalább B2 célérték (diagnosztikai jelleg) |
| Nyers grafikon és célátlag-sávok | A határátlépések külön jelzése, ha számíthatók |
| Alapmérések teljessége | 90 véges, numerikus, nem képletből származó mérés |
| `_NA` jelölés | Alkalmazhatóság ellenőrzése, nem automatikus kizárás |
| Mentett numerikus eredmény | Egyezés az újraszámolt mutatóval, ha van összehasonlítható cache |

A PV, a köztes becslések, határértékek és önálló jóváhagyási küszöb nélküli további mutatók információként szerepelnek. A szigorú auditküszöb és a sablon felülvizsgálandó kategóriája külön eredmény: egy 12%-os GRR lehet auditjelzés és ugyanakkor sablon szerinti felülvizsgálandó érték. A jelzések átfednek, ezért a jelzésszám nem azonos az érintett jellemzők számával.

| Státusz | Jelentés |
| --- | --- |
| `PASS` | A konkrét auditkritériumnak megfelel. |
| `FLAG` | A konkrét kritériumtól eltér. |
| `REVIEW` | Felülvizsgálat szükséges. |
| `UNDEFINED` | A mutató nem számítható vagy nincs értelmezhető eredmény. |
| `INFO` | Tájékoztató mutató, nem önálló elfogadási kritérium. |
| `N/A` | Nem alkalmazható vagy nem áll rendelkezésre a mutató. |

### Kimenetek és felhasználói döntések

| CSV | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Minden értékelt mutató, jellemző, oszlop, cellahivatkozás, érték, kritérium, státusz, javaslat és cache-ellenőrzés. |
| `<riport>_FLAGS.csv` | `FLAG`, `REVIEW` és `UNDEFINED` sorok. |
| `<riport>_ACTION_PLAN.csv` | Interaktív felülvizsgálat során kiválasztott intézkedések. |

A teljes audit és a jelzéslista a kérdések előtt elkészül. Létező teljes audit vagy intézkedési terv esetén a program időalapú utótaggal külön fájlnevet képez. Az `--non-interactive` nem hoz létre intézkedési tervet.

| Jellemzőnkénti kérdés | Eredmény |
| --- | --- |
| `a` | Az adott jellemző összes javaslatának felvétele a tervbe. |
| `s` | Az összes javaslat elhalasztása. |
| Enter | Mutatónkénti áttekintés. |
| `q` | Az adott riport kérdéseinek lezárása. |

Az egyedi kérdésben Enter a javasolt intézkedés elfogadása, `s` halasztás, `c` saját intézkedés rögzítése, `q` a kérdések lezárása. A döntés `PLANNED` vagy `DEFERRED` lehet. A már rögzített döntések megmaradnak; a lezárás után nem áttekintett jelzésekről nem született döntés. A terv felvétele nem a mérőrendszer jóváhagyása és nem jelenti az intézkedés elvégzését.

### Mit kell kivizsgálni?

| Jelzés | Lehetséges intézkedési irány |
| --- | --- |
| Magas EV, terjedelemjelzés | Felbontás, kontaktus, befogás, környezet és ismétlési eljárás ellenőrzése. |
| Magas AV, EMP operátorjelzés | Beállítások és operátori eljárások összehangolása, képzés, ismételt vizsgálat. |
| Magas GRR study %, alacsony NDC | A mérőrendszer és a reprezentatív darabválasztás együttes ellenőrzése. |
| Magas tolerance % | Műszeralkalmasság és a jóváhagyott tűrésadat ellenőrzése. |
| Specifikáción kívüli eredmény | Egység, specifikáció, eredeti mérés és termékmegfelelőség kivizsgálása. |
| `_NA`, konstans vagy hiányos adat | Alkalmazhatóság, műszerjelölés, forrásadat, felbontás és mérési teljesség ellenőrzése. |
| Excel-cache eltérés | Újraszámolás, képlet és cellaleképezés ellenőrzése. |

A `MISSING_OR_NONNUMERIC` cache-státusz nem bizonyított képlethiba. Nyisd meg az eredeti riportot Excelben, számold újra és mentsd, majd szükség esetén ismételd meg az auditot. A cache-összehasonlítás csak a program által összevetett numerikus mutatókra vonatkozik. A legacy és modern eredmények eltérő számítási alapját, valamint az érvénytelen specifikációk esetén a riport képletvédelmét külön ellenőrizd.

> [!IMPORTANT]
> Az audit nem változtatja meg az eredeti mért értékeket, a képleteket, a tűréshatárokat, a feltételes formázást vagy a munkafüzetet. A statisztikai eltérés kivizsgálási jelzés. A korrekciót a mérési folyamaton végezd, majd szükség esetén új, valódi mérésekkel igazold. A Cpk külön szintetikus szoftvertesztje nem azonos ezzel az R&R intézkedési tervvel.

## 9. A program verziója és az ellenőrzés határai

A dokumentáció a frissített Rev. 4.1 R&R generátorokra, a négy új BASE sablonra és az új, mutatónkénti `rr_measurement_audit.py` változatra vonatkozik. A generátorokat és a sablonokat együtt telepítsd. Az elavult BASE fájlok rövidebb formázási tartományait az új Python nem fogja kiterjeszteni.

Éles használat előtt ellenőrizd:

- A telepített program és BASE fájlok egyező változatát, valamint a `--help` kimenetét.
- A teljes DCL importot, a tűréseket és a jellemzők helyes pozícióját.
- Az Excel újraszámolását, a B3 jellemzőválasztót, különösen az 50. és 100. jellemző után.
- A BASE feltételes formázási tartományokat és a tényleges Excel-megjelenítést 1000 jellemzőig, valamint a nyomtatási képet.
- Az audit eredményeit, a hiányzó cache-eket, a megadott célértékeket és az intézkedési tervet.
- A Windows EXE-t a felhasználás környezetében; nagy riportnál a memóriaigényt és futási időt is.

A dokumentált tartományok nem helyettesítik a teljes Excel/DCL integrációs tesztet. Az audit nem automatikus MSA jóváhagyás.

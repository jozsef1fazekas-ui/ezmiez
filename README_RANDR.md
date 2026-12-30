# R&R 101 – ugyanaz a panel, ugyanaz a teszter, akkor mitől más?

**Ezmiez rev1.1** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Fogj egy panelt, tedd be, mérd meg, vedd ki. Még kétszer ugyanezt. A „vedd ki” részt ne spórold meg, ha a befogást is vizsgáljátok. Ha csak háromszor megnyomod a Startot, az életben nem fog kiderülni, hogy harmadszorra már ferdén állna benne a panel. Ha nálad is ugrál az érték, először az érintkezést, a befogást meg a műszert nézd meg. Ez az ismételhetőség, az Excelben **EV**.

Most add oda a kollégádnak is. Nálad háromszor ugyanannyi, nála háromszor ugyanannyi, csak nála mindig több. Na, ilyenkor érdemes megnézni, ki hogy rakja be a panelt. Itt jön képbe a reprodukálhatóság, az **AV**.

## Hol kezdjem az ablakban?

- Már szétpakoltad a köröket? **RIPORT KÉSZÍTÉSE → R&R → Mért adatok → + Csoportosított DCL**. Azt a mappát add meg, amelyikben mind a tíz almappa benne van.
- Kész a riport? **AUDIT → R&R → Excel hozzáadása**. Az **Intézkedési terv áttekintése** alatt az EV-re és az AV-ra külön is válaszolhatsz.
- Csak egy teszteres CSV-d van? **RIPORT KÉSZÍTÉSE → R&R → CSV-próba**. Ilyenkor a program az egész mérési sorozatot előállítja a próbához. Ebből nem derül ki, mennyire jól mér a gép.

Riportkészítéskor a fejlécbe a termék neve, a termékazonosító és a mérőeszköz neve kell. Ha beírod, hogy `0000123`, a két összesítőn is a nullákkal együtt keresd.

## Megvan a száz .dcl, de kettőt felcseréltek. Kezdhetem elölről?

A **DCL-fájlok** gombbal jelöld ki az egy vizsgálathoz tartozó száz fájlt. Több mappából is összeszedheted őket. Indításkor kapsz egy táblát. Balra a tíz darab, fent az A1, A2, A3, B1, B2, B3, C1, C2, C3 és az EXTRA. Mutass rá egy mezőre, alul látod a fájl nevét és a helyét.

Mondjuk a negyedik panelnél B1 és B2 fordítva van. Fogd meg az egyik fájlt, húzd rá a másikra, engedd el. Helyet cserélnek. Mind a tíz panelnél fordítva van? Akkor fent a **B1** feliratot húzd a **B2**-re. Balra a sorszámokkal két teljes sort cserélhetsz. **Visszavonás** vagy Ctrl+Z egy lépést megy vissza. **Alaphelyzet** visszarakja a kezdő sorrendet.

A program az azonosító és az idő alapján ajánl sorrendet. A számozott mappákat a meglévő kiosztással nyitja meg. Ha nincs megbízható idő vagy gyári szám, a mérési napló alapján oszd be a fájlokat. A mérőt az időbélyegből nem lehet kitalálni. Két ismert gyári szám nem kerülhet egy sorba, és ugyanaz a gyári szám sem szerepelhet két sorban.

Ellenőrizd a sorrendet, pipáld be az igazolást, aztán **Kiosztás jóváhagyása**. Az eredeti fájlok a helyükön maradnak. Az `rr_rounds/rr_grouping_manifest.csv` megmutatja, melyik fájlból lett például az `5/04.dcl`. Ez B második köre, a negyedik panel. Az Excel sorát az `rr_sources.csv`-ben találod.

## Tíz darabom van. Hogy lesz ebből száz fájl?

A megméri mind a tízet, aztán még kétszer végigmegy rajtuk. B és C ugyanígy. Három ember × három kör × tíz darab = 90 mérés. A mi bázisunkban van még egy tízes kör, az **EXTRA**. Így jön ki a száz.

**FIGYELEM!** B második mappájában kilenc .dcl van. Az EXTRA-ban pont akad még tíz, egyet áthúzunk, és kész? A darabszám stimmelni fog, csak éppen fogalmad sem lesz róla, mit mivel hasonlítasz össze. Keresd meg, melyik gyári szám hiányzik B második köréből, és nézd meg a mérési naplót.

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

Nézd meg a negyedik darab azonosítóját mind a tíz mappában. Ha az egyikben a másik panelt találod, a program attól még vígan kiszámolhat mindent. Ismételd meg a többi kilenccel is.

A már rendezett mappákat nyugodtan hagyd úgy, ahogy vannak. A `01.dcl`–`10.dcl` neveknél a program hiányos körben is tudja, melyik hely maradt üres. A régi háromjegyű neveket teljes körben fájlnév szerint rendezi. Az azonosítókat ilyenkor különösen fontos összevetni.

## Először csak ellenőrizd

```powershell
python -m pip install openpyxl
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
```

Ha rendben van a sorrend, válassz a menüből, vagy add meg közvetlenül a sablont. Az alábbi két sor közül elég az egyik.

```powershell
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

| BASE fájl | Nyelv | Grafikon típusa |
| --- | --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Mért átlag ±3 mintaszórás |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Mért átlag ±3 mintaszórás |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Beállítható cél-Cpk sáv |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Beállítható cél-Cpk sáv |

## Kétszer van benne a RECAPITULAT. Melyiket nézzem?

Nyisd meg a `RECAPITULAT` fület, keresd meg a C143-at, aztán ugyanott nézd meg a `RECAPITULAT MSA4` lapon is. Szándékosan ugyanúgy néznek ki. Ha egy régi riporttal hasonlítod össze, az elsőn találod az 5,15σ-s számítást. Ha MSA4 kell, a másodikon van a 6σ-s. A két százaléknak nem kell egyeznie.

A tízdarabos mérésnél a C143-ra **19,98%** jött ki a régi módszerrel, **23,22%** MSA4-gyel. Mindkettőnél a tűréshez viszonyítottunk, mindkettőt át kell nézni. És akkor honnan a csudából került oda még **46,00%** is? Ott már a vizsgálat teljes szórásához hasonlítjuk a mérőrendszer szórását. Az NDC mindössze 2.

Én az első mérő ötödik darabjával kezdeném. A három mérésből a legnagyobb és a legkisebb között 0,04127 nF volt a különbség. Ez volt a legnagyobb terjedelem, de még ez is a 0,04674 nF-os felső szabályozási határon belül maradt. Nézz rá a befogásra, meg arra is, mennyire különbözik egyáltalán a tíz kondi. Hogy mitől lett 46%, azt ennyiből még nem tudjuk.

| Munkalap | Szerep |
| --- | --- |
| `FICHIER DE MESU` | 100 mérési hely, MSA4 Average & Range, EMP, választható célmutatók. |
| `CAPA VALEO` | Legacy számítás és mérési blokkok (40 sor/jellemző). |
| `CAPA QS9000` | Legacy számítás (20 sor/jellemző). |
| `RECAPITULAT` | Legacy VALEO/QS9000 összesítés (5,15σ). |
| `RECAPITULAT MSA4` | MSA4 összesítés (6σ). K a tűrésarány, L a hozzá tartozó minősítés. |
| `GRAPHIQUES MSA` | Grafikonok és jellemzőválasztó. |
| `RR NONMEASUREMENT` | Szükség esetén a generátor által hozzáadott, elkülönített nem mérési adatok. |

A `RECAPITULAT` a korábbi VALEO/QS9000 eredményeket mutatja. A `RECAPITULAT MSA4` azonos elrendezésben a `FICHIER DE MESU` lapról veszi az adatokat. Az F oszlop a főátlag (117. sor), G és H a tíz darabátlag maximuma és minimuma (222–231. sor). I és J az EV és AV szórás (127–128. sor) szorozva a D239 értékével. K a tűréshez viszonyított GRR (138. sor), L a minősítés (145. sor). Egyoldali tűrésnél jóváhagyott szélesség nélkül a K oszlop üres. A régi, egylapos összesítőt tartalmazó sablonok továbbra is használhatók.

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

## Melyik százalékot nézzem?

- **Tolerance** – a megengedett tűrésből mennyit foglal el a mérőrendszer hatszoros szórása?
- **Study** – a vizsgálatban látott teljes szórás mekkora részének felel meg a mérőrendszer szórása? Tíz nagyon hasonló darabbal ez nagy lehet.
- **Contribution** – a varianciák arányát nézed. Ha a study 20%, a contribution 4%.
- **NDC** – hány különböző csoportot tudsz megkülönböztetni a darabok között?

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

Pontosan 10% már a középső kategória. A `NINCS VARIÁCIÓ` feliratnál ellenőrizd a kerekítést, a felbontást és az eredeti fájlokat. Ha a teljes szórás nulla, nincs mihez viszonyítani a study értéket. Ha a GRR nulla, a hányadosból nem kapsz véges NDC-t.

| Tipikus harmonizált szín | Nyers adat | R&R minősítés |
| --- | --- | --- |
| Zöld `#E2F0D9` | Érvényes specifikáción belül | Kedvező |
| Sárga `#FFF2CC` | Célsáv vagy figyelmeztető jelzés, ahol van | Felülvizsgálandó |
| Piros `#FFC7CE` | Érvényes határon kívül | Kedvezőtlen |
| Szürke `#E7E6E6` | Nem értékelhető vagy hiányzó adat/specifikáció, szabálytól függően | Nem értékelhető |

## Mit csináljak, ha jelez az audit?

Nyisd meg a riportot Excelben, számoltasd újra, mentsd, majd zárd be. A két auditprogramot tartsd egymás mellett. A `--list-only` csak a fájlokat mutatja. Ha már egy ellenőrzött másolaton folytatnád, add meg a teljes fájlnevet, mert mappából keresve a program kihagyja az ilyen másolatokat.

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
| `input` | XLSX riport vagy mappa. Alapból az aktuális munkamappa. |
| `--output-dir PATH` | Az XLSX-másolat és a CSV-k célmappája. Alapból a riport saját mappája. |
| `--list-only` | Csak a találatok listája. |
| `--non-interactive` | Teljes audit és jelzéslista, kérdések és intézkedési terv nélkül. |
| `--max-rr N` | Szigorú felső százalékos küszöb. Alapból 10. |
| `--min-ndc N` | Minimális NDC. Alapból 5. |
| `--min-dr N` | Opcionális jóváhagyott DR alsó küszöb. |
| `--min-sicc N` | Opcionális jóváhagyott SICC alsó küszöb. |
| `--help` | Súgó. |

Egyetlen jellemző miatt több kérdést is kaphatsz. A jó tűrésarány mellett még lehet túl nagy az eltérés a mérők között. A program minden alkalmazható mutatót külön ellenőriz. Ha a sablon 12%-nál felülvizsgálatot ír, az audit a szigorú 10%-os határnál már jelez.

| Mutató vagy feltétel | Alap auditkritérium |
| --- | --- |
| EV, AV, GRR study % | < 10% |
| EV, AV, GRR tolerance % | < 10%, ha értelmezhető |
| EV, AV, GRR contribution % | < 1%; `--max-rr` négyzete / 100 |
| Legacy QS9000 EV, AV, GRR tolerance % | < 10%, ha értelmezhető |
| NDC | ≥ 5 |
| GRR sablonminősítés (145., 158. sor) | Külön 10%/30%-os kategóriák. Nem változik `--max-rr` hatására |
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

| Státusz | Jelentés |
| --- | --- |
| `PASS` | A konkrét auditkritériumnak megfelel. |
| `FLAG` | A konkrét kritériumtól eltér. |
| `REVIEW` | Felülvizsgálat szükséges. |
| `UNDEFINED` | A mutató nem számítható vagy nincs értelmezhető eredmény. |
| `INFO` | Tájékoztató mutató, nem önálló elfogadási kritérium. |
| `N/A` | Nem alkalmazható vagy nem áll rendelkezésre a mutató. |

| Jelzés | Lehetséges intézkedési irány |
| --- | --- |
| Magas EV, terjedelemjelzés | Felbontás, kontaktus, befogás, környezet és ismétlési eljárás ellenőrzése. |
| Magas AV, EMP operátorjelzés | Beállítások és operátori eljárások összehangolása, képzés, ismételt vizsgálat. |
| Magas GRR study %, alacsony NDC | A mérőrendszer és a reprezentatív darabválasztás együttes ellenőrzése. |
| Magas tolerance % | Műszeralkalmasság és a jóváhagyott tűrésadat ellenőrzése. |
| Specifikáción kívüli eredmény | Egység, specifikáció, eredeti mérés és termékmegfelelőség kivizsgálása. |
| `_NA`, konstans vagy hiányos adat | Alkalmazhatóság, műszerjelölés, forrásadat, felbontás és mérési teljesség ellenőrzése. |
| Excel-cache eltérés | Újraszámolás, képlet és cellaleképezés ellenőrzése. |

Ha a mentett érték hiányzik (`MISSING_OR_NONNUMERIC`), előbb próbáld meg az Excelben az újraszámolást és mentést. Ebből önmagában nem derül ki, hogy rossz-e a képlet.

| Jellemzőnkénti kérdés | Eredmény |
| --- | --- |
| `a` | Az adott jellemző összes javaslatának felvétele a tervbe. |
| `s` | Az összes javaslat elhalasztása. |
| Enter | Mutatónkénti áttekintés. |
| `q` | Az adott riport kérdéseinek lezárása. |

Az egyes kérdéseknél az Enter elfogadja a javaslatot, `s` elhalasztja, `c`-vel saját teendőt írhatsz be. A `q` után a még át nem nézett jelzések `UNREVIEWED` állapotban maradnak. A tervbe felvett feladatot még el is kell végezni.

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_AUDITED.xlsx` | Másolat új `RR AUDIT` lappal. A jelzéseket, javaslatokat és döntéseket tartalmazza. |
| `<riport>_FULL_AUDIT.csv` | Minden értékelt mutató, jellemző, oszlop, cellahivatkozás, érték, kritérium, státusz, javaslat és cache-ellenőrzés. |
| `<riport>_FLAGS.csv` | `FLAG`, `REVIEW` és `UNDEFINED` sorok. |
| `<riport>_ACTION_PLAN.csv` | Interaktív felülvizsgálat során kiválasztott intézkedések. |

A korábbi lapok megmaradnak, az új összesítő külön lapot kap, például `RR AUDIT 2` néven. A mérési lapokra nem kerül megjegyzés. A `--non-interactive` kihagyja a kérdéseket és az intézkedési tervet.

## Hogyan próbáljam ki egyszerre több soron?

```powershell
python rr_measurement_audit.py "C:\Measurements\RR" --range 5 9 --basis tolerance --seed 42
```

Az `5 9` itt 5–9%-ot jelent. A `--batch` egyszer kérdezi meg a két határt az egész futáshoz. A `--range` esetén már meg is adtad őket. A `--basis tolerance` az MSA4 tűrésarányt választja, a `study` a teljes szóráshoz viszonyít, a `legacy` a régi tűrésarányt használja.

A parancssorban a már megfelelő sorok kimaradnak. Ha a 8%-os sorra is kíváncsi vagy, az ablakban válaszd a **Kézi kiválasztás** módot. A program visszakérdez, mielőtt ehhez is próbát csinál. A célok változhatnak, a kerekített adatokat újra ellenőrzi.

A másolat `RR SYNTHETIC TEST` fülén látod, mi jött ki. Ha itt sikerült 7%-ot csinálni, attól még a gépnél mért 12% ugyanúgy 12%. Az eredeti mérés és a róla hozott döntés megmarad.

### A tűréshez képest 7%, a study meg majdnem 25%. Elszámoltuk?

A CSV-próbában válaszd az **MSA4 · tűrés %** sort, írj be alulra és felülre is 7-et, az NDC-hez pedig 5-öt. A tűrésarányhoz a két rajzi határ távolságát használjuk. A study százaléknál az számít, mennyire szóródnak a darabok a mérési zajjal együtt. Ugyanabból a próbából így jöhet ki 7% és nagyjából 24,83%.

Ha a **Próba alapja** mezőben átváltasz **MSA4 · study %** értékre, már közvetlenül a study arányt kéred. Az 5-ös NDC és a 7%-os study nem fér össze. Hagyd üresen az NDC-t, ha arra vagy kíváncsi, mennyi adódik a választott study értékből.

Az **AV/GRR %** mezőben a két szórás arányát adod meg. Ha 25-öt írsz be, az AV a GRR negyede. Ha a teljes varianciából való részesedést nézed, ott már a négyzetük aránya számít, vagyis ebben a példában 6,25% a GRR varianciájából.

### És ha a már meglévő méréshez kérek rosszabb próbát?

Az auditban külön engedélyezd, hogy a romló mutatókat is megmutassa. Ha a 7%-os tűrésarányból 15%-ot kérsz, nézd meg az NDC-t is a változások között. Az elfogadott próba `SYNTHETIC_DEGRADED` jelölést kap a külön lapon. Az eredeti 90 mérés és a tíz EXTRA marad a helyén.

## Melyik fájlban keressem a hibát?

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

Ha a teszt neve megegyezik, de a határok eltérnek, előbb nézd meg a [közös tűrésbeállítást](README_CPK.md). Két azonos határból nem lehet használható tűrésszélességet számolni. Egyoldali előírásnál csak jóváhagyott szélességet írj a 288. sorba.

| Válasz | Hatás |
| --- | --- |
| `Y` / `I` | Megőrzés a `RR NONMEASUREMENT` lapon, numerikus kiértékelés nélkül. |
| `S` / Enter | Kihagyás. A jellemző oszlophelye megmarad. |
| `N` | Megszakítás, nincs új riport. |

## Ha utánaszámolnál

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

Így kapod meg a mérők átlagához tartozó két határt.

$$\bar{\bar X}\pm H\sigma_e/\sqrt{30}$$

Az operátoronkénti átlagos terjedelmek felső határa $\bar R+Hd_3\sigma_e/\sqrt{10}$, alsó határa $\max(0,\bar R-Hd_3\sigma_e/\sqrt{10})$.

A darabátlagok mintaszórását $S_m$ jelölve, a kilenc mérés/darab korrekciójával:

$$V_{obs}=S_m^2+\frac{8}{9}V_e,\quad V_{true}=\max(0,V_{obs}-V_e)$$

Pozitív, független termékminta szórás megadása esetén a megadott érték négyzete adja a felhasznált megfigyelt termékvarianciát. A DR és SICC:

$$DR=\sqrt{\max(0,2V_{obs}/V_e-1)},\qquad SICC=1-V_e/V_{obs}$$

A DR pozitív $V_e$, a SICC pozitív $V_{obs}$ mellett számítható. Negatív SICC külön diagnosztikai jel. A DR gyök alatti negatív becslést a sablon nullára korlátozza. A DR és SICC nem önálló alkalmassági bizonyíték. Az operátorátlagok eltérése relatív bias jelzés, nem etalonhoz mért pontosság.

Pozitív műszerfelbontással ($q$, 320. sor) az effektív döntési lépésköz $\Delta=\max(q,1{,}34\sigma_e)$ (322. sor). A 321. sorban lévő $1{,}34\sigma_e$ nem műszaki tűrés.

### 6σ grafikon – a mért szórás alapján

A két fix 6σ változat a 100 mérési hely numerikus adatainak $\bar x_{raw}$ átlagából és $s_{raw}$ mintaszórásából képezi a nyers grafikon sávját:

$$\bar x_{raw}\pm3s_{raw}$$

A sáv a megfigyelt ingadozást mutatja, nem a specifikációt. A 90 alapméréses MSA4/EMP ettől független.

### Beállítható cél-Cpk – a kívánt képesség alapján

A két beállítható változatban a `GRAPHIQUES MSA!B2` pozitív célértéke $T$ (alapból 1,67). A `FICHIER DE MESU!D264` veszi át. Kétoldali határnál az átlaghoz közelebbi határ előjeles távolságát így számoljuk.

$$d=\min(\bar x-LSL,USL-\bar x),\qquad s_{max}=d/(3T)$$

Egyoldali határ esetén az adott távolságot használja. A célsáv csak pozitív $d$ és $T$ mellett értelmezhető. A nyers sáv $\bar x_{raw}\pm3s_{max,raw}$. A 266. sor összevont Cpk-jellegű mutatója $d_{raw}/(3s_{raw})$, pozitív mintaszórás mellett. A negatív értéket nem kell nullára állítani. A 267. sor a cél szerinti értékelés, a 268. sor a célsávon kívüli nyers pontok száma. A tényleges nyers szóráshatárok a 274–275. sorban maradnak.

A 90 alapmérés főátlagához tartozó megengedett szórás a 269. sorban található. Az alcsoport- és operátorátlag-célsávok (270–273. sor):

$$\bar{\bar X}\pm3s_{max,study}/\sqrt{3},\qquad \bar{\bar X}\pm3s_{max,study}/\sqrt{30}$$

A célértékes sávok nem statisztikai szabályozási határok. Az összevont R&R mintából számított mutató nem gyártási képességvizsgálat. A cél-Cpk nem írja felül az EMP, NDC vagy GRR követelményeket.

## Ha még nincsenek körök

Ha optikai koordinátapárokat kaptál, előbb ellenőrizd, kell-e őket X és Y értékre bontani. Csak a másolaton dolgozz.

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --apply --backup --no-pause
```

A rendezőnél először nézd meg az előnézetet. Másoláskor megváltozhat a fájl ideje, ezért vesd össze a mérés tényleges időpontjával.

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
| `--time-source mtime` / `creation` | Fájlidő használata. Másoláskor megváltozhat. |
| `--check` | Előnézet. |
| `--resolve` | Kérdések kezelése előnézetben. |
| `--no-pause` | Kilépési várakozás nélkül. |

## Az rrmain.py kapcsolói

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Az `1`–`10` vagy `01`–`10` közvetlen körmappák szülőmappája. |
| `--template PATH` | Konkrét BASE fájl vagy támogatott sablonnév. |
| `--template-dir PATH` | Elsődleges sablonkeresési mappa. |
| `--tolerance-config PATH` | Tűrési JSON kiválasztása. |
| `--check` | Bemeneti ellenőrzés, CSV-k. Nincs XLSX-generálás. |
| `--allow-incomplete` | Hiányzó helyek megtartása. Hiányos alapvizsgálat csak előnézet. |
| `--strict-limits` | A felülvizsgálandó specifikációk blokkolják a riportmentést. |
| `--accept-inferred` | Korábbi futtatásokkal kompatibilis kapcsoló; `--strict-limits` mellett nem adható meg. |
| `--characteristic-mismatch ask` | Interaktív eltéréskezelés (alapértelmezés). |
| `--characteristic-mismatch include` | Érintett jellemző nyers adatainak megőrzése numerikus kiértékelés nélkül. |
| `--characteristic-mismatch skip` | Érintett jellemző kihagyása, pozíciója megmarad. |
| `--ignore-gravir-identifier` | Felismert GRAVIR azonosítók elkülönítése. |
| `--quiet` | Kevesebb diagnosztikai üzenet. |
| `--no-pause` | Kilépési kérdés nélkül. |
| `--help` | Súgó. |

## Hogyan fér el 860 jellemző az ötvenes sablonban?

A [rr_layout.py](rr_layout.py) a számítási blokkokat és az összesítők sorait igazítja az adatokhoz. A feltételes formázás tartományait előre, Excelben állították be. Ezekhez Pythonból ne nyúlj.

| Függvény | Feladata |
| --- | --- |
| `check_count()` | Excel oszlopkorlát ellenőrzése. |
| `resize_workbook()` | Munkalapok és számítási blokkok méretezése. |
| `legacy_resize()` / `shifted_formula()` | Legacy blokkok és hivatkozások igazítása. |
| `recap_resize()` | Összesítő és aláírási rész igazítása. |
| `configure_selector()` | Jellemzőválasztó és segédtáblák frissítése. |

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

| Munkalap | Korábbi BASE | Frissített BASE |
| --- | --- | --- |
| FICHIER DE MESU | `F5:BC104` | `F5:ALQ104` |
| RECAPITULAT és RECAPITULAT MSA4 | `K8:K57` | `K8:K1007` |
| RECAPITULAT és RECAPITULAT MSA4 | `L8:L57` | `L8:L1007` |
| CAPA VALEO | `D30:D1990` | `D30:D39990` |
| CAPA VALEO | `F30:F1990` | `F30:F39990` |
| CAPA VALEO | `D13:M39985` | Változatlan |
| CAPA QS9000 | `I7:I987` | `I7:I19987` |

Nyomtatás előtt nézd meg mindkét összesítő utolsó sorát és az aláírás helyét az Excel nyomtatási képén. A [sablonoknál](README_TEMPLATES.md) megtalálod a többi ellenőriznivalót is.

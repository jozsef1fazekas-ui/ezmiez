# Mi változott a rev1.1-ben?

**Ezmiez rev1.1** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md) · [Mi van még hátra?](TODO.md)

## 2026. december 31. – Ötven mérésből hány darab van?

Az Excelhez egy gomb elég. A [gui.py](gui.py) mellé másold oda az új [source_review.py](source_review.py) fájlt is. A program felismeri a Tracey és Wide lapokat, és megmutatja, hány méréshez hány gyári szám tartozik. A kijelölt lapokat külön dolgozza fel. Ha kevés a darab, megkérdezi, hogy folytatod-e.

A próbában az egyik lapon az első fájl alapján korábban csak 3 mérés maradt volna az 50-ből. Most látszik, melyik 3 tartozik a 7D és melyik 47 a 8D változathoz. A két név külön sorra kerülhet. Eltérő tűrésnél a program megmutatja a változatokat. Az előfordulások számából nem dönti el, melyik a jó.

## 2026. december 30. – Egy sorban van az X és az Y?

Cpk- és R&R-riport készítésekor most már kiválaszthatod, melyik LED színkoordinátáit szeretnéd külön látni. A **Maradjon egyben** gombbal átugorhatod a bontást. Ha kérsz bontást, a program másolatokon dolgozik. Az ablakhoz a `gui.py` és a `dcl_checker_chromamain.py` fájlt együtt cseréld. A külön indított parancssori program továbbra is az eddigi módon működik.

A [kézikönyvben](MANUAL.md) és az F1-gyel elérhető 101-ben a mintafájl egyik LED-jén mutatjuk meg a lépéseket.

## 2026. december 30. – Száz fájl, két kör fordítva

R&R-nél indításkor megjelenik a tíz darab és a tíz kör. Ha csak a negyedik panel két mérése cserélődött fel, az egyik fájlt húzd a másikra. Ha az egész kör, a fejlécet fogd meg. A jóváhagyott sorrendet az `rr_grouping_manifest.csv` őrzi. [Így nézheted meg, hova került egy mérés.](README_RANDR.md)

- A hétmezős DCL-fejléc végén a sortörés miatt kimaradhatott az időpont és a gyári szám ellenőrzése. Ezt javítottuk.
- A **További beállítások** alatt választhatsz, mi legyen az eltérő előírásokkal és az azonos határokkal. Megadhatod a Tracey várt darabszámát és kérhetsz hiányos R&R-előnézetet. A Cpk is tud bemenetet ellenőrizni Excel nélkül, parancssorból a `--check` kapcsolóval.
- Audit előtt megnézheted a fájllistát. Cpk-nál megadhatod a mérési lap nevét és soronként kérhetsz próbát közös alapcéllal. A minimumot több mint 0,03-mal meghaladó próba mentés előtt visszakérdez.
- A [101](gui.py) és a [kézikönyv](MANUAL.md) is leírja, mit jegyez meg a program a következő indításra.

A rev1.1 első kiadásához képest a `gui.py`, a `cpkmain.py`, a `cpk_measurement_audit.py` és a `dcl_groupper_for_randr.py` változott. A sablonok, a képletek és a közös tűrésszámítás maradtak. A korábbi összehasonlítás alább az első kiadásról szól.

### Mit néztünk meg még egyszer?

Az öt forrástípussal magyar és angol sablonból is hét Cpk- és öt R&R-riport készült. Mind a 24 fájlban egyeztek a feltételes formázási szabályok a sablonnal. A két, külön kijelölt DCL-ekből készült R&R-riportban mind a száz mérés a jóváhagyott helyére került. Az egérmozdulatokat szimuláltuk. A Windows és az Excel próbája még hátravan.

## Ugyanazt tudja a GitHubon lévő program?

A [2026. december 29-én ellenőrzött main](https://github.com/jozsef1fazekas-ui/ezmiez/tree/5b8fe7a52aba87085ce663c350d16c13d20f5172) és a rev1.1 között akkor látod legjobban a különbséget, ha egymás után hozzáadsz egy Tracey meg egy Wide Excelt.

| Mit csinálsz? | GitHub · 5b8fe7a | rev1.1 |
| --- | --- | --- |
| Riportot készítesz vagy auditálsz | Az **Új riport** és az **Excel ellenőrzése** között váltasz. | Külön **RIPORT KÉSZÍTÉSE** és **AUDIT** gomb van. A pipa és a színes sáv mutatja, melyik aktív. |
| A Tracey után Wide-ot adsz hozzá | Forrástípusonként külön listát látsz. Visszaváltáskor megvan az előző is. | Egy vizsgálattípuson belül együtt látod a forrásokat. A két Excel külön fut. |
| Három mappához három különböző terméknév kell | A főablakban megadott fejléc az egész listára érvényes. | Riportonként felugrik a fejléc. Egy pipával átviheted a hátralévő riportokra is. |
| Egy teszteres CSV-ből készítenél próbasorokat | Ehhez még nincs külön menüpont. | A **CSV-próba** megkeresi az eredménytáblát. Átnézheted a tűréseket, majd soronként vagy csoportonként megadhatod a célokat. |
| Már megfelelő jellemzőhöz kérsz próbát | Ezt már tudja. Előtte visszakérdez. | Ugyanígy működik. Arról külön dönthetsz, hogy elfogadsz-e romlást a próbában. |
| A kért sávhoz romlana egy védett mutató | A program elveti a mintát. | Alapból továbbra is elveti. Ha külön kéred, megmutatja a régi és az új értékeket. Csak jóváhagyás után menti a rosszabb próbát. |

## Melyik fájl változott?

- A [gui.py](gui.py) az egyetlen indító. A 101-ben benne van a fejléc, a CSV-próba és a romló mutatók példája is.
- A [csv_study.py](csv_study.py) új fájl. A forrásból a jellemzőket, az azonosítókat, a mért értéket és a tűréseket olvassa ki. A hozzájuk gyártott adatok külön, feltűnően megjelölt próbariportba kerülnek.
- A [Cpk-audit](cpk_measurement_audit.py) és az [R&R-audit](rr_measurement_audit.py) a jóváhagyott romlást `SYNTHETIC_DEGRADED` jelöléssel menti. A **Notes** oszlopból később is kiderül, mi mennyit változott. A parancssori próbánál maradt a korábbi védelem.
- Mind a kilenc magyar leírást átnéztük. A [kézikönyvben](MANUAL.md) megtalálod a lépéseket, a [szótárban](ABBREVIATIONS.md) a feliratokat és a képleteket.

A két riportkészítő, az R&R lapelrendezése, a DCL-átalakítók, a közös tűrésmodul és a JSON fájl bájtra egyezik az ellenőrzött GitHub-változattal. A rev1.1-hez nem módosítottunk Excel-bázist, statisztikai képletet vagy színezési szabályt.

## Mit próbáltunk ki?

| Próba | Eredmény |
| --- | --- |
| Tracey, Wide, külön .dcl-ek, sima és csoportosított mappa | Az öt forrástípussal hét Cpk- és öt R&R-riport készült. |
| Három Cpk-mappa | Külön fejléccel és egy közös fejléccel is lefutott. A kezdő nullák megmaradtak. |
| R&R-fejléc | A két összesítőn egyezett a termék neve, azonosítója és a mérőeszköz neve. |
| Rosszabb próba | Mindkét auditban kipróbáltuk az elfogadást és a kihagyást. Kihagyáskor nem került próbaérték a sorba. |
| CSV-próba magyar és angol bázissal | Mindkét nyelven készült Cpk- és R&R-riport. A magyar példákat az auditokkal is visszaellenőriztük. |

A teszteres CSV-ben **119 eredménysor** volt. A D25, D26 és D27 STOP_INTE és STOP_WAVE sorainál a két számot a példa kedvéért kész határként vettük. Ezt a hat sort a tesztleírás alapján még ellenőrizni kell.

| Szimuláció | Felhasznált sorok | Kért cél | Mentett adatokból visszaszámolva |
| --- | ---: | ---: | ---: |
| Cpk, 30 darab | 91 | 1,70–2,00 | 1,709–2,000 |
| R&R, 90 + 10 mérés, MSA4 tűrésarány | 88 | 5–9% | 5,020–8,964% |

A 28 kihagyott sorban szöveg, koordinátapár, hiányzó vagy nulla szélességű tűrés volt. Az R&R-nél további három sorhoz csak egy határ volt meg. Az 5-ös NDC-vel készült példában a study arány 24,83% körül alakult. Aki csak az 5–9%-ot nézi, az pont ezt a jelzést hagyja ki.

A próbák képernyő nélkül futottak. A Windowsos ablakot, az EXE-t, az Excel újraszámolását és a nyomtatási képet még ellenőrizni kell.

## Mi volt már meg a rev1.1 előtt?

- A **101 • Súgó** az F1-gyel is elérhető. A **Kivétel** a kijelölt sorokat, az **Ürítés** az aktuális lista tartalmát veszi le. A fájlok a helyükön maradnak.
- Meglévő riportot újra lehet auditálni. Kérhetsz új lapot a másolatban, vagy külön összesítő Excelt. Az R&R-nél minden alkalmazható mutatóhoz saját jelzés és teendő tartozik.
- Az NDC, DR, SICC, EV, AV, Cp, Cpl és Cpu ellenőrzéséhez külön határt adhatsz meg. A kiugró értékeknél az azonos feltételekkel mért ellenállásokat, fényáramokat és kapacitásokat külön hasonlítjuk össze.
- A két összesítős R&R-bázisban a régi VALEO/QS9000 eredmény a `RECAPITULAT`, az új a `RECAPITULAT MSA4` fülön van. A tűrésarányt a K, a minősítést az L oszlopban keresd. A korábbi elnevezéseket az audit továbbra is felismeri.
- A korábbi sablonmunkánál a beállítható angol Cpk-bázis két régi színezési szabályát javítottuk. A fix cél maradt 1,67. A feltételes formázást továbbra is kizárólag Excelben szerkesztjük.

## Korábbi mérések és próbák

### Mi jött ki a tíz darab méréséből?

Megszámoltuk a gyári számokat is. Száz fájl, tíz különböző darab, minden körben ugyanabban a sorrendben. A 860 sorból egy a GRAVIR-azonosító, maradt 859 számszerű jellemző. Köztük van a 37 darab `_NA` jelölésű is. Hogy melyik vonatkozik tényleg erre a termékre, azt még meg kell nézni.

| Mit néztünk? | 10% alatt | 10% ≤ eredmény < 30% | Legalább 30% | Nem volt változás |
| --- | ---: | ---: | ---: | ---: |
| Régi tűrésarány | 815 | 28 | 0 | 16 |
| MSA4 tűrésarány | 799 | 44 | 0 | 16 |
| MSA4 study | 357 | 311 | 175 | 16 |

Ugyanazt a 859 jellemzőt látod háromféleképpen. A sorokat ne add össze. A négy riportban egyenként 6013, összesen **24 052** eredményt vetettünk össze külön számítással. Az eredmények egyeztek. Ez a próba nem helyettesíti az asztali Excelben végzett újraszámolást és a minőségügyi döntést.

### Hogyan működött a kötegelt próba?

Kapcsolók nélkül terminálban a B gombbal választhatod. A `--batch` egyszer kér egy tartományt, a `--range` után rögtön megadhatod. Ugyanazzal a bemeneti fájllal és `--seed` értékkel megismételheted a próbát. A program az eredeti eredmény alapján válogat. A megfelelő sorokat békén hagyja.

- R&R-nél 5–9% volt a kért sáv. A fix angol és a beállítható magyar riportban külön-külön 44 eltérő MSA4 tűrésarány jött ki. A fix magyarban 28 régi tűrésarányt, a beállítható angolban 471 study értéket ellenőriztünk. A 37 jelölt sort és az azonosítót kihagytuk a próbaadatok készítéséből.
- A három Cpk-próbariport mindegyikében hat eltérő értéket kaptunk 1,70 és 2,00 között. Egy megfelelő sor változatlan maradt, egyhez nem sikerült megfelelő próbasort készíteni.
- A mentett, kerekített adatokból újraszámoltuk a mutatókat. Kipróbáltuk az ismételt futást, a kérdéseket és a hibás tartományokat is. A korábbi munkalapok XML-tartalma változatlan maradt.

A célsáv a kiválasztott mutatóra érvényes. A fenti próbákban a többi védett mutató romlása kizárta a próbasort. A mért eredményeket a fenti táblázatban látod.

A [teendők között](TODO.md) megtalálod a további ellenőrzéseket, köztük az asztali Excelben és a Windowsos gépen elvégzendő próbákat.

# Mi van még hátra, mielőtt odaadjuk a többieknek?

**Ezmiez rev1.1** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Ha csak azt akarod tudni, mi változott a GitHubon lévő programhoz képest, a [változásnaplóval](CHANGELOG.md) kezdd. Itt azt pipáljuk ki, amit tényleg megnéztünk.

## P0 – éles használat előtt

### Ötven mérés vagy ötven külön darab?

- [x] A november 24-i export tíz Tracey lapján 495 mérés volt. A próba során gyári számonként az első mérést vettük figyelembe, az eltérő előírású sorokat nyers adatként hagytuk meg. Tíz Cpk-riport készült. A kiválasztott 455 mérés 96 009 értékét és a sablon színezési szabályait ellenőriztük.
- [x] Ugyanezt az exportot teljes R&R-ként nem engedte át a program. Külön próbában egy Tracey és két Wide lapból három R&R-riport készült. A tízszer mért tíz darabot a Cpk mód visszautasította.
- [x] Külön próbáltuk az utolsó mérés kiválasztását és az eltérő határok közül egy megadott változat alkalmazását. Az üres lap, hibás képlet, rejtett lap és ütköző állomás is szerepelt a tesztben.
- [ ] A 4031-es FCT-n ellenőrizd a 7D és a 8D változatot, valamint a D25–D27 szín- és intenzitáselőírásait. A 4032-es és 4033-as ICT-n tisztázd a két állomás adatait, az ismétléseket, a C70||C98 és az L2 határait. A próbában használt döntések nem gyártási jóváhagyások.
- [ ] Windows alatt próbáld ki az új lapválasztót, majd Excelben számoltasd újra a riportokat, mentsd, és ellenőrizd újra a kiválasztott mintákat.

### Szétbontotta azt a LED-et, amit kijelöltem?

- [x] A `sample dcl.dcl` hét párjából a Cpk-próbában egyet választottunk ki. A `4D1_CIEX` két értéke külön sorba került, a `4D2_CIEX` egyben maradt. Magyar és angol riportot is ellenőriztünk Cpk-val és R&R-rel. Az R&R-próbában száz mérési helyen néztük meg az X-et és az Y-t.
- [x] Kipróbáltuk a teljes kijelölést, az egyben hagyást, az ellenőrzést és a megszakítást. Volt hibás pár, ismeretlen név, már szétbontott sor, megadott tűrés és sorszámhoz kötött beállítás is. A forrásfájlok megmaradtak.
- [x] Bekapcsolt Chroma ellenőrzéssel mind az öt forrástípust végigpróbáltuk színkoordináták nélkül is. Hét Cpk- és öt R&R-riport készült.
- [ ] Windows alatt próbáld ki az ablakot egérrel és Ctrl-lal. A szimulált gombnyomások után ezt még valódi kijelzőn is meg kell nézni. Excelben számoltasd újra a riportot, és vesd össze a két koordinátát az eredeti DCL-lel.

### Azt húztam át, amit kellett?

- [x] A próbában egy panel A1 és A2 mérését felcseréltük. A mentett R&R-riportban mind a száz érték a jóváhagyott fájlból került a helyére. A másolatokat az eredeti fájlokkal is összevetettük.
- [x] Kipróbáltuk a sor- és oszlopcserét, a visszavonást, az alaphelyzetet és a megszakítást. A gombokat és az egérmozgást képernyő nélkül szimuláltuk. A hibás beosztást és a közben módosult forrást a program elutasította.
- [x] Száz külön kijelölt fájl két mappából egy vizsgálatba került. Kipróbáltuk a 99 fájlos bevitelt és a hiányzó helyet számozott mappákkal is. Az öt forrástípussal hét Cpk- és öt R&R-riport készült.
- [x] Sablon nélkül lefutott a Cpk és az R&R bemeneti ellenőrzése. Cpk-val kipróbáltuk a szigorú módot, a régi elfogadást, a nyers adat megtartását és a kihagyást. Az egyedi próbánál ellenőriztük a lapnevet, az alapcélt és a cél fölé kerülő próba elfogadását és elvetését.
- [x] Az ismételt próbánál a magyar és az angol sablonokkal összesen 24 riport készült. A tíz R&R-kiosztásban az ezer fájlmásolat egyezett a hozzá tartozó forrással. A két nyelv egy-egy riportjában a felcserélt mérések helyét is ellenőriztük.
- [x] Mindkét audit lefutott külön összesítővel és a riport másolatán is. Újra ellenőriztük a másolatokat. A korábbi mérési lapok változatlanok maradtak.
- [ ] Windows alatt próbáld ki valódi egérrel, kis képernyőn és 150%-os nagyítással. Cserélj két kört, majd egy darabon két fájlt. Nézd meg, jól olvasható-e a teljes fájlnév. A jóváhagyott sorrendet vesd össze a mérési naplóval, majd Excelben számoltasd újra a riportot, mentsd és nyisd meg megint.

### Mivel kezdjem, ha most ültem le a géphez?

1. Indítsd el a [gui.py](gui.py) fájlt, és nézd meg, hogy **rev1.1** látszik-e a fejlécben. Ha parancsikonnal indítod, ellenőrizd a célját is.
2. Próbálj ki egy ismert mérést a **Mért adatok** alatt. Nyisd meg az eredményt Excelben, számoltasd újra, mentsd, aztán nyisd meg még egyszer.
3. Ugyanezt a riportot add hozzá az **AUDIT** alatt. Az eredeti mérések maradjanak a helyükön. Nézd meg, külön lapon vagy külön fájlban van-e az összesítő, ahogy kérted.
4. A **CSV-próba** alatt külön próbálj ki egy ismert tesztfájlt. Ellenőrizd a határokat, a kihagyott sorokat és a szimuláció jelölését is.

### A program és a bázisok

- [x] A GitHubon ellenőrzött állapothoz képest három Python-fájl változott, és egy új került melléjük. A két riportkészítő és a közös tűrésbeállítás változatlan.
- [x] A [gui.py](gui.py) a `--help` kapcsolóval kiírja a rev1.1-et. A fejlécet, a menüváltást és a CSV-próba beállításait képernyő nélkül ellenőriztük.
- [ ] A kiadásra szánt mappából nyisd meg mind a négy R&R-bázist. Ellenőrizd, hogy az új bázisokon a `RECAPITULAT` és a `RECAPITULAT MSA4` fülön ugyanahhoz a jellemzőhöz ugyanaz a sorszám tartozik-e.

### Mit írt a program a fejlécbe?

- [x] Három Cpk-mappával kipróbáltuk a külön és a közös fejlécet is. A mérőeszköz azonosítója a kezdő nullákkal együtt került az Excelbe. Megszakításkor az első riport nem készült el.
- [x] Az R&R mindkét összesítőjén egyezett a termék neve, azonosítója és a mérőeszköz neve. A CSV-próbákban is megmaradtak a beírt adatok és a próba jelölése.
- [ ] Windows alatt hosszú útvonallal és nagyított betűkkel is nézd meg, minden mező és gomb látszik-e a fejléc ablakában.

### CSV-próba és audit

- [x] A kapott CSV-ben 119 eredménysort találtunk. Hat STOP sort a próba kedvéért abszolút határokkal vettünk figyelembe. Így Cpk-hoz 91, R&R-hez 88 sor maradt. A magyar és az angol bázisokkal is elkészültek a riportok.
- [x] A magyar példákat külön is végigszámoltuk az auditokkal. A Cpk, az R&R tűrésarány, az NDC, az EV, az AV, a DR és a SICC egyezett. A 10%-os tűrésarány alatti eredmény mellett a study % még jelzett.
- [x] Átrendezett fejléc, hibás azonosítók, több esemény, túl kevés és túl sok darab, egymásnak ellentmondó célok. A romlást elfogadtuk, majd újraindítás után kihagytuk. Mindkét auditban külön jelölést kaptak.
- [x] Az eredeti öt forrástípussal is lefutott a próba. Hét Cpk- és öt R&R-riport készült.
- [ ] A D25, D26 és D27 STOP_INTE és STOP_WAVE határait vesd össze a tesztleírással. A példában használt értelmezést a teszter gazdája még nem igazolta.
- [ ] Windows alatt nézd meg a két üzemmódot, a CSV-előnézetet és a romlásról szóló kérdést. Excelben számoltasd újra a riportokat, mentsd, nyisd meg újra, és ellenőrizd a színezést is.

### Már jó az R&R, biztosan ehhez is kérsz próbát?

- [x] A próbaeredmények listája és az összesítő 8 Cpk- és 51 R&R-sorral működött. Külön kipróbáltuk a formázott, üres és ismeretlen állapotokat is.

- [x] Cpk-val és R&R-rel is kijelöltünk már megfelelő sorokat. Egyszer kértünk hozzájuk próbát, egyszer kihagytuk őket. Amikor az összes értékelhető sort választottuk, akkor is visszakérdezett a program. Az eredeti munkalapok bájtra egyeztek.
- [x] A Cpk-próba megszakítása után az aktuális riporthoz nem készült eredmény. Az R&R-próba elvetette a rosszabb eredményt adó mintát.
- [ ] Windows alatt nagyítsd fel a betűket. Látszik még a fejléc meg az összes gomb? Adj hozzá két riportot. Az elsőnél Enterrel hagyd ki a megfelelőket, a másodiknál kérj hozzájuk próbát. Aztán indítsd újra, és szakítsd meg. Eddig a gombok mögötti kódot próbáltuk ki, képernyő nélkül.

### Biztos, hogy azt az Excelt nyitotta meg, amit tegnap javítottál?

- [x] Mind a hét sablont ellenőriztük. A négy R&R-ben a régi és az MSA4 szerinti összesítő is megvan. A korábbi változattal közös munkalapokon egyeztek a cellaképletek és az ellenőrzött színezési szabályok.
- [ ] Mielőtt bármit felülírsz, rakd félre egyben a működő programokat, a bázisokat meg a tűrésbeállításokat. Ha vissza kell rakni a tegnapit, ne akkor kelljen kitalálni, melyik volt az.
- [ ] Kérdezz rá, melyik három Cpk-bázist hagyták jóvá. A képletek az összehasonlított példányokban ugyanazok voltak, a fájlok viszont nem egyeztek meg teljesen.
- [ ] A [hét sablont](README_TEMPLATES.md) az eredeti nevén készítsd elő a programokkal és a leírásokkal együtt. Az `rrmain.py` mellé kell az `rr_layout.py`. A két auditprogramot tartsd együtt. A `cpkmain.py` és az R&R ugyanazt a `tolerance_policy.py` és `tolerance_config.json` párost használja.
- [ ] Ellenőrizd a NAS-on, a program mellett és a `templates` mappában talált példányokat. A menüben látott tényleges útvonalat írd fel. Nézd át a BAT-fájlokat, az ütemezett feladatokat és a régi kapcsolókat használó indítókat is.

### Nyiss meg egy .dcl-t meg mellé a kész Excelt. Ugyanaz van bennük?

A teszthez külön mappát használj. Az éles mérések és a próbához készített adatok maradjanak külön.

- [x] Helyben a Python 3.12.16, az openpyxl 3.1.5 és az lxml 6.1.1 verzióval ellenőriztük a forrásokat. A generátorok és az auditok súgója elindult.
- [x] R&R-nél mind a négy változat lefutott egy jellemzővel, száz mérési hellyel. A fix angol változatot 49, 50, 51, 859, 1000 és 1001 jellemzővel is kipróbáltuk. Az 1001-es figyelmeztetett a színezés határára. A régi, egy összesítős próba megtartotta a meglévő képleteket.
- [x] A fejléc és a szélesség utolsó igazítása után mind a négy változatot újra kipróbáltuk egy jellemzővel, a fix angolt 51-gyel is.
- [x] A két különböző terméktől kapott egyedi DCL-ben 884 és 860 jellemző volt. Termékenként egyezett a két generátor tűréslistája. A hiányos R&R-ben 99 hely üres maradt, az audit mind az 1744 sor hiányát jelezte. Ezeket a fájlokat külön kezeltük.
- [x] A teljes tízdarabos vizsgálatnál a száz DCL sorrendjét, az azonosítókat, a méréseket és a négy változatban összesen 24 052 eredményt ellenőriztük. [Itt vannak a számok](CHANGELOG.md).
- [x] A három Cpk-változatot egy jellemzővel és öt mintával próbáltuk. A fix angol elfogadta az 1000 × 200-as bemenetet, elutasította az 1001 × 5 és az 1 × 201 esetet.
- [x] Tíz tűrésszámítási esetet próbáltunk ki. Mindkét generátor megállt hibás rekordon és szigorú módban nulla szélességnél. A hibás határszöveg döntést kért, kihagyáskor kimaradt az értékelésből.
- [ ] Ismételd meg az alábbi próbákat a célgépen, minden változattal. Cpk-hoz önálló gyártási mintákat használj.

| Próba | R&R, négy sablon | Cpk, három sablon |
| --- | --- | --- |
| Kevés adat | 1 jellemző, teljes mérési terv | 1 jellemző, kis minta |
| Az előkészített rész vége | 49, 50, 51 jellemző | Az 1000. és 1001. **Excel-sor** |
| Nagy riport | 859, 860, 1000 jellemző | 1000 jellemző és 200 minta |
| Határ fölött | 1001 jellemző, legyen figyelmeztetés | 1001 jellemző vagy 201 minta, álljon meg |
| Hibás bemenet | Hiány, duplázott vagy felcserélt azonosító | Hiányzó minta, más sorrend vagy tesztnév |

- [ ] Próbáld ki a menüt, a közvetlen fájlnevet, a mappakeresést és az R&R `--check` módját. Nézd meg az egységet, a névlegest és a forrássort is.
- [ ] Ellenőrizd a százalékos, abszolút, `nom_nom`, egyoldali, hiányzó, felülírt, ütköző, azonos és fordított határokat. Nézd meg, mikor kérdez, mikor áll meg és mit naplóz a két program.
- [ ] Azonos adatokkal számoltasd újra Excelben a régi és az új riportot. Minden eltérést vezess vissza a képletre, a bemenetre vagy igazolható kerekítésre. A nyers mérés maradjon meg.

### Jó helyen és jó színnel jelez az Excel?

- [x] A korábbi 14 generált riportban egyezett a szabályok tartománya, képlete, sorrendje, leállítási jelzése és formátuma a sablonnal. A két összesítő cellastílusai egyeztek. Az angol és magyar előnézetben észlelt levágott fejléceket javítottuk.
- [x] A Python-programok nem hoznak létre, nem törölnek és nem méreteznek át feltételes formázást.
- [ ] Excelben vizsgáld meg a [színpéldákat](README_TEMPLATES.md) közvetlenül a határ alatt, rajta és fölötte. Próbáld ki a 10 és 30%-ot, a negatív Cpk-t, az 1,67-et, másik célt, hiányt, szöveget és nulla szórást is.
- [ ] Ellenőrizd mindkét összesítő végét, a régi számítási blokkokat, az összevont és rejtett cellákat, a jellemzőválasztót, az adatérvényesítést és a grafikonokat. Válts az `A2/D3/D4` és a `3 sigma` között. Mentsd, nyisd meg újra, nézd meg az A4-es nyomtatási képet is.

### Minden problémára külön rákérdez az audit?

- [x] A négy R&R-sablonban a korábban elmentett számokból fix fájlonként 6956, beállíthatónként 7456 egyezett. A 28 824 összevethető értéknél nem találtunk eltérést.
- [x] Mind a hét változat ismételt auditjánál megmaradtak a korábbi munkalapok. Kipróbáltuk az egyedi és csoportos döntéseket, a saját teendőt, a megszakítást és a kérdések nélküli futást. Szerepelt állandó, hiányzó és képlettel kitöltött mérés, egyoldali és nulla szélességű tűrés, valamint régi módszernév is.
- [x] A kötegelt próbánál ellenőriztük a mappát és az egyedi fájlt, a terminál menüjét, a megismételhetőséget, a hibás tartományokat és a kerekítés után mentett eredményeket.
- [ ] Ismételd meg a három korábbi ellenőrzést az eredeti riportok másolatain, alapbeállításokkal. Az alábbi számok a korábbi ellenőrzésből valók.

| Fájl | Jellemző | Jelzést kapott | FLAG | REVIEW | UNDEFINED |
| --- | ---: | ---: | ---: | ---: | ---: |
| `RR_123.xlsx` | 859 | 777 | 4 654 | 396 | 240 |
| `RR_123hu.xlsx` | 859 | 750 | 4 502 | 396 | 224 |
| `RR_5DH KAIZEN COMMAND SWEET400.xlsx` | 860 | 778 | 4 656 | 396 | 240 |

- [ ] Excelben újraszámolás és mentés után hasonlítsd össze a mentett értékeket is. A hiányzó mentett számot és a tényleges eltérést külön kezeld.
- [ ] Mutatónként írd fel a forráscellát, képletet, mértékegységet, határt, elvárt üzenetet és teendőt. Legyen benne az MSA4, QS9000, EMP, NDC, DR, SICC, a grafikonok, a teljesség és a cél-Cpk. Jóváhagyott küszöb nélkül a mutató maradjon tájékoztató jellegű.
- [ ] Próbáld ki a határok mindkét oldalát, a kevéssé eltérő darabokat, a gyenge felbontást és a műszer hibakódjait. Az `_NA` és más különleges jelzések értelmét a műszer leírásával és a felelőssel tisztázd.
- [ ] Hasonlítsd össze a teljes CSV-t, a jelzéseket, a teendőket és az új auditlapot. Azonos fájlnévvel két mappából se vesszen el eredmény. Ellenőrizd az eredeti fájl ellenőrzőösszegét előtte és utána. A színezés ne befolyásolja a döntést.
- [ ] Egyeztesd a minőségügyi felelőssel az audit szigorúbb határait és a javasolt intézkedéseket. A kezelő tudja megmutatni, melyik a mért eredmény, és melyik a külön próbasor.

### Mire mutat az 54 hibás név?

Mind a négy R&R-sablonban 55 névből 54 tartalmaz `#REF!` hibát. Ez a régebbi fájlokban is megvolt. Más XML-részekben nem találtunk rájuk közvetlen szöveges hivatkozást. Ez még nem zárja ki, hogy valami használja őket.

- [ ] Írd össze a neveket, a hatókörüket és a hivatkozásukat a sablonokban és a riportokban. Nézd át a közvetett hivatkozásokat, a többi nevet, képleteket, grafikonokat, színezést, adatérvényesítést, nyomtatást és a külső programokat is.
- [ ] Másolaton javítsd, amire szükség van. Csak bizonyítottan használaton kívüli nevet törölj. Ismételd meg az Excel-próbákat. A megmaradó hibáknál legyen leírva, miért ártalmatlanok és ki fogadta ezt el.

### Mit próbáltunk ki az új auditablaknál?

- [x] A Cpk és R&R háttérfolyamata külön Excelbe és a riport másolatába is mentett. Kipróbáltuk a kérdések nélküli ellenőrzést, a kötegelt próbát és a teljes másolat újbóli ellenőrzését. A forrás és a másolat korábbi munkalapjai változatlanok maradtak.
- [x] A 860 soros R&R-riportban 32 jellemzőre összesen 58 összehasonlító jelzés érkezett. Ezekből 24 a study, 17 az MSA4 tűrésarány és 17 a régi tűrésarány. Ez nem 58 hibás alkatrész.
- [x] A mentett 44 próbasorból külön is újraszámoltuk az EV, AV, GRR, study %, tűrésarány, NDC, DR és SICC mutatókat. Ezek egyike sem romlott. Egy másik, 51 soros próbánál a program elvetette a rosszabb eredményt adó jelölteket.
- [x] Ellenőriztük a kötelezően pozitív és egész értékeket, az üres mezőket, az érvénytelen számokat, a csoportos jelzéseket és a szimulált gombnyomásokat.
- [ ] Ellenőrizzük a tényleges Windows-ablakban az F1-et, az üresen hagyott mezőket, a két mentési módot és a kiugró értékek keresését. Nyissuk meg a kimeneteket Excelben is.
- [ ] Egyeztessük a név alapján felismert csoportokat és a kiugró értékek jelzési határát a mérésért felelős kollégával. Az automatikus jelzés csak támpont.

### Nálam elindult. És annál, aki használni fogja?

- [x] Egy listára felvettünk egy Tracey és egy Wide Excelt, külön .dcl-eket, egy sima meg egy csoportosított mappát. A magyar bázisokkal hét Cpk- és öt R&R-riport készült. A forrásfájlok megmaradtak. A gombokat képernyő nélkül próbáltuk ki.
- [ ] Windows alatt nézd meg, hogy az Excel gomb és a három DCL-gomb elfér-e. Válts át az auditra, aztán vissza. Nyisd meg az elkészült riportokat Excelben, számoltasd újra őket, és vesd össze a méréseket a forrással.

- [x] Mindkét indítónál kipróbáltuk a **Kivétel** gombot kijelölés nélkül és több kijelölt sorral is. Az **Ürítés** csak az aktuális listát ürítette ki. A másik lista, a fájlok és a mappák megmaradtak.
- [x] Az ablakos program háttérfolyamatával mindkét vizsgálatnál végigmentünk az öt bemeneten. A Tracey és Wide Excel, a kijelölt DCL-ek, a DCL-mappa és a csoportosított mappa is adott riportot tesztadatokkal.
- [x] Az ellenőrzés önmagában, közös tartománnyal és kijelölt jellemzőkkel is lefutott. A már ellenőrzött másolat újabb ellenőrzésekor a meglévő munkalapok XML-je változatlan maradt. Hibás fájlnál a következő riport feldolgozása folytatódott. A megszakítást és a két audit parancssori kötegelt módját is kipróbáltuk.
- [x] A 860 soros mérés fix angol R&R-riportján az 5–9%-os MSA4 tűrésarány-próba 44 különböző eredményt adott 5,063% és 8,935% között, 42-es maggal. A program 778 megfelelő és 38 kihagyott vagy nem értékelhető sorhoz nem készített próbaadatot. Az eredeti fájl és a mérési lapok bájtra egyeztek. Ezek a próba számai, az eredeti mérés eredményét a változásnaplóban találod.
- [x] A menüváltásokat és két tömeges kijelölést helyettesítő vezérlőkkel próbáltuk. Valódi ablakot ebben a környezetben nem tudtunk megnyitni.
- [ ] Windows alatt futtasd a `python gui.py --build` parancsot. Indítsd el az EXE-t konzol nélkül, kis kijelzőn, nagyított betűkkel is. Nyomj F1-et. El tudsz görgetni a 101 végéig? Keress rá a LED-ekre, jelölj ki többet Ctrl-lal meg Shift-tel. Próbálj ki közös és külön célokat, saját teendőt és megszakítást is. Magyar és angol bázissal is készíts riportot, majd nyisd meg újra Excelben.

- [ ] A [kézikönyv](MANUAL.md) szerint építsd újra az érintett EXE-ket. Jegyezd fel a Windows, Excel, Python, openpyxl, lxml és PyInstaller verzióját.
- [ ] Indítsd el az EXE mappájából, máshonnan, BAT-fájlból és hálózatról is. Próbálj ki szóközt, ékezetet, korlátozott írási jogot és megszakítást. Ellenőrizd a kilépési kódot, a hibaüzenetet, a sablon és a JSON tényleges helyét.
- [ ] Menj végig egy kis valós példán a [Wide exporttól](README_WIDE_EXPORT.md) a DCL-en át az Excelig és az auditig. Mérd meg a nagy köteg memóriaigényét is. Próbáld ki az Excel mentést és újbóli megnyitást.
- [ ] A kész EXE-k súgóját vesd össze a leírásokkal. Kérd a kezelő és a minőségügy jóváhagyását. Jelöld meg a kiadott verziót, frissítsd a változásnaplót, és próbáld ki a visszaállítást. A programokat és a sablonokat együtt tedd ki.

## P1 – utána érdemes megcsinálni

- [ ] Minden módosításkor fusson automatikus próba a tűrésekre, mérethatárokra, mutatókra, a forrás és a színezés változatlanságára.
- [ ] Készüljön csak olvasó sablonellenőrző. Jelezze a hiányzó lapot, hibás nevet, állandót, ütköző szabályt vagy rövid tartományt.
- [ ] Legyen közös lista a mutatókról, határokról és a műszerenként eltérő hibakódokról. A riportból derüljön ki a verzió, a sablon, a módszer, a küszöb, a forrás és az elmentett számok elérhetősége.
- [ ] Lehessen szűrni a jelzéseket és folytatni a félbehagyott intézkedési tervet. Egyedi döntés se vesszen el.
- [ ] Mérjük meg az időt, a memóriaigényt és a fájlméretet 50, 859 és 1000 jellemzőnél. Ellenőrizzük a színezési határra adott figyelmeztetést minden változatban.

## P2 – későbbi rendrakás

- [ ] Egyeztessük az angol és magyar kérdések és üzenetek jelentését.
- [ ] Rögzítsük a csomagverziókat, a fordítás lépéseit és a sablonok ellenőrzőösszegét.
- [ ] Nézzük meg, mely régi elnevezésekre és külön tesztpéldákra van még szükség.

## Mit írjak fel, hogy holnap is tudjuk, mi történt?

A „nem jó” alapján holnap ugyanott leszünk, ahol ma. Írd fel, melyik gépen, melyik programverzióval, milyen tűrésbeállítással futtattad. Kell a bázis neve és ellenőrzőösszege, meg a bemenet azonosítója személyes adatok nélkül. Mit vártál, mi jött ki, mit döntöttetek? Hol van a bizonyíték, van-e hozzá hibajegy? Az éles mérés a jóváhagyott helyén maradjon, nyilvános helyre ne másold.

Akkor kezdődhet az éles használat, ha minden P0-pontot igazoltunk vagy a felelős írásban indokolta a kivételt, a hét sablon és a programok ugyanahhoz a verzióhoz tartoznak, és vissza is tudunk állni az előzőre.

# Mit kell még ellenőrizni?

**Ezmiez 1.0** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

A pipával jelölt próbákat már elvégeztük. A többi még hátravan. A [változásnaplóban](CHANGELOG.md) megtalálod a tízdarabos mérés és a kötegelt próba eredményeit.

## P0 – éles használat előtt

### Már megfelelő jellemzők

- [x] Cpk- és R&R-riporttal is kipróbáltuk a kézi kiválasztást, a jóváhagyást és a megfelelő sorok kihagyását. Az összes értékelhető sorra indított próbánál is megjelent a jóváhagyási kérés a programban. Az eredeti munkalapok tartalma bájtra egyezett.
- [x] A Cpk-próba megszakítása után az aktuális riporthoz nem készült eredmény. Az R&R-próba elvetette a rosszabb eredményt adó mintát.
- [ ] Windows alatt nézd meg az új fejlécet és a gombokat nagyított betűkkel is. Próbáld ki az Entert, a megszakítást és a jóváhagyást két riporton egymás után. A gombok működését eddig képernyő nélkül teszteltük.

### A megfelelő fájlokat nyitja meg a program?

- [x] Mind a hét sablont ellenőriztük. A négy R&R-ben a régi és az MSA4 szerinti összesítő is megvan. A korábbi változattal közös munkalapokon egyeztek a cellaképletek és az ellenőrzött színezési szabályok.
- [ ] Mielőtt bármit lecserélsz, tedd félre együtt a működő programokat, a sablonokat és a tűrésbeállításokat, hogy szükség esetén vissza tudj állni.
- [ ] Egyeztesd, melyik három Cpk-sablont hagyták jóvá. Az összehasonlított példányokban a képletek egyeztek, de a fájlok tartalma nem volt teljesen azonos.
- [ ] A [hét sablont](README_TEMPLATES.md) az eredeti nevén készítsd elő a programokkal és a leírásokkal együtt. Az `rrmain.py` mellé kell az `rr_layout.py`. A két auditprogramot tartsd együtt. A `cpkmain.py` és az R&R ugyanazt a `tolerance_policy.py` és `tolerance_config.json` párost használja.
- [ ] Ellenőrizd a NAS-on, a program mellett és a `templates` mappában talált példányokat. A menüben látott tényleges útvonalat írd fel. Nézd át a BAT-fájlokat, az ütemezett feladatokat és a régi kapcsolókat használó indítókat is.

### Ugyanaz kerül az Excelbe, mint ami a DCL-ben van?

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

### Elindul azon a gépen is, ahol használni fogják?

- [x] Az ablakos program háttérfolyamatával mindkét vizsgálatnál végigmentünk az öt bemeneten. A Tracey és Wide Excel, a kijelölt DCL-ek, a DCL-mappa és a csoportosított mappa is adott riportot tesztadatokkal.
- [x] Az ellenőrzés önmagában, közös tartománnyal és kijelölt jellemzőkkel is lefutott. A már ellenőrzött másolat újabb ellenőrzésekor a meglévő munkalapok XML-je változatlan maradt. Hibás fájlnál a következő riport feldolgozása folytatódott. A megszakítást és a két audit parancssori kötegelt módját is kipróbáltuk.
- [x] A 860 soros mérés fix angol R&R-riportján az 5–9%-os MSA4 tűrésarány-próba 44 különböző eredményt adott 5,063% és 8,935% között, 42-es maggal. A program 778 megfelelő és 38 kihagyott vagy nem értékelhető sorhoz nem készített próbaadatot. Az eredeti fájl és a mérési lapok bájtra egyeztek. Ezek a próba számai, az eredeti mérés eredményét a változásnaplóban találod.
- [x] A menüváltásokat és két tömeges kijelölést helyettesítő vezérlőkkel próbáltuk. Valódi ablakot ebben a környezetben nem tudtunk megnyitni.
- [ ] Windows alatt futtasd a `python ezmiez_gui.py --build` parancsot, majd az elkészült programot próbáld ki konzol nélkül. Nézd meg a gombokat és a görgetést kis kijelzőn és nagyított betűkkel is. Próbáld ki a keresést, a Ctrl és Shift kijelölést, a közös és külön célokat, a saját teendőt és a megszakítást. Mindkét nyelvű sablonnal nyisd újra az elkészült riportot Excelben.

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

## Mit írjak fel egy próbáról?

A verziót, a sablon nevét és ellenőrzőösszegét, a bemenet személyes adatok nélküli azonosítóját, a tűrésbeállítást, a gép adatait, az elvárt és kapott eredményt, a döntést, a bizonyíték helyét és az esetleges hibajegyet. Az éles mérési adat maradjon a jóváhagyott helyen, nyilvános helyre ne kerüljön.

Akkor kezdődhet az éles használat, ha minden P0-pontot igazoltunk vagy a felelős írásban indokolta a kivételt, a hét sablon és a programok ugyanahhoz a verzióhoz tartoznak, és vissza is tudunk állni az előzőre.

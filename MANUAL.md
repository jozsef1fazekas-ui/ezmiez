# Olvass el – Cpk, R&R meg ami a kettőhöz kell

**Ezmiez rev1.1** · [Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Rövidítések](ABBREVIATIONS.md)

„Átküldtem az Excelt.” Jó, de melyiket? Nyisd meg. Ha egy sorban ott a gyári szám, az időpont, aztán jobbra a világ összes feszültsége, valószínűleg a teszter exportját kaptad meg. Ha már a Cpk-görbén vagy a RECAPITULAT fülön nézelődsz, kész a riport.

| Amit kaptál | Ezzel kezdd | Mi lesz belőle? |
| --- | --- | --- |
| Tracey vagy Wide Excel, esetleg .dcl-ek | **RIPORT KÉSZÍTÉSE → Mért adatok** | A gépnél mért értékekből készülő riport |
| Kész Cpk- vagy R&R-Excel | **AUDIT → Csak ellenőrzés** | Új összesítő a másolatban vagy külön Excelben |
| Egyetlen mérési esemény CSV-je | **RIPORT KÉSZÍTÉSE → CSV-próba** | Szimulált riport a megadott célokkal |

Mindegyiknél válaszd ki a **Cpk** vagy az **R&R** gombot is. Ha száz .dcl-t kaptál, kérdezz rá, hány különböző panel volt. A fájlok számából ez még nem derül ki.

## Három dolog, amit indítás előtt nézz meg

1. **Mit ír a színes sáv?** A CSV-próbánál a **SZIMULÁCIÓ** feliratot keresd. Ha a valódi méréseket szeretnéd feldolgozni, kattints a **Mért adatok** gombra.
2. **Mi van a listán?** A különböző Excel-exportok együtt látszanak, de külön futnak. Az egy mappából kijelölt .dcl-eket egy vizsgálatnak veszi a program.
3. **Hova mented?** Adj meg a bemeneti mappán kívüli célmappát. Így a következő körben a saját tegnapi eredményedet nem olvasod vissza véletlenül.

Ha a régi ablakot látod, nézd meg, melyik fájlt indítja a parancsikon. A [változásnaplóban](CHANGELOG.md) egymás mellett találod a két menüt.

## Először is indítsuk el valahogy

Ha megvan az `Ezmiez.exe`, kattints rá kétszer. Ha a Python-fájlokat kaptad meg, a programok mappájában nyiss egy PowerShellt. Az első sort csak telepítéskor kell lefuttatni. A másodikkal indul az ablak.

```powershell
python -m pip install openpyxl lxml pandas
python gui.py
```

Pythonból legalább 3.10 kell, Tkinterrel. Indítsd el a [gui.py](gui.py) fájlt a projekt mappájából. A két auditot meg a [csv_study.py](csv_study.py) fájlt tedd mellé. Ha riportot is gyártasz, kell még a két generátor, az `rr_layout.py`, a közös tűrésmodul a JSON-nal, a két Excel-átalakító meg a `dcl_groupper_for_randr.py`. A [főoldalon](README.md) ott a lista.

**F1** vagy **101 • Súgó**. Akkor is működik, ha a gép a világ végén van, és a hálózatot csak hírből ismeri.

### Már megvan a riport, csak rá kéne nézni

1. Kattints az **AUDIT** gombra, mellette válaszd a **Cpk** vagy az **R&R** gombot. Egy futásban azonos típusú riportokat válassz.
2. Az **Excel hozzáadása** ablakban Ctrl-lal egyszerre több fájlt is kijelölhetsz. Korábban ellenőrzött másolatot is hozzáadhatsz. Ha a tegnapit is hozzáadtad, jelöld ki, aztán **Kivétel**. Csak a kijelölt sorok kerülnek le a listáról. Az **Ürítés** az egész aktuális listát kiüríti. A fájlok és a mappák a helyükön maradnak.
3. Ha a méréseket szeretnéd átnézni, hagyd a **Csak ellenőrzés** beállítást. A Cpk minimumát üresen hagyhatod. Ilyenkor a program az egyes fájlok saját célját használja. Az R&R alapból 10%-tól jelez.
4. A **Mentés ide** mezőben válassz mappát, aztán kattints a **Cpk-audit indítása** vagy az **R&R-audit indítása** gombra. Minden futás külön könyvtárat, minden bemenet külön sorszámozott almappát kap. Két azonos nevű fájl is elfér így.

A **További beállítások → Fájllista** megmutatja a teljes útvonalakat. Így még indítás előtt kiderül, ha a tegnapi mappából választottál. Cpk-nál a **Mérési lap** mezőbe bemásolhatod a fül pontos nevét. Ha riportonként más a név, hagyd üresen.

A **Cpk-cél soronként** az audithatár alatti sorokhoz külön minimumot kér. Üres alapcélnál a program 0,02-t ad a határhoz. Ha már a konkrét jellemzőnél jársz, üres mezővel és Enterrel kihagyhatod. A minimum fölé is mehet a próba. Ha több mint 0,03 az eltérés fölfelé, a program rákérdez, megtartod-e. Ha felső határ is kell, válassz tartományos próbát.

### Mit írjak az indítás után megjelenő ablakba?

Mondjuk az előírás szerint az NDC minimum 5. Beírod az 5-öt, **Indítás**. Ha eddig 2 volt, most is 2 lesz, csak külön szól érte a program. Nem kell a többi rubrikába is beírni valamit, ha már egyszer ott van. Amit üresen hagysz, arra a megszokott ellenőrzés marad.

Ha semmi külön kérés nincs, válaszd ki, hova kéred az összesítőt, aztán **Határok kihagyása**. A főablakban megadott Cpk- és R&R-határt ettől még figyeli. Amit itt beállítasz, az az egész listára vonatkozik.

| Mező | Mit jelent? | Ha üresen hagyod |
| --- | --- | --- |
| NDC | Legalább hány csoportot tudjon megkülönböztetni a mérőrendszer? | Az audit 5-öt használ. |
| DR, SICC | A megkülönböztethetőség további mutatói. A SICC arányszám, például 0,90. | A program kiszámolja őket, külön alsó határt nem ad hozzá. |
| EV, AV | Az ismétlések és a mérők közötti eltérés felső határa százalékban. A study és a tűrésarány elérésekor már jelez. | A főablak R&R-határa érvényes. A varianciaarány szabálya változatlan. |
| Cp, Cpl, Cpu | Külön minimum a teljes tűrésmezőre, az alsó és a felső oldalra. | A korábbi Cpk-ellenőrzés marad. |

Ha NDC-re 7-et írsz be, és a mérésekből 4 jön ki, a program jelzi az eltérést. A számított eredmény továbbra is 4. A megadott határok az ellenőrzést szabályozzák. A próba célját a főablakban megadott sáv határozza meg.

- **Új munkalap a riport másolatában** – az eddigi lapokat is megtartod. Ha később újra ellenőriznéd az eredményt, ezt válaszd.
- **Külön Excel-fájl, a mérési lapok nélkül** – minden bemenethez saját összesítő készül. Ha próbát is kértél, a tesztlap cellánként megmutatja a forrásértéket és a próbaértéket. Erre figyelj, ha továbbküldöd a fájlt. Újabb audithoz az eredeti riportot vagy a teljes másolatot használd.

R&R-nél az **Intézkedési terv áttekintése** megmutatja a jelzéseket. Kattints egy sorra, és alul elolvashatod az okot meg a javasolt teendőt. Írd be a keresőbe például az EV-t. A **Minden látható sor** gombbal egyszerre kijelölheted a találatokat. A **Javaslat elfogadása** minden sorhoz a saját javaslatát írja be. A **Saját teendő** ugyanazt a szöveget adja a kijelölt sorokhoz. Amiről még nem döntöttél, nyitott marad. Ha most csak az eredmények kellenek, indítás előtt vedd ki a pipát.

### Miért szól a program, ha magas a Cpk?

Az R1, R2, R3, R4 Cpk-ja 2 körül van, az R5-é meg 9. Ennyivel jobb ellenállást sikerült venni az ötödik helyre? Lehet. Azért mielőtt megdicsérjük a beszerzést, nézd meg a **Kiugró értékek** táblán az R5-öt. Keress rá a nevére és a mutatóra is, mert több sorban is ott lehet. Egyezik a tűrés? Ω vagy kΩ? Mit tud a műszer, és hány tizedest mentett el a teszter?

A program a névből felismerhető fényáramokat, ellenállásokat és kapacitásokat külön kezeli. Csak ugyanazon riport azonos határú sorait hasonlítja össze. Cpk-nál egyeznie kell a mintaszámnak, R&R-nél a feltüntetett egységnek és a külön megadott tűrésszélességnek is. Az ismeretlen vagy külön alkalmazhatósági jelölésű sorokat kihagyja az összehasonlításból. A Cpk- és a három R&R-arány mindegyike külön csoportot kap.

Legalább négy **másik** érték kell. A program ezek mediánját veszi, majd hozzáadja a medián abszolút értéke, a mediántól mért abszolút eltérések mediánjának 4,4478-szerese és 0,000000001 közül a legnagyobbat. E fölött jelez. Ez egy ellenőrzési ötlet, nem jóváhagyási szabály. A név alapján felismert csoportokat ellenőrizd a rajz alapján is.

### Van nyolc Excelem. Mind a nyolcnál pötyögjem be ugyanazt?

Dehogy. Add hozzá mind a nyolc R&R-riportot, aztán **Csak az eltérők**. Maradjon a 10%-os határ. Válaszd az **MSA4 · tűrés %** sort, alulra írj 5-öt, felülre 9-et. A 8%-oshoz hozzá se nyúl. A 12%-oshoz megpróbál 5 és 9% közé eső próbaadatot csinálni. A következőnél is ebből a sávból választ, így nem lesz az egész oszlop egyforma.

Cpk-nál ugyanígy működik. A minimum például 1,67, a próba tartománya 1,70–2,00. A **Mag** mezőt hagyd üresen, ha nem akarod pontosan megismételni a próbát. Ugyanahhoz a bemenethez és beállításhoz például a 42-t újra megadva megismételheted a célok kiválasztását.

### A LED-ekhez mást szeretnék, mint az ellenállásokhoz

A **Kézi kiválasztás** pont erre való. Indításkor riportonként kapsz egy listát. Az **Állapot** a Cpk vagy a kiválasztott R&R-mutató alapján mondja meg, mi fér bele. A **Próba** oszlopban elsőre mindenhol az van, hogy kimarad. Ez így jó, még nem mondtad meg neki, mi kell.

- Írd be a keresőbe, hogy `LED`. Ha mind kell, **Minden látható sor**. Ha csak kettő, Ctrl-lal kattints rájuk. Shift-tel egy egész blokkot is kijelölhetsz. Két egyforma névnél a **Hely** oszlopot nézd.
- Írd be a két határt, aztán **Beállítás a kijelöltekre**. Most töröld ki a keresőből a LED-et, keresd meg az ellenállásokat, és ugyanez még egyszer a másik két számmal.
- A keresés csak elrejti a többi sort. Ha tényleg kizárólag a kijelölt sorokhoz szeretnél próbaadatot, kattints a **Csak a kijelöltek** gombra. A **Kihagyás** a kijelölt sorokat veszi ki a próbából.
- A **Próba indítása** előtt nézd meg, hány sor maradt bent. A végén jelöld ki az elkészült fájlt, és nyisd meg a **Próbaeredmények** táblát. Egymás mellett látod az eredeti értéket, a célt és a visszaszámolt próbaeredményt.

### Már megfelelő sorhoz is kérhetek próbát?

Igen. A **Kézi kiválasztás** módban vedd fel a sorok közé, vagy válaszd a **Minden értékelhető sor** módot az egész listához. Például 10%-os határ mellett egy 8%-os R&R már megfelelő. Ha ehhez is kérsz próbát, a program megmutatja a riport nevét, a határt, az érintett sorokat, a mért értékeket és a kért tartományokat.

- **Megfelelők kihagyása** vagy Enter – a többi kiválasztott sorral folytatod.
- **Ezekhez is kérek próbát** – a felsorolt jellemzőkhöz is készülhet külön próbaadat. A program minden riportnál külön rákérdez, ha van ilyen sor.
- **Megszakítás** – leállítja a futást. A korábban elkészült másolatok megmaradnak.

A terminálban a kötegelt próba továbbra is kihagyja a megfelelő sorokat.

A kért sáv mellett más mutatókat is ellenőrzünk. R&R-nél a kerekített próbát ugyanazzal a számítással újra végignézzük. Többek között az EV, AV, GRR, NDC, DR, SICC, a szabályozási jelzések és az elérhető összevont képesség is számít. Cpk-nál a Cp, Cpl, Cpu és Cpk mellett a szórás, a terjedelem, az átlagos mozgó terjedelem, a minőségi tartalék és a grafikon kilógó pontjainak száma is védett, ahol ezek értelmezhetők.

Ha nem találunk megfelelő próbát, a sorban `NO_VALID_SAMPLE` jelenik meg. Nézd meg a **Notes** oszlopot is. Ilyenkor nem írunk ki rosszabb próbaadatot. A védelem az ellenőrzött mutatókra vonatkozik. Az átlag például elmozdulhat. A mért adatok, a statisztikai képletek és az Excel színezése megmaradnak. A külön tesztlap eredményeiből ne hozz termékjóváhagyási döntést.

**Két külön jóváhagyás van.** Egy 7%-os R&R-hez kérhetsz próbát úgy is, hogy az eredmény 6% legyen. Ilyenkor a program azért kérdez rá, mert a 7% már megfelel. Ha 15%-ot kérsz, az már romlás is. Az első igened erre még nem ad engedélyt.

### Direkt rosszabb próbát szeretnék. Lehet?

Lehet. Mondjuk a C1-nél 7% az R&R, és érdekel, mit csinálna az Excel 15–18%-nál. Fent **AUDIT → R&R**, aztán **Kézi kiválasztás**. Add meg a két számot, és pipáld be, hogy **Romló mutatókat is mutasson jóváhagyásra**. Cpk-nál ugyanígy kérhetsz alacsonyabb értéket.

Két külön kérdésre számíts. A C1 most megfelel, tényleg szeretnél hozzá próbát? Ha igen, és csak romlással sikerül a próba, jön egy lista. Balról a régi érték, jobbról az új. Lehet, hogy az R&R mellett az NDC is leesne. Ezt soronként eldöntheted.

- **Kihagyás** – ennél a jellemzőnél nem mentjük el a rosszabb mintát. A többivel megyünk tovább.
- **Romlással is kérem a próbát** – a külön próbalapon a sor `SYNTHETIC_DEGRADED` jelölést kap. A **Notes** oszlopban látod, mi romlott.
- **Megszakítás** – leállítja a futást.

A program először mindig romlás nélkül próbálkozik. A pipa alapból üres. A terminálban a régi védelem maradt. Ha valamit a megadott pontossággal nem lehet előállítani, a pipától se fog menni.

### Hova írjam a termék nevét meg az azonosítót?

Indítsd el a riportkészítést. Amikor a program a fejléchez ér, felugrik egy ablak. Felül látod, melyik fájlnál vagy mappánál jársz.

- **Cpk** – a termék megnevezése és a mérőeszköz azonosítója kell. Ha a gépre az van írva, hogy `000081`, a nullákat is írd be. Megmaradnak az Excelben.
- **R&R** – a termék neve, a termékazonosító és a mérőeszköz neve kell. Mindkét összesítőn ugyanazt fogod látni.

Három almappád van, három külön termékkel? Hagyd üresen a pipát. Mindegyik előtt kérdezni fog. Ha mindháromhoz ugyanaz a fejléc kell, pipáld be, hogy **Ugyanez a fejléc kell a futás összes további riportjához**. A következő indításnál újra megkérdezi.

CSV-próbánál is kéri az adatokat. A terméknév elé odakerül a `SYNTHETIC_TEST_ONLY` jelölés. Ha csak egy kész riportot auditálsz, nem kell újra bepötyögni semmit a fejlécből.

### CSV-próba – egyetlen panelt mértem, honnan lesz ebből harminc?

Mérésből sehonnan. Viszont ha az a kérdés, hogy nézne ki a riport harminc darabbal, azt ki lehet próbálni.

1. **RIPORT KÉSZÍTÉSE → Cpk → CSV-próba → + CSV hozzáadása**. A pirosas sávban ott kell lennie, hogy **SZIMULÁCIÓ**. Válassz magyar vagy angol Cpk-bázist.
2. A darabszám legyen mondjuk **30**. Legalább 2, legfeljebb 200 lehet. Cpk-nak írj be 1,70-et és 2,00-t. Ha pontosan 1,80 érdekel, írd be mindkét helyre. A **Cp** maradhat üresen. Ha beírod, csak kétoldali tűrésnél használjuk. Ha 1,80-as Cpk-t kérsz és mellé 1,50-es Cp-t, az nem fog összejönni. A Cpk legfeljebb akkora lehet, mint a Cp.
3. **Cpk-próba készítése**. Először nézd át a határokat. A használható sorok itt rögtön benne vannak a próbában. Szűrj mondjuk a LED-ekre, jelöld ki őket, írd át a célokat, aztán **Beállítás a kijelöltekre**. Ha a többire nincs szükség, **Csak a kijelöltek**. A **Kimaradók** alatt látod, mit nem tudunk használni.
4. A kész Excelben a **SYNTHETIC CSV** lapon találod az eredeti CSV-értéket, a célt, a visszaszámolt eredményt és a kihagyás okát. A többi lapon a mérések helyén generált számok vannak. A fájl neve is `SYNTHETIC_TEST_ONLY` kezdetű. Ezt ne add ki mérési jegyzőkönyvként.

R&R-nél ugyanitt **R&R** és R&R-bázis kell. A darabszám kötött. Tíz darab, három ember, fejenként három kör, plusz tíz EXTRA. Választhatsz régi tűrésarányt, MSA4 tűrésarányt vagy study %-ot. A megadott alsó és felső cél a kiválasztott arányra vonatkozik. Az **AV/GRR %** azt adja meg, hogy az AV a GRR mekkora része legyen. Például 25 azt jelenti, hogy az AV a GRR negyede. Az NDC-t és az AV/GRR-t is üresen hagyhatod.

**Ezt könnyű benézni.** Ha a tűréshez viszonyítva 5–9%-ot kérsz, mellé meg 5-ös NDC-t, a study % simán lehet 25 körül. Ha a study %-ot állítod be 5–9-re, ahhoz az 5-ös NDC már nem passzol. A program szól, ha a két cél kizárja egymást.

### Honnan tudja, hogy a CSV-ben mi micsoda?

A pontosvesszős, UTF-8-as fájlban az `ID1`, `ID2`, `Measure`, `Value`, `Low_limit`, `High_limit` mezőket együtt keresi. Az oszlopok sorrendje és a fejléc sorszáma mindegy. A TEST EVENTS táblában is van ID1 meg ID2, úgyhogy az a kettő önmagában kevés. Egy fájlba egy mérési esemény kerüljön. A 2D kód elejéről a nullákat ne vágd le.

A C1 mellett 10 nF van, a két határ 20 meg 20. A közös tűrésbeállítás százalékként olvassa, így 8–12 nF a vége. A D25_STOP_WAVE mellett 632 van, mellette 626 és 638. Ezek már kész határoknak néznek ki. Nézd meg az adatlapot. Ha az egész felsorolt csoportra igaz, válaszd az **Igen, abszolút határok** gombot. Ha nem biztos, **Ezek kimaradnak**. Külön szabályhoz a jóváhagyott tűrés-JSON-t válaszd ki. A közös fájlt a próba nem írja át.

A PASS szövegből, koordinátapárból vagy nulla szélességű tűrésből nem gyártunk szórást. Az egyoldali határ Cpk-hoz még jó lehet. Az itteni R&R-próbához mindkét határ kell. Egyetlen CSV-értékből nem lehet megmondani, javult vagy romlott-e a képesség. Ilyen összehasonlításhoz a méréseket tartalmazó riporttal indíts auditot.

### Még csak a forrásaim vannak meg

Fent **RIPORT KÉSZÍTÉSE**, mellette **Cpk** vagy **R&R**, alatta **Mért adatok**. Az Excelhez balra egy közös gomb van, a DCL-ekhez három. Ha van egy Wide Exceled meg egy mappányi .dcl-ed, add hozzá először az egyiket, aztán a másikat. Mind a kettő ott marad a listán. A Cpk-nak és az R&R-nek saját listája van, oda-vissza kattinthatsz közöttük.

Az egy mappából külön kijelölt .dcl-eket együtt dolgozza fel, akkor is, ha kétszer tallóztál. Másik mappa, másik futás. Egy kivétel van. Ha R&R-hez pont száz fájlt jelöltél ki a **DCL-fájlok** gombbal, azok több mappából is egy táblára kerülnek. Ha két vizsgálat .dcl-jei össze vannak ömlesztve egy helyen, előbb válaszd szét őket. A mappát meg a benne lévő fájlokat ne add hozzá egyszerre, mert kétszer fogod feldolgozni ugyanazt.

| Mi van nálad? | Mit adj hozzá? |
| --- | --- |
| Tracey Excel | Az Excel gombbal add hozzá. A program felismeri a függőleges exportot. |
| Wide Excel (HVCH) | Ugyanazt az Excel gombot használd. A lap nevét csak akkor írd be, ha egyetlen Wide lapot szeretnél. |
| DCL-fájlok | Egy vizsgálat fájljait egy mappából. |
| DCL-mappa | Azt a könyvtárat, ahol közvetlenül a DCL-ek vannak. |
| Csoportosított DCL | R&R-nél a tíz kör közös mappáját. Cpk-nál az egymástól független gyártási minták mappáit tartalmazó könyvtárat. |

Száz R&R-fájlnál a [10 × 10-es táblán](README_RANDR.md) cserélhetsz két fájlt, két darabot vagy két teljes kört. A program csak jóváhagyás után használja a kiosztást.

### Tíz munkalapot kaptam. Tízszer kell betallózni?

Egyszer elég. Kattints az **Excel • automatikus felismerés** gombra. A program laponként nézi meg a fejlécet. Ha a jellemzők egymás alatt vannak a MI oszlopban, a Tracey olvasót használja. Ha a mérések jobbra sorakoznak a hozzájuk tartozó MIN és MAX oszlopokkal, a Wide olvasót. Egy munkafüzetben akár mindkettő lehet.

Indítás után nézd át a listát. A feldolgozható lapok már ki vannak jelölve. Ctrl-lal vedd ki, ami nem kell. A piros sor mellett látod, miért marad ki. Az üres, rejtett és ismeretlen lapokat a program nem dolgozza fel. Minden kiválasztott, jóváhagyott lap saját mappát és riportot kap.

- **Mérés vagy darab?** Az egyik lapon ötven mérés van, de csak huszonkilenc gyári szám. Cpk-nál válaszd ki, hogy minden darabról az első vagy az utolsó mérést használod. A döntést a mérési terv alapján hozd meg. Ha nem tudod, melyik kell, hagyd ki a lapot.
- **Kevés a darab?** Az ablak rákérdez, ha a beállított darabszámnál kevesebb van, vagy harminc alatt maradtál. A harminc egy figyelmeztetési határ. Hogy az adott vizsgálathoz mennyi kell, azt az előírásból nézd meg. Egyetlen gyári számmal nem indul a Cpk.
- **Ugyanaz a tíz darab ment körbe?** Kilenc vagy tíz ismétlésnél ellenőrizd az R&R módot. Ha minden gyári szám egyszer fordul elő, a teljes R&R-hez hiányoznak az ismétlések. Válts vissza a megfelelő módra és ott add hozzá a forrást.
- **Más a név?** A 7D és a 8D két külön jellemző lehet. Ha igazoltan külön sorra valók, válaszd a külön sorokat. Ahol az adott mérés hiányzik, üres marad a helye. Ha más a tesztprogram, válassz egyetlen változatot vagy hagyd ki a lapot.
- **Más a tűrés?** A **Mindig kérdezzen** beállításnál látod az előfordulások számát és a kiszámolt határokat. Csak akkor válassz közös határt, ha mindegyik darabra ugyanaz az igazolt előírás érvényes. Ha a névleges érték is eltér, a program nem ajánl közös tűrést. A nyers adatok megmaradhatnak számítás nélkül.

A **Csak a bemenet ellenőrzése** alatt a `sheets.csv` mutatja meg, hány sorozatot talált a program. A laponkénti `serial_counts.csv` a gyári számokat, a `differences.csv` a jellemzők és előírások eltéréseit tartalmazza. A `decisions.csv` a felhasznált fájlokat és a döntéseket sorolja fel. Az `original` mappában ott az összes beolvasott mérés. A `selected` mappában a riporthoz kiválasztott másolatok vannak. Az eredeti Excelhez nem nyúlunk.

### Mi az a két szám az egyik LED-nél?

A mintában a `4D1_CIEX` mellett ez áll egyben, `0.3494_0.3645`. Az első szám az X, a második az Y. Ha külön szeretnéd látni őket a riportban, a **Mért adatok** alatt hagyd bent a **Chroma ellenőrzése és X/Y bontás felajánlása** pipát. Cpk-nál és R&R-nél is működik. Az Excel-exportból előbb elkészülnek a DCL-ek. R&R-nél előbb hagyd jóvá a körök sorrendjét.

1. Indítsd el a riportkészítést. Az ablakban az első X és Y értéket látod mintának. A darabszám megmutatja, hány párra lesz érvényes a döntésed.
2. Jelöld ki a kívánt sorokat. Ctrl-lal többet is választhatsz. Ha mindegyik kell, **Mind kijelölése**, majd **Kijelöltek bontása**. Az azonos nevű sorok az egész vizsgálatban együtt változnak.
3. A példában a `4D1_CIEX_X` értéke 0.3494, a `4D1_CIEX_Y` értéke 0.3645 lesz. A **Maradjon egyben** gombbal minden pár az eredeti alakjában megy tovább. A **Mégse** leállítja a futást.

A program a `CIEX`, `CHROMACITY` és `CHROMATICITY` nevű, illetve ilyen végződésű optikai sorokat ismeri fel. Ha a párhoz már megadtak névlegest vagy tűrést, azt a sort kihagyja a bontásból. Ugyanez történik, ha a bontás után egy sorszámhoz kötött tűrés másik jellemzőre kerülne. Ha egyetlen fájlban hibás a pár, a többi fájlban is egyben marad az adott jellemző. A szokatlan színkoordinátákat jelzi, a számokat meghagyja.

A bontott másolatok és a belőlük készített riport a futás sorszámozott mappáján belül a `chroma_xy` könyvtárba kerülnek. Az eredeti méréseket ott találod, ahonnan betallóztad őket. A `dcl_audit.csv` soronként mutatja a döntést, a `dcl_chroma_summary.csv` fájlonként összesít. A **Csak a bemenet ellenőrzése** ezeket elkészíti, de semmit sem bont szét. A kész Excel auditja és a CSV-próba ettől független.

**További beállítások** alatt ezeket találod.

- **Csak a bemenet ellenőrzése** – Cpk és R&R esetén is működik sablon és fejléc nélkül. A célmappában nyisd meg a naplót. A program másolatokon dolgozik, és az ellenőrző CSV-ket is elmenti. Ha megtartanád a jóváhagyott sorrendet, a riporthoz a kapott `rr_rounds` mappát add hozzá **Csoportosított DCL**-ként.
- **Határok** – egyező alsó és felső határnál a Normál megtartja az adatot. A Régi – elfogadás ugyanígy működik. Szigorú módban a program megáll.
- **Eltérésnél** – ha az előírás változik, kérdezzen rá, csak a nyers adatot tartsa meg vagy hagyja ki a jellemzőt. Az utóbbi kettőt indításkor az egész listára hagyod jóvá.
- **Várt darab (Cpk)** – ennyi külön darabra számítasz Excel-laponként. Ha 50-et vártál és 48 jött, a program szól. A maradék kettőt nem találja ki.
- **Hiányos R&R** – ha tudod, melyik hely maradt üresen, előnézetet kérhetsz. Hiányos alapmérésből ne adj ki eredményt.

A program megjegyzi a határok és az eltérések kezelését, az időforrást, a várt darabszámot, a Cpk-lap nevét és az alapcélt. Windows alatt ezeket a `%APPDATA%\cpk_rr\gui.json` fájlban találod. A hiányos R&R-t újraindítás után külön engedélyezd.

Tallózd be a megfelelő magyar vagy angol Excel-sablont. A közös tűrésbeállítást csak akkor válaszd ki külön, ha másik jóváhagyott JSON-t használsz. A célmappa legyen a bemeneti mappán kívül.

Lent kattints a **Cpk-riport készítése** vagy az **R&R-riport készítése** gombra. A program meghívja a `cpkmain.py` vagy az `rrmain.py` fájlt. A lista mellett látod, hány külön futás lesz. Egy futásból több Excel is kijöhet, például ha a Cpk-hoz három almappát adtál meg egyben.

R&R-nél ellenőrizd a darabok és a körök sorrendjét, mielőtt jóváhagyod a másolást. A tíz külön mappába rendezett sorozatnál is vesd össze az azonosítókat a mérési naplóval. A Cpk-hoz ne használd fel ugyanannak a tíz terméknek az ismételt méréseit.

Az elkészült riportot nyisd meg Excelben, számoltasd újra, mentsd, majd zárd be. A **Tovább az auditba** gombbal átviheted a kijelölt riportokat. Kijelölés nélkül az összes sikeresen elkészült riport átkerül. Ha egy fájl hibás, a sorára duplán kattintva megnyílik a napló.

### Egyetlen Windows-programot szeretnék

A Windowsos gépen, a források mappájából indítsd. A telepítéshez a fenti csomagok is kellenek.

```powershell
python -m pip install pyinstaller
python gui.py --build
```

A kész programot a `dist` mappában keresd `Ezmiez.exe` néven. A mellette lévő `tolerance_config.json` fájlt a fordítás csak akkor másolja oda, ha még nincs ott. Ellenőrizd, hogy a jóváhagyott változatot használod. Az Excel-sablonokat továbbra is külön válaszd ki. A Windowsos fordítás és a képernyős próba a [nyitott ellenőrzések](TODO.md) között szerepel.

## Mit hova másoljak?

A példában a programokat a `C:\Ezmiez` mappába tettem. Nálad lehetnek máshol. A PowerShellt ott nyisd meg, ahol a programok vannak. A `--root` után annak a mappának a nevét írd, ahol a mérések vannak.

- A `cpkmain.py` és az `rrmain.py` mellé tedd oda a `tolerance_policy.py` és a `tolerance_config.json` fájlt. Az R&R-hez az `rr_layout.py` is kell.
- Az `rr_measurement_audit.py` és a `cpk_measurement_audit.py` fájlt együtt másold át. Az R&R is használja a Cpk-program egyik függvényét.
- A `templates` mappába a kibontott XLSX-ek kerülnek. A [fájlneveket itt tudod ellenőrizni](README_TEMPLATES.md).
- A DCL-ekről legyen egy érintetlen példányod. Az átalakítást és a rendezést másolaton próbáld ki.

Ha Pythonból futtatod, első alkalommal telepítsd a csomagokat. Ha EXE-t kaptál, ezt ugord át.

```powershell
python -m pip install openpyxl pandas lxml
```

Ha egyetlen nagy Excelt kaptál, nézd meg, merre sorakoznak a mérések. Ha egy sor egy tesztfutás, és jobbra ismétlődik a MIN, az érték és a MAX, [innen folytasd](README_WIDE_EXPORT.md). A függőleges Tracey fájlhoz a [Tracey-átalakító](dcl_from_traceymain.py) kell.

## Melyik bázist válasszam?

A BASE az az Excel, amiből a program a riportot készíti. Először nézd meg a menüben a fájl **teljes útvonalát**. Hiába cserélted ki a saját gépeden, ha a program a hálózatról vette elő a régit.

| Cpk-menü | Sablonfájl |
| ---: | --- |
| 1 | `base_Cpk_6sigma_EN.xlsx` |
| 2 | `base_Cpk_configurable_target_EN.xlsx` |
| 3 | `base_Cpk_configurable_target_HU.xlsx` |

| R&R-menü | Sablonfájl |
| ---: | --- |
| 1 | `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` |
| 2 | `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` |
| 3 | `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` |
| 4 | `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` |

Ha arra vagy kíváncsi, mekkora a mért szórás, válaszd a fix változatot. Ha azt néznéd meg, mekkora szórással férnél bele az előírt Cpk-ba, válaszd a beállíthatót. A magyar és az angol változatban ugyanazt számolod.

## Cpk, ha minden fájl egy másik panel

1. Másold az azonos termékhez és tesztprogramhoz tartozó DCL-eket a `C:\Measurements\CPK\DEMO_LED` mappába. Ha két gyártást külön akarsz látni, legyen két külön mappád.
2. Nézd meg, nincs-e alatta egy `mentés` mappa a tegnapi fájlokkal. A program oda is benéz.
3. Futtasd a következő parancsot. A termék nevéhez a példában `DEMO_LED` kerül. A mérőeszköz azonosítóját a gépről vagy a naplóból vedd.
4. A `Cpk_DEMO_LED.xlsx` mellett nyisd meg a `cpk_sources.csv` fájlt. Ha 50 darabot mértél, itt is 50 elfogadott fájlt keress. Ha kevesebb van, a `cpk_dcl_filter_audit.csv` megmondja, mi maradt ki.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\DEMO_LED" --template ".\templates\base_Cpk_configurable_target_HU.xlsx"
```

A `Characteristic chart` lapon a B3-ban válassz egy ismerős alkatrészt. B7 és D7 a két tűréshatár. B5 a kapott Cpk. A beállítható sablonon B8 az elvárt érték. Ha B8-at átírod, a cél változik. A tegnap legyártott ötven panel ettől pont olyan marad, amilyen volt.

## R&R, ha ugyanaz a tíz panel jár körbe

Írd rá a darabokra, hogy 1, 2, …, 10. A kilences a harmadik körben is a kilences legyen. Ha közben valaki megfordította a tálcát, jobb most észrevenni, mint a riportból kitalálni, mitől lett ekkora a szórás.

| Könyvtár | Kör | Fájlok |
| ---: | --- | --- |
| 1 | A1 | `01.dcl`–`10.dcl` |
| 2 | A2 | `01.dcl`–`10.dcl` |
| 3 | A3 | `01.dcl`–`10.dcl` |
| 4 | B1 | `01.dcl`–`10.dcl` |
| 5 | B2 | `01.dcl`–`10.dcl` |
| 6 | B3 | `01.dcl`–`10.dcl` |
| 7 | C1 | `01.dcl`–`10.dcl` |
| 8 | C2 | `01.dcl`–`10.dcl` |
| 9 | C3 | `01.dcl`–`10.dcl` |
| 10 | Kiegészítő | `01.dcl`–`10.dcl` |

**A mappa a kör, a fájl a darab.** A `3\09.dcl` az A kezelő harmadik körében a kilences darab mérése. Ha már rendezve kaptad a fájlokat, nézz bele ugyanannak a darabnak három fejlécébe. Régi fájlneveknél a program teljes kör esetén név szerint rendez. A sorszámot ilyenkor az azonosítóval is ellenőrizd.

Ha még egy kupacban van minden, használd a [rendezőt](dcl_groupper_for_randr.py). Az alábbi példa akkor jó, ha a fejlécben szereplő mérési idő megbízható. Ha wide exportból indultál, használd a `filename` beállítást.

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\RR\DEMO_LED" --time-source header --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\RR\DEMO_LED" --time-source header
```

Nézd át az `rr_grouping_manifest.csv` és az `rr_exclusions.csv` fájlt. Az `extra` mappába félretett fájlokat a program nem számolja bele a tizedik körbe.

### Előbb egy próba

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --check --no-pause
```

Ha minden megvan, `90/90` alapmérést és `10/10` kiegészítő mérést látsz. A `--check` után ne keresd az új Excelt, mert ilyenkor csak az ellenőrző fájlok készülnek el. Az `rr_sources.csv` mutatja meg, melyik fájl melyik sorba kerül.

### Most jöhet a riport

```powershell
python .\rrmain.py --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --template ".\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx"
```

Add meg a termék nevét, azonosítóját és a mérőeszköz nevét. Ha a terméknév `DEMO_LED`, a riport `RR_DEMO_LED.xlsx` lesz.

| Hova kattints? | Mit nézz meg? |
| --- | --- |
| `RECAPITULAT MSA4` | A K oszlopban a 6σ-s tűrésarány, mellette az értékelés. |
| `RECAPITULAT` | Ugyanannak a jellemzőnek a régi VALEO/QS9000 eredménye. |
| `FICHIER DE MESU` | A kiválasztott oszlop 5–94. sorában a 90 alapmérés, alatta a plusz tíz. |
| `GRAPHIQUES MSA` | B3-ban válaszd ki a jellemzőt. Azonos névnél a sorszám dönt. |
| `RR NONMEASUREMENT` | Ha létrejött, itt találod például a szövegként megtartott azonosítókat. |

## Miért kérdez rá a tűrésre?

Tegyük fel, hogy az egyik fájlban 5,2 Ω áll, a másikban 5,6 Ω, a jellemző neve pedig ugyanaz. Lehet, hogy közben másik termékre álltatok át. Nézd meg a rajzot és a tesztprogram verzióját, mielőtt választasz.

| Válasz | Hatás |
| --- | --- |
| `Y` / `I` | Megtartás nyers adatként. Nincs numerikus minősítés az eltérő jellemzőre. |
| `S` / Enter | Jellemző kihagyása, eredeti pozíció megőrzésével. |
| `N` | Az aktuális riportkészítés leállítása. |

A `[GRAVIR]` sorban gyakran maga a felirat változik darabonként. Ha ellenőrizted, hogy tényleg azonosító, a `--ignore-gravir-identifier` kapcsolóval megőrizheted szövegként. Az ellenállások tűrését ettől még ugyanúgy nézd át.

| Kapcsoló | Hatás |
| --- | --- |
| `--root PATH` | Mérési gyökérkönyvtár. |
| `--template PATH` | Sablon kiválasztása menü nélkül. |
| `--template-dir PATH` | Elsődleges sablonkönyvtár. |
| `--tolerance-config PATH` | Egyedi tűréskonfiguráció. |
| `--characteristic-mismatch ask` | Interaktív döntés (alapértelmezett). |
| `--characteristic-mismatch include` | Eltérő jellemző megtartása nyers adatként. |
| `--characteristic-mismatch skip` | Eltérő jellemző kihagyása. |
| `--ignore-gravir-identifier` | Felismert GRAVIR-azonosító nyers megtartása. |
| `--accept-inferred` | Korábbi futtatásokkal kompatibilis kapcsoló. |
| `--strict-limits` | Leállítás felülvizsgálandó specifikációnál. |
| `--check` | Cpk és R&R bemeneti ellenőrzése riport nélkül. |
| `--allow-incomplete` | Csak R&R: hiányzó mérési helyek engedése. |
| `--quiet` | Hibakeresési üzenetek csökkentése. |
| `--no-pause` | Nincs külön várakozás kilépéskor. Az interaktív kérdések megmaradnak. |
| `--help` | Az adott verzió tényleges kapcsolói. |

## Mit kezdjek azzal, ha jelez az audit?

A kész Excelt nyisd meg, nyomj `Ctrl+Alt+F9`-et, mentsd, majd zárd be. Ha csak listázni szeretnél, kezdd az első paranccsal. A második már kérdezni is fog.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
python .\rr_measurement_audit.py "C:\Measurements\RR\DEMO_LED\rr_rounds\RR_DEMO_LED.xlsx"
```

Az auditnak közvetlenül add meg a fájlt vagy a mappát. A `--root` a riportkészítőhöz tartozik. Ha csak az eredmények kellenek, a `--non-interactive` kihagyja az intézkedési kérdéseket.

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_AUDITED.xlsx` | Másolat új `RR AUDIT` lappal. A jelzéseket, javaslatokat és döntéseket tartalmazza. |
| `<riport>_FULL_AUDIT.csv` | Összes számított/diagnosztikai mutató, állapot, feltétel, cella, mentett érték és összehasonlítás. |
| `<riport>_FLAGS.csv` | A FLAG, REVIEW és UNDEFINED jelzések szűrt listája. |
| `<riport>_ACTION_PLAN.csv` | Interaktív döntések és dokumentált intézkedések. |

Nyisd meg a másolatban az `RR AUDIT` lapot. Háromszor van benne a C143? Nézd meg mellette a mutatót. Simán előfordul, hogy a rajz szerinti tűréshez képest egész jól mérsz, a tíz majdnem egyforma kondit viszont már az istennek se tudod szétválogatni. Mindegyik jelzéshez külön írd oda, hogy mit nézel meg.

| Jellemzőszintű válasz | Hatás |
| --- | --- |
| `a` | Összes felkínált intézkedés tervezettként rögzítése. |
| `s` | Összes jelzés halasztása. |
| Enter | Egyedi jelzésenkénti döntés. |
| `q` | Az adott riport kérdéseinek befejezése. |

Egyedi döntésnél az Enter elfogadja a javaslatot, `c` után beírhatod a sajátodat, `s` elhalasztja, `q` lezárja a kérdéssort. Ami kimaradt, `UNREVIEWED` marad. Attól, hogy felírtad a tervbe a befogó ellenőrzését, még ki kell menni a géphez és meg kell nézni.

### Ha a programot akarod kipróbálni

Indítsd el az egyik auditot kapcsolók nélkül egy interaktív terminálban. Enterrel a szokásos ellenőrzés indul, B-vel egyszer kér két számot, Q-val kilépsz. Ha több riportod van, az alábbi példákban a határokat már megadtuk.

```powershell
python rr_measurement_audit.py "C:\Measurements\RR" --range 5 9 --basis tolerance --seed 42
python cpk_measurement_audit.py "C:\Measurements\CPK" --range 1.70 2.00 --seed 42
```

Az `5 9` R&R-nél százalék. Az `1.70 2.00` Cpk-nál index, oda ne képzelj százalékjelet. A próbát a `RR SYNTHETIC TEST`, illetve a `SYNTHETIC TEST AUDIT` fülön találod. A teszter ettől még egyetlen panelt sem mért újra. Ha új mérés kell, irány a gép.

## Ha PyCharmból vagy EXE-ből indítod

PyCharmban a Run → Edit Configurations alatt külön beállítást készíts a két programhoz. A Parameters mezőbe a fenti parancsból csak a fájlnév utáni részt másold.

| Mező | Beállítás |
| --- | --- |
| Name | `Cpk – DEMO_LED` |
| Script path | `C:\Ezmiez\cpkmain.py` |
| Python interpreter | A telepített projektkörnyezet |
| Working directory | `C:\Ezmiez` |
| Parameters | `--root "C:\Measurements\CPK\DEMO_LED"` |

| Mező | Beállítás |
| --- | --- |
| Name | `R&R – DEMO_LED` |
| Script path | `C:\Ezmiez\rrmain.py` |
| Python interpreter | A projekt Python-környezete |
| Working directory | `C:\Ezmiez` |
| Parameters | `--root "C:\Measurements\RR\DEMO_LED\rr_rounds"` |

Ha EXE-t készítesz, a források mappájában futtasd ezeket. A `dist` mappába került EXE-k mellé másold a közös JSON-t és a `templates` mappát is.

```powershell
python -m pip install pyinstaller
python -m PyInstaller --onefile --console --name cpkmain .\cpkmain.py
python -m PyInstaller --onefile --console --name rrmain .\rrmain.py
python -m PyInstaller --onefile --console --name rr_measurement_audit .\rr_measurement_audit.py
python -m PyInstaller --onefile --console --name cpk_measurement_audit .\cpk_measurement_audit.py
```

Frissítés után próbáld ki a `--help` kapcsolót azon az EXE-n, amelyiket a parancsikon indítja. Ha a `--range` hiányzik az audit súgójából, még a régi verzió fut.

### Windows-parancsikon

A parancsikon Tulajdonságok → Cél mezőjében az EXE útvonala legyen idézőjelezve, a kapcsolók az idézőjel után kerüljenek.

```text
"C:\Ezmiez\dist\cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier
```

```text
"C:\Ezmiez\dist\rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier
```

### Ha BAT-fájlból indítanád

`Start_Cpk.bat`:

```bat
@echo off
"%~dp0cpkmain.exe" --root "C:\Measurements\CPK\DEMO_LED" --characteristic-mismatch ask --ignore-gravir-identifier --no-pause
pause
```

`Start_RR.bat`:

```bat
@echo off
"%~dp0rrmain.exe" --root "C:\Measurements\RR\DEMO_LED\rr_rounds" --characteristic-mismatch ask --ignore-gravir-identifier --no-pause
pause
```

A `%~dp0` a BAT helyét jelenti. A példában az EXE mellette van. A `pause` azért került a végére, hogy legyen időd elolvasni, mit írt ki.

## Ha elakadtál

| Mi történt? | Mit nézz meg először? |
| --- | --- |
| `NOT FOUND` | Megvan a kibontott XLSX az eredeti nevén? Próbáld teljes elérési úttal. |
| Nem tud menteni | Zárd be a régi riportot, és próbálj létrehozni egy fájlt a célmappában. |
| Nem stimmel a darabszám | Nézd meg a forráslistát. Ellenőrizd az almappákat és a kihagyott fájlokat is. |
| Üres az eredmény | Van elég szám? Van szórás? Jó a határ? Mentetted az Excelt újraszámolás után? |
| Az 51. jellemzőtől eltűnik az összesítés | Ellenőrizd együtt az `rrmain.py`, az `rr_layout.py` és a sablon verzióját. |
| Van szám, csak nincs szín | Nézd meg az Excelben, meddig ér a szabály. A [sablonleírásban](README_TEMPLATES.md) ott vannak a tartományok. |
| A mappában még ott a tegnapi Excel | Nézd meg a módosítás idejét és a futás utolsó sorát. Egy új CSV mellett is maradhat régi riport. |

## Mielőtt továbbküldöd

- [ ] A megfelelő termék, műszer, dátum és darabszám szerepel a riporton.
- [ ] Legalább egy sor tűrését és mértékegységét összevetetted a jóváhagyott adatlappal.
- [ ] R&R-nél a darabsorrendet és a kezelők beosztását a mérési napló is igazolja.
- [ ] Megnézted, mi maradt ki, és miért. A `FAIL` eredményeket is megőrizted.
- [ ] Újraszámoltad, mentetted és újranyitottad a fájlt. A nyomtatási képen a megfelelő jellemző látszik.
- [ ] A mért adatokból készült riportot választottad ki. A `SYNTHETIC_TEST_ONLY` példány a tesztmappában maradt.

# Mit tud az első változat?

**Ezmiez 1.0** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

## Mi változott az ablakban?

Az új cím **cpk+rr ( és más bullshit)**. A felső sáv mérőskálát kapott. A sárga gombok mutatják, hogy éppen melyik feladaton dolgozol.

Most már megfelelő Cpk- és R&R-sorhoz is kérhetsz próbaadatot. Kijelölhetsz néhány sort, vagy bevonhatod az összes értékelhető jellemzőt. A program külön megmutatja, melyik érte már el a határt. Te döntesz, hogy ezekkel is folytatod-e. A jóváhagyás után is érvényesek a többi mutatóra vonatkozó ellenőrzések. Az eredeti mérések megmaradnak.

## Mi segít az auditnál?

- **101 • Súgó** – az F1 gombbal is előhívhatod a magyar útmutatót.
- Indításkor külön határt adhatsz az NDC, DR, SICC, EV és AV mutatóknak, Cpk-nál a Cp, Cpl és Cpu értékeknek. Az üres mezők a megszokott ellenőrzést hagyják érvényben.
- Az eredményt új lapon kérheted a riport másolatában, vagy külön Excelben, a mérési lapok nélkül. A választás a teljes futásra érvényes.
- A program jelzi a hasonló fényáramok, ellenállások és kapacitások közül kiugró Cpk- és R&R-értékeket. Az összehasonlítás az eredeti adatokat használja.
- A kerekített próbát a többi védett mutatóval is összevetjük. Ha valamelyik rosszabb lenne, a program elveti a jelöltet. A [kézikönyvben](MANUAL.md) megtalálod a részleteket.

## Egy ablakból indíthatod a riportot és az ellenőrzést

Az [ezmiez_gui.py](ezmiez_gui.py) összefogja a Cpk és az R&R programjait. Kész Excel-riportot is hozzáadhatsz, vagy indulhatsz Tracey és Wide exportból, DCL-fájlokból, illetve előre rendezett mappákból. A [kézikönyvben](MANUAL.md) megtalálod az indítást és a Windowsos EXE elkészítését.

- Egy céltartományt adhatsz az összes kijelölt riporthoz. Ha egy csoportnak más célt szeretnél, keress rá a jellemzőkre, jelöld ki őket, és egyszerre állítsd át a tartományukat. A mért és a próbához számolt eredmény egymás mellett látható.
- Cpk-nál kérhetsz csak ellenőrzést is. R&R-nél egy táblában válaszolhatsz több jelzésre. Minden mutatónak megmarad a saját értékelése és teendője.
- A két auditprogramot együtt frissítsd. A parancssori futtatás is megmaradt. A program külön mappába dolgozik, a színezést továbbra is az Excel kezeli.

## Két R&R-összesítő

Ugyanazt a jellemzőt most mindkét lapon ugyanabban a sorban találod. A `RECAPITULAT` a régi VALEO/QS9000 eredményt mutatja, a `RECAPITULAT MSA4` az MSA4 szerintit. A K oszlopban a tűrésarányt, az L-ben a hozzá tartozó minősítést keresd. A régi, egy összesítős fájlokat továbbra is használhatod.

## Riportok ellenőrzése

Egyetlen jellemzőnél több gond is lehet. Az R&R-audit minden alkalmazható mutatót külön vizsgál. Ha jelez, eldöntheted, hogy elfogadod a javasolt teendőt, sajátot írsz be, vagy későbbre hagyod a döntést. A teljes eredmény, a jelzések és az intézkedési terv külön CSV-be kerülnek. Ha kérdések nélkül indítod, nem készül intézkedési terv.

Az összesítést az új másolat `RR AUDIT` lapján találod. Ha egy már ellenőrzött fájllal folytatnád, add meg a teljes nevét. Mindkét audit újabb másolatot ment, új lappal. A korábbi lapok és a mért adatok megmaradnak.

## Több riport kipróbálása egyszerre

Az R&R-nél százalékban, a Cpk-nál indexértékben adhatod meg a próba tartományát. A **Csak az eltérők** mód kihagyja a megfelelő sorokat. A többiekhez különböző célértékeket választ. A próbaadatokat külön tesztlapra írja. A [kézikönyvben](MANUAL.md) mindkettőre találsz példát.

## Excel-sablonok

A hét sablonban ezer jellemzőig készítettük elő a színezést. A feltételes formázást csak Excelben lehet módosítani. A beállítható angol Cpk-ban javítottuk az állítható céllal ütköző két régi szabályt. A fix változat határa továbbra is 1,67.

Az új R&R-sablonokban az MSA4 elnevezést használjuk. Az audit a korábbi riportok régi módszernevét is felismeri.

## A próbák eredményei

### Mi jött ki a tíz darab méréséből?

A száz fájlban tíz különböző darabazonosító szerepelt, minden körben azonos sorrendben. A 860 sorból egy GRAVIR-azonosító, 859 számszerű jellemző. A 37 `_NA` jelölésű sor benne maradt az elemzésben. Ezek alkalmazhatóságát még ellenőrizni kell.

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

A célsáv a kiválasztott mutatóra érvényes. A többi védett mutató romlása kizárja a próbasort. A mért eredményeket a fenti táblázatban látod.

A [teendők között](TODO.md) megtalálod a további ellenőrzéseket, köztük az asztali Excelben és a Windowsos gépen elvégzendő próbákat.

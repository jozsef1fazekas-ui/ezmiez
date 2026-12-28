# Mi változott? – 1.0

**Ezmiez 1.0** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

## Az ablak meg a 101

Az **F1** alatt most ugyanabból indulunk ki, mint amikor valaki letesz eléd száz .dcl-t. Hány különböző panel volt? Az 5,2 ohmos ellenálláson végigszámoljuk, hogy lehet minden darab PASS, miközben a Cpk csak 0,67. Ha egy egész adag LED-hez kérsz próbát, arra is van példa.

Az ablak neve **cpk+rr ( és más bullshit)**. Fent a skála mellett a sárga gombokon látod, épp mit csinálsz.

Ha az Excel formázott szövegként adta vissza, hogy PASS, azon eddig elakadhatott a próbaeredmények listája meg az összesítő. Most már ezt is beolvassuk. Üres cellánál „Ismeretlen állapot” jelenik meg.

Ha a 8%-os R&R-re is kérnél próbaadatot, most már azt is kijelölheted. 10%-os határnál ez már jó, úgyhogy a program előbb megmutatja, melyik sorokról van szó. Eldöntöd, hogy ezeket is kéred-e, vagy menjen tovább a többivel. Ha a következő Excelben is van ilyen, annál megint megkérdezi. Az eredeti mérés megmarad.

## Mi segít az auditnál?

- **101 • Súgó** – az F1 gombbal is előhívhatod a magyar útmutatót.
- Indításkor külön határt adhatsz az NDC, DR, SICC, EV és AV mutatóknak, Cpk-nál a Cp, Cpl és Cpu értékeknek. Az üres mezők a megszokott ellenőrzést hagyják érvényben.
- Az eredményt új lapon kérheted a riport másolatában, vagy külön Excelben, a mérési lapok nélkül. A választás a teljes futásra érvényes.
- A program jelzi a hasonló fényáramok, ellenállások és kapacitások közül kiugró Cpk- és R&R-értékeket. Az összehasonlítás az eredeti adatokat használja.
- A kerekített próbát a többi védett mutatóval is összevetjük. Ha valamelyik rosszabb lenne, a program elveti a jelöltet. A [kézikönyvben](MANUAL.md) megtalálod a részleteket.

## Egy helyről indul az egész

A [gui.py](gui.py) és az [ezmiez_gui.py](ezmiez_gui.py) ebben a kiadásban ugyanazt tudja. Elég az egyiket elindítani. Ha már kész a riportod, mehet egyből az audit. Ha még csak a teszterből van meg az Excel, válassz Tracey vagy Wide exportot. A .dcl-eket ömlesztve és mappákba rendezve is odaadhatod neki. A [kézikönyvben](MANUAL.md) ott van az is, hogy lesz ebből Windows alatt EXE.

- Egy céltartományt adhatsz az összes kijelölt riporthoz. Ha egy csoportnak más célt szeretnél, keress rá a jellemzőkre, jelöld ki őket, és egyszerre állítsd át a tartományukat. A mért és a próbához számolt eredmény egymás mellett látható.
- Cpk-nál kérhetsz csak ellenőrzést is. R&R-nél egy táblában válaszolhatsz több jelzésre. Minden mutatónak megmarad a saját értékelése és teendője.
- A két auditprogramot együtt frissítsd. A parancssori futtatás is megmaradt. A program külön mappába dolgozik, a színezést továbbra is az Excel kezeli.

## Miért van két összesítő az R&R-ben?

Ha eddig a `RECAPITULAT` lapon nézted a régi VALEO/QS9000 eredményt, ott is maradt. Lapozz át a `RECAPITULAT MSA4` fülre. Ugyanabban a sorban látod ugyanazt az alkatrészt, csak már az MSA4 szerint számolva. K-ban a tűrésarány, L-ben a minősítés. A régi, egyfüles összesítőt tartalmazó riportjaidat se kell kidobnod.

## Riportok ellenőrzése

Ha egy kondinál az EV is sok, meg az NDC is kevés, mindkettőről kapsz jelzést. Soronként eldöntheted, hogy jó-e a javasolt teendő, írsz helyette sajátot, vagy erre még alszol egyet. A teljes eredményt, a jelzéseket és az intézkedési tervet külön CSV-kben találod. Ha kérdések nélkül indítod, intézkedési terv nem készül.

Az összesítést az új másolat `RR AUDIT` lapján találod. Ha egy már ellenőrzött fájllal folytatnád, add meg a teljes nevét. Mindkét audit újabb másolatot ment, új lappal. A korábbi lapok és a mért adatok megmaradnak.

## Több riport kipróbálása egyszerre

Az R&R-nél százalékban, a Cpk-nál indexértékben adhatod meg a próba tartományát. A **Csak az eltérők** mód kihagyja a megfelelő sorokat. A többiekhez különböző célértékeket választ. A próbaadatokat külön tesztlapra írja. A [kézikönyvben](MANUAL.md) mindkettőre találsz példát.

## Excel-sablonok

A hét sablonban ezer jellemzőig készítettük elő a színezést. A feltételes formázást csak Excelben lehet módosítani. A beállítható angol Cpk-ban javítottuk az állítható céllal ütköző két régi szabályt. A fix változat határa továbbra is 1,67.

Az új R&R-sablonokban az MSA4 elnevezést használjuk. Az audit a korábbi riportok régi módszernevét is felismeri.

## A próbák eredményei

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

A célsáv a kiválasztott mutatóra érvényes. A többi védett mutató romlása kizárja a próbasort. A mért eredményeket a fenti táblázatban látod.

A [teendők között](TODO.md) megtalálod a további ellenőrzéseket, köztük az asztali Excelben és a Windowsos gépen elvégzendő próbákat.

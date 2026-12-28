# Olvass el, mielőtt nekiesel a méréseknek

**Ezmiez 1.0** · [Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Rövidítések](ABBREVIATIONS.md)

Kaptál egy csomó fájlt, holnapra kell az Excel, úgyhogy gondolom, a matekot most kihagynád. Rendben. **Egy dolgot viszont még a program indítása előtt deríts ki. Ugyanazt a darabot hányszor mérték meg?**

Ha minden fájl másik darabhoz tartozik, indulj a Cpk-val. Ha ugyanaz a tíz panel járt körbe a mérőhelyen, ugorj az R&R-hez. Ha a fájlnévből nem derül ki, nézz bele a DCL első sorába, és vesd össze a gyártási számmal meg a mérési naplóval.

## Ha az ablakos programot használod

Ha megvan az `Ezmiez.exe`, kattints rá kétszer. Ha a Python-fájlokat kaptad meg, a programok mappájában nyiss egy PowerShellt. Az első sort csak telepítéskor kell lefuttatni. A másodikkal indul az ablak.

```powershell
python -m pip install openpyxl lxml pandas
python ezmiez_gui.py
```

A programhoz Python 3.10 vagy frissebb kell, a Tkinter összetevővel együtt. Az [ezmiez_gui.py](ezmiez_gui.py) és a két hozzá tartozó auditfájl ugyanabba a mappába kerüljön. A riportokhoz legyen mellettük a két generátor, az `rr_layout.py`, a közös tűrésmodul és a JSON, a két Excel-átalakító és a `dcl_groupper_for_randr.py` is. A [főoldalon](README.md) ott vannak a pontos nevek.

Ha elakadtál, a főablakban nyomd meg az **F1** gombot, vagy kattints a **101 • Súgó** gombra. A rövid útmutató akkor is elérhető, ha nincs internetkapcsolat.

### Már megvan az Excel

1. Kattints az **Excel ellenőrzése** gombra. Válassz R&R-t vagy Cpk-t. Egy futásban azonos típusú riportokat válassz.
2. Az **Excel hozzáadása** ablakban Ctrl-lal egyszerre több fájlt is kijelölhetsz. Korábban ellenőrzött másolatot is hozzáadhatsz. A **Kivétel** csak a listáról veszi le a kijelölt fájlt.
3. Ha a méréseket szeretnéd átnézni, hagyd a **Csak ellenőrzés** beállítást. A Cpk minimumát üresen hagyhatod. Ilyenkor a program az egyes fájlok saját célját használja. Az R&R alapból 10%-tól jelez.
4. A **Mentés ide** mezőben válassz mappát, aztán kattints az **Indítás** gombra. Minden futás külön könyvtárat, minden bemenet külön sorszámozott almappát kap. Két azonos nevű fájl is elfér így.

### Mit írjak az indítás után megjelenő ablakba?

Ha nincs külön előírásod, válaszd ki, hova kerüljön az összesítő, és kattints a **Határok kihagyása** gombra. Ez az ablak csak a további határokra vonatkozik. A főablakban megadott R&R- vagy Cpk-határ megmarad. Ha csak egy értéket szeretnél megadni, töltsd ki azt az egy mezőt, majd nyomd meg az **Indítás** gombot. A beállítás az egész listára érvényes.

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

Tegyük fel, hogy négy hasonló ellenállásnál 2 körül jár a Cpk, az ötödiknél 9. Ez lehet valódi eredmény. Azért nézd meg, jól szerepel-e a mértékegység, a tűrés, a műszer felbontása és a kerekítés. A futás végén a **Kiugró értékek** táblában rákereshetsz a jellemző nevére és a mutatóra. Ugyanaz a jellemző több okból is szerepelhet.

A program a névből felismerhető fényáramokat, ellenállásokat és kapacitásokat külön kezeli. Csak ugyanazon riport azonos határú sorait hasonlítja össze. Cpk-nál egyeznie kell a mintaszámnak, R&R-nél a feltüntetett egységnek és a külön megadott tűrésszélességnek is. Az ismeretlen vagy külön alkalmazhatósági jelölésű sorokat kihagyja az összehasonlításból. A Cpk- és a három R&R-arány mindegyike külön csoportot kap.

Legalább négy **másik** érték kell. A program ezek mediánját veszi, majd hozzáadja a medián abszolút értéke, a mediántól mért abszolút eltérések mediánjának 4,4478-szerese és 0,000000001 közül a legnagyobbat. E fölött jelez. Ez egy ellenőrzési ötlet, nem jóváhagyási szabály. A név alapján felismert csoportokat ellenőrizd a rajz alapján is.

### Az egész mappára ugyanazt a célt szeretném

Tegyük fel, hogy nyolc R&R-riportod van. Add hozzá a nyolc fájlt, és válaszd a **Csak az eltérők** módot. A határt hagyd 10%-on. A próba alapja legyen **MSA4 · tűrés %**, az alsó cél 5, a felső 9. A 8%-os jellemző már megfelelő, így azt a program békén hagyja. A 12%-oshoz megpróbál 5 és 9% közötti próbaeredményt előállítani. A következő eltérő jellemzőhöz másik célértéket választ.

Cpk-nál ugyanígy működik. A minimum például 1,67, a próba tartománya 1,70–2,00. A **Mag** mezőt hagyd üresen, ha nem akarod pontosan megismételni a próbát. Ugyanahhoz a bemenethez és beállításhoz például a 42-t újra megadva megismételheted a célok kiválasztását.

### Egy csoportnak más célt adnék

Válaszd a **Kézi kiválasztás** módot. Indítás után riportonként látod a próbára alkalmas sorokat. Az **Állapot** oszlop a Cpk vagy a választott R&R-mutató határa alapján jelzi, melyik sor megfelelő. Kezdetben minden sor kimarad.

- Szűrj névre, vagy Ctrl és Shift segítségével válassz ki több sort. Azonos neveknél nézd meg a **Hely** oszlopot is.
- Írd be a két új határt, majd kattints a **Beállítás a kijelöltekre** gombra. Ezt több csoporttal is megismételheted.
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

### Még csak a forrásaim vannak meg

Az **Új riport** alatt válaszd a vizsgálat típusát, majd a forrást.

| Mi van nálad? | Mit adj hozzá? |
| --- | --- |
| Tracey Excel | A függőleges exportot. Cpk-nál minden munkalap külön vizsgálat. R&R-hez egyetlen sorozatot használj. |
| Wide Excel (HVCH) | Az exportot. Ha több munkalap van, írd be a lap nevét is. |
| DCL-fájlok | Egy vizsgálat fájljait egy mappából. |
| DCL-mappa | Azt a könyvtárat, ahol közvetlenül a DCL-ek vannak. |
| Csoportosított DCL | R&R-nél a tíz kör közös mappáját. Cpk-nál az egymástól független gyártási minták mappáit tartalmazó könyvtárat. |

Töltsd ki a fejlécet, és tallózd be a megfelelő magyar vagy angol Excel-sablont. A közös tűrésbeállítást csak akkor válaszd ki külön, ha másik jóváhagyott JSON-t használsz. A célmappa legyen a bemeneti mappán kívül. Több forrást csak akkor futtass együtt, ha a fejlécük is azonos.

R&R-nél ellenőrizd a darabok és a körök sorrendjét, mielőtt jóváhagyod a másolást. A tíz külön mappába rendezett sorozatnál is vesd össze az azonosítókat a mérési naplóval. A Cpk-hoz ne használd fel ugyanannak a tíz terméknek az ismételt méréseit.

Az elkészült riportot nyisd meg Excelben, számoltasd újra, mentsd, majd zárd be. A **Tovább az auditba** gombbal átviheted a kijelölt riportokat. Kijelölés nélkül az összes sikeresen elkészült riport átkerül. Ha egy fájl hibás, a sorára duplán kattintva megnyílik a napló.

### Egyetlen Windows-programot szeretnék

A Windowsos gépen, a források mappájából indítsd. A telepítéshez a fenti csomagok is kellenek.

```powershell
python -m pip install pyinstaller
python ezmiez_gui.py --build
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
| `--check` | Csak R&R: bemeneti ellenőrzés riport nélkül. |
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

Az új másolatban nyisd meg az `RR AUDIT` lapot. Ha ugyanarra az alkatrészre több sor jutott, nézd meg a mutató nevét is. Könnyen lehet, hogy a tűrésbe beleférsz, de két majdnem egyforma darabot már nem tudsz megbízhatóan megkülönböztetni.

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

Az R&R-nél 5–9% a próbához kért tartomány. A Cpk-nál 1,70–2,00 az index. Az új értékeket a `RR SYNTHETIC TEST` vagy a `SYNTHETIC TEST AUDIT` lapon keresd. Ezekkel a programot ellenőrzöd. A mérést a gépnél tudod megismételni.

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

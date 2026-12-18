# Cpk – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [R&R](README_RANDR.md)

## 1. Mit vizsgálunk?

A folyamatképesség értékeléséhez a mérések középértékét és szóródását viszonyítjuk a termékre előírt specifikációhoz. A riport teljes mintából becsült szórást használ, ezért a Cp/Cpk megnevezésű eredmények statisztikai értelemben Pp/Ppk jellegűek. A klasszikus Cp/Cpk értékeléshez a folyamaton belüli szórás megfelelő becslése szükséges.

> [!IMPORTANT]
> A Cpk bemenete a gyártást reprezentáló, különálló darabok mérési eredménye legyen. Az R&R ismételt méréseit külön mappában kell tartani. A mintavétel megfelelőségét, a folyamat stabilitását és az eredmények termékjóváhagyásra való alkalmasságát a felhasználónak kell ellenőriznie.

## 2. Indítás és sablonválasztás

A Cpk generátorhoz Python és `openpyxl` szükséges; a `tolerance_policy.py` legyen a generátor mellett. A teljes eszközkészlethez Python 3.10 vagy újabb ajánlott.

```powershell
python -m pip install openpyxl
python .\cpkmain.py --root "C:\Measurements\CPK"
```

| Excel-alapsablon | Nyelv | Grafikon sávja | Cpk-értékelés küszöbe |
| --- | --- | --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | EN | Átlag ± 3s | 1,67 |
| `base_Cpk_configurable_target_EN.xlsx` | EN | Célértékből számított sáv | `Characteristic chart!B8` |
| `base_Cpk_configurable_target_HU.xlsx` | HU | Célértékből számított sáv | `Characteristic chart!B8` |

A képességmutatók képletei azonos elven működnek. A sablonválasztás a grafikon sávját, a megjelenítési küszöböt és a nyelvet határozza meg.

### Futtatás

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_EN.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_HU.xlsx
```

A `--root` és az alatta található mappák bejárása automatikus. Egy közvetlenül DCL-fájlokat tartalmazó mappa egy önálló vizsgálat. Ne legyenek a keresési fában archívumok, ismételt R&R adatok vagy elkülönített tesztadatok. Külön `--recursive` és `--check` generátor-kapcsoló nincs.

| Kapacitás | Érték |
| --- | --- |
| Jellemzők száma | Legfeljebb 1000 |
| Elfogadott minták száma | Legfeljebb 200 mappánként |
| Jellemzők helye | 5–1004. sor |
| Minták helye | Q:HH oszlop |
| Riport neve | `Cpk_<termék>.xlsx` |

Egyetlen minta esetén a mintaszórás nem számítható. A generátor 2–29 elfogadott minta esetén is figyelmeztet; a szükséges mintaszámot a vizsgálati terv rögzítse. A minták automatikus csoportosítása nem történik meg.

A generátor szükség esetén a 1001–1004. sorok normál cellastílusait a sablon utolsó előkészített sorából veszi át, a képleteket és a jellemzőválasztót a riporthoz igazítja. **A feltételes formázást nem hozza létre, nem törli, nem módosítja és nem méretezi át.** Az új Excel-alapsablonokban a szükséges feltételes formázási tartományok eleve az 1004. sorig tartanak. A forrásként kiválasztott sablon változatlan marad.

Minden vizsgálathoz meg kell adni a termék megnevezését és a mérőeszköz azonosítóját. Ezek a C2 és C3 cellába, a futtatás napja az I3 cellába kerül.

### Parancssori kapcsolók

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | A DCL-keresés kezdőmappája; alapból a script/EXE mappája. |
| `--template PATH` | A sablon közvetlen kiválasztása fájlúttal vagy támogatott fájlnévvel. |
| `--template-dir PATH` | A hálózati sablonmappa helyett használható könyvtár. |
| `--tolerance-config PATH` | A tűrésértelmezési JSON megadása. |
| `--strict-limits` | Leállítja a riportkészítést, ha a megtartott specifikáció felülvizsgálatra szorul. |
| `--accept-inferred` | Korábbi verziókkal való kompatibilitás; a nulla szélességű tűrések megtartásához nem szükséges. |
| `--characteristic-mismatch ask` | Eltérés esetén döntést kér (alapértelmezett). |
| `--characteristic-mismatch include` | Az érintett jellemző megtartása nyers szövegként, képességszámítás nélkül. |
| `--characteristic-mismatch skip` | Az érintett jellemző kihagyása. |
| `--ignore-gravir-identifier` | A felismert GRAVIR-azonosítók eltéréseinek kezelése numerikus értékelés nélkül. |
| `--quiet` | Hibakeresési üzenetek elrejtése. |
| `--no-pause` | Kilépéskor nem kér billentyűnyomást. |
| `--help` | Parancssori súgó. |

A `--strict-limits` és a `--accept-inferred` egymást kizáró lehetőségek.

### Sablonkeresés

A program először a közös sablonkönyvtárban (vagy a `--template-dir` helyen), majd a script/EXE mappájában, végül annak `templates/` almappájában keres. Egy létező, közvetlenül megadott `--template` útvonal elsőbbséget élvez.

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

Sablon megadása nélkül a futtatás kezdetén megjelenik a három támogatott fájlnév és az elérési helyük. A `NOT FOUND` fájl nem választható; `Q` megszakítja a futtatást. A kiválasztott sablon az összes vizsgálati mappára vonatkozik. A közvetlen sablonválasztás nem kapcsolja ki a termékadatok és az eltérések bekérését.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template-dir "C:\Templates"
python .\cpkmain.py --root "C:\Measurements\CPK" --template base_Cpk_configurable_target_HU.xlsx
```

> [!IMPORTANT]
> A frissített `cpkmain.py` mellé mindhárom frissített Cpk-sablont telepítsd. Ha a hálózati mappában régi sablon marad, az elsőbbséget élvezhet a helyi új példánnyal szemben. A generátor nem egészíti ki a hiányzó Excel-színezési szabályokat.

### EXE készítése Windows alatt

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name cpk_gecc cpkmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\cpk_gecc.exe --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
```

A Python-modul beépülhet az EXE-be, a JSON és az XLSX külön telepítendő. Forráskód-frissítés után építsd újra az EXE-t. A 0 kilépési kód sikeres vagy szabályosan megszakított futtatást, az 1 feldolgozási hibát, a 2 hibás parancssori beállítást jelez; az elkészült riportokat a konzol összegzésével együtt ellenőrizd.

## 3. A DCL-fájlok előkészítése

Megfelelő DCL-bemenetnél ez a lépés kihagyható. Az átalakítás előtt archiváld az eredeti exportot.

### Tracey XLSX → DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) a függőleges Tracey-exportot alakítja át. Az A:H mezők: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. A `--check` csak az előzetes ellenőrzésre szolgál.

```powershell
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --no-pause
```

`--input` nélkül a `--root` alatt keresett `src` jelölésű exportból indul. Az alapértelmezett cél `dcl__output`; az 50-es `--target` elvárt darabszám, nem adatpótlási beállítás. A konverter a mérési futásokat különíti el, nem értelmezi a tűréspolitikát és nem bontja az összetett koordinátákat. Az új export felülírhatja az azonos nevű korábbi DCL-t.

### Wide / HVCH XLSX → DCL

A [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) esetén egy sor egy mérési futás; a mérési oszlopok MIN / érték / MAX hármasokat alkotnak. B: sorozatszám, E: időpont. A `SOURCE_EXCEL` és `OUTPUT_DIR` változókat a scriptben kell megadni. Részletek: [README_WIDE_EXPORT.md](README_WIDE_EXPORT.md). A `nom_nom` jelölés az alapértelmezett közös politika szerint abszolút határokat jelent.

### DCL kísérőadatok egységesítése

```powershell
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --check --no-pause
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --no-pause
```

Először mindig ellenőrző futtatást végezz. A tényleges módosítás megerősítést és `.dcl.bak` mentést használ; meglévő mentést nem ír felül. A mérést és a státuszt az alapmód védi. A `--allow-measurement-edits` kizárólag engedélyezett formátumkonverzióhoz való, nem a mért eredmények utólagos javításához.

### Optikai koordináták szétválasztása

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --apply --backup --no-pause
```

Az ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` végű koordinátapárokat `_X` és `_Y` jellemzőkre lehet szétválasztani. A CIE xy tartományon kívüli érték figyelmeztetés, nem automatikusan javítandó adat. Ellenőrizd a `dcl_audit.csv` és a `dcl_chroma_summary.csv` állományokat. A generátor önállóan nem választja szét a koordinátapárokat; a sorszámhoz kötött tűrésfelülírásokat az átalakítás után vizsgáld felül.

## 4. Hogyan kerülnek az adatok az Excelbe?

A DCL egy fejlécből és hatmezős CSV-rekordokból áll: státusz, tesztnév, mért érték, névleges érték, nyers alsó és felső határ. Fájlnév szerinti rendezés után az első DCL a szerkezeti referencia. Az egyes rekordpozíciók külön jellemzők akkor is, ha a nevük azonos.

### 4.1. Szerkezeti ellenőrzés

A rekordszámnak, jellemzőnévnek és sorrendnek egyeznie kell. A szerkezetileg eltérő fájl kimarad; nincs automatikus átrendezés. Hibás CSV-rekord vagy az elemzésben megtartott adatok ütköző mértékegysége feldolgozási hibát okozhat. Mértékegység-konverzió nincs. A valódi, tűrésen kívüli mérést a `FAIL` státusz miatt nem szabad kizárni.

### 4.2. Eltérések jellemzőnkénti kezelése

A megfelelő szerkezetű DCL-ek névleges és határértékeinek eltérése, illetve hibás specifikációja felülvizsgálatot indíthat.

| Konzolválasz | Hatás |
| --- | --- |
| `Y` / `I` | Megmarad a jellemző és a nyers adat szövegként, számított képesség és numerikus határ nélkül. |
| `S` / Enter | A jellemző helye üres; a többi rekord nem tolódik el. |
| `N` | A futtatás megszakad; az aktuális mappa meglévő riportja nem cserélődik le. |

A döntés a `cpk_mismatch_audit.csv` fájlban követhető. A `--characteristic-mismatch include` vagy `skip` előre rögzíti az ilyen döntéseket; `ask` esetén konzolbemenet hiányában a jellemző kimarad. A megtartott nyers szövegre nem alkalmazunk közös képességszámítást.

### 4.3. GRAVIR és más azonosítók

A `[GRAVIR]` név, alfanumerikus névleges érték és 0/0 nyers határ együtt azonosítójellegű rekordot jelenthet. A `--ignore-gravir-identifier` kapcsolóval az ilyen felismert rekord nem kerül numerikus elemzésbe, és a megfelelő azonosítók eltérése `ask` módban külön kérdés nélkül kezelhető. A többi eltérésnél az általános felülvizsgálati szabályok érvényesek.

### 4.4. A három sablon közös elrendezése

A riport adatlapja eredetileg `trial5`, amelyet a generátor a termékhez igazított névre nevez át. A másik munkalap `Characteristic chart`.

| Adatlap | Tartalom |
| --- | --- |
| A:L, 5–1004 | Jellemző, Cpk, Cp, Cpl, Cpu, átlag, mintaszórás, maximum, minimum, terjedelem, LSL, USL. |
| M:O, 5–1004 | Jellemző és kiszámított specifikációs határok. |
| P | Elválasztó. |
| Q:HH, 5–1004 | Nyers minták, oszloponként egy DCL. |
| M1:N2 | `CpkSource` Excel-tábla, belső mezőnevek: `Product ID`, `Worksheet name`. |

A `CpkSource` tábla az adatlap azonosítására szolgál. Az N2 értéke az aktuális munkalap neve legyen. A táblanevet és belső mezőneveit ne fordítsd le és ne helyezd át.

| `Characteristic chart` | Tartalom |
| --- | --- |
| B3 | Sorszámozott jellemzőválasztó. |
| B4 | Forráslap neve. |
| B5 / D5 / F5 / H5 | Cpk / Cp / Cpl / Cpu. |
| J5 / L5 | Numerikus minták / specifikáción kívüli mérések száma. |
| B6 / D6 / F6 / H6 / J6 / L6 | Átlag / szórás / minimum / maximum / terjedelem / tűrésszélesség. |
| B7 / D7 | Alsó és felső specifikációs határ. |
| F7 / H7 | Grafikon sávhatárai. |
| J7 / L7 | Átlagos mozgó terjedelem / sávon kívüli mérések száma. |
| B8 / D8 / F8 | Konfigurálható sablonokban: cél-Cpk / megengedett szórás / értékelés. |
| B34:B233 | A kiválasztott jellemző 200 lehetséges mérési helye. |
| AA5:AA1004 | Sorszámozott segédlista. |

A négyjegyű sorszám az ismétlődő tesztneveket megkülönbözteti. Az el nem használt vagy kihagyott rekord helye üres lehet. A grafikon a mérési adatokat, az átlagot, a rendelkezésre álló specifikációs határokat és a választott sávot ábrázolja.

A generált riport csak hiánytalan numerikus mintasorból, pozitív mintaszórásból és megfelelő specifikációból képez képességmutatót. Nulla szélességű tűrés, szöveges azonosító vagy hiányzó minta nem jelent nulla mért értéket. Leíró statisztikák ettől függetlenül rendelkezésre állhatnak. Kézzel kitöltött sablonnál külön ellenőrizni kell a minták teljességét; a generátor képletei az elfogadott minták tényleges oszloptartományához igazodnak.

## 5. Mit jelentenek a számított értékek?

### Átlag és mintaszórás

$$
\bar{x}=\frac{\sum_{i=1}^{n} x_i}{n},\qquad
s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}
$$

A `STDEV` mintaszórást ad. Normális eloszlás esetén a középérték körüli egy, két, illetve három szórásnyi tartomány elméleti lefedettsége megközelítőleg 68,27%, 95,45%, illetve 99,73%; ez nem automatikusan a termék kihozatala.

| Mutató | Számítás |
| --- | --- |
| Cp | $C_p=(USL-LSL)/(6s)$ |
| Cpl | $C_{pl}=(\bar{x}-LSL)/(3s)$ |
| Cpu | $C_{pu}=(USL-\bar{x})/(3s)$ |
| Cpk | $C_{pk}=\min(C_{pl},C_{pu})$ |

Cp-hez két megfelelően rendezett határ kell. Egyoldali specifikáció esetén a rendelkezésre álló Cpl vagy Cpu a Cpk. A pozitív szórás és a megfelelő határadatok alapfeltételek.

### Negatív Cpk

A generált B5 képlet megőrzi az előjelet:

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

Ha a mérések átlaga kívül esik a specifikáción, az érintett oldali index negatív. Például LSL=90, USL=110 és s=1 esetén 100-as átlaghoz 3,333; 110-es átlaghoz 0; 112-es átlaghoz −0,667 Cpk tartozik. A negatív értéket nem szabad nullára cserélni.

### Fix 6σ grafikon

`base_Cpk_6sigma_EN.xlsx`: a F7/H7 cellákból származó sáv az aktuális mintaszórás alapján épül fel.

$$
LCL=\bar{x}-3s,\qquad UCL=\bar{x}+3s
$$

Az 1,67-es megjelenítési küszöb ettől független. A teljes mintaszórásból képzett sáv nem helyettesít egy megfelelően felépített SPC-szabályozókártyát.

### Beállítható cél-Cpk

`base_Cpk_configurable_target_EN.xlsx` és `base_Cpk_configurable_target_HU.xlsx`: a pozitív célértéket a `Characteristic chart!B8` cellában állítsd be (alapérték 1,67). Legyen a cél $T$, a középérték távolsága a közelebbi specifikációs határtól pedig $d$:

$$
d=\min(\bar{x}-LSL,USL-\bar{x}),\qquad s_{max}=\frac{d}{3T}
$$

Egyoldali határnál a megfelelő egyetlen távolságot használjuk. Ha $d>0$ és $T>0$, a célsáv két széle:

$$
\bar{x}-\frac{d}{T},\qquad \bar{x}+\frac{d}{T}
$$

A D8 a megengedett szórást, a F8 az értékelést adja (`PASS` / `FAIL`, illetve `MEGFELEL` / `NEM FELEL MEG`). Nem használható határ, érvénytelen cél vagy a határon/kívül lévő átlag esetén a célsáv nem számítható. A B8 módosítása megváltoztatja a célhoz kötött megjelenítést, de nem módosítja az eredeti méréseket, a specifikációt és a számított Cpk-t. A célsávon kívüli mérés nem feltétlenül tűrésen kívüli.

### Minőségi tartalék (CQ)

$$
CQ_U=USL-\bar{x}-3s,\quad CQ_L=\bar{x}-3s-LSL,\quad CQ=\min(CQ_U,CQ_L)
$$

A CQ itt szemléltető fogalom, nem önálló riportoszlop. A kedvező képességérték nem bizonyítja önmagában a folyamat szabályozottságát.

### Feltételes formázás – kizárólag az Excelben

A három új Cpk-alapsablon tartalmazza a megjelenítés szabályait, képleteit, alkalmazási tartományait, színeit és prioritásait. A `cpkmain.py` feladata az adatok, a statisztikai képletek, a grafikonválasztó és a nyomtatási elrendezés kezelése. Nem módosít feltételes formázást; az audit sem a cellaszínek alapján dönt.

| Munkalap | Excelben előre megadott tartomány | Funkció |
| --- | --- | --- |
| Adatlap | `B5:B1004` | Cpk megfelelőségi és nem értékelhető állapot. |
| Adatlap | `C5:E1004` | Nem értékelhető Cp, Cpl, Cpu jelölése. |
| Adatlap | `Q5:HH1004` | Nyers mérések viszonya a specifikációhoz. |
| `Characteristic chart` | B5, D5, F5, H5; B34:B233; I34:J233; L5, L7 | Kiválasztott jellemző mutatói, értékek, állapotok, számlálók. |
| `Characteristic chart` | F8 (konfigurálható változatok) | Célérték szerinti szöveges értékelés. |

Az 5–1004. sor pontosan 1000 jellemzőt, a Q:HH tartomány 200 mintát fed le. A régi 1000. sorig tartó szabályok nem fednék le az utolsó négy jellemzőt. A sablonban lévő tartományokat ezért a generátortól függetlenül kell karbantartani.

| Szín | Háttér | Cpk | Mérési adat |
| --- | --- | --- | --- |
| Zöld | `#E2F0D9` | Cpk ≥ érvényes cél | Az érvényes specifikáción belül, a határokat is beleértve. |
| Piros | `#FFC7CE` | Cpk < cél (negatív érték is) | A megadott specifikáción kívül. |
| Szürke | `#E7E6E6` | Nem értékelhető eredmény vagy érvénytelen cél | Nem numerikus/hiányzó adat vagy nem használható specifikáció. |
| Sárga | `#FFF2CC` | Nem önálló Cpk-osztály | A grafikon külön sávjelzése. |

A Cpk-oszlop és a grafikon Cpk-cellája a fix sablonban az 1,67-es küszöböt használja. A két konfigurálható sablon adatlapján a szabály hivatkozása:

```excel
INDIRECT("'Characteristic chart'!$B$8")
```

A grafikon munkalapján a szabályok közvetlenül a `$B$8` cellát használják. A konfigurálható angol sablonból eltávolítottuk a két, ezzel ütköző korábbi 1,67-es Cpk-szabályt. Az új magyar és angol sablonban a Cpk színezése egyaránt a B8 értékét követi. A nyers mérési értékeket továbbra is az LSL/USL, nem a Cpk-cél szerint színezi az Excel. Üres jellemzősornál az adatlap szabályai nem adnak Cpk-minősítést.

**Karbantartás:** az alapsablon Excelben történő megnyitása után a Kezdőlap → Feltételes formázás → Szabályok kezelése menüpontban módosítsd a szükséges szabályokat. A hatókört állítsd a teljes munkalapra, ellenőrizd az alkalmazási tartományokat, a relatív/abszolút hivatkozásokat és az egymással ütköző prioritásokat. Ne vezess be formázási logikát a Python-generátorba. Részletesen: [README_TEMPLATES.md](README_TEMPLATES.md).

## 6. Hogyan számolja a program a tűréshatárokat?

A Cpk és R&R közös [tolerance_policy.py](tolerance_policy.py) modulját a [tolerance_config.json](tolerance_config.json) szabályozza. A keresési sorrend: explicit `--tolerance-config`, vizsgálati mappa, keresési gyökér, script/EXE mappa; végül a beépített politika. Egy konfigurációt használ, nincs JSON-összefésülés.

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

A felülírások prioritása: 1-től számozott index, pontos név (kis-/nagybetűtől függetlenül), teljes névre illeszkedő minta. Ütköző relatív és abszolút minták hibát jelentenek. Ezek hiányában `nom_nom` esetén abszolút, numerikus névleges értéknél az alapértelmezett mód használatos. A `relative` a `percent` megfelelője; `require_explicit` esetén külön besorolás szükséges. A `%` jel explicit százalékos értelmezés, amely nem egyeztethető össze abszolút felülírással.

$$
LSL=N-|N|\frac{p_L}{100},\qquad USL=N+|N|\frac{p_U}{100}
$$

| Névleges | Nyers alsó / felső | Mód | LSL / USL |
| --- | --- | --- | --- |
| 100 | 10 / 20 | percent | 90 / 120 |
| -100 | 10 / 20 | percent | -110 / -80 |
| 100 | -1 / 20 | percent | nincs / 120 |
| nom_nom | -1 / 20 | absolute | -1 / 20 |

Abszolút módban a nyers határ a specifikáció. A `-1` csak százalékos módban hiányjelző; üres szöveg, `-`, `nan`, `n/a`, `none`, `null` szintén hiány. Értelmezhető névleges érték és besorolás nélkül nem szabad határt kitalálni. A fordított határsorrend hibás; az azonos alsó és felső határ felülvizsgálandó, képességmutató nélkül megőrizhető. `--strict-limits` esetén a felülvizsgálandó megtartott specifikáció megállítja a riportkészítést.

A [sample dcl.dcl](sample%20dcl.dcl) formátumpélda. A tesztlépésekhez tartozó külön határértelmezést csak jóváhagyott teszterbeállítás alapján bővítsd; a konfiguráció megváltoztatása nem alkalmas a hibás mérési eredmény elfedésére.

## 7. Elkészült fájlok és ellenőrzés

| Fájl | Szerep |
| --- | --- |
| `Cpk_<termék>.xlsx` | Excel-riport. |
| `cpk_sources.csv` | Elfogadott DCL-ek és a riportbeli mintaoszlopok. |
| `cpk_dcl_filter_audit.csv` | Fájlszintű elfogadás/kizárás és indok. |
| `cpk_limit_audit.csv` | Nyers határok, értelmezés, kiszámított specifikáció. |
| `cpk_mismatch_audit.csv` | Jellemzőszintű eltérések és döntések. |
| `cpk_characteristic_audit.csv` | Jellemzők számíthatósága, adatminősége. |
| `merged.txt`, `limits.txt` | Összegyűjtött mérési és specifikációs adatok. |

| Jellemző-audit státusz | Jelentés |
| --- | --- |
| `SKIPPED_BY_REVIEW` | Felülvizsgálatkor kihagyva. |
| `INCLUDED_RAW_ONLY` | Csak nyers adatok. |
| `EXCLUDED_NONMEASUREMENT` | Nem mérési jellegű rekord. |
| `ZERO_WIDTH` | Azonos alsó és felső határ. |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányos vagy nem numerikus mintasor. |
| `INSUFFICIENT_OR_CONSTANT` | Elégtelen elemszám vagy állandó mérési sor. |
| `NO_NUMERIC_SPEC` | Nincs használható határ. |
| `NUMERIC_CANDIDATE` | Számításra alkalmas adat; nem termékjóváhagyás. |

A riport ideiglenes fájlba készül; a meglévő XLSX lecserélése csak sikeres mentés után történik. Sikertelen mappafeldolgozáskor a korábbi riport és az új auditfájlok együtt is jelen lehetnek. Ellenőrizd az időbélyegeket, a konzol összesítését és a kilépési kódot. Ha a riport Excelben nyitva van, zárd be és szükség esetén futtasd újra.

### Éles használat előtti ellenőrzés

1. Ellenőrizd a DCL-forrásokat, darabszámot, specifikációt és a felülvizsgálati CSV-ket.
2. Nyisd meg az elkészült riportot asztali Excelben, számoltasd újra. Ellenőrizd a képességmutatókat és a kiválasztott jellemző grafikonját.
3. Az első és az utolsó használt jellemzőnél ellenőrizd a színezést, teljes kapacitásnál az 1004. sort és a HH oszlopot is.
4. A két konfigurálható sablonban módosítsd próbaként a B8 célértéket egy elkülönített másolaton: a Cpk színe és a célsáv változzon, a számított Cpk és a nyers adatok ne.
5. Ellenőrizd a nem numerikus, hiányos és egyoldali tűrésű jellemzőket, majd a fekvő A4 nyomtatási képet.

## 8. Riportellenőrzés és külön tesztmásolat

A [cpk_measurement_audit.py](cpk_measurement_audit.py) különálló program, nem a generátor formázási része. `openpyxl` és `lxml` szükséges hozzá. A numerikus Cpk-t a tárolt mérésekből ellenőrzi; a forráslapot a `CpkSource` tábla, a mintaoszlopokat a szórásképlet alapján azonosítja.

```powershell
python -m pip install openpyxl lxml
python .\cpk_measurement_audit.py "C:\Measurements\CPK" --list-only
python .\cpk_measurement_audit.py "C:\Measurements\CPK\FCT_A\Cpk_FCT_A.xlsx" --output-dir "C:\Tests\Synthetic"
```

| Kapcsoló | Funkció |
| --- | --- |
| `input` | Eredeti XLSX vagy keresési mappa (alapból munkamappa). |
| `--list-only` | Csak felsorolás, nem tartalmi audit. |
| `--output-dir PATH` | Elkülönített kimeneti hely. |
| `--seed N` | Megismételhető szoftverteszt. |
| `--threshold N` | Auditküszöb felülírása; alapból B8 vagy 1,67. |
| `--default-target N` | Elkülönített szimuláció céljának alapértéke; egyébként küszöb + 0,02. |
| `--sheet NAME` | Forráslap kiválasztása. |

A küszöb paramétere csak az audit döntését módosítja, nem az Excel B8 celláját és nem a feltételes formázást. A mappás keresés kizárja az alap sablonokat, átmeneti és szintetikus fájlokat. A hiányos, szöveges vagy nem értékelhető mérésekből nem képez érvényes Cpk-t.

Az opcionális szimuláció eredménye külön `_SYNTHETIC_TEST_ONLY.xlsx` fájl `SYNTHETIC TEST AUDIT` lapján szerepel. Az eredeti munkalapok és feltételes formázás változatlanok. A tesztlap összesítője tartalmazza a jellemzőt, eredeti sort, méréstartományt, eredeti Cpk-t, tesztcélt, szimulált Cpk-t, státuszt és megjegyzést (A:H). A részletes nyomkövetésben a forráslap, cellacím és az eredeti, illetve szimulált érték is rögzített; a forrás SHA-256 lenyomata és a véletlen kezdőérték megmarad. A fő riport továbbra is az eredeti méréseket mutatja.

> [!WARNING]
> A szintetikus érték kizárólag elkülönített szoftvertesztelésre használható. Nem valódi mérési eredmény, nem termékjóváhagyási bizonyíték, és nem kerülhet éles mérési adatbázisba. Valódi eltérés esetén az ok kivizsgálása és a jóváhagyott javító intézkedés szükséges. Az R&R mutatónkénti intézkedési audit külön munkamenet; lásd [README_RANDR.md](README_RANDR.md).

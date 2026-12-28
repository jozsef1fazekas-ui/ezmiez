# Cpk – minden darab jó lett. Akkor mi a baj?

**Ezmiez 1.0** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Tegyük fel, hogy 5,148 és 5,252 Ω között jó az ellenállás. Az átlagod 5,24 Ω, a mintaszórás 0,006 Ω. A felső határig maradt 0,012 Ω. Oszd el a szórás háromszorosával, és máris látod, miért csak **0,67** a Cpk. Könnyen lehet, hogy a dobozban most egyetlen rossz darab sincs. A következő adaggal már elég egy kicsit feljebb csúszni.

## Melyik mappát adjam meg?

Egy mappába egy vizsgálat gyártási mintáit tedd. A program végigmegy az almappákon is. Ha bent hagytad a tegnapi mentést, azt is megtalálja. Az ugyanazon tíz darabról készült ismétléseknek az [R&R-ben](README_RANDR.md) van a helyük.

| Excel-alapsablon | Nyelv | Grafikon sávja | Cpk-értékelés küszöbe |
| --- | --- | --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | EN | Átlag ± 3s | 1,67 |
| `base_Cpk_configurable_target_EN.xlsx` | EN | Célértékből számított sáv | `Characteristic chart!B8` |
| `base_Cpk_configurable_target_HU.xlsx` | HU | Célértékből számított sáv | `Characteristic chart!B8` |

Válassz egy sort, írd át az útvonalakat, és indítsd el PowerShellben. A termék neve a C2-be, a műszer azonosítója a C3-ba, a mai dátum az I3-ba kerül.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_EN.xlsx
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_HU.xlsx
```

| Kapacitás | Érték |
| --- | --- |
| Jellemzők száma | Legfeljebb 1000 |
| Elfogadott minták száma | Legfeljebb 200 mappánként |
| Jellemzők helye | 5–1004. sor |
| Minták helye | Q:HH oszlop |
| Riport neve | `Cpk_<termék>.xlsx` |

Egy adatból nincs mintaszórás. 2–29 mintánál a program figyelmeztet. Hogy hány darab kell, azt a mérési tervből nézd meg.

## Hová lett az egyik mérés?

Először a `cpk_sources.csv`-ben keresd meg a fájl nevét és a hozzá tartozó oszlopot. Ha nincs ott, nézd meg a `cpk_dcl_filter_audit.csv`-t. Egy hiányzó tesztlépés után az egész sor hibás helyre kerülhetne, ezért a program a nevet, a sorrendet és a darabszámot is ellenőrzi.

Ha ugyanaz a teszt szerepel két fájlban, de más határokkal, nézd meg, melyik programverzió futott a teszteren. A válaszodat a `cpk_mismatch_audit.csv`-ben találod.

| Konzolválasz | Hatás |
| --- | --- |
| `Y` / `I` | Megmarad a jellemző és a nyers adat szövegként, számított képesség és numerikus határ nélkül. |
| `S` / Enter | A jellemző helye üres. A többi rekord nem tolódik el. |
| `N` | A futtatás megszakad. Az aktuális mappa meglévő riportja nem cserélődik le. |

A `[GRAVIR]` név, alfanumerikus névleges érték és 0/0 nyers határ együtt azonosítójellegű rekordot jelenthet. A `--ignore-gravir-identifier` kapcsolóval az ilyen felismert rekord nem kerül numerikus elemzésbe, és a megfelelő azonosítók eltérése `ask` módban külön kérdés nélkül kezelhető. A többi eltérésnél az általános felülvizsgálati szabályok érvényesek.

## Hol nézzem meg az Excelben?

A `trial5` lap a termék alapján új nevet kap. Ha üres a grafikon, a B3-ban válassz jellemzőt, majd vesd össze a B4-et az adatlapon lévő N2-vel. Mindkettőben a tényleges lapnevet keresd. A `CpkSource` és a két mező neve magyar fájlban is angol marad.

| Adatlap | Tartalom |
| --- | --- |
| A:L, 5–1004 | Jellemző, Cpk, Cp, Cpl, Cpu, átlag, mintaszórás, maximum, minimum, terjedelem, LSL, USL. |
| M:O, 5–1004 | Jellemző és kiszámított specifikációs határok. |
| P | Elválasztó. |
| Q:HH, 5–1004 | Nyers minták, oszloponként egy DCL. |
| M1:N2 | `CpkSource` Excel-tábla, belső mezőnevek: `Product ID`, `Worksheet name`. |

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

## Hogy jött ki ez a szám?

A Cp azt mutatja, mennyi helyed lenne a két határ között, ha középre kerülne az átlag. A Cpk-nál a közelebbi határ számít. A fenti példában a Cp **2,89**, ezért érdemes együtt nézni a kettőt. A sablon az összes bevont adat mintaszórását használja. Ha a vevő külön alcsoportokon belüli szórást kér, ezt beszéljétek meg, mert ez a számítás inkább a Ppk-nak felel meg.

### Átlag és mintaszórás

$$
\bar{x}=\frac{\sum_{i=1}^{n} x_i}{n},\qquad
s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}
$$

| Mutató | Számítás |
| --- | --- |
| Cp | $C_p=(USL-LSL)/(6s)$ |
| Cpl | $C_{pl}=(\bar{x}-LSL)/(3s)$ |
| Cpu | $C_{pu}=(USL-\bar{x})/(3s)$ |
| Cpk | $C_{pk}=\min(C_{pl},C_{pu})$ |

Egyetlen határnál a hozzá tartozó Cpl vagy Cpu adja a Cpk-t. Ha minden érték azonos, először a műszer felbontását és az export kerekítését nézd meg.

### Negatív Cpk

A grafikon B5 cellájában ez a képlet megtartja az előjelet.

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

Ha a mérések átlaga kívül esik a specifikáción, az érintett oldali index negatív. Például LSL=90, USL=110 és s=1 esetén 100-as átlaghoz 3,333, 110-es átlaghoz 0, 112-es átlaghoz −0,667 Cpk tartozik. A negatív értéket nem szabad nullára cserélni.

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

Egyoldali határnál a megfelelő egyetlen távolságot használjuk. Ha $d>0$ és $T>0$, így kapod meg a célsáv két szélét.

$$
\bar{x}-\frac{d}{T},\qquad \bar{x}+\frac{d}{T}
$$

A D8 a megengedett szórást, a F8 az értékelést adja (`PASS` / `FAIL`, illetve `MEGFELEL` / `NEM FELEL MEG`). Nem használható határ, érvénytelen cél vagy a határon/kívül lévő átlag esetén a célsáv nem számítható. A B8 módosítása megváltoztatja a célhoz kötött megjelenítést, de nem módosítja az eredeti méréseket, a specifikációt és a számított Cpk-t. A célsávon kívüli mérés nem feltétlenül tűrésen kívüli.

### Minőségi tartalék (CQ)

$$
CQ_U=USL-\bar{x}-3s,\quad CQ_L=\bar{x}-3s-LSL,\quad CQ=\min(CQ_U,CQ_L)
$$

A CQ itt szemléltető fogalom, nem önálló riportoszlop. A kedvező képességérték nem bizonyítja önmagában a folyamat szabályozottságát.

## Piros a sor. Mit ellenőrizzek?

Külön nézd meg a nyers mérést és a Cpk-t. Az egyik egy darabról szól, a másik a teljes sorozatról. A színezés szabályait csak Excelben szerkeszd. A Python a sablonban lévő szabályokat érintetlenül hagyja.

| Munkalap | Excelben előre megadott tartomány | Funkció |
| --- | --- | --- |
| Adatlap | `B5:B1004` | Cpk megfelelőségi és nem értékelhető állapot. |
| Adatlap | `C5:E1004` | Nem értékelhető Cp, Cpl, Cpu jelölése. |
| Adatlap | `Q5:HH1004` | Nyers mérések viszonya a specifikációhoz. |
| `Characteristic chart` | B5, D5, F5, H5; B34:B233; I34:J233; L5, L7 | Kiválasztott jellemző mutatói, értékek, állapotok, számlálók. |
| `Characteristic chart` | F8 (konfigurálható változatok) | Célérték szerinti szöveges értékelés. |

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

## Mit jelent a DCL-ben a −1?

Százalékos módban hiányzó határt, abszolút módban akár tényleges mínusz egyet. A Cpk és az R&R ugyanazt a [beállítást](tolerance_config.json) és [számítást](tolerance_policy.py) használja.

```json
{
  "default_numeric_mode": "relative",
  "absolute_patterns": ["D\\d+_TI_INTE", "D\\d+_TAIL_INTE", "D\\d+_TAIL_WAVE"],
  "relative_patterns": [],
  "name_overrides": {},
  "index_overrides": {}
}
```

A program először a sorszámot nézi (1-től indul), utána a pontos nevet, végül a teljes névre illő mintát. A pontos névnél a kis- és nagybetű mindegy. Ütköző relatív és abszolút minták hibát jelentenek. Ezek hiányában `nom_nom` esetén abszolút, numerikus névleges értéknél az alapértelmezett mód használatos. A `relative` a `percent` megfelelője; `require_explicit` esetén külön besorolás szükséges. A `%` jel explicit százalékos értelmezés, amely nem egyeztethető össze abszolút felülírással.

$$
LSL=N-|N|\frac{p_L}{100},\qquad USL=N+|N|\frac{p_U}{100}
$$

| Névleges | Nyers alsó / felső | Mód | LSL / USL |
| --- | --- | --- | --- |
| 100 | 10 / 20 | percent | 90 / 120 |
| -100 | 10 / 20 | percent | -110 / -80 |
| 100 | -1 / 20 | percent | nincs / 120 |
| nom_nom | -1 / 20 | absolute | -1 / 20 |

Ha a két határ egyforma, nézz utána a teszteren. Ilyenkor a sor megmaradhat, de nincs értelmes kétoldali képességmutató. A `--strict-limits` megállítja a futást, ha egy megtartott határt még tisztázni kell. [Itt egy DCL-minta](sample%20dcl.dcl).

## Mit mentett a program?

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
| `NUMERIC_CANDIDATE` | Számításra alkalmas adat. Nem termékjóváhagyás. |

## Egy egész mappát szeretnék ellenőrizni

Az első parancs telepít, a második listáz, a harmadik egy fájlon indul. Ha egy korábbi másolatot vizsgálsz újra, add meg a teljes nevét.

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
| `--threshold N` | Auditküszöb felülírása. Alapból B8 vagy 1,67. |
| `--default-target N` | Elkülönített szimuláció céljának alapértéke. Egyébként küszöb + 0,02. |
| `--sheet NAME` | Forráslap kiválasztása. |

Próbához például így kérhetsz 1,70 és 2,00 közötti Cpk-t. Ha futás közben írnád be a határokat, a `--range 1.70 2.00` helyére írj `--batch`-et.

```powershell
python cpk_measurement_audit.py "C:\Measurements\CPK" --range 1.70 2.00 --seed 42
```

A program a már megfelelő sorokat békén hagyja. A többi értékelhető sorhoz eltérő célokat választ, majd kerekítés után újraszámol. A `SYNTHETIC_VALIDATED` a próbasorra vonatkozik. A `NO_VALID_SAMPLE` azt jelzi, hogy nem sikerült ilyen mintát előállítani. A másolat új `SYNTHETIC TEST AUDIT` lapjára kerülő próbaadatokat ne add tovább mérésként.

## Ha másképp indítanád

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | A DCL-keresés kezdőmappája. Alapból a script/EXE mappája. |
| `--template PATH` | A sablon közvetlen kiválasztása fájlúttal vagy támogatott fájlnévvel. |
| `--template-dir PATH` | A hálózati sablonmappa helyett használható könyvtár. |
| `--tolerance-config PATH` | A tűrésértelmezési JSON megadása. |
| `--strict-limits` | Leállítja a riportkészítést, ha a megtartott specifikáció felülvizsgálatra szorul. |
| `--accept-inferred` | Korábbi verziókkal való kompatibilitás. A nulla szélességű tűrések megtartásához nem szükséges. |
| `--characteristic-mismatch ask` | Eltérés esetén döntést kér (alapértelmezett). |
| `--characteristic-mismatch include` | Az érintett jellemző megtartása nyers szövegként, képességszámítás nélkül. |
| `--characteristic-mismatch skip` | Az érintett jellemző kihagyása. |
| `--ignore-gravir-identifier` | A felismert GRAVIR-azonosítók eltéréseinek kezelése numerikus értékelés nélkül. |
| `--quiet` | Hibakeresési üzenetek elrejtése. |
| `--no-pause` | Kilépéskor nem kér billentyűnyomást. |
| `--help` | Parancssori súgó. |

A [sablonkeresést](README_TEMPLATES.md) és a [windowsos indítást](MANUAL.md) külön is megtalálod.

## Ha még nincs kész a DCL

### Tracey XLSX → DCL

A [dcl_from_traceymain.py](dcl_from_traceymain.py) a függőleges Tracey-exportot alakítja át. Az A:H mezők: `SORSZAM`, `DATUM`, `FOLYAMATSZAM`, `ALLOMASNEV`, `MI`, `MENNYI`, `ALSO`, `FELSO`. A `--check` csak az előzetes ellenőrzésre szolgál.

```powershell
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --check --no-pause
python .\dcl_from_traceymain.py --input "C:\Measurements\trace_src.xlsx" --output "C:\Measurements\CPK" --no-pause
```

`--input` nélkül a `--root` alatt keresett `src` jelölésű exportból indul. Az alapértelmezett cél `dcl__output`. Az 50-es `--target` elvárt darabszám, nem adatpótlási beállítás. A konverter a mérési futásokat különíti el, nem értelmezi a tűréspolitikát és nem bontja az összetett koordinátákat. Az új export felülírhatja az azonos nevű korábbi DCL-t.

### Wide / HVCH XLSX → DCL

A [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) esetén egy sor egy mérési futás. A mérési oszlopok MIN / érték / MAX hármasokat alkotnak. B: sorozatszám, E: időpont. A `SOURCE_EXCEL` és `OUTPUT_DIR` változókat a scriptben kell megadni. Részletek: [README_WIDE_EXPORT.md](README_WIDE_EXPORT.md). A `nom_nom` jelölés az alapértelmezett közös politika szerint abszolút határokat jelent.

### DCL kísérőadatok egységesítése

```powershell
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --check --no-pause
python .\batch_mod_dcls.py --root "C:\Measurements\CPK" --replace "REGI_NEV" "UJ_NEV" --no-pause
```

Először mindig ellenőrző futtatást végezz. A tényleges módosítás megerősítést és `.dcl.bak` mentést használ. Meglévő mentést nem ír felül. A mérést és a státuszt az alapmód védi. A `--allow-measurement-edits` kizárólag engedélyezett formátumkonverzióhoz való, nem a mért eredmények utólagos javításához.

### Optikai koordináták szétválasztása

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\CPK" --apply --backup --no-pause
```

Az ismert `CIEX`, `CHROMACITY`, `CHROMATICITY` végű koordinátapárokat `_X` és `_Y` jellemzőkre lehet szétválasztani. A CIE xy tartományon kívüli érték figyelmeztetés, nem automatikusan javítandó adat. Ellenőrizd a `dcl_audit.csv` és a `dcl_chroma_summary.csv` állományokat. A generátor önállóan nem választja szét a koordinátapárokat. A sorszámhoz kötött tűrésfelülírásokat az átalakítás után vizsgáld felül.

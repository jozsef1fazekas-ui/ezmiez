# Wide / HVCH export – XLSX → DCL

[Főoldal](README.md) · [Cpk](README_CPK.md) · [R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md)

## 1. Mikor használd?

A [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) a tesztberendezés vízszintes (wide / HVCH) Excel-exportjából készít DCL-fájlokat. Minden mérési adatsorból egy DCL készül. A függőleges Tracey-exporthoz másik programot kell használni.

A konverter nem változtatja meg az eredeti Excel-fájlt, nem készít Cpk- vagy R&R-riportot, és nem rendezi mérési körökbe a fájlokat. Ehhez külön programok tartoznak.

### Milyen legyen a forrás Excel-fájl?

| Helye | Mit tartalmazzon? |
| --- | --- |
| 1. sor | Egyedi oszlopnevek. |
| B oszlop | `Azonosito`: kizárólag számjegyekből álló darabazonosító. Ez kerül a DCL-fájlnévbe. |
| E oszlop | `TestTime`: számként tárolt Excel-dátum és időpont. |
| A:P oszlop | A méréshez tartozó kísérőadatok. |
| Q oszloptól | Jellemzőnként három oszlop: `<név>_MIN`, `<név>`, `<név>_MAX`. |

A program a fejlécben szereplő nevek alapján keresi meg az összetartozó oszlopokat, nem a sorrendjük alapján. A DCL jellemzőinek sorrendjét a középső, mért értéket tartalmazó oszlopok sorrendje adja. Az `Azonosito` és `TestTime` fejlécek írásmódja pontosan egyezzen. Ha az azonosító elején nulla van, Excelben szövegként őrizd meg: az egyéni számformátum csak a megjelenést változtatja meg. Például a `Voltage_MIN`, `Voltage` és `Voltage_MAX` egy jellemzőhöz tartozik. A MIN és MAX az előírt alsó és felső tűréshatár (LSL és USL), nem a mért adatok legkisebb és legnagyobb értéke.

Ez nem általános Excel-importáló. A fenti szerkezetet, az oszlopneveket és az adatok formátumát be kell tartani. A Cpk- és R&R-riportsablonok nem használhatók forrásként.

## 2. Beállítás és futtatás

A program a GitHubon már `.py` kiterjesztéssel szerepel. Megtarthatod az eredeti fájlnevet, nem kell átnevezni. Python 3.10 vagy újabb szükséges a jelenlegi változathoz (`Path.write_text(..., newline=...)`); külön Python-csomag telepítése nem szükséges a konverzióhoz. A Cpk- és R&R-riportkészítőknek ettől eltérő függőségeik vannak.

A program elején ezt a három beállítást módosítsd a saját fájlodnak megfelelően:

```python
SOURCE_EXCEL = Path(r"C:\Measurements\src.xlsx")
OUTPUT_DIR = Path(r"C:\Measurements\hvch_dcl")
SHEET_NAME = None
```

| Beállítás | Mit adj meg? |
| --- | --- |
| `SOURCE_EXCEL` | A mérési adatokat tartalmazó XLSX-fájl elérési útját. |
| `OUTPUT_DIR` | A kész DCL-fájlok új mappáját. |
| `SHEET_NAME` | Több munkalap esetén a feldolgozandó munkalap pontos nevét. Egyetlen munkalapnál maradhat `None`. |

Az eredeti beállítás egy konkrét HVCH Excel-fájlt keres a program mappájában, és ugyanott hozná létre a `hvch_dcl` mappát. A `ROOT` a Python-fájl, EXE esetén az EXE mappája. A forrásfájl nevében nem kell szerepelnie a `src` szónak (ez a Tracey konverter automatikus kereséséhez tartozik).

A konverter nem fogad `--input`, `--output` vagy `--sheet` kapcsolót. Ha több munkalap miatt a hibaüzenet `--sheet` megadását kéri, valójában a fenti `SHEET_NAME` beállítást kell módosítani.

Indítás PowerShellből, a program mappájában:

```powershell
python '.\dcl_gen_from_wide(hvch_type).py'
```

Ha Windows alatt EXE-t szeretnél készíteni, telepített PyInstaller mellett:

```powershell
python -m PyInstaller --clean --onefile '.\dcl_gen_from_wide(hvch_type).py'
```

A célmappa még ne létezzen; a program nem írja felül a korábbi kimenetet. A mérési sorokat először ellenőrzi, és csak utána kezdi el a fájlok kiírását. Írási hiba esetén azonban maradhat részleges kimenet; ezt ne használd teljes mérési készletként. A konverter ellenőrzi a hiányos jellemzőhármasokat, a hiányzó vagy nem számszerű mérési értékeket és határokat, a felcserélt MIN/MAX határokat és az ismétlődő darabazonosító–időpont párokat. Képletet vagy Excel-hibaértéket tartalmazó forráscellát nem fogad el. Nyers mérési értékeket adj meg, ne képletekkel számoló riportot.

## 3. Milyen DCL-fájlok készülnek?

Egy mérési sor példája (szemléltető adatokkal):

```text
0, Voltage, 12.02, nom_nom, 11.5, 12.5
```

A `nom_nom` jelölés azt jelenti, hogy a két határ abszolút érték, kivéve, ha a közös tűrésbeállítás ezt felülírja. A konverter a mérési értéket és a határokat az Excelben tárolt számszöveg alapján adja tovább, nem kerekíti át őket.

A mérés státuszát a konverter állapítja meg: ha a mért érték az előírt határok között van (a határokat is beleértve), a státusz `0`, egyébként `1`. A teljes DCL fejlécében `PASS` vagy `FAIL` szerepel. Ezek nem az eredeti tesztberendezésből átvett státuszok. A fejlécben a darabazonosító és a másodperc pontosságú mérési idő is szerepel; a fájlnév hat törtmásodperc-jegyet is tartalmaz.

```text
123456789012__2026-12-14_09-01-06.000000.dcl
```

A DCL-ek mellett két ellenőrző fájl készül:

| Fájl | Mire használható? |
| --- | --- |
| `conversion_manifest.csv` | Megmutatja, melyik Excel-sorból melyik DCL készült, a darabazonosítóval, időponttal, felhasználóval és további forrásadatokkal együtt. |
| `part_counts.csv` | Megmutatja, darabonként hány mérési futás szerepel az exportban. |

A program kiírja a különböző specifikációs összeállítások számát, a nulla szélességű tűréssel előforduló jellemzők számát, a darabonkénti és a felhasználónkénti futások számát. Jelzi, ha az export nem tíz darab tíz-tíz mérését tartalmazza. Ettől még a konverzió elkészül; nem töröl méréseket, és nem egészíti ki a hiányzó adatokat.

## 4. R&R feldolgozás és sablonválasztás

A DCL-fájlok elkészítése után rendezd őket a mérési körök szerint. Először nézd át a rendezési tervet, majd indítsd a tényleges másolást:

```powershell
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root "C:\Measurements\hvch_dcl" --time-source filename
```

A `--check --resolve` ellenőrzés során a hiányzó és felesleges körökről is dönthetsz, de nem készülnek el a célfájlok. A tényleges rendezés külön futás, ezért az eltéréseket ott is meg kell adni. A rendező új, még nem létező célmappát vár (`--output` kapcsolóval másikat is megadhatsz).

Az időrendhez a fájlnévben szereplő mérési időpontot használd (a menüben a 4. lehetőség). A fájl létrehozásának vagy módosításának ideje a konverzió vagy a másolás időpontja is lehet.

A rendező alapból a `hvch_dcl/rr_rounds` mappát hozza létre. Az első három kör A, a következő három B, a 7–9. kör C operátorhoz tartozik. A 10. kör kiegészítő mérés. Minden körben az `01.dcl`–`10.dcl` fájlnevek ugyanazokat a fizikai darabokat jelölik. A vizsgálatból kizárt mérések az `extra/<darabhely>/` mappába kerülnek, az eredeti DCL-ek megmaradnak.

Ellenőrizd a `conversion_manifest.csv`, a `rr_grouping_manifest.csv` és a `rr_exclusions.csv` fájlokat, valamint a tényleges operátori sorrendet. A megfelelő darabszám önmagában még nem igazolja a helyes mérési tervet: tíz mérés között is lehet idegen futás vagy hiányzó ismétlés.

A jelenlegi `rrmain.py` (Rev. 4.1) megőrzi a számozott darabhelyeket. Ha például a `04.dcl` hiányzik, az `05.dcl` nem kerül a helyére. Hiányos vizsgálatnál használható a `--allow-incomplete`, de az első kilenc körben hiányzó mérés esetén a riport csak az adatok betöltésének ellenőrzésére szolgál. Az MSA4 vizsgálathoz 90 valódi, számszerű és a mérési terv szerint elvégzett mérés kell. A 10. kör hiánya esetén külön ellenőrizd a 100 mérést igénylő eredményeket is.

### Melyik R&R-sablont válaszd?

| Sablonfájl | Változat |
| --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | Angol, a mért szóráson alapuló 6σ grafikon. |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Magyar, a mért szóráson alapuló 6σ grafikon. |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | Angol, beállítható cél-Cpk-hoz tartozó grafikon. |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Magyar, beállítható cél-Cpk-hoz tartozó grafikon. |

A négy sablon közös MSA4 és EMP felépítésű. A riportkészítő indításkor sablonválasztó menüt jelenít meg, ha nem adsz meg `--template` értéket. Ellenőrző (`--check`) módban nincs szükség sablonra. A keresési sorrendet és a közös NAS-útvonalat a [sablonútmutató](README_TEMPLATES.md) tartalmazza. A nyers adatok a `FICHIER DE MESU` munkalapra kerülnek a riportkészítés során; a wide konverter közvetlenül nem használja ezeket a sablonokat.

Példa magyar, 6σ alapú R&R-riport készítésére, helyben rendelkezésre álló sablonnal (a megadott útvonal csak példa):

```powershell
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\hvch_dcl\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx
```

A részletes lépéseket, köztük a hiányos adatok és a tűréshatárok kezelését, az [R&R útmutató](README_RANDR.md#3-indítás-és-sablonválasztás) ismerteti.

## 5. Mi történik, ha a MIN és a MAX egyenlő?

Digitális állapotok, számmal jelölt válaszkódok és egyetlen megengedett értékkel megadott jellemzők esetén előfordulhat, hogy az alsó és felső tűréshatár megegyezik. A konverter ezt megőrzi, ha az adat számszerű. Szöveges szoftververziót vagy állapotjelzést nem fogad el nyers mérési értékként.

A tűrésmező szélessége ilyenkor:

$$TW=USL-LSL=0$$

Mindkét riportkészítő alapból megtartja az érvényes numerikus, egyenlő határokat és a mérési adatokat. Ez önmagában nem akadályozza a riport elkészítését. Ellenőrizd a `cpk_limit_audit.csv`, illetve az `rr_limit_audit.csv` fájlt. A nulla szélességű tűréshez már nem kell `--accept-inferred`; az egyéb felülvizsgálandó tűrésértelmezéseknél ennek továbbra is lehet szerepe. A `--strict-limits` szigorúbb ellenőrzésre szolgál, és nem adható meg együtt a `--accept-inferred` kapcsolóval.

A Cpk képességmutatói ilyen esetben üresek maradnak; az eredeti mérnöki tűrésmezőre vonatkozó R&R tűrésarány sem értelmezhető. Az érvényes, tűréstől független MSA4 és EMP mutatók ettől még kiszámíthatók. Külön jóváhagyott pozitív EMP-tűrésmező felülbírálással a modern tűrésarány más alapon számítható (lásd az [R&R útmutatót](README_RANDR.md)); az eredeti határok ettől nem változnak meg. A standardizált sablonokban a nulla szélességű tűréshez tartozó nyers mérési cellák szürkék. Ez nem ugyanaz, mint a konverter határérték alapján képzett `PASS` vagy `FAIL` jelzése.

Ne módosítsd a határokat azért, hogy a program elfogadja az adatokat. Egy állapot vagy válaszkód helyességének vizsgálatát nem helyettesítik a folytonos mérésekre szolgáló statisztikai mutatók.

### Eltérő vagy hibás specifikációk

A wide konverter minden sor saját MIN/MAX értékeit őrzi meg. A különböző sorok eltérő, de önmagukban érvényes határai nem akadályozzák a konverziót. A hiányzó, nem numerikus, nem véges vagy felcserélt határoknál viszont már a konverter hibát jelez. A későbbi DCL-feldolgozás interaktív kezelése nem írja felül ezt a bemeneti követelményt.

Ha a DCL-ekben azonos helyen és azonos néven szereplő jellemző névleges értéke vagy nyers tűréshatára eltér, a jelenlegi Cpk- és R&R-riportkészítő jellemzőnként kérdez. A DCL-ben talált hibás specifikációk is felülvizsgálatra kerülhetnek.

| Válasz | Következmény |
| --- | --- |
| `Y` vagy `I` | Folytatás, a nyers értékek megőrzése szövegként, számszerű kiértékelés nélkül. |
| `S` vagy Enter | A jellemző kihagyása; a további jellemzők helye nem tolódik el. |
| `N` | A futás megszakítása; az adott vizsgálat meglévő riportját nem írja felül. |

A `--characteristic-mismatch ask` az alapbeállítás; az `include` és `skip` mód automatikusan dönt. A `--ignore-gravir-identifier` a felismert GRAVIR szöveges azonosítókhoz használható, nem általános eltérés-elfogadó kapcsoló. A wide konverter maga csak numerikus mért értékeket fogad el, így ez a kapcsoló elsősorban más forrásból származó DCL-eknél hasznos.

A döntéseket a `cpk_mismatch_audit.csv` vagy `rr_mismatch_audit.csv` rögzíti. A rekordok eltérő száma, neve vagy sorrendje, illetve az egymással nem egyező mértékegységek továbbra is külön szerkezeti problémák; a riportkészítők nem igazítják egymáshoz önkényesen a jellemzőket.

## 6. Cpk feldolgozás és sablonválasztás

A wide konverter a gyártást jól jellemző, különálló darabok mérési adataiból is készíthet DCL-eket. Az ilyen vizsgálat forrását és kimenetét tartsd külön az ismételt R&R-mérésektől. Például a Cpk-hoz állítsd az `OUTPUT_DIR` értékét `C:\Measurements\CPK\hvch_dcl` útvonalra.

A `cpkmain.py` a megadott mappában és az almappáiban is keres, és minden DCL-t tartalmazó mappához külön riportot készít. Ne legyenek a Cpk keresési mappája alatt nyers R&R-adatok, rendezett körök vagy kizárt mérések.

### Melyik Cpk-sablont válaszd?

| Sablonfájl | Változat |
| --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Angol, a mért szóráson alapuló 6σ grafikon. |
| `base_Cpk_configurable_target_EN.xlsx` | Angol, beállítható cél-Cpk. |
| `base_Cpk_configurable_target_HU.xlsx` | Magyar, beállítható cél-Cpk. |

A három eredeti sablon adatlapja `trial5`, a grafikon munkalapja `Characteristic chart`. A riportkészítő a termék megnevezése alapján átnevezi az adatlapot. A konverzióhoz egyik sablonra sincs szükség.

A Cpk-riportkészítő legfeljebb 1000 jellemzőt és mappánként legfeljebb 200 mintát dolgoz fel. Ezek a riportkészítő korlátai, nem a wide konverteré. A R&R dinamikus elrendezése az eredeti 50 jellemzőn túl is bővül.

Példa magyar, beállítható cél-Cpk riport készítésére:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK\hvch_dcl" --template .\templates\base_Cpk_configurable_target_HU.xlsx
```

A `--template` elhagyásával mindkét riportkészítőnél választhatsz az elérhető sablonok közül. Az elsődleges sablonmappa a következő hálózati útvonal:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

Ha a választott fájl ott nincs meg, a program a saját könyvtárában, majd annak `templates` almappájában keresi. A `--template-dir` az elsődleges sablonmappát módosítja. Ez nem a DCL-ek forrás- vagy célmappája.

További részletek: [Cpk útmutató](README_CPK.md) és [Excel-sablonok](README_TEMPLATES.md).

## 7. Ellenőrzés a felhasználás előtt

A konverzió után ellenőrizd a darabazonosítókat, a mérési időket, a mértékegységeket és a műszaki határokat az eredeti exporttal szemben. R&R esetén az operátorok tényleges sorrendjét és a darabhelyeket is ellenőrizd. Cpk-hoz ne használj egy darabról többször felvett R&R-adatokat független gyártási mintákként.

A riportok megnyitása után az Excelben számoltasd újra az eredményeket. Az opcionális mérési auditprogramok (`cpk_measurement_audit.py`, `rr_measurement_audit.py`) külön tesztmásolatot készítenek; a szintetikus értékek és az audit megjegyzései csak a `SYNTHETIC TEST AUDIT` munkalapra kerülnek. Ezeket a szimulált értékeket nem szabad valódi mérésként, termékfelszabadításra vagy új DCL-forrásként használni.

A dokumentáció a 2026-12-17-én elérhető konverter-, rendező- és riportkészítő-források, valamint a korábban elkészített helyi útmutatók alapján frissült. Ez forráskód-ellenőrzés, nem új HVCH-konverziós vagy Excel-validálási teszt. A távoli sablonarchívumot nem ellenőriztük.

# Ezmiez – Cpk és Gage R&R

A programok a DCL mérési fájlok előkészítésében, a folyamatképesség (Cpk) és a mérőrendszer (Gage R&R) vizsgálatában segítenek. Az eredményeket Excel-riportokban lehet áttekinteni. Külön programok állnak rendelkezésre a riportok ellenőrzésére és a szoftver tesztelésére.

## Útmutatók

| Útmutató | Miről szól? |
| --- | --- |
| [Használati útmutató – gyakorlati példa](manual.md) | Lépésről lépésre: Cpk és R&R riport, PyCharm-paraméterek, EXE készítése és indítása, ellenőrzés. |
| [Cpk – 101](README_CPK.md) | Mintavétel, adatok beolvasása, képességmutatók, grafikonok, tűréshatárok és ellenőrzés. |
| [Gage R&R – 101](README_RANDR.md) | Mérési terv, a fájlok rendezése mérési körök szerint, MSA4, korábbi számítási módszerek és EMP. |
| [Wide / HVCH XLSX → DCL](README_WIDE_EXPORT.md) | Soronkénti Excel-export átalakítása, MIN/MAX értékek, fájlútvonalak és azonosítók. |
| [Excel-sablonok](README_TEMPLATES.md) | Sablonválasztás, mappák és ellenőrzés Excelben. |
| [Rövidítések – EN/HU](ABBREVIATIONS.md) | Angol és magyar szakkifejezések, jelölések. |

## 1. Cpk és Gage R&R – két külön vizsgálat

| | Cpk/Ppk | Gage R&R |
| --- | --- | --- |
| Mire ad választ? | Hol van a gyártott darabok átlaga a tűréshatárokhoz képest, és mekkora a szórás? | A mért értékek eltéréséből mennyi adódik a mérőrendszerből, és mennyi a darabok közötti különbségből? |
| Milyen adatok kellenek? | A gyártást jól jellemző, különálló darabok mérései. | Ugyanannak a tíz darabnak az ismételt mérései, a meghatározott kezelői sorrendben. |
| Mi készül belőle? | DCL-mappánként egy Excel-riport. | A Rev. 4.1 változatban vizsgálatonként egy Excel-riport. |

> [!IMPORTANT]
> Az R&R-hez gyűjtött ismételt méréseket ne használd fel gyártási Cpk-vizsgálathoz. Ugyanannak a darabnak a többszöri mérése nem mutatja meg a gyártott darabok közötti eltérést, így a Cpk túl kedvező lehet. A program nem választja szét automatikusan a kétféle adatot. A Cpk-program az almappákban is keres, ezért az R&R fájlokat a Cpk mappáján kívül tárold.

### Cpk-sablonok

| Fájlnév | Változat |
| --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Angol, fix 6σ alapú számítás. |
| `base_Cpk_configurable_target_EN.xlsx` | Angol, beállítható célérték. |
| `base_Cpk_configurable_target_HU.xlsx` | Magyar, beállítható célérték. |

Mindhárom sablon megtartja a negatív Cpk-értékeket. A riport a teljes minta szórásával számol, ezért a Cpk néven feltüntetett mutató Ppk jellegű. A számítás részleteit a [Cpk útmutató](README_CPK.md) mutatja be.

### Gage R&R-sablonok

| Fájlnév | Változat |
| --- | --- |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | Angol, 6σ, MSA4 és EMP. |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Magyar, 6σ, MSA4 és EMP. |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | Angol, beállítható célérték, MSA4 és EMP. |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Magyar, beállítható célérték, MSA4 és EMP. |

A mérési tervet és a számítási módokat a [Gage R&R útmutató](README_RANDR.md) ismerteti.

## 2. Telepítés

Az összes program használatához legalább Python 3.10 ajánlott. A riportkészítő programok Python 3.9 vagy újabb verzióra készültek; a wide konverter egyik fájlírási beállításához (`Path.write_text(newline=...)`) Python 3.10 szükséges.

```powershell
python -m pip install openpyxl pandas lxml
# Ha Windows alatt EXE-fájlt is szeretnél készíteni:
python -m pip install pyinstaller
```

A programok a már rendelkezésre álló `.xlsx` sablonokat használják. A sablonokat nem kell a riportok méretéhez kézzel átalakítani. Az alapértelmezett közös sablonmappa:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

Ha nem adsz meg sablont, indításkor számozott menüből választhatsz. A keresés sorrendje: közös sablonmappa, a Python-program vagy az EXE saját mappája, majd annak `templates/` almappája. A menü megmutatja a megtalált fájlok teljes útvonalát; a `Q` megszakítja az indítást. A `--template PATH` kapcsolóval közvetlenül kiválasztható egy fájl, a `--template-dir PATH` pedig másik közös sablonmappát ad meg. A `--root` a mérési adatok mappája, nem a sablonoké. A programok közvetlenül ZIP-fájlból nem olvasnak sablont.

A részleteket az [Excel-sablonok](README_TEMPLATES.md) útmutatóban találod.

Javasolt mappaszerkezet:

```text
ezmiez/
  cpkmain.py
  rrmain.py
  rr_layout.py
  tolerance_policy.py
  tolerance_config.json
  dcl_groupper_for_randr.py
  dcl_from_traceymain.py
  dcl_gen_from_wide(hvch_type).py
  ...
  templates/                # helyi Excel-sablonok (ha szükséges)
C:/Measurements/
  CPK/                      # gyártott darabok mérései
  RR/raw/                   # ismételt mérések
  RR/rr_rounds/             # mérési körök szerint rendezett fájlok
```

A wide konverter neve `dcl_gen_from_wide(hvch_type).py`. A zárójelek miatt PowerShellben az elérési útját tedd idézőjelek közé. Lásd a [wide export útmutatót](README_WIDE_EXPORT.md).

## 3. Melyik program mire való?

| Program | Feladat | Mikor kell indítani? |
| --- | --- | --- |
| [dcl_from_traceymain.py](dcl_from_traceymain.py) | Tracey Excel-export átalakítása DCL-fájlokká. | Ha ilyen Excel-exportból indulsz. |
| [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) | HVCH Excel-export: minden adatsorból egy DCL, abszolút MIN/MAX határokkal. | Külön, a forrás- és célmappa beállítása után. |
| [batch_mod_dcls.py](batch_mod_dcls.py) | Engedélyezett kísérőadatok javítása, előzetes ellenőrzéssel és biztonsági mentéssel. | Szükség szerint. |
| [dcl_checker_chromamain.py](dcl_checker_chromamain.py) | Optikai X/Y értékek szétválasztása, hiányjelzők kezelése. | Szükség szerint. |
| [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) | R&R mérési körök rendezése, eltérések kezelése, többletfájlok elkülönítése. | R&R előtt, ha a fájlok még nincsenek rendezve. |
| [cpkmain.py](cpkmain.py) | Cpk Excel-riport készítése mappánként. | Cpk-vizsgálathoz. |
| [rrmain.py](rrmain.py) | Egy R&R Excel-riport készítése, a jellemzők számához igazodva. | R&R-vizsgálathoz. |
| [rr_layout.py](rr_layout.py) | Az R&R munkafüzet méretének és hivatkozásainak igazítása. | Nem kell külön indítani. |
| [tolerance_policy.py](tolerance_policy.py) | A két riportkészítő közös tűréshatár-kezelése. | Nem kell külön indítani. |
| [tolerance_config.json](tolerance_config.json) | A jóváhagyott tűrésértelmezési beállítások. | Külső beállításfájl. |
| [cpk_measurement_audit.py](cpk_measurement_audit.py), [rr_measurement_audit.py](rr_measurement_audit.py) | A riportok ellenőrzése és külön megjelölt tesztmásolat készítése. | Szükség szerint. |

A [mailmain.py](mailmain.py) külön Windows/Office-automatizálási program, nem része a mérési folyamatnak.

## 4. Milyen formátumban vannak a mérési adatok?

| Kiindulási fájl | Teendő |
| --- | --- |
| DCL | Nincs szükség Excel-konverzióra. |
| Függőleges Tracey Excel-export | Használd a `dcl_from_traceymain.py` programot. Ha nem adod meg a `--input` kapcsolót, a program a `src` szöveget tartalmazó fájlnevet keresi. |
| Vízszintes HVCH Excel-export (`név_MIN`, `név`, `név_MAX`) | Használd a wide konvertert. Állítsd be a `SOURCE_EXCEL` és az `OUTPUT_DIR` változókat. A B oszlopban van a sorozatszám, az E oszlopban a mérés időpontja. |

Wide konverzió után az R&R rendező a fájlnévben megőrzött időpont szerint is tud rendezni (4. menüpont). A többletmérések az `extra/<darabhely>/` mappába kerülnek, a hiányzó mérés helye üres marad. A 10. mérési kör kiegészítő adatokat tartalmaz, az `extra/` mappa viszont a vizsgálatból kihagyott méréseket. A kettő nem ugyanaz.

## 5. Gyors indítás

A parancsokat a programok mappájából futtasd. Az alábbi első és harmadik parancs megnyitja a sablonválasztó menüt. Az R&R ellenőrző módja (`--check`) nem készít munkafüzetet, és nem kér sablont.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
```

A Rev. 4.1 R&R sablonokban az 50 jellemző az eredeti elrendezés része, nem felső korlát. Az `rr_layout.py` az öt munkalapot a referencia-DCL-ben található jellemzők számához igazítja. A mérési terv változatlan: 90 R&R mérési hely és 10 kiegészítő hely. A korábbi számítási módszerek is megmaradnak. Az R&R elrendezése 1000 jellemzőnél is használható, nem ez a modul felső korlátja. A Cpk-program legfeljebb 1000 jellemzőt és mappánként 200 mintát kezel. A Cpk eredmény- és mérési sorai szükség esetén az 1004. sorig bővülnek, a grafikonválasztóval és a meglévő feltételes formázással együtt. A sablonfájlok változatlanok maradnak.

### 5.1. Eltérések a DCL-fájlok között

Ha az azonos helyen található jellemző névleges értéke, nyers alsó vagy felső határa eltér a fájlokban, vagy a tűréshatár számítása hibás, a két generátor alapesetben döntést kér. Nem kever össze eltérő tűréseket, és a következő jellemzők helyét sem tolja el.

| Válasz | Mit csinál a program? |
| --- | --- |
| `Y` vagy `I` | Folytatja, az érintett jellemző nyers adatait megtartja, de nem számol hozzá statisztikai eredményt. |
| `S` vagy Enter | Kihagyja a jellemzőt, a helye üres marad. |
| `N` | Megszakítja a futást. Az adott vizsgálathoz nem készül új riport, a már létező riportot nem írja felül. |

A döntések a `cpk_mismatch_audit.csv`, illetve az `rr_mismatch_audit.csv` fájlban követhetők vissza. A `--characteristic-mismatch ask` az alapértelmezés; az `include` és `skip` módok kérdés nélkül döntenek. A `--ignore-gravir-identifier` a felismert GRAVIR-azonosítókat automatikusan megtartja nyers adatként az `ask` módban. A jellemzők darabszámának, nevének, sorrendjének és mértékegységének ellenőrzése továbbra is szükséges: a program nem párosítja át automatikusan a sorokat.

### 5.2. Nulla szélességű és hiányzó tűrés

Ha $USL=LSL$, mindkét generátor alapból megtartja a méréseket és a határokat, jelzi az esetet a limit-auditban, és folytatja a riport készítését. A nulla tűrésmezőből nem számít érvényes tűrésarányt. A Cpk képességmutatói üresek maradnak, az R&R-ben a tűréstől független mutatók a megfelelő mérési adatokból továbbra is kiszámíthatók. Külön, pozitív EMP-tűrésmező megadása esetén az arra épülő mutató külön értelmezendő. A `--strict-limits` szigorúbb ellenőrzéskor leállítja a riportkészítést a felülvizsgálandó tűrések miatt. A régi `--accept-inferred` kapcsoló megmaradt, de a nulla szélességű határok alapértelmezett megtartásához már egyik generátornál sem szükséges. A két kapcsoló nem használható együtt.

A legutóbb egységesített sablonokban a határon belüli mérés zöld, a határon kívüli piros. A nem értékelhető, hiányzó vagy nulla szélességű tűrésű mérés szürke. Egy meglévő egyoldali határ alapján az egyedi mérés még értékelhető. Az R&R minősítés köztes tartománya sárga. A színezés nem helyettesíti a statisztikai ellenőrzést. A generált legacy VALEO és QS9000 eredményeket a program külön védi a hiányos, állandó és érvénytelen tűrésű adatokból származó félrevezető minősítések ellen.

## 6. Mit ellenőrizz éles használat előtt?

A Python-program beírja az adatokat és a képleteket, de nem helyettesíti az Excel számítását. Nyisd meg az elkészült fájlt Excelben, és ellenőrizd az újraszámolt eredményeket, a határértékeket, a kiválasztott jellemzőt, a nyomtatási képet és a CSV ellenőrző fájlokat.

A `sample dcl.dcl` csak a DCL szerkezetét mutatja be, önmagában nem elegendő statisztikai vizsgálathoz.

Az auditprogramok tesztmásolatait `_SYNTHETIC_TEST_ONLY` jelölés különbözteti meg. Az ellenőrzés eredményei, megjegyzései és a szimulált adatok kizárólag a `SYNTHETIC TEST AUDIT` munkalapra kerülnek. Az eredeti munkalapok, mérési értékek, képletek, megjegyzések és grafikonok változatlanok maradnak a másolatban is. A szimulált értékek nem helyettesítik az eredeti méréseket. A tesztmásolatokat csak elkülönített szoftverteszteléshez használd, ne mérési bizonyítékként, termékfelszabadításhoz vagy éles adatimporthoz.

## 7. Fontos tudnivalók a frissítéshez

- Az `rrmain.py` a `01.dcl`–`10.dcl` nevű fájloknál megtartja az egyes darabok helyét. Ha hiányzik például a `04.dcl`, az ötödik darab nem kerül a negyedik helyére. Hiányos vizsgálathoz a `--allow-incomplete` kapcsoló szükséges. A régi, nem sorszámozott fájlneveket csak teljes mérési kör esetén fogadja el rendezett sorrendben.
- A `cpkmain.py` és az `rrmain.py` mellett tartsd meg a hozzájuk tartozó közös Python-modulokat. A módosított Python-fájlok nem frissítik automatikusan a korábban elkészített EXE-ket; azokat újra kell fordítani.
- A riportok megnyitása után az Excel újraszámítása és a megjelenítés ellenőrzése továbbra is szükséges. A közös hálózati mappában elérhető sablonverziót is ellenőrizd, mert a program a kiválasztott fájl meglévő formázását használja.

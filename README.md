# Ezmiez – Cpk és Gage R&R

DCL mérési állományok előkészítésére, Excel-alapú folyamatképesség- és mérőrendszer-vizsgálatok készítésére, valamint az eredmények ellenőrzésére szolgáló Python-programok.

## Útmutatók

| Dokumentum | Tartalom |
| --- | --- |
| [MANUAL.md](MANUAL.md) | Gyakorlati munkamenet, PyCharm, EXE, riportkészítés. |
| [README_CPK.md](README_CPK.md) | Mintavétel, képességmutatók, Cpk riport. |
| [README_RANDR.md](README_RANDR.md) | Mérési terv, MSA4, legacy VALEO/QS9000 és EMP. |
| [README_TEMPLATES.md](README_TEMPLATES.md) | Excel-sablonok és karbantartásuk. |
| [README_WIDE_EXPORT.md](README_WIDE_EXPORT.md) | HVCH / wide XLSX export átalakítása DCL formátumba. |
| [ABBREVIATIONS.md](ABBREVIATIONS.md) | Magyar és angol szakmai rövidítések. |

## 1. Vizsgálat kiválasztása

| | Cpk/Ppk | Gage R&R |
| --- | --- | --- |
| Cél | A gyártási folyamat és a specifikáció viszonyának vizsgálata. | Az ismételhetőség, reprodukálhatóság és darabok közötti eltérés elkülönítése. |
| Bemenet | Független, a termelést reprezentáló darabok. | 10 darab × 3 kezelő × 3 ismétlés, azaz 90 alapmérés; további 10 kiegészítő mérési hely. |
| Kimenet | DCL-mappánként egy riport. | Vizsgálatonként egy riport. |

> [!IMPORTANT]
> A két vizsgálat nyers adatait külön mappákban kell tartani. A Cpk-program rekurzívan keres DCL-fájlokat. Az ismételt R&R-mérések nem helyettesítik a független gyártási mintát; az ezekből kapott összevont képességmutató csak leíró jellegű.

A Cpk riport a teljes minta szórását használja, ezért a Cpk feliratú mutató Ppk jellegű. A negatív képességmutatók megmaradnak.

## 2. Telepítés és sablonválasztás

A teljes eszközkészlethez Python 3.10 vagy újabb ajánlott.

```powershell
python -m pip install openpyxl pandas lxml
# Opcionális, Windows EXE készítéséhez:
python -m pip install pyinstaller
```

A generátorok az alábbi fájlneveket ismerik:

| Excel-sablon | Változat |
| --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Cpk, angol, fix 6σ |
| `base_Cpk_configurable_target_EN.xlsx` | Cpk, angol, beállítható cél |
| `base_Cpk_configurable_target_HU.xlsx` | Cpk, magyar, beállítható cél |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | R&R, angol, fix 6σ |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | R&R, magyar, fix 6σ |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | R&R, angol, beállítható cél |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | R&R, magyar, beállítható cél |

Alapértelmezett hálózati sablonmappa:

```text
\\nas1\minbizt4\!Felhasználók\Fazekas\cpk&randr\to_be_used\current___dynamic
```

A keresés a közös sablonmappában kezdődik, majd a script/EXE mappájában és annak `templates/` almappájában folytatódik. A `--template PATH` közvetlen fájlválasztásra, a `--template-dir PATH` másik sablonmappa megadására szolgál. A `--root` mindig a mérési adatok helye. Ha nincs közvetlenül megadott sablon, válassz a számozott menüből; `Q` = kilépés. Kicsomagolt `.xlsx` fájlok szükségesek, a generátor nem olvas közvetlenül ZIP-ből.

### 2.1. Feltételes formázás: kizárólag Excel

Az új generátorokat és a hozzájuk tartozó hét frissített sablont együtt kell telepíteni.

| Feladat | Felelős |
| --- | --- |
| DCL beolvasása, adatok és tűrések ellenőrzése | Python |
| Riportelrendezés, képlethivatkozások, grafikonválasztó | Python |
| Feltételes formázási szabályok, alkalmazási tartományok, színek, prioritások | Excel-sablon |
| Riportképletek újraszámítása és megjelenítés | Excel |
| Statisztikai audit, eltérések és intézkedési javaslatok | Python |

A `cpkmain.py`, `rrmain.py` és `rr_layout.py` nem hoz létre, nem töröl, nem módosít és nem méretez át feltételes formázást. A normál cellastílusok és a képletek elrendezésének kezelése továbbra is lehetséges. Az audit numerikus értékek alapján dolgozik, nem a cellák színeiből.

- **Cpk:** legfeljebb 1000 jellemző és 200 minta mappánként. Az Excel-szabályok a `B5:B1004`, `C5:E1004` és `Q5:HH1004` tartományokra is kiterjednek. A fix sablon 1,67-es célértéket használ; a két konfigurálható sablon képességértékelése a `Characteristic chart!B8` cellában beállított célhoz igazodik.
- **R&R:** a Rev. 4.1 eredeti 50 jellemzős elrendezését a generátor dinamikusan bővíti. Az új sablonokban a korábban rövidebb feltételes formázási tartományokat 1000 jellemzőig terjesztettük ki. Ez nem új számítási felső korlát: 1000 felett a sablon formázási lefedettségét külön ellenőrizni és szükség szerint Excelben bővíteni kell.
- Az R&R vezérlőkártya módszerválasztója (`FICHIER DE MESU!D281`) az `A2/D3/D4` és a `3 sigma` lehetőséget kínálja. A megnevezés egységesítése nem módosítja a statisztikai együtthatókat.

A formázás módosítását az Excel Feltételes formázás → Szabályok kezelése menüjében végezd, a megfelelő alapsablonban. A régi, rövidebb tartományú sablonokat ne használd az új generátorokkal ellenőrzés nélkül.

## 3. Programok

| Fájl | Feladat |
| --- | --- |
| [dcl_from_traceymain.py](dcl_from_traceymain.py) | Függőleges Tracey export konvertálása. |
| [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) | Wide/HVCH export konvertálása, abszolút MIN/MAX határok. |
| [batch_mod_dcls.py](batch_mod_dcls.py) | Engedélyezett DCL kísérőadatok karbantartása. |
| [dcl_checker_chromamain.py](dcl_checker_chromamain.py) | Optikai koordináták és hiányjelzők kezelése. |
| [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) | R&R mérési körök kialakítása. |
| [cpkmain.py](cpkmain.py) | Cpk riportgenerátor. |
| [rrmain.py](rrmain.py) | R&R riportgenerátor és bemeneti ellenőrzés. |
| [rr_layout.py](rr_layout.py) | R&R elrendezési segédmodul, nem önálló belépési pont. |
| [tolerance_policy.py](tolerance_policy.py), [tolerance_config.json](tolerance_config.json) | Közös tűrésértelmezés és konfiguráció. |
| [cpk_measurement_audit.py](cpk_measurement_audit.py) | Cpk audit és elkülönített szintetikus szoftverteszt. |
| [rr_measurement_audit.py](rr_measurement_audit.py) | R&R mutatónkénti audit és interaktív intézkedési terv (CSV), eredeti adatok módosítása nélkül. |

A [mailmain.py](mailmain.py) önálló Office-automatizálási eszköz. Az [apply_mismatch_review.py](apply_mismatch_review.py) korábbi forráskód-frissítő segédprogram; a már frissített generátorok normál futtatásához nem szükséges.

## 4. Adatok előkészítése

DCL bemenet esetén a konverzió kihagyható. Tracey exportnál az `--input` kapcsolóval választható ki a forrás; enélkül a konverter `src` jelölésű fájlt keres. Wide exportnál (`név_MIN`, `név`, `név_MAX`) a `SOURCE_EXCEL` és `OUTPUT_DIR` változókat kell beállítani. A B oszlop a sorozatszámot, az E a mérési időpontot tartalmazza. A wide script neve zárójeleket tartalmaz, ezért a parancssorban idézőjelezd.

A R&R rendező időpont szerinti rendezést is támogat (4. menüpont). Az `extra/<darabhely>/` a vizsgálatból kizárt többletfájlokat jelöli; ez nem azonos a 10. mérési körrel. A sorszámozott `01.dcl`–`10.dcl` fájlok darabhelyét a generátor megtartja. Hiányos körnél `--allow-incomplete` szükséges; a régi, nem sorszámozott fájlnevekhez teljes mérési kör kell.

Javasolt elkülönítés:

```text
ezmiez/
  cpkmain.py
  rrmain.py
  rr_layout.py
  tolerance_policy.py
  tolerance_config.json
  cpk_measurement_audit.py
  rr_measurement_audit.py
  templates/
C:/Measurements/
  CPK/
  RR/raw/
  RR/rr_rounds/
```

## 5. Gyors indítás

A repository mappájából, PowerShellben:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
```

A `--check` R&R mód csak bemeneti ellenőrzést és auditfájlokat készít; nincs Excel-riport vagy sablonválasztás.

### 5.1. DCL eltérések és tűrések

Az eltérő névleges értékek és nyers tűréshatárok, valamint a hibás tűrésszámítás külön felülvizsgálatot igényelnek. Jellemzőazonosításnál a darabszám, sorrend, név és mértékegység egyezése továbbra is fontos.

| Válasz | Eredmény |
| --- | --- |
| `Y` / `I` | Nyers adat megőrzése; az érintett jellemző statisztikai elemzése kimarad. |
| `S` / Enter | Jellemző kihagyása, eltolás nélkül. |
| `N` | Megszakítás, az adott vizsgálat korábbi riportja nem íródik felül. |

A `--characteristic-mismatch ask` az alapértelmezés; az `include` és `skip` előre meghatározza a döntést. A `--ignore-gravir-identifier` az azonosítóként felismert GRAVIR adatokat külön kezeli. Ellenőrizd a `cpk_mismatch_audit.csv`, `rr_mismatch_audit.csv` és a limit-audit fájlokat.

A nulla szélességű tűrés (USL = LSL) alapértelmezésben megmarad, de nem használható érvényes tűrésarány számítására. A tűréstől független R&R mutatók ettől még értékelhetők lehetnek. Egyoldali tűrésnél az adott határ külön ellenőrizhető. A `--strict-limits` szigorúbb ellenőrzést kér, a korábbi `--accept-inferred` kapcsoló kompatibilitási célból megmaradt; együtt nem használhatók. A legacy eredmények védelme megmarad a hiányos, konstans és érvénytelen adatoknál.

## 6. Riportaudit

### 6.1. R&R – valós mérési adatok, mutatónkénti ellenőrzés

Az új `rr_measurement_audit.py` mind a négy R&R sablonváltozatot kezeli. Újraszámolja a mérési adatokból a mutatókat, és ahol rendelkezésre áll, összehasonlítja azokat az Excel mentett numerikus eredményeivel. A megjelenítési szabályok nem befolyásolják a numerikus ellenőrzést.

```powershell
# Interaktív intézkedési terv
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx"
# Teljes mappa, kérdések nélkül
python .\rr_measurement_audit.py "C:\Measurements\RR" --non-interactive
# Csak a megtalált riportok listája
python .\rr_measurement_audit.py "C:\Measurements\RR" --list-only
# Egyedi auditküszöbök és kimeneti hely
python .\rr_measurement_audit.py "C:\Measurements\RR\RR_123.xlsx" --max-rr 10 --min-ndc 5 --output-dir "C:\Measurements\Audit"
```

Argumentum nélkül az aktuális munkamappában keres. Mappás futtatáskor az R&R jelölésű eredeti XLSX riportokat keresi rekurzívan. Az `--output-dir` opcionális; nélküle az eredeti riport mellé kerülnek a CSV fájlok.

A vizsgálat kiterjed többek között az EV, AV, GRR, NDC, MSA4, legacy QS9000, vezérlőkártyák, EMP, specifikáción kívüli adatok, adathiány és a konfigurálható célérték mutatóira. Az alap auditküszöb szigorúan 10% alatti R&R és legalább 5-ös NDC. A sablon saját 10%/30%-os minősítése ettől külön jelenik meg. A DR és SICC opcionális felülvizsgálati küszöbei a `--min-dr` és `--min-sicc` kapcsolókkal adhatók meg. Önálló kritérium nélküli mutatók tájékoztató jellegűek.

| Kimenet | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Összes kiértékelt mutató, cellahivatkozás, érték, kritérium, státusz és cache-ellenőrzés. |
| `<riport>_FLAGS.csv` | `FLAG`, `REVIEW` és `UNDEFINED` jelzések. |
| `<riport>_ACTION_PLAN.csv` | Interaktív futtatás során rögzített döntések és intézkedések. |

Interaktív módban jellemzőnként `a` = minden javaslat elfogadása, `s` = halasztás, Enter = egyedi áttekintés, `q` = az adott riport kérdéseinek lezárása. Egyedi döntéskor Enter = javasolt intézkedés, `s` = halasztás, `c` = saját intézkedés, `q` = befejezés. A teljes audit és a jelzéslista már a kérdések előtt elkészül. A nem interaktív mód nem készít intézkedési tervet.

A jelzés kivizsgálást igényel, nem bizonyítja önmagában a mérés hibáját. A javaslatok a mérőrendszer, mérési eljárás, minta, tűrésadatok és adatforrás ellenőrzésére vonatkoznak. A program nem írja át az eredeti méréseket, képleteket, határértékeket vagy az eredeti munkafüzetet. Nem generál szintetikus R&R adatokat. Hiányzó mentett Excel-eredmények esetén az újraszámítás után ellenőrizd ismét a riportot.

### 6.2. Cpk – elkülönített szintetikus szoftverteszt

A `cpk_measurement_audit.py` meglévő tesztelési munkamenete különálló az R&R intézkedési audittól.

```powershell
python .\cpk_measurement_audit.py "C:\Measurements\CPK" --list-only
python .\cpk_measurement_audit.py "C:\Measurements\CPK"
```

A `_SYNTHETIC_TEST_ONLY.xlsx` másolatban a `SYNTHETIC TEST AUDIT` munkalap tartalmazza az ellenőrzést és a szimulált értékeket. Az eredeti mérési lapok változatlanok. A tesztadatok nem használhatók termékfelszabadításra, mérési bizonyítékként vagy éles importhoz. Az R&R CSV audit nem hoz létre ilyen munkafüzetet.

## 7. Frissítés és éles használat előtti ellenőrzés

1. Frissítsd együtt a három generátor/elrendezési fájlt, az R&R auditot és mind a hét `.xlsx` sablont az eredeti fájlnevek megtartásával. A hálózati sablonmappában is az új változat legyen; a helyi `templates/` mappa önmagában nem írja felül a hálózati prioritást.
2. Tartsd meg a közös tűrésmodult és a jóváhagyott konfigurációt. A meglévő EXE-ket újra kell építeni.
3. Nyisd meg az elkészült riportot asztali Excelben, számítsd újra, ellenőrizd a határértékeket, a képleteket, a diagramokat, a nyomtatási képet és a feltételes formázást az első és utolsó jellemzőnél is. A konfigurálható sablonoknál próbálj ki eltérő célértéket.
4. Tekintsd át a bemeneti és statisztikai audit CSV-ket. A feltételes formázás és a numerikus audit külön ellenőrzés; egyik sem helyettesíti a másikat.

A `sample dcl.dcl` formátumpélda, nem teljes statisztikai minta. A frissítéshez tartozó dokumentáció az új fájlváltozatokra vonatkozik; régebbi források és sablonok vegyes használatakor eltérő működés lehetséges.

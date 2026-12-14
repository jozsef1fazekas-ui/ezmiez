# Gage R&R – 101

[Főoldal](README.md) · [Sablonok](README_TEMPLATES.md) · [Rövidítések](ABBREVIATIONS.md) · [Cpk](README_CPK.md)

## 1. Cél és mérési terv

A Gage Repeatability & Reproducibility (R&R) a mérőrendszer variációját vizsgálja. Az ismételhetőség ugyanazon darab és azonos mérési feltételek mellett fellépő eltérés; a reprodukálhatóság az operátorok közötti eltérés becslése. A darabok közötti variációt külön értékeljük. A vizsgálat nem önmagában bizonyítja a mérőrendszer pontosságát (bias) vagy kalibráltságát.

A gyártási Cpk-vizsgálatnak külön, reprezentatív termelési mintákból kell készülnie. Az ismételt R&R-méréseket ne használd fel önálló gyártási képesség igazolására. Az eljárás nem tiltja ezt programból; a bemenet elkülönítése a felhasználó feladata.

A mérési terv **fix: 10 fizikai darab × 3 operátor × 3 ismétlés = 90 mérés**, plusz 10 kiegészítő hely. A Rev. 4 csak a jellemzők számát teszi dinamikussá. A 10. kör adatai nem tartoznak a hagyományos MSA4 R&R számításhoz; megjelenhetnek a nyers grafikonon és a 100 helyet használó leíró/cél-Cpk számításokban.

| Mappa | Operátor és kör | Excel sor |
| ---: | --- | --- |
| 1 | A1 | 5–14 |
| 2 | A2 | 15–24 |
| 3 | A3 | 25–34 |
| 4 | B1 | 35–44 |
| 5 | B2 | 45–54 |
| 6 | B3 | 55–64 |
| 7 | C1 | 65–74 |
| 8 | C2 | 75–84 |
| 9 | C3 | 85–94 |
| 10 | EXTRA | 95–104 |

Minden mappában ugyanaz a tíz fizikai darab szerepeljen, azonos fájlnév szerinti sorrendben. Például az 1., 2. és 3. mappában az első fájl az A operátor ugyanazon darabjáról készült három mérése. Ne másolj vagy generálj fiktív fájlt hiányzó mérés pótlására.

## 2. DCL előkészítés és rendezés

A [Cpk előkészítési fejezete](README_CPK.md#3-dcl-ek-előkészítése) írja le a Tracey és [wide/HVCH exportot](README_WIDE_EXPORT.md), engedélyezett metaadat-javítást és optikai X/Y bontást. Ezek az R&R bemeneten is alkalmazhatók, a megfelelő fizikai mérési sorozaton.

```powershell
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --check --no-pause
python .\dcl_checker_chromamain.py --root "C:\Measurements\RR\raw" --apply --backup --no-pause
```

A repository-minta 67 rekordot tartalmaz; hét ismert optikai pár szétválasztása után 74 lesz. Ez kizárólag szerkezeti példa, nem 90 méréses tanulmány. A hiányzó optikai specifikáció nem található ki a mérési adatokból. X/Y bontás után ellenőrizd a sorszámfüggő tűrésfelülírásokat.

### Mérési körök kialakítása

Használd a [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) aktuális, `extra` archívumot támogató verzióját. A wide konverter kimeneti mappájában (alapból `hvch_dcl`) futtasd a rendezést.

```powershell
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename --check --resolve
python .\dcl_groupper_for_randr.py --root .\hvch_dcl --time-source filename
```

A cél alapból `hvch_dcl/rr_rounds`, amely még nem létezhet. Normál módban a másoláshoz megerősítés kell. Paraméter nélküli időforrás-választásnál a 4. menüpont (fájlnévidő) az ajánlott a teljes időbélyeget hordozó exportokhoz. A fejléc másodperc pontosságú; a létrehozási és módosítási idő az exportálás vagy másolás ideje is lehet.

| Kapcsoló | Hatás |
| --- | --- |
| `--root PATH` | Közvetlenül itt lévő DCL-ek |
| `--output PATH` | Új célmappa; alapból a gyökér `rr_rounds` almappája |
| `--rr-layout` | Körönkénti mód (alapértelmezett) |
| `--time-source auto` | Fájlnévidő vagy minden fájlhoz érvényes fejlécidő |
| `--time-source filename` | Teljes időbélyeg a fájlnévben |
| `--time-source header` | DCL fejléc dátum és idő (6–7. mező) |
| `--time-source mtime` / `creation` | Fájlrendszer módosítási / létrehozási ideje |
| `--check` | Előnézet másolás nélkül |
| `--resolve` | Darabszámeltérés interaktív feloldása előnézetben is |
| `--no-pause` | Kilépési várakozás nélkül; a normál interaktív feloldáshoz hagyd el, vagy add meg a `--resolve` kapcsolót |

A rendező tíz fizikai darabot választ ki. Ha több azonosító van, a felhasználó jelöli ki a kizártakat. Ha egy darabnak tíznél több mérése van, meg kell jelölni a többletet. Ha kevesebb, a hiányzó kör számát kell megadni. Tíznél kevesebb azonosítható darab esetén a program megáll.

```text
rr_rounds/
  1/ ... 10/               # körmappák; 01.dcl ... 10.dcl a fix darabhelyek
  extra/
    1/                     # 1. kiválasztott darab többletmérései, eredeti névvel
    11/                    # első kizárt darab összes mérése
    12/                    # következő kizárt darab, ha van
  rr_grouping_manifest.csv
  rr_exclusions.csv
```

Az összes forrásfájl megmarad. A `rr_grouping_manifest.csv` a 100 helyet és a hiányokat, a `rr_exclusions.csv` a kizárt méréseket és az extra útvonalat rögzíti. A 10. kör a kiegészítő mérési helyeket jelenti, nem a `extra/` archívumot; az utóbbit az R&R builder nem importálja.

> [!IMPORTANT]
> A darabszám és az időrend önmagában nem igazolja az operátort vagy a körazonosságot. A jelenlegi rendező pontosan tíz fájl esetén nem kínál külön többlet/hiány választást: egy korai idegen mérés és egy későbbi hiány elfedheti egymást. A forráskronológiát és a valódi mérési tervet ellenőrizd a másolás előtt; téves körbe ne rendelj mérést, a forrásokat ne töröld vagy duplikáld.

A `--legacy-product-layout` külön, régi Windows mód: termékenként rendez és fájlokat mozgat, kimenete nem a builder körmappás bemenete.

## 3. Riport generálása

```text
rr_rounds/
  1/01.dcl ... 10.dcl
  2/01.dcl ... 10.dcl
  ...
  10/01.dcl ... 10.dcl
  extra/
  rr_grouping_manifest.csv
  rr_exclusions.csv
```

A builder közvetlenül az 1–10 (vagy 01–10) nevű almappákat olvassa; nem rekurzív. Egy adott körhöz ne legyen két, eltérően nullázott könyvtár. A `--root` alapértéke a program/EXE mappája. Bontsd ki a `templates.zip`-et a [sablonútmutató](README_TEMPLATES.md) szerint.

```powershell
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

A `--check` adat- és tűrésellenőrzést végez, CSV auditokat ír, de nem tölt be Excel-sablont és nem hoz létre Excel-riportot. Normál módban terméknevet, termékazonosítót, mérőeszköznevet kér. Ezek a `RECAPITULAT!K1:K3` cellákba kerülnek, K4 a futtatás napja. A Rev. 4 kimenete `RR_<termék>.xlsx` a vizsgálat gyökerében. Az azonos nevű meglévő riportot sikeres mentéskor lecseréli; más nevű, régi 50-es riportokat nem töröl automatikusan.

| Kapcsoló | Funkció |
| --- | --- |
| `--root PATH` | Számozott körök szülőmappája |
| `--template PATH` | Kibontott BASE XLSX |
| `--tolerance-config PATH` | Explicit közös JSON |
| `--check` | CSV audit, riportgenerálás nélkül |
| `--allow-incomplete` | Hiányos import kizárólag előnézetre |
| `--accept-inferred` | Felülvizsgált nulla szélességű specifikáció megtartása |
| `--quiet` | Debug üzenetek nélkül |
| `--no-pause`, `--help` | Kilépési várakozás nélkül / súgó |

Alapesetben minden mappához tíz fájl kötelező. Tíznél több fájl egy körben nem megengedett. Az R&R alapból blokkolja a felülvizsgálandó specifikációkat, külön `--strict-limits` nélkül.

> [!WARNING]
> A GitHubon ellenőrzött Rev. 4 `discover()` még a kör végére fűzi az üres helyeket. Ha például `10/04.dcl` hiányzik, az `05.dcl` a 4. helyre kerül. A `--allow-incomplete` önmagában ezt nem javítja. Közbenső hiány esetén a pozíciót megőrző buildert kell telepíteni, vagy csak olyan importot szabad értékelni, amelynek minden felhasznált helye igazolt. A 90 alapmérés teljes lehet akkor is, ha a 10. kör hiányos; ettől a 100 helyes nyers elemzés még hiányos, és a builder előnézetként kezeli.

A `--accept-inferred` csak az auditban ellenőrzött, szándékosan egyenlő határok megtartására szolgál. Az USL = LSL feltételnél a toleranciaalapú GRR nem értelmezhető; a kapcsoló nem módosítja a határokat, nem minősíti a mérőrendszert, és nem pótol adatot.

### PyCharm és Windows parancsikon

PyCharm: Run → Edit Configurations → Parameters. Példa felülvizsgált hiányos importhoz:

```text
--root "C:\Measurements\RR\rr_rounds" --allow-incomplete --template "C:\Templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx"
```

A Windows EXE-hez hozz létre parancsikont, majd a Parancsikon fül Cél mezőjében az EXE idézőjeles útvonala után add meg a kapcsolókat. Az EXE saját Tulajdonságok ablakában ez nem állítható be. Példa, ha a limitek felülvizsgálata is megtörtént:

```text
"C:\Ezmiez\randr.exe" --root "C:\Measurements\RR\rr_rounds" --allow-incomplete --accept-inferred --template "C:\Templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx"
```

Ez nem változtatja meg az EXE alapértelmezését és nem helyettesíti a fenti pozícióellenőrzést.

### Windows EXE

```powershell
python -m pip install openpyxl pyinstaller
python -m PyInstaller --clean --onefile --console --name randr_builder rrmain.py
Copy-Item .\tolerance_config.json .\dist\tolerance_config.json
.\dist\randr_builder.exe --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

A `rr_layout.py` és a `tolerance_policy.py` legyen a forrás mellett fordításkor. Az explicit import alapján a PyInstaller be tudja csomagolni őket; külön `rr_layout.exe` nem szükséges. A JSON és a kibontott XLSX külső fájl marad. Az EXE csomagolását helyben teszteld. Kilépési kód: 0 siker, 1 feldolgozási hiba, 2 hibás argumentum.

## 4. Dinamikus R&R – hogyan használja a builder az rr_layout.py-t?

A Rev. 4-hez a [rr_layout.py](rr_layout.py) kötelező függőség, nem manuálisan indítandó eszköz. A modul a következő lépésekben kap szerepet:

```text
DCL beolvasás és szerkezetellenőrzés
  → tűrésszámítás és audit
  → jellemzők számának ellenőrzése (check_count)
  → BASE Excel betöltése és ellenőrzése
  → resize_workbook(wb, jellemzőszám)
  → régi adatok törlése, valódi mérések beírása
  → fejléc, jellemzőválasztó, nyomtatás, újraszámolás kérése
  → egy RR_<termék>.xlsx mentése
```

A modul a sablon betöltése után, a mérések beírása előtt fut. `--check` esetén importálódik és a darabszám ellenőrzése megtörténik, de munkafüzet-méretezés nem. Az Excelben megnyitott kész riport önállóan működik, nem igényli a Python modult.

| Függvény | Feladat |
| --- | --- |
| `check_count()` | 1–16 379 jellemző engedélyezése az Excel oszlopkorlátja alapján |
| `resize_workbook()` | Az összes érintett lap méretének összehangolása |
| `legacy_resize()` / `shifted_formula()` | Legacy blokkok és eltérő irányú munkalap-hivatkozások kezelése |
| `recap_resize()` | Összesítő sorok, formázás és aláírási blokk elhelyezése |
| `configure_selector()` | Legördülő lista és grafikonsegédek kiterjesztése |

A `SEED_CHARACTERISTICS = 50` az eredeti BASE mintakiosztását jelzi. Az 50 nem a Rev. 4 jelentéskapacitása. A megengedett elméleti felső határ az F oszloptól számított 16 379 jellemző; ez nem memória-, futásidő- vagy Excel-teljesítménygarancia. A korábbi átadott csomag legnagyobb tesztje 200 jellemző volt, az új GitHub ZIP-et újra kell validálni.

| N | `FICHIER DE MESU` oszlopok | `RECAPITULAT` sorok | Riportok |
| ---: | --- | --- | ---: |
| 1 | F | 8 | 1 |
| 50 | F:BC | 8–57 | 1 |
| 51 | F:BD | 8–58 | 1 |
| 74 | F:CA | 8–81 | 1 |
| 105 | F:DF | 8–112 | 1 |
| 450 | F:QM | 8–457 | 1 |

A legacy VALEO jellemzőnként 40, a QS9000 20 soros blokkal bővül. A grafikonok száma nem nő jellemzőnként: a közös B3 kiválasztó a teljes indexet használja, ezért a 100 feletti és az azonos nevű jellemzők is elkülöníthetők. A BASE fájl közvetlen Excel-szerkesztése nem kapcsolja be a dinamikus méretezést. Ne cseréld a BASE-t egy generált, már átméretezett fájlra.

### Excel-adatelhelyezés

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU`, F-től, 1–4. sor | Név, LSL, USL, mértékegység |
| Ugyanott, 5–94. sor | 90 R&R mérés |
| Ugyanott, 95–104. sor | 10 kiegészítő hely |
| Ugyanott, 110. sortól | Modern számítási és EMP terület |
| `RECAPITULAT`, M8-tól | Jellemző globális sorszáma |
| `GRAPHIQUES MSA!B3` | Jellemzőválasztás |
| `GRAPHIQUES MSA!B2` | Konfigurálható cél-Cpk |

A DCL-eknek minden rekordpozícióban egyezniük kell név, nominal és nyers specifikáció szerint. Eltérés, hibás rekord vagy egységkonfliktus esetén a teljes vizsgálat leáll; nincs Cpk-szerű mintakizárás. A felismert numerikus egység kerül a riportba, nincs automatikus átváltás. A felismert folyamatlépések és speciális kategorikus rekordok nyers adatai a `RR NONMEASUREMENT` lapra kerülnek a számítási cellák üresen hagyásával. A bontott, határ nélküli koordináták numerikusan importálhatók, de tűrésalapú mutatóhoz nincs megadott specifikáció. Szöveg nem válik nullává. Az új riport a korábbi EMP bemeneteket (288, 320, 324. sor) is törli.

## 5. Statisztikai módszerek – legacy és MSA4 együtt

A legacy `CAPA VALEO`, `CAPA QS9000` és `RECAPITULAT` számítások szándékosan megmaradnak. A hozzáadott modern blokk az MSA 4. kiadás Average & Range módszerének 10 × 3 × 3 kiosztását követi; nem ANOVA, az operátor–darab interakciót nem becsüli külön. A két módszerhez eltérő spread-konvenció tartozik, ezért a toleranciaszázalék nem feltétlenül azonos. Nem szabad az egyiket észrevétlenül a másikkal helyettesíteni.

Jelölés: R̄ a 30 darab–operátor alcsoport három ismétléséből képzett terjedelmek átlaga; Xdiff a három operátor teljes átlagának terjedelme; Rp a tíz darabátlag terjedelme. Az alábbi legacy EV, AV, PV szélességjellegű összetevő, az MSA4 megfelelője 1σ szórásbecslés.

| Mutató | Legacy 5,15σ | Modern 6σ (MSA4) |
| --- | --- | --- |
| EV | 3,05 × R̄ | 0,5908 × R̄ |
| AV | √max(0,(2,70 × Xdiff)² − EV²/30) | √max(0,(0,5231 × Xdiff)² − EV²/30) |
| PV | 1,62 × Rp | 0,3146 × Rp |
| GRR | √(EV² + AV²) | √(EV² + AV²) |
| TV | √(GRR² + PV²) | √(GRR² + PV²) |
| %GRR / tűrés | 100 × GRR/TW | 100 × 6 × GRR/TW |
| %GRR / study | Külön származtatható | 100 × GRR/TV |
| % variancia-hozzájárulás | Külön értelmezés | 100 × GRR²/TV² |
| ndc | — | max(1, floor(1,41 × PV/GRR)), ha GRR > 0 |

A 6/5,15 arány kb. 1,165; azonos szórásból ez 16,5%-kal nagyobb toleranciaszázalékot eredményezhet, a kerekített konstansok kis eltérése mellett. A reprodukálhatóság variancia-becslésének nullánál történő korlátozása helyes fizikai védelem (szemben a Cpk előjelének elvesztésével).

Az MSA4 toleranciaszázalékhoz két érvényes határ vagy jóváhagyott pozitív TW felülírás kell. A régi képletek az üres határt nullának kezelhetik; ez a legacy megőrzött sajátossága, nem jóváhagyott feltételezett tűrés. Ilyenkor a legacy eredményt ne használd automatikus elfogadáshoz.

Általános értékelési támpont: <10% kedvező; 10–30% között felülvizsgálat szükséges; ≥30% kedvezőtlen (a határérték pontos kezelésében a jóváhagyott követelmény irányadó). Az ndc legalább 5 általános cél. A tolerancia- és study-arányt, a darabok megkülönböztethetőségét, a stabilitási jelzéseket együtt kell értékelni. Ha minden mérés állandó, a 0% GRR/tűrés önmagában nem igazolja az alkalmasságot; TV=0 esetén a study-arány, GRR=0 esetén a véges ndc nem értelmezhető. A korábban standardizált sablonokban külön nulla-variáció figyelmeztetés készült; a GitHub ZIP-ben ezt ellenőrizni kell.

## 6. EMP és konfigurálható célsáv

A FICHIER DE MESU sárga beállítási celláit csak ismert, jóváhagyott értékre állítsd.

| Cella/sor | Funkció |
| --- | --- |
| D281 | ABERLINK vagy 3 sigma módszer |
| D282 | H tényező (alap 2,38) |
| D283 | A2 (alap 1,02) |
| D284 | D4 (alap 2,57) |
| D285 | Határon kívüli alcsoportátlagok minimális hányada (alap 50%) |
| D286 | ndc szorzó (1,41) |
| 288, F-től | Pozitív tűrésmező-szélesség felülírása |
| 320, F-től | Műszerfelbontás |
| 324, F-től | Független termékminta szórása |
| `GRAPHIQUES MSA!B2` | Cél-Cpk (alap 1,67, konfigurálható mód) |

ABERLINK módban az X̄ kártya határa az összátlag ± A2 × R̄; R kártyán UCL=D4 × R̄, LCL=0. A 3σ mód az ismételhetőségi szórásból képez határokat. Az EMP külön becslései (a sablon dokumentált konstansaival):

$$\sigma_e=\bar R/d_2,\quad V_e=\sigma_e^2,\quad d_2=1.693,\quad d_3=0.8884.$$

$$L_{\bar X_{op}},U_{\bar X_{op}}=\bar{\bar X}\mp H\sigma_e/\sqrt{30}.$$

$$L_{\bar R_{op}},U_{\bar R_{op}}=\bar R\mp H d_3\sigma_e/\sqrt{10}.$$

A terjedelem alsó határa nem lehet negatív. Független termékszórás hiányában, ahol S_m a tíz darabátlag mintaszórása és P=9:

$$V_{obs}=S_m^2+\frac{P-1}{P}V_e,\qquad V_{true}=\max(0,V_{obs}-V_e).$$

Pozitív, érvényes független SD megadásakor a négyzete V_obs. A DR és SICC mutatók:

$$DR=\sqrt{\max(0,2V_{obs}/V_e-1)},\qquad SICC=1-V_e/V_{obs}.$$

A nevezőknek pozitívnak kell lenniük. A SICC becslés negatív is lehet; diagnosztikai értékét meg kell őrizni. A műszer felbontásával, q-val összevetett döntési lépésköz `max(q, 1,34 × σ_e)`. Az operátorok közötti átlagkülönbség nem etalonhoz mért bias.

A cél-Cpk mód az átlaghoz legközelebbi specifikációs távolság (d) alapján `σ_allowed = d/(3T)` megengedett szórást, `x̄ ± d/T` célsávot ad, ha a cél és a távolság pozitív. Ez nem SPC határ és nem termelési Cpk-vizsgálat. A statisztikai alcsoport- és terjedelemgrafikonokat külön értékeld.

## 7. Tűrések, auditok, nyomtatás

A közös tűréspolitika részletei a [Cpk dokumentumban](README_CPK.md#6-közös-tűréspolitika) találhatók. R&R keresési sorrend: explicit JSON → vizsgálat gyökere → program/EXE mappája → beépített konfiguráció. A számozott körmappák saját konfigurációit nem egyesíti. A mintában található optikai abszolút határok és HAMEG lépések besorolását a tester dokumentációja alapján tisztázd.

| Kimenet | Mit ellenőrizünk? |
| --- | --- |
| `RR_<termék>.xlsx` | Egy teljes Rev. 4 riport |
| `rr_sources.csv` | Mind a 100 hely, Excel sor és fájlnév |
| `rr_limit_audit.csv` | Nyers/számolt határok, felülvizsgálati jelzés |
| `rr_characteristic_audit.csv` | Jellemzőpozíció, besorolás, adatdarabszám, egy közös munkafüzet neve és Excel oszlopszám |
| `merged.txt` | Nyers 100 helyes mátrix |
| `limits.txt` | Transzponált határadatok |
| `output_multi_col.txt` | Körmappánként tíz hely |

Az importstátuszok: `EXCLUDED_NONMEASUREMENT`, `INCOMPLETE_OR_NONNUMERIC`, `REVIEW_LIMITS`, `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE`, `NUMERIC_CANDIDATE`. A teljességi audit 100 helyre vonatkozik; a hagyományos R&R 90 mérést használ. A numerikus jelölt nem jelent megfelelést. A `--check` módban a tervezett kimenet mintaneve `RR_<product>.xlsx`.

Sikertelen futásnál megmaradhat egy régebbi Excel, miközben az auditok frissebbek. Ellenőrizd a futtatási időt, a kilépési kódot és a fájllistát. A Python nem számolja ki az Excel képleteit; a megnyitáskor kért újraszámolás után ellenőrizd a B3 kiválasztót, különösen az 50. és 100. jellemző felett. Az EMP grafikonlap A4 álló, 85%-os méretezéssel és 8, konfigurálható esetben 9 tervezett oldallal készül; a tényleges tördelést nyomtatási képben ellenőrizd.

## 8. R&R audit és szintetikus tesztmásolat

A [rr_measurement_audit.py](rr_measurement_audit.py) a kész Excel riportot olvassa. A dinamikus verzió a mérési lap első sorának F-től induló nem üres jellemzőoszlopait keresi, nem áll meg BC-nél. A 10 × 3 × 3 tervet és konstansokat ellenőrzi. Az eredeti fájlt nem módosítja.

```powershell
python .\rr_measurement_audit.py "C:\Measurements\RR\rr_rounds" --list-only
python .\rr_measurement_audit.py "C:\Measurements\RR\rr_rounds\RR_FCT_A.xlsx" --output-dir "C:\Tests\Synthetic"
```

| Kapcsoló | Funkció |
| --- | --- |
| `input` | XLSX vagy gyökér, alapból aktuális munkakönyvtár |
| `--list-only` | Fájlnév szerinti lista |
| `--output-dir PATH` | Elkülönített célkönyvtár |
| `--seed N` | Reprodukálható teszt |
| `--max-rr N` | Auditküszöb százalékban (alap 10, szigorúan kisebb) |
| `--min-ndc N` | Audit minimális ndc (alap 5) |
| `--default-target N` | Interaktív teszt célértéke |

Az audit a 90 értékből számolt modern study- és toleranciaarányt, a legacy QS9000 toleranciaarányt, ndc-t és a mérési eltéréseket vizsgálja. Az EMP és a cél-Cpk diagnosztikai jelzések külön információk. A 95–104. sor nem változik a tesztmásolatban. Hiányos vagy képletes mérési cellákat nem tekint teljes numerikus bemenetnek. A tesztmásolat külön `_SYNTHETIC_TEST_ONLY.xlsx` és `SYNTHETIC TEST AUDIT` lap jelöléssel, forrás SHA-256 lenyomattal készülhet. Kizárólag szoftver- és riportteszthez használható, nem valódi mérőrendszer-elfogadáshoz vagy termékfelszabadításhoz.

## 9. Verzió és ellenőrzési korlátok

A 2026-12-14-én megtekintett GitHub `rrmain.py` Rev. 4, importálja a `rr_layout` modult, és egyszer méretezi a teljes munkafüzetet. A régi `rrmain_rev2_saving.py` Rev. 3, 50-es csoportokra bont; ne ebből fordítsd a `randr.exe`-t. Az új grouper jelen van, de a jelenlegi builder nem kezeli a közbenső hiányokat fix pozícióként. A távoli `templates.zip` tartalma és a pontos HEAD commit nem volt ellenőrizhető; új Excel-számítás és Windows EXE-futtatás nem történt ebben a dokumentációs ellenőrzésben.

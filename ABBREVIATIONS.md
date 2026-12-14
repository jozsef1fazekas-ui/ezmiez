# Rövidítések és jelölések – EN / HU

[Főoldal](README.md) · [Cpk](README_CPK.md) · [R&R](README_RANDR.md) · [Sablonok](README_TEMPLATES.md)

## 1. Folyamatképesség és határok

| Jel | English | Magyar / értelmezés |
| --- | --- | --- |
| LSL / ATH | Lower Specification Limit | Alsó tűréshatár |
| USL / FTH | Upper Specification Limit | Felső tűréshatár |
| TW | Tolerance Width | Tűrésmező szélessége, USL − LSL |
| LCL | Lower Control Limit | Alsó statisztikai szabályozási határ; a DCL-ben nyers tűrésmező neve is lehet |
| UCL | Upper Control Limit | Felső statisztikai szabályozási határ; a DCL-ben nyers tűrésmező neve is lehet |
| Cp | Process Capability Index | Folyamatképesség, tűrésmező/szórásszélesség |
| Cpl | Lower Process Capability Index | Alsó oldali képesség |
| Cpu | Upper Process Capability Index | Felső oldali képesség |
| Cpk | Process Capability Index, accounting for centering | Korrigált képesség, a két értelmezhető egyoldali index minimuma |
| Pp | Process Performance Index | Folyamatteljesítmény teljes szórással |
| Ppk | Process Performance Index, accounting for centering | Korrigált folyamatteljesítmény teljes szórással |
| CQ / CQU / CQL | Quality Capacity / upper / lower | Minőségkapacitás, a ±3s sáv és a specifikáció közötti tartalék |
| SPC | Statistical Process Control | Statisztikai folyamatszabályozás |
| MR | Moving Range | Mozgó terjedelem, egymást követő értékek abszolút különbsége |
| SD | Standard Deviation | Szórás |

A specifikációs határ, a megfigyelt ±3s sáv és a beállított cél-Cpk sáv három különböző fogalom. A builder teljes mintaszórása miatt a riport Cp/Cpk megnevezése mögött Pp/Ppk jellegű becslés áll. A standard Cpk negatív lehet, ha az átlag a specifikáción kívül van. A GitHubon ellenőrzött builder még nullára korlátozza ezt; a korábbi standardizált csomag nem. A helyi verziót lásd a [Cpk leírásban](README_CPK.md#negatív-cpk--verziófüggő-viselkedés).

## 2. MSA, Gage R&R, EMP

| Jel | English | Magyar / értelmezés |
| --- | --- | --- |
| MSA / MSA4 | Measurement Systems Analysis / 4th Edition | Mérőrendszer-elemzés / 4. kiadás |
| Gage R&R / GRR / R&R | Gage Repeatability & Reproducibility | Ismételhetőség és reprodukálhatóság együttes vizsgálata |
| EV | Equipment Variation | Ismételhetőségi összetevő |
| AV | Appraiser Variation | Operátorok közötti reprodukálhatósági összetevő |
| PV | Part Variation | Darabok közötti variáció |
| TV | Total Variation | Teljes vizsgálati variáció |
| %GRR tolerance | Percent of tolerance | Mérőrendszer szélessége a tűrésmezőhöz képest |
| %GRR study | Percent study variation | Mérőrendszer szórása a teljes vizsgálati szóráshoz képest |
| %Contribution | Percent contribution | Varianciaarány, a szórások négyzetéből |
| ndc / NDC | Number of Distinct Categories | Megkülönböztethető kategóriák becsült száma |
| EMP | Evaluating the Measurement Process | Mérési folyamat értékelése |
| DR | Discrimination Ratio | Diszkriminációs arány |
| SICC | Intraclass correlation statistic (EMP) | Mérési és termékvariációból becsült korrelációs mutató; negatív becslés is lehetséges |
| ANOVA | Analysis of Variance | Varianciaanalízis; a csomag alap R&R módszere nem ANOVA |
| Average & Range | Average and Range Method | Átlag és terjedelem módszer |
| Bias | Bias | Szisztematikus eltérés referenciaértékhez képest |
| ABERLINK | Aberlink method | EMP határszámítási mód neve a sablonban |
| 5,15σ | Legacy study spread | Régi szélességkonvenció a VALEO/QS9000 lapokon |
| 6σ | Six-sigma study spread | Modern teljes vizsgálati szélesség, ±3σ |
| X-bar chart | Subgroup mean chart | Alcsoportátlag-kártya |
| R chart | Range chart | Terjedelemkártya |
| Resolution | Instrument resolution | Mérőeszköz felbontása |
| Effective decision increment | Effective decision increment | Hatásos döntési lépésköz |

A legacy EV/AV/PV szélességjellegű, a modern komponensek 1σ becslések. A modern tűrésarány ezért `100 × 6 × GRR/TW`; a study-arány `100 × GRR/TV`. A legacy összesítést szándékosan nem váltja fel a modern számítás.

## 3. Matematikai jelölések

| Jel | English | Magyar |
| --- | --- | --- |
| μ / x̄ | Population mean / sample mean | Sokasági átlag / mintaátlag |
| σ / s | Population standard deviation / sample SD | Sokasági szórás / mintaszórás |
| σ² / s² | Variance | Variancia |
| n | Sample size / nominal in tolerance formula | Mintaszám vagy a tűrésképletben névleges érték (kontextusfüggő) |
| p / r | Number of parts / repeats | Darabszám / ismétlésszám |
| R̄ | Average range | Alcsoportterjedelmek átlaga |
| Xdiff | Range of operator means | Operátorátlagok terjedelme |
| Rp | Range of part means | Darabátlagok terjedelme |
| K1 / K2 / K3 | Average & range factors | Ismételhetőség, reprodukálhatóság, darabvariáció tényezői |
| d2 / d3 | Range distribution factors | Terjedelemből történő szórásbecslés tényezői |
| A2 / D4 | Control chart factors | Átlagkártya és felső terjedelemhatár tényezője |
| H | EMP limit factor | EMP határtényező |
| k | Multiplier | Szorzótényező; például ndc 1,41 |
| σ_e / V_e | Retest SD / variance | Újramérés szórása / varianciája |
| S_m | SD of part means | Darabátlagok mintaszórása |
| V_obs / V_true | Observed / estimated true product variance | Megfigyelt / becsült valódi termékvariancia |
| q | Instrument resolution | Műszerfelbontás |
| d | Distance to nearest specification | Átlag és legközelebbi tűréshatár távolsága |
| c / T | Target Cpk | Beállított cél-Cpk |
| σ_allowed | Allowed standard deviation | Megengedett szórás a célérték alapján |
| L_obs / U_obs | Observed lower / upper bounds | Megfigyelt szórássáv határai |
| L_target / U_target | Target lower / upper bounds | Célsáv határai |
| floor(x) | Floor | Lefelé kerekítés egész számra |

## 4. Formátumok, mérési adatok és programok

| Jel | English | Magyar |
| --- | --- | --- |
| SN / ID | Serial Number / Identifier | A fizikai darab azonosítója; wide exportban B oszlop (`Azonosito`). |
| MIN / MAX | Lower / upper limit | Wide exportban abszolút LSL / USL, nem megfigyelt minimum / maximum. |
| Wide export | Horizontal measurement export | Egy mérési futás soronként, jellemzőnként mért érték és két határoszlop. |
| DCL | Measurement log | Mérési napló; a rövidítés hivatalos feloldása nincs rögzítve a forrásban |
| FCT | Functional Test | Funkcionális teszt |
| ICT | In-Circuit Test | Áramköri teszt |
| LED | Light-Emitting Diode | Fénykibocsátó dióda |
| CIE | International Commission on Illumination | Nemzetközi Világítástechnikai Bizottság |
| CIEX / CHROMACITY / CHROMATICITY | Chromaticity record names | A program által ismert optikai koordinátanevek |
| ID | Identifier | Azonosító |
| EN / HU | English / Hungarian | Angol / magyar |
| A4 | A4 paper size | 210 × 297 mm papírméret |
| XLSX | Excel workbook | Office Open XML munkafüzet |
| XLS | Excel binary workbook | Régi Excel formátum |
| CSV | Comma-Separated Values | Elválasztójeles szöveges tábla |
| TXT | Text file | Szövegfájl |
| JSON | JavaScript Object Notation | Tűréskonfiguráció formátuma |
| ZIP | ZIP archive | Tömörített csomag, a `templates.zip` kibontandó |
| EXE | Executable | Futtatható állomány |
| NAS | Network-Attached Storage | Hálózati adattároló |
| SMB | Server Message Block | Hálózati fájlmegosztási protokoll |
| UTF-8 / BOM | UTF-8 encoding / Byte Order Mark | Karakterkódolás / fájleleji jelölés |
| XML / OOXML | Extensible Markup Language / Office Open XML | Jelölőnyelv / irodai dokumentumcsomag |
| SHA-256 | Secure Hash Algorithm | Fájl digitális lenyomata |
| regex | Regular Expression | Reguláris kifejezés |
| CLI | Command-Line Interface | Parancssori felület |
| BASE / seed | Base template / seed layout | A builderhez használt alap Excel-kiosztás; R&R-ben 50 mintapozíció |
| Dynamic layout | Dynamic workbook layout | A jellemzőszám szerinti méretezés a builderben |
| Manifest | Mapping manifest | Rendezett fájlok és eredetük hozzárendelési jegyzéke |
| N/A | Not Applicable / Not Available | Nem értelmezhető / nem elérhető, nem nulla |
| NaN | Not a Number | Nem szám; hiányjelzőként is kezelt szöveg |
| NOM_NOM | Nominal placeholder | A nominal mező külön kezelt helykitöltője |
| PASS / FAIL | Pass / Fail | Megfelelt / nem felelt meg |

## 5. Import- és eredményjelzések

| Angol jelzés | Magyar jelentés |
| --- | --- |
| CAPABLE / REVIEW REQUIRED / NOT CAPABLE | Alkalmas / felülvizsgálandó / nem alkalmas (az adott mutató szerint) |
| COMPLETE / INCOMPLETE | Teljes / hiányos |
| NO VARIATION | Nincs variáció; külön ellenőrzés szükséges (ha a sablon támogatja) |
| EXCLUDED_NONMEASUREMENT | Nem mérési jellemzőként kizárva |
| ZERO_WIDTH | Nulla szélességű specifikáció |
| REVIEW_LIMITS | Határértékek felülvizsgálata szükséges |
| INCOMPLETE_OR_NONNUMERIC | Hiányos vagy nem numerikus adatok |
| INSUFFICIENT_OR_CONSTANT | Elégtelen vagy állandó mintasor |
| NO_NUMERIC_SPEC | Nincs numerikus specifikáció |
| NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE | Numerikus, kétoldali tűrés nélkül |
| NUMERIC_CANDIDATE | Numerikus kiértékelés jelöltje; nem automatikus jóváhagyás |
| NOT_EVALUABLE | Nem értékelhető |
| SYNTHETIC TEST ONLY | Elkülönített, mesterséges tesztadat; éles használatra tilos |

A státuszok pontos szövege a nyelvtől és a sablonverziótól függhet. A CSV importjelzés nem azonos a számított statisztikai elfogadással. A két vizsgálat mintavételi rendjét, módszerét és a specifikáció forrását minden esetben külön ellenőrizni kell.

A wide forrásformátum részletes használata: [README_WIDE_EXPORT.md](README_WIDE_EXPORT.md). Az R&R `extra/` archívuma a vizsgálatból kizárt méréseket tárolja; nem azonos a 10. kiegészítő mérési körrel.

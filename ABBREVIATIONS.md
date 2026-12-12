# Rövidítések és jelölések – EN / HU

Az Excel-sablonokban és a programokban sok angol rövidítés szerepel. Ez a jegyzék segít eligazodni köztük. A magyar magyarázat mellett az angol elnevezés is szerepel, hogy mindkét nyelvű riportban könnyen megtaláld ugyanazt a mutatót.

## 1. Folyamatképesség, tűrések és szabályozási határok

| Rövidítés | English | Magyar | Mit jelent a gyakorlatban? |
| --- | --- | --- | --- |
| ATH / LSL | Lower Specification Limit | Alsó tűréshatár (ATH) | A jellemző megengedett legkisebb értéke. |
| FTH / USL | Upper Specification Limit | Felső tűréshatár (FTH) | A jellemző megengedett legnagyobb értéke. |
| TW | Tolerance Width | Tűrésmező szélessége | Két határ esetén `USL − LSL`. |
| LCL | Lower Control Limit | Alsó szabályozási határ | A statisztikai szabályozókártya alsó határa. A DCL-ben ugyanez a mezőnév a nyers alsó tűrésadatra is utalhat. |
| UCL | Upper Control Limit | Felső szabályozási határ | A statisztikai szabályozókártya felső határa. A DCL-ben a nyers felső tűrésadat mezőneveként is szerepel. |
| Cp | Process Capability Index | Folyamatképességi mutató | A tűrésmező és a folyamat 6σ szélességének aránya; az átlag helyét nem veszi figyelembe. |
| Cpl | Lower Process Capability Index | Alsó oldali folyamatképességi mutató | Az átlag és az alsó tűréshatár közötti távolság 3σ egységben. |
| Cpu | Upper Process Capability Index | Felső oldali folyamatképességi mutató | Az átlag és a felső tűréshatár közötti távolság 3σ egységben. |
| Cpk | Process Capability Index, accounting for centering | Korrigált folyamatképességi mutató | A Cpl és Cpu közül a kisebb. A jelenlegi Excel a negatív értéket nullára korlátozza. |
| Pp | Process Performance Index | Folyamatteljesítmény-mutató | A teljes minta szórásával számított szélességarány. |
| Ppk | Process Performance Index, accounting for centering | Korrigált folyamatteljesítmény-mutató | A teljes szórást és az átlag helyét is figyelembe veszi. |
| CQ, CQU, CQL | Quality Capacity, upper/lower quality capacity | Minőségkapacitás, felső/alsó oldali minőségkapacitás | Az átlag körüli ±3s sáv és a tűréshatár között maradó tartalék. |
| SPC | Statistical Process Control | Statisztikai folyamatszabályozás | A folyamat időbeli viselkedésének ellenőrzése. |
| MR | Moving Range | Mozgó terjedelem | Két egymást követő mérés különbségének abszolút értéke. |
| SD | Standard Deviation | Szórás | Megmutatja, mennyire térnek el az értékek az átlagtól. |

**Fontos:** az ATH/FTH (LSL/USL) a termékre előírt határ. Az LCL/UCL statisztikai határként a folyamat vagy mérési eljárás viselkedéséről ad információt. A DCL mezőneve önmagában nem dönti el, hogyan kell a nyers tűrést értelmezni. A `tolerance_config.json` beállításai alapján lesz belőle számított LSL és USL. A cél-Cpk alapján rajzolt határ sem azonos a statisztikai szabályozási határral.

A Cp és Cpk elnevezést használjuk az Excelben, de a jelenlegi program a teljes mintaszórásból számol, ezért az eredmény Pp/Ppk jellegű. Lásd a [Cpk leírást](README_CPK.md).

## 2. Mérőrendszer-vizsgálat

| Rövidítés | English | Magyar | Mit jelent a gyakorlatban? |
| --- | --- | --- | --- |
| MSA | Measurement System Analysis | Mérőrendszer-elemzés | Annak vizsgálata, mennyire alkalmas a mérési rendszer a feladatára. |
| R&R / RR | Repeatability and Reproducibility | Ismételhetőség és reprodukálhatóság | Ugyanazon darab ismételt mérése és a különböző operátorok közti eltérés. A fájlnevekben gyakran RR. |
| GRR | Gage Repeatability and Reproducibility | A mérőrendszer teljes ismételhetőségi és reprodukálhatósági eltérése | Az EV és AV együttes hatása. |
| EV | Equipment Variation | Mérőeszköz-variáció, ismételhetőség | Azonos darab, azonos operátor, ismételt mérések közötti eltérés. |
| AV | Appraiser Variation | Operátorok közötti variáció, reprodukálhatóság | A különböző operátorok átlagos eredményei közötti eltérés. |
| PV | Part Variation | Darabok közötti variáció | A darabok közti különbségek becsült nagysága. |
| TV | Total Variation | Teljes variáció | A mérőrendszer és a darabok közti eltérés együttes hatása. |
| NDC / ndc | Number of Distinct Categories | Megkülönböztethető kategóriák száma | Hány különböző értéktartományt tud a mérőrendszer elkülöníteni. |
| EMP | Evaluation of the Measurement Process | A mérési folyamat értékelése | Az újramérési hibát, az operátorok közötti eltérést és a darabok megkülönböztethetőségét is vizsgálja. |
| DR | Discrimination Ratio | Megkülönböztetési arány | EMP-mutató a darabok közti eltérés és az újramérési hiba viszonyára. |
| SICC | Classification correlation (az Excelben használt angol elnevezés) | Besorolási korrelációs mutató | Az EMP-ben az újramérési variancia és a megfigyelt variancia arányából számított érték. |
| ANOVA | Analysis of Variance | Varianciaanalízis | Másik statisztikai eljárás, amely a darab–operátor kölcsönhatást is vizsgálhatja. A jelenlegi sablonok nem használják. |
| X̄/R | X-bar and Range Chart | Átlag- és terjedelemkártya | Az alcsoportátlagokat és az ismételt mérések terjedelmeit ábrázolja. |
| QS-9000 / QS9000 | QS-9000 Quality System Requirements | Korábbi autóipari minőségügyi követelményrendszer | A `CAPA QS9000` munkalapon található régi számítás elnevezésében szerepel. |

### R&R százalékok – nem ugyanazt jelentik

| Excelben használt angol kifejezés | Magyar jelentés | 6σ módszer képlete |
| --- | --- | --- |
| %GRR / %Tolerance | R&R a tűréshez viszonyítva | $100\cdot6GRR/TW$ |
| %Study Variation | R&R a teljes vizsgálati szóráshoz viszonyítva | $100\cdot GRR/TV$ |
| %Contribution | R&R variancia-hozzájárulás | $100\cdot GRR^2/TV^2$ |

A táblázat képleteiben a GRR és TV egy szórásnyi érték. A régi 5,15σ módszernél más a skála, ott nem kell újra hatszorozni a GRR-t. A két módszert a [Gage R&R leírás](README_RANDR.md) részletesen bemutatja.

## 3. Jelölések a képletekben

| Jel | English | Magyar jelentés |
| --- | --- | --- |
| $x_i$ | Individual measurement | Az i-edik mérési érték. |
| $\bar{x}$, $\bar X$ | Sample mean | A mérések átlaga. |
| $\bar{\bar X}$ | Grand mean | Az alcsoportátlagok átlaga. |
| $\mu$ | Population mean | A teljes sokaság átlaga. |
| $s$ | Sample standard deviation | Mintaszórás. |
| $\sigma$ | Population standard deviation | A sokaság szórása; a sablonokban becsült szórás jelölésére is használjuk. |
| $s^2$, $\sigma^2$ | Variance | Variancia, a szórás négyzete. |
| $n$ | Sample size / nominal value | Mintaszám, illetve a tűrésszámításban névleges érték. Mindig az adott képlet szerint értendő. |
| $p$ | Number of parts | Darabszám (az R&R-ben 10). |
| $r$ | Number of repetitions | Ismétlések száma (3). |
| $P$ | Readings per part | Egy darabra jutó mérések száma (9). |
| $R$ | Range | Terjedelem: a legnagyobb és a legkisebb érték különbsége. |
| $\bar R$ | Average range | Az ismétlések terjedelmeinek átlaga. |
| $X_{diff}$ | Difference between operator means | A legnagyobb és a legkisebb operátorátlag különbsége. |
| $R_p$ | Range of part means | A darabátlagok terjedelme. |
| K1, K2, K3 | Average and Range method constants | Az EV, AV és PV számításához használt konstansok. |
| $d_2$, $d_3$ | Range distribution constants | A terjedelem várható értékéhez és szórásához tartozó statisztikai tényezők. |
| A2 | X-bar chart factor | Az átlagkártya szabályozási határának szorzója. |
| D4 | Upper range chart factor | A terjedelemkártya felső határának szorzója. |
| H | EMP limit factor | Az EMP operátorhatárok szorzója. |
| $k$ | Multiplier | Szorzó, például a Cpk képletében 3 vagy az NDC képletében 1,41. |
| $\sigma_e$ | Retest standard deviation | Az újramérés becsült szórása. |
| $V_e$ | Retest variance | Újramérési variancia. |
| $S_m$ | Sample standard deviation of part means | A darabátlagok mintaszórása. |
| $V_{obs}$ | Observed product variance | A megfigyelt termékvariancia becslése. |
| $V_{true}$ | Estimated true product variance | A darabok valódi varianciájának becslése. |
| $q$ | Instrument resolution | A mérőműszer felbontása. |
| $d$ | Distance to nearest specification limit | Az átlag és a legközelebbi tűréshatár közötti távolság. |
| $c$, $T$ | Target Cpk | Beállított cél-Cpk. |
| $\sigma_{allowed}$ | Allowed standard deviation | A cél-Cpk teljesítéséhez megengedett szórás. |
| $L_{obs}$, $U_{obs}$ | Observed lower/upper limits | A megfigyelt szórásból számolt alsó és felső határ. |
| $L_{target}$, $U_{target}$ | Target lower/upper limits | A cél-Cpk alapján számolt alsó és felső célsávhatár. |
| $\lfloor x\rfloor$ | Floor | Lefelé kerekítés egész számra; az NDC képletében szerepel. |

## 4. Fájlok, mérési adatok és programok

| Rövidítés / jelölés | English | Magyar jelentés |
| --- | --- | --- |
| DCL | Measurement log (`.dcl`) | A mérőállomás naplófájlja. A formátum teljes nevének feloldása nincs rögzítve a programokban. |
| FCT | Functional Test | Funkcionális teszt. |
| ICT | In-Circuit Test | Áramköri teszt. |
| LED | Light-Emitting Diode | Fénykibocsátó dióda. |
| CIE | International Commission on Illumination (Commission Internationale de l’Éclairage) | Nemzetközi Világítástechnikai Bizottság. A CIE xy koordináták a színjellemzők megadásához szerepelnek. |
| ID | Identifier | Azonosító, például termékazonosító vagy mérőeszköz-azonosító. |
| EN / HU | English / Hungarian | Angol / magyar nyelvű sablon. |
| A4 | A4 paper size | 210 × 297 mm-es papírméret. |
| XLS / XLSX | Excel workbook | Régi bináris / újabb XML-alapú Excel-munkafüzet. |
| CSV | Comma-Separated Values | Elválasztójelekkel tagolt szöveges táblázat. Az elválasztó nem feltétlenül vessző. |
| TXT | Text file | Szövegfájl. |
| JSON | JavaScript Object Notation | Szöveges adatformátum; a tűréskonfiguráció formátuma. |
| EXE | Executable | Windows alatt futtatható program. |
| NAS | Network-Attached Storage | Hálózati adattároló. |
| UTF-8 | Unicode Transformation Format, 8-bit | Szövegkódolás. |
| BOM | Byte Order Mark | A fájl elején előforduló kódolási jelölés. |
| XML | Extensible Markup Language | Jelölőnyelv; az XLSX belső fájljai is ezt használják. |
| OOXML | Office Open XML | Az XLSX dokumentumcsomag formátuma. |
| SHA-256 | Secure Hash Algorithm, 256-bit | A forrásfájl ellenőrzéséhez használt digitális lenyomat. |
| regex | Regular Expression | Reguláris kifejezés, a tesztnevek minták alapján történő felismeréséhez. |
| N/A | Not Applicable / Not Available | Nem értelmezhető vagy nem elérhető eredmény; nem nulla. |
| NaN | Not a Number | Nem szám; a tűrésfeldolgozás hiányzó adatként kezeli. |
| `NOM_NOM` | Nominal field placeholder | A névleges mezőben használt helykitöltő; a tűréspolitika külön kezeli. |
| `PASS` / `FAIL` | Pass / Fail | Megfelel / nem felel meg. A DCL státuszmezője is tartalmazhatja. |
| `CAPABLE` / `REVIEW REQUIRED` / `NOT CAPABLE` | Capable / Review required / Not capable | Alkalmas / felülvizsgálandó / nem alkalmas. |
| `SYNTHETIC TEST ONLY` | Synthetic test only | Kizárólag szintetikus teszthez; nem valódi mérési eredmény. |
| seed | Random seed | A véletlenszám-generálás kezdőértéke, amellyel a teszt megismételhető. |

A `CAPA VALEO`, `CAPA QS9000`, `RECAPITULAT`, `FICHIER DE MESU`, `GRAPHIQUES MSA`, `Characteristic chart` és `CpkSource` nevek az Excel belső azonosítói. Ezeket magyar változatban is változatlanul kell hagyni. A `CAPA` itt a régi képességi munkalapnév része; nem a helyesbítő és megelőző intézkedések eljárását jelenti.

---

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](templates/README.md)

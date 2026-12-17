# Rövidítések, számított mutatók és értelmezés – EN / HU

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md)

Ez az útmutató segít értelmezni az Ezmiez riportjaiban szereplő angol és magyar szakkifejezéseket. A rövidítés mellett megtalálod a számítás módját, az eredmény helyét az Excelben és azt is, milyen következtetést lehet (és milyet nem lehet) levonni belőle. A képletek matematikai jelöléssel szerepelnek; az Excel-függvények és a programkapcsolók külön, kódként vannak megadva.

## 1. Melyik vizsgálat mire való?

| Vizsgálat | Mire válaszol? | Mire nem ad választ? |
| --- | --- | --- |
| Cpk / Ppk | A gyártás középértéke és szórása megfelelő-e a terméktűréshez képest? | Az eltérés mekkora része származik a mérőrendszerből? |
| Legacy R&R (5,15σ) | Hogyan viszonyul a mérési eltérés a régi VALEO/QS9000 követelményekhez? | Nem azonos a modern 6σ tűrésaránnyal. |
| MSA4 R&R (6σ) | Mennyire ismételhető a mérés, mekkora az operátorok közti eltérés és a darabok közti variáció? | Nem külön ANOVA-interakció, nem kalibrálás vagy teljes bizonytalanságbecslés. |
| EMP | Megkülönböztethetők-e a darabok, és melyik operátornál érdemes tovább vizsgálódni? | Nem igazolja az etalonhoz viszonyított abszolút pontosságot. |
| R&R cél-Cpk | Mekkora szórás férne bele egy kiválasztott képességi célba? | Nem önálló gyártási Cpk-vizsgálat. |

A gyártási képességhez egymástól független, reprezentatív gyártási minták kellenek. Az R&R ugyanannak a tíz fizikai darabnak az ismételt méréseit használja. A két DCL-készletet tárold külön. A megfelelő mérőrendszer szükséges lehet a képesség értékeléséhez, de önmagában nem igazolja a gyártás megfelelőségét.

### 1.1. Érintett sablonok

Cpk:

- `base_Cpk_6sigma_EN.xlsx`
- `base_Cpk_configurable_target_EN.xlsx`
- `base_Cpk_configurable_target_HU.xlsx`

R&R:

- `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`
- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

A 6σ és a konfigurálható változat közötti különbség elsősorban a megjelenített sáv. A cél-Cpk nem írja át a mért szórást, a tényleges Cpk-t, az R&R variációkomponenseit vagy az EMP számításokat. Mind a négy R&R-sablon tartalmaz legacy számításokat is.

| Munkalap | Szerepe |
| --- | --- |
| `trial5` | A Cpk BASE adatlapja; a generált riportban a terméknévhez igazodó lapnév. |
| `Characteristic chart` | Kiválasztott Cpk-jellemző, eredmények és grafikon. |
| `FICHIER DE MESU` | R&R nyers adatok, MSA4 és EMP eredmények, beállítások. |
| `CAPA VALEO` | Legacy részletezés, jellemzőnként 40 sor. |
| `CAPA QS9000` | Legacy variációk és tűrésarányok, jellemzőnként 20 sor. |
| `RECAPITULAT` | Legacy összesítés, jellemzőnként egy sor. |
| `GRAPHIQUES MSA` | A kiválasztott R&R-jellemző grafikonjai és modern eredményei. |
| `RR NONMEASUREMENT` | Nem mérési jellegű vagy csak nyersen megtartott adatok a generált R&R-riportban, ha szükséges. |
| `SYNTHETIC TEST AUDIT` | Elkülönített ellenőrzés és szimuláció, csak az auditmásolatban. |

A Cpk BASE 996 jellemzőhelyét a jelenlegi `cpkmain.py` 1000-re bővíti (5–1004. sor), legfeljebb 200 mintával. Az R&R BASE 50 jellemzőt készít elő (F:BC); a `rr_layout.py` a riportban igazítja az oszlopokat, blokkokat és a recap sorait a tényleges jellemzőszámhoz. Például 1000 jellemzőnél az adatmátrix F5:ALQ104, a recap A8:M1007. Az Excel oszlopkorlátja szerinti elméleti felső határ 16 379, nem gyakorlati futásidő-garancia. A generátor nem méretezi át a forrásként használt BASE fájlt a lemezen.

### 1.2. Mérési terv

A keresztezett R&R alapja 10 darab, 3 operátor és operátoronként 3 ismétlés: összesen 90 alapmérés jellemzőnként. Az azonos darabhelyhez minden körben ugyanaz a fizikai darab tartozzon.

| `FICHIER DE MESU`, sor | Jelentés |
| --- | --- |
| 1–4 | Jellemzőnév, LSL, USL, mértékegység. |
| 5–34 | A operátor három köre, tízes blokkokban. |
| 35–64 | B operátor három köre. |
| 65–94 | C operátor három köre. |
| 95–104 | A tíz kiegészítő hely (EXTRA); csak a nyers 100 helyes elemzéshez. |
| 288 / 320 / 324 | Opcionális TW, műszerfelbontás, független mintaszórás. |

A 90 numerikus alapmérés a teljes modern R&R és EMP számítás feltétele. A kiegészítő tíz mérés hiánya nem ugyanaz, mint egy alapmérés hiánya. A `TELJES` / `COMPLETE` jelzés a numerikus darabszámra vonatkozik; nem ellenőrzi a fizikai darabazonosságot.

## 2. Tűrések, folyamatképesség és szórás

| Jel | English | Magyar, gyakorlati jelentés |
| --- | --- | --- |
| ATH / LSL | Lower Specification Limit | Alsó tűréshatár. |
| FTH / USL | Upper Specification Limit | Felső tűréshatár. |
| TW | Tolerance Width | Tűrésmező szélessége. |
| Nominal, N | Nominal Value | Névleges érték; nem feltétlenül a tűrésmező közepe vagy a mért átlag. |
| CL | Center Line | A grafikon középvonala. |
| LCL / UCL | Lower / Upper Control Limit | Statisztikai határok; egyes grafikonok ugyanezekkel a feliratokkal leíró sávot vagy célsávot mutatnak. |
| SPC | Statistical Process Control | Időrendi folyamatadatok statisztikai értékelése. |
| MR | Moving Range | Egymást követő két érték abszolút különbsége; itt nem külön R&R-mutató. |
| SD | Standard Deviation | Szórás, a mérés egységében. |
| MIN / MAX / R | Minimum / Maximum / Range | Legkisebb, legnagyobb érték és különbségük. |

Két érvényes, rendezett határ esetén:

$$TW=USL-LSL>0$$

A DCL `LCL` és `UCL` mezői a forrásformátum nyers adatai. Nem szabad automatikusan statisztikai határnak tekinteni őket. A `tolerance_policy.py` és a jóváhagyott `tolerance_config.json` alapján relatív vagy abszolút értelmezést kapnak.

Relatív módban, a százalékban megadott alsó és felső eltéréssel ($t_L$, $t_U$):

$$LSL=N-\frac{|N|t_L}{100},\qquad USL=N+\frac{|N|t_U}{100}$$

Abszolút módban a megadott értékek közvetlenül határok. A relatív mód `-1` hiányjelzőjét ne keverd össze az abszolút módban lehetséges negatív határral. A `nom_nom`, az optikai jellemzők és a név- vagy indexalapú felülírások kezelését lásd a [Cpk útmutatóban](README_CPK.md). A hiányzó határ helyére ne írj nullát. A TW felülírás csak dokumentált, pozitív szélességgel indokolt.

### 2.1. Cpk és Ppk

Az $n$ mintából az átlag és a mintaszórás:

$$\bar{x}=\frac{1}{n}\sum_{i=1}^{n}x_i$$

$$s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}$$

| Jel | English / magyar | Képlet | Mit mutat? |
| --- | --- | --- | --- |
| Cp | Process Capability Index / folyamatképesség | $C_p=\frac{USL-LSL}{6s}$ | Tűrésmező és szórás aránya, központosítástól függetlenül. |
| Cpl | Lower Process Capability Index / alsó oldali index | $C_{pl}=\frac{\bar{x}-LSL}{3s}$ | Az átlag távolsága az alsó határtól. |
| Cpu | Upper Process Capability Index / felső oldali index | $C_{pu}=\frac{USL-\bar{x}}{3s}$ | Az átlag távolsága a felső határtól. |
| Cpk | Process Capability Index / korrigált képesség | $C_{pk}=\min(C_{pl},C_{pu})$ | A kedvezőtlenebb érvényes oldali index. |
| Pp / Ppk | Process Performance Indices / folyamatteljesítmény | Cp és Cpk képlete a teljes mintaszórással | A teljes megfigyelt mintasor ingadozása alapján számított mutatók. |
| CQU / CQ_U | Upper Quality Capacity / felső minőségi tartalék | $CQ_U=USL-\bar{x}-3s$ | Felső oldali maradék tartalék, a mérés egységében. |
| CQL / CQ_L | Lower Quality Capacity / alsó minőségi tartalék | $CQ_L=\bar{x}-3s-LSL$ | Alsó oldali maradék tartalék. |
| CQ | Quality Capacity / minőségi tartalék | $CQ=\min(CQ_U,CQ_L)$ | A kisebb elérhető tartalék; értelmezési segédmutató, nem külön alapriport-oszlop. |

A program `STDEV` függvénnyel a teljes mintaszórást becsüli, ezért a feliratok ellenére az eredmény Pp/Ppk jellegű. A klasszikus Cp/Cpk a folyamaton belüli szórás megfelelő becslését igényli. Egyoldali tűrésnél Cp nem számolható, a Cpk az elérhető Cpl vagy Cpu értékét veszi fel. A képességhez elegendő numerikus adat és pozitív szórás kell. Nulla szélességű tűrésnél a generátor nem ad képességmutatókat.

**A negatív Cpk megmarad.** Az átlag ilyenkor valamelyik határon kívül van. Például $LSL=0$, $USL=10$, $\bar{x}=12$, $s=1$ mellett $C_{pu}=-2/3$, így $C_{pk}=-2/3$. A jelenlegi Excel-képlet az érvényes oldalak minimumát veszi, nem korlátozza az eredményt nullára:

```excel
=IF(COUNT(D5:E5)=0,"",MIN(D5:E5))
```

| Cpk adatlap, 5. sortól | Tartalom |
| --- | --- |
| A:E | Jellemző, Cpk, Cp, Cpl, Cpu. |
| F:J | Átlag, szórás, maximum, minimum, terjedelem. |
| K:L | Számított LSL és USL. |
| M:O | Importált név és határok. |
| Q:HH | Legfeljebb 200 minta. |

A `Characteristic chart!B3` a jellemzőválasztó, a B8 a két konfigurálható sablon cél-Cpk cellája. A fix 6σ sablon értékelési küszöbe 1,67. A háromszórásnyi leíró sáv normális eloszlásnál elméletileg körülbelül 99,73%-ot fed le, de nem garantált kihozatal és nem bizonyít folyamatstabilitást.

## 3. Legacy R&R – VALEO és QS9000 (5,15σ)

A régi számítások szélességet adnak meg; a modern MSA4 komponensek ezzel szemben 1σ szórásbecslések. Az alábbi jelölések mindkét módszernél ugyanazt a szerepet töltik be, de a számértékük nem felcserélhető.

| Jel | Jelentés |
| --- | --- |
| $\bar{R}$ | A 30 operátor–darab alcsoport terjedelmének átlaga. |
| $X_{\mathrm{diff}}$ | A három operátorátlag közti legnagyobb különbség. |
| $R_p$ | A tíz darabátlag közti legnagyobb különbség. |

A `CAPA QS9000` első blokkja:

| Jel | Legacy képlet | Eredménycella | Tűrésarány |
| --- | --- | --- | --- |
| EV | $3{,}05\bar{R}$ | E4 | I3 |
| AV | $\sqrt{\max\left(0,(2{,}70X_{\mathrm{diff}})^2-\frac{EV^2}{30}\right)}$ | E6 | I5 |
| GRR | $\sqrt{EV^2+AV^2}$ | E8 | I7 |
| PV | $1{,}62R_p$ | E10 | I9 |
| TV | $\sqrt{GRR^2+PV^2}$ | E12 | – |
| TW | $USL-LSL$ | I12 | – |

A százalékos legacy érték az adott szélesség és TW hányadosából készül, például:

$$\%GRR_{\mathrm{legacy}}=\frac{GRR_{\mathrm{legacy}}}{TW}\cdot100\%$$

A legacy GRR-t nem kell még egyszer 5,15-tel vagy 6-tal megszorozni.

| `CAPA VALEO`, első blokk | Mit mutat? |
| --- | --- |
| H6:H9 | Egység, USL, LSL, TW. |
| D13:M15, D18:M20, D23:M25 | A három operátor három ismétlésének nyers mérési táblái. |
| N13:N15, N18:N20, N23:N25 | Körátlagok; `AVERAGEA`. |
| O13:O15, O18:O20, O23:O25 | Körszórások; `STDEVPA`, nem azonos az EV-vel. |
| D16:M16, D21:M21, D26:M26 | Operátor–darab terjedelmek. |
| D17:M17, D22:M22, D27:M27 | Operátor–darab átlagok. |
| B17, B22, B27 / N17, N22, N27 | Operátorok átlagterjedelmei / átlagai. |
| O17, O22, O27 | A körszórások átlaga, nem az összevont 30 mérés szórása. |
| D28, N28 | Átlagterjedelem és főátlag. |
| N31, N32, N30 | Szélső darabátlagok és terjedelmük. |
| D32, D29, N29 | Operátorátlagok különbsége, EV, AV. |
| D30, F30 | Legacy R&R tűrésarány, minősítés. |

A `RECAPITULAT` 8. sorától jellemzőnként összefoglalja a legacy eredményeket; a K oszlop az R&R aránya, az L a minősítés, az M a jellemző sorszáma. Nem a modern MSA4 6σ tűrésarányát mutatja. Az összesítő 50 jellemzőnél az 57. sorig, 1000-nél az 1007. sorig tart.

A jelenlegi `rrmain.py` a generált munkafüzetben védi a régi képleteket. A legacy tűrésarányhoz 90 numerikus alapmérés, nem állandó mintasor és két különböző, megfelelő sorrendű numerikus határ szükséges. Ennek hiányában az arány és a hozzá tartozó minősítés üres marad; a hiányzó mérés nem válik szándékosan mért nullává. A tűréstől független statisztikák, ha az adatfeltételek teljesülnek, továbbra is rendelkezésre állhatnak. A BASE fájl eredeti legacy képletei nem változnak meg ettől; a védelem a generált riportba kerül.

## 4. MSA4 – Average & Range (6σ)

**MSA** = Measurement System Analysis (mérőrendszer-elemzés). **R&R / GRR** = Repeatability and Reproducibility / Gage Repeatability and Reproducibility (ismételhetőség és reprodukálhatóság). **ANOVA** = Analysis of Variance (varianciaanalízis). A jelenlegi sablonok átlag–terjedelem módszert használnak; az operátor–darab kölcsönhatást nem számítják külön.

### 4.1. Bemenetek és statisztikák

A következő táblázatokban az F oszlop az első jellemző a `FICHIER DE MESU` lapon. A B oszlop a `GRAPHIQUES MSA` kiválasztott jellemzőjének kijelzője.

| Jel / English | Adatlap | Grafikonlap | Értelmezés |
| --- | --- | --- | --- |
| Characteristic | F111 | B7 | Jellemző megnevezése. |
| Numeric count | F112 | B8 | A 90 alaphelyen lévő számok darabszáma. |
| Study completeness | F113 | B9 | A vizsgálat numerikus teljessége. |
| LSL / USL / TW | F114–116 | B10–12 | Numerikus határok; pozitív TW vagy dokumentált pozitív F288 felülírás. |
| $\bar{\bar{X}}$ / Grand mean | F117 | B13 | A 90 alapmérés főátlaga. |
| $\bar{R}$ / Average range | F118 | B14 | A 30 terjedelem átlaga. |
| $X_a,X_b,X_c$ / Appraiser means | F119–121 | B15–17 | Operátoronként 30 érték átlaga. |
| $R_a,R_b,R_c$ / Appraiser average ranges | F122–124 | B18–20 | Operátoronként tíz terjedelem átlaga. |
| $X_{\mathrm{diff}}$ / Range of appraiser means | F125 | B21 | A legnagyobb és a legkisebb operátorátlag különbsége. |
| $R_p$ / Range of part means | F126 | B22 | A szélső darabátlagok különbsége. |
| Subgroup means | F160–189 | B63:B92, B96:D105 | A három ismétlés átlaga operátor–darab kombinációnként. |
| Subgroup ranges | F191–220 | F63:F92 | A három ismétlés terjedelme. |
| Part means | F222–231 | – | Darabonként kilenc mérés átlaga. |

### 4.2. Variációkomponensek

| Jel | English / magyar | MSA4 képlet | Adatlap / grafikonlap |
| --- | --- | --- | --- |
| EV | Equipment Variation / ismételhetőség | $K_1\bar{R}$ | F127 / B23 |
| AV | Appraiser Variation / reprodukálhatóság | $\sqrt{\max\left(0,(K_2X_{\mathrm{diff}})^2-\frac{EV^2}{30}\right)}$ | F128 / B24 |
| GRR | Gage Repeatability and Reproducibility / együttes mérőrendszer-variáció | $\sqrt{EV^2+AV^2}$ | F129 / B25 |
| PV | Part Variation / darabok közti variáció | $K_3R_p$ | F130 / B26 |
| TV | Total Variation / teljes vizsgálati variáció | $\sqrt{GRR^2+PV^2}$ | F131 / B27 |

Az EV az újramérés zajára, az AV az operátorok közötti eltérésre, a PV a vizsgált darabok különbségére ad becslést. A TV nem azonos a 100 hely közvetlen mintaszórásával. Negatív AV varianciabecslésnél a gyök alatti értéket nullára korlátozza a képlet. Ez nem bizonyítja, hogy az operátorok között biztosan nincs eltérés. Nem ugyanaz az eset, mint a negatív Cpk, amelyet meg kell tartani.

### 4.3. A háromféle százalék

| Komponens | % Study Variation | % Tolerance | % Contribution |
| --- | --- | --- | --- |
| EV | F132 / B28 | F136 / B32 | F140 / B36 |
| AV | F133 / B29 | F137 / B33 | F141 / B37 |
| GRR | F134 / B30 | F138 / B34 | F142 / B38 |
| PV | F135 / B31 | F139 / B35 | F143 / B39 |

Ha $C$ az adott szóráskomponens:

$$\%C_{\mathrm{study}}=\frac{C}{TV}\cdot100\%$$

$$\%C_{\mathrm{tolerance}}=\frac{6C}{TW}\cdot100\%$$

$$\%C_{\mathrm{contribution}}=\frac{C^2}{TV^2}\cdot100\%$$

A study arány a teljes vizsgálati szóráshoz, a tolerance a terméktűréshez, a contribution a teljes varianciához viszonyít. Az Excel százalékformátuma a tárolt hányadost jeleníti meg százalékként; a hányadosra nem kell még egyszer százzal szorozni az Excelben. A varianciaarányoknál EV és AV összege a GRR varianciaaránya, a GRR és PV együtt 100% (kerekítéstől eltekintve). A négy hozzájárulás együttes összeadása kétszer számolná a mérési varianciát. A study arányok nem adhatók egyszerűen össze.

Azonos szórásbecslésnél a modern és legacy szélesség aránya $6/5{,}15\approx1{,}165$. Egy alacsony %GRR/tűrés eredményhez társulhat magas %GRR/study, például túl szűk darabminta esetén. Egyik százalék sem selejtarány.

### 4.4. ndc és döntési küszöbök

Az **ndc** (Number of Distinct Categories, megkülönböztethető kategóriák száma) a darabok elkülöníthetőségét becsüli. A sablonban a $k_{ndc}$ szorzó alapértéke 1,41 (D286):

$$ndc_{raw}=k_{ndc}\frac{PV}{GRR},\qquad ndc=\max(1,\lfloor ndc_{raw}\rfloor)$$

Pozitív GRR szükséges. A nyers érték F307/B253, az egész kategóriabecslés F144/B40. Általános cél az 5 vagy több kategória; nem a különböző kijelzett számok darabszáma.

| GRR-arány | EN / HU | Értelmezés |
| --- | --- | --- |
| 10% alatt | CAPABLE / ALKALMAS | Kedvező. |
| 10%-tól, 30% alatt | REVIEW REQUIRED / FELÜLVIZSGÁLANDÓ | A felhasználás és követelmény alapján értékeld. |
| 30%-tól | NOT CAPABLE / NEM ALKALMAS | Kedvezőtlen. |

A modern F145/B41 a tűrésarány, F158/B54 a study arány alapján minősít. Ezek külön jelzések. A nulla teljes variáció külön állapot (`NO VARIATION` / `NINCS VARIÁCIÓ`); nulla TV mellett a study és contribution arány nem értelmezhető. Nulla GRR esetén a véges ndc nem számítható. A nulla tűrésarány önmagában nem alkalmassági bizonyíték.

## 5. X̄/R statisztikai határok

**X-bar and Range Chart**: átlag- és terjedelemkártya. R&R-ben az átlaghatáron kívüli pontok darabok közti valódi különbséget is jelezhetnek; az R kártya felső határa fölötti pont viszont az adott újramérési helyzet vizsgálatát indokolja. Ez eltér a gyártási SPC értelmezésétől.

| Határ | Adatlap / grafikonlap | ABERLINK | 3 sigma |
| --- | --- | --- | --- |
| $UCL_{\bar X}$ | F146 / B42 | $\bar{\bar X}+A_2\bar R$ | $\bar{\bar X}+\frac{3EV}{\sqrt{3}}$ |
| $LCL_{\bar X}$ | F147 / B43 | $\bar{\bar X}-A_2\bar R$ | $\bar{\bar X}-\frac{3EV}{\sqrt{3}}$ |
| $UCL_R$ | F148 / B44 | $D_4\bar R$ | $\bar R+3d_3EV$ |
| $LCL_R$ | F149 / B45 | $D_3\bar R=0$ | $\max(0,\bar R-3d_3EV)$ |

| Mutató | Hely | Értelmezés |
| --- | --- | --- |
| X̄ határon kívül, darabszám / arány | F150–151 / B46–47 | A 30 alcsoportátlagból a két statisztikai határon kívüliek száma és aránya. |
| R UCL felett | F152 / B48 | A felső terjedelemhatárt meghaladó alcsoportok száma. |
| Tűrésen kívüli alapmérések | F153 / B49 | A 90 alapmérés közül a termékhatáron kívüliek száma, érvényes egyoldali határnál is. |
| Part discrimination | F306 / B252 | F151 és D285 összevetése; alapból 50%, azaz 15 a 30-ból. |

A számlálás szigorú kisebb/nagyobb összehasonlítást használ. Határra eső érték nem határon kívüli. Egy ismételten mért darab többször is szerepelhet a számlálóban, ezért abból gyártási selejtarány nem számolható.

## 6. EMP – Evaluation of the Measurement Process

Az EMP az ismétlési zajt és a darabok megfigyelt változatosságát kapcsolja össze. A sablonok a teljes 90 alapmérést használják, a tíz kiegészítő mérés nem része a számításnak.

### 6.1. Újramérés és operátorhatárok

| Jel | English / magyar | Képlet | Adatlap / grafikonlap |
| --- | --- | --- | --- |
| $\sigma_e$ | Retest SD / újramérési szórás | $\bar R/d_2$ | F290 / B236 |
| $V_e$ | Retest variance / újramérési variancia | $\sigma_e^2$ | F291 / B237 |
| $SE_{op}$ | SE of appraiser mean / operátorátlag standard hibája | $\frac{\sigma_e}{\sqrt{30}}$ | F292 / B238 |
| $SD_R$ | SD of range / terjedelem szórása | $d_3\sigma_e$ | F293 / B239 |
| $SE_{\bar R,op}$ | SE of average range / átlagterjedelem standard hibája | $\frac{d_3\sigma_e}{\sqrt{10}}$ | F294 / B240 |

Az operátorátlagok statisztikai határai (F154–155 / B50–51):

$$\bar{\bar X}\pm\frac{H\sigma_e}{\sqrt{30}}$$

Az operátorok átlagterjedelmének határai (F156–157 / B52–53):

$$LCL_{\bar R,op}=\max\left(0,\bar R-\frac{Hd_3\sigma_e}{\sqrt{10}}\right)$$

$$UCL_{\bar R,op}=\bar R+\frac{Hd_3\sigma_e}{\sqrt{10}}$$

A $H$ tényező alapértéke 2,38. A 3 sigma X̄/R mód kiválasztása nem módosítja automatikusan H-t. Az EMP határok függetlenek a cél-Cpk értéktől.

### 6.2. Termékvariancia, DR és SICC

| Jel | English / magyar | Hely |
| --- | --- | --- |
| $S_m$ | SD of part means / a tíz darabátlag mintaszórása | F295 / B241 |
| $S_m^2$ | Variance of part means / darabátlagok varianciája | F296 / B242 |
| $P$ | Readings per part / darabonként kilenc mérés | F312 / B258 |
| $(P-1)/P$ | Variance correction / 8/9 korrekció | F297 / B243 |
| $V_{obs,alt}$ | Alternative observed product variance / alternatív becslés | F298 |
| $V_{obs}$ | Observed product variance used / megfigyelt termékvariancia | F325 / B244 |
| $V_{true}$ | Estimated true product variance / becsült valódi darabvariancia | F299 / B245 |
| DR | Discrimination Ratio / megkülönböztetési arány | F300 / B246 |
| SICC | Classification correlation / osztályozási korrelációs mutató (a sablon felirata) | F301 / B247 |

Ha nincs pozitív független termékminta-szórás (F324), a sablon a darabátlagokból számol:

$$V_{obs,alt}=S_m^2+\frac{P-1}{P}V_e$$

Pozitív független mintaszórás esetén annak négyzete lesz $V_{obs}$, egyébként az alternatív becslés. A forrás megnevezése F326/B235. A független mintának reprezentatívnak kell lennie, azonos mérési folyamattal és egységgel.

$$V_{true}=\max(0,V_{obs}-V_e)$$

$$DR=\sqrt{\max\left(0,\frac{2V_{obs}}{V_e}-1\right)}$$

$$SICC=1-\frac{V_e}{V_{obs}}$$

DR-hez pozitív $V_e$, SICC-hez pozitív $V_{obs}$ kell. A nagyobb DR és az 1-hez közelebbi SICC általában kedvezőbb megkülönböztetést jelez. A nulla körüli SICC-nél a zaj összemérhető a megfigyelt varianciával. Ez nem két adatsor Pearson-korrelációja. A negatív SICC megmarad, és nem negatív fizikai varianciát jelent. A DR gyök alatti negatív becslése és a negatív valódi varianciabecslés nullára korlátozódik. Az EMP nem ad automatikus I–IV osztályminősítést. Az F324 megadása nem módosítja az MSA4 EV, AV, GRR, PV, TV és ndc eredményeket.

### 6.3. Operátorjelzések és relatív bias

| Adatlap / grafikonlap | English | Mire használható? |
| --- | --- | --- |
| F302 / B248 | Appraiser means outside EMP limits | A statisztikai sávon kívüli operátorátlagok száma. |
| F303 / B249 | Appraiser average ranges outside EMP limits | Eltérő ismételhetőségi viselkedések száma. |
| F304 / B250 | Relative operator bias | Jelzés, ha valamelyik operátorátlag kívül esik az EMP határon. |
| F305 / B251 | Operator repeatability assessment | 0 eltérés: nincs jelzés; 1: újraoktatás; 2–3: instabil. |
| F306 / B252 | Part discrimination | A darabok elkülönítésének értékelése D285 alapján. |
| F308–310 / B254–256 | Operator offsets | $X_{op}-\bar{\bar X}$, az operátorátlag előjeles eltérése a főátlagtól. |
| F311 / B257 | Existing spec failures | A specifikáción kívüli alapmérések számlálójának átvétele. |

A relatív bias nem etalonhoz mért hiba. Ha minden operátor ugyanabba az irányba ugyanannyit téved, az egymáshoz viszonyított eltérés akár nulla is lehet. Abszolút bias, linearitás, hosszú távú stabilitás, kalibrálás és visszavezethetőség külön vizsgálatot igényel. A diagnosztikai jelzés fejlesztési támpont, nem automatikus személyi hibáztatás.

### 6.4. Felbontás és döntési lépésköz

| Jel | English / magyar | Hely |
| --- | --- | --- |
| $q$ | Instrument resolution / műszerfelbontás | F320 (pozitív opcionális bemenet) |
| $e_{possible}$ | Possible error / lehetséges hiba | F321 / B259 |
| $\Delta$ | Effective decision increment / hatékony döntési lépésköz | F322 / B260 |

$$e_{possible}=1{,}34\sigma_e,\qquad \Delta=\max(q,1{,}34\sigma_e)$$

A döntési lépésköz csak érvényes pozitív q-val számítható. A kijelzett tizedesjegyek száma nem feltétlenül azonos a tényleges felbontással. Az 1,34 tényező a sablon diagnosztikai állandója, nem garantált maximális hiba, kiterjesztett bizonytalanság vagy elfogadási határ.

## 7. A nyers elemzés és a cél-Cpk

Az R&R nyers elemzés mind a 100 mérési hely numerikus adatait együtt vizsgálja. Nem választja szét a mérési zajt és a darabok közti különbséget.

| Mutató | Adatlap / grafikonlap | Számítás |
| --- | --- | --- |
| Imported count | F252 / B55 | `COUNT(F5:F104)` |
| Supplementary count | F253 / B60 | `COUNT(F95:F104)` |
| Nyers átlag ($m$) | F256 / B122 | `AVERAGE(F5:F104)` |
| Nyers mintaszórás ($s_{raw}$) | F257 / B123 | `STDEV(F5:F104)` |
| Megjelenített nyers határok | F258–259 / B124–125 | 6σ vagy cél-Cpk sáv a választott sablontól függően. |
| Mért szórás szerinti külön határok | F274–275 (konfigurálható változat) | $m\pm3s_{raw}$ |

A fix 6σ nyers sáv képlete $m\pm3s_{raw}$. Ez leíró sáv, nem időrendi Individuals/MR szabályozókártya.

### 7.1. Konfigurálható változatok

- `base_Cpk_configurable_target_EN.xlsx`
- `base_Cpk_configurable_target_HU.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx`
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx`

A Cpk célértékét a `Characteristic chart!B8`, az R&R célértékét a `GRAPHIQUES MSA!B2` cellában állíthatod (alapból 1,67). R&R-ben a D264 veszi át a célértéket. Legyen $T$ a pozitív cél-Cpk, $m$ az adott átlag, és $d(m)$ a közelebbi érvényes határtól mért előjeles távolság:

$$d(m)=\min(m-LSL,USL-m)$$

Egyoldali tűrésnél csak a megadott oldal távolságát használjuk. Pozitív $d(m)$ és $T$ esetén a célhoz megengedett szórás és sáv:

$$s_{allowed}=\frac{d(m)}{3T},\qquad m\pm3s_{allowed}=m\pm\frac{d(m)}{T}$$

A célsáv a kívánt képességből ered, nem a tényleges szórásból. Az átlag határon vagy azon kívüli helyzetében nincs pozitív célszórás. A pozitív TW felülírás nem helyettesíti a tényleges LSL/USL határokat.

| R&R mutató | Adatlap / grafikonlap | Képlet vagy döntés |
| --- | --- | --- |
| Cél-Cpk | D264 / B2, E122 | $T$ |
| Megengedett nyers szórás | F265 / E123 | $d(m)/(3T)$ |
| Nyers célsáv | F258–259 / B124–125 | $m\pm d(m)/T$ |
| Összevont nyers képesség | F266 / E124 | $d(m)/(3s_{raw})$, előjeles |
| Célértékelés | F267 / E125 | Az összevont mutató és T összevetése. |
| Célsávon kívüli mérések | F268 / E126 | A nyers numerikus mérések közül a sávon kívüliek száma, ha van érvényes sáv. |
| Megengedett vizsgálati szórás | F269 | $d(\bar{\bar X})/(3T)$ |
| Alcsoportátlag célsáv | F270–271 | $\bar{\bar X}\pm\frac{3s_{allowed,study}}{\sqrt{3}}$ |
| Operátorátlag célsáv | F272–273 | $\bar{\bar X}\pm\frac{3s_{allowed,study}}{\sqrt{30}}$ |

A célt szigorítva a sáv szűkül, de a már mért nyers képességmutató nem változik. A célértékelés nem R&R minősítés. A szűk darabminta összevont mutatója magas lehet rossz mérőrendszer mellett is; gyártási képesség igazolására külön Cpk/Ppk vizsgálat kell.

## 8. Grafikonok, színek és jelzések

A `GRAPHIQUES MSA!B3` a jellemző sorszámát és nevét tartalmazó választó. Az R:S segédoszlopok és az INDEX képletek az adatlap megfelelő eredményeit mutatják. A grafikonon a szándékosan kihagyott `NA()` pont nem nulla mérés. A nyers grafikonon a 100 hely szerepelhet, a teljes modern vizsgálati grafikonnál a 90 alaphely az irányadó.

| Grafikon | Adatforrás a grafikonlapon | Mit érdemes nézni? |
| --- | --- | --- |
| 1 – X̄ operátor/darab | A63:K92 | Darabok elkülönülése, statisztikai határ vagy cél-Cpk sáv. |
| 2 – R | A63:A92, F63:I92 | Rendellenes ismétlési terjedelem. |
| 3 – Operátorok darabonként | A96:D105, J96:K105 | Szinteltérés, kereszteződés; nem ANOVA-interakcióbecslés. |
| 4 – EMP operátorátlag | A109:E111, J109:K111 | Fix változatban statisztikai határ, célváltozatban célsáv. |
| 5 – EMP átlagterjedelem | A109:A111, F109:I111 | Operátorok ismételhetősége. |
| 6 – Variációkomponensek | A115:C118 | EV, AV, GRR, PV study- és tűrésaránya; a contribution értékeket a D115:D118 segédcellák és B36:B39 eredménycellák tartalmazzák. |
| 7 – Nyers mérési grafikon | A128:G227 | A 100 hely mért pontjai, termékhatárok, a választott sáv. |
| 8–9 – EMP statisztikai grafikonok | A263:I265 | Cél-Cpk-tól független operátorátlag- és terjedelemhatárok. |
| 10 – Statisztikai X̄ | A271:E300 | Csak a konfigurálható R&R-sablonban; a statisztikai határ külön a célsávtól. |

Mindkét 6σ R&R BASE 9, a két konfigurálható R&R BASE 10 grafikont tartalmaz. A határok három külön fogalma: termékspecifikáció, statisztikai szabályozási határ, célból számított sáv. A grafikon felirata önmagában nem elég az értelmezéshez.

### 8.1. Feltételes színezés

A harmonizált sablonok egységes Arial betűtípust és az alábbi háttérszíneket használják. A normál adatcellák jellemzően 10 pt méretűek. A színt mindig az adott cella értelme alapján olvasd.

| Szín | Nyers mérés | Cpk | R&R minősítés |
| --- | --- | --- | --- |
| Zöld `#E2F0D9` | Érvényes specifikáción belül. | Eléri a célértéket. | 10% alatt. |
| Piros `#FFC7CE` | Érvényes specifikáción kívül. | Cél alatt, ideértve a negatív értéket. | 30%-tól. |
| Sárga `#FFF2CC` | Külön sávjelzés, ha van ilyen. | Külön figyelmeztetés, nem önálló Cpk-osztály. | 10%-tól 30% alattig. |
| Szürke `#E7E6E6` | Hiányzó vagy nem numerikus érték, nincs érvényes határ, nulla vagy fordított kétoldali szélesség. | Nem értelmezhető index vagy cél. | Nem értékelhető eredmény, az adott mutatótól függően. |

A határral egyező mérés érvényes pozitív szélesség vagy érvényes egyoldali határ esetén belefér. Nulla szélesség esetén akkor is szürke, ha pontosan a határértékre esik. Egy érvényes egyoldali specifikáció alapján továbbra is lehetséges a nyers mérés zöld/piros értékelése. A hiányzó tűrés nem teszi automatikusan érvénytelenné a tűréstől független EMP vagy study mutatót. A kihagyott, üres jellemzőhely nem hibás mérés.

A Cpk adatlap ismert színezési tartományai az 1004. sorig, az R&R recap K és L oszlopának színezése az aktuális jellemzőszám szerint terjed ki. A színleírás a harmonizált BASE fájlokból generált riportokra vonatkozik; régi sablonból hiányzó szabályt a méretezés önmagában nem pótol. A színezés nem helyettesíti a helyes képletet vagy a jóváhagyást.

## 9. Módszerállandók és szerkeszthető értékek

Az alábbi hivatkozások a `FICHIER DE MESU` lapra vonatkoznak, kivéve ahol más lap szerepel.

| Jel / English | Cella | Alapérték | Szerep |
| --- | --- | --- | --- |
| $K_1$ / Repeatability constant | D233 | 0,5908 | EV becslése. |
| $K_2$ / Reproducibility constant | D234 | 0,5231 | AV becslése. |
| $K_3$ / Part variation constant | D235 | 0,3146 | PV becslése. |
| $A_2$ / X-bar factor | D236, D283 | 1,02 | ABERLINK átlaghatár. |
| $D_3$ / Lower range factor | D237 | 0 | ABERLINK alsó terjedelemhatár. |
| $D_4$ / Upper range factor | D238, D284 | 2,57 | ABERLINK felső terjedelemhatár. |
| Study spread multiplier | D239 | 6 | A tűrésarányhoz használt szélességi szorzó. |
| $d_2$ / Expected range factor | D240 | 1,693 | EMP újramérési szórás. |
| $d_3$ / Range SD factor | D241 | 0,8884 | Terjedelem szórásbecslése; nem a nagybetűs D3. |
| $H$ / EMP limit factor | D242, D282 | 2,38 | EMP operátorhatár. |
| $p,r,a$ / Parts, repetitions, appraisers | D243–245 | 10, 3, 3 | Rögzített vizsgálati terv. |
| Control limit method | D281 | ABERLINK | ABERLINK / 3 sigma mód. |
| Min. outside X̄ fraction | D285 | 50% | Darabmegkülönböztetés küszöbe. |
| ndc factor | D286 | 1,41 | Nyers ndc szorzó. |
| TW override | F288-tól | üres | Jellemzőnként jóváhagyott pozitív szélesség. |
| Instrument resolution | F320-tól | üres | Jellemzőnként pozitív műszerfelbontás. |
| Possible error factor | D323 | 1,34 | EMP lehetséges hiba tényezője. |
| Independent sample SD | F324-tól | üres | Jellemzőnként független termékminta szórása. |
| Target Cpk | `GRAPHIQUES MSA!B2` / `Characteristic chart!B8` | 1,67 | Csak a megfelelő konfigurálható változatokban. |

A beállítható állandókat csak indokolt, dokumentált módszer szerint változtasd meg. A 10 × 3 × 3 mérési terv nem válik másik érvényes tervvé attól, hogy átírod a darabszámot vagy ismétlésszámot a munkalapon. Új R&R importnál az opcionális jellemzőbemenetek törlődnek; szükség esetén add meg őket újra.

## 10. Gyakorlati értelmezés és számpélda

| Jelenség | Mit vizsgálj? |
| --- | --- |
| Cp magas, Cpk alacsony vagy negatív | Cpl/Cpu és a folyamat központosítása. |
| EV domináns | Műszer, befogás, környezet, újramérési módszer. |
| AV magas, relatív bias jelzés | Operátorok közti beállítási és munkamódszerbeli eltérés. |
| Magas GRR/tűrés | Specifikáció és a mérési zaj nagysága a termékkövetelményhez képest. |
| Alacsony GRR/tűrés, magas GRR/study | Darabminta szélessége, PV, ndc, DR és SICC. |
| ndc alacsony, DR/SICC kedvezőtlen | Felbontás, ismételhetőség, reprezentatív darabválasztás. |
| R UCL feletti pont | Az adott operátor, darab, mérési kör és a forrásadat. |
| Minden érték azonos | Ellenőrizd a felbontást, adatforrást és mintaválasztást; a 0% nem bizonyít alkalmasságot. |
| Magas összevont R&R Cpk, rossz GRR/study | Ne tekintsd gyártási képességi bizonyítéknak. |
| Alacsony gyártási Cpk/Ppk, megfelelő MSA | A folyamat változékonysága, központosítása és stabilitása. |

### 10.1. Példa a jelenlegi magyar 6σ R&R BASE első jellemzőjéből

A `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` F oszlopában a `Q101_1_R` jellemzőhöz 100 numerikus érték található. LSL = 16, USL = 24, TW = 8; az opcionális F288, F320 és F324 bemenetek üresek. A forrásban tárolt számokból külön újraszámolva, kerekítve:

| Mutató | Eredmény |
| --- | ---: |
| Főátlag / átlagterjedelem | 20,3676 / 0,33045 |
| EV / AV / PV | 0,19523 / 0,01775 / 0,00810 |
| GRR / TV | 0,19603 / 0,19620 |
| Legacy GRR/tűrés | 12,65% |
| MSA4 GRR/tűrés | 14,70% |
| MSA4 GRR/study | 99,91% |
| GRR contribution | 99,83% |
| Nyers ndc / egész ndc | 0,0583 / 1 |
| DR / SICC | 0,8838 / −0,1229 |
| 100 hely nyers átlaga / mintaszórása | 20,3629 / 0,14211 |
| Összevont Cpk-jellegű index a célváltozat képletével | 8,5311 |

A tűrésarány alapján felülvizsgálat szükséges, miközben a study arány és az ndc kifejezetten gyenge darabmegkülönböztetést jelez. A magas összevont képességi mutató ezt nem cáfolja. A számok a BASE-ban tárolt példaadatokból származnak; fizikai eredetük és mérési körülményeik nem igazoltak. Ez számítási példa, nem mérőrendszer-jóváhagyás.

## 11. Matematikai jelölések – EN / HU

| Jel | English | Magyar |
| --- | --- | --- |
| $x_i$ | Individual measurement | Egyedi mérés. |
| $\bar x,\bar X$ | Sample / subgroup mean | Minta- / alcsoportátlag. |
| $\bar{\bar X}$ | Grand mean | Főátlag. |
| $\mu$ | Population mean | Sokasági átlag. |
| $s,\sigma$ | Sample / population standard deviation | Minta- / sokasági szórás; σ becslést is jelölhet. |
| $s^2,\sigma^2$ | Variance | Variancia, négyzetes egységben. |
| $n,N$ | Sample size / nominal value | Mintaszám vagy névleges érték; N itt a névleges érték. |
| $p,r,a,P$ | Parts, repetitions, appraisers, readings per part | Darabszám, ismétlésszám, operátorszám, darabonkénti mérés. |
| $R,\bar R,R_p$ | Range / average range / range of part means | Terjedelem, átlagterjedelem, darabátlagok terjedelme. |
| $X_{\mathrm{diff}}$ | Range of appraiser means | Operátorátlagok terjedelme. |
| $K_1,K_2,K_3,A_2,D_3,D_4,d_2,d_3,H$ | Method constants | Módszerállandók; lásd 9. fejezet. |
| $\sigma_e,V_e$ | Retest SD / variance | Újramérési szórás / variancia. |
| $S_m$ | SD of part means | Darabátlagok szórása. |
| $V_{obs},V_{true}$ | Observed / estimated true product variance | Megfigyelt és becsült valódi termékvariancia. |
| $q$ | Instrument resolution | Felbontás. |
| $d$ | Distance to nearest specification | Előjeles távolság a közelebbi tűréshatártól. |
| $T$ | Target Cpk | Képességi célérték. |
| $s_{allowed}$ | Allowed standard deviation | Célhoz megengedett szórás. |
| $L_{obs},U_{obs}$ | Observed lower / upper limit | A megfigyelt adatokból képzett alsó és felső sávhatár. |
| $L_{target},U_{target}$ | Target lower / upper limit | A célból számított alsó és felső sávhatár. |
| $k$ | Multiplier | Általános szorzó. |
| SE | Standard Error | Az átlag vagy átlagterjedelem standard hibája. |
| $\lfloor x\rfloor$, `INT` | Floor | Lefelé kerekítés egészre. |
| $\sqrt{x}$ | Square root | Négyzetgyök. |

Az indexek és arányok dimenzió nélküliek. Az átlag, szórás, terjedelem, minőségi tartalék és a variációkomponensek a mérési egységben értendők; a variancia annak négyzetében.

## 12. Fájlok, import és audit

| Rövidítés | English | Magyar / szerep |
| --- | --- | --- |
| DCL | Measurement log | Mérési napló; a betűszó eredeti feloldása nincs dokumentálva. |
| FCT | Functional Test | Funkcionális teszt. |
| LED | Light-Emitting Diode | Fénykibocsátó dióda. |
| CIE | Commission Internationale de l’Éclairage / International Commission on Illumination | Nemzetközi Világítástechnikai Bizottság; xy színkoordináták. |
| ID | Identifier | Termék, eszköz vagy más objektum azonosítója. |
| GEREMI | Legacy identifier label | Megőrzött VALEO mező; a betűszó feloldása nincs igazolva. |
| EN / HU | English / Hungarian | Angol / magyar. |
| A4 | A4 paper size | 210 × 297 mm papírméret. |
| BASE | Base template | A generátor kiinduló, még nem átméretezett sablonja. |
| HVCH | Wide exporthoz kapcsolódó forrásmegjelölés | Vízszintes mérési export, lásd a wide útmutatót. |
| ICT | In-Circuit Test | Áramköri vizsgálat. |
| MSA | Measurement System Analysis | Mérőrendszer-elemzés. |
| EMP | Evaluation of the Measurement Process | Mérési folyamat értékelése. |
| QS-9000 / QS9000 | QS-9000 Quality System Requirements | Korábbi autóipari követelményrendszer; legacy lapnév. |
| VALEO | Legacy report label | Régi részletező riportlap megnevezése. |
| CAPA | Legacy capability sheet label | Itt képességvizsgálati munkalapnév, nem Corrective and Preventive Action. |
| XLS / XLSX | Excel workbook | Régi bináris / XML-alapú munkafüzet. |
| CSV / TXT | Comma-Separated Values / Text file | Elválasztójeles / egyszerű szöveges fájl. |
| JSON | JavaScript Object Notation | Strukturált konfiguráció. |
| EXE | Executable | Windows alatt futtatható program. |
| NAS | Network-Attached Storage | Hálózati adattároló. |
| UTF-8 / BOM | Unicode Transformation Format / Byte Order Mark | Szövegkódolás / kódolási jelölés. |
| XML / OOXML | Extensible Markup Language / Office Open XML | Jelölőnyelv / Office-fájlformátum. |
| SHA-256 | Secure Hash Algorithm, 256-bit | Digitális fájllenyomat, egyezőség ellenőrzéséhez. |
| regex | Regular Expression | Szövegminta-illesztés. |
| N/A / #N/A | Not Applicable / Not Available | Nem értelmezhető vagy nem elérhető adat. |
| NaN | Not a Number | Nem numerikus adat; nem nulla. |
| NOM_NOM | Nominal placeholder | Névleges mező külön kezelt helykitöltője. |
| PASS / FAIL | Pass / Fail | Megfelel / nem felel meg az adott követelmény szerint. |
| CAPABLE / REVIEW REQUIRED / NOT CAPABLE | Capability assessment | Alkalmas / felülvizsgálandó / nem alkalmas. |
| seed | Random seed | Véletlen generálás reprodukálható kezdőértéke. |
| SYNTHETIC TEST ONLY | Synthetic test only | Kizárólag szoftverteszt céljára. |

### 12.1. Import- és auditstátuszok

| Státusz | Mit jelent? |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Nem numerikus mérési jellemzőként besorolt adat. |
| `INCLUDED_RAW_ONLY` | Felhasználói döntéssel csak nyersen megtartott jellemző. |
| `SKIPPED_BY_REVIEW` | Kihagyott jellemző, eredeti helye megmarad. |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányos vagy nem numerikus mérési adat. |
| `REVIEW_LIMITS` | A specifikáció ellenőrzést igényel. |
| `ZERO_WIDTH` | Nulla szélességű tűrés; a Cpk auditállapotában külön szerepelhet, az R&R limitnaplóban ellenőrizendő. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Numerikus mérés, nincs érvényes kétoldali tűrés; az MSA tűréstől független része ettől még értelmezhető lehet. |
| `INSUFFICIENT_OR_CONSTANT` | Nem elegendő adat vagy állandó minta a Cpk-hoz. |
| `NO_NUMERIC_SPEC` | Nincs használható numerikus specifikáció. |
| `NUMERIC_CANDIDATE` | Feldolgozható adat, nem jóváhagyás. |

Eltérő névleges érték, eltérő nyers határok vagy hibás specifikáció esetén a két generátor interaktív felülvizsgálatot kínál az egyébként szerkezetileg egyező jellemzőknél. Az `I` vagy `Y` csak nyers adatként tartja meg, az `S` vagy Enter kihagyja, az `N` leállítja a futást. Nem kever össze eltérő specifikációkat, és nem választ önkényes közös határt. A `--characteristic-mismatch ask|include|skip` kapcsoló az alapértelmezett vagy automatikus döntést adja meg. A `--ignore-gravir-identifier` a felismert GRAVIR-azonosítókat külön kezeli, nem általános eltérésfelülírás.

A nulla szélességű numerikus tűrést alapesetben mindkét generátor megtartja és naplózza; a nem értelmezhető tűrésalapú mutatókat nem szabad alkalmasságként értelmezni. A `--strict-limits` szigorú ellenőrzést kér. A `--accept-inferred` nem engedély az eltérő specifikációk összevonására. A szerkezeti hibák (eltérő sorrend vagy rekordmennyiség) és az egymással ellentmondó egységek kezelése továbbra is védett.

Az R&R hiányos vizsgálatához a `--allow-incomplete` kapcsolóval és rögzített `01.dcl`–`10.dcl` fájlhelyekkel a hiányzó pozíciók megőrizhetők; hiányos, nem egyértelműen azonosítható régi fájlneveknél ne feltételezd a helyes darabsorrendet. Az alapmérések (`core_status`) és a kiegészítő mérések (`supplementary_status`) teljessége külön ellenőrzés.

| Ellenőrző fájl | Mire való? |
| --- | --- |
| `cpk_sources.csv`, `rr_sources.csv` | Forrásfájlok és mérési helyek visszakövetése. |
| `cpk_dcl_filter_audit.csv` | Cpk-ban elfogadott és kizárt DCL-fájlok. |
| `cpk_limit_audit.csv`, `rr_limit_audit.csv` | Nyers határok, számított specifikáció és értelmezési jelzés. |
| `cpk_mismatch_audit.csv`, `rr_mismatch_audit.csv` | Eltérő adatok, eredeti nyers értékek és felhasználói döntések. |
| `cpk_characteristic_audit.csv`, `rr_characteristic_audit.csv` | Jellemzők besorolása, teljessége, státusza. |
| `rr_gravir_audit.csv` | Külön GRAVIR napló, ha a megfelelő kapcsoló aktív. |
| `merged.txt`, `limits.txt` | Az importált nyers adatok és határok ellenőrzése. |
| `output_multi_col.txt` | R&R körönkénti nyers segédfájl. |

### 12.2. A mérési audit és a szimuláció nem ugyanaz, mint a valós mérés

A `cpk_measurement_audit.py` és `rr_measurement_audit.py` az ellenőrző számításokhoz külön `_SYNTHETIC_TEST_ONLY.xlsx` nevű másolatot készíthetnek. Az eredeti riportot nem módosítják. A másolatban az audit megjegyzései, eredményei és szimulált mérései kizárólag a `SYNTHETIC TEST AUDIT` lapon szerepelnek; a főlapok nyers értékei, képletei, cellajegyzetei és grafikonjai megmaradnak. Az audit célszáma nem azonos a valódi riport képességi eredményével. Szimulált adatok nem használhatók termékfelszabadításra, vevői mérési bizonyítékként vagy a valós eredmény helyett.

## 13. Ellenőrzés és korlátok

A dokumentáció az aktuálisan elérhető repository-forrásokra, az előzőleg frissített generátorokra és a hét átadott XLSX sablon statikus szerkezetére támaszkodik. A 10.1. pont számpéldáját a magyar 6σ BASE aktuális numerikus értékeiből külön ellenőriztük. A képletek védelmét és méretezését a generált munkafüzetben kell ellenőrizni, nem csak a BASE fájlban.

A négy R&R BASE munkafüzetben továbbra is találhatók régi, hibás `#REF!` hivatkozásokat tartalmazó definiált nevek (55 névből 54). Ez nem jelenti automatikusan, hogy a használt számítás hibás, de az Excel Névkezelőjében és az érintett funkcióknál ellenőrizendő. A legacy VALEO fejléc és a recap termék-, eszköz- és dátummezőinek megfeleltetését nyomtatás előtt szintén nézd át. A belső munkalapneveket, a `CpkSource` táblát és a választócellákat ne nevezd át önkényesen.

Ez a dokumentációs módosítás nem javítja át a BASE fájlokat, nem helyettesíti a Microsoft Excel újraszámolását, a nagy riportok futtatási és nyomtatási próbáját, vagy a mérőrendszer hivatalos validálását. A távoli `templates.zip` ellenőrzése nem része ennek a módosításnak.

Kapcsolódó források: [Cpk generátor](cpkmain.py), [R&R generátor](rrmain.py), [dinamikus elrendezés](rr_layout.py), [tűréspolitika](tolerance_policy.py), [tűréskonfiguráció](tolerance_config.json), [Cpk audit](cpk_measurement_audit.py), [R&R audit](rr_measurement_audit.py).

---

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md)

# Rövidítések, számított mutatók és értelmezés – EN / HU

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Kézikönyv](MANUAL.md)

Az Ezmiez kétnyelvű műszaki szótára. Az angol megnevezéseket a magyar értelmezés, a használt képlet és a munkafüzetbeli hely egészíti ki. A cellahivatkozások az első jellemzőre vonatkoznak, ha másként nem jelezzük. A dokumentum a frissített generátorokkal, a hét Excel BASE fájllal és a mutatónkénti R&R audittal együtt értendő.

## 1. Melyik vizsgálat mire való?

| Vizsgálat | A vizsgálat célja | Korlát |
| --- | --- | --- |
| Cpk / Ppk | Folyamatközpontosítás és ingadozás a termékspecifikációhoz képest | Nem választja külön a mérési zajt |
| Legacy VALEO / QS9000 | A korábbi 5,15σ mérőrendszer-mutatók megőrzése | Nem modern 6σ arány |
| MSA4 Average & Range | Az ismételhetőség, reprodukálhatóság és darabvariáció becslése | Nem ANOVA-interakcióvizsgálat |
| EMP | A darabok elkülöníthetőségének és operátorok viselkedésének diagnosztikája | Nem etalonhoz viszonyított kalibrálás |
| R&R target Cpk | A kívánt képességhez tartozó szórás és grafikus célsáv | Az ismételt R&R adatok nem független gyártási minták |

A gyártási képességhez reprezentatív folyamatminta szükséges. A keresztezett R&R esetén azonos darabok ismételt mérése a cél. A két adatállományt elkülönítve kell kezelni.

### 1.1. Érintett sablonok

| BASE fájl | Típus |
| --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | Cpk, fix 1,67-es minősítési küszöb, mért 6σ sáv |
| `base_Cpk_configurable_target_EN.xlsx` | Cpk, beállítható cél |
| `base_Cpk_configurable_target_HU.xlsx` | Magyar Cpk, beállítható cél |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | R&R, 6σ nyers sáv |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | Magyar R&R, 6σ nyers sáv |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | R&R, beállítható cél |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | Magyar R&R, beállítható cél |

| Munkalap | Szerep |
| --- | --- |
| `trial5` | Cpk kiinduló adatlap (riportban terméknév szerinti lap) |
| `Characteristic chart` | Cpk kiválasztott jellemző és grafikon |
| `FICHIER DE MESU` | R&R mérési mátrix, modern eredmények és paraméterek |
| `CAPA VALEO` | Legacy részletező blokkok, 40 sor/jellemző |
| `CAPA QS9000` | Legacy komponensek és arányok, 20 sor/jellemző |
| `RECAPITULAT` | Legacy összesítés, egy sor/jellemző |
| `GRAPHIQUES MSA` | A választott R&R jellemző grafikonjai és eredményei |
| `RR NONMEASUREMENT` | Szükség esetén a nem mérési vagy nyersen megőrzött adatok |
| `SYNTHETIC TEST AUDIT` | Elkülönített Cpk tesztmásolat auditlapja, nem éles adatlap |

A Cpk generátor 1000 jellemző és 200 minta kezelésére méretezi az adatlapot. Az R&R BASE 50 előkészített jellemzőhelyből indul (F:BC); a riport mérete a jellemzőszámhoz igazodik. Az Excel oszlopkorlátja alapján az R&R elméleti felső határa 16 379 jellemző. Ez nem igazolt gyakorlati teljesítményhatár. A natív feltételes formázás rövidebb tartományai mindkét riporttípusnál 1000 jellemzőre vannak előre beállítva; a generátor nem változtatja meg őket (lásd 8.1).

### 1.2. Mérési terv

R&R: 10 darab × 3 operátor × 3 ismétlés = 90 alapmérés. Darabonként kilenc mérés készül. A plusz tíz hely nem része az MSA4 és EMP alapszámításainak.

| `FICHIER DE MESU` sorai | Tartalom |
| --- | --- |
| 1–4 | Jellemzőnév, LSL, USL, egység |
| 5–34 | A operátor, három tízes mérési kör |
| 35–64 | B operátor, három tízes mérési kör |
| 65–94 | C operátor, három tízes mérési kör |
| 95–104 | EXTRA, kiegészítő nyers mérési helyek |
| 288 / 320 / 324 | Opcionális TW, felbontás, független termékszórás |

A `COMPLETE` / `TELJES` numerikus teljességet jelent. Az azonos fizikai darabok helyes sorrendjét külön kell biztosítani. Az audit a képletből származó mérési bemenetet nem tekinti eredeti megfigyelésnek.

## 2. Tűrések, folyamatképesség és szórás

| Jel | English | Magyar |
| --- | --- | --- |
| ATH / LSL | Lower Specification Limit | Alsó terméktűréshatár |
| FTH / USL | Upper Specification Limit | Felső terméktűréshatár |
| TW | Tolerance Width | Tűrésmező szélessége |
| N / Nominal | Nominal Value | Névleges érték |
| CL | Center Line | Középvonal |
| LCL / UCL | Lower / Upper Control Limit | Alsó / felső statisztikai szabályozási határ |
| SPC | Statistical Process Control | Statisztikai folyamatszabályozás |
| MR | Moving Range | Egymást követő értékek mozgó terjedelme |
| SD | Standard Deviation | Szórás |
| MIN / MAX / R | Minimum / Maximum / Range | Minimum / maximum / terjedelem |

A pozitív kétoldali tűrés szélessége $TW=USL-LSL$. A DCL-ben található nyers `LCL` és `UCL` mezők specifikációs bemenetek, nem automatikusan statisztikai határok. A [tolerance_policy.py](tolerance_policy.py) és [tolerance_config.json](tolerance_config.json) szabályozza értelmezésüket. Relatív tűrés esetén, a százalékos eltérésekkel:

$$LSL=N-|N|t_L/100,\qquad USL=N+|N|t_U/100$$

Abszolút módban a nyers értékek közvetlenül határok. A relatív `-1` hiányjelző, de abszolút módban negatív határ is érvényes lehet. Egyoldali, hiányzó és nulla szélességű tűrést meg kell különböztetni. A név- és indexalapú felülírásokat, az optikai jellemzőket és a `nom_nom` esetet a [Cpk útmutató](README_CPK.md) részletezi.

### 2.1. Cpk és Ppk

$$\bar{x}=\frac{1}{n}\sum_{i=1}^{n} x_i,\qquad s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}$$

| Mutató | English / magyar | Számítás |
| --- | --- | --- |
| Cp | Process Capability Index / potenciális képesség | $(USL-LSL)/(6s)$ |
| Cpl | Lower Process Capability Index / alsó oldali képesség | $(\bar{x}-LSL)/(3s)$ |
| Cpu | Upper Process Capability Index / felső oldali képesség | $(USL-\bar{x})/(3s)$ |
| Cpk | Process Capability Index / központosítást figyelembe vevő képesség | $\min(C_{pl},C_{pu})$, érvényes oldalakból |
| Pp / Ppk | Process Performance Indices / folyamatteljesítmény | Azonos hányadosok a teljes mintaszórással |
| CQU / CQ_U | Upper Quality Capacity / felső minőségi tartalék | $USL-\bar{x}-3s$ |
| CQL / CQ_L | Lower Quality Capacity / alsó minőségi tartalék | $\bar{x}-3s-LSL$ |
| CQ | Quality Capacity / minőségi tartalék | $\min(CQ_U,CQ_L)$, értelmezési segédmutató |

A riport a teljes mintaszórást (`STDEV`) használja, ezért a felirat ellenére a képesség Pp/Ppk jellegű. A klasszikus Cp/Cpk a folyamaton belüli szórás becslését igényli. Egyoldali specifikációból csak a megfelelő oldali index számítható. Nulla szórás vagy érvénytelen specifikáció esetén nem szabad mesterségesen kedvező mutatót képezni. A negatív képességérték információ: az átlag kívül esik egy érvényes határon. Nem szabad nullára csonkolni.

| Cpk adatlap, 5. sortól | Tartalom |
| --- | --- |
| A:E | Jellemző, Cpk, Cp, Cpl, Cpu |
| F:J | Átlag, szórás, maximum, minimum, terjedelem |
| K:L | Számított LSL, USL |
| M:O | Importált névleges mező és nyers határok |
| Q:HH | 200 mintahely |
| `Characteristic chart!B3` | Jellemzőválasztó |
| `Characteristic chart!B8` | Cél-Cpk a konfigurálható változatokban |

A mért $\bar{x}\pm3s$ sáv leíró statisztika, önmagában nem igazol stabil folyamatot vagy garantált kihozatalt.

## 3. Legacy R&R – VALEO és QS9000 (5,15σ)

A legacy komponensek szélességi becslések. Az MSA4 megfelelő komponensei egyszórásnyi becslések; a két számsor ezért nem közvetlenül helyettesíthető egymással. A 30 operátor–darab terjedelem átlagát $\bar R$, az operátorátlagok terjedelmét $X_{diff}$, a tíz darabátlag terjedelmét $R_p$ jelöli.

| Komponens | Legacy összefüggés | `CAPA QS9000`, első blokk | % tűrés |
| --- | --- | --- | --- |
| EV | $3{,}05\bar R$ | E4 | I3 |
| AV | $\sqrt{\max(0,(2{,}70X_{diff})^2-EV^2/30)}$ | E6 | I5 |
| GRR | $\sqrt{EV^2+AV^2}$ | E8 | I7 |
| PV | $1{,}62R_p$ | E10 | I9 |
| TV | $\sqrt{GRR^2+PV^2}$ | E12 | – |
| TW | $USL-LSL$ | I12 | – |

A legacy százalék $100\cdot C/TW$, ahol $C$ a már szélességként becsült komponens; újabb 5,15 vagy 6 szorzó nem alkalmazandó.

| `CAPA VALEO`, első blokk | Jelentés |
| --- | --- |
| H6:H9 | Egység, USL, LSL, TW |
| D13:M15, D18:M20, D23:M25 | Három operátor nyers értékei |
| N13:N15, N18:N20, N23:N25 | Körátlagok (`AVERAGEA`) |
| O13:O15, O18:O20, O23:O25 | Körszórások (`STDEVPA`) |
| D16:M16, D21:M21, D26:M26 | Ismétlési terjedelmek |
| D17:M17, D22:M22, D27:M27 | Alcsoportátlagok |
| B17, B22, B27 / N17, N22, N27 | Átlagterjedelmek / operátorátlagok |
| O17, O22, O27 | Körszórások átlaga |
| D28 / N28 | Átlagterjedelem / főátlag |
| N31, N32, N30 | Szélső darabátlagok és terjedelmük |
| D32 / D29 / N29 | Operátorátlagok különbsége / EV / AV |
| D30 / F30 | R&R tűrésarány / minősítés |

A `RECAPITULAT` 8. sorától K a legacy R&R aránya, L a minősítés, M a jellemzősorszám. A generátor `guard_legacy_results()` függvénye képletekkel akadályozza meg a hiányos, állandó vagy érvénytelen kétoldali tűréssel rendelkező vizsgálatok legacy tűrésarányának félrevezető megjelenítését. Ez nem feltételes formázás. A tűréstől független számításokat saját feltételeik szerint kell értékelni.

## 4. MSA4 – Average & Range (6σ)

MSA = Measurement System Analysis (mérőrendszer-elemzés); R&R = Repeatability and Reproducibility (ismételhetőség és reprodukálhatóság); GRR = Gage R&R; ANOVA = Analysis of Variance (varianciaanalízis). Az alkalmazott átlag–terjedelem eljárás nem becsli külön az operátor–darab kölcsönhatást.

### 4.1. Bemenetek és statisztikák

| English / jel | Magyar | Adatlap / grafikonlap |
| --- | --- | --- |
| Characteristic | Jellemző | F111 / B7 |
| Numeric count | Alapmérések száma | F112 / B8 |
| Study completeness | Teljesség | F113 / B9 |
| LSL / USL / TW | Tűrésbemenetek | F114–116 / B10–12 |
| Grand mean, $\bar{\bar X}$ | Főátlag | F117 / B13 |
| Average range, $\bar R$ | Átlagterjedelem | F118 / B14 |
| Appraiser means | Operátorátlagok | F119–121 / B15–17 |
| Appraiser average ranges | Operátor-átlagterjedelmek | F122–124 / B18–20 |
| $X_{diff}$ | Operátorátlagok terjedelme | F125 / B21 |
| $R_p$ | Darabátlagok terjedelme | F126 / B22 |
| Subgroup means | 30 alcsoportátlag | F160–189 / B63:B92, B96:D105 |
| Subgroup ranges | 30 alcsoportterjedelem | F191–220 / F63:F92 |
| Part means | 10 darabátlag | F222–231 / – |

### 4.2. Variációkomponensek

| Jel | English / magyar | Szórásbecslés | Adatlap / grafikonlap |
| --- | --- | --- | --- |
| EV | Equipment Variation / ismételhetőség | $K_1\bar R$ | F127 / B23 |
| AV | Appraiser Variation / reprodukálhatóság | $\sqrt{\max(0,(K_2X_{diff})^2-EV^2/30)}$ | F128 / B24 |
| GRR | Gage Repeatability and Reproducibility / együttes mérőrendszer-variáció | $\sqrt{EV^2+AV^2}$ | F129 / B25 |
| PV | Part Variation / darabvariáció | $K_3R_p$ | F130 / B26 |
| TV | Total Variation / teljes vizsgálati variáció | $\sqrt{GRR^2+PV^2}$ | F131 / B27 |

Az EV a megismételt mérés szórását, az AV az operátorok közti szóráskomponenst közelíti. A PV a kiválasztott darabok különbségétől függ. A TV komponensekből számított érték, nem a 100 hely közvetlen mintaszórása. Az AV gyök alatti negatív becslését a képlet nullára korlátozza; ez nem bizonyít teljes operátoregyezést.

### 4.3. A háromféle százalék

| Komponens | % Study Variation | % Tolerance | % Contribution |
| --- | --- | --- | --- |
| EV | F132 / B28 | F136 / B32 | F140 / B36 |
| AV | F133 / B29 | F137 / B33 | F141 / B37 |
| GRR | F134 / B30 | F138 / B34 | F142 / B38 |
| PV | F135 / B31 | F139 / B35 | F143 / B39 |

$$\%C_{study}=100\frac{C}{TV},\quad \%C_{tolerance}=100\frac{6C}{TW},\quad \%C_{contribution}=100\frac{C^2}{TV^2}$$

A 6-os szorzó a D239 alapbeállítása. A study a vizsgálati szóráshoz, a tolerance a specifikációs szélességhez, a contribution a varianciához viszonyít. Az Excelben százalékformátumú hányadosok szerepelnek (0,1 = 10%); az audit százalékpontokban közli a százalékértékeket (10 = 10%). A contribution esetén EV + AV = GRR, valamint GRR + PV = 100%. A study arányok összeadása nem ad ilyen eredményt. Kis darabvariáció mellett alacsony tűrésarány és magas study arány együtt is előfordulhat.

### 4.4. ndc és döntési küszöbök

Az **ndc / NDC** (Number of Distinct Categories) az elkülöníthető darabkategóriák becslése:

$$ndc_{raw}=k_{ndc}\frac{PV}{GRR},\qquad ndc=\max(1,\lfloor ndc_{raw}\rfloor)$$

A D286 alapértéke 1,41. A nyers érték F307/B253, az egész érték F144/B40. A pozitív GRR szükséges a véges eredményhez. Az audit alapkövetelménye ndc ≥ 5.

| Értelmezhető GRR-arány | Excel-minősítés |
| --- | --- |
| < 10% | CAPABLE / ALKALMAS |
| ≥ 10% és < 30% | REVIEW REQUIRED / FELÜLVIZSGÁLANDÓ |
| ≥ 30% | NOT CAPABLE / NEM ALKALMAS |

A sablon külön minősíti a tűrésarányt (F145/B41) és a study arányt (F158/B54). A nulla TV esetén `NO VARIATION` / `NINCS VARIÁCIÓ` külön állapot; a study és contribution ilyenkor nem értelmezhető. A nulla tűrésarány nem automatikus elfogadás. Az audit alapértelmezett < 10%-os kritériuma szigorúbb lehet, mint a sablon köztes kategóriája; a programkapcsoló nem írja át az Excel képleteit vagy színeit.

## 5. X̄/R statisztikai határok

X-bar and Range Chart = átlag- és terjedelemkártya. R&R-ben a határon túli alcsoportátlagok megfelelő darabmegkülönböztetésre is utalhatnak. A terjedelem határátlépése az ismétlési kör vizsgálatát indokolja. Ezek nem terméktűrések.

A `FICHIER DE MESU!D281` választható értékei az új sablonokban `A2/D3/D4` és `3 sigma`; az első az alapérték. A korábbi elnevezést használó riportokat az audit kompatibilitási okból továbbra is beolvassa. Az elnevezés módosítása nem cserélte le a módszer képleteit vagy konstansait.

| Határ | Adatlap / grafikonlap | A2/D3/D4 | 3 sigma |
| --- | --- | --- | --- |
| X̄ UCL | F146 / B42 | $\bar{\bar X}+A_2\bar R$ | $\bar{\bar X}+3EV/\sqrt{3}$ |
| X̄ LCL | F147 / B43 | $\bar{\bar X}-A_2\bar R$ | $\bar{\bar X}-3EV/\sqrt{3}$ |
| R UCL | F148 / B44 | $D_4\bar R$ | $\bar R+3d_3EV$ |
| R LCL | F149 / B45 | $D_3\bar R=0$ | $\max(0,\bar R-3d_3EV)$ |

| Mutató | Hely | Alapértelmezett audit |
| --- | --- | --- |
| Means outside Xbar limits | F150–151 / B46–47 | Legalább D285, alapból 50% (15/30) |
| Ranges above UCL | F152 / B48 | 0 |
| Ranges below LCL | Auditban külön származtatott számláló | 0 |
| Core readings outside specification | F153 / B49 | 0, érvényes határ esetén |
| Part discrimination | F306 / B252 | D285 szerinti megfelelő arány |

A határral egyező érték nem számít határátlépésnek. A 90 alapmérés tűrésen kívüli száma nem azonos a hibás fizikai darabok számával vagy a gyártási selejtaránnyal.

## 6. EMP – Evaluation of the Measurement Process

Az EMP a mérési folyamat értékelése; a sablonban a 90 alapmérésre épül.

### 6.1. Újramérés és operátorhatárok

| Jel | English / magyar | Képlet | Adatlap / grafikonlap |
| --- | --- | --- | --- |
| $\sigma_e$ | Retest SD / újramérési szórás | $\bar R/d_2$ | F290 / B236 |
| $V_e$ | Retest variance / újramérési variancia | $\sigma_e^2$ | F291 / B237 |
| $SE_{op}$ | SE of appraiser mean / operátorátlag standard hibája | $\sigma_e/\sqrt{30}$ | F292 / B238 |
| $SD_R$ | SD of range / terjedelem szórása | $d_3\sigma_e$ | F293 / B239 |
| $SE_{\bar R,op}$ | SE of average range / átlagterjedelem standard hibája | $d_3\sigma_e/\sqrt{10}$ | F294 / B240 |

Operátorátlag-határok (F154–155/B50–51): $\bar{\bar X}\pm H\sigma_e/\sqrt{30}$. Operátor-átlagterjedelem felső határa (F156/B52) $\bar R+Hd_3\sigma_e/\sqrt{10}$, alsó határa (F157/B53) $\max(0,\bar R-Hd_3\sigma_e/\sqrt{10})$. H alapból 2,38; a D281 mód vagy a cél-Cpk megváltoztatása nem módosítja ezt az állandót.

### 6.2. Termékvariancia, DR és SICC

| Jel | English / magyar | Adatlap / grafikonlap |
| --- | --- | --- |
| $S_m$ | SD of part means / darabátlagok mintaszórása | F295 / B241 |
| $S_m^2$ | Variance of part means / darabátlagok varianciája | F296 / B242 |
| $P$ | Readings per part / mérés darabonként (9) | F312 / B258 |
| $(P-1)/P$ | Variance correction / varianciakorrekció (8/9) | F297 / B243 |
| $V_{obs,alt}$ | Alternative observed product variance / alternatív megfigyelt variancia | F298 |
| $V_{obs}$ | Observed product variance used / felhasznált megfigyelt variancia | F325 / B244 |
| $V_{true}$ | Estimated true product variance / becsült valódi darabvariancia | F299 / B245 |
| DR | Discrimination Ratio / megkülönböztetési arány | F300 / B246 |
| SICC | Classification correlation / osztályozási korrelációs mutató (sablon) | F301 / B247 |

$$V_{obs,alt}=S_m^2+\frac{8}{9}V_e$$

Ha az F324 pozitív független termékminta-szórást tartalmaz, akkor $V_{obs}$ ennek a négyzete; máskülönben $V_{obs,alt}$. A választott forrás F326/B235. A független termékmintának a mérési folyamattal és egységgel összevethetőnek kell lennie.

$$V_{true}=\max(0,V_{obs}-V_e)$$
$$DR=\sqrt{\max(0,2V_{obs}/V_e-1)},\qquad SICC=1-V_e/V_{obs}$$

A DR pozitív $V_e$, a SICC pozitív $V_{obs}$ esetén definiált. A nagyobb DR és az 1-hez közelítő SICC általában jobb megkülönböztetést jelez. A negatív SICC megmarad, nem negatív fizikai varianciát jelent. Ez nem Pearson-korreláció, és a sablon nem végez automatikus EMP I–IV osztályba sorolást. Az audit DR/SICC küszöbei opcionálisak; alapból diagnosztikaként szerepelnek, az értelmezhetetlenség, negatív SICC vagy csonkolt DR-becslés külön jelzés lehet. A független szórás megadása nem módosítja az MSA4 komponenseket.

### 6.3. Operátorjelzések és relatív bias

| English | Adatlap / grafikonlap | Jelentés |
| --- | --- | --- |
| Appraiser means outside EMP limits | F302 / B248 | Határon túli operátorátlagok száma |
| Appraiser average ranges outside EMP limits | F303 / B249 | Határon túli átlagterjedelmek száma |
| Relative operator bias | F304 / B250 | Relatív szinteltérés jelzése |
| Operator repeatability assessment | F305 / B251 | 0: nincs jelzés; 1: újraoktatás; 2–3: instabil |
| Part discrimination | F306 / B252 | Elkülöníthetőség D285 alapján |
| Operator offsets | F308–310 / B254–256 | Operátorátlag mínusz főátlag |
| Existing spec failures | F311 / B257 | Tűrésen kívüli alapmérések száma |

A relatív bias az operátorok egymáshoz viszonyított eltérése. A közös szisztematikus hibát nem mutatja ki. Abszolút bias, linearitás, hosszú távú stabilitás, mérési bizonytalanság és visszavezethetőség vizsgálata külön feladat.

### 6.4. Felbontás és döntési lépésköz

| Jel | English / magyar | Hely |
| --- | --- | --- |
| $q$ | Instrument resolution / műszerfelbontás | F320 |
| $e_{possible}$ | Possible error / lehetséges hiba | F321 / B259 |
| $\Delta$ | Effective decision increment / effektív döntési lépésköz | F322 / B260 |

$$e_{possible}=1{,}34\sigma_e,\qquad \Delta=\max(q,e_{possible})$$

A döntési lépésközhöz pozitív felbontás szükséges. Az 1,34 tényező a sablon diagnosztikai paramétere, nem hitelesített bizonytalansági vagy garantált hibahatár.

## 7. A nyers elemzés és a cél-Cpk

A nyers elemzés a 100 helyen elérhető numerikus értékeket együttesen vizsgálja. A megfigyelt szórásban a mérőrendszer és a darabok ingadozása is jelen lehet.

| Mutató | Adatlap / grafikonlap |
| --- | --- |
| Imported count | F252 / B55 |
| Supplementary count | F253 / B60 |
| Nyers átlag ($m$) | F256 / B122 |
| Nyers mintaszórás ($s_{raw}$) | F257 / B123 |
| Nyers grafikon sávhatárai | F258–259 / B124–125 |
| Megfigyelt szórás szerinti külön sáv (célváltozat) | F274–275 |

A fix 6σ nyers grafikon $m\pm3s_{raw}$ sávot ábrázol. Nem időrendi Individuals/MR kártya.

### 7.1. Konfigurálható változatok

Cpk esetén a `Characteristic chart!B8`, R&R esetén a `GRAPHIQUES MSA!B2` a célérték (1,67 alapból). R&R D264 a cél átvétele. Legyen T a pozitív cél-Cpk, $d(m)$ az átlagtól a közelebbi érvényes specifikációig tartó előjeles távolság. Kétoldali tűrésnél $d(m)=\min(m-LSL,USL-m)$, egyoldalinál a megfelelő oldal távolsága.

$$s_{allowed}=\frac{d(m)}{3T},\qquad \text{célsáv}=m\pm\frac{d(m)}{T}$$

A célszórás pozitív távolság esetén értelmezhető. A tényleges összevont index $d(m)/(3s_{raw})$, negatív is lehet.

| R&R mutató | Adatlap / grafikonlap |
| --- | --- |
| Cél-Cpk | D264 / B2, E122 |
| Megengedett nyers szórás | F265 / E123 |
| Nyers célsáv | F258–259 / B124–125 |
| Összevont nyers képesség | F266 / E124 |
| Célminősítés | F267 / E125 |
| Nyers célsávon túli értékek száma | F268 / E126 |
| Megengedett vizsgálati szórás | F269 |
| Alcsoportátlag célsáv ($\bar{\bar X}\pm3s_{allowed,study}/\sqrt{3}$) | F270–271 |
| Operátorátlag célsáv ($\bar{\bar X}\pm3s_{allowed,study}/\sqrt{30}$) | F272–273 |

A cél módosítása a megengedett sávot változtatja, nem a megfigyelt szórást, a tényleges képességindexet vagy az MSA4 és EMP variációkomponenseket. Az összevont R&R indexet nem szabad önálló gyártási képességigazolásként kezelni.

## 8. Grafikonok, színek és jelzések

A `GRAPHIQUES MSA!B3` választó az R:S segédtartomány és INDEX képletek segítségével jeleníti meg a jellemző adatait. A `NA()` szándékosan kihagyott pontot jelölhet; nem nullát.

| Grafikon | Segédadatok a grafikonlapon | Cél |
| --- | --- | --- |
| 1 – X̄ operátor/darab | A63:K92 | Darabok és átlaghatárok |
| 2 – R | A63:A92, F63:I92 | Ismételhetőség |
| 3 – Operátorok darabonként | A96:D105, J96:K105 | Operátormintázatok |
| 4 – EMP operátorátlag | A109:E111, J109:K111 | Szintkülönbségek vagy célátlag-sáv |
| 5 – EMP átlagterjedelem | A109:A111, F109:I111 | Operátoronkénti ismétlési ingadozás |
| 6 – Variációkomponensek | A115:C118 | EV, AV, GRR, PV study/tolerance; contribution külön D115:D118 és B36:B39 |
| 7 – Nyers grafikon | A128:G227 | 100 mérési hely, termékhatárok és sáv |
| 8–9 – EMP statisztikai grafikonok | A263:I265 | Cél-Cpk-tól független határok |
| 10 – Statisztikai X̄ | A271:E300 | A konfigurálható sablon külön statisztikai átlagkártyája |

A két fix R&R BASE 9, a két konfigurálható BASE 10 grafikont tartalmaz. Termékspecifikáció, statisztikai határ és célból képzett sáv három külön fogalom.

### 8.1. Feltételes színezés – kizárólag Excel

A **feltételes formázás (Conditional Formatting / CF)** szabályai, alkalmazási tartományai, képletei, színei, prioritásai és leállítási feltételei az XLSX BASE munkafüzetek részei. A `cpkmain.py`, `rrmain.py` és `rr_layout.py` nem hoz létre, nem töröl és nem méretez át ilyen szabályokat. A numerikus audit nem cellaszíneket értékel. A normál cellastílusok, képletek és dinamikus elrendezés kezelése ettől külön feladat.

| Értékelési háttér | Nyers mérés | Cpk | Érvényes GRR |
| --- | --- | --- | --- |
| Zöld `#E2F0D9` | Tűrésen belül | ≥ cél | < 10% |
| Piros `#FFC7CE` | Tűrésen kívül | < cél | ≥ 30% |
| Sárga `#FFF2CC` | Külön sávjelzés, ha alkalmazott | Külön figyelmeztetés, nem általános Cpk-kategória | ≥ 10%, < 30% |
| Szürke `#E7E6E6` | Nem értékelhető adat vagy tűrés | Nem értelmezhető index/cél | Nem értelmezhető eredmény |

Érvényes egyoldali tűrést is lehet zöld/piros színnel értékelni. Nulla szélességű vagy fordított kétoldali tűrés nem érvényes. A határral azonos érték megfelelő, ha a specifikáció érvényes. Az üres jellemzőhely nem hibás mérés.

| Sablontípus, munkalap | Előre rögzített CF-tartomány |
| --- | --- |
| Cpk adatlap, Cpk | `B5:B1004` |
| Cpk adatlap, Cp/Cpl/Cpu | `C5:E1004` |
| Cpk adatlap, mérések | `Q5:HH1004` |
| R&R `FICHIER DE MESU`, mérések | `F5:ALQ104` |
| R&R `RECAPITULAT` | `K8:K1007`, `L8:L1007` |
| R&R `CAPA VALEO`, eredmény/minősítés | `D30:D39990`, `F30:F39990` |
| R&R `CAPA VALEO`, nyers mérések | `D13:M39985` |
| R&R `CAPA QS9000` | `I7:I19987` |

A már XFD-ig terjedő modern MSA4/EMP szabályok és a grafikonlap szabályai változatlanok. A Cpk fix BASE 1,67-es küszöböt használ. A konfigurálható Cpk BASE adatlapján a célhivatkozás `INDIRECT("'Characteristic chart'!$B$8")`. Az angol célváltozat két ütköző, fix 1,67-es szabályát eltávolítottuk; a magyarban nem volt ilyen ütközés.

**Karbantartás:** Excel → Kezdőlap → Feltételes formázás → Szabályok kezelése. Az 1000 jellemzőt meghaladó R&R riporthoz a rövidebb tartományokat az Excel BASE-ban kell bővíteni; a Python nem teszi meg automatikusan. A színváltoztatás nem módosítja az audit numerikus küszöbeit. A változó jóváhagyási politika esetén a képleteket, auditparamétereket és a színjelzést külön kell felülvizsgálni. Részletek: [README_TEMPLATES.md](README_TEMPLATES.md).

## 9. Módszerállandók és szerkeszthető értékek

Az alábbi cellák a `FICHIER DE MESU` lapra vonatkoznak, kivéve az utolsó sorban megadott grafikonlapokat.

| Jel / English | Cella | Alapérték | Szerep |
| --- | --- | --- | --- |
| K1 / Repeatability constant | D233 | 0,5908 | EV |
| K2 / Reproducibility constant | D234 | 0,5231 | AV |
| K3 / Part variation constant | D235 | 0,3146 | PV |
| A2 / X-bar factor | D236, D283 | 1,02 | Átlaghatár-tényező |
| D3 / Lower range factor | D237 | 0 | Alsó terjedelemhatár-tényező |
| D4 / Upper range factor | D238, D284 | 2,57 | Felső terjedelemhatár-tényező |
| Study spread multiplier | D239 | 6 | Modern tűrésarány szorzója |
| d2 / Expected range factor | D240 | 1,693 | EMP újramérési szórás |
| d3 / Range SD factor | D241 | 0,8884 | Terjedelem szórása; nem azonos D3-mal |
| H / EMP limit factor | D242, D282 | 2,38 | EMP operátorhatárok |
| p, r, a / Parts, repetitions, appraisers | D243–245 | 10, 3, 3 | Mérési terv |
| Control limit method | D281 | `A2/D3/D4` | Másik választható mód: `3 sigma` |
| Min. outside X̄ fraction | D285 | 50% | Darabmegkülönböztetési határ |
| ndc factor | D286 | 1,41 | ndc szorzó |
| TW override | F288-tól | üres | Opcionális pozitív tűrésszélesség |
| Instrument resolution | F320-tól | üres | Opcionális pozitív felbontás |
| Possible error factor | D323 | 1,34 | EMP diagnosztikai tényező |
| Independent sample SD | F324-tól | üres | Opcionális független szórás |
| Target Cpk | `GRAPHIQUES MSA!B2` / `Characteristic chart!B8` | 1,67 | Konfigurálható változatok célja |

Az állandók módosítása dokumentált módszerválasztást igényel. A 10 × 3 × 3 tervet nem lehet pusztán a D243–245 cellák átírásával megváltoztatni. Az új R&R import törli a jellemzőnkénti opcionális TW, felbontás és független szórás bemeneteket; indokolt esetben ezeket újra meg kell adni. TW felülírás nem új termékspecifikáció.

## 10. Gyakorlati értelmezés és számpélda

| Jelzés | Célszerű ellenőrzés |
| --- | --- |
| Cp magas, Cpk alacsony vagy negatív | Folyamat középértéke, megfelelő oldali index |
| EV magas | Mérőeszköz, felbontás, befogás, kontaktus, környezet |
| AV vagy relatív bias magas | Operátorok módszere, beállítás, oktatás |
| GRR/tűrés magas | Mérési zaj a termékkövetelményhez viszonyítva |
| GRR/study magas, GRR/tűrés alacsony | Mintaválasztás, PV, ndc, DR és SICC |
| NDC alacsony | Reprezentatív darabtartomány és mérési zaj |
| R kártya jelzése | Érintett operátor, darab, ismétlések és forrásértékek |
| Azonos mérések | Felbontás, forrásadat, fizikai darabok |
| Tűrésen kívüli érték | Jóváhagyott specifikáció, egység, termék és eredeti megfigyelés |
| `_NA` jelölés | Alkalmazhatóság és műszer hiányjelzője; nem automatikus kizárás |
| Jó összevont Cpk, gyenge R&R | Külön gyártási vizsgálat és mérőrendszer-fejlesztés |

### 10.1. Példa a magyar fix 6σ R&R BASE első jellemzőjéből

A `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` F oszlopának jellemzője `Q101_1_R`. A 100 hely numerikus adatai mellett LSL = 16, USL = 24, TW = 8. A 90 alapmérésből és a nyers 100 helyből a frissített audit az alábbiakat számította (kerekítve).

| Mutató | Érték |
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
| Nyers átlag / mintaszórás | 20,3629 / 0,14211 |
| Összevont index a célváltozat képletével (származtatva) | 8,5311 |

A 14,70%-os tűrésarány a sablonban felülvizsgálandó, az audit < 10%-os alapkritériumával jelzést kap. A study arány és ndc gyenge megkülönböztetést mutat. A nagy összevont index nem teszi alkalmassá a mérőrendszert. A BASE mintaadatok fizikai eredete nincs igazolva; a számpélda nem mérési jóváhagyás.

## 11. Matematikai jelölések – EN / HU

| Jel | English | Magyar |
| --- | --- | --- |
| $x_i$ | Individual measurement | Egyedi megfigyelés |
| $\bar x,\bar X$ | Sample / subgroup mean | Minta- / alcsoportátlag |
| $\bar{\bar X}$ | Grand mean | Főátlag |
| $\mu$ | Population mean | Sokasági átlag |
| $s,\sigma$ | Sample / population standard deviation | Minta- / sokasági szórás, σ becslés is lehet |
| $s^2,\sigma^2$ | Variance | Variancia |
| $n,N$ | Sample size / nominal value | Mintaszám / névleges érték |
| $p,r,a,P$ | Parts, repetitions, appraisers, readings per part | Darabszám, ismétlés, operátorszám, mérés/darab |
| $R,\bar R,R_p$ | Range, average range, range of part means | Terjedelem, átlagterjedelem, darabátlagok terjedelme |
| $X_{diff}$ | Range of appraiser means | Operátorátlagok terjedelme |
| $K_1,K_2,K_3,A_2,D_3,D_4,d_2,d_3,H$ | Method constants | Módszertényezők (9. fejezet) |
| $\sigma_e,V_e$ | Retest SD / variance | Újramérési szórás / variancia |
| $S_m$ | SD of part means | Darabátlagok szórása |
| $V_{obs},V_{true}$ | Observed / estimated true product variance | Megfigyelt / becsült valódi termékvariancia |
| $q$ | Instrument resolution | Felbontás |
| $d$ | Distance to nearest specification | Előjeles távolság a közelebbi specifikációtól |
| $T$ | Target Cpk | Cél-Cpk |
| $s_{allowed}$ | Allowed standard deviation | Megengedett szórás |
| $L_{obs},U_{obs}$ | Observed lower / upper limit | Megfigyelt adatokból képzett alsó/felső határ |
| $L_{target},U_{target}$ | Target lower / upper limit | Célból képzett alsó/felső határ |
| $k$ | Multiplier | Szorzó |
| SE | Standard Error | Standard hiba |
| $\lfloor x\rfloor$, `INT` | Floor | Egészre lefelé kerekítés |
| $\sqrt{x}$ | Square root | Négyzetgyök |

A variancia a mérési egység négyzete; a szórás, átlag, terjedelem és a komponensek a mérési egységben értendők. Az indexek és arányok dimenzió nélküliek.

## 12. Fájlok, import és audit

| Rövidítés | English | Magyar / szerep |
| --- | --- | --- |
| DCL | Measurement log | Mérési napló; a betűszó feloldása nincs igazolva |
| FCT | Functional Test | Funkcionális teszt |
| ICT | In-Circuit Test | Áramköri teszt |
| LED | Light-Emitting Diode | Fénykibocsátó dióda |
| CIE | Commission Internationale de l’Éclairage | Nemzetközi Világítástechnikai Bizottság, xy koordináták |
| ID | Identifier | Azonosító |
| GEREMI | Legacy identifier label | Megőrzött legacy mező; feloldása nem igazolt |
| EN / HU | English / Hungarian | Angol / magyar |
| A4 | A4 paper size | 210 × 297 mm |
| BASE | Base template | Kiinduló munkafüzet |
| HVCH | Wide export source label | Wide exporthoz kapcsolódó forrásjelölés |
| MSA | Measurement System Analysis | Mérőrendszer-elemzés |
| EMP | Evaluation of the Measurement Process | Mérési folyamat értékelése |
| QS-9000 / QS9000 | QS-9000 Quality System Requirements | Korábbi autóipari követelményrendszer és legacy lapnév |
| VALEO | Legacy report label | Legacy riportlap megnevezése |
| CAPA | Legacy capability sheet label | Ebben a munkafüzetben képességi lapnév, nem Corrective and Preventive Action |
| CF | Conditional Formatting | Feltételes formázás, kizárólag Excel |
| XLS / XLSX | Excel workbook | Régi bináris / XML-alapú munkafüzet |
| CSV / TXT | Comma-Separated Values / Text file | Elválasztójeles / egyszerű szövegfájl |
| JSON | JavaScript Object Notation | Strukturált konfiguráció |
| EXE | Executable | Futtatható program |
| NAS | Network-Attached Storage | Hálózati adattárolás |
| UTF-8 / BOM | Unicode Transformation Format / Byte Order Mark | Kódolás / kódolásjelző |
| XML / OOXML | Extensible Markup Language / Office Open XML | XML / Office fájlformátum |
| SHA-256 | Secure Hash Algorithm, 256-bit | Fájlazonosság ellenőrzésére használható hash |
| regex | Regular Expression | Szövegminta |
| N/A / #N/A | Not Applicable / Not Available | Nem alkalmazható / nem áll rendelkezésre |
| NaN | Not a Number | Nem numerikus érték, nem nulla |
| NOM_NOM | Nominal placeholder | Külön kezelt névleges helykitöltő |
| PASS / FAIL | Pass / Fail | Konkrét követelmény teljesül / nem teljesül |
| CAPABLE / REVIEW REQUIRED / NOT CAPABLE | Capability assessment | Alkalmas / felülvizsgálandó / nem alkalmas |
| seed | Random seed | Megismételhető szoftverteszt kezdőértéke |
| SYNTHETIC TEST ONLY | Synthetic test only | Kizárólag elkülönített szoftverteszt |
| cache | Cached formula result | Excel képlet mentett eredménye |
| action plan | Corrective action plan | Javító intézkedési terv |

### 12.1. Import- és auditstátuszok

| Importstátusz | Értelmezés |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Nem mérési jellemzőként kizárt |
| `INCLUDED_RAW_ONLY` | Csak nyers adatként megőrzött |
| `SKIPPED_BY_REVIEW` | Felülvizsgálatkor kihagyott |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányos vagy nem numerikus |
| `REVIEW_LIMITS` | Határellenőrzés szükséges |
| `ZERO_WIDTH` | Nulla szélességű tűrés |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Numerikus, nincs érvényes kétoldali tűrés |
| `INSUFFICIENT_OR_CONSTANT` | Nem elegendő vagy állandó Cpk minta |
| `NO_NUMERIC_SPEC` | Nincs használható numerikus specifikáció |
| `NUMERIC_CANDIDATE` | Feldolgozható, de nem jóváhagyott adat |

A generátorok jellemzőeltérések esetén az `I`/`Y` (csak nyers adat), `S`/Enter (kihagyás), `N` (leállítás) döntéseket kínálhatják; `--characteristic-mismatch ask|include|skip` szabályozza a módot. Az `--ignore-gravir-identifier` csak az azonosító külön kezelésére szolgál. A `--strict-limits` szigorítja a nulla szélességű határok kezelését; az `--accept-inferred` nem engedély eltérő specifikációk összekeverésére. A részletes importfeltételeket az adott generátor útmutatója ismerteti.

A hiányos R&R esetén `--allow-incomplete` mellett a sorszámozott `01.dcl`–`10.dcl` helyekkel tartható meg a darabpozíció. A `core_status` az alapmérések, a `supplementary_status` a kiegészítő helyek teljességét követi.

| Kimenet | Funkció |
| --- | --- |
| `cpk_sources.csv`, `rr_sources.csv` | Források és mérési helyek nyomkövetése |
| `cpk_dcl_filter_audit.csv` | DCL szűrési napló |
| `cpk_limit_audit.csv`, `rr_limit_audit.csv` | Nyers határok és számított specifikáció |
| `cpk_mismatch_audit.csv`, `rr_mismatch_audit.csv` | Eltérések és felhasználói döntések |
| `cpk_characteristic_audit.csv`, `rr_characteristic_audit.csv` | Jellemzők besorolása és teljessége |
| `rr_gravir_audit.csv` | Külön GRAVIR napló, ha alkalmazott |
| `merged.txt`, `limits.txt` | Importált mérések és határok segédfájljai |
| `output_multi_col.txt` | R&R mérési körök segédfájlja |

### 12.2. A két mérési audit eltérő szerepe

A `cpk_measurement_audit.py` külön `_SYNTHETIC_TEST_ONLY.xlsx` szoftverteszt-másolatot készíthet; a szimulált adatok a `SYNTHETIC TEST AUDIT` lapon vannak elkülönítve. Ezek nem helyettesíthetik a valódi méréseket, és nem használhatók termékfelszabadításra. A `--threshold` az audit küszöbe, a `--seed` és `--default-target` a tesztelés paraméterei, nem Excel-formázási beállítások.

A frissített `rr_measurement_audit.py` csak olvassa a forrásriportot. Minden implementált mutatót külön közöl; az elfogadási kritériummal rendelkező eltérésekhez, felülvizsgálati jelzésekhez és nem számítható eredményekhez intézkedést ajánl. Nem hoz létre szintetikus R&R munkafüzetet, és nem módosít eredeti mérést, tűrést, képletet vagy feltételes formázást.

| R&R auditstátusz | Jelentés |
| --- | --- |
| `PASS` | A konkrét kritérium teljesül |
| `FLAG` | Kritériumeltérés |
| `REVIEW` | Kivizsgálás szükséges |
| `UNDEFINED` | Nincs értelmezhető eredmény |
| `INFO` | Tájékoztató mutató, nincs önálló küszöb |
| `N/A` | Nem alkalmazható vagy nem áll rendelkezésre |
| `MATCH` | A numerikus cache egyezik az újraszámolt értékkel |
| `MISMATCH` | Numerikus cache-eltérés, külön REVIEW jelzés |
| `MISSING_OR_NONNUMERIC` | Nem ellenőrizhető mentett numerikus eredmény |
| `NOT_CHECKED` | Nem történt numerikus cache-összehasonlítás |
| `PLANNED` / `DEFERRED` | Tervezett / elhalasztott felhasználói intézkedés |

Az első hat státusz a mutató auditállapota, a következő négy a cache-ellenőrzés állapota, az utolsó pár az intézkedési döntés. Egy jellemző több egymással összefüggő jelzést is kaphat. Ez nem jelenti azt, hogy az eredeti mérési értékeket át kell írni.

| R&R auditkritérium | Alapbeállítás |
| --- | --- |
| EV, AV, GRR study és tolerance | < 10% |
| EV, AV, GRR contribution | < 1%; `--max-rr` négyzete / 100 |
| Legacy EV, AV, GRR tolerance | < 10% |
| NDC | ≥ 5 |
| R UCL / LCL átlépések, EMP operátorjelzések | 0 |
| X̄ határon túli arány | ≥ D285 (50% alapból) |
| Tűrésen kívüli alapmérés | 0, értelmezhető specifikációval |
| DR / SICC | Opcionális küszöb; alapból diagnosztikai értékelés |
| Összevont cél-Cpk | ≥ B2, csak a konfigurálható R&R változatokban |
| Teljesség | 90 véges, numerikus, nem képletből származó alapmérés |

További határátlépések, köztes statisztikák és PV adatok saját státusszal szerepelnek; nem mindegyikhez létezik önálló elfogadási határ. A teljes kritérium- és kapcsolólista a [README_RANDR.md](README_RANDR.md) dokumentumban található.

```powershell
python rr_measurement_audit.py RR_123.xlsx
python rr_measurement_audit.py RR_123hu.xlsx --non-interactive
python rr_measurement_audit.py RR_123.xlsx --max-rr 10 --min-ndc 5
```

Az `--min-dr` és `--min-sicc` opcionális; `--output-dir` a kimeneti hely, `--list-only` csak fájlfelsorolás. Az auditküszöb módosítása nem változtatja az Excel minősítő képleteit vagy a CF-szabályokat.

| CSV | Tartalom |
| --- | --- |
| `<riport>_FULL_AUDIT.csv` | Minden értékelt mutató, cella, kritérium, státusz, intézkedésjavaslat és cache-adat |
| `<riport>_FLAGS.csv` | FLAG / REVIEW / UNDEFINED jelzések |
| `<riport>_ACTION_PLAN.csv` | A felhasználó által kiválasztott intézkedések |

Jellemzőnként `a` az összes javaslat felvétele a tervbe, `s` az összes halasztása, Enter az egyedi áttekintés, `q` a kérdések lezárása. Egyedi döntéskor Enter elfogadás, `s` halasztás, `c` saját intézkedés, `q` lezárás. A nem interaktív mód nem készít intézkedési tervet. A terv nem igazolja az intézkedés elvégzését vagy a mérőrendszer jóváhagyását. A tényleges eltérést a mérési folyamatban kell kivizsgálni, szükség esetén dokumentáltan újramérni.

## 13. Ellenőrzés és korlátok

A leírás a frissített helyi generátorok, audit, dokumentáció és hét BASE fájl együttes verziójára vonatkozik. A 10.1. példát az audit újrafuttatásával ellenőriztük; a magyar fix R&R BASE 6956 rendelkezésre álló numerikus cache-értéke egyezett az audit számításával. Ez nem teljes Excel-validáció. A hiányzó cache nem tekinthető igazolt egyezésnek; a riportot Excelben újra kell számolni és menteni.

A négy R&R BASE-ban jelenleg 55 definiált névből 54 tartalmaz `#REF!` hivatkozást. Ez megőrzött legacy probléma, nem a feltételes formázás módosításának eredménye. Az Excel Névkezelőjében külön vizsgálandó a tényleges használat; nem állítható pusztán ebből, hogy minden számítás hibás. A legacy fejléc- és recap-azonosítókat nyomtatás előtt ellenőrizni kell. Az Excel munkalapneveket, a `CpkSource` táblanevet és a választócellákat ne nevezzük át a kapcsolódó képletek és import ellenőrzése nélkül.

A teljes DCL-import, Excel megjelenítés, nagy riportok és nyomtatás integrált tesztje külön szükséges. Ez a dokumentum nem módosít munkafüzetet vagy Python-kódot. A repository távoli állományainak felülírása és az együtt telepített verzió ellenőrzése a telepítés része.

Forrásfájlok: [Cpk generátor](cpkmain.py) · [R&R generátor](rrmain.py) · [R&R elrendezés](rr_layout.py) · [Tűréspolitika](tolerance_policy.py) · [Konfiguráció](tolerance_config.json) · [Cpk audit](cpk_measurement_audit.py) · [R&R audit](rr_measurement_audit.py)

---

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md) · [Wide export](README_WIDE_EXPORT.md) · [Kézikönyv](MANUAL.md)

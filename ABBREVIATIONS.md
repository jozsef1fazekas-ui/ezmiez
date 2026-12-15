# Rövidítések, számított mutatók és értelmezés – EN / HU

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md)

Ez a kézikönyv az Ezmiez Excel-riportjaiban használt angol és magyar jelöléseket, a számítások bemeneteit, képleteit, mértékegységeit és gyakorlati felhasználását foglalja össze. Nem csupán rövidítésjegyzék: segítségével a riportban látható eredményt vissza lehet vezetni a mérési adatokhoz, és el lehet dönteni, melyik mutató milyen minőségügyi kérdésre válaszol.

## 1. Melyik riport mire használható?

| Vizsgálat | Mit mér? | Mire használható? | Mire nem? |
| --- | --- | --- | --- |
| Cpk / Ppk | Önálló gyártási minták középértéke és szórása a termékspecifikációhoz képest | Folyamatfejlesztés, központosítás, képességi követelmények ellenőrzése | A mérőrendszer hibaforrásainak elkülönítésére |
| Legacy R&R – 5,15σ | Ismételhetőség, reprodukálhatóság és darabvariáció régi szélességkonvencióval | Korábbi VALEO / QS9000 riportokkal való összehasonlítás | Modern 6σ százalékokkal közvetlenül felcserélni |
| MSA4 R&R – 6σ | A mérőrendszer és a darabok variációja, átlag–terjedelem módszerrel | Mérőállomás, befogás, kezelési módszer alkalmassága; hibaforrások priorizálása | ANOVA-interakció, abszolút pontosság, teljes mérési bizonytalanság meghatározása |
| EMP | Újramérési hiba, relatív operátoreltérés, megkülönböztethetőség | Operátorok összevetése, felbontás és ismételhetőség vizsgálata, fejlesztési irányok | Etalon nélküli abszolút bias vagy kalibrálási megfelelőség igazolása |
| R&R konfigurálható célsáv | Az összesített mérések és átlagok összevetése egy választott képességi céllal | Szóráscsökkentési cél és vizuális diagnosztika | Önálló gyártási Cpk vagy statisztikai szabályozási határ helyettesítése |

**A Cpk és az R&R bemenete legyen külön.** Az R&R ugyanazon tíz darab ismételt méréseit használja; ezek nem független gyártási minták. A mérőrendszer alkalmassága nem egyenlő a gyártási folyamat képességével, és egyik sem jelent önmagában termékfelszabadítást.

### 1.1. A vizsgált R&R sablonok

A cellahivatkozásokat és képleteket a következő két magyar XLSX fájl alapján ellenőriztük:

- `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` – megfigyelt szórásból számolt nyers sáv, statisztikai X̄/R és EMP határok; 9 beágyazott grafikon.
- `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` – beállítható cél-Cpk, az eredeti statisztikai diagnosztikával együtt; 10 beágyazott grafikon.

Mindkét fájl öt munkalapból áll. A legacy blokkok képletei megegyeznek. A modern MSA4 és EMP eredmények közös számítási elven alapulnak; a cél-Cpk nem módosítja az EV, AV, GRR, PV, TV, ndc, DR és SICC eredményét. A `6sigma` fájlnév nem azt jelenti, hogy a legacy 5,15σ számítások eltűntek.

| Munkalap (belső név) | Tartalom |
| --- | --- |
| `FICHIER DE MESU` | Jellemzők, határok, nyers adatok, MSA4, EMP, számítási segédadatok és beállítások |
| `CAPA VALEO` | Régi, darabokra és operátorokra bontott részletezés, jellemzőnként 40 sor |
| `CAPA QS9000` | Régi EV, AV, GRR, PV, TV és tűrésarányok, jellemzőnként 20 sor |
| `RECAPITULAT` | Több jellemző legacy összesítése, jellemzőnként egy sor |
| `GRAPHIQUES MSA` | A B3 cellában kiválasztott jellemző modern eredményei, grafikonjai és EMP diagnosztikája |

A BASE fájl 50 jellemzőt tartalmazhat (F:BC). A repository Rev. 4 builderének dokumentált dinamikus működése ezt a referencia-DCL rekordjaihoz igazítja; nem az Excel önállóan növeli a sablont. A generált riportban szükség esetén `RR NONMEASUREMENT` lap is megjelenhet. A további hivatkozások az első jellemző F oszlopát, illetve az első legacy blokkot mutatják. A sorszámok jellemzőnként azonosak a modern adatlap oszlopaiban.

### 1.2. Mérési terv és adatok

A keresztezett R&R terv: 10 fizikai darab × 3 operátor (A, B, C) × 3 ismétlés = 90 mérés, ezen kívül 10 kiegészítő hely. Az azonos sorszámú darabnak minden körben ugyanazt a fizikai darabot kell jelentenie. A 10. kör nem negyedik operátor és nem negyedik ismétlés a számításban.

| `FICHIER DE MESU` sor | Bemenet / jelentés |
| --- | --- |
| 1–4 | Jellemző neve, LSL, USL, mértékegység |
| 5–14 / 15–24 / 25–34 | A operátor 1., 2., 3. köre |
| 35–44 / 45–54 / 55–64 | B operátor 1., 2., 3. köre |
| 65–74 / 75–84 / 85–94 | C operátor 1., 2., 3. köre |
| 95–104 | EXTRA, a nyers 100 helyes elemzéshez; a GRR és EMP nem használja |
| 288 / 320 / 324 | Jellemzőnként megadható TW, műszerfelbontás, független termékminta szórása |

Az első 90 számérték megléte szükséges a modern összesített R&R és EMP eredményekhez. Egy-egy alcsoport segédátlaga vagy terjedelme már a három hozzátartozó mérésből megjelenhet. A nyers statisztika hiányos adatokból is készülhet. A `TELJES` csak a numerikus darabszámot jelzi, a darabazonosságot, sorrendet és a mérési terv helyes végrehajtását nem igazolja.

## 2. Folyamatképesség, tűrések és szabályozási határok

| Jel | English | Magyar / számítás és felhasználás |
| --- | --- | --- |
| ATH / LSL | Lower Specification Limit | Alsó előírt tűréshatár; ez alatti érték nem teljesíti az alsó követelményt. |
| FTH / USL | Upper Specification Limit | Felső előírt tűréshatár; ez felett a felső követelmény nem teljesül. |
| TW | Tolerance Width | Tűrésmező szélessége: USL − LSL, azonos egységben. |
| Nominal, n | Nominal Value | Névleges érték; nem feltétlenül a tűrésközép vagy a mért átlag. |
| CL | Center Line | A grafikon középvonala (pl. főátlag vagy átlagterjedelem). |
| LCL / UCL | Lower / Upper Control Limit | Alsó/felső statisztikai szabályozási határ. Nem terméktűrés; a célgrafikonokon ugyanezek a feliratok célsávot is jelölnek. |
| SPC | Statistical Process Control | Időben rendezett adatok statisztikai értékelése; különleges okok keresése. |
| MR | Moving Range | Egymást követő két érték abszolút különbsége; fogalom, nem külön mutató az átadott R&R sablonokban. |
| SD, s, σ | Standard Deviation | Szórás, a változékonyság jellemzője, a méréssel azonos egységben. |
| MIN / MAX / R | Minimum / Maximum / Range | Legkisebb, legnagyobb érték és különbségük; szélsőértékek, kiugrások első ellenőrzésére. |

A DCL nyers `LCL` / `UCL` mezői nem feltétlenül statisztikai határok vagy már kiszámított tűrések. A közös `tolerance_policy.py` / `tolerance_config.json` dönti el az értelmezést. Relatív százalékos módban: LSL = n − abs(n) × alsó/100, USL = n + abs(n) × felső/100; abszolút módban közvetlenül az előírt értékek kerülnek be. A `-1` csak relatív módban hiányjelző. Az üres, fordított vagy egyenlő határokból nem szabad pozitív tűrésmezőt feltételezni. A pozitív TW felülírás csak dokumentált specifikáció alapján alkalmazható.

### 2.1. Cpk / Ppk mutatók (a külön Cpk riport dokumentációja alapján)

A minta átlaga és mintaszórása:

$$\bar{x}=\frac{\sum_{i=1}^{n} x_i}{n},\qquad s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}.$$

A szórásbecslés megválasztása lényeges. A klasszikus Cp/Cpk a folyamaton belüli szórást, a Pp/Ppk az összes megfigyelés mintaszórását használja. A dokumentált Cpk builder `STDEV`-ből számol, ezért a feliratozás ellenére Pp/Ppk típusú eredményt ad.

| Jel | English / magyar | Képlet az alkalmazott s szórással | Gyakorlati alkalmazás |
| --- | --- | --- | --- |
| Cp | Process Capability Index / folyamatképesség | `(USL − LSL)/(6s)` | Elméleti szélességarány; központosított folyamat lehetősége. |
| Cpl | Lower Process Capability Index / alsó oldali index | `(x̄ − LSL)/(3s)` | Az alsó határhoz tartozó tartalék. |
| Cpu | Upper Process Capability Index / felső oldali index | `(USL − x̄)/(3s)` | A felső határhoz tartozó tartalék. |
| Cpk | Process Capability Index, accounting for centering / korrigált képesség | `min(Cpl, Cpu)` az érvényes oldalakból | A szűkebb oldali tartalék; a középérték eltolódását is figyelembe veszi. |
| Pp / Ppk | Process Performance Index / folyamatteljesítmény | Cp / Cpk képlet teljes mintaszórással | A teljes megfigyelt mintasor teljesítménye. |
| CQU / CQL | Upper / Lower Quality Capacity / oldali minőségkapacitás | `USL − x̄ − 3s` / `x̄ − 3s − LSL` | Egységben kifejezett tartalék, nem dimenzió nélküli index. |
| CQ | Quality Capacity / minőségkapacitás | `min(CQU,CQL)` | A kisebb maradék tartalék; nem külön alapriport-oszlop. |

Kétoldali Cp-hez érvényes, pozitív szélességű tűrésmező kell; az oldali index egyoldali specifikációval is számolható. Szórás nélkül a képlet nem értelmezhető. A nagy Cp és kisebb Cpk központosítási problémát jelezhet; ha mindkettő alacsony, a variációcsökkentés is szükséges lehet. A negatív előjeles Cpk azt mutatja, hogy az átlag túl van egy határon. A repository dokumentációja szerint a vizsgált `cpkmain.py` verzió a negatív Cpk-t nullára korlátozza, az audit előjeles eredményt is adhat. Ellenőrizd a generált képletet.

A külön Cpk riport `A:L` tartománya (5. sortól): jellemző, Cpk, Cp, Cpl, Cpu, átlag, szórás, maximum, minimum, terjedelem, LSL, USL. M:O a név és a két határ; Q:HH legfeljebb 200 minta. A `Characteristic chart!B3` jellemzőválasztó, a konfigurálható változat B8 cellája cél-Cpk. A megfigyelt ±3s és a cél-Cpk sáv külön fogalom (lásd 7. fejezet). A normális eloszlás ±3σ tartományának kb. 99,73%-os elméleti lefedettsége nem jelent garantált kihozatalt.

## 3. Legacy R&R – VALEO / QS9000 (5,15σ)

A három régi munkalap célja a korábbi riportok értelmezhetőségének megtartása. Ezeken az EV, AV, GRR, PV és TV már szélességjellegű értékek, nem 1σ szórások.

| Hely az első blokkban | Számított adat | Értelmezés / felhasználás |
| --- | --- | --- |
| `CAPA VALEO!H6:H9` | Egység, USL, LSL, TW | A jellemző specifikációs környezete. A TW egyszerű különbség. |
| `N13:N15`, `N18:N20`, `N23:N25` | Körátlagok (`AVERAGEA`) | Operátorok három mérési körének átlagai; körönkénti eltolódás keresése. |
| `O13:O15`, `O18:O20`, `O23:O25` | Körszórások (`STDEVPA`) | Sokasági típusú szórás a tíz különböző darab között, nem az EV. |
| `D16:M16`, `D21:M21`, `D26:M26` | Egy operátor egy darabjának három méréséből képzett max–min | Rosszul ismételhető operátor–darab kombinációk azonosítása. |
| `D17:M17`, `D22:M22`, `D27:M27` | Operátor–darab átlagok | Ismétlések átlagolása az operátorok összevetéséhez. |
| `B17`, `B22`, `B27` | Ra, Rb, Rc átlagterjedelmek | Az operátorok ismételhetőségének összevetése. |
| `N17`, `N22`, `N27` | Xa, Xb, Xc operátorátlagok | Relatív operátoreltérés és Xdiff alapja. |
| `O17`, `O22`, `O27` | A három körszórás átlaga | Kiegészítő legacy leíró érték, nem a 30 mérés összevont szórása. |
| `D28`, `N28` | R̄, főátlag | EV alapja, illetve középérték. |
| `N31`, `N32`, `N30` | Legnagyobb / legkisebb darabátlag és Rp | Tíz darab kilenc-kilenc méréséből; PV alapja. |
| `D32`, `D29`, `N29` | Xdiff, EV, AV | Operátorkülönbség, eszköz- és operátorvariáció. |
| `D30`, `F30` | Legacy %R&R, minősítés | A QS9000 tűrésarányából származik. |

A `CAPA QS9000` első blokkja:

| Jel | Képlet (legacy 5,15σ) | Eredménycella | Tűrésarány-cella |
| --- | --- | --- | --- |
| EV | `3,05 × R̄` | E4 | I3 = EV/TW |
| AV | `sqrt(max(0,(2,70 × Xdiff)² − EV²/30))` | E6 | I5 = AV/TW |
| GRR (R&R) | `sqrt(EV² + AV²)` | E8 | I7 = GRR/TW |
| PV | `1,62 × Rp` | E10 | I9 = PV/TW |
| TV | `sqrt(GRR² + PV²)` | E12 | — |
| TW | `USL − LSL` | I12 | — |

A százalékformátum a hányadost 100-zal szorozva jeleníti meg. A legacy GRR-t nem kell még egyszer 5,15-tel vagy 6-tal szorozni. A `RECAPITULAT` 8. sorától az A, C:M oszlopok a jellemzőt, a két specifikációs határt, egységet, főátlagot, szélső darabátlagokat, EV-t, AV-t, %R&R-t, minősítést és táblázatszámot foglalják össze; **nem a modern 6σ értékeket**.

> [!WARNING]
> A legacy `AVERAGEA`, `STDEVPA`, közvetlen cellahivatkozások és TW osztások nem rendelkeznek a modern blokk teljes hiányadat-védelmével. Üres cella nullaként jelenhet meg, hibás TW osztási hibát okozhat, a szöveg kezelése eltérhet. A legacy lapokon nincs külön nulla-variációs minősítés. Ellenőrizd a 90 mérés meglétét és a specifikációt, mielőtt a legacy összesítést használod.

A legacy minősítő képlet 10% alatt `ALKALMAS`, 10%-tól 30% alatt `REVIEW REQUIRED`, 30%-tól `NOT CAPABLE`. A régi tájékoztató feliratok ennél kevésbé pontosan fogalmaznak; a tényleges képlet és a jóváhagyott eljárás az irányadó.

## 4. MSA4 – Average & Range: modern 6σ R&R

MSA = Measurement System Analysis (mérőrendszer-elemzés); MSA4 = az MSA 4. kiadásának átlag–terjedelem módszerét követő blokk. R&R / RR = Repeatability and Reproducibility (ismételhetőség és reprodukálhatóság). ANOVA = Analysis of Variance (varianciaanalízis), amelyet ez a két sablon nem végez. Az operátor–darab interakció nincs külön modellkomponensként kiszámítva.

### 4.1. Bemenetekből képzett alapstatisztikák

A következő táblázatokban `F112` röviden a `FICHIER DE MESU!F112` cellát jelenti; `B8` a `GRAPHIQUES MSA!B8` cellát. Az utóbbi kiválasztott jellemzőre vonatkozó, kapcsolt megjelenítés.

| Adat / English | Adatlap | Grafikonlap | Képlet, gyakorlati jelentés |
| --- | --- | --- | --- |
| Jellemző / Characteristic | F111 | B7 | Az F1 név átvétele. |
| Numeric count / mérésszám | F112 | B8 | `COUNT(F5:F94)`, 90 szükséges. |
| Study completeness / teljesség | F113 | B9 | `TELJES` vagy `HIÁNYOS`; nem megfelelőségi döntés. |
| LSL / USL | F114–115 | B10–11 | Csak numerikus határok kerülnek át. |
| TW | F116 | B12 | Pozitív F288 felülírás, egyébként pozitív USL−LSL; különben üres. |
| X̄̄ / Grand mean / főátlag | F117 | B13 | A 90 alapmérés átlaga; az EMP és az X̄ kártya középvonala. |
| R̄ / Average range / átlagterjedelem | F118 | B14 | A 30 alcsoportterjedelem átlaga; az ismételhetőség alapja. |
| Xa, Xb, Xc / Appraiser means | F119–121 | B15–17 | Operátoronként 30 érték átlaga; eltérő mérési szintek felismerése. |
| Ra, Rb, Rc / Appraiser average ranges | F122–124 | B18–20 | Operátoronként tíz ismétlési terjedelem átlaga; következetesség összevetése. |
| Xdiff / Range of appraiser means | F125 | B21 | `max(Xa,Xb,Xc) − min(Xa,Xb,Xc)`; AV alapja. |
| Rp / Range of part means | F126 | B22 | A tíz darabátlag max–min különbsége; PV alapja. |
| X̄ / Subgroup means | F160–189 | B63:B92, B:D96:105 | Egy darab ugyanazon operátornál végzett három mérésének átlaga; 30 érték. |
| R / Subgroup ranges | F191–220 | F63:F92 | Ugyanazon három mérés max–min terjedelme; 30 érték. |
| Part means / darabátlagok | F222–231 | — | Darabonként kilenc mérés átlaga, mindhárom operátortól; Rp és EMP Sm alapja. |

### 4.2. Variációkomponensek

A modern blokk 1σ szórásbecsléseket számol, a méréssel azonos egységben. Az eltérések nem egyszerűen összeadódnak, hanem varianciákon keresztül kapcsolódnak.

| Jel | English / magyar | Képlet | Adatlap / grafikonlap | Mire használható? |
| --- | --- | --- | --- | --- |
| EV | Equipment Variation / ismételhetőség | `K1 × R̄` | F127 / B23 | Egy operátor ugyanazon darabon végzett újraméréseinek ingadozása; műszer, befogás, környezet vizsgálata. |
| AV | Appraiser Variation / reprodukálhatóság | `sqrt(max(0,(K2 × Xdiff)² − EV²/(10×3)))` | F128 / B24 | Operátorok közti szintkülönbség ismétlési hibával korrigálva; oktatás, egységes munkautasítás. |
| GRR | Gage Repeatability & Reproducibility / teljes mérőrendszer-variáció | `sqrt(EV² + AV²)` | F129 / B25 | Együttes mérési hiba nagysága; alkalmasság alapja. |
| PV | Part Variation / darabok közötti variáció | `K3 × Rp` | F130 / B26 | A bevont darabok közti jel nagyságának becslése; mintaválasztás és megkülönböztethetőség. |
| TV | Total Variation / teljes vizsgálati variáció | `sqrt(GRR² + PV²)` | F131 / B27 | A mérésből és darabokból származó összvariáció; study-arányok nevezője. |

A negatív AV varianciabecslés nullára korlátozása nem bizonyít teljes operátoregyezést. A minta és a módszer felbontása mellett nem mutatható ki pozitív komponens. A TV nem azonos a 100 helyből vett közvetlen mintaszórással. A PV nem automatikusan a teljes gyártási populáció szórása.

### 4.3. A három százaléktípus és mind a négy komponens

| Számított mutató | % Study Variation – vizsgálati eltérés | % Tolerance – tűrésarány | % Contribution – variancia-hozzájárulás |
| --- | --- | --- | --- |
| EV | F132 / B28 | F136 / B32 | F140 / B36 |
| AV | F133 / B29 | F137 / B33 | F141 / B37 |
| GRR | F134 / B30 | F138 / B34 | F142 / B38 |
| PV | F135 / B31 | F139 / B35 | F143 / B39 |
| Képlet, ahol C = EV, AV, GRR vagy PV | `100 × C/TV` | `100 × 6C/TW` | `100 × C²/TV²` |
| Kérdés | A vizsgált teljes szóráshoz képest mekkora az összetevő? | Mekkora részt tesz ki a 6σ szélesség az előírt tűrésből? | A teljes variancia mekkora része származik az összetevőből? |

A százalékos cellákban a képlet 0–1 típusú hányadost tárol (az arány akár 1-nél nagyobb is lehet a TW esetén), a százalékformátum végzi a megjelenítést. Azonos egységű TW és pozitív TV szükséges a megfelelő oszlophoz. A study százalékok nem összeadhatók lineárisan. A contribution értékeknél EV% + AV% = GRR%, továbbá GRR% + PV% = 100% (kerekítési eltérés lehetséges). EV, AV, GRR és PV mind a négy értékét összeadni kettős elszámolás.

A `%GRR / TW` a specifikációhoz viszonyított mérési variációhoz, a `%GRR / TV` a darabok közötti különbség észleléséhez ad támpontot. A tűrésarány megfelelő lehet, miközben a study-arány rossz, például túl szűk darabmintánál. A %PV nem selejtarány, a %GRR nem hibás termékek százaléka. A modern és legacy %GRR eltérése a 6/5,15 ≈ 1,165 szorzó miatt várható, azonos alapbecslés esetén.

### 4.4. ndc és minősítések

| Eredmény | Hely | Számítás / értelmezés |
| --- | --- | --- |
| ndc / Number of Distinct Categories / megkülönböztethető kategóriák száma | F144 / B40 | `max(1, INT(D286 × PV/GRR))`, ha GRR > 0. Alap szorzó 1,41. Egész kategóriabecslés, nem a mért különböző számértékek darabszáma. Általános cél: legalább 5. |
| Nyers ndc | F307 / B253 | `D286 × PV/GRR` kerekítés és az 1-es minimum előtt; fejlesztési trendhez. |
| Minősítés, % tűrés | F145 / B41 | A modern F138 alapján. |
| Minősítés, % study | F158 / B54 | A modern F134 alapján, önálló döntési jelzés. |

Mindkét modern minősítés határa: `<10%` = `ALKALMAS`, `10%–<30%` = `FELÜLVIZSGÁLANDÓ`, `≥30%` = `NEM ALKALMAS`. A sablon ezeket rögzített képletküszöbökkel alkalmazza, nem a cél-Cpk alapján. A vevői vagy belső követelmény ettől eltérhet. TV = 0 esetén mindkét minősítés `NINCS VARIÁCIÓ`, a study és contribution arányok üresek; GRR = 0 mellett az ndc üres. A tűrésarány ilyenkor lehet 0%, ami önmagában nem igazolja a mérőeszköz alkalmasságát.

## 5. X̄/R statisztikai diagnosztika

X̄/R = X-bar and Range Chart (átlag- és terjedelemkártya). A statisztikai határok a mérések ismétlési viselkedéséhez viszonyítják a megfigyelt értékeket. Az R&R átlagkártyán a határon kívüli átlag gyakran kívánatos, mert a darabok eltérését jelzi. Ez eltér a hagyományos gyártási SPC átlagkártya értelmezésétől.

| Határ | Hely (adatlap / grafikonlap) | ABERLINK mód | `3 sigma` mód |
| --- | --- | --- | --- |
| X̄ UCL | F146 / B42 | `X̄̄ + A2 × R̄` | `X̄̄ + 3EV/sqrt(3)` |
| X̄ LCL | F147 / B43 | `X̄̄ − A2 × R̄` | `X̄̄ − 3EV/sqrt(3)` |
| R UCL | F148 / B44 | `D4 × R̄` | `R̄ + 3d3 × EV` |
| R LCL | F149 / B45 | `D3 × R̄ = 0` | `max(0,R̄ − 3d3 × EV)` |

| Diagnosztika | Hely | Mit számol / mire jó? |
| --- | --- | --- |
| Szabályozási határon kívüli alcsoportátlagok | F150 / B46 | X̄ UCL feletti és LCL alatti pontok száma a 30-ból. A darabok és az ismétlési zaj viszonyának vizsgálata. |
| Határon kívüli átlagok % | F151 / B47 | F150/30; a sablon EMP megkülönböztetési értékelésének alapja. |
| UCL feletti terjedelmek | F152 / B48 | A 30 R érték közül az UCL-t meghaladók száma; rendellenes újramérések keresése. Az alsó határ alatti pontokat ez a számláló nem számolja. |
| Tűrésen kívüli mérések | F153 / B49 | A 90 alapmérésben LSL alatti és USL feletti értékek száma; egyoldali határral is működik. |
| Darabmegkülönböztetés értékelése | F306 / B252 | F151 ≥ D285 esetén `MEGKÜLÖNBÖZTET`, egyébként `GYENGE MEGKÜLÖNBÖZTETÉS`. Alap küszöb 50%, azaz legalább 15 a 30-ból. |

A számlálók szigorú `<` és `>` feltételeket használnak. A statisztikai határon kívüli X̄ pont nem automatikusan selejt; a specifikációs határon kívüli egyedi mérés pedig nem ugyanaz, mint egy hibás alcsoport. A 90 ismételt mérésből számolt tűrésen kívüli darabszám nem gyártási selejtarány, ugyanaz a darab többször szerepelhet.

## 6. EMP – Evaluation of the Measurement Process

Az EMP blokk az ismételt mérésből származó zajt a termékek megfigyelt eltéréseihez viszonyítja. Az MSA4 R&R mellett önálló diagnosztikai információt ad. A két sablonban az EMP határok és mutatók az alábbi, ténylegesen beépített képleteket követik.

### 6.1. Újramérési hiba és operátorhatárok

| Jel / English | Magyar | Képlet | Adatlap / grafikonlap | Felhasználás |
| --- | --- | --- | --- | --- |
| σe / Retest SD | Újramérési szórás | `R̄/d2` | F290 / B236 | Egyetlen újramérés zajbecslése; az EV-hez közeli, de külön konstanssal számolt érték. |
| Ve / Retest variance | Újramérési variancia | `σe²` | F291 / B237 | Termékvariancia felbontásának alapja, négyzetes egységben. |
| SE of appraiser mean | Operátorátlag újramérési hibája | `σe/sqrt(30)` | F292 / B238 | Az operátorátlag várható ingadozása ismétlési zaj miatt. |
| SD of range | Terjedelem szórása | `d3 × σe` | F293 / B239 | Egy háromelemű alcsoport terjedelmének szórásbecslése. |
| SE of average range | Átlagterjedelem szórása | `d3 × σe/sqrt(10)` | F294 / B240 | Az operátor tíz terjedelme átlagának várható ingadozása. |
| EMP X̄op UCL / LCL | Operátorátlag statisztikai határai | `X̄̄ ± H × F292` | F154–155 / B50–51 | A három operátor mérési szintje közti eltérés vizsgálata. |
| EMP R̄op UCL / LCL | Operátor-átlagterjedelem statisztikai határai | `max(0,R̄ ± H × F294)` | F156–157 / B52–53 | Operátorok ismételhetőségének összevetése. |

Az EMP H tényező alapértéke 2,38. Az X̄/R módszerválasztás és az EMP H beállítása külön paraméter; a `3 sigma` mód kiválasztása önmagában nem állítja át H-t 3-ra. Az operátorhatárok nem a Cpk célértékből erednek.

### 6.2. Termékvariancia, DR és SICC

| Jel / English | Magyar / képlet | Adatlap / grafikonlap | Felhasználás |
| --- | --- | --- | --- |
| Sm / Sample SD of part means | A tíz darabátlag mintaszórása (`STDEV`) | F295 / B241 | A darabátlagok közötti különbség. |
| Sm² | Darabátlagok varianciája | F296 / B242 | A termékvariancia alternatív becslésének alapja. |
| P / Readings per part | 3 operátor × 3 ismétlés = 9 | F312 / B258 | A korrekció nevezője; nem darabszám vagy százalék. |
| (P−1)/P / Variance correction | 8/9 korrekciós tényező | F297 / B243 | A darabátlagokból számolt megfigyelt variancia korrekciója. |
| Vobs,alt / Alternative observed product variance | `Sm² + ((P−1)/P) × Ve` | F298 / — | ABERLINK-féle becslés, amikor nincs külön reprezentatív minta. |
| Independent sample SD | Független termékminta szórása, opcionális pozitív érték | F324 / — | Azonos mérési folyamattal mért reprezentatív önálló termékminta, a vizsgált egységben. Nem R&R ismétlésekből származó szórás. |
| Vobs / Observed product variance used | Ha F324 pozitív, `F324²`; különben F298 | F325 / B244 | A ténylegesen felhasznált megfigyelt termékvariancia, négyzetes egységben. |
| Variance source | `FÜGGETLEN MINTA` vagy `VIZSGÁLATI DARABÁTLAGOK` | F326 / B235 | Megmutatja, miből számolt a DR és SICC. Összehasonlításkor ellenőrizendő. |
| Vtrue / Estimated true product variance | `max(0,Vobs − Ve)` | F299 / B245 | Az ismétlési zaj levonásával becsült valódi darabvariancia. Nem azonos a MSA4 PV² értékkel. |
| DR / Discrimination Ratio | `sqrt(max(0,2 × Vobs/Ve − 1))`, ha Ve > 0 | F300 / B246 | A termékjel és az újramérési zaj elkülöníthetőségének dimenzió nélküli becslése. Nagyobb érték kedvezőbb megkülönböztetést jelez. |
| SICC / Classification correlation | `1 − Ve/Vobs`, ha Vobs > 0 | F301 / B247 | Az ismétlési hibától mentes jel becsült hányada a megfigyelt varianciához képest. A sablon angol feliratához igazodó korrelációs jelölés, nem két adatsor Pearson-korrelációja. |

A DR és a SICC a sablonban leíró eredmény, nincs hozzájuk automatikus elfogadási osztály vagy EMP class I–IV minősítés. A SICC közelebb 1-hez kedvezőbb lehet, 0 körül az újramérési hiba összemérhető a megfigyelt varianciával; negatív érték is lehetséges, amelyet a képlet szándékosan megtart. Negatív SICC-t nem szabad negatív fizikai varianciaként értelmezni. A DR gyök alatti negatív értékét és a Vtrue negatív becslését nullára korlátozza a sablon. Ve = 0 esetén DR, Vobs = 0 esetén SICC nem számolható. A független termékminta felülírása nem változtatja meg az EV/AV/GRR/PV/TV és ndc értékeket, csak az EMP termékvarianciára épülő mutatókat.

### 6.3. Operátorjelzések, relatív bias

| Eredmény | Adatlap / grafikonlap | Képlet vagy döntési szabály | Mit lehet vele tenni? |
| --- | --- | --- | --- |
| EMP határon kívüli operátorátlagok | F302 / B248 | A három Xa, Xb, Xc közül a F154–155 sávon kívüliek száma. | Operátorhoz kötött szinteltérés keresése. |
| EMP határon kívüli operátor-átlagterjedelmek | F303 / B249 | Ra, Rb, Rc közül a F156–157 sávon kívüliek száma. | Eltérő ismételhetőség, kezelési mód vagy instabil mérés vizsgálata. |
| Relative operator bias | F304 / B250 | 0 eltérés: `NINCS JELZÉS`; egyébként `BIAS JELZÉS`. | Közös módszer, befogás, beállítás és referencia ellenőrzése. |
| Operator repeatability assessment | F305 / B251 | 0: `NINCS JELZÉS`; 1: `ÚJRAOKTATÁS`; 2–3: `INSTABIL`. | Az oktatási vagy műszaki vizsgálat célzott megtervezése, nem automatikus személyi hibáztatás. |
| Operator A/B/C offset | F308–310 / B254–256 | `Xop − X̄̄`, előjeles eltérés | Pozitív/negatív irány és nagyság azonosítása a mért egységben. |
| Part discrimination assessment | F306 / B252 | F151 összevetése D285-tel | Darabok és mérési zaj elkülöníthetősége (5. fejezet). |
| Existing spec failures | F311 / B257 | F153 átvétele | Az ismert termékhatáron kívüli alapmérések száma. |

A bias itt kizárólag relatív: a vizsgált operátorok közös átlagához viszonyít. Ha mindhárom ugyanannyival téved, az egymáshoz viszonyított eltérés nulla lehet. Abszolút bias, linearitás, hosszú távú stabilitás, kalibrálás vagy etalonhoz való visszavezethetőség megítéléséhez külön vizsgálat kell.

### 6.4. Műszerfelbontás és döntési lépésköz

| Jel / English | Képlet / hely | Értelmezés |
| --- | --- | --- |
| q / Instrument resolution | F320, opcionális pozitív bemenet | A műszer tényleges felbontása az adott jellemző egységében, nem pusztán a kijelzett tizedesjegyek száma. |
| Possible error / EMP lehetséges hiba | `1,34 × σe`, F321 / B259 | A sablon 2×0,67 forrástényezővel képzett gyakorlati hibaindikátora. Nem maximális garantált hiba vagy kiterjesztett bizonytalanság. |
| Effective decision increment / hatékony döntési lépésköz | `max(q,1,34 × σe)`, F322 / B260 | A felbontás és az ismétlési hiba közül a nagyobb, az érdemben megkülönböztethető változás becsléséhez. |

Pozitív q nélkül a döntési lépésköz üres, de a lehetséges hiba teljes R&R esetén számolható. Ha a zaj határozza meg a döntési lépést, a pusztán finomabb kijelzés nem oldja meg a mérési problémát. Ha q a korlát, vizsgáld a mérőeszköz és az alkalmazás felbontási igényét. A sablon nem állít fel automatikus q/TW elfogadási küszöböt.

## 7. A 100 helyes nyers elemzés és a konfigurálható cél-Cpk

A nyers elemzés az első 90 és a további 10 hely minden numerikus értékét közösen kezeli. Nem követel meg teljes R&R vizsgálatot, és nem választja külön a mérési hibát, a darabok eltérését vagy az EXTRA mérések hatását.

| Mutató | Adatlap / grafikonlap | Képlet / felhasználás |
| --- | --- | --- |
| Bevitt mérések száma | F252 / B55 | `COUNT(F5:F104)`, teljesség a 100 helyből. |
| Nem hozzárendelt mérések | F253 / B60 | `COUNT(F95:F104)`, a tíz kiegészítő hely kitöltöttsége. |
| Nyers átlag (m) | F256 / B122 | `AVERAGE(F5:F104)`, legalább egy szám esetén. Középszint és eltérések vizsgálatához. |
| Nyers mintaszórás (sraw) | F257 / B123 | `STDEV(F5:F104)`, legalább két szám esetén. Összevont leíró változékonyság, nem EV vagy TV. |
| Nyers UCL / LCL | F258–259 / B124–125 | 6sigma fájlban `m ± 3sraw`; konfigurálható fájlban a lent ismertetett célsáv. |
| Nyers megfigyelt ±3σ határ (konfigurálható fájlban külön) | F274–275 / — | `m ± 3sraw`; a megfigyelt szórást rögzíti akkor is, ha a grafikon célsávot mutat. |

A nyers ±3s sáv leíró statisztika, nem igazolt időrendi Individuals/MR szabályozókártya és nem specifikációs határ. Nem bizonyít normális eloszlást vagy stabil folyamatot. A nyers grafikonon mind a 100 hely szerepel, a hiányzó mérésekhez nem kell nullát írni.

### 7.1. Kizárólag a konfigurálható cél-Cpk változatban

A `GRAPHIQUES MSA!B2` cellában a pozitív cél-Cpk (T, alapérték 1,67) állítható. A `FICHIER DE MESU!D264` cella az érvényes beállítást veszi át. Legyen d(m) az adott átlag távolsága a legközelebbi érvényes specifikációs határtól:

- kétoldali esetben `d(m) = min(m − LSL, USL − m)`;
- csak LSL esetén `d(m) = m − LSL`;
- csak USL esetén `d(m) = USL − m`.

A pozitív távolság és célérték alapján a megengedett szórás `σallowed = d(m)/(3T)`. Ez **nem** a ténylegesen mért szórás: azt adja meg, hogy adott átlag mellett milyen szórás férne bele a képességi célba. A cél szigorítása keskenyebb sávot eredményez. Ha az átlag a specifikáció határán vagy azon kívül van, pozitív célszórás nem képezhető. A TW felülírás önmagában nem szolgáltat LSL/USL határt a célsávhoz.

| Számított adat | Adatlap / grafikonlap | Képlet és értelmezés |
| --- | --- | --- |
| Cél-Cpk (T) | D264 / B2, E122 | Beállított pozitív cél, nem mért eredmény. |
| Max. megengedett nyers szórás | F265 / E123 | `d(m)/(3T)`, a nyers átlagból számolva. Szóráscsökkentési cél. |
| Nyers cél UCL / LCL | F258–259 / B124–125 | `m ± 3σallowed = m ± d(m)/T`. Vizuális célsáv. |
| Összevont mérések képességi mutatója | F266 / E124 | `d(m)/(3sraw)`, pozitív mért szórás esetén, előjeles. Ppk-szerű leíró index. |
| Összevont célértékelés | F267 / E125 | F266 ≥ T: `MEGFELEL`, különben `NEM FELEL MEG`. Nem R&R minősítés. |
| Célsávon kívüli nyers mérések | F268 / E126 | A nyers sávon kívüli mérések száma a 100 helyből, nem selejtarány. |
| Max. megengedett vizsgálati szórás | F269 / — | `d(X̄̄)/(3T)`, a 90 alapmérés főátlagából. |
| Alcsoportátlag cél UCL / LCL | F270–271 / C63:E92 megfelelő határoszlopai | `X̄̄ ± 3 × F269/sqrt(3)`; három mérés átlagának célja. |
| Operátorátlag cél UCL / LCL | F272–273 / C109:E111 megfelelő határoszlopai | `X̄̄ ± 3 × F269/sqrt(30)`; harminc mérés átlagának célja. |

A √3 és √30 osztók az átlagokhoz tartozó célsáv skálázását végzik; nem új EV/AV becslések. A célsávból kilépő pont nem automatikusan statisztikai különleges ok. A cél-Cpk beállítása nem változtatja meg a már mért nyers adatokat vagy a F266 indexet, csak a célhatárokat, a célsávon kívüli számlálót és a célértékelést. Az EMP bias értékelése továbbra is az F154–155 statisztikai határokat használja, a megkülönböztetés értékelése pedig az F146–147 határokat.

> [!IMPORTANT]
> Az összevont index akár nagyon magas is lehet egy szűk darabmintán, rossz R&R mellett. A `MEGFELEL` felirat nem igazolja a gyártási Cpk követelményt. Ehhez külön reprezentatív gyártási vizsgálat szükséges.

## 8. Grafikonok – mit kell rajtuk keresni?

A `GRAPHIQUES MSA!B3` legördülő listája a jellemző indexe és neve alapján választ. Az R:S segédoszlopok azonosítják a jellemzőket, az S2 képlete állítja elő a kiválasztott oszlop sorszámát. Az INDEX képletek az adatlap megfelelő eredményeit jelenítik meg, nem második statisztikai számítást végeznek. A grafikonsegédek `NA()` eredménye hiányzó vagy nem értelmezhető pontot jelent; nem mért nulla.

| Grafikon (XML sorszám) | Adatforrás a grafikonlapon | Mit mutat / mit keress rajta? |
| --- | --- | --- |
| 1 – X̄, operátor/darab | A63:K92, 30 alcsoport | A 6sigma fájl statisztikai X̄ kártyája: sok határon kívüli átlag jó elkülöníthetőségre utalhat. A konfigurálható fájl itt célsávot mutat, nem statisztikai határt. Mindkettőn lehet LSL/USL referencia. |
| 2 – Terjedelemkártya | A63:A92, F63:I92 | A 30 ismétlési terjedelem és statisztikai határok. UCL feletti pontnál a darab–operátor kombinációt vizsgáld. |
| 3 – Operátorok összehasonlítása darabonként | A96:D105, J96:K105 | Három operátor tíz darabátlaga. Párhuzamos eltolódás relatív biasra, kereszteződés lehetséges darabfüggő hatásra utalhat; az utóbbi nem külön ANOVA-eredmény. |
| 4 – EMP operátorátlagok | A109:E111, J109:K111 | Három operátor teljes átlaga. A 6sigma fájl EMP statisztikai határt, a konfigurálható változat cél-Cpk sávot mutat. |
| 5 – EMP operátor-átlagterjedelmek | A109:A111, F109:I111 | A három operátor ismétlési terjedelmének átlaga; szokatlan operátori újramérési viselkedés. Mindkét fájlban statisztikai határok. |
| 6 – Eltéréskomponensek | A115:C118 | EV, AV, GRR, PV %study és %tűrés oszlopdiagramja. A D115:D118 segédcellák a %contribution értékeket is tartalmazzák, de nem önálló beágyazott diagramsorozatként; a B36:B39 eredménycellákból olvashatók. |
| 7 – Nyers mért értékek | A128:G227 | Mind a 100 hely, nyers átlag, specifikáció és a választott nyers ±3s vagy célsáv. Kiugrások, körönkénti eltérések és EXTRA mérések vizsgálata. |
| 8 – EMP operátorátlagok, statisztikai határok | A263:E265 | A cél-Cpk-tól független relatív bias diagnosztika mindkét változatban. |
| 9 – EMP operátor-terjedelmek, statisztikai határok | A263:A265, F263:I265 | Az operátorok átlagterjedelmeinek EMP határai; független a képességi céltól. |
| 10 – Statisztikai alcsoportátlagok | A271:E300 | Csak a konfigurálható fájlban: az eredeti X̄ statisztikai határok, a célgrafikontól elkülönítve. |

A tartományok nem a grafikon fizikai helyét, hanem a rajzoláshoz használt cellákat jelölik. Az egyedi nyers mérési sor kivételével a kiválasztott jellemző grafikonjai a teljes 90-es vizsgálatot igénylik. A statisztikai határok, a specifikációs határok és a célsáv egymástól külön kezelendők, akkor is, ha a grafikon jelmagyarázatában mindkettő UCL/LCL néven látszik.

## 9. Módszerállandók és szerkeszthető beállítások

Az állandók a `FICHIER DE MESU` lapon találhatók. A 10 × 3 × 3 terv rögzített; a darab-, operátor- vagy ismétlésszám önkényes átírásával nem lesz érvényes másik vizsgálati terv.

| Jel / English | Cella | Alapérték | Szerep |
| --- | --- | --- | --- |
| K1 / Repeatability constant | D233 | 0,5908 | EV a három ismétlés terjedelméből. |
| K2 / Reproducibility constant | D234 | 0,5231 | AV a három operátorátlag eltéréséből. |
| K3 / Part variation constant | D235 | 0,3146 | PV a tíz darabátlag terjedelméből. |
| A2 / X-bar factor | D236 ← D283 | 1,02 | ABERLINK X̄ szabályozási határ szorzója. |
| D3 / Lower range factor | D237 | 0 | ABERLINK alsó terjedelemhatár. |
| D4 / Upper range factor | D238 ← D284 | 2,57 | ABERLINK felső terjedelemhatár. |
| Study spread multiplier | D239 | 6 | 1σ komponensekből 6σ szélesség a %tűréshez. |
| d2 / Expected range factor | D240 | 1,693 | EMP újramérési szórás: R̄/d2. |
| d3 / Range SD factor | D241 | 0,8884 | Terjedelmek szórásbecslése. Nem a nagybetűs D3. |
| H / EMP limit factor | D242 ← D282 | 2,38 | EMP operátorhatárok szorzója; 3 is beállítható. |
| p / Number of parts | D243 | 10 | Darabszám. |
| r / Repetitions | D244 | 3 | Ismétlések száma operátoronként és darabonként. |
| a / Appraisers | D245 | 3 | Operátorok száma. |
| Control limit method | D281 | ABERLINK | ABERLINK vagy `3 sigma` X̄/R módszer. |
| H | D282 | 2,38 | Szerkeszthető EMP határtényező. |
| A2 | D283 | 1,02 | Szerkeszthető X̄ tényező. |
| D4 | D284 | 2,57 | Szerkeszthető R tényező. |
| Min. outside X̄ fraction | D285 | 50% | Darabmegkülönböztetés diagnosztikai határa. |
| ndc factor | D286 | 1,41 | ndc nyers szorzója. |
| TW override | F288-tól | üres | Opcionális, jóváhagyott pozitív szélesség, jellemzőnként. |
| q | F320-tól | üres | Műszerfelbontás, jellemzőnként. |
| Possible error factor | D323 | 1,34 | Rögzített EMP szorzó, nem elfogadási határ. |
| Independent sample SD | F324-tól | üres | Reprezentatív független mérések szórása az EMP-hez. |
| Target Cpk | `GRAPHIQUES MSA!B2` | 1,67 | Csak a konfigurálható R&R változatban. |

Az editálható D281:D286 paraméterek, valamint a jellemzőnkénti opcionális bemenetek módosítása előtt dokumentáld az eljárást és az értékek forrását. A builder új importja a három opcionális jellemzőbemenetet törli, így korábbi értékek nem öröklődnek automatikusan. A sablonban hivatkozott ABERLINK példa: `perpendicularity_10200.R&R.MSA ABERLINK 2D 25,722.xls`; annak külön validálása nem része ennek a leírásnak.

## 10. Hogyan használd a mutatókat a gyakorlatban?

| Megfigyelés | Első vizsgálati irány | Mit ellenőrizz még? |
| --- | --- | --- |
| Magas EV, alacsony AV | Újramérés, kontaktus, befogó, mérőeszköz, mérési környezet | R kártya, q, σe, egyedi mérési körök |
| Magas AV vagy relatív bias | Eltérő beállítás, pozicionálás, mérési módszer, oktatás | Operátorátlagok, relatív eltérések, EMP statisztikai kártyák, etalonvizsgálat |
| Magas %GRR/tűrés | A mérési zaj túl nagy a termék megengedett változásához képest | Specifikáció helyessége, EV/AV megoszlása, döntési kockázat |
| Alacsony %GRR/tűrés, magas %GRR/study | Szűk darabminta vagy a tényleges különbséghez képest nagy zaj | PV, ndc, DR, SICC, reprezentatív mintavétel |
| ndc < 5, alacsony DR vagy SICC | A termékkülönbségek nehezen láthatók a mérési zaj mellett | Független termékszórás, műszerfelbontás, R kártya, X̄ határon kívüli arány |
| R kártya UCL feletti pont | Egy adott darab ismétlése rendellenesen szóródik | Nyers mérési napló, darabazonosság, kontaktus vagy kezelési probléma |
| Minden mérés egyforma | Felbontási korlát, nem változó minta, beragadt adat vagy valóban változatlan eredmény | Forrásadat, műszer, ismert eltérésű darabok; ne értékeld 0% alapján alkalmasnak |
| Magas összevont Cpk-szerű érték, rossz GRR/study | A nyers mutató nem mutatja a jel/zaj elkülönítését | MSA és független gyártási Cpk külön értékelése |
| Alacsony valódi gyártási Cpk/Ppk, megfelelő MSA | A folyamat szórása vagy központosítása nem megfelelő | Gyártási minták, folyamatstabilitás, Cpl/Cpu és Cp |

### 10.1. Számolt példa a két átadott fájl első jellemzőjéből

A `Q101_1_R` jellemző F oszlopának adataiból (LSL = 16, USL = 24, TW = 8; a három opcionális felülírás üres) a fenti képletekkel külön számítva, kerekítve:

| Mutató | Példaérték | Értelmezés |
| --- | ---: | --- |
| X̄̄ | 20,3676 | A 90 alapmérés középértéke. |
| R̄ | 0,33045 | Az ismétlések átlagos terjedelme. |
| EV / AV / PV | 0,19523 / 0,01775 / 0,00810 | Az ismételhetőségi komponens dominál. |
| GRR / TV | 0,19603 / 0,19620 | A vizsgálat szórásának szinte egésze mérési variáció. |
| Legacy %GRR/tűrés | 12,65% | Legacy felülvizsgálati tartomány. |
| MSA4 %GRR/tűrés | 14,70% | Modern felülvizsgálati tartomány. |
| MSA4 %GRR/study | 99,91% | Nem alkalmas a vizsgálati variáció alapján. |
| GRR %contribution | 99,83% | A becsült variancia túlnyomó része a GRR. |
| ndc / nyers ndc | 1 / 0,0583 | A sablon minimum 1 kategóriát jelez. |
| DR / SICC | 0,8838 / −0,1229 | Gyenge elkülönítés, a SICC negatív értéke megmarad. |
| Nyers átlag / mintaszórás | 20,3629 / 0,14211 | A 100 hely közös leíró statisztikája. |
| Összevont index (csak célváltozat) | 8,5311 | Magas, de nem gyártási képességi bizonyíték. |

Ez jól szemlélteti, miért kell egyszerre több mutatót értékelni: egy tűréshez viszonyítva felülvizsgálandó mérőrendszer a darabok megkülönböztetésére ettől még nem alkalmas a vizsgált mintában. A példa az XLSX-ben tárolt számokból reprodukált számítás; az adatok fizikai eredete és mérési körülményei nem igazoltak. Nem hivatalos mérőrendszer-minősítés.

## 11. Matematikai jelölések – EN / HU

| Jel | English | Magyar |
| --- | --- | --- |
| xᵢ | Individual measurement | Egyedi mérés |
| x̄, X̄ | Sample / subgroup mean | Minta- vagy alcsoportátlag |
| X̄̄ | Grand mean | Főátlag |
| μ | Population mean | Sokasági átlag |
| s / σ | Sample / population standard deviation | Minta- / sokasági szórás; σ becslésként is szerepel |
| s² / σ² | Variance | Variancia, négyzetes mértékegységben |
| n | Sample size / nominal value | Mintaszám vagy névleges érték, a képlet környezetétől függően |
| p, r, a, P | Parts, repetitions, appraisers, readings per part | Darabszám, ismétlésszám, operátorszám, darabonkénti mérésszám |
| R / R̄ / Rp | Range / average range / range of part means | Terjedelem, átlagterjedelem, darabátlagok terjedelme |
| Xdiff | Range of appraiser means | Operátorátlagok terjedelme |
| k | Multiplier | Általános szorzó |
| K1, K2, K3 / A2 / D3, D4 / d2, d3 / H | Method and chart constants | Az R&R, X̄/R és EMP tényezői, részletek a 9. fejezetben |
| σe / Ve | Retest SD / variance | Újramérési szórás / variancia |
| Sm | SD of part means | Darabátlagok mintaszórása |
| Vobs / Vtrue | Observed / estimated true product variance | Megfigyelt / becsült valódi termékvariancia |
| q | Instrument resolution | Műszerfelbontás |
| d | Distance to nearest specification | Az átlag távolsága a szűkebb oldali tűréshatártól |
| c, T | Target Cpk | Képességi cél |
| σallowed | Allowed standard deviation | A célhoz megengedett szórás |
| Lobs / Uobs | Observed lower / upper limit | Megfigyelt alsó / felső sávhatár |
| Ltarget / Utarget | Target lower / upper limit | Alsó / felső célsávhatár |
| floor(x), INT | Floor | Lefelé kerekítés egészre (ndc esetében pozitív arányból) |
| SE | Standard Error | Átlag vagy átlagterjedelem becsült szórása |

## 12. Fájlok, programok és státuszok – EN / HU

| Rövidítés | English | Magyar jelentés |
| --- | --- | --- |
| DCL | Measurement log | Mérési napló, `.dcl`; az eredeti betűszó feloldása nincs dokumentálva. |
| FCT | Functional Test | Funkcionális teszt |
| ICT | In-Circuit Test | Áramköri teszt |
| LED | Light-Emitting Diode | Fénykibocsátó dióda |
| CIE | International Commission on Illumination (Commission Internationale de l’Éclairage) | Nemzetközi Világítástechnikai Bizottság; xy színkoordináták |
| ID | Identifier | Azonosító, pl. termék vagy mérőeszköz |
| GEREMI | Legacy identifier label | A VALEO lap megőrzött azonosítómezője; a rövidítés feloldása nem igazolt. |
| EN / HU | English / Hungarian | Angol / magyar feliratok |
| A4 | A4 paper size | 210 × 297 mm papírméret |
| BASE | Base template | Kiinduló, nem átméretezett Excel-sablon |
| QS-9000 / QS9000 | QS-9000 Quality System Requirements | Korábbi autóipari követelményrendszer; legacy lapnév |
| CAPA | Legacy capability sheet label | Ebben a munkafüzetben képességvizsgálati munkalapnév, nem Corrective and Preventive Action eljárás. |
| XLS / XLSX | Excel workbook | Régi bináris / XML-alapú Excel munkafüzet |
| CSV | Comma-Separated Values | Elválasztójeles szöveges adatok |
| TXT | Text file | Szövegfájl |
| JSON | JavaScript Object Notation | Strukturált szöveges konfiguráció |
| EXE | Executable | Futtatható Windows program |
| NAS | Network-Attached Storage | Hálózati adattároló |
| UTF-8 | Unicode Transformation Format, 8-bit | Karakterkódolás |
| BOM | Byte Order Mark | Kódolási jelölés a fájl elején |
| XML / OOXML | Extensible Markup Language / Office Open XML | Jelölőnyelv és Office-fájlformátum |
| SHA-256 | Secure Hash Algorithm, 256-bit | Ellenőrző digitális lenyomat |
| regex | Regular Expression | Név- vagy szövegminta-illesztés |
| N/A / #N/A | Not Applicable / Not Available | Nem értelmezhető, nem elérhető; grafikonon szándékosan kihagyható pont. |
| NaN | Not a Number | Nem numerikus, hiányként kezelhető adat |
| NOM_NOM | Nominal field placeholder | Névleges mező helykitöltője, külön tűrésértelmezéssel. |
| PASS / FAIL | Pass / Fail | Mérési státusz, nem önálló statisztikai minősítés. A tényleges numerikus FAIL érték megőrzendő. |
| CAPABLE / REVIEW REQUIRED / NOT CAPABLE | Capability assessment | Alkalmas / felülvizsgálandó / nem alkalmas |
| SYNTHETIC TEST ONLY | Synthetic test only | Kizárólag elkülönített szoftverteszt céljára |
| seed | Random seed | Reprodukálható véletlen generálás kezdőértéke |

### 12.1. Import- és auditjelzések

| Státusz | Mit jelent / teendő? |
| --- | --- |
| `EXCLUDED_NONMEASUREMENT` | Nem numerikus mérési jellemzőként besorolt rekord; ne számolj belőle képességet. |
| `INCOMPLETE_OR_NONNUMERIC` | Hiányos vagy nem numerikus adat; ellenőrizd a forrásokat és a helyeket. |
| `REVIEW_LIMITS` | A specifikáció értelmezése felülvizsgálandó. |
| `NUMERIC_WITHOUT_TWO_SIDED_TOLERANCE` | Numerikus mérés, de nincs érvényes kétoldali specifikáció; egyes MSA mutatók ettől még értelmezhetők. |
| `ZERO_WIDTH` | Nulla szélességű tűrés, a tűrésarány és kétoldali képesség nem értelmezhető. |
| `INSUFFICIENT_OR_CONSTANT` | Nem elég adat vagy állandó mintasor a Cpk számításához. |
| `NO_NUMERIC_SPEC` | Nincs megfelelő numerikus specifikáció. |
| `NUMERIC_CANDIDATE` | Numerikusan feldolgozható jelölt, nem jóváhagyás. |

A `rr_sources.csv` és a rendezési manifest a mérési helyek visszakövetésére, az `rr_limit_audit.csv` a határértelmezés, az `rr_characteristic_audit.csv` a teljesség és a besorolás ellenőrzésére szolgál. A Cpk hasonló ellenőrző fájljai: `cpk_sources.csv`, `cpk_dcl_filter_audit.csv`, `cpk_limit_audit.csv`, `cpk_characteristic_audit.csv`. A `merged.txt`, `limits.txt` és R&R esetén az `output_multi_col.txt` az importált adatok ellenőrzéséhez használható. A 100 helyes importteljesség és a 90 helyes R&R számítási teljesség két külön ellenőrzés. A `--allow-incomplete` csak előnézeti használatra való; a dokumentált Rev. 4 pozícióeltolódási kockázat miatt a hiányzó helyeket különösen gondosan ellenőrizd.

A munkalapok belső neveit, a `CpkSource` táblát, a választócellákat és a builder hivatkozási szerkezetét ne nevezd át önkényesen. Az auditprogramok `_SYNTHETIC_TEST_ONLY` másolatai nem használhatók termékfelszabadításra vagy valós mérési bizonyítékként.

## 13. Ellenőrzési korlátok és források

A képletek ellenőrzése a két megadott magyar R&R XLSX belső XML-adatain, képletcella-hivatkozásain és diagram-adatsorain alapul. A konfigurálható sablonban 20 513, a 6sigma sablonban 19 807 képletcella van (a megosztott képletek követőcelláival együtt). A leírás az egyedi számítási típusokat dokumentálja, nem ismétli meg mind az 50 jellemző azonos szerkezetű képleteit. A Cpk-fejezet a repository dokumentációjára támaszkodik, mert Cpk XLSX nem állt rendelkezésre.

A két R&R fájlban ellenőrzendő örökölt szerkezeti problémák:

- Mindkettőben 55 munkafüzetben definiált névből 54 tartalmaz `#REF!` hivatkozást (pl. `_Dist_Bin`, `_MAC1`, `_TAB1`). A megvizsgált közvetlen képletszövegekben nem volt explicit `#REF!`, de ez nem igazolja, hogy a hibás nevek minden Excel-funkcióban ártalmatlanok. Ellenőrizd a Névkezelőt és a tényleges működést.
- Az első VALEO blokk fejléce a `RECAPITULAT!K1:K3` cellákat más jelentéssel veszi át: a dátumfelirat N1 cellája K3-ra mutat (mérőeszköz-azonosító), az eszközfelirat N2 cellája K1-re (terméknév), a GEREMI mező K2-re (termékazonosító). A recap valódi dátummezője K4. A legacy fejlécet nyomtatás előtt ellenőrizni kell.
- A legacy hiányadat-kezelés és minősítés nem egyenértékű a modern blokkéval. A modern grafikonon a kiválasztott indexet, a specifikációt, a statisztikai határokat és a célsávot külön ellenőrizd.

A megadott fájlok képleteinek statikus áttekintése és a példaszámítás nem helyettesíti a Microsoft Excel teljes újraszámolását, a dinamikusan generált riport ellenőrzését, az EN sablonok vizsgálatát vagy a nyomtatási próbát. A távoli `templates.zip` tartalmának és a helyi két XLSX egyezőségének ellenőrzése nem történt meg. Ez dokumentáció, nem sablonjavítás vagy MSA-tanúsítás.

**Források:**

- [README.md](README.md) – projekt, bemenetek elkülönítése, Rev. 4 működés.
- [README_CPK.md](README_CPK.md) – Cpk/Ppk képletek, tűréspolitika, audit, célgrafikonok.
- [README_RANDR.md](README_RANDR.md) – R&R terv, legacy és MSA4, EMP, import, dinamikus layout.
- [README_TEMPLATES.md](README_TEMPLATES.md) – sablonváltozatok és ellenőrzési lépések.
- A korábbi `ABBREVIATIONS.md` EN/HU terminológiája és a két, az 1.1. fejezetben megnevezett átadott XLSX (közvetlen képlet- és diagramellenőrzés, 2026-12-15).

---

[Főoldal](README.md) · [Cpk – 101](README_CPK.md) · [Gage R&R – 101](README_RANDR.md) · [Excel-sablonok](README_TEMPLATES.md)

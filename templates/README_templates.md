# Excel-sablonok – 101

A kétféle Cpk-sablon ugyanazokat a képességmutatókat számolja. A kétféle R&R-sablonban is azonosak az alapvető R&R-képletek. A különbség főként a grafikonok határaiban van: a 6σ változat a megfigyelt szórást, a cél-Cpk-s változat a megengedett szórást mutatja. Az EMP az R&R mellett további információt ad a mérőrendszerről.

A sablonok magyar és angol nyelven is használhatók. Az angol Cpk-fájlok neve `_EN` végződésű is lehet. A program a konkrét fájlnevet keresi, nem a munkafüzet nyelve alapján választ. Az angol és magyar szakkifejezéseket a [rövidítések jegyzékében](../ABBREVIATIONS.md) találod.

## 1. Melyik Excel mire való?

| Alapfájl | Nyelv | Grafikonok |
| --- | --- | --- |
| `base_Cpk_6sigma.xlsx` | EN | Megfigyelt átlag ±3s |
| `base_Cpk_6sigma_HU.xlsx` | HU | Megfigyelt átlag ±3s |
| `base_Cpk_configurable_target.xlsx` | EN | Cél-Cpk szerinti megengedett sáv |
| `base_Cpk_configurable_target_HU.xlsx` | HU | Cél-Cpk szerinti megengedett sáv |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Statisztikai határok és EMP |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Statisztikai határok és EMP |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Célsávok, statisztikai határok és EMP |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Célsávok, statisztikai határok és EMP |

A `cpkmain.py` hálózati alapértelmezett fájlneve `base_Cpk_configurable_target_EN.xlsx`. A táblázatban szereplő angol Cpk-sablonok `_EN` nélküli néven is előfordulnak. Mindig a tényleges fájlnevet add meg.

Az angol és a magyar változat ugyanazt számolja. A munkalapneveket, belső táblaneveket, cellacímeket és képleteket ne változtasd meg, mert a Python-program ezek alapján találja meg a megfelelő adatokat.

## 2. Így válassz sablont

A GitHub-tároló gyökeréből, PowerShellben, a tényleges fájlnévvel:

```powershell
python .\cpkmain.py --root "C:\CPK" --template ".\templates\base_Cpk_configurable_target_HU.xlsx"
python .\rrmain.py --root "C:\RR\rr_rounds" --template ".\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx"
```

| Program | Keresés `--template` nélkül |
| --- | --- |
| [`cpkmain.py`](../cpkmain.py) | Script/EXE mellett `base_Cpk_configurable_target_HU.xlsx`, majd `base_Cpk_configurable_target.xlsx`; ha egyik sincs, a NAS `cpk&randr\to_be_used\base_Cpk_configurable_target_EN.xlsx` fájlja. |
| [`rrmain.py`](../rrmain.py) | Script/EXE mellett `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`; ennek hiányában az azonos nevű fájl a NAS `cpk&randr\to_be_used` mappájában. |

A programok nem keresnek automatikusan a `templates/` almappában. Vagy add meg a pontos elérési utat a `--template` kapcsolóval, vagy tedd a sablont a program mellé. Relatív útvonalnál a terminál aktuális mappája számít. A sablonfájl és a kimeneti Excel nem lehet ugyanaz a fájl. A sablonban esetleg benne maradt mérések nem az új vizsgálat eredményei.

## 3. Cpk – felépítés és képletek

| Munkalap / hely | Tartalom |
| --- | --- |
| `trial5` | A BASE forráslapja, a program átnevezi a terméknévre. |
| `CpkSource` | Belső táblanév, `M1:N2`; oszlopok: `Product ID`, `Worksheet name`. N2 a generált lap neve. |
| `A5:L1000` | Legfeljebb 996 jellemző elemzése. |
| `M5:O1000` | Jellemzőnév, LSL és USL. |
| `Q5:HH1000` | Legfeljebb 200 mintahely soronként. |
| `Characteristic chart` | Változatlan belső lapnév. B3: sorszámozott jellemzőválasztó. |
| `Characteristic chart!B8` | Konfigurálható cél-Cpk, alapérték 1,67. |

A program a teljes numerikus mintából `STDEV`-vel számol mintaszórást. A két sablon képességi indexei ugyanazok:

$$
C_p=\frac{USL-LSL}{6s},\quad C_{pl}=\frac{\bar x-LSL}{3s},\quad C_{pu}=\frac{USL-\bar x}{3s}.
$$

$$
C_{pk,Excel}=\max(0,\min(C_{pl},C_{pu})).
$$

Egyoldali tűrésnél a megadott határhoz tartozó Cpl vagy Cpu használható. Ha nem számítható pozitív szórás, nincs képességmutató. Nulla szélességű tűrésnél, kizárt jellemzőnél vagy hiányos, nem teljesen numerikus mintánál sem készül képességmutató. A program a teljes minta szórásából számol, így a mutató Pp/Ppk jellegű. Az Excel a negatív Cpk-t nullaként jeleníti meg a jelenlegi képlet miatt.

## 4. R&R – két számítás egy munkafüzetben

Az öt eredeti munkalap neve minden nyelven ugyanaz:

| Munkalap | Szerep |
| --- | --- |
| `CAPA VALEO` | Régi 5,15σ számítás. |
| `CAPA QS9000` | Régi összetevők és tűréshez viszonyított százalékok. |
| `RECAPITULAT` | Régi összesítés, K1:K4 fejléc, M8:M57 a jellemzők teljes listában elfoglalt sorszámai. |
| `FICHIER DE MESU` | Nyers mérés, 6σ Average & Range, EMP és konstansok. |
| `GRAPHIQUES MSA` | A választott jellemző eredményei és diagramjai. |

Az `RR NONMEASUREMENT` nem BASE munkalap: az `rrmain.py` szükség esetén a kizárt folyamatlépések és kategóriák nyers értékeihez hozza létre. A `SYNTHETIC TEST AUDIT` szintén nem BASE lap; csak a külön megjelölt tesztmásolatba kerül.

A `FICHIER DE MESU` lapon 50 jellemző fér el (`F:BC`). Az 1–4. sorba a név, LSL, USL és mértékegység kerül. Az 5–94. sor tartalmazza az R&R 90 mérését, a 95–104. sor további 10 mérést, amelyet az R&R nem használ. A sorrendet az [R&R leírás](../README_RANDR.md#1-gyors-indítás) mutatja. A két számítás eltérő szórásszorzókkal dolgozik:

| Mennyiség | 5,15σ – régi | 6σ módszer, 1σ összetevők |
| --- | --- | --- |
| EV | $3.05\bar R$ | $0.5908\bar R$ |
| AV | $\sqrt{\max(0,(2.70X_{diff})^2-EV^2/30)}$ | $\sqrt{\max(0,(0.5231X_{diff})^2-EV^2/30)}$ |
| PV | $1.62R_p$ | $0.3146R_p$ |
| GRR | $\sqrt{EV^2+AV^2}$ | $\sqrt{EV^2+AV^2}$ |
| %GRR (tűrés) | $100GRR/TW$ | $600GRR/TW$ |

A 6σ számításnál a GRR egy szórásnyi érték, ezért a tűréshez viszonyításhoz még meg kell szorozni hattal. A régi módszer konstansaiban már benne van az 5,15-ös szorzó. A két eredmény aránya megközelítőleg 6/5,15 ≈ 1,165; a konstansok kerekítése miatt lehet kisebb eltérés. A vizsgálati szóráshoz viszonyított R&R: $100GRR/TV$, ahol $TV=\sqrt{GRR^2+PV^2}$. Variancia-hozzájárulás: $100GRR^2/TV^2$. NDC: $\max(1,\lfloor kPV/GRR\rfloor)$, ha a GRR pozitív.

A `RECAPITULAT` lapon a régi, a `GRAPHIQUES MSA` lapon a 6σ eredmény látható. Mindig nézd meg, melyiket olvasod. Egyoldali tűrésnél az üres határ nem feltétlenül nulla. A 6σ képlet a 288. sorban megadott pozitív tűrésmező-szélességet használja, egyébként az érvényes alsó és felső határ különbségét. A régi képlet ettől eltérhet.

### 4.1. Sárga cellák – itt lehet beállítani, nem a képletekben

| `FICHIER DE MESU` cella | Alap | Választható / jelentés |
| --- | --- | --- |
| D281 | ABERLINK | `ABERLINK` / `3 sigma`, X̄/R határképletek. |
| D282 | 2,38 | 2,38 / 3,00, EMP H tényező. |
| D283 | 1,02 | 1,02 / 1,023, A2. |
| D284 | 2,57 | 2,57 / 2,58, D4. |
| D285 | 50% | Minimális X̄-kártyán kívüli hányad. |
| D286 | 1,41 | 1,41 / 1,414214, NDC szorzó. |
| F288:BC288 | üres | Pozitív, indokolt tűrésmező. |
| F320:BC320 | üres | Műszerfelbontás a méréssel azonos egységben. |
| F324:BC324 | üres | Reprezentatív független termékminta szórása. |

`GRAPHIQUES MSA!B3` jellemzőválasztó, konfigurálható sablonban `B2` a cél-Cpk (alap 1,67). A program a közös konstansokat megtartja, a jellemzőnként megadható 288., 320. és 324. sort az új riport készítésekor kiüríti. A rögzített K1–K3 és a darab/operátor/ismétlés számok a 10×3×3 tervhez tartoznak.

> [!IMPORTANT]
> Geometriai tűrésnél először nézd meg a rajzot és azt, hogy mit ad vissza a mérőprogram. Ha a pozíciótűrés Ø5 mm, a megengedett henger sugara 2,5 mm. Ha a mérőprogram az eltérést a középponttól mért távolságként adja meg, 2,5 mm a felső határ. Ha átmérőben adja meg, akkor 5 mm. A tűrésmező szélességét csak akkor írd be a 288. sorba, ha tudod, melyik értelmezés szerint történik a mérés, és az alsó határ is egyértelmű.

### 4.2. EMP

Az EMP az R&R mellett futó kiegészítő vizsgálat. A 290–312. és 320–325. sor az ABERLINK-féle számításokat tartalmazza. Az újramérési szórás $\sigma_e=\bar R/1.693$, az újramérési variancia $V_e=\sigma_e^2$. Ha nincs külön termékminta, a darabátlagok $S_m$ mintaszórása alapján becsüli a megfigyelt varianciát. Egy darabhoz $P=9$ mérés tartozik:

$$
V_{obs}=S_m^2+\frac{P-1}{P}V_e,\quad DR=\sqrt{\max(0,2V_{obs}/V_e-1)},\quad SICC=1-V_e/V_{obs}.
$$

Ha megadod a független termékminta pozitív szórását, annak négyzete lesz a $V_{obs}$. Az operátorok átlagai és terjedelmei közötti eltéréseket a DR, a SICC és az NDC mellett együtt érdemes nézni. A [részletes R&R leírás](../README_RANDR.md#5-hogyan-számoljuk-az-rr-t) bemutatja a képleteket és a határok értelmezését.

## 5. Mit jelent a 6σ és a konfigurálható célsáv?

![Stabilitás és a specifikációhoz viszonyított eltérés](../docs/images/szabalyozott-folyamat.png)

A 6σ nyers mérési grafikon a ténylegesen mért átlag és szórás alapján rajzolja ki a $\bar x\pm3s$ sávot. A cél-Cpk-s változat azt számítja ki, mekkora szórás lenne megengedhető. Ehhez az átlag és a legközelebbi tűréshatár közötti pozitív távolságot ($d$), valamint a pozitív cél-Cpk értékét ($c$) használja:

$$
\sigma_{allowed}=\frac{d}{3c},\qquad L_{target}=\bar x-3\sigma_{allowed},\qquad U_{target}=\bar x+3\sigma_{allowed}.
$$

Az R&R cél-Cpk-s sablonjában az alcsoportok és operátorok átlagainak célsávját a megengedett szórásból, $\sqrt{3}$, illetve $\sqrt{30}$ osztóval számoljuk. A terjedelemkártya határai továbbra is statisztikaiak. ABERLINK módban az átlagkártya határa $\bar{\bar X}\pm A_2\bar R$, a terjedelemkártyáé 0 és $D_4\bar R$; 3 sigma módban az EV alapján számolunk. Az R&R mind a 100 adatából számolt összesített képességarány nem külön termelési Cpk-vizsgálat. A célsáv önmagában nem bizonyítja a mérőrendszer alkalmasságát.

## 6. Nyomtatás A4-re

A riportkészítő program állítja be az Excel nyomtatási tartományait. Nyisd meg az elkészült fájlt, várd meg az újraszámolást és ellenőrizd a nyomtatási képet. A nyers mérési adatok és a grafikonok segédtáblázatai nem részei az alap nyomtatási területnek.

| Riport | Tájolás | Tartomány |
| --- | --- | --- |
| Cpk grafikon | A4 fekvő | `Characteristic chart!A1:L31`, 1×1 oldal |
| Cpk terméklap | A4 fekvő | `A1:L<utolsó sor>`, 1 oldal széles, ismételt 1–4. fejlécsor |
| R&R grafikon és eredménylap | A4 álló | `GRAPHIQUES MSA`, különálló nyomtatási tartományok, 85% skála |

R&R nyomtatási tartományok a jelenlegi `rrmain.py` alapján (nem garantált fizikai oldalszám vagy Excel-oldalsorrend):

| Tartomány | Tartalom |
| --- | --- |
| `A1:C31`, `A32:C60` | R&R fő eredmények, kiegészítő statisztika |
| `U1:AD44` | Alcsoportátlagok és terjedelmek |
| `U45:AD88` | Operátor-összehasonlítás |
| `U89:AD132` | Operátor terjedelmek, variáció |
| `U133:AD175` | Nyers mérések |
| `A230:C261` | EMP eredmények |
| `U229:AD268` | EMP diagramok |
| `U269:AD291` | Külön statisztikai átlagábra, csak konfigurálható változat |

A 6σ sablonhoz 8, a cél-Cpk-s sablonhoz 9 A4-es oldalt terveztek. A tényleges oldaltörés és sorrend az Excel és a nyomtató beállításaitól is függ. A program szükség esetén az EMP-rész sorainak magasságát és a nyomtatott megjegyzések cellaösszevonásait is beállítja.

## 7. Tesztmásolatok és az eredeti sablon megőrzése

A [`cpk_measurement_audit.py`](../cpk_measurement_audit.py) és [`rr_measurement_audit.py`](../rr_measurement_audit.py) külön megjelölt `_SYNTHETIC_TEST_ONLY.xlsx` másolatot készíthetnek. Az eredeti munkafüzet változatlan. Az eredeti lapok szerkezetét, képleteit, diagramjait és nyomtatási elrendezését az XLSX belső fájljainak célzott módosításával őrzik meg; a végére `SYNTHETIC TEST AUDIT` lap kerül, a nyomtatáshoz kétnyelvű tesztfigyelmeztetéssel. A forrásfájl lenyomata és a változtatások visszakereshetők az auditban.

A tesztmásolat nem valódi mérési jegyzőkönyv, nem éles sablon és nem használható termékfelszabadításhoz. A szimuláció eredménye a program és a képletek ellenőrzésére szolgál. Excelben az újraszámolást és a nyomtatási képet külön ellenőrizd.

---

[Repo főoldala](../README.md) · [Cpk 101](../README_CPK.md) · [R&R 101](../README_RANDR.md)

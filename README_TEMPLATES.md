# Bázis Excel – átírtam, elmentettem, mégis a régi jön fel

**Ezmiez rev1.1** · [Főoldal](README.md) · [Kézikönyv](MANUAL.md)

Ha egész délelőtt szerkesztgetted a bázist, délután meg ugyanaz a régi grafikon jön fel, először a teljes útvonalat nézd meg. Lehet ugyanilyen nevű fájl a gépeden és a hálózaton is.

## A rev1.1 miatt új bázis kell?

A meglévő, jóváhagyott bázisaidat használd tovább. A rev1.1-ben az ablak és a próbaadatok kezelése változott. A számításokat, a sablonok nevét és a feltételes formázást békén hagytuk.

| Mit szeretnél? | Mit nézz meg? |
| --- | --- |
| Riport valódi mérésből | **RIPORT KÉSZÍTÉSE → Mért adatok**. Az **Excel-sablon** mezőben nézd meg a fájl útvonalát. |
| Szimuláció a teszter CSV-jéből | **CSV-próba**. Ugyanazt a jóváhagyott Cpk- vagy R&R-bázist válaszd. A kész próba neve `SYNTHETIC_TEST_ONLY` kezdetű. |
| Már kész a riport | **AUDIT**. Itt magát a riportot add hozzá. A program új összesítőt készít, a meglévő füleket megtartja. |

A két összesítős R&R-bázisban a **RECAPITULAT** és a **RECAPITULAT MSA4** egymás mellett van. Egy régi, egyfüles összesítőt tartalmazó riport auditja után se keress benne utólag hozzáadott MSA4-lapot.

## Hova tegyem a hét fájlt?

A program mellé csinálj egy `templates` mappát, a saját bázisaidat oda másold. Ha letöltötted harmadszor is, jó eséllyel ott virít a név végén a `(2)`. A programnak az már másik fájl. Mielőtt átnevezed, nézd meg, mi van a régi példányban. Hátha pont azt használja mindenki.

### Cpk

| Menü | Fájlnév | Nyelv | Típus |
| ---: | --- | --- | --- |
| 1 | `base_Cpk_6sigma_EN.xlsx` | EN | Megfigyelt átlag ± 3s, fix 1,67-es küszöb |
| 2 | `base_Cpk_configurable_target_EN.xlsx` | EN | Beállítható cél-Cpk |
| 3 | `base_Cpk_configurable_target_HU.xlsx` | HU | Beállítható cél-Cpk |

### R&R

| Menü | Fájlnév | Nyelv | Típus |
| ---: | --- | --- | --- |
| 1 | `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | Fix 6σ, MSA4, EMP |
| 2 | `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | Fix 6σ, MSA4, EMP |
| 3 | `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Beállítható cél-Cpk, MSA4, EMP |
| 4 | `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Beállítható cél-Cpk, MSA4, EMP |

Ha a sajátodat akarod kipróbálni, a `--template` után írd be az egész útvonalat a fájlnévvel együtt. Ha csak a nevét adod meg, az első találat nyer. Ebben a sorrendben keresi.

1. Közös hálózati könyvtár vagy a `--template-dir` paraméterben megadott hely.
2. A script vagy EXE saját mappája.
3. Az előző mappa `templates/` alkönyvtára.

`NOT FOUND`, pedig ott van az orrod előtt? Kapcsold be a fájlnévkiterjesztések megjelenítését is. Volt már szerencséd `valami.xlsx.xlsx` nevű Excelhez? Na, ezért. A négy példa közül azt futtasd, amelyik neked kell.

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK"
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds"
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template-dir "D:\Approved templates" --template base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

| Kapcsoló | Feladat |
| --- | --- |
| `--root PATH` | Mérési gyökérmappa. |
| `--template PATH` | Közvetlen XLSX útvonal vagy feloldható támogatott fájlnév. |
| `--template-dir PATH` | Elsődleges sablonkeresési mappa. |
| `--check` | Cpk és R&R bemeneti ellenőrzése sablon és riport nélkül. |
| `--no-pause` | A futás végén nincs billentyűre várás. Nem szünteti meg az egyéb kérdéseket. |

## Honnan látom, hogy a jó változatot kaptam?

A táblázatban munkafüzetenként látod a szabályok és a grafikonok számát. Az R&R második összesítőjén kilenc színezési szabály van. Ezeket is beleszámoltuk.

| BASE | Feltételes szabályok száma | Grafikonok |
| --- | ---: | ---: |
| `base_Cpk_6sigma_EN.xlsx` | 29 | 1 |
| `base_Cpk_configurable_target_EN.xlsx` | 32 | 1 |
| `base_Cpk_configurable_target_HU.xlsx` | 32 | 1 |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | 120 | 9 |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | 120 | 9 |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | 129 | 10 |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | 129 | 10 |

Attól, hogy darabra megvan az összes színezési szabály, még lehet piros az egész hóbelevanc. Fogj egy üres tesztmásolatot, Excelben írj be egy határon lévő értéket, aztán egy éppen kívül esőt. Nézd meg mindkettőt. Éles méréshez ne nyúlj.

## Hol van a célérték?

A beállítható bázisban a grafikon fülén keresd. Cpk-nál **B8**, R&R-nél **B2**. Ha R&R-ben átírod a cél-Cpk-t, és a GRR továbbra is 10 meg 30%-nál vált színt, akkor minden rendben. Az a két határ ettől nem változik.

### Cpk

| Elem | Hely |
| --- | --- |
| Forrásazonosító tábla (`CpkSource`, `Product ID`, `Worksheet name`) | `trial5!M1:N2` |
| Termék, eszköz, dátum | `trial5!C2`, `C3`, `I3` |
| Eredmények, előkészített sorok | `trial5!A5:L1000` |
| Jellemzőnév, LSL, USL | `trial5` M, N, O oszlop |
| Nyers mérési mátrix | `trial5` Q:HH oszlop |
| Kiválasztott jellemző | `Characteristic chart!B3` |
| Kiválasztott Cpk | `Characteristic chart!B5` |
| Sávhatárok | `Characteristic chart!F7`, `H7` |
| Cél-Cpk, megengedett szórás, célértékelés | `Characteristic chart!B8`, `D8`, `F8` (konfigurálható változat) |
| Grafikon nyers adatai | `Characteristic chart!B34:B233` |

A `trial5` a sablonban lévő név. A riportban már a termék alapján elnevezett lapot keresd. Ezer jellemzőnél az utolsó sor az 1004. A négy utolsó sorhoz a program átveszi a szokásos cellastílust. A feltételes formázás már eleve odáig ér.

| Feltételes formázás (`trial5`) | Régi BASE | Új BASE és generált riport |
| --- | --- | --- |
| Cpk | `B5:B1000` | `B5:B1004` |
| Cp, Cpl, Cpu érvénytelenségi jelzés | `C5:E1000` | `C5:E1004` |
| Nyers mérések | `Q5:HH1000` | `Q5:HH1004` |

### R&R

| Munkalap | Szerep |
| --- | --- |
| `FICHIER DE MESU` | 100 mérési hely, MSA4 Average & Range, EMP, választható célmutatók. |
| `CAPA VALEO` | Legacy számítás és mérési blokkok (40 sor/jellemző). |
| `CAPA QS9000` | Legacy számítás (20 sor/jellemző). |
| `RECAPITULAT` | Legacy VALEO/QS9000 összesítés (5,15σ). |
| `RECAPITULAT MSA4` | MSA4 összesítés (6σ). K a tűrésarány, L a hozzá tartozó minősítés. |
| `GRAPHIQUES MSA` | Grafikonok és jellemzőválasztó. |
| `RR NONMEASUREMENT` | Szükség esetén a generátor által hozzáadott, elkülönített nem mérési adatok. |

A hat állandó lap nevét hagyd meg, magyar fájlban is. Régi, egy összesítős riportot is megnyithatsz. Abban az MSA4 összesítőt hiába keresed. Ha mindkettő kell, az eredeti DCL-ekkel és az új sablonnal készíts új riportot külön mappában.

| Hely | Tartalom |
| --- | --- |
| `FICHIER DE MESU`, 1–4. sor | Név, LSL, USL, egység |
| 5–94. sor | 90 alapmérés |
| 95–104. sor | 10 kiegészítő mérési hely |
| `D264` | Cél-Cpk átvétele, konfigurálható változatok |
| `D281` | Szabályozási módszer: `A2/D3/D4` vagy `3 sigma` |
| `D282` | EMP H, 2,38 |
| `D283` | A2, 1,02 |
| `D284` | D4, 2,57 |
| `D285` | Xbar határon kívüli minimális arány, 50% |
| `D286` | NDC szorzó, 1,41 |
| 288. sor | EMP külön tűrésmező |
| 320. sor | Mérőeszköz-felbontás |
| 324. sor | Független termékminta szórása |
| `RECAPITULAT!K1:K4` | Termék, azonosító, mérőeszköz, dátum |
| `RECAPITULAT`, M8-tól | Jellemzősorszám |
| `GRAPHIQUES MSA!B2`, `B3` | Cél-Cpk (konfigurálható BASE), jellemzőválasztó |
| `GRAPHIQUES MSA!B128:B227` | Kiválasztott jellemző 100 mérési helye |

### Meddig kell érnie az adatoknak?

Ötven jellemzővel indul a sablon. Az 51. már jó próba, mert az első új oszlopot és a két összesítő első új sorát is ellenőrizni tudod. Válaszd ki az utolsó jellemzőt a grafikonon is.

| Jellemzőszám | Mérési oszlopok | Összesítő sorok | Választó segédlistája |
| ---: | --- | --- | --- |
| 24 | F:AC | 8–31 | R5:R28 |
| 50 | F:BC | 8–57 | R5:R54 |
| 51 | F:BD | 8–58 | R5:R55 |
| 200 | F:GW | 8–207 | R5:R204 |
| 860 | F:AGG | 8–867 | R5:R864 |
| 1000 | F:ALQ | 8–1007 | R5:R1004 |

A színezést ezer jellemzőre készítették elő. A régi tartományok az akkori lapokra vonatkoznak. Az új fájlban mindkét összesítőn nézd meg a K és az L oszlopot.

| Munkalap | Régi BASE | Új BASE és generált riport |
| --- | --- | --- |
| `FICHIER DE MESU`, mérések | `F5:BC104` | `F5:ALQ104` |
| `RECAPITULAT` és `RECAPITULAT MSA4`, R&R % | `K8:K57` | `K8:K1007` |
| `RECAPITULAT` és `RECAPITULAT MSA4`, minősítés | `L8:L57` | `L8:L1007` |
| `CAPA VALEO`, eredmény | `D30:D1990` | `D30:D39990` |
| `CAPA VALEO`, minősítés | `F30:F1990` | `F30:F39990` |
| `CAPA VALEO`, nyers mérések | `D13:M39985` | `D13:M39985` |
| `CAPA QS9000`, eredmény | `I7:I987` | `I7:I19987` |

## Miért szürke, ha a mért érték pont nulla?

Nullát mért a gép. Jó? Ha 0 és 10 között kell lennie, persze. Ha az alsó és a felső határ is 0, akkor mit is mérünk tulajdonképpen? Lehet, hogy csak annyit kérdeztünk a tesztertől, hogy ki van-e kapcsolva valami. Nézd meg a tesztlépést. A 0 és 0 között nincs tűrésmező, amire képességet számolhatnál.

| Általános jelentés | Háttér |
| --- | --- |
| Megfelelő | Világoszöld `#E2F0D9` |
| Nem megfelelő | Világospiros `#FFC7CE` |
| Felülvizsgálandó, ahol van köztes értékelés | Világossárga `#FFF2CC` |
| Nem értékelhető | Világosszürke `#E7E6E6` |

| LSL | USL | Mérés | Elvárt jelzés |
| ---: | ---: | --- | --- |
| 0 | 10 | 5, 0 vagy 10 | Zöld |
| 0 | 10 | −1 vagy 11 | Piros |
| 0 | 0 | 0 | Szürke |
| 100 | 100 | 100 | Szürke |
| 10 | 0 | 5 | Szürke |
| — | — | 5 | Szürke |
| 0 | 10 | Hiányzik vagy nem numerikus | Szürke |
| — | 10 | 5 / 11 | Zöld / piros |
| 0 | — | −1 | Piros |

Ha ugyanaz a lépés kétféle határral szerepel, a riportkészítő megállhat, hogy megkérdezze, mit szeretnél.

| Válasz | Hatás |
| --- | --- |
| Y / I | Nyers megfigyelések megtartása numerikus értékelés nélkül az érintett jellemzőnél. |
| S / Enter | Jellemző kihagyása, pozíció megőrzése. |
| N | Riportkészítés megszakítása. |

### Cpk, ahol T a cél, a fix változatban 1,67

| Érvényes eredmény | Szín |
| --- | --- |
| Cpk ≥ T | Zöld |
| Cpk < T (negatív érték is) | Piros |
| Nem számítható vagy érvénytelen cél | Szürke |

### R&R

| Érvényes GRR | Értékelés | Szín |
| --- | --- | --- |
| < 10% | CAPABLE / ALKALMAS | Zöld |
| ≥ 10%, < 30% | REVIEW REQUIRED / FELÜLVIZSGÁLANDÓ | Sárga |
| ≥ 30% | NOT CAPABLE / NEM ALKALMAS | Piros |
| Nem számítható (vagy az adott mutatónál nincs variáció) | Nem értékelhető | Szürke |

**A feltételes formázást csak Excelben szerkeszd.** A Kezdőlapon nyisd meg a Feltételes formázás menüt, majd a Szabályok kezelését. Válaszd ki a teljes munkalapot. Nézd meg a tartományt, a képletet és a sorrendet. A Python nem hozhat létre, nem törölhet és nem méretezhet át szabályt.

## Mielőtt kiadod

1. Nyisd meg az elkészült riportot Excelben. Ha javítást ajánl fel, tedd félre a fájlt és a javítási naplót.
2. Számoltasd újra, mentsd, nyisd meg ismét. Hasonlítsd össze az első és utolsó mérést a DCL-lel. R&R-nél mindkét összesítőn ellenőrizd a K és L oszlopot.
3. Nézd meg a nyomtatási képet. Az aláírás, a jelmagyarázat és az utolsó sor is férjen el.
4. Futtasd a [Cpk](README_CPK.md) vagy az [R&R](README_RANDR.md) ellenőrzését. Próbáld ki újra a kapott másolaton is. A következő összesítőt új lapon kell megtalálnod.

| Riport | Grafikonlap generált nyomtatási beállítása |
| --- | --- |
| Cpk, mindhárom változat | A4 fekvő; `A1:L31`. Egy oldalra igazítva |
| R&R fix 6σ, EN/HU | A4 álló, 85%. Nyolc tervezett nyomtatási terület |
| R&R konfigurálható, EN/HU | A4 álló, 85%. Kilenc tervezett nyomtatási terület |

A [teendők között](TODO.md) látod, mi az, amit még valódi Excelben és a hálózati mappából is ki kell próbálni.

# Excel-sablonok – telepítés, kiválasztás és ellenőrzés

[Főoldal](README.md) · [Cpk](README_CPK.md) · [Gage R&R](README_RANDR.md)

## 1. A ZIP használata

A sablonok terjesztési archívuma: [templates.zip](templates.zip). Az XLSX-eket futtatás előtt ki kell bontani. A ZIP nem adható meg `--template` értékeként, és a builderek nem bontják ki maguktól.

PowerShell, a programkönyvtárból:

```powershell
Expand-Archive -LiteralPath .\templates.zip -DestinationPath .\template_extract
Get-ChildItem .\template_extract -Recurse -Filter *.xlsx | Select-Object FullName
```

A listában ellenőrizd, hogy az archívum tartalmaz-e belső `templates` könyvtárat. A megfelelő XLSX-eket helyezd a programkönyvtár `templates` almappájába (ne jöjjön létre véletlenül `templates/templates` szint), vagy add meg a tényleges abszolút fájlútvonalat. Meglévő sablonok felülírása előtt készíts mentést.

A GitHub ZIP fájl létezése ellenőrizhető; a távoli archívum fájljegyzéke és bináris tartalma nem volt olvasható a dokumentáció készítésekor. Az alábbi nevek a korábban átadott Rev. 4 csomag hét sablonjára vonatkoznak; kibontás után ellenőrizd őket. Nem feltételezünk nyolcadik, HU 6σ Cpk-sablont.

## 2. Sablonválasztás

| XLSX | Nyelv | Ábrázolás |
| --- | --- | --- |
| `base_Cpk_6sigma_EN.xlsx` | EN | Megfigyelt átlag ± 3s |
| `base_Cpk_configurable_target_EN.xlsx` | EN | Beállítható cél-Cpk sáv |
| `base_Cpk_configurable_target_HU.xlsx` | HU | Beállítható cél-Cpk sáv |
| `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx` | EN | MSA4 statisztikai grafikonok és EMP |
| `base_RR_6sigma_MSA4_A4_EMP_HU.xlsx` | HU | MSA4 statisztikai grafikonok és EMP |
| `base_RR_configurable_target_MSA4_A4_EMP_EN.xlsx` | EN | Célsáv, MSA4 statisztikai diagnosztika és EMP |
| `base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx` | HU | Célsáv, MSA4 statisztikai diagnosztika és EMP |

A nyelv a feliratokat, a grafikonváltozat a megjelenítés módját határozza meg. A cél-Cpk nem helyettesíti a statisztikai stabilitási határokat, és nem változtatja meg a tényleges mért adatokból számolt R&R-t vagy képességet.

Mindkét buildernél a legbiztosabb az explicit útvonal:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_6sigma_EN.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_configurable_target_MSA4_A4_EMP_HU.xlsx
```

### Automatikus keresés

- A GitHubon megtekintett Cpk-forrás a saját program/EXE könyvtárában keresi a `base_Cpk_configurable_target_HU.xlsx`, majd a régebbi `base_Cpk_configurable_target.xlsx` nevet; ezután a kódban beállított NAS-sablonra vált. Ebben a forrásváltozatban nincs `templates/` almappás keresés.
- A Rev. 4 R&R alapértelmezett neve `base_RR_6sigma_MSA4_A4_EMP_EN.xlsx`; keresés: program/EXE könyvtár → annak `templates/` almappája → beállított NAS.
- Az explicit `--template` felülírja az automatikus választást. Relatív elérési út a futtatás aktuális munkakönyvtárához tartozik, nem a `--root` mérési könyvtárhoz.

## 3. Cpk felépítés

| Elem | Hely |
| --- | --- |
| Belső forrástábla | `CpkSource`, M1:N2, `Product ID`, `Worksheet name` |
| Fejléc | C2 termék, C3 eszköz, I3 dátum |
| Elemzés | A5:L1000 |
| Név / LSL / USL | M / N / O |
| Mérési mátrix | Q-tól, legfeljebb 200 minta (HH) |
| Jellemzőválasztó | `Characteristic chart!B3` |
| Konfigurálható cél | `Characteristic chart!B8` |

A builder a forrástábla alapján azonosítja az adatlapot, és a tényleges mintaszámhoz igazítja a képleteket. Az adatlapon a jellemzők kapacitása 996; a program a kijelölt sorokat és grafikonsegédeket generálja. A standalone XLSX pontos képlettartománya csak a kibontott fájlban ellenőrizhető. Ne módosítsd a belső tábla nevét, oszlopfejlécét, a grafikonlap nevét vagy a legördülő helyét.

## 4. R&R – seed sablon és generált riport

A négy R&R BASE fájl eredeti 50 oszlopos (F:BC) szerkezete a dinamikus builder bemeneti szerződése. Az 50 nem a Rev. 4 kimeneti korlátja. Ne törölj oszlopokat a BASE-ből, és ne használj egy már méretezett riportot új BASE-ként.

| Munkalap | Szerep |
| --- | --- |
| `FICHIER DE MESU` | 100 mérési hely, MSA4 Average & Range, EMP és opcionális célértékek |
| `CAPA VALEO` | Megőrzött legacy számítások, jellemzőnként 40 sor |
| `CAPA QS9000` | Megőrzött legacy számítások, jellemzőnként 20 sor |
| `RECAPITULAT` | Legacy összesítés, jellemzőnként egy sor |
| `GRAPHIQUES MSA` | Közös jellemzőválasztó, grafikonok és diagnosztika |
| `RR NONMEASUREMENT` | Szükség esetén generált lap a kizárt nyers megfigyelésekhez |

A Rev. 4 `rrmain.py` betöltés és BASE-ellenőrzés után automatikusan meghívja a `rr_layout.resize_workbook()` függvényt. Ez méretezi a számítási blokkokat és a kiválasztó segédtábláit. Nem új statisztikai módszert vezet be. Az Excelben közvetlenül megnyitott seed nem növekszik automatikusan.

| Jellemzők | Mérési tartomány | Recap adatsorok | B3 lista forrása |
| ---: | --- | --- | --- |
| 24 | F:AC | 8–31 | R5:R28 |
| 50 | F:BC | 8–57 | R5:R54 |
| 74 | F:CA | 8–81 | R5:R78 |
| 105 | F:DF | 8–112 | R5:R109 |
| 200 | F:GW | 8–207 | R5:R204 |
| 450 | F:QM | 8–457 | R5:R454 |

A `GRAPHIQUES MSA!B3` választó az index és a név alapján különbözteti meg a jellemzőket; a `B2` a cél-Cpk a konfigurálható változatban. A mérési sorrend azonos minden jellemzőnél; 5–94. sor = R&R, 95–104. sor = kiegészítő adatok. Az EMP felülírások a 288., 320., 324. sorban jellemzőnként állíthatók, és új importkor törlődnek.

## 5. Újraszámolás, nyomtatás

A Python mentéskor teljes Excel-újraszámolást kér; a képletgyorsítótár nem bizonyítja az aktuális eredményt. Microsoft Excelben ellenőrizd az értékeket, a hiányzó adatok kezelését és a chartokat. Válassz ki egy korai és egy 50 feletti jellemzőt, ellenőrizd a nyers adatokat a forrás-DCL-hez képest.

A Cpk grafikont A4 fekvő, az EMP R&R grafikonlapot A4 álló nyomtatásra konfigurálja a builder (utóbbinál tervezetten 8 oldal, cél-Cpk változatnál 9 oldal). A tényleges tördelés Excel- és nyomtatófüggő. A legacy táblázatok kiterjesztett tartományának nyomtatási képét külön nézd át; a grafikonlap beállítása nem garantálja az összes többi lap tökéletes tördelését.

## Verzióegyezés

A 2026-12-14-én megtekintett GitHub [Rev. 4 R&R-forrása](rrmain.py) és a [dinamikus modul](rr_layout.py) az egyfájlos méretezést tartalmazza; a régi helyi Rev. 3 forrásból fordított EXE még csoportosít. Az aktuális builder közbenső hiány esetén továbbra is eltolhatja a mérési helyeket (lásd [R&R](README_RANDR.md#3-riport-generálása)). A [Cpk-forrás](cpkmain.py) ellenőrizhető `write_formulas()` függvénye még `MAX(0,MIN(...))` képletet ír. A korábban átadott szabványosított csomag ettől eltérhet. A távoli archívum tartalma és a pontos HEAD commit nem volt ellenőrizhető.

Telepítés után futtasd:

```powershell
Select-String -Path .\rrmain.py -Pattern 'revision 4','from rr_layout','resize_workbook','GROUP_SIZE'
Select-String -Path .\cpkmain.py -Pattern 'MAX\(0,MIN','ROOT / "templates"'
Get-ChildItem .\templates -Filter *.xlsx | Get-FileHash -Algorithm SHA256
```

A Rev. 4 dinamikus generálását a `resize_workbook` tényleges hívása jelzi; a régi `GROUP_SIZE=50` szerinti csoportos ciklus nem lehet aktív. Ha a Cpk builder a nullára korlátozó formulát írja, a negatív értéket tartalmazó standalone sablon sem tudja megőrizni azt generálás után. A `Get-FileHash` helyi lenyomatot ad; csak ismert, jóváhagyott referencialenyomattal összehasonlítva igazol azonosságot.

A korábbi helyi Rev. 4 regresszióban 200 jellemző volt a legnagyobb kipróbált R&R-riport. Ez nem igazolja az új ZIP azonosságát. Éles használat előtt generálj ellenőrző riportot, végezz Excel-újraszámolást, és ellenőrizd a teljesítményt és a hálózati mentést.

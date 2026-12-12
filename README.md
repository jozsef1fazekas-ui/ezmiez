# Cpk és Gage R&R

DCL mérési naplók előkészítése, Excel-riportok készítése és külön megjelölt szintetikus tesztmásolatok létrehozása.

A `cpkmain.py` azt vizsgálja, hogyan fér el a folyamat a tűréshatárok között. Az `rrmain.py` azt ellenőrzi, hogy a mérőrendszer mennyire megbízható, és meg tudja-e különböztetni a darabokat. A mérések helyes sorrendjét és az előírt tűréseket nekünk kell biztosítani.

| Leírás | Mire való? |
| --- | --- |
| [Cpk – 101](README_CPK.md) | Folyamatképesség, határértékek, Tracey-export, DCL-előkészítés, Cpk audit. |
| [Gage R&R – 101](README_RANDR.md) | Mérőrendszer-vizsgálat, körönkénti DCL-rendezés, 5,15σ / 6σ, EMP, R&R audit. |
| [Rövidítések és jelölések – EN/HU](ABBREVIATIONS.md) | Angol és magyar szakkifejezések, a képletek jelölései. |
| [Excel-sablonok – melyik mire való?](templates/README.md) | A riportgenerálás alapfájljai; a kiválasztott sablont `--template` kapcsolóval add meg. |

## Melyik vizsgálatra van szükség?

| Kérdés | Eszköz |
| --- | --- |
| A termelési folyamat szórása és átlaga elfér a tűrésben? | Cpk/Ppk |
| Ugyanazt a darabot újramérve ugyanazt kapjuk? Különböző darabokat megkülönböztetünk? | Gage R&R |
| Hol lehet a mérési eljárás gyenge pontja? | EMP |

A két vizsgálat nem helyettesíti egymást. Ha a mérőrendszer nem tudja megkülönböztetni a darabokat, a számított Cpk-értékben sem bízhatunk feltétel nélkül.

## Telepítés

Python 3.9 vagy újabb, az adott Python-verzióval kompatibilis csomagverziókkal:

```powershell
python -m pip install openpyxl lxml pandas
# Csak Windows EXE készítéséhez:
python -m pip install pyinstaller
```

A `tolerance_policy.py` mindkét program közös modulja. A `tolerance_config.json` szerkeszthető, külső konfiguráció; tartsd a program/EXE mellett vagy add meg az útvonalát.

## Programok és folyamat

| Fájl | Feladat |
| --- | --- |
| [dcl_from_traceymain.py](dcl_from_traceymain.py) | Tracey XLSX → nyers DCL; nem számol tűrést. |
| [batch_mod_dcls.py](batch_mod_dcls.py) | Ellenőrzött, opcionális szövegcsere, kötelező mentéssel. |
| [dcl_checker_chromamain.py](dcl_checker_chromamain.py) | Optikai X/Y bontás és hiányzó optikai specifikációk jelölésének egységesítése. |
| [dcl_groupper_for:randr.py](dcl_groupper_for%3Arandr.py) | R&R mérési körök kialakítása, az eredeti DCL-ek megőrzésével. Windowsra kettőspont nélküli néven mentsd. |
| [cpkmain.py](cpkmain.py) | Mappánként önálló Cpk Excel. |
| [rrmain.py](rrmain.py) | 10×10 bemeneti hely, 50 jellemző/munkafüzet. |
| [cpk_measurement_audit.py](cpk_measurement_audit.py) | Cpk-ellenőrzés és külön szintetikus tesztmásolat. |
| [rr_measurement_audit.py](rr_measurement_audit.py) | R&R-ellenőrzés és külön szintetikus tesztmásolat. |
| [tolerance_policy.py](tolerance_policy.py), [tolerance_config.json](tolerance_config.json) | Közös abszolút/százalékos tűréslogika. |

```text
Tracey XLSX (ha szükséges) → DCL
   → opcionális metaadat-javítás → optikai X/Y bontás
   ├─ Cpk: mappánként önálló mintasor → cpkmain.py → Cpk-riport
   └─ R&R: 10 kör × 10 azonos sorrendű darab → rrmain.py → R&R-riport

Riport → opcionális audit → elkülönített SYNTHETIC TEST ONLY másolat
```

> [!IMPORTANT]
> A Cpk-program a megadott mappán kívül az összes almappában is keres DCL-eket. Ha ugyanott vannak az eredeti fájlok és az R&R számára rendezett másolatok, mindkettőből külön riportot készíthet. Érdemes a két vizsgálat fájljait külön mappában tartani. Az `rrmain.py`-nak a `rr_rounds` mappát add meg.

## Sablonválasztás, nyomtatás

Mindkét vizsgálathoz van 6σ és állítható cél-Cpk-s sablon, magyar (HU) és angol (EN) változatban. A `rrmain.py` alapból az angol 6σ EMP sablont keresi, a `cpkmain.py` először a magyar, állítható cél-Cpk-s sablont. A pontos fájlnevek a részletes leírásokban találhatók. A munkalapok és belső táblák nevét ne változtasd meg. A célsáv nem statisztikai szabályozási határ. A Cpk grafikonja A4-es fekvő, az R&R `GRAPHIQUES MSA` lapja A4-es álló nyomtatásra van beállítva. Nyomtatás előtt ellenőrizd az Excel eredményeit és a nyomtatási képet.

## Szintetikus tesztek

A két auditprogram külön, `_SYNTHETIC_TEST_ONLY` jelölésű Excel-fájlt készít, benne `SYNTHETIC TEST AUDIT` munkalappal. Az eredeti riportot nem írja felül. A másolatban megmaradnak a munkalapok, képletek, grafikonok és nyomtatási beállítások. Az új auditlapon visszakereshetők a módosított értékek. A nyomtatott oldalakra tesztfigyelmeztetés kerül. A szimulált adatok nem valódi mérések, nem használhatók termékfelszabadításhoz. A Tracey-exportáló a megjelölt tesztmásolatokat elutasítja.

A [mailmain.py](mailmain.py) külön, Windows/Office-alapú derogációs értesítő; nem része a Cpk/R&R feldolgozási láncnak. A fenti telepítés nem konfigurálja vagy indítja el az értesítőt.

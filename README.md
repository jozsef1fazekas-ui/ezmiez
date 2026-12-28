# Olvass el, mielőtt ráengeded az egészet a mappára

**Ezmiez 1.0** · [Kézikönyv](MANUAL.md) · [Változások](CHANGELOG.md) · [Teendők](TODO.md)

Kaptál száz .dcl-t, hogy „ebből kéne egy Cpk”. Oké, hány panelt mértetek? Százat? Akkor jó helyen jársz. Tízet, mindegyiket tízszer? Akkor van egy egész szép adag adatod egy R&R-hez. A száz fájl mindkét esetben megvan, úgyhogy a fájlokat megszámolni speciel tök fölösleges, ha közben fogalmunk sincs, mit mértek.

| Mit csináltál? | Mire vagy kíváncsi? | Ezzel kezdd |
| --- | --- | --- |
| Sorban levettél különböző darabokat a gyártásból. | Mennyire fér bele a gyártás a tűrésbe? | [Cpk](README_CPK.md) |
| Ugyanazt a tíz darabot többen is megmértétek, többször. | Mennyit tesz hozzá a mérés a szóráshoz? | [R&R](README_RANDR.md) |
| Egy Excelben van az összes mérés, soronként egy futás. | Hogyan lesz ebből darabonként és mérésenként egy DCL? | [Wide / HVCH](README_WIDE_EXPORT.md) |
| Kaptál egy kész riportot. | Hol keresd az eltérést, és mit ellenőrizz a gépnél? | [Gyakorlati útmutató](MANUAL.md) |

## Hol a francban van az indítógomb?

Indítsd el a [gui.py](gui.py) fájlt vagy az `Ezmiez.exe`-t. Ha a **cpk+rr ( és más bullshit)** feliratot látod, megérkeztél. **F1** vagy **101 • Súgó**, ha gyorsan végigmennél egy példán.

- Van már Cpk- vagy R&R-Exceled? **Excel ellenőrzése**. Eldöntheted, hogy a másolat végén egy új fülre kéred az összesítőt, vagy külön Excelbe. Ha külön NDC-határt senki nem írt elő, nyugodtan hagyd üresen.
- A teszterből jött egy Excel, vagy ömlesztve kaptad a .dcl-eket? **Új riport**. Itt találod a Tracey és a Wide exportot, a fájlokat meg az előre szétpakolt mappákat is.

Az [ezmiez_gui.py](ezmiez_gui.py) néven is ugyanezt az ablakot kapod ezzel a kiadással. Elég az egyiket elindítani. A `cpk_measurement_audit.py` és az `rr_measurement_audit.py` legyen mellette.

Elsőre **Csak ellenőrzés**. Ha az öt egyforma ellenállásból négynek 2 körül van a Cpk-ja, az ötödiknek meg 9, a **Kiugró értékek** táblán nézz rá, mi a csuda történt az ötödikkel. Ha próbaadat is kell, a [kézikönyvben](MANUAL.md) ott van, hogyan kérhetsz egy egész csoportra egyszerre. Az eredeti méréseid megmaradnak.

## Ha most indítod először

A példákhoz nyiss egy PowerShellt a programok mappájában. Python 3.10 vagy újabb ajánlott. Ha kész EXE-t kaptál, a telepítést átugorhatod.

```powershell
python -m pip install openpyxl pandas lxml
```

A programok mappájában maradva indítsd el az ablakot.

```powershell
python gui.py
```

Tedd a hét kibontott Excel-sablont a `templates` mappába. A letöltéskor a név végére kerülő `(1)`, `(2)` vagy `(3)` a menünek már másik fájlt jelent. Az [eredeti neveket itt találod](README_TEMPLATES.md). A két auditprogramot tartsd egymás mellett.

**Cpk-hoz** olyan mappát adj meg, amiben csak a vizsgálathoz tartozó gyártási minták vannak. A program az almappákat is végigjárja. Az R&R-t és a tegnapi mentést tedd máshova.

```powershell
python .\cpkmain.py --root "C:\Meres\CPK" --template ".\templates\base_Cpk_configurable_target_HU.xlsx"
```

**R&R-hez** először nézd meg, jól raktad-e össze a köröket. Az első parancs ellenőriz, a második elkészíti az Excelt. Ha az első már szól, hogy hiányzik valami, ott állj meg.

```powershell
python .\rrmain.py --root "C:\Meres\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Meres\RR\rr_rounds" --template ".\templates\base_RR_6sigma_MSA4_A4_EMP_HU.xlsx"
```

## Mielőtt örülsz a sok zöld cellának

**FIGYELEM, a toleranciákat nézd át!** A tesztprogramban valaki belőtte a határokat. Reméljük, jól. Fogj egy 5,2 Ω-os, ±1%-os ellenállást. Az 1% annyi, mint 0,052 Ω. Levonod, hozzáadod, az Excelben **5,148 Ω és 5,252 Ω** kell hogy virítson. Ha mást látsz, vedd elő az adatlapot, az első .dcl-t meg a `tolerance_config.json`-t. Azt is nézd meg, Ω vagy kΩ. Az Excel a hülyeséget is kiszámolja, ráadásul rohadt gyorsan.

R&R-nél nézd meg ugyanazt a sort mindkét összesítőn. A `RECAPITULAT` a régi 5,15σ-s eredmény, a `RECAPITULAT MSA4` a 6σ-s. Ha csak az elsőt látod, ellenőrizd, melyik sablont nyitotta meg a program. A közös hálózati mappában még lehet egy régebbi példány.

## Ha már megvan az Excel

Nyisd meg, számoltasd újra, mentsd el, majd zárd be. A következő parancsok közül az első az R&R-riportokat keresi meg, a második egyet végig is ellenőriz. A példában a termék neve DEMO.

```powershell
python .\rr_measurement_audit.py "C:\Meres\RR" --list-only
python .\rr_measurement_audit.py "C:\Meres\RR\rr_rounds\RR_DEMO.xlsx" --non-interactive
```

Az új másolatban az `RR AUDIT` lapon nézd meg, mire szólt a program. A rendes mérési lapokhoz nem ír megjegyzést. Ha intézkedést is szeretnél rögzíteni, hagyd le a `--non-interactive` kapcsolót.

Ha csak a programot próbálgatod, a két auditban a `--batch` egyszer kér egy tartományt. R&R-nél az `5 9` százalékot jelent, Cpk-nál az `1.70 2.00` két indexérték. A próbához készült adatok külön tesztlapra kerülnek. A vevőnek a mért eredmény kell.

## Melyik fájl mire jó?

| Fájl | Feladat |
| --- | --- |
| [dcl_from_traceymain.py](dcl_from_traceymain.py) | Függőleges Tracey export konvertálása. |
| [dcl_gen_from_wide(hvch_type).py](dcl_gen_from_wide%28hvch_type%29.py) | Wide/HVCH export konvertálása, abszolút MIN/MAX határok. |
| [batch_mod_dcls.py](batch_mod_dcls.py) | Engedélyezett DCL kísérőadatok karbantartása. |
| [dcl_checker_chromamain.py](dcl_checker_chromamain.py) | Optikai koordináták és hiányjelzők kezelése. |
| [dcl_groupper_for_randr.py](dcl_groupper_for_randr.py) | R&R mérési körök kialakítása. |
| [cpkmain.py](cpkmain.py) | Cpk riportgenerátor. |
| [rrmain.py](rrmain.py) | R&R riportgenerátor és bemeneti ellenőrzés. |
| [rr_layout.py](rr_layout.py) | R&R elrendezési segédmodul, nem önálló belépési pont. |
| [tolerance_policy.py](tolerance_policy.py), [tolerance_config.json](tolerance_config.json) | Közös tűrésértelmezés és konfiguráció. |
| [cpk_measurement_audit.py](cpk_measurement_audit.py) | Cpk audit és elkülönített szintetikus szoftverteszt. |
| [rr_measurement_audit.py](rr_measurement_audit.py) | R&R mutatónkénti audit és interaktív intézkedési terv (CSV), eredeti adatok módosítása nélkül. |

A [mailmain.py](mailmain.py) külön Office-segédprogram. Az [apply_mismatch_review.py](apply_mismatch_review.py) egy régebbi frissítéshez készült. Egyik sem kell a fenti lépésekhez.

A [rövidítések között](ABBREVIATIONS.md) megtalálod a képleteket is. Ha frissítesz, nézd át, [mi változott](CHANGELOG.md) és [mit kell még kipróbálni](TODO.md).

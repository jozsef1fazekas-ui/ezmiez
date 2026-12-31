# Olvass el, mielőtt ráengeded az egészet a mappára

**Ezmiez rev1.1** · [Kézikönyv](MANUAL.md) · [Mi változott?](CHANGELOG.md) · [Teendők](TODO.md)

Kaptál száz .dcl-t azzal, hogy „ebből kéne egy Cpk”. Az első kérdésem az lenne, hány panelt mértek. Száz különbözőt? Akkor nézzük a Cpk-t. Ugyanazt a tízet tízszer? Na, akkor előbb derítsük ki, ki melyiket mérte, és milyen sorrendben. Valószínűleg az R&R kell neked.

## Melyik gombot nyomjam meg?

Indítsd el a [gui.py](gui.py) fájlt. Fent a pipa és a színes sáv mutatja, hol jársz. Az **F1** alatt ott a **101 • Súgó**, ha menet közben elakadnál.

| Mi van nálad? | Hova kattints? | Mire figyelj? |
| --- | --- | --- |
| Különböző gyártási darabok mérései | **RIPORT KÉSZÍTÉSE → Cpk → Mért adatok** | A tegnapi mentést vedd ki a mappából. [Cpk-példa](README_CPK.md) |
| Ugyanaz a tíz darab több körben | **RIPORT KÉSZÍTÉSE → R&R → Mért adatok** | A gyári számok sorrendjét is nézd meg. [R&R-példa](README_RANDR.md) |
| Kész Cpk- vagy R&R-riport | **AUDIT → Cpk vagy R&R → Excel hozzáadása** | Elsőre maradjon a **Csak ellenőrzés**. [Mit jelentenek a jelzések?](ABBREVIATIONS.md) |
| Egyetlen teszteres CSV, a sorokban a jellemzők és a határok | **RIPORT KÉSZÍTÉSE → Cpk vagy R&R → CSV-próba** | Ebből próbaadat készül. Egy panelből nem tudjuk meg a gyártás szórását. [CSV-példa](MANUAL.md) |

## Három Excelt kaptam. Mindet hozzáadhatom?

Ha az egyik Tracey, a másik [Wide](README_WIDE_EXPORT.md), a harmadik meg kész riport, az első kettőt add hozzá a **Mért adatok** alatt. Külön futnak, egymás mellett látod őket a listán. A kész riportot az **AUDIT** alatt nyisd meg. Oda-vissza kattinthatsz, a listák megmaradnak.

A **Kivétel** a kijelölt sorokat veszi le, az **Ürítés** az éppen látható listát üríti ki. A gépeden minden a helyén marad.

Jobbra válaszd ki a [bázis Excelt](README_TEMPLATES.md), lent a célmappát. A **Cpk-riport készítése** vagy az **R&R-riport készítése** után jön a fejléc. Ha mindegyikhez ugyanaz kell, elég egyszer kitölteni és bepipálni, hogy a többinél is ezt használja.

## Mit kell együtt frissíteni?

A meglévő programok mellé ez a négy fájl kell a rev1.1-hez. A [változásnaplóban](CHANGELOG.md) egymás mellett látod, mit tud a GitHubon ellenőrzött változat és mit tud ez.

- [gui.py](gui.py) – innen indul az egész.
- [csv_study.py](csv_study.py) – a teszteres CSV-ből készít próbát.
- [cpk_measurement_audit.py](cpk_measurement_audit.py) és [rr_measurement_audit.py](rr_measurement_audit.py) – a két audit. Mindkettőt tedd a program mellé.

A meglévő riportkészítők, átalakítók és tűrésbeállítások maradjanak a helyükön. A teljes fájllistát lejjebb találod.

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
| [source_review.py](source_review.py) | A [gui.py](gui.py) mellett legyen. Munkalaponként ellenőrzi a forrást, a darabszámot és a tűréseket. |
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

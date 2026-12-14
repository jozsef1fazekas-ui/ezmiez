# Ezmiez – Cpk és Gage R&R

DCL mérési naplók előkészítése, folyamatképességi és mérőrendszer-vizsgálati Excel-riportok előállítása, valamint elkülönített tesztelés.

## Dokumentáció

| Útmutató | Tartalom |
| --- | --- |
| [Cpk – 101](README_CPK.md) | Mintavétel, adatimport, képességmutatók, grafikonok, tűrések, audit. |
| [Gage R&R – 101](README_RANDR.md) | Mérési terv, körönkénti rendezés, dinamikus egyfájlos riport, MSA4, legacy és EMP. |
| [Excel-sablonok](README_TEMPLATES.md) | A `templates.zip` kibontása, sablonválasztás és Excel-ellenőrzés. |
| [Rövidítések – EN/HU](ABBREVIATIONS.md) | Jelölések és szakkifejezések. |

## Két vizsgálat, két külön bemenet

| | Cpk/Ppk | Gage R&R |
| --- | --- | --- |
| Cél | A gyártási folyamat átlaga és változékonysága a specifikációhoz képest | A mérésből és a darabok különbségéből eredő variáció elkülönítése |
| Adatgyűjtés | Reprezentatív, önálló gyártási minták | Ugyanazon tíz darab ismételt mérései, meghatározott operátori sorrendben |
| Kimenet | DCL-mappánként egy Excel | Rev. 4 esetén vizsgálatonként egy Excel |

> [!IMPORTANT]
> Ne használd ugyanazt az ismételt mérési DCL-készletet gyártási Cpk-vizsgálatnak. Egyetlen darab újramérései nem reprezentálják a darabok közötti gyártási változékonyságot; az eredmény túl kedvező lehet. A program nem ellenőrzi automatikusan a két adatállomány elkülönítését. A Cpk rekurzívan keres, ezért az R&R adatokat a Cpk gyökérmappáján kívül tárold.

## Telepítés

Python 3.9 vagy újabb és a Python-verzióval kompatibilis függőségek szükségesek.

```powershell
python -m pip install openpyxl pandas lxml
# Ha Windows EXE is szükséges:
python -m pip install pyinstaller
```

A [templates.zip](templates.zip) archívumot bontsd ki. A programok nem olvasnak XLSX-et közvetlenül a ZIP-ből. A részletes lépéseket lásd az [Excel-sablonok](README_TEMPLATES.md) útmutatóban.

Ajánlott helyi kiosztás (a mérési adatok külön könyvtárban):

```text
ezmiez/
  cpkmain.py
  rrmain.py
  rr_layout.py
  tolerance_policy.py
  tolerance_config.json
  dcl_groupper_for_randr.py   # helyi, Windows-kompatibilis név
  ...
  templates/                # kibontott XLSX-ek
C:/Measurements/
  CPK/                      # önálló gyártási minták
  RR/raw/                   # ismételt mérések
  RR/rr_rounds/             # rendezett R&R-körök
```

A tárolóban a rendező [kettőspontos fájlnévvel](dcl_groupper_for%3Arandr.py) is elérhető. Windows alatt mentsd kettőspont nélkül; szükség esetén a fájlt külön töltsd le ahelyett, hogy a teljes ZIP-et változtatás nélkül bontanád ki.

## Programok

| Fájl | Feladat | Indítás |
| --- | --- | --- |
| [dcl_from_traceymain.py](dcl_from_traceymain.py) | Tracey XLSX átalakítása DCL-be, ha szükséges | Külön |
| [batch_mod_dcls.py](batch_mod_dcls.py) | Engedélyezett metaadat-javítás, előellenőrzéssel és mentéssel | Opcionális |
| [dcl_checker_chromamain.py](dcl_checker_chromamain.py) | Optikai X/Y bontás, hiányjelzők kezelése | Szükség szerint |
| [dcl_groupper_for:randr.py](dcl_groupper_for%3Arandr.py) | R&R mérési körök kialakítása | R&R előtt, ha a fájlok nincsenek rendezve |
| [cpkmain.py](cpkmain.py) | Cpk-riport mappánként | Külön |
| [rrmain.py](rrmain.py) | Rev. 4: egy R&R-riport, változó jellemzőszámmal | Külön |
| [rr_layout.py](rr_layout.py) | R&R munkafüzet méretezése és hivatkozásainak kiterjesztése | Automatikus import; nem önálló program |
| [tolerance_policy.py](tolerance_policy.py) | Mindkét builder közös specifikációkezelése | Automatikus import |
| [tolerance_config.json](tolerance_config.json) | Jóváhagyott tűrésértelmezés konfigurációja | Külső adatfájl |
| [cpk_measurement_audit.py](cpk_measurement_audit.py), [rr_measurement_audit.py](rr_measurement_audit.py) | Riportellenőrzés és külön megjelölt tesztmásolat | Opcionális |

A [mailmain.py](mailmain.py) külön Windows/Office-automatizálás; nem része a mérési láncnak.

## Gyors indítás

A példákat a programok könyvtárából futtasd, a ténylegesen kibontott sablon elérési útjával:

```powershell
python .\cpkmain.py --root "C:\Measurements\CPK" --template .\templates\base_Cpk_configurable_target_HU.xlsx
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --check --no-pause
python .\rrmain.py --root "C:\Measurements\RR\rr_rounds" --template .\templates\base_RR_6sigma_MSA4_A4_EMP_EN.xlsx
```

A Rev. 4 R&R-ben az 50 jellemző a sablon eredeti mintakiosztása, nem riportkorlát. A `rr_layout.py` a referencia-DCL rekordjainak számához igazítja az öt munkalapot. A mérési terv továbbra is 90 R&R + 10 kiegészítő hely; a legacy számítások megmaradnak.

## Éles használat előtti ellenőrzés

A Python az adatokat és képleteket írja, nem helyettesíti az Excel számítási motorját. Megnyitás után ellenőrizd az újraszámolt eredményeket, a határértékeket, a kiválasztott jellemzőt, a nyomtatási képet és a CSV auditokat. A `sample dcl.dcl` egyetlen szerkezeti példa, nem teljes statisztikai vizsgálat.

Az auditprogramok tesztmásolatai külön `_SYNTHETIC_TEST_ONLY` jelölést kapnak. Csak elkülönített szoftvertesztben használhatók, nem mérési bizonyítékként, termékfelszabadításhoz vagy éles importforrásként.

## Verzióellenőrzés

A dokumentáció a 2026-12-14-én elérhető forrásokra épül. A dinamikus R&R forrásváltozatban a `rrmain.py` fejlécében `revision 4` szerepel, és importálja az `rr_layout.py` modult. Korábbi, szintén `main` alatt elérhető nézet 50-es darabolást mutatott. A Cpk ellenőrizhető forrása még nullára korlátozza a negatív Cpk-t, és nem keres automatikusan a `templates/` almappában. A távoli ZIP bináris tartalma nem volt megnyitható az ellenőrzés során; a sablonnevek a korábban átadott csomagból származnak. A [sablonútmutató](README_TEMPLATES.md#verzióegyezés) tartalmazza a telepítés előtti ellenőrzéseket. Ez dokumentációfrissítés, nem új futtatási vagy Excel-validálási tanúsítvány.

import openpyxl
from datetime import datetime, timedelta
import win32com.client as win32
import time

##this nonsense is to spam useless info about expiring / expired deviations that none would ever read anyway
############### to the terminal to build an exe
#pip install pyinstaller
#pyinstaller --onefile 'your_script'.py

#proposed version
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\Derogációs lista_4-es_5-ös gyár__használható.xlsm"
#newest rev of the excel
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\Derogációs lista_4-es_5-ös gyár__használható3_adv_mail.xlsm"
#rev4 print
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\próbaDerogációs lista_4-es_5-ös gyár__használható4_print_button.xlsm"
#rev5 dmc + print status
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\_old\próbaDerogációs lista_4-es_5-ös gyár__használható6_selectable_mails.xlsm"
#rev6 selectable mails
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\_old\failsafe__próbaDerogációs lista_4-es_5-ös gyár__használható6_selectable_mails.xlsm"
#rev7 +SQA cols
#file_path = r"\\nas1\minbizt4\!Felhasználók\Fazekas\_old\próbaDerogációs lista_4-es_5-ös gyár__használható7_SQA_manual.xlsm"

#the one in use
file_path = r"\\nas1\minbizt4\minoseg\Derogáció\Bsz1062_2_Derogációs lista_4-es_5-ös gyár.xlsm"

email_debug = (
"fazekas.jozsef@aut.videoton.hu",
"fazekas.jozsef@aut.videoton.hu",
"andics.tibor@aut.videoton.hu"
#"jenei.edmond@aut.videoton.hu"
)

email_add = (
    "logisztika5@aut.videoton.hu",
    "logisztika4@aut.videoton.hu",
    "szabo.miklos@aut.videoton.hu",
    "jenei.edmond@aut.videoton.hu",
    "anyagosok5@aut.videoton.hu",
    "muvezetok4@aut.videoton.hu",
    "Muvezetok5@aut.videoton.hu",
    "muvezetok5.2epm@aut.videoton.hu",
    "Muvezetok5.2@aut.videoton.hu",
    "meo@aut.videoton.hu",
    "meo5@aut.videoton.hu",
    "beugrok51@aut.videoton.hu",
    "beugrok5.2tkp@aut.videoton.hu",
    "beugrok5.2odelo@aut.videoton.hu",
    "beugrok5.2epm@aut.videoton.hu",
    "beugrok5.2@aut.videoton.hu",
    "beugrok4.2@aut.videoton.hu",
    "ellenbruck.roland@aut.videoton.hu",
    "kasa.magdolna@aut.videoton.hu",
    "vincze.mark@aut.videoton.hu",
    "hadi.janos@aut.videoton.hu",
    "kranauer.milan@aut.videoton.hu",
    "dezso.beata@aut.videoton.hu"
    )
email_cc = (
   "javoros.ivett@aut.videoton.hu",
   "alpek.szabolcs@aut.videoton.hu",
   "andics.tibor@aut.videoton.hu",
   "damsits.laszlo@aut.videoton.hu",
   "ecsedy.istvan@aut.videoton.hu",
   "rusznyak.gabor@aut.videoton.hu",
   "siro.denes@aut.videoton.hu",
   "fazekas.jozsef@aut.videoton.hu"
)

#have to handle the excel dialog box somehow
# -------------------------------------------------------------------------handling does not work for Hungarian Excel 2016

def handle_excel_save_dialog():
    try:
        # Find Excel Save dialog
        dlg_hwnds = find_windows(title_re=".*Microsoft Excel", class_name="#32770")
        if not dlg_hwnds:
            return False

        for hwnd in dlg_hwnds:
            app = Application().connect(handle=hwnd)
            dlg = app.window(handle=hwnd)

            # Try clicking Save
            if dlg.child_window(title="Save", control_type="Button").exists():
                dlg.child_window(title="Save", control_type="Button").click()
                return True

            # Hungarian Excel sometimes uses "Mentés"
            if dlg.child_window(title="Mentés", control_type="Button").exists():
                dlg.child_window(title="Mentés", control_type="Button").click()
                return True

        return False

    except Exception as e:
        print("Dialog handler error:", e)
        return False

from pywinauto.application import Application
from pywinauto.findwindows import find_windows
#handle with clicking the buttons on the dialog box
def click_excel_save_dialog():
    try:
        # Wait for Excel to fully show the dialog
        time.sleep(5)

        # Possible dialog classes Excel uses
        possible_classes = ["#32770", "NUIDialog", "bosa_sdm_msword", "bosa_sdm_excel"]

        # Possible dialog titles
        possible_titles = [
            "Microsoft Excel",
            "Excel",
            "Mentés",
            "Munkafüzet mentése",
            "Save",
            "Save As",
            "Save Workbook"
        ]

        # Find ANY matching dialog
        dlg_hwnds = []
        for cls in possible_classes:
            dlg_hwnds.extend(find_windows(class_name=cls))

        for title in possible_titles:
            dlg_hwnds.extend(find_windows(title_re=f".*{title}.*"))

        # Remove duplicates
        dlg_hwnds = list(set(dlg_hwnds))

        if not dlg_hwnds:
            print("No Excel dialog found.")
            return False

        for hwnd in dlg_hwnds:
            try:
                app = Application().connect(handle=hwnd)
                dlg = app.window(handle=hwnd)

                print(f"Found dialog: {dlg.window_text()}")

                # Buttons to try (Hungarian + English)
                buttons = [
                    "Mentés",
                    "Igen",
                    "Save",
                    "Yes",
                    "OK",
                    "Ok"
                ]

                for btn in buttons:
                    try:
                        button = dlg.child_window(title=btn, control_type="Button")
                        if button.exists():
                            print(f"Clicking button: {btn}")
                            button.click()
                            return True
                    except:
                        pass

            except Exception as e:
                print("Error connecting to dialog:", e)

        print("Dialog found but no clickable Save/Mentés button detected.")
        return False

    except Exception as e:
        print("Dialog handler error:", e)
        return False

# ---------------------------------------------------------------------- this does not work


# -----------------------------
# helpers
# -----------------------------
def format_hungarian_datetime(dt):
    """Return yyyy.mm.dd hh:mm:ss"""
    return dt.strftime("%Y.%m.%d %H:%M:%S")

def format_hungarian_date_only(dt):
    """Return yyyy.mm.dd"""
    return dt.strftime("%Y.%m.%d")

def safe(v):
    return "" if v is None else v

def normalize_meddig(value):
    # Excel datetime → force end-of-day
    if isinstance(value, datetime):
        return datetime(value.year, value.month, value.day, 23, 59, 59)

    # Hungarian text → convert to end-of-day datetime
    dt = parse_hungarian_date(str(value))
    if dt is not None:
        return dt

    return None

# -----------------------------
# # extract unique names to the front
# -----------------------------
def extract_unique_nev(rows_expiring, rows_expired):
    names = set()

    for r in rows_expiring:
        nev = str(r[0]).strip()
        if nev:
            names.add(nev)

    for r in rows_expired:
        nev = str(r[0]).strip()
        if nev:
            names.add(nev)

    return sorted(names)

#extracts names from a list, this one is used to separate the affected engies for the two (expiring and expired lists
def extract_unique_nev_single(rows):
    names = set()
    for r in rows:
        nev = str(r[0]).strip()
        if nev:
            names.add(nev)
    return sorted(names)



# -----------------------------
# 1. Hungarian date parser
# -----------------------------
def parse_hungarian_date(text):
    #bad format
    text = text.strip()
    if text.count(".") != 2:
        return None
    #bad format
    parts = text.split(".")
    if len(parts) != 3:
        return None
    try:
        y, m, d = map(int, parts)
        return datetime(y, m, d, 23, 59, 59)
    except:
        return None


# -----------------------------
# 2. Debug some shit: print last non-empty row (A–J + T)
# -----------------------------
def debug_last_row(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Derogáció BSZ 1062_2"]

    # A..J = 1..10, T = 20, XYZ 24, 25, 26
    COLS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 20, 24, 25, 26]

    last_row_index = ws.max_row

    while last_row_index > 1:
        # Check if ANY cell in the row is non-empty
        if any(ws.cell(row=last_row_index, column=c).value not in (None, "")
               for c in range(1, ws.max_column + 1)):

            debug_values = [ws.cell(row=last_row_index, column=c).value for c in COLS]
            print("DEBUG - Last non-empty row:", debug_values)
            return

        last_row_index -= 1

    print("DEBUG - No non-empty rows found.")

# -----------------------------
# 3. Load rows expiring in 10 days
# -----------------------------
def load_expiring_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Derogáció BSZ 1062_2"]

    today = datetime.today().date()
    limit = today + timedelta(days=10)  #változott 10->30

    expiring_rows = []

    # A..J = 1..10, T = 20, XYZ 24, 25, 26
    COLS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 20, 24, 25, 26]

    for r in range(2, ws.max_row + 1):
        # Column H = 8 (Meddig)
        raw_meddig = ws.cell(row=r, column=8).value
        if raw_meddig is None:
            continue

        # Normalize Meddig → yyyy.mm.dd 23:59:59
        meddig_dt = normalize_meddig(raw_meddig)
        if not isinstance(meddig_dt, datetime):
            continue

        meddig_date = meddig_dt.date()

        # Compare by date only: today … today+7
        if today <= meddig_date <= limit:
            row_data = [ws.cell(row=r, column=c).value for c in COLS]
            # overwrite Meddig with normalized datetime
            row_data[7] = meddig_dt
            expiring_rows.append(row_data)

    print("ROW", r, "MEDDIG RAW:", raw_meddig, "NORMALIZED:", meddig_dt)
    #Sort BY meddig (ascending)
    expiring_rows.sort(key=lambda row: row[7])

    return expiring_rows

def load_recently_expired_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Derogáció BSZ 1062_2"]

    today = datetime.today().date()
    limit = today - timedelta(days=10)   # 10 days backwards

    expired_rows = []

    # A..J = 1..10, T = 20, XYZ 24, 25, 26
    COLS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 20, 24, 25, 26]

    for r in range(2, ws.max_row + 1):
        raw_meddig = ws.cell(row=r, column=8).value
        if raw_meddig is None:
            continue

        meddig_dt = normalize_meddig(raw_meddig)
        if not isinstance(meddig_dt, datetime):
            continue

        meddig_date = meddig_dt.date()

        # expired within the last 10 days
        if limit <= meddig_date < today:
            row_data = [ws.cell(row=r, column=c).value for c in COLS]
            row_data[7] = meddig_dt
            expired_rows.append(row_data)

    expired_rows.sort(key=lambda row: row[7])  # oldest → newest
    return expired_rows


####this crap only uses plain text format, weak
#### -----------------------------
#### 4. Format rows for email
#### -----------------------------
###HEADERS = [
###    "Név", "Bevezetve", "Címke felirata", "Címke színe", "Termékcsalád",
###    "Referencia", "Miért", "Meddig", "Megjegyzés", "Gyár", "Állapot"
###]
###
###SEPARATOR = "----------------------------------------------"
###
###def format_row(row_values):
###    lines = []
###    for header, value in zip(HEADERS, row_values):
###        lines.append(f"**{header}:** {value}")
###    lines.append(SEPARATOR)
###    return "\n".join(lines)
###
###
###def build_final_output(rows):
###    formatted_blocks = [format_row(r) for r in rows]
###    return "Lejáró eltérési engedélyek:\n\n" + "\n".join(formatted_blocks)
###

# -----------------------------
# 4. Format rows like a homo erectus for email
# -----------------------------

HTML_HEADERS = [
    "Név", "Bevezetve", "Címke felirata", "Címke színe", "Termékcsalád",
    "Cikkszám(ok)", "Miért", "Meddig", "Megjegyzés", "Gyár", "Állapot", "Beérkezési dátum", "VTAE PN", "PO#"
]

# -----------------------------
# colours for them labels
# -----------------------------
def label_color_html(label_color):
    if not label_color:
        return "#FFFFFF"

    s = str(label_color).strip().lower()

    if s == "sárga":
        return "#FFFF00"   # yellow
    if s == "zöld":
        return "#00FF00"   # green
    if s == "narancs":
        return "#FFA500"   # orange

    return "#FFFFFF"       # default white

def build_html_table(rows):
    def format_hungarian_datetime(dt):
        return dt.strftime("%Y.%m.%d %H:%M:%S")

    def format_hungarian_date_only(dt):
        return dt.strftime("%Y.%m.%d")

    html = (
        "<table border='1' cellpadding='6' cellspacing='0' "
        "style='border-collapse:collapse; font-family:Calibri; font-size:11pt;'>"
    )

    # Header row
    html += "<tr style='background-color:#e0e0e0; font-weight:bold;'>"
    for h in HTML_HEADERS:
        html += f"<th>{h}</th>"
    html += "</tr>"

    # Data rows
    for r in rows:
        nev = r[0]

        # Bevezetve → yyyy.mm.dd
        bevezetve_raw = r[1]
        if isinstance(bevezetve_raw, datetime):
            bevezetve = format_hungarian_date_only(bevezetve_raw)
        else:
            bevezetve = bevezetve_raw

        cimke_felirata = r[2]
        cimke_szine = r[3]
        termekcsalad = r[4]
        referencia = r[5]
        miert = r[6]

        # Meddig → yyyy.mm.dd hh:mm:ss (always)
        meddig_raw = r[7]
        if isinstance(meddig_raw, datetime):
            meddig = format_hungarian_datetime(meddig_raw)
        else:
            # parse Hungarian text date
            dt = parse_hungarian_date(str(meddig_raw))
            meddig = format_hungarian_datetime(dt) if dt else meddig_raw

        megjegyzes = r[8]
        gyar = r[9]
        allapot = r[10]
        beerkezes = r[11]
        vtae_pn = r[12]
        po_num = r[13]

        html += "<tr>"

        # Normal cells
        html += f"<td>{safe(nev)}</td>"
        html += f"<td>{safe(bevezetve)}</td>"

        # Címke felirata + Címke színe → colored based on Címke színe
        color = label_color_html(cimke_szine)
        html += f"<td style='background-color:{color};'>{safe(cimke_felirata)}</td>"
        html += f"<td style='background-color:{color};'>{safe(cimke_szine)}</td>"

        # Remaining normal cells
        html += f"<td>{safe(termekcsalad)}</td>"
        html += f"<td>{safe(referencia)}</td>"
        html += f"<td>{safe(miert)}</td>"
        html += f"<td>{safe(meddig)}</td>"
        html += f"<td>{safe(megjegyzes)}</td>"
        html += f"<td>{safe(gyar)}</td>"
        html += f"<td>{safe(allapot)}</td>"
        html += f"<td>{safe(beerkezes)}</td>"
        html += f"<td>{safe(vtae_pn)}</td>"
        html += f"<td>{safe(po_num)}</td>"

        html += "</tr>"

    html += "</table>"
    return html

def build_final_output(rows_expiring, rows_expired):
    html = "<html><body style='font-family:Calibri; font-size:11pt;'>"

    #both lists
    #unique_names = extract_unique_nev(rows_expiring, rows_expired)

    #one list of names for each table
    unique_expiring = extract_unique_nev_single(rows_expiring)
    unique_expired = extract_unique_nev_single(rows_expired)

    # --- each name on its own line ---
    # --- Engineers for expiring rows ---
    # Section 1 — expiring soon
    html += "<h3>Az alábbi sorok lejárnak 10 napon belül:</h3>"
    html += "<h3>Érintett mérnökök:</h3>"
    if unique_expiring:
        html += "<p style='font-size:12pt; font-weight:bold; line-height:1.4;'>"
        for name in unique_expiring:
            html += f"{name}<br>"
        html += "</p>"
    else:
        html += "<p>Nincs adat</p>"
    html += "<br>"
    html += build_html_table(rows_expiring)
    html += "<br>"

    # Section 2 — recently expired
    html += "<br><h3>Az alábbi sorok az elmúlt 10 napban lejártak:</h3>"
    # --- Engineers for recently expired rows ---
    html += "<h3>Érintett mérnökök:</h3>"
    if unique_expired:
        html += "<p style='font-size:12pt; font-weight:bold; line-height:1.4;'>"
        for name in unique_expired:
            html += f"{name}<br>"
        html += "</p>"
    else:
        html += "<p>Nincs adat</p>"
    html += "<br>"
    html += "<br><h4>Az állapot ezeknél nem számít! A 'meddig' jellemző alapján rendezve</h4>"
    html += build_html_table(rows_expired)

    html += "</body></html>"
    return html


# -----------------------------
# 5. Send to multiple with tuples
# -----------------------------
import datetime as dt
def send_email_tuple(finalBody):
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)

    # current ISO week number
    current_week = dt.date.today().isocalendar()[1]
    next_week_date = dt.date.today() + dt.timedelta(days=7)
    next_week = next_week_date.isocalendar()[1]


    #recipients
    # ; join is needed for the outlook
    mail.To = ";".join(email_add)

    #so i can see what is going on during prod
    #also for debugging
    #mail.BCC = ";".join(email_debug)

    # ; join is needed for the outlook
    mail.CC = ";".join(email_cc)
    mail.Subject = f"10 napos előrejelzés - eltérési engedélyek – {current_week}. és {next_week}. hét"


    #this only uses the plain text format
    #mail.Body = finalBody
    mail.HTMLBody = finalBody #this one uses the html
    #mail.Display()  #for debugging only változott
    mail.Send()

#not used
def send_email(finalBody):
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)

    if isinstance(email_add, (list, tuple)):
        mail.To = ";".join(email_add)
    else:
        mail.To = email_add

    mail.Subject = "10 napon belül lejáró eltérési engedélyek"
    mail.HTMLBody = finalBody
    mail.Send()

# -----------------------------
# 6. Main execution logic
# -----------------------------
def run_check():
    # 1. Open Excel and force a fresh save
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False     # suppress ALL dialogs

    # Skip "Refresh Links?" dialog
    wb = excel.Workbooks.Open(file_path, UpdateLinks=0)

    # Force recalculation
    wb.ForceFullCalculation = True
    excel.CalculateFull()

    # Fresh save
    wb.Save()

    # Prevent Excel from asking "Mentés?"
    wb.Saved = True

    # Close workbook without dialog
    wb.Close(SaveChanges=True)

    excel.Quit()

    # 2. Debug last row
    debug_last_row(file_path)

    # 3. Load rows
    rows_expiring = load_expiring_rows(file_path)
    rows_expired = load_recently_expired_rows(file_path)

    print("DEBUG - Expiring rows count:", len(rows_expiring))
    print("DEBUG - Recently expired rows count:", len(rows_expired))

    # 4. Build final HTML
    finalBody = build_final_output(rows_expiring, rows_expired)

    # 5. Send email - tuple, since the variables at the beginning are defined that way
    send_email_tuple(finalBody)


def get_last_non_empty_row(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Derogáció BSZ 1062_2"]

    # A..J = 1..10, T = 20, XYZ 24, 25, 26
    COLS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 20, 24, 25, 26]

    last_row_index = ws.max_row

    while last_row_index > 1:
        if any(ws.cell(row=last_row_index, column=c).value not in (None, "")
               for c in range(1, ws.max_column + 1)):
            return [ws.cell(row=last_row_index, column=c).value for c in COLS]

        last_row_index -= 1

    return None

# -----------------------------
# 7. Loop: every 168h OR keyword
# -----------------------------
if __name__ == "__main__":
    print("Script running. Type 'mail' to send email immediately.")
    print("Otherwise it will run automatically every 168 hours.\n")

    WAIT_HOURS = 168
    remaining_seconds = WAIT_HOURS * 3600

    last_row = get_last_non_empty_row(file_path)
    print("DEBUG - Last non-empty row:", last_row)

    while True:
        try:
            while True:
                user_input = input(">> ").strip().lower()

                if user_input == "mail":
                    print("Manual trigger received — sending email...")
                    run_check()
                    print("Email sent.\n")
#                elif user_input == "status":
#                    days, remainder = divmod(remaining_seconds, 86400)
#                    hours, remainder = divmod(remainder, 3600)
#                    minutes, seconds = divmod(remainder, 60)
#
#                    print(
#                        f"Time remaining: "
#                        f"{days}d {hours}h {minutes}m {seconds}s"
#                    )
                else:
                    print("Waiting 168 hours for automatic run...")
                    time.sleep(168 * 3600)  # 168 hours
                    #have to restruct
                    #if you want to see where the counter is at, you need a different thread handling inputs
                    print("Automatic run — sending email...")
                    run_check()
                    print("Email sent.\n")
        except KeyboardInterrupt:
            print("\nScript interrupted by user. Exiting cleanly.")

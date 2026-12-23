import csv, os
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

DOSSIER = os.path.dirname(os.path.abspath(__file__))
FICHIER_XLSX = os.path.join(DOSSIER, "historique_turf.xlsx")
OLD_CSV_PARIS = os.path.join(DOSSIER, "historique_turf.csv")
OLD_CSV_COURSES = os.path.join(DOSSIER, "archives_courses_stats.csv")

ENTETE_PARIS = ["Date", "Reunion", "Course", "Distance", "Type_Pari", "Profil", "Ticket", "Mise_EUR", "Resultat"]
ENTETE_COURSES = ["Date", "Hippodrome", "Course", "Distance", "Arrivee", "Top3_Recente", "CG_Top3", "Trio_Top6"]

def _flt(val):
    if val is None: return 0.0
    if isinstance(val, (int, float)): return float(val)
    s = str(val).replace("€", "").replace("+", "").replace(" ", "").replace(",", ".").strip()
    try: return float(s)
    except: return 0.0

def _int(val):
    return int(round(_flt(val)))

def _ecrire_classeur_xlsx(paris_rows, courses_rows):
    wb = openpyxl.Workbook()
    fill_hdr = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    font_hdr = Font(color="FFFFFF", bold=True)
    fill_win = PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid")

    # Onglet 1 : Paris_Bankroll
    ws1 = wb.active
    ws1.title = "Paris_Bankroll"
    ws1.append(ENTETE_PARIS)
    for col_idx in range(1, len(ENTETE_PARIS) + 1):
        c = ws1.cell(1, col_idx)
        c.fill, c.font, c.alignment = fill_hdr, font_hdr, Alignment(horizontal="center")

    for row in paris_rows:
        ws1.append([str(x) for x in row[:9]])
        r_idx = ws1.max_row
        est_gagne = ("GAGN" in str(row[8]).upper() or "TOUCH" in str(row[8]).upper())
        for col_idx in range(1, 10):
            cell = ws1.cell(r_idx, col_idx)
            cell.number_format = "@"  # Verrouille en texte pur (jamais de conversion en date)
            cell.alignment = Alignment(horizontal="center")
            if est_gagne:
                cell.fill = fill_win

    for col in ws1.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws1.column_dimensions[col[0].column_letter].width = max(max_len + 4, 12)

    # Onglet 2 : Courses_Stats
    ws2 = wb.create_sheet(title="Courses_Stats")
    ws2.append(ENTETE_COURSES)
    for col_idx in range(1, len(ENTETE_COURSES) + 1):
        c = ws2.cell(1, col_idx)
        c.fill, c.font, c.alignment = fill_hdr, font_hdr, Alignment(horizontal="center")

    for row in courses_rows:
        ws2.append([str(x) for x in row[:8]])
        r_idx = ws2.max_row
        est_ok = (str(row[6]) == "OUI" or str(row[7]) == "OUI")
        for col_idx in range(1, 9):
            cell = ws2.cell(r_idx, col_idx)
            cell.number_format = "@"
            cell.alignment = Alignment(horizontal="center")
            if est_ok:
                cell.fill = fill_win

    for col in ws2.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws2.column_dimensions[col[0].column_letter].width = max(max_len + 4, 12)

    wb.save(FICHIER_XLSX)

def charger_paris():
    if os.path.exists(FICHIER_XLSX):
        wb = openpyxl.load_workbook(FICHIER_XLSX, data_only=True)
        if "Paris_Bankroll" in wb.sheetnames:
            ws = wb["Paris_Bankroll"]
            return [[str(ws.cell(r, c).value or "") for c in range(1, 10)] for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
    if os.path.exists(OLD_CSV_PARIS):
        with open(OLD_CSV_PARIS, "r", encoding="utf-8-sig", newline="") as f:
            r = csv.reader(f, delimiter=";")
            next(r, None)
            return [row[:9] for row in r if len(row) >= 9]
    return []

def charger_courses_stats():
    if os.path.exists(FICHIER_XLSX):
        wb = openpyxl.load_workbook(FICHIER_XLSX, data_only=True)
        if "Courses_Stats" in wb.sheetnames:
            ws = wb["Courses_Stats"]
            return [[str(ws.cell(r, c).value or "") for c in range(1, 9)] for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
    if os.path.exists(OLD_CSV_COURSES):
        with open(OLD_CSV_COURSES, "r", encoding="utf-8-sig", newline="") as f:
            r = csv.reader(f, delimiter=";")
            next(r, None)
            return [row[:8] for row in r if len(row) >= 8]
    return []

def sauvegarder_paris(liste_paris):
    lignes = {}
    for row in charger_paris():
        lignes[(row[0], row[1], row[2], row[4], row[6])] = row
    ajouts, maj = 0, 0
    for t in liste_paris:
        cle = (t[0], t[1], t[2], t[4], t[6])
        if cle in lignes: maj += 1
        else: ajouts += 1
        lignes[cle] = t
    _ecrire_classeur_xlsx(list(lignes.values()), charger_courses_stats())
    return ajouts, maj

def selectionner_tests_reunion(courses, drivers_etoiles):
    drivers_etoiles = [str(driver).strip().upper() for driver in drivers_etoiles if str(driver).strip()]
    participants = []
    for course in courses:
        for cheval in course.get("chevaux", []):
            rang_recent = _int(cheval.get("rg_rec"))
            if rang_recent <= 0:
                continue
            driver = str(cheval.get("driver", "")).upper()
            etoile = any(driver_etoile in driver for driver_etoile in drivers_etoiles)
            cote = _flt(cheval.get("cote"))
            participants.append({
                "course": course,
                "cheval": cheval,
                "rang_recent": rang_recent,
                "etoile": etoile,
                "cote": cote,
            })

    def classement_recent(selection):
        return (
            -_flt(selection["cheval"].get("rec")),
            selection["rang_recent"],
            str(selection["course"].get("num", "")),
            str(selection["cheval"].get("num", "")),
        )

    coups_surs = sorted(
        participants,
        key=lambda selection: (
            -int(selection["etoile"]) - int(0 < selection["cote"] <= 5.0),
            *classement_recent(selection),
        ),
    )[:2]

    candidats_outsiders = [
        selection for selection in participants
        if selection["rang_recent"] <= 3 and _int(selection["cheval"].get("rg_gen")) >= 6
    ]
    meilleurs_outsiders = sorted(
        candidats_outsiders,
        key=lambda selection: (
            -int(selection["cote"] >= 6.0),
            *classement_recent(selection),
        ),
    )[:2]
    return coups_surs, meilleurs_outsiders

def nettoyer_doublons():
    if not os.path.exists(FICHIER_XLSX):
        return 0

    wb = openpyxl.load_workbook(FICHIER_XLSX)
    if "Paris_Bankroll" not in wb.sheetnames:
        wb.close()
        return 0

    ws = wb["Paris_Bankroll"]
    colonnes = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    requises = ("Date", "Reunion", "Course", "Type_Pari", "Ticket", "Resultat")
    manquantes = [nom for nom in requises if nom not in colonnes]
    if manquantes:
        wb.close()
        raise ValueError(f"Colonnes manquantes dans Paris_Bankroll : {', '.join(manquantes)}")

    def valeur(cle, ligne):
        val = ws.cell(ligne, colonnes[cle]).value
        texte = val.strftime("%Y-%m-%d") if isinstance(val, datetime) else str(val or "").strip()
        if cle == "Date" and not isinstance(val, datetime):
            for format_date in ("%d%m%Y", "%d/%m/%Y", "%Y-%m-%d"):
                try:
                    return datetime.strptime(texte, format_date).strftime("%Y-%m-%d")
                except ValueError:
                    pass
        return texte

    cles_archivees = set()
    lignes_importees = []
    for ligne in range(2, ws.max_row + 1):
        source = valeur("Reunion", ligne)
        cle = tuple(valeur(nom, ligne) for nom in ("Date", "Course", "Type_Pari", "Ticket"))
        if source.casefold() != "excel bankroll" and all(cle):
            cles_archivees.add(cle)

    for ligne in range(2, ws.max_row + 1):
        cle = tuple(valeur(nom, ligne) for nom in ("Date", "Course", "Type_Pari", "Ticket"))
        if (
            valeur("Reunion", ligne).casefold() == "excel bankroll"
            and valeur("Resultat", ligne).casefold() == "à courir"
            and all(cle)
            and cle in cles_archivees
        ):
            lignes_importees.append(ligne)

    for ligne in reversed(lignes_importees):
        ws.delete_rows(ligne)

    if lignes_importees:
        wb.save(FICHIER_XLSX)
    wb.close()
    return len(lignes_importees)

def importer_classeur_excel(chemin_excel):
    wb = openpyxl.load_workbook(chemin_excel, data_only=True)
    noms = {s.strip().lower(): s for s in wb.sheetnames}

    paris_exist = {(r[0], r[1], r[2], r[4], r[6]): r for r in charger_paris()}
    aj_p = 0
    if "bankroll" in noms:
        ws = wb[noms["bankroll"]]
        for r in range(8, ws.max_row + 1):
            d_val = ws.cell(r, 1).value
            course = str(ws.cell(r, 2).value or "").strip()
            ticket = str(ws.cell(r, 6).value or "").strip()
            if not d_val or not course or not ticket: continue
            d_str = d_val.strftime("%d/%m/%Y") if isinstance(d_val, datetime) else str(d_val)
            dist = str(ws.cell(r, 3).value or "")
            profil = str(ws.cell(r, 4).value or "")
            tpari = str(ws.cell(r, 5).value or "Couplé Placé")
            mise = f"{_flt(ws.cell(r, 7).value):.2f}".replace(".", ",")
            statut = str(ws.cell(r, 8).value or "")
            gain = _flt(ws.cell(r, 9).value)
            res = f"{statut} ({gain:.2f} €)" if gain > 0 else statut
            row_p = [d_str, "Excel Bankroll", course, dist, tpari, profil, ticket, mise, res]
            cle = (row_p[0], row_p[1], row_p[2], row_p[4], row_p[6])
            if cle not in paris_exist: aj_p += 1
            paris_exist[cle] = row_p

    courses_exist = {(c[0], c[1], c[2]): c for c in charger_courses_stats()}
    aj_c = 0
    if "stats général" in noms and "stats récente" in noms:
        wsG = wb[noms["stats général"]]
        wsR = wb[noms["stats récente"]]
        date_courante, hippo_courant = "", ""
        for r in range(7, wsG.max_row + 1):
            c_num = _int(wsG.cell(r, 2).value)
            if c_num <= 0: continue
            d_val = wsG.cell(r, 1).value
            if isinstance(d_val, datetime): date_courante = d_val.strftime("%d/%m/%Y")
            elif d_val: date_courante = str(d_val)
            h_val = str(wsG.cell(r, 26).value or "").strip()
            if h_val: hippo_courant = h_val.upper()
            dist = _int(wsG.cell(r, 27).value)
            arr = [_int(wsG.cell(r, 12).value), _int(wsG.cell(r, 13).value), _int(wsG.cell(r, 14).value)]
            if arr[0] <= 0: continue
            top3_rec = [_int(wsR.cell(r, 3).value), _int(wsR.cell(r, 4).value), _int(wsR.cell(r, 5).value)]
            top6_rec = top3_rec + [_int(wsR.cell(r, 6).value), _int(wsR.cell(r, 7).value), _int(wsR.cell(r, 8).value)]
            cg_ok = "OUI" if (arr[0] in top3_rec and arr[1] in top3_rec) else "NON"
            trio_ok = "OUI" if all(x in top6_rec for x in arr) else "NON"
            cle = (date_courante, hippo_courant, f"Course {c_num}")
            if cle not in courses_exist: aj_c += 1
            courses_exist[cle] = [date_courante, hippo_courant, f"Course {c_num}", str(dist), f"{arr[0]}-{arr[1]}-{arr[2]}", "-".join(map(str, top3_rec)), cg_ok, trio_ok]

    _ecrire_classeur_xlsx(list(paris_exist.values()), list(courses_exist.values()))
    return aj_p, aj_c

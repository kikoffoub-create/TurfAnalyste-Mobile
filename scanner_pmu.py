import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import openpyxl
import moteur_turf as mt

def _int(v):
    try: return int(round(float(str(v).replace(",", ".").strip())))
    except: return 0

def _flt(v):
    try: return float(str(v).replace("€", "").replace("+", "").replace(" ", "").replace(",", ".").strip())
    except: return 0.0

def lancer_backtest_pmu(parent, chemin_excel):
    wb = openpyxl.load_workbook(chemin_excel, data_only=True)
    noms = {s.strip().lower(): s for s in wb.sheetnames}
    if "stats général" not in noms or "stats récente" not in noms or "stats passé" not in noms:
        messagebox.showerror("Erreur", "Onglets 'Stats Général', 'Stats Récente' ou 'Stats Passé' introuvables.")
        return

    wsG = wb[noms["stats général"]]
    wsR = wb[noms["stats récente"]]
    wsP = wb[noms["stats passé"]]

    fen = tk.Toplevel(parent)
    fen.title("Backtest Complet PMU sur vos 179+ Courses Archivées")
    fen.geometry("1080x540")
    fen.configure(bg="#ECF0F1")

    lbl_prog = tk.Label(fen, text="Interrogation des rapports officiels PMU en cours... Patientez quelques secondes.", font=("Segoe UI", 10, "bold"), bg="#1F4E78", fg="white", pady=8)
    lbl_prog.pack(fill=tk.X)

    cols = ("Stratégie testée", "Tickets", "Gagnés", "Réussite", "Total Misé", "Total Encaissé", "BÉNÉFICE NET")
    tree = ttk.Treeview(fen, columns=cols, show="headings", height=11)
    for c, w in zip(cols, [390, 80, 80, 90, 110, 120, 130]):
        tree.heading(c, text=c)
        tree.column(c, width=w, anchor="center" if c != "Stratégie testée" else "w")
    tree.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)
    tree.tag_configure("pos", background="#D4EFDF")
    tree.tag_configure("neg", background="#FADBD8")
    fen.update()

    strats = [
        ["1. Trio Top 6 [RÉCENTE] (>= 2700m - Flexi 10€)", 0, 0, 0.0, 0.0],
        ["2. Trio Top 6 [GÉNÉRAL] (>= 2700m - Flexi 10€)", 0, 0, 0.0, 0.0],
        ["3. Trio Top 6 [PASSÉ] (>= 2700m - Flexi 10€)", 0, 0, 0.0, 0.0],
        ["4. Trio Top 5 [RÉCENTE] (>= 2700m - Flexi 5€)", 0, 0, 0.0, 0.0],
        ["5. Trio Hybride 3 Tableaux (6 chv max sans doublons)", 0, 0, 0.0, 0.0],
        ["6. Couplé Gagnant Top 3 [RÉCENTE] (Toutes dist. - 3€)", 0, 0, 0.0, 0.0],
        ["7. Couplé Gagnant Top 3 [GÉNÉRAL] (Toutes dist. - 3€)", 0, 0, 0.0, 0.0],
        ["8. Couplé Placé : 1er Gén + 1er Réc (si différents - 1€)", 0, 0, 0.0, 0.0],
        ["9. Couplé Gagnant : 1er Gén + 1er Réc (si différents - 1€)", 0, 0, 0.0, 0.0],
    ]

    cache_reunions = {}
    date_courante, hippo_courant = "", ""
    courses_traitees = 0

    for r in range(7, wsG.max_row + 1):
        d_val = wsG.cell(r, 1).value
        if isinstance(d_val, datetime): date_courante = d_val.strftime("%d%m%Y")
        elif d_val: date_courante = str(d_val).replace("/", "").strip()
        h_val = str(wsG.cell(r, 26).value or "").strip().upper()
        if h_val: hippo_courant = h_val

        num_c = _int(wsG.cell(r, 2).value)
        arr = [_int(wsG.cell(r, 12).value), _int(wsG.cell(r, 13).value), _int(wsG.cell(r, 14).value)]
        dist = _int(wsG.cell(r, 27).value)

        if num_c <= 0 or arr[0] <= 0 or arr[1] <= 0 or arr[2] <= 0 or not date_courante:
            continue

        topG = [_int(wsG.cell(r, 2 + i).value) for i in range(1, 9)]
        topR = [_int(wsR.cell(r, 2 + i).value) for i in range(1, 9)]
        topP = [_int(wsP.cell(r, 2 + i).value) for i in range(1, 9)]

        # Récupération rapport Trio Excel si présent, sinon appel API PMU automatique
        rap_trio = round(_flt(wsG.cell(r, 25).value) / 2.0, 2)
        rap_cg = _flt(wsG.cell(r, 21).value)
        cps = [_flt(wsG.cell(r, 22).value), _flt(wsG.cell(r, 23).value), _flt(wsG.cell(r, 24).value)]
        cps_v = [x for x in cps if x > 0]
        rap_cp = (sum(cps_v) / len(cps_v)) if cps_v else 0.0

        if rap_trio == 0.0 or rap_cg == 0.0:
            cle_j = (date_courante, hippo_courant)
            if cle_j not in cache_reunions:
                try:
                    reus = mt.lire_reunions_trot(date_courante)
                    num_r_trouve = None
                    for ru, _ in reus:
                        lib = (ru.get("hippodrome", {}).get("libelleCourt", "") + " " + ru.get("hippodrome", {}).get("libelleLong", "")).upper()
                        if hippo_courant[:6] in lib or lib[:6] in hippo_courant:
                            num_r_trouve = ru.get("numOfficiel")
                            break
                    cache_reunions[cle_j] = num_r_trouve
                except Exception:
                    cache_reunions[cle_j] = None
            nr = cache_reunions.get(cle_j)
            if nr:
                pmu = mt.lire_rapports_pmu(date_courante, nr, num_c)
                if rap_trio == 0.0: rap_trio = pmu.get("trio", 0.0)
                if rap_cg == 0.0: rap_cg = pmu.get("cg", {}).get(tuple(sorted(arr[:2])), 0.0)
                if rap_cp == 0.0 and pmu.get("cp"):
                    rap_cp = sum(pmu["cp"].values()) / len(pmu["cp"])

        courses_traitees += 1
        if courses_traitees % 10 == 0:
            lbl_prog.config(text=f"Analyse en cours : {courses_traitees} courses vérifiées sur l'API PMU...")
            fen.update()

        # 1, 2, 3, 4 : Trios >= 2700m
        if dist >= 2700:
            for idx_s, liste, mise_u in [(0, topR[:6], 10.0), (1, topG[:6], 10.0), (2, topP[:6], 10.0), (3, topR[:5], 5.0)]:
                strats[idx_s][1] += 1
                strats[idx_s][3] += mise_u
                if all(a in liste for a in arr):
                    strats[idx_s][2] += 1
                    strats[idx_s][4] += rap_trio

        # 5 : Trio Hybride sans doublons
        hyb = []
        for cand in [topG[0], topR[0], topP[0], topR[1], topG[6], topR[2]]:
            if cand > 0 and cand not in hyb:
                hyb.append(cand)
        nb_c = (len(hyb) * (len(hyb) - 1) * (len(hyb) - 2)) // 6 if len(hyb) >= 3 else 0
        strats[4][1] += 1
        strats[4][3] += nb_c * 0.5
        if all(a in hyb for a in arr):
            strats[4][2] += 1
            strats[4][4] += rap_trio

        # 6 & 7 : Couplé Gagnant Top 3 Récente & Général
        for idx_s, liste in [(5, topR[:3]), (6, topG[:3])]:
            strats[idx_s][1] += 1
            strats[idx_s][3] += 3.0
            if arr[0] in liste and arr[1] in liste:
                strats[idx_s][2] += 1
                strats[idx_s][4] += rap_cg

        # 8 & 9 : Convergence 1er Gén + 1er Réc
        if topG[0] > 0 and topR[0] > 0 and topG[0] != topR[0]:
            strats[7][1] += 1; strats[7][3] += 1.0
            if topG[0] in arr and topR[0] in arr:
                strats[7][2] += 1; strats[7][4] += rap_cp
            strats[8][1] += 1; strats[8][3] += 1.0
            if topG[0] in arr[:2] and topR[0] in arr[:2]:
                strats[8][2] += 1; strats[8][4] += rap_cg

    lbl_prog.config(text=f"BACKTEST COMPLET TERMINÉ SUR {courses_traitees} COURSES (Rapports Excel + API PMU officielle)")
    for s in strats:
        net = round(s[4] - s[3], 2)
        taux = f"{(s[2] / s[1] * 100):.1f}%" if s[1] > 0 else "0.0%"
        tg = "pos" if net > 0 else "neg"
        tree.insert("", tk.END, values=(s[0], s[1], s[2], taux, f"{s[3]:.2f} €", f"{s[4]:.2f} €", f"{net:+.2f} €"), tags=(tg,))

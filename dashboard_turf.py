import tkinter as tk
from tkinter import ttk
import archives_turf as arch

def _flt(v):
    try:
        return float(str(v).replace("€", "").replace("+", "").replace(" ", "").replace(",", ".").strip())
    except (TypeError, ValueError):
        return 0.0


def _gain_resultat(resultat):
    texte = str(resultat)
    if "(" not in texte or ")" not in texte:
        return 0.0
    return _flt(texte.rsplit("(", 1)[1].split(")", 1)[0])

def construire_onglet5_strat_stats(parent):
    barre = tk.Frame(parent, bg="#2C3E50", pady=8, padx=12)
    barre.pack(fill=tk.X, padx=12, pady=(8, 4))
    lbl_glob = tk.Label(barre, text="TABLEAU DE BORD - HISTORIQUE_TURF.XLSX", font=("Segoe UI", 10, "bold"), bg="#2C3E50", fg="#F1C40F")
    lbl_glob.pack(side=tk.LEFT)

    tk.Label(parent, text="1. BILAN FINANCIER PAR STRATEGIE (Source : historique_turf.xlsx)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1F4E78").pack(anchor="w", padx=12, pady=(6, 2))
    cols_s = ("Stratégie / Profil", "Tickets", "Gagnés", "Réussite", "Total Misé", "Total Encaissé", "Bénéfice Net", "ROI")
    tree_s = ttk.Treeview(parent, columns=cols_s, show="headings", height=7)
    for c, w in zip(cols_s, [280, 80, 80, 90, 110, 120, 130, 90]):
        tree_s.heading(c, text=c)
        tree_s.column(c, width=w, anchor="center" if c != "Stratégie / Profil" else "w")
    tree_s.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
    tree_s.tag_configure("pos", background="#D4EFDF")
    tree_s.tag_configure("neg", background="#FADBD8")
    tree_s.tag_configure("tot", background="#FCF3CF")

    tk.Label(parent, text="2. PERFORMANCE PAR HIPPODROME (Courses archivées dans historique_turf.xlsx)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1E8449").pack(anchor="w", padx=12, pady=(10, 2))
    cols_h = ("Hippodrome", "Courses", "CG Top 3", "% CG", "Trio Top 6 (Toutes)", "% Trio", "Courses >= 2700m", "Trio Top 6 (>= 2700m)", "% Trio Longue")
    tree_h = ttk.Treeview(parent, columns=cols_h, show="headings", height=10)
    for c, w in zip(cols_h, [220, 80, 90, 80, 130, 80, 130, 150, 110]):
        tree_h.heading(c, text=c)
        tree_h.column(c, width=w, anchor="center" if c != "Hippodrome" else "w")
    tree_h.pack(fill=tk.BOTH, expand=True, padx=12, pady=(2, 10))
    tree_h.tag_configure("top", background="#D4EFDF")

    def actualiser():
        tree_s.delete(*tree_s.get_children())
        tree_h.delete(*tree_h.get_children())
        paris = arch.charger_paris()
        strats = {}
        tot_t, tot_g, tot_m, tot_c = 0, 0, 0.0, 0.0
        for p in paris:
            nom = f"{p[4]} ({p[5]})" if p[5] else p[4]
            if nom not in strats:
                strats[nom] = [0, 0, 0.0, 0.0]
            m = _flt(p[7])
            res = str(p[8])
            g = _gain_resultat(res)
            est_gagne = ("GAGN" in res.upper() or "TOUCH" in res.upper())
            strats[nom][0] += 1
            if est_gagne: strats[nom][1] += 1
            strats[nom][2] += m
            strats[nom][3] += g
            tot_t += 1
            if est_gagne: tot_g += 1
            tot_m += m
            tot_c += g

        for nom, d in sorted(strats.items(), key=lambda x: x[1][3] - x[1][2], reverse=True):
            net = round(d[3] - d[2], 2)
            taux = f"{(d[1] / d[0] * 100):.1f}%" if d[0] > 0 else "0.0%"
            roi = f"{(net / d[2] * 100):+.1f}%" if d[2] > 0 else "0.0%"
            tg = "pos" if net >= 0 else "neg"
            tree_s.insert("", tk.END, values=(nom, d[0], d[1], taux, f"{d[2]:.2f} €", f"{d[3]:.2f} €", f"{net:+.2f} €", roi), tags=(tg,))

        net_tot = round(tot_c - tot_m, 2)
        taux_tot = f"{(tot_g / tot_t * 100):.1f}%" if tot_t > 0 else "0.0%"
        roi_tot = f"{(net_tot / tot_m * 100):+.1f}%" if tot_m > 0 else "0.0%"
        tree_s.insert("", tk.END, values=("TOTAL GLOBAL", tot_t, tot_g, taux_tot, f"{tot_m:.2f} €", f"{tot_c:.2f} €", f"{net_tot:+.2f} €", roi_tot), tags=("tot",))

        courses = arch.charger_courses_stats()
        hippos = {}
        for c in courses:
            h = str(c[1]).strip().upper() or "INCONNU"
            if h not in hippos:
                hippos[h] = [0, 0, 0, 0, 0]
            hippos[h][0] += 1
            if c[6] == "OUI": hippos[h][1] += 1
            if c[7] == "OUI": hippos[h][2] += 1
            dist = int(_flt(str(c[3]).replace("m", "")))
            if dist >= 2700:
                hippos[h][3] += 1
                if c[7] == "OUI": hippos[h][4] += 1

        for h, v in sorted(hippos.items(), key=lambda x: x[1][0], reverse=True):
            p_cg = f"{(v[1] / v[0] * 100):.1f}%" if v[0] > 0 else "0.0%"
            p_tr = f"{(v[2] / v[0] * 100):.1f}%" if v[0] > 0 else "0.0%"
            p_tr_l = f"{(v[4] / v[3] * 100):.1f}%" if v[3] > 0 else "-"
            tg = "top" if (v[3] >= 3 and (v[4] / v[3]) >= 0.25) else ""
            tree_h.insert("", tk.END, values=(h, v[0], v[1], p_cg, v[2], p_tr, v[3], v[4], p_tr_l), tags=(tg,))

        lbl_glob.config(text=f"TABLEAU DE BORD - {len(courses)} courses analysées et {len(paris)} tickets suivis dans historique_turf.xlsx")

    tk.Button(barre, text="Actualiser le Tableau de Bord", command=actualiser, bg="#27AE60", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT)
    actualiser()
    return actualiser

import dashboard_turf as dash
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import moteur_turf as mt
import archives_turf as arch
import scanner_pmu as scan

class TurfAnalysteApp:
    def __init__(self, root):
        self.root = root
        self.root.title("TurfAnalyste Pro - PMU Trot")
        self.root.geometry("1260x760")
        self.root.state("zoomed")
        self.root.configure(bg="#ECF0F1")
        self.drivers = mt.charger_drivers()
        self.reunions = []
        self.courses = []
        self.tickets_a_archiver = []
        self.selections_tests = ([], [])
        self.creer_interface()
        self.charger_jour()

    def creer_interface(self):
        top = tk.Frame(self.root, bg="#1F4E78", pady=8, padx=12)
        top.pack(fill=tk.X)
        tk.Label(top, text="Date (JJMMAAAA) :", bg="#1F4E78", fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT)
        self.entry_date = tk.Entry(top, width=11, font=("Segoe UI", 10), justify="center")
        self.entry_date.insert(0, datetime.now().strftime("%d%m%Y"))
        self.entry_date.pack(side=tk.LEFT, padx=6)
        tk.Button(top, text="Charger", command=self.charger_jour, bg="#27AE60", fg="white", font=("Segoe UI", 9, "bold"), padx=10).pack(side=tk.LEFT, padx=8)
        tk.Label(top, text="Réunion Trot :", bg="#1F4E78", fg="white", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT, padx=(10, 4))
        self.combo_reunion = ttk.Combobox(top, state="readonly", width=36, font=("Segoe UI", 10))
        self.combo_reunion.pack(side=tk.LEFT, padx=4)
        self.combo_reunion.bind("<<ComboboxSelected>>", lambda e: self.analyser_reunion())
        tk.Button(top, text="Actualiser (Cotes & Arrivées)", command=self.analyser_reunion, bg="#2980B9", fg="white", font=("Segoe UI", 9, "bold"), padx=10).pack(side=tk.LEFT, padx=8)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        self.tab1 = tk.Frame(self.notebook, bg="#ECF0F1")
        self.tab2 = tk.Frame(self.notebook, bg="#ECF0F1")
        self.tab3 = tk.Frame(self.notebook, bg="#ECF0F1")
        self.tab4 = tk.Frame(self.notebook, bg="#ECF0F1")
        self.tab5 = tk.Frame(self.notebook, bg="#ECF0F1")

        self.notebook.add(self.tab1, text=" 1. Classements & Détection ")
        self.notebook.add(self.tab2, text=" 2. Tickets & Stratégies Rentables ")
        self.notebook.add(self.tab3, text=" 3. Drivers Étoilés (+50 pts) ")
        self.notebook.add(self.tab4, text=" 4. Archives & Stats Excel ")
        self.notebook.add(self.tab5, text=" 5. Tableau de Bord & Hippodromes ")

        self.init_tab1()
        self.init_tab2()
        self.init_tab3()
        self.init_tab4()
        self.maj_tab5 = dash.construire_onglet5_strat_stats(self.tab5)

    def init_tab1(self):
        barre = tk.Frame(self.tab1, bg="#ECF0F1", pady=6)
        barre.pack(fill=tk.X, padx=10)
        tk.Label(barre, text="Course :", bg="#ECF0F1", font=("Segoe UI", 10, "bold")).pack(side=tk.LEFT)
        self.combo_course = ttk.Combobox(barre, state="readonly", width=48, font=("Segoe UI", 10))
        self.combo_course.pack(side=tk.LEFT, padx=6)
        self.combo_course.bind("<<ComboboxSelected>>", lambda e: self.afficher_course())
        self.lbl_info = tk.Label(barre, text="", bg="#ECF0F1", fg="#1F4E78", font=("Segoe UI", 10, "bold"))
        self.lbl_info.pack(side=tk.LEFT, padx=15)

        cols = ("N°", "Cheval", "Fer", "Driver", "Cote", "7 Sorties", "Pts Gén", "Rg Gén", "Pts Réc", "Rg Réc", "Pts Pas", "Rg Pas")
        self.tree1 = ttk.Treeview(self.tab1, columns=cols, show="headings")
        for col, w in zip(cols, [45, 175, 55, 155, 65, 135, 75, 65, 75, 65, 75, 65]):
            self.tree1.heading(col, text=col)
            self.tree1.column(col, width=w, anchor="center")
        self.tree1.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        self.tree1.tag_configure("top4", background="#D6EAF8")
        self.tree1.tag_configure("reveil", background="#D4EFDF")

    def init_tab2(self):
        cadre_tests = tk.LabelFrame(self.tab2, text="TESTS DU JOUR - Mises fictives de 1,00 €", bg="#ECF0F1", fg="#2C3E50", font=("Segoe UI", 9, "bold"), padx=8, pady=4)
        cadre_tests.pack(fill=tk.X, padx=12, pady=(5, 3))
        bloc_coups = tk.Frame(cadre_tests, bg="#ECF0F1")
        bloc_coups.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        tk.Label(bloc_coups, text="2 COUPS SÛRS - Forme récente", bg="#ECF0F1", fg="#1F4E78", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_tests_coups = tk.Label(bloc_coups, text="En attente de la réunion...", bg="#ECF0F1", justify=tk.LEFT, anchor="w", font=("Segoe UI", 9))
        self.lbl_tests_coups.pack(fill=tk.X, anchor="w")
        bloc_outsiders = tk.Frame(cadre_tests, bg="#ECF0F1")
        bloc_outsiders.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        tk.Label(bloc_outsiders, text="2 MEILLEURS OUTSIDERS - Top 3 récent / Gén. >= 6", bg="#ECF0F1", fg="#8E44AD", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_tests_outsiders = tk.Label(bloc_outsiders, text="En attente de la réunion...", bg="#ECF0F1", justify=tk.LEFT, anchor="w", font=("Segoe UI", 9))
        self.lbl_tests_outsiders.pack(fill=tk.X, anchor="w")

        tk.Label(self.tab2, text="1. OUTSIDERS (Couplé Placé >= 2 700 m & Cote >= 5,0 — 1,00 €)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1F4E78").pack(anchor="w", padx=12, pady=(4, 1))
        cols_o = ("Course", "Dist.", "Base (1er Gén)", "Outsider", "Cote", "Profil", "Ticket", "Action", "Résultat")
        self.tree_out = ttk.Treeview(self.tab2, columns=cols_o, show="headings", height=5)
        for col, w in zip(cols_o, [85, 75, 165, 175, 65, 135, 95, 90, 180]):
            self.tree_out.heading(col, text=col)
            self.tree_out.column(col, width=w, anchor="center")
        self.tree_out.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_out.tag_configure("jouer", background="#D4EFDF")
        self.tree_out.tag_configure("ecarte", background="#FADBD8")
        self.tree_out.tag_configure("gagne", background="#F9E79F")

        tk.Label(self.tab2, text="2. COUPLÉ GAGNANT TOP 3 [FORME RÉCENTE] — TOUTES COURSES (3,00 €)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#8E44AD").pack(anchor="w", padx=12, pady=(6, 1))
        cols_cg = ("Course", "Dist.", "Ticket CG Top 3 (Récente)", "Mise", "Arrivée (2 premiers)", "Statut")
        self.tree_cg = ttk.Treeview(self.tab2, columns=cols_cg, show="headings", height=4)
        for col, w in zip(cols_cg, [100, 90, 260, 90, 150, 200]):
            self.tree_cg.heading(col, text=col)
            self.tree_cg.column(col, width=w, anchor="center")
        self.tree_cg.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_cg.tag_configure("gagne", background="#F9E79F")

        tk.Label(self.tab2, text="3. TICKETS TRIO TOP 6 [FORME RÉCENTE] — COURSES >= 2 700 m (Flexi 50% : 10,00 €)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1E8449").pack(anchor="w", padx=12, pady=(6, 1))
        cols_t = ("Course", "Dist.", "Ticket Trio Top 6 (Récente)", "Mise", "Arrivée", "Statut")
        self.tree_trio = ttk.Treeview(self.tab2, columns=cols_t, show="headings", height=4)
        for col, w in zip(cols_t, [100, 90, 260, 90, 150, 200]):
            self.tree_trio.heading(col, text=col)
            self.tree_trio.column(col, width=w, anchor="center")
        self.tree_trio.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_trio.tag_configure("gagne", background="#F9E79F")

        bas = tk.Frame(self.tab2, bg="#2C3E50", pady=7, padx=12)
        bas.pack(fill=tk.X, padx=12, pady=(6, 6))
        self.lbl_bilan = tk.Label(bas, text="Bilan Réunion : aucun ticket", font=("Segoe UI", 10, "bold"), bg="#2C3E50", fg="white")
        self.lbl_bilan.pack(side=tk.LEFT)
        tk.Button(bas, text="Archiver la réunion (Excel)", command=self.archiver_reunion, bg="#27AE60", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT)

    def init_tab3(self):
        cadre = tk.Frame(self.tab3, bg="#ECF0F1", pady=15)
        cadre.pack()
        tk.Label(cadre, text="Drivers Étoilés (Bonus +50 pts)", font=("Segoe UI", 11, "bold"), bg="#ECF0F1").pack(pady=5)
        self.list_drv = tk.Listbox(cadre, width=32, height=15, font=("Segoe UI", 11))
        self.list_drv.pack(pady=5)
        self.maj_list_drv()
        f_add = tk.Frame(cadre, bg="#ECF0F1")
        f_add.pack(pady=6)
        self.entry_drv = tk.Entry(f_add, width=22, font=("Segoe UI", 10))
        self.entry_drv.pack(side=tk.LEFT, padx=4)
        tk.Button(f_add, text="Ajouter", command=self.ajouter_drv, bg="#27AE60", fg="white", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        tk.Button(cadre, text="Supprimer sélection", command=self.supprimer_drv, bg="#C0392B", fg="white", font=("Segoe UI", 9, "bold")).pack(pady=4)

    def maj_list_drv(self):
        self.list_drv.delete(0, tk.END)
        for d in self.drivers:
            self.list_drv.insert(tk.END, d)

    def ajouter_drv(self):
        nom = self.entry_drv.get().strip().upper()
        if nom and nom not in self.drivers:
            self.drivers.append(nom)
            mt.sauvegarder_drivers(self.drivers)
            self.maj_list_drv()
            self.entry_drv.delete(0, tk.END)
            if self.courses:
                self.analyser_reunion()

    def supprimer_drv(self):
        sel = self.list_drv.curselection()
        if sel:
            self.drivers.remove(self.list_drv.get(sel[0]))
            mt.sauvegarder_drivers(self.drivers)
            self.maj_list_drv()
            if self.courses:
                self.analyser_reunion()

    def charger_jour(self):
        try:
            self.reunions = mt.lire_reunions_trot(self.entry_date.get().strip())
            self.combo_reunion["values"] = [f"R{r.get('numOfficiel')} - {r.get('hippodrome', {}).get('libelleCourt', '')} ({len(ct)} courses)" for r, ct in self.reunions]
            if self.reunions:
                self.combo_reunion.current(0)
                self.analyser_reunion()
            else:
                self.courses = []
                self.tickets_a_archiver = []
                self.selections_tests = ([], [])
                self.actualiser_tests()
        except Exception as e:
            messagebox.showerror("Erreur", str(e))

    def analyser_reunion(self):
        idx = self.combo_reunion.current()
        if idx < 0:
            return
        r, ct = self.reunions[idx]
        self.courses = mt.charger_courses_reunion(self.entry_date.get().strip(), r.get("numOfficiel"), ct, self.drivers)
        self.combo_course["values"] = [f"Course {c['num']} - {c['libelle']} ({c['distance']}m)" for c in self.courses]
        if self.courses:
            self.combo_course.current(0)
            self.afficher_course()
        self.generer_tickets()

    def afficher_course(self):
        self.tree1.delete(*self.tree1.get_children())
        idx = self.combo_course.current()
        if idx < 0:
            return
        c = self.courses[idx]
        arr = f" | Arrivée : {' - '.join(map(str, c['arrivee'][:5]))}" if c["arrivee"] else ""
        self.lbl_info.config(text=f"{c['discipline']} - {c['distance']} m{arr}")
        for chv in c["chevaux"]:
            tag = "reveil" if (chv["rg_gen"] >= 5 and chv["rg_rec"] <= 3) else ("top4" if chv["rg_gen"] <= 4 else "")
            self.tree1.insert(
                "",
                tk.END,
                values=(
                    chv["num"],
                    chv["nom"],
                    chv["ferrage"],
                    chv["driver"],
                    chv["cote"] or "-",
                    chv["sorties"],
                    chv["gen"],
                    chv["rg_gen"],
                    chv["rec"],
                    chv["rg_rec"],
                    chv["pas"],
                    chv["rg_pas"],
                ),
                tags=(tag,),
            )

    def generer_tickets(self):
        self.tree_out.delete(*self.tree_out.get_children())
        self.tree_cg.delete(*self.tree_cg.get_children())
        self.tree_trio.delete(*self.tree_trio.get_children())
        self.tickets_a_archiver = []
        date_str = self.entry_date.get().strip()
        reunion_str = self.combo_reunion.get()
        out_joues, out_gagnes = 0, 0
        cg_joues, cg_gagnes = 0, 0
        trio_joues, trio_gagnes = 0, 0
        gains_reunion = 0.0
        self.selections_tests = arch.selectionner_tests_reunion(self.courses, self.drivers)
        self.actualiser_tests()
        for c in self.courses:
            chvs = c["chevaux"]
            if not chvs:
                continue
            dist, top3 = c["distance"], c["arrivee"][:3]
            top2 = c["arrivee"][:2]
            rap = c.get("rapports", {"cp": {}, "cg": {}, "trio": 0.0})
            base = chvs[0]
            for chv in chvs[1:]:
                profils = []
                if chv["rg_gen"] == 7:
                    profils.append("7e Prono Gén")
                if chv["rg_gen"] >= 5 and chv["rg_rec"] <= 3:
                    profils.append("Réveil Récent")
                if chv["rg_gen"] >= 5 and chv["rg_pas"] <= 2:
                    profils.append("Classe Passée")
                if profils:
                    profil = " + ".join(profils)
                    cote = chv["cote"] or 0
                    ok = (dist >= 2700) and (cote == 0 or cote >= 5.0)
                    action = "JOUER" if ok else ("Cote < 5,0" if 0 < cote < 5.0 else "Dist < 2700m")
                    tag = "jouer" if ok else "ecarte"
                    res = "À courir"
                    if top3:
                        if base["num"] in top3 and chv["num"] in top3:
                            g_cp = rap["cp"].get(tuple(sorted([base["num"], chv["num"]])), 0.0)
                            res = f"GAGNÉ CP ! ({g_cp:.2f} €)" if g_cp > 0 else f"GAGNÉ CP ! ({'-'.join(map(str, top3))})"
                            tag = "gagne"
                            if ok:
                                gains_reunion += g_cp
                        elif chv["num"] in top3:
                            res = f"Outsider Placé ({'-'.join(map(str, top3))})"
                        else:
                            res = f"Perdu ({'-'.join(map(str, top3))})"
                    ticket_str = f"{base['num']} - {chv['num']}"
                    self.tree_out.insert(
                        "",
                        tk.END,
                        values=(
                            f"Course {c['num']}",
                            f"{dist} m",
                            f"N°{base['num']} {base['nom']}",
                            f"N°{chv['num']} {chv['nom']}",
                            cote or "-",
                            profil,
                            ticket_str,
                            action,
                            res,
                        ),
                        tags=(tag,),
                    )
                    if ok:
                        out_joues += 1
                        if "GAGNÉ" in res:
                            out_gagnes += 1
                    self.tickets_a_archiver.append(
                        [date_str, reunion_str, f"Course {c['num']}", f"{dist}m", "Couplé Placé", profil, ticket_str, "1,00", res]
                    )
            t3 = [x["num"] for x in sorted(chvs, key=lambda x: x["rg_rec"])[:3]]
            st_cg, tg_cg = "À courir", ""
            if len(top2) == 2:
                if all(n in t3 for n in top2):
                    g_cg = rap["cg"].get(tuple(sorted(top2)), 0.0)
                    st_cg = f"CG TOUCHÉ ! ({g_cg:.2f} €)" if g_cg > 0 else "CG TOUCHÉ !"
                    tg_cg = "gagne"
                    gains_reunion += g_cg
                else:
                    st_cg = "Perdu"
            ticket_cg = " - ".join(map(str, t3))
            self.tree_cg.insert(
                "",
                tk.END,
                values=(f"Course {c['num']}", f"{dist} m", ticket_cg, "3,00 €", " - ".join(map(str, top2)) if top2 else "-", st_cg),
                tags=(tg_cg,),
            )
            cg_joues += 1
            if "TOUCHÉ" in st_cg:
                cg_gagnes += 1
            self.tickets_a_archiver.append(
                [date_str, reunion_str, f"Course {c['num']}", f"{dist}m", "Couplé Gagnant Top 3", "Top 3 Récente", ticket_cg, "3,00", st_cg]
            )
            if dist >= 2700:
                t6 = [x["num"] for x in sorted(chvs, key=lambda x: x["rg_rec"])[:6]]
                st, tg = "À courir", ""
                if len(top3) == 3:
                    if all(n in t6 for n in top3):
                        g_tr = rap.get("trio", 0.0)
                        st = f"TRIO TOUCHÉ ! ({g_tr:.2f} €)" if g_tr > 0 else "TRIO TOUCHÉ !"
                        tg = "gagne"
                        gains_reunion += g_tr
                    else:
                        st = "Perdu"
                ticket_trio = " - ".join(map(str, t6))
                self.tree_trio.insert(
                    "",
                    tk.END,
                    values=(f"Course {c['num']}", f"{dist} m", ticket_trio, "10,00 €", " - ".join(map(str, top3)) if top3 else "-", st),
                    tags=(tg,),
                )
                trio_joues += 1
                if "TOUCHÉ" in st:
                    trio_gagnes += 1
                self.tickets_a_archiver.append(
                    [date_str, reunion_str, f"Course {c['num']}", f"{dist}m", "Trio Top 6 Récente", "Top 6 Récente", ticket_trio, "10,00", st]
                )
        for profil, selections in (
            ("Test Coup Sûr", self.selections_tests[0]),
            ("Test Meilleur Outsider", self.selections_tests[1]),
        ):
            for selection in selections:
                course = selection["course"]
                cheval = selection["cheval"]
                num = cheval["num"]
                arrivee = course.get("arrivee", [])
                rapports_sg = course.get("rapports", {}).get("sg", {})
                if not arrivee:
                    resultat = "À courir"
                elif str(arrivee[0]) == str(num):
                    gain = rapports_sg.get(num, rapports_sg.get(str(num), 0.0))
                    resultat = f"GAGNÉ Simple Gagnant ! ({gain:.2f} €)"
                else:
                    resultat = f"Perdu ({'-'.join(map(str, arrivee[:3]))})"
                self.tickets_a_archiver.append(
                    [
                        date_str,
                        reunion_str,
                        f"Course {course['num']}",
                        f"{course['distance']}m",
                        "Simple Gagnant",
                        profil,
                        f"N°{num} {cheval['nom']} ({profil})",
                        "1,00",
                        resultat,
                    ]
                )
        mise_totale = out_joues * 1 + cg_joues * 3 + trio_joues * 10
        net_reunion = gains_reunion - mise_totale
        self.lbl_bilan.config(
            text=f"BILAN — Out: {out_joues} ({out_gagnes}G) | CG: {cg_joues} ({cg_gagnes}G) | Trio: {trio_joues} ({trio_gagnes}G) | Mise: {mise_totale:.2f}€ | Gains: {gains_reunion:.2f}€ | Net: {net_reunion:+.2f}€"
        )

    def actualiser_tests(self):
        def texte_selections(selections):
            if not selections:
                return "Aucune sélection disponible."
            lignes = []
            for selection in selections:
                course = selection["course"]
                cheval = selection["cheval"]
                cote = selection["cote"]
                cote_txt = f"{cote:.1f}" if cote > 0 else "indisponible"
                etoile = " - Driver étoilé" if selection["etoile"] else ""
                lignes.append(
                    f"C{course['num']} - N°{cheval['num']} {cheval['nom']} | "
                    f"Récente: {cheval['rec']} pts | Cote: {cote_txt}{etoile}"
                )
            return "\n".join(lignes)

        self.lbl_tests_coups.config(text=texte_selections(self.selections_tests[0]))
        self.lbl_tests_outsiders.config(text=texte_selections(self.selections_tests[1]))

    def archiver_reunion(self):
        if not getattr(self, "tickets_a_archiver", []):
            messagebox.showinfo("Archivage", "Aucun ticket à archiver.")
            return

        ajouts, maj = arch.sauvegarder_paris(self.tickets_a_archiver)
        self.actualiser_archives()

        if hasattr(self, "maj_tab5"):
            self.maj_tab5()

        messagebox.showinfo(
            "Archivage réussi",
            f"Fichier 'historique_turf.xlsx' mis à jour !\n"
            f"• {ajouts} ajouté(s) • {maj} actualisé(s)"
        )

    def init_tab4(self):
        top4 = tk.Frame(self.tab4, bg="#2C3E50", pady=8, padx=12)
        top4.pack(fill=tk.X, padx=12, pady=(8, 4))
        self.lbl_stats_glob = tk.Label(top4, text="Archives globales : chargement...", font=("Segoe UI", 9, "bold"), bg="#2C3E50", fg="#F1C40F")
        self.lbl_stats_glob.pack(side=tk.LEFT)
        tk.Button(top4, text="Importer un fichier Excel (.xlsm / .xlsx)", command=self.clic_import_excel, bg="#E67E22", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT)
        tk.Button(top4, text="Nettoyer doublons", command=self.clic_nettoyer_doublons, bg="#C0392B", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Button(top4, text="Backtest PMU (179 courses Excel)", command=self.clic_backtest_pmu, bg="#8E44AD", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Label(self.tab4, text="HISTORIQUE DES PARIS (Bankroll Excel + Réunions TurfAnalyste Pro)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1F4E78").pack(anchor="w", padx=12, pady=(4, 2))
        cols_p = ("Date", "Source / Réunion", "Course", "Dist.", "Pari", "Profil", "Ticket", "Mise", "Résultat")
        self.tree_arch_p = ttk.Treeview(self.tab4, columns=cols_p, show="headings", height=9)
        for col, w in zip(cols_p, [80, 180, 95, 70, 125, 130, 120, 65, 155]):
            self.tree_arch_p.heading(col, text=col)
            self.tree_arch_p.column(col, width=w, anchor="center")
        self.tree_arch_p.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_arch_p.tag_configure("gagne", background="#D4EFDF")
        tk.Label(self.tab4, text="ARCHIVES DES COURSES IMPORTÉES (Stats Excel)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1E8449").pack(anchor="w", padx=12, pady=(8, 2))
        cols_c = ("Date", "Hippodrome", "Course", "Dist.", "Arrivée", "Top 3 Récente", "CG Top 3", "Trio Top 6")
        self.tree_arch_c = ttk.Treeview(self.tab4, columns=cols_c, show="headings", height=8)
        for col, w in zip(cols_c, [90, 180, 95, 75, 110, 130, 95, 95]):
            self.tree_arch_c.heading(col, text=col)
            self.tree_arch_c.column(col, width=w, anchor="center")
        self.tree_arch_c.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_arch_c.tag_configure("gagne", background="#FCF3CF")
        self.actualiser_archives()
        if hasattr(self, "maj_tab5"): self.maj_tab5()

    def clic_nettoyer_doublons(self):
        try:
            supprimes = arch.nettoyer_doublons()
            self.actualiser_archives()
            if hasattr(self, "maj_tab5"):
                self.maj_tab5()
            messagebox.showinfo(
                "Nettoyage terminé",
                f"{supprimes} doublon(s) supprimé(s) de l'historique des paris."
            )
        except Exception as e:
            messagebox.showerror("Erreur Nettoyage", str(e))

    def clic_import_excel(self):
        chemin = filedialog.askopenfilename(title="Sélectionner votre classeur Excel Turf", filetypes=[("Classeurs Excel", "*.xlsm *.xlsx")])
        if not chemin:
            return
        try:
            nb_p, nb_c = arch.importer_classeur_excel(chemin)
            self.actualiser_archives()
            if hasattr(self, "maj_tab5"):
                self.maj_tab5()
            messagebox.showinfo("Importation Excel réussie", f"Importation terminée :\n• {nb_p} ticket(s) Bankroll importé(s)\n• {nb_c} course(s) Stats importée(s)")
        except Exception as e:
            messagebox.showerror("Erreur Import Excel", str(e))

    def clic_backtest_pmu(self):
        chemin = filedialog.askopenfilename(title="Sélectionner votre classeur Excel Turf", filetypes=[("Classeurs Excel", "*.xlsm *.xlsx")])
        if chemin:
            scan.lancer_backtest_pmu(self.root, chemin)

    def actualiser_archives(self):
        self.tree_arch_p.delete(*self.tree_arch_p.get_children())
        self.tree_arch_c.delete(*self.tree_arch_c.get_children())
        paris = arch.charger_paris()
        gagnes = 0
        for p in reversed(paris):
            tg = "gagne" if ("GAGN" in p[8].upper() or "TOUCH" in p[8].upper()) else ""
            if tg:
                gagnes += 1
            self.tree_arch_p.insert("", tk.END, values=p[:9], tags=(tg,))
        courses = arch.charger_courses_stats()
        cg_ok = sum(1 for c in courses if c[6] == "OUI")
        tr_ok = sum(1 for c in courses if c[7] == "OUI")
        for c in reversed(courses):
            tg = "gagne" if (c[6] == "OUI" or c[7] == "OUI") else ""
            self.tree_arch_c.insert("", tk.END, values=c[:8], tags=(tg,))
        self.lbl_stats_glob.config(text=f"ARCHIVES — Paris : {len(paris)} ({gagnes} gagnés)  |  Courses Stats : {len(courses)} (CG Top 3 : {cg_ok} | Trio Top 6 : {tr_ok})")


if __name__ == "__main__":
    app_root = tk.Tk()
    TurfAnalysteApp(app_root)
    app_root.mainloop()
import dashboard_turf as dash
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import calendar
from datetime import datetime
import openpyxl
import re
import requests
import unicodedata
import zipfile
import moteur_turf as mt
import archives_turf as arch
import scanner_pmu as scan


def _flt(val):
    try:
        return float(str(val).replace("€", "").replace(" ", "").replace(",", ".").strip())
    except (TypeError, ValueError):
        return 0.0


def _rapport_paire(rapports, type_pari, numero1, numero2):
    paris = rapports.get(type_pari, {})
    cle = tuple(sorted((numero1, numero2)))
    cle_texte = tuple(sorted((str(numero1), str(numero2))))
    return _flt(paris.get(cle, paris.get(cle_texte, 0.0)))


def _estimer_rapport_combinaison(chevaux, numeros, mise=1.0):
    partants = {str(cheval.get("num")): cheval for cheval in chevaux}
    estimation = mise
    for numero in numeros:
        cheval = partants.get(str(numero))
        cote = _flt(cheval.get("cote")) if cheval else 0.0
        if cote <= 0:
            return None
        estimation *= cote
    return round(estimation, 2)


def _estimer_gain_champ_reduit(base, associes, arrivee, chevaux):
    top2 = {str(numero) for numero in arrivee[:2]}
    top3 = {str(numero) for numero in arrivee[:3]}
    numero_base = str(base["num"])
    estimations = []

    for associe in associes:
        numero_associe = str(associe["num"])
        if numero_base in top2 and numero_associe in top2:
            mise = 2.0
        elif numero_base in top3 and numero_associe in top3:
            mise = 1.0
        else:
            continue

        estimation = _estimer_rapport_combinaison(
            chevaux, (numero_base, numero_associe), mise
        )
        if estimation is None:
            return None
        estimations.append(estimation)

    return round(sum(estimations), 2) if estimations else None


def _texte_gain(gain_officiel, estimation=None):
    if gain_officiel > 0:
        return f"{gain_officiel:.2f} €".replace(".", ",")
    if estimation is not None:
        return f"~{estimation:.2f} €".replace(".", ",")
    return "~—"


def _date_pmu_archivee(valeur):
    if isinstance(valeur, datetime):
        return valeur.strftime("%d%m%Y")
    texte = str(valeur or "").strip()
    for format_date in ("%d/%m/%Y", "%Y-%m-%d", "%d%m%Y", "%Y%m%d", "%d/%m/%y"):
        try:
            return datetime.strptime(texte, format_date).strftime("%d%m%Y")
        except ValueError:
            continue
    raise ValueError(f"Date d’archive invalide : {texte}")


def _heure_depart_affichee(valeur):
    if isinstance(valeur, datetime):
        return valeur.strftime("%H:%M")
    texte = str(valeur or "").strip()
    if not texte:
        return "-"

    try:
        timestamp = float(texte)
    except ValueError:
        correspondance = re.search(r"(?:^|T|\s)(\d{1,2}):(\d{2})", texte)
        if correspondance:
            heure, minute = map(int, correspondance.groups())
            if heure < 24 and minute < 60:
                return f"{heure:02d}:{minute:02d}"
        return texte

    if timestamp > 9999999999:
        timestamp /= 1000
    try:
        return datetime.fromtimestamp(timestamp).strftime("%H:%M")
    except (OSError, OverflowError, ValueError):
        return texte


def _cle_hippodrome(valeur):
    texte = unicodedata.normalize("NFKD", str(valeur or ""))
    return "".join(caractere for caractere in texte.encode("ascii", "ignore").decode("ascii").upper() if caractere.isalnum())


def _cle_driver(valeur):
    return re.sub(r"\s+", " ", str(valeur or "").strip()).upper()


def _drivers_deplacement_12(courses, drivers_etoiles, hippodrome):
    hippos = hippodrome if isinstance(hippodrome, (tuple, list)) else (hippodrome,)
    if any("VINCENNES" in _cle_hippodrome(nom) for nom in hippos):
        return set()

    etoiles = tuple(_cle_driver(driver) for driver in drivers_etoiles if _cle_driver(driver))
    courses_par_driver = {}
    for index_course, course in enumerate(courses):
        for cheval in course.get("chevaux", []):
            driver = _cle_driver(cheval.get("driver"))
            if driver:
                courses_par_driver.setdefault(driver, set()).add(index_course)

    return {
        driver
        for driver, courses_driver in courses_par_driver.items()
        if any(etoile in driver for etoile in etoiles) and len(courses_driver) in (1, 2)
    }


def _numero_course_archivee(valeur):
    texte = str(valeur or "").strip()
    correspondance = re.search(r"(?:course|c)\s*(\d+)$", texte, re.IGNORECASE)
    if correspondance:
        return int(correspondance.group(1))
    if texte.isdigit():
        return int(texte)
    raise ValueError(f"Numéro de course invalide : {texte}")


def _arrivee_archivee(valeur):
    numeros = re.findall(r"\d+", str(valeur or ""))
    if len(numeros) < 3:
        return None
    return tuple(str(int(numero)) for numero in numeros[:3])


def _arrivee_officielle(course):
    arrivee = course.get("ordreArrivee", [])
    numeros = []
    for place in arrivee:
        if not place:
            continue
        try:
            numeros.append(str(int(place[0])))
        except (TypeError, ValueError, IndexError):
            return None
    return tuple(numeros[:3]) if len(numeros) >= 3 else None


def _hippodromes_correspondent(nom_archive, hippodrome_api):
    cle_archive = _cle_hippodrome(nom_archive)
    hippodrome_api = hippodrome_api or {}
    cles_api = (
        _cle_hippodrome(hippodrome_api.get("libelleCourt", "")),
        _cle_hippodrome(hippodrome_api.get("libelleLong", "")),
    )
    return bool(cle_archive and any(
        cle_api and (
            cle_archive == cle_api
            or (min(len(cle_archive), len(cle_api)) >= 5 and (
                cle_archive in cle_api or cle_api in cle_archive
            ))
        )
        for cle_api in cles_api
    ))


def _selectionner_champ_reduit(chevaux):
    base = next((cheval for cheval in chevaux if cheval.get("rg_gen") == 1), None)
    if base is None:
        return None

    associes = sorted(
        (cheval for cheval in chevaux if 2 <= cheval.get("rg_gen", 0) <= 7),
        key=lambda cheval: cheval["rg_gen"],
    )
    if [cheval["rg_gen"] for cheval in associes] != list(range(2, 8)):
        return None

    try:
        cote_base = float(str(base.get("cote") or 0).replace(",", "."))
    except (TypeError, ValueError):
        return None
    if cote_base < 3.0:
        return None
    return base, associes, cote_base


def _calculer_gain_champ_reduit(base, associes, arrivee, rapports):
    if not arrivee:
        return 0.0, False

    top2 = {str(numero) for numero in arrivee[:2]}
    top3 = {str(numero) for numero in arrivee[:3]}
    base_num = base["num"]
    base_dans_top2 = str(base_num) in top2
    base_dans_top3 = str(base_num) in top3
    gain = 0.0
    gagne = False

    for associe in associes:
        associe_num = associe["num"]
        cle = tuple(sorted((base_num, associe_num)))
        cle_texte = tuple(sorted((str(base_num), str(associe_num))))

        if base_dans_top2 and str(associe_num) in top2:
            gagne = True
            gain += float(rapports.get("cg", {}).get(cle, rapports.get("cg", {}).get(cle_texte, 0.0)) or 0.0)
        if base_dans_top3 and str(associe_num) in top3:
            gagne = True
            gain += float(rapports.get("cp", {}).get(cle, rapports.get("cp", {}).get(cle_texte, 0.0)) or 0.0)

    return round(gain, 2), gagne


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
        self.heures_depart = {}
        self.drivers_deplacement = set()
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
        tk.Button(top, text="Charger la réunion", command=self.charger_jour, bg="#27AE60", fg="white", font=("Segoe UI", 9, "bold"), padx=10).pack(side=tk.LEFT, padx=8)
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
        self.tab6 = tk.Frame(self.notebook, bg="#ECF0F1")

        self.notebook.add(self.tab1, text=" 1. Classements & Détection ")
        self.notebook.add(self.tab2, text=" 2. Tickets & Stratégies Rentables ")
        self.notebook.add(self.tab3, text=" 3. Drivers Étoilés (+50 pts) ")
        self.notebook.add(self.tab4, text=" 4. Archives & Stats Excel ")
        self.notebook.add(self.tab5, text=" 5. Tableau de Bord & Hippodromes ")
        self.notebook.add(self.tab6, text=" 6. Bilan Drivers du Jour ")

        self.init_tab1()
        self.init_tab2()
        self.init_tab3()
        self.init_tab4()
        self.maj_tab5 = dash.construire_onglet5_strat_stats(self.tab5)
        self.init_tab6()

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
        for col, w in zip(cols, [45, 175, 55, 195, 65, 135, 75, 65, 75, 65, 75, 65]):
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

        tk.Label(
            self.tab2,
            text="1. COUPLÉ G/P CHAMP RÉDUIT (Base 1er Général >= 3.0 + 2e à 7e) — 6 combinaisons / 12,00 €",
            font=("Segoe UI", 10, "bold"),
            bg="#ECF0F1",
            fg="#1F4E78",
        ).pack(anchor="w", padx=12, pady=(4, 1))
        cols_cgp = ("Heure départ", "Course", "Ticket", "Combinaisons", "Mise", "Résultat", "Gain (€)")
        self.tree_cgp = ttk.Treeview(self.tab2, columns=cols_cgp, show="headings", height=5)
        for col, w in zip(cols_cgp, [85, 85, 500, 105, 90, 200, 105]):
            self.tree_cgp.heading(col, text=col)
            self.tree_cgp.column(col, width=w, anchor="center")
        self.tree_cgp.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_cgp.tag_configure("gagne", background="#F9E79F")

        tk.Label(self.tab2, text="2. COUPLÉ GAGNANT TOP 3 [FORME RÉCENTE] — TOUTES COURSES (3,00 €)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#8E44AD").pack(anchor="w", padx=12, pady=(6, 1))
        cols_cg = ("Heure départ", "Course", "Dist.", "Ticket CG Top 3 (Récente)", "Mise", "Arrivée (2 premiers)", "Statut", "Gain (€)")
        self.tree_cg = ttk.Treeview(self.tab2, columns=cols_cg, show="headings", height=4)
        for col, w in zip(cols_cg, [85, 85, 80, 250, 85, 135, 190, 105]):
            self.tree_cg.heading(col, text=col)
            self.tree_cg.column(col, width=w, anchor="center")
        self.tree_cg.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_cg.tag_configure("gagne", background="#F9E79F")

        tk.Label(self.tab2, text="3. TICKETS TRIO TOP 6 [FORME RÉCENTE] — COURSES >= 2 700 m (Flexi 50% : 10,00 €)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1E8449").pack(anchor="w", padx=12, pady=(6, 1))
        cols_t = ("Heure départ", "Course", "Dist.", "Ticket Trio Top 6 (Récente)", "Mise", "Arrivée", "Statut", "Gain (€)")
        self.tree_trio = ttk.Treeview(self.tab2, columns=cols_t, show="headings", height=4)
        for col, w in zip(cols_t, [85, 85, 80, 250, 85, 135, 190, 105]):
            self.tree_trio.heading(col, text=col)
            self.tree_trio.column(col, width=w, anchor="center")
        self.tree_trio.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_trio.tag_configure("gagne", background="#F9E79F")

        cadre_cp = tk.Frame(self.tab2, bg="#ECF0F1")
        cadre_cp.pack(fill=tk.X, padx=12, pady=(6, 1))
        tk.Label(
            cadre_cp,
            text="4. COUPLÉ PLACÉ : 1er GÉNÉRAL + 1er RÉCENTE (si différents) — 1,00 €",
            font=("Segoe UI", 10, "bold"),
            bg="#ECF0F1",
            fg="#B9770E",
        ).pack(side=tk.LEFT)
        cols_cp = ("Heure départ", "Course", "Ticket", "Mise", "Résultat", "Gain (€)")
        self.tree_cp_conv = ttk.Treeview(self.tab2, columns=cols_cp, show="headings", height=4)
        for col, w in zip(cols_cp, [85, 85, 520, 90, 230, 105]):
            self.tree_cp_conv.heading(col, text=col)
            self.tree_cp_conv.column(col, width=w, anchor="center")
        self.tree_cp_conv.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_cp_conv.tag_configure("gagne", background="#F9E79F")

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

    def init_tab6(self):
        cadre = tk.Frame(self.tab6, bg="#ECF0F1", pady=8)
        cadre.pack(fill=tk.BOTH, expand=True, padx=12)

        tk.Label(
            cadre,
            text="Bilan des partants par driver - réunion actuellement chargée",
            font=("Segoe UI", 11, "bold"),
            bg="#ECF0F1",
            fg="#1F4E78",
        ).pack(anchor="w", pady=(0, 6))

        cols = ("Driver", "Partants", "Victoires", "Cotes gagnantes", "Cote Moyenne", "Bilan 1€ Gagnant")
        self.tree_bilan_drivers = ttk.Treeview(cadre, columns=cols, show="headings")
        for col, largeur in zip(cols, [280, 100, 100, 220, 130, 160]):
            self.tree_bilan_drivers.heading(col, text=col)
            self.tree_bilan_drivers.column(col, width=largeur, anchor="center")
        self.tree_bilan_drivers.pack(fill=tk.BOTH, expand=True)
        self.tree_bilan_drivers.tag_configure("winner", background="#FFF2CC")

    def actualiser_bilan_drivers(self):
        self.tree_bilan_drivers.delete(*self.tree_bilan_drivers.get_children())
        statistiques = {}

        for course in getattr(self, "courses", []):
            arrivee = course.get("arrivee", [])
            chevaux = course.get("chevaux", [])
            rapports = course.get("rapports", {}) or {}
            rapports_sg = rapports.get("sg", {}) or {}

            for cheval in chevaux:
                nom_brut = str(cheval.get("driver", "") or "").strip()
                nom = re.sub(r"\s+", " ", nom_brut).upper()
                if not nom:
                    nom = "INCONNU"

                stats = statistiques.setdefault(
                    nom,
                    {"partants": 0, "victoires": 0, "cotes": []},
                )
                stats["partants"] += 1

            if arrivee:
                numero_gagnant = str(arrivee[0])
                gagnant = next(
                    (
                        cheval for cheval in chevaux
                        if str(cheval.get("num", "")) == numero_gagnant
                    ),
                    None,
                )
                if gagnant:
                    nom_brut = str(gagnant.get("driver", "") or "").strip()
                    nom = re.sub(r"\s+", " ", nom_brut).upper() or "INCONNU"
                    stats = statistiques.setdefault(
                        nom,
                        {"partants": 0, "victoires": 0, "cotes": []},
                    )

                    cote = _flt(
                        rapports_sg.get(gagnant["num"], rapports_sg.get(numero_gagnant, 0.0))
                    )
                    if cote <= 0:
                        cote = _flt(gagnant.get("cote", 0.0))

                    stats["victoires"] += 1
                    if cote > 0:
                        stats["cotes"].append(cote)

        lignes = []
        for nom, stats in statistiques.items():
            victoires = stats["victoires"]
            partants = stats["partants"]
            cotes = stats["cotes"]
            cotes_txt = "/".join(f"{cote:.2f}".replace(".", ",") for cote in cotes) if cotes else "-"
            cote_moyenne = (sum(cotes) / len(cotes)) if cotes else 0.0
            cote_moyenne_txt = f"{cote_moyenne:.2f}".replace(".", ",") if cotes else "-"
            bilan = sum(cotes) - partants
            bilan_txt = f"{bilan:+.2f} €".replace(".", ",").replace("+", "+", 1)
            nom_affiche = f"{nom} [DÉPL. 1-2]" if nom in self.drivers_deplacement else nom
            lignes.append((nom_affiche, partants, victoires, cotes_txt, cote_moyenne_txt, bilan_txt))

        lignes.sort(key=lambda ligne: (-ligne[2], -ligne[1], ligne[0]))
        for nom, partants, victoires, cotes_txt, cote_moyenne_txt, bilan_txt in lignes:
            tags = ("winner",) if victoires > 0 else ()
            self.tree_bilan_drivers.insert(
                "",
                tk.END,
                values=(nom, partants, victoires, cotes_txt, cote_moyenne_txt, bilan_txt),
                tags=tags,
            )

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
                self.heures_depart = {}
                self.drivers_deplacement = set()
                self.tickets_a_archiver = []
                self.selections_tests = ([], [])
                self.actualiser_tests()
                self.actualiser_bilan_drivers()
        except Exception as e:
            messagebox.showerror("Erreur", str(e))

    def analyser_reunion(self):
        idx = self.combo_reunion.current()
        if idx < 0:
            return
        r, ct = self.reunions[idx]
        self.heures_depart = {
            str(course.get("numOrdre")): _heure_depart_affichee(course.get("heureDepart"))
            for course in ct
        }
        self.courses = mt.charger_courses_reunion(self.entry_date.get().strip(), r.get("numOfficiel"), ct, self.drivers)
        hippodrome = r.get("hippodrome", {})
        self.drivers_deplacement = _drivers_deplacement_12(
            self.courses,
            self.drivers,
            (
                hippodrome.get("libelleCourt", ""),
                hippodrome.get("libelleLong", ""),
            ),
        )
        self.combo_course["values"] = [f"Course {c['num']} - {c['libelle']} ({c['distance']}m)" for c in self.courses]
        if self.courses:
            self.combo_course.current(0)
            self.afficher_course()
        self.generer_tickets()
        self.actualiser_bilan_drivers()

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
            driver = str(chv.get("driver", "") or "")
            if _cle_driver(driver) in self.drivers_deplacement:
                driver = f"{driver} [DÉPL. 1-2]"
            self.tree1.insert(
                "",
                tk.END,
                values=(
                    chv["num"],
                    chv["nom"],
                    chv["ferrage"],
                    driver,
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
        self.tree_cgp.delete(*self.tree_cgp.get_children())
        self.tree_cg.delete(*self.tree_cg.get_children())
        self.tree_trio.delete(*self.tree_trio.get_children())
        self.tree_cp_conv.delete(*self.tree_cp_conv.get_children())
        self.tickets_a_archiver = []
        date_str = self.entry_date.get().strip()
        reunion_str = self.combo_reunion.get()
        champ_joues, champ_gagnes = 0, 0
        cg_joues, cg_gagnes = 0, 0
        trio_joues, trio_gagnes = 0, 0
        cp_conv_joues, cp_conv_gagnes = 0, 0
        gains_reunion = 0.0
        self.selections_tests = arch.selectionner_tests_reunion(self.courses, self.drivers)
        self.actualiser_tests()
        for c in self.courses:
            deplacements_course = self._texte_deplacements_course(c)
            heure_depart = self.heures_depart.get(str(c["num"]), "-")
            chvs = c["chevaux"]
            if not chvs:
                continue
            dist, top3 = c["distance"], c["arrivee"][:3]
            top2 = c["arrivee"][:2]
            rap = c.get("rapports", {"cp": {}, "cg": {}, "trio": 0.0})
            premier_gen = next((cheval for cheval in chvs if cheval.get("rg_gen") == 1), None)
            premier_recent = next((cheval for cheval in chvs if cheval.get("rg_rec") == 1), None)
            if (
                premier_gen
                and premier_recent
                and premier_gen["num"] != premier_recent["num"]
            ):
                numero_gen = premier_gen["num"]
                numero_recent = premier_recent["num"]
                ticket_cp = f"N°{numero_gen} (1er Gén) - N°{numero_recent} (1er Réc)"
                arrivee = c.get("arrivee", [])
                gain_cp_txt = "-"
                if not arrivee:
                    resultat_cp, tag_cp = "À courir", ""
                elif numero_gen in top3 and numero_recent in top3:
                    gain_cp = _rapport_paire(rap, "cp", numero_gen, numero_recent)
                    resultat_cp = (
                        f"GAGNÉ CP ! ({gain_cp:.2f} €)".replace(".", ",")
                        if gain_cp > 0 else "GAGNÉ CP !"
                    )
                    estimation_cp = _estimer_rapport_combinaison(
                        chvs, (numero_gen, numero_recent)
                    )
                    gain_cp_txt = _texte_gain(gain_cp, estimation_cp)
                    tag_cp = "gagne"
                    cp_conv_gagnes += 1
                    gains_reunion += gain_cp
                else:
                    resultat_cp = f"Perdu ({'-'.join(map(str, arrivee[:3]))})"
                    gain_cp_txt = "0,00 €"
                    tag_cp = ""

                self.tree_cp_conv.insert(
                    "",
                    tk.END,
                    values=(heure_depart, f"Course {c['num']}", ticket_cp, "1,00 €", resultat_cp, gain_cp_txt),
                    tags=(tag_cp,),
                )
                cp_conv_joues += 1
                self.tickets_a_archiver.append(
                    [
                        date_str,
                        reunion_str,
                        f"Course {c['num']}",
                        f"{dist}m",
                        "Couplé Placé",
                        "1er Général + 1er Récente",
                        ticket_cp,
                        "1,00",
                        resultat_cp,
                        deplacements_course,
                    ]
                )

            selection_champ = _selectionner_champ_reduit(chvs)
            if selection_champ:
                base_champ, associes_champ, cote_base = selection_champ
                associes_txt = "-".join(str(cheval["num"]) for cheval in associes_champ)
                ticket_champ = (
                    f"Base N°{base_champ['num']} ({cote_base:.1f}) / Ass: {associes_txt}"
                )
                gain_champ, champ_gagne = _calculer_gain_champ_reduit(
                    base_champ,
                    associes_champ,
                    c.get("arrivee", []),
                    rap,
                )
                gain_champ_txt = "-"
                if not c.get("arrivee"):
                    resultat_champ, tag_champ = "À courir", ""
                elif champ_gagne:
                    resultat_champ = (
                        f"GAGNÉ ! ({gain_champ:.2f} €)".replace(".", ",")
                        if gain_champ > 0 else "GAGNÉ !"
                    )
                    estimation_champ = _estimer_gain_champ_reduit(
                        base_champ,
                        associes_champ,
                        c.get("arrivee", []),
                        chvs,
                    )
                    gain_champ_txt = _texte_gain(gain_champ, estimation_champ)
                    tag_champ = "gagne"
                    champ_gagnes += 1
                    gains_reunion += gain_champ
                else:
                    resultat_champ = f"Perdu ({'-'.join(map(str, c['arrivee'][:3]))})"
                    gain_champ_txt = "0,00 €"
                    tag_champ = ""

                self.tree_cgp.insert(
                    "",
                    tk.END,
                    values=(
                        heure_depart,
                        f"Course {c['num']}",
                        ticket_champ,
                        6,
                        "12,00 €",
                        resultat_champ,
                        gain_champ_txt,
                    ),
                    tags=(tag_champ,),
                )
                champ_joues += 1
                self.tickets_a_archiver.append(
                    [
                        date_str,
                        reunion_str,
                        f"Course {c['num']}",
                        f"{dist}m",
                        "Couplé G/P Champ Réduit",
                        "Base 1er Général >= 3.0 + 2e à 7e",
                        ticket_champ,
                        "12,00",
                        resultat_champ,
                        deplacements_course,
                    ]
                )
            t3 = [x["num"] for x in sorted(chvs, key=lambda x: x["rg_rec"])[:3]]
            st_cg, tg_cg = "À courir", ""
            gain_cg_txt = "-"
            if len(top2) == 2:
                if all(n in t3 for n in top2):
                    g_cg = _rapport_paire(rap, "cg", top2[0], top2[1])
                    st_cg = f"CG TOUCHÉ ! ({g_cg:.2f} €)" if g_cg > 0 else "CG TOUCHÉ !"
                    gain_cg_txt = _texte_gain(
                        g_cg,
                        _estimer_rapport_combinaison(chvs, top2),
                    )
                    tg_cg = "gagne"
                    gains_reunion += g_cg
                else:
                    st_cg = "Perdu"
                    gain_cg_txt = "0,00 €"
            ticket_cg = " - ".join(map(str, t3))
            self.tree_cg.insert(
                "",
                tk.END,
                values=(heure_depart, f"Course {c['num']}", f"{dist} m", ticket_cg, "3,00 €", " - ".join(map(str, top2)) if top2 else "-", st_cg, gain_cg_txt),
                tags=(tg_cg,),
            )
            cg_joues += 1
            if "TOUCHÉ" in st_cg:
                cg_gagnes += 1
            self.tickets_a_archiver.append(
                [date_str, reunion_str, f"Course {c['num']}", f"{dist}m", "Couplé Gagnant Top 3", "Top 3 Récente", ticket_cg, "3,00", st_cg, deplacements_course]
            )
            if dist >= 2700:
                t6 = [x["num"] for x in sorted(chvs, key=lambda x: x["rg_rec"])[:6]]
                st, tg = "À courir", ""
                gain_trio_txt = "-"
                if len(top3) == 3:
                    if all(n in t6 for n in top3):
                        g_tr = rap.get("trio", 0.0)
                        st = f"TRIO TOUCHÉ ! ({g_tr:.2f} €)" if g_tr > 0 else "TRIO TOUCHÉ !"
                        gain_trio_txt = _texte_gain(
                            g_tr,
                            _estimer_rapport_combinaison(chvs, top3, mise=0.5),
                        )
                        tg = "gagne"
                        gains_reunion += g_tr
                    else:
                        st = "Perdu"
                        gain_trio_txt = "0,00 €"
                ticket_trio = " - ".join(map(str, t6))
                self.tree_trio.insert(
                    "",
                    tk.END,
                    values=(heure_depart, f"Course {c['num']}", f"{dist} m", ticket_trio, "10,00 €", " - ".join(map(str, top3)) if top3 else "-", st, gain_trio_txt),
                    tags=(tg,),
                )
                trio_joues += 1
                if "TOUCHÉ" in st:
                    trio_gagnes += 1
                self.tickets_a_archiver.append(
                    [date_str, reunion_str, f"Course {c['num']}", f"{dist}m", "Trio Top 6 Récente", "Top 6 Récente", ticket_trio, "10,00", st, deplacements_course]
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
                        self._texte_deplacements_course(course),
                    ]
                )
        mise_totale = champ_joues * 12 + cg_joues * 3 + trio_joues * 10 + cp_conv_joues
        net_reunion = gains_reunion - mise_totale
        mise_txt = f"{mise_totale:.2f}".replace(".", ",")
        gains_txt = f"{gains_reunion:.2f}".replace(".", ",")
        net_txt = f"{net_reunion:+.2f}".replace(".", ",")
        self.lbl_bilan.config(
            text=f"BILAN — Champ G/P: {champ_joues} ({champ_gagnes}G) | CG: {cg_joues} ({cg_gagnes}G) | Trio: {trio_joues} ({trio_gagnes}G) | CP Gén/Réc: {cp_conv_joues} ({cp_conv_gagnes}G) | Mise: {mise_txt} € | Gains: {gains_txt} € | Net: {net_txt} €"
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

    def _texte_deplacements_course(self, course):
        partants = []
        for cheval in course.get("chevaux", []):
            driver = str(cheval.get("driver", "") or "").strip()
            if driver and _cle_driver(driver) in self.drivers_deplacement:
                partants.append(
                    f"N°{cheval.get('num')} {cheval.get('nom', '')} ({driver})".strip()
                )
        return " ; ".join(partants)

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
        tk.Button(top4, text="Réinitialiser toutes les données (Zéro)", command=self.clic_reinitialiser_donnees, bg="#922B21", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Button(top4, text="Nettoyer doublons", command=self.clic_nettoyer_doublons, bg="#C0392B", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Button(top4, text="Compléter Trios manquants (API PMU)", command=self.completer_trios_manquants, bg="#16A085", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Button(top4, text="Vérifier cohérence PMU", command=self.verifier_coherence_archives_pmu, bg="#2874A6", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Button(top4, text="Backtest PMU (courses Excel)", command=self.clic_backtest_pmu, bg="#8E44AD", fg="white", font=("Segoe UI", 9, "bold"), padx=12).pack(side=tk.RIGHT, padx=6)
        tk.Label(self.tab4, text="HISTORIQUE DES PARIS (Bankroll Excel + Réunions TurfAnalyste Pro)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1F4E78").pack(anchor="w", padx=12, pady=(4, 2))
        cols_p = ("Date", "Source / Réunion", "Course", "Dist.", "Pari", "Profil", "Ticket", "Mise", "Résultat", "Dépl. 1-2")
        self.tree_arch_p = ttk.Treeview(self.tab4, columns=cols_p, show="headings", height=9)
        for col, w in zip(cols_p, [80, 180, 95, 70, 125, 130, 120, 65, 155, 240]):
            self.tree_arch_p.heading(col, text=col)
            self.tree_arch_p.column(col, width=w, anchor="center")
        self.tree_arch_p.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_arch_p.tag_configure("gagne", background="#D4EFDF")
        tk.Label(self.tab4, text="ARCHIVES DES COURSES IMPORTÉES (Stats Excel)", font=("Segoe UI", 10, "bold"), bg="#ECF0F1", fg="#1E8449").pack(anchor="w", padx=12, pady=(8, 2))
        cols_c = ("Date", "Hippodrome", "Course", "Dist.", "Arrivée", "Top 3 Récente", "CG Top 3", "Trio Top 6", "Rapport Trio")
        self.tree_arch_c = ttk.Treeview(self.tab4, columns=cols_c, show="headings", height=8)
        for col, w in zip(cols_c, [90, 160, 95, 75, 110, 130, 95, 95, 100]):
            self.tree_arch_c.heading(col, text=col)
            self.tree_arch_c.column(col, width=w, anchor="center")
        self.tree_arch_c.pack(fill=tk.BOTH, expand=True, padx=12, pady=2)
        self.tree_arch_c.tag_configure("gagne", background="#FCF3CF")
        self.actualiser_archives()
        if hasattr(self, "maj_tab5"): self.maj_tab5()

    def clic_reinitialiser_donnees(self):
        if not messagebox.askyesno(
            "Confirmer la réinitialisation",
            "Cette opération effacera définitivement les paris et les courses archivés "
            "dans les fichiers suivants :\n"
            "• historique_turf.xlsx\n"
            "• historique_turf.csv (s’il existe)\n"
            "• archives_courses_stats.csv (s’il existe)\n\n"
            "Le classeur historique_turf.xlsx sera conservé avec ses onglets et en-têtes. "
            "Les fichiers CSV seront conservés avec leurs en-têtes. Les autres données, "
            "dont drivers_etoiles.json, ne seront pas modifiées.\n\nContinuer ?",
            parent=self.root,
        ):
            return

        try:
            arch.reinitialiser_donnees()
        except OSError as exc:
            messagebox.showerror("Réinitialisation impossible", str(exc), parent=self.root)
            return

        self.actualiser_archives()
        if hasattr(self, "maj_tab5"):
            self.maj_tab5()
        messagebox.showinfo(
            "Réinitialisation terminée",
            "Toutes les données des onglets 4 et 5 ont été effacées.",
            parent=self.root,
        )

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

    def completer_trios_manquants(self):
        try:
            wb = openpyxl.load_workbook(arch.FICHIER_XLSX)
        except (OSError, ValueError, zipfile.BadZipFile, openpyxl.utils.exceptions.InvalidFileException) as exc:
            messagebox.showerror("Complétion Trio impossible", str(exc), parent=self.root)
            return

        completes = 0
        non_resolus = 0
        erreurs_api = []
        reunions_cache = {}
        rapports_cache = {}
        try:
            if "Courses_Stats" not in wb.sheetnames:
                raise ValueError("L’onglet Courses_Stats est introuvable dans historique_turf.xlsx.")

            ws = wb["Courses_Stats"]
            colonnes = {
                str(ws.cell(1, c).value or "").strip().casefold().replace("_", " "): c
                for c in range(1, ws.max_column + 1)
            }
            requises = ("date", "hippodrome", "course")
            manquantes = [nom for nom in requises if nom not in colonnes]
            if manquantes:
                raise ValueError(f"Colonnes manquantes dans Courses_Stats : {', '.join(manquantes)}")

            colonne_trio = colonnes.get("rapport trio")
            if colonne_trio is None:
                colonne_trio = ws.max_column + 1
                ws.cell(1, colonne_trio, "Rapport_Trio")

            lignes_a_completer = [
                ligne
                for ligne in range(2, ws.max_row + 1)
                if ws.cell(ligne, colonnes["date"]).value
                and _flt(ws.cell(ligne, colonne_trio).value) == 0.0
            ]
            total_a_completer = len(lignes_a_completer)

            for index, ligne in enumerate(lignes_a_completer, start=1):
                if index % 10 == 1:
                    self.lbl_stats_glob.config(
                        text=f"Complétion des rapports Trio : {index - 1}/{total_a_completer}"
                    )
                    self.root.update_idletasks()
                try:
                    date_api = _date_pmu_archivee(ws.cell(ligne, colonnes["date"]).value)
                    hippodrome = str(ws.cell(ligne, colonnes["hippodrome"]).value or "").strip()
                    course = _numero_course_archivee(ws.cell(ligne, colonnes["course"]).value)
                except ValueError:
                    non_resolus += 1
                    continue

                if date_api not in reunions_cache:
                    try:
                        reunions_cache[date_api] = mt.lire_reunions_trot(date_api)
                    except (requests.RequestException, ValueError) as exc:
                        reunions_cache[date_api] = None
                        erreurs_api.append(f"{date_api} : {exc}")

                reunions = reunions_cache[date_api]
                if not reunions:
                    non_resolus += 1
                    continue

                cle_hippo = _cle_hippodrome(hippodrome)
                numero_reunion = None
                for reunion, _ in reunions:
                    hippo_api = reunion.get("hippodrome", {})
                    noms_api = (
                        _cle_hippodrome(hippo_api.get("libelleCourt", "")),
                        _cle_hippodrome(hippo_api.get("libelleLong", "")),
                    )
                    if cle_hippo and any(
                        nom and (cle_hippo in nom or nom in cle_hippo)
                        for nom in noms_api
                    ):
                        numero_reunion = reunion.get("numOfficiel")
                        break
                if numero_reunion is None:
                    non_resolus += 1
                    erreurs_api.append(f"Hippodrome introuvable : {hippodrome} ({date_api})")
                    continue

                cle_rapport = (date_api, numero_reunion, course)
                if cle_rapport not in rapports_cache:
                    rapports_cache[cle_rapport] = mt.lire_rapports_pmu(
                        date_api, numero_reunion, course
                    )
                rapport_trio = _flt(rapports_cache[cle_rapport].get("trio_base", 0.0))
                if rapport_trio <= 0.0:
                    non_resolus += 1
                    continue

                cellule = ws.cell(ligne, colonne_trio)
                cellule.value = rapport_trio
                cellule.number_format = '0.00 "€"'
                completes += 1

            wb.save(arch.FICHIER_XLSX)
        except (OSError, ValueError, zipfile.BadZipFile) as exc:
            messagebox.showerror("Complétion Trio impossible", str(exc), parent=self.root)
            return
        finally:
            wb.close()

        self.actualiser_archives()
        recap = f"{completes} rapport(s) Trio complété(s)."
        if non_resolus:
            recap += f"\n{non_resolus} course(s) restent sans rapport Trio récupérable."
        if erreurs_api:
            recap += f"\n{len(erreurs_api)} erreur(s) ou correspondance(s) API à vérifier."
        if non_resolus or erreurs_api:
            messagebox.showwarning("Complétion Trio terminée", recap, parent=self.root)
        else:
            messagebox.showinfo("Complétion Trio terminée", recap, parent=self.root)

    def verifier_coherence_archives_pmu(self):
        try:
            wb = openpyxl.load_workbook(arch.FICHIER_XLSX)
        except (OSError, ValueError, zipfile.BadZipFile, openpyxl.utils.exceptions.InvalidFileException) as exc:
            messagebox.showerror("Vérification PMU impossible", str(exc), parent=self.root)
            return

        reunions_cache = {}
        rapports_cache = {}
        erreurs_api = set()
        correspondances = 0
        sans_correspondance = 0
        ambigues = 0
        rapports_indisponibles = 0
        modifications = []

        def reunions_du_jour(date_api):
            if date_api not in reunions_cache:
                try:
                    reunions_cache[date_api] = mt.lire_reunions_trot(date_api)
                except (requests.RequestException, ValueError) as exc:
                    reunions_cache[date_api] = None
                    erreurs_api.add(f"{date_api} : {exc}")
            return reunions_cache[date_api]

        def rechercher_courses(date_api, numero_course, arrivee_archivee):
            reunions = reunions_du_jour(date_api)
            candidates = []
            if reunions is None:
                return candidates
            for reunion, courses in reunions:
                for course in courses:
                    try:
                        numero_api = int(course.get("numOrdre") or 0)
                    except (TypeError, ValueError):
                        continue
                    if numero_api == numero_course and _arrivee_officielle(course) == arrivee_archivee:
                        candidates.append({
                            "date": date_api,
                            "reunion": reunion,
                            "course": course,
                        })
            return candidates

        try:
            if "Courses_Stats" not in wb.sheetnames:
                raise ValueError("L’onglet Courses_Stats est introuvable dans historique_turf.xlsx.")

            ws = wb["Courses_Stats"]
            colonnes = {
                str(ws.cell(1, c).value or "").strip().casefold().replace("_", " "): c
                for c in range(1, ws.max_column + 1)
            }
            requises = ("date", "hippodrome", "course", "arrivee")
            manquantes = [nom for nom in requises if nom not in colonnes]
            if manquantes:
                raise ValueError(f"Colonnes manquantes dans Courses_Stats : {', '.join(manquantes)}")

            lignes = [
                ligne for ligne in range(2, ws.max_row + 1)
                if ws.cell(ligne, colonnes["date"]).value
            ]
            for index, ligne in enumerate(lignes, start=1):
                if index % 5 == 1:
                    self.lbl_stats_glob.config(
                        text=f"Vérification des archives PMU : {index - 1}/{len(lignes)}"
                    )
                    self.root.update_idletasks()
                try:
                    date_archivee = datetime.strptime(
                        _date_pmu_archivee(ws.cell(ligne, colonnes["date"]).value),
                        "%d%m%Y",
                    ).date()
                    numero_course = _numero_course_archivee(
                        ws.cell(ligne, colonnes["course"]).value
                    )
                    arrivee_archivee = _arrivee_archivee(
                        ws.cell(ligne, colonnes["arrivee"]).value
                    )
                    if arrivee_archivee is None:
                        raise ValueError("Arrivée archivée incomplète.")
                except ValueError:
                    sans_correspondance += 1
                    continue

                hippodrome_archive = str(
                    ws.cell(ligne, colonnes["hippodrome"]).value or ""
                ).strip()
                date_archivee_api = date_archivee.strftime("%d%m%Y")
                courses_date_archivee = rechercher_courses(
                    date_archivee_api, numero_course, arrivee_archivee
                )
                candidates_directes = [
                    candidate for candidate in courses_date_archivee
                    if _hippodromes_correspondent(
                        hippodrome_archive,
                        candidate["reunion"].get("hippodrome", {}),
                    )
                ]

                if len(candidates_directes) == 1:
                    candidate = candidates_directes[0]
                else:
                    candidates = []
                    nb_jours = calendar.monthrange(date_archivee.year, date_archivee.month)[1]
                    for jour in range(1, nb_jours + 1):
                        if jour % 5 == 1:
                            self.lbl_stats_glob.config(
                                text=f"Recherche PMU dans le mois : {date_archivee.strftime('%m/%Y')} "
                                f"({jour}/{nb_jours})"
                            )
                            self.root.update_idletasks()
                        date_candidate = date_archivee.replace(day=jour).strftime("%d%m%Y")
                        candidates.extend(rechercher_courses(
                            date_candidate, numero_course, arrivee_archivee
                        ))

                    candidats_hippodrome = [
                        item for item in candidates
                        if _hippodromes_correspondent(
                            hippodrome_archive,
                            item["reunion"].get("hippodrome", {}),
                        )
                    ]
                    if candidats_hippodrome:
                        candidates = candidats_hippodrome
                    if len(candidates) != 1:
                        if len(candidates) > 1:
                            ambigues += 1
                        else:
                            sans_correspondance += 1
                        continue
                    candidate = candidates[0]

                correspondances += 1
                date_officielle = datetime.strptime(candidate["date"], "%d%m%Y").date()
                reunion = candidate["reunion"]
                hippo = reunion.get("hippodrome", {})
                hippodrome_officiel = str(
                    hippo.get("libelleLong") or hippo.get("libelleCourt") or hippodrome_archive
                ).strip()
                changements = []

                if date_archivee != date_officielle:
                    ws.cell(ligne, colonnes["date"]).value = date_officielle.strftime("%d/%m/%Y")
                    changements.append("date")
                if not _hippodromes_correspondent(hippodrome_archive, hippo):
                    ws.cell(ligne, colonnes["hippodrome"]).value = hippodrome_officiel
                    changements.append("hippodrome")

                numero_reunion = reunion.get("numOfficiel")
                numero_api = int(candidate["course"].get("numOrdre"))
                cle_rapport = (candidate["date"], numero_reunion, numero_api)
                if cle_rapport not in rapports_cache:
                    rapports_cache[cle_rapport] = mt.lire_rapports_pmu(*cle_rapport)
                rapport_trio = _flt(rapports_cache[cle_rapport].get("trio_base", 0.0))
                colonne_trio = colonnes.get("rapport trio")
                rapport_archive = _flt(ws.cell(ligne, colonne_trio).value) if colonne_trio else 0.0
                if rapport_trio > 0.0 and rapport_archive != rapport_trio:
                    if colonne_trio is None:
                        colonne_trio = ws.max_column + 1
                        ws.cell(1, colonne_trio, "Rapport_Trio")
                        colonnes["rapport trio"] = colonne_trio
                    ws.cell(ligne, colonne_trio).value = rapport_trio
                    ws.cell(ligne, colonne_trio).number_format = '0.00 "€"'
                    changements.append("rapport Trio")
                elif rapport_trio <= 0.0:
                    rapports_indisponibles += 1

                if changements:
                    modifications.append(
                        f"Ligne {ligne} ({', '.join(changements)}) : "
                        f"{ws.cell(ligne, colonnes['date']).value} / "
                        f"{ws.cell(ligne, colonnes['hippodrome']).value} / "
                        f"Course {numero_api}"
                    )

            if modifications:
                apercu = "\n".join(modifications[:8])
                if len(modifications) > 8:
                    apercu += f"\n… et {len(modifications) - 8} autre(s) ligne(s)"
                confirmer = messagebox.askyesno(
                    "Confirmer les corrections PMU",
                    f"{len(modifications)} ligne(s) à corriger selon les arrivées officielles :\n\n"
                    f"{apercu}\n\nEnregistrer ces changements dans historique_turf.xlsx ?",
                    parent=self.root,
                )
                if confirmer:
                    wb.save(arch.FICHIER_XLSX)
            else:
                confirmer = False
        except (OSError, ValueError, zipfile.BadZipFile) as exc:
            messagebox.showerror("Vérification PMU impossible", str(exc), parent=self.root)
            return
        finally:
            wb.close()

        self.actualiser_archives()
        if confirmer and hasattr(self, "maj_tab5"):
            self.maj_tab5()

        recap = (
            f"{correspondances} course(s) rapprochée(s) des arrivées officielles.\n"
            f"{len(modifications) if confirmer else 0} ligne(s) enregistrée(s)."
        )
        if not confirmer and modifications:
            recap += "\nLes corrections proposées n’ont pas été enregistrées."
        if sans_correspondance:
            recap += f"\n{sans_correspondance} course(s) sans correspondance exacte."
        if ambigues:
            recap += f"\n{ambigues} correspondance(s) ambiguë(s), laissée(s) inchangée(s)."
        if rapports_indisponibles:
            recap += f"\nRapport Trio officiel indisponible pour {rapports_indisponibles} course(s)."
        if erreurs_api:
            recap += f"\n{len(erreurs_api)} erreur(s) API rencontrée(s)."
        if sans_correspondance or ambigues or rapports_indisponibles or erreurs_api:
            messagebox.showwarning("Vérification PMU terminée", recap, parent=self.root)
        else:
            messagebox.showinfo("Vérification PMU terminée", recap, parent=self.root)

    def actualiser_archives(self):
        self.tree_arch_p.delete(*self.tree_arch_p.get_children())
        self.tree_arch_c.delete(*self.tree_arch_c.get_children())
        paris = arch.charger_paris()
        gagnes = 0
        for p in reversed(paris):
            tg = "gagne" if ("GAGN" in p[8].upper() or "TOUCH" in p[8].upper()) else ""
            if tg:
                gagnes += 1
            self.tree_arch_p.insert("", tk.END, values=p[:10], tags=(tg,))
        courses = arch.charger_courses_stats()
        cg_ok = sum(1 for c in courses if c[6] == "OUI")
        tr_ok = sum(1 for c in courses if c[7] == "OUI")
        for c in reversed(courses):
            tg = "gagne" if (c[6] == "OUI" or c[7] == "OUI") else ""
            self.tree_arch_c.insert("", tk.END, values=c[:9], tags=(tg,))
        self.lbl_stats_glob.config(text=f"ARCHIVES — Paris : {len(paris)} ({gagnes} gagnés)  |  Courses Stats : {len(courses)} (CG Top 3 : {cg_ok} | Trio Top 6 : {tr_ok})")


if __name__ == "__main__":
    app_root = tk.Tk()
    TurfAnalysteApp(app_root)
    app_root.mainloop()
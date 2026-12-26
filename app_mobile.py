from datetime import date
from io import BytesIO

import openpyxl
import streamlit as st

import archives_turf as arch
import moteur_turf as mt


MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_ENTETES_PARIS_DEFAUT = (
    "Date",
    "Reunion",
    "Course",
    "Distance",
    "Type_Pari",
    "Profil",
    "Ticket",
    "Mise_EUR",
    "Resultat",
    "Dépl. 1-2",
)


def _entetes_paris_compatibles():
    entetes = getattr(arch, "ENTETE_PARIS", ())
    if not isinstance(entetes, (list, tuple)):
        entetes = ()
    entetes = [str(valeur or "").strip() for valeur in entetes]
    return [
        entetes[index] if index < len(entetes) and entetes[index]
        else valeur_defaut
        for index, valeur_defaut in enumerate(_ENTETES_PARIS_DEFAUT)
    ]


ENTETES_PARIS_ARCHIVE = _entetes_paris_compatibles()
COLONNES_TICKETS = (
    ENTETES_PARIS_ARCHIVE[:9]
    + ["Gain (€)", ENTETES_PARIS_ARCHIVE[9]]
)


def _cle_driver(valeur):
    return " ".join(str(valeur or "").strip().upper().split())


def _drivers_deplacement_12(courses, drivers_etoiles, hippodrome):
    hippos = hippodrome if isinstance(hippodrome, (tuple, list)) else (hippodrome,)
    if any("VINCENNES" in str(nom or "").upper() for nom in hippos):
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
        if any(etoile in driver for etoile in etoiles)
        and len(courses_driver) in (1, 2)
    }


def _texte_deplacements_course(course, drivers_deplacement):
    partants = []
    for cheval in course.get("chevaux", []):
        driver = str(cheval.get("driver", "") or "").strip()
        if driver and _cle_driver(driver) in drivers_deplacement:
            partants.append(
                f"N°{cheval.get('num')} {cheval.get('nom', '')} ({driver})".strip()
            )
    return " ; ".join(partants)


def _rapport_paire(rapports, type_pari, numero1, numero2):
    paris = rapports.get(type_pari, {})
    cle = tuple(sorted((numero1, numero2)))
    cle_texte = tuple(sorted((str(numero1), str(numero2))))
    return arch._flt(paris.get(cle, paris.get(cle_texte, 0.0)))


def _estimer_rapport_combinaison(chevaux, numeros, mise=1.0):
    partants = {str(cheval.get("num")): cheval for cheval in chevaux}
    estimation = mise
    for numero in numeros:
        cheval = partants.get(str(numero))
        cote = arch._flt(cheval.get("cote")) if cheval else 0.0
        if cote <= 0:
            return None
        estimation *= cote
    return round(estimation, 2)


def _texte_gain(resultat, gain_officiel, estimation=None):
    texte = str(resultat).upper()
    if "À COURIR" in texte:
        return "-"
    if not _est_gagne(resultat):
        return "0,00 €"
    if gain_officiel > 0:
        return f"{gain_officiel:.2f} €".replace(".", ",")
    if estimation is not None:
        return f"~{estimation:.2f} €".replace(".", ",")
    return "~—"


def _gain_resultat(resultat):
    texte = str(resultat)
    if "(" not in texte or ")" not in texte:
        return 0.0
    return arch._flt(texte.rsplit("(", 1)[1].split(")", 1)[0])


def _gain_historique(resultat, gain_archive=""):
    if str(gain_archive or "").strip():
        return str(gain_archive)
    return _texte_gain(resultat, _gain_resultat(resultat))


def _est_gagne(resultat):
    texte = str(resultat).upper()
    return "GAGN" in texte or "TOUCH" in texte


def _resultat_simple_gagnant(course, cheval):
    arrivee = course.get("arrivee", [])
    if not arrivee:
        return "À courir"
    if str(arrivee[0]) != str(cheval["num"]):
        return f"Perdu ({'-'.join(map(str, arrivee[:3]))})"
    rapports = course.get("rapports", {}).get("sg", {})
    gain = rapports.get(cheval["num"], rapports.get(str(cheval["num"]), 0.0))
    return f"GAGNÉ Simple Gagnant ! ({gain:.2f} €)" if gain > 0 else "GAGNÉ Simple Gagnant !"


def construire_tickets_jour(courses, date_str, reunion_label, drivers_etoiles, drivers_deplacement=None):
    tickets = []
    drivers_deplacement = drivers_deplacement or set()
    for course in courses:
        chevaux = course.get("chevaux", [])
        if not chevaux:
            continue

        deplacements = _texte_deplacements_course(course, drivers_deplacement)
        arrivee = course.get("arrivee", [])
        top3 = arrivee[:3]
        top2 = arrivee[:2]
        rapports = course.get("rapports", {})
        base = chevaux[0]

        for cheval in chevaux[1:]:
            profils = []
            if cheval["rg_gen"] == 7:
                profils.append("7e Prono Gén")
            if cheval["rg_gen"] >= 5 and cheval["rg_rec"] <= 3:
                profils.append("Réveil Récent")
            if cheval["rg_gen"] >= 5 and cheval["rg_pas"] <= 2:
                profils.append("Classe Passée")
            if not profils:
                continue

            profil = " + ".join(profils)
            cote = cheval.get("cote") or 0
            resultat = "À courir"
            gain_officiel = 0.0
            estimation = None
            if top3:
                if base["num"] in top3 and cheval["num"] in top3:
                    gain_officiel = _rapport_paire(
                        rapports, "cp", base["num"], cheval["num"]
                    )
                    estimation = _estimer_rapport_combinaison(
                        chevaux, (base["num"], cheval["num"])
                    )
                    resultat = (
                        f"GAGNÉ CP ! ({gain_officiel:.2f} €)".replace(".", ",")
                        if gain_officiel > 0 else "GAGNÉ CP !"
                    )
                elif cheval["num"] in top3:
                    resultat = f"Outsider Placé ({'-'.join(map(str, top3))})"
                else:
                    resultat = f"Perdu ({'-'.join(map(str, top3))})"

            tickets.append([
                date_str, reunion_label, f"Course {course['num']}", f"{course['distance']}m",
                "Couplé Placé", profil, f"{base['num']} - {cheval['num']}", "1,00",
                resultat, _texte_gain(resultat, gain_officiel, estimation), deplacements,
            ])

        top3_recente = [cheval["num"] for cheval in sorted(chevaux, key=lambda x: x["rg_rec"])[:3]]
        statut_cg = "À courir"
        gain_cg = 0.0
        estimation_cg = None
        if len(top2) == 2:
            if all(num in top3_recente for num in top2):
                gain_cg = _rapport_paire(rapports, "cg", top2[0], top2[1])
                estimation_cg = _estimer_rapport_combinaison(chevaux, top2)
                statut_cg = f"CG TOUCHÉ ! ({gain_cg:.2f} €)" if gain_cg > 0 else "CG TOUCHÉ !"
            else:
                statut_cg = "Perdu"
        tickets.append([
            date_str, reunion_label, f"Course {course['num']}", f"{course['distance']}m",
            "Couplé Gagnant Top 3", "Top 3 Récente",
            " - ".join(map(str, top3_recente)), "3,00", statut_cg,
            _texte_gain(statut_cg, gain_cg, estimation_cg), deplacements,
        ])

        if arch._flt(course.get("distance", 0)) >= 2700:
            top6_recente = [cheval["num"] for cheval in sorted(chevaux, key=lambda x: x["rg_rec"])[:6]]
            statut_trio = "À courir"
            gain_trio = 0.0
            estimation_trio = None
            if len(top3) == 3:
                if all(num in top6_recente for num in top3):
                    gain_trio = rapports.get("trio", 0.0)
                    estimation_trio = _estimer_rapport_combinaison(
                        chevaux, top3, mise=0.5
                    )
                    statut_trio = f"TRIO TOUCHÉ ! ({gain_trio:.2f} €)" if gain_trio > 0 else "TRIO TOUCHÉ !"
                else:
                    statut_trio = "Perdu"
            tickets.append([
                date_str, reunion_label, f"Course {course['num']}", f"{course['distance']}m",
                "Trio Top 6 Récente", "Top 6 Récente",
                " - ".join(map(str, top6_recente)), "10,00", statut_trio,
                _texte_gain(statut_trio, gain_trio, estimation_trio), deplacements,
            ])

    coups_surs, outsiders = arch.selectionner_tests_reunion(courses, drivers_etoiles)
    for profil, selections in (
        ("Test Coup Sûr", coups_surs),
        ("Test Meilleur Outsider", outsiders),
    ):
        for selection in selections:
            course = selection["course"]
            cheval = selection["cheval"]
            resultat = _resultat_simple_gagnant(course, cheval)
            rapports_sg = course.get("rapports", {}).get("sg", {})
            gain_sg = arch._flt(
                rapports_sg.get(cheval["num"], rapports_sg.get(str(cheval["num"]), 0.0))
            )
            cote_sg = arch._flt(cheval.get("cote"))
            estimation_sg = cote_sg if gain_sg <= 0 and cote_sg > 0 else None
            tickets.append([
                date_str, reunion_label, f"Course {course['num']}", f"{course['distance']}m",
                "Simple Gagnant", profil, f"N°{cheval['num']} {cheval['nom']} ({profil})",
                "1,00", resultat, _texte_gain(resultat, gain_sg, estimation_sg),
                _texte_deplacements_course(course, drivers_deplacement),
            ])

    return tickets, coups_surs, outsiders


def _records_paris_classeur(fichier):
    classeur = openpyxl.load_workbook(BytesIO(fichier), data_only=True, read_only=True)
    try:
        if "Paris_Bankroll" not in classeur.sheetnames:
            raise ValueError("L'onglet 'Paris_Bankroll' est introuvable.")
        feuille = classeur["Paris_Bankroll"]
        entetes = {str(valeur or "").strip(): index for index, valeur in enumerate(next(feuille.iter_rows(values_only=True)), start=0)}
        requises = ("Date", "Reunion", "Course", "Distance", "Type_Pari", "Profil", "Ticket", "Mise_EUR", "Resultat")
        manquantes = [nom for nom in requises if nom not in entetes]
        if manquantes:
            raise ValueError(f"Colonnes manquantes dans 'Paris_Bankroll' : {', '.join(manquantes)}")
        paris = []
        for ligne in feuille.iter_rows(min_row=2, values_only=True):
            if not ligne[entetes["Date"]]:
                continue
            enregistrement = [str(ligne[entetes[nom]] or "") for nom in requises]
            index_deplacement = entetes.get("Dépl. 1-2")
            deplacement = (
                str(ligne[index_deplacement] or "")
                if index_deplacement is not None else ""
            )
            index_gain = entetes.get("Gain (€)")
            gain = (
                str(ligne[index_gain] or "")
                if index_gain is not None else _gain_historique(enregistrement[8])
            )
            enregistrement.extend((gain, deplacement))
            paris.append(enregistrement)

        courses = []
        if "Courses_Stats" in classeur.sheetnames:
            feuille_courses = classeur["Courses_Stats"]
            entetes_courses = {
                str(valeur or "").strip(): index
                for index, valeur in enumerate(next(feuille_courses.iter_rows(values_only=True)), start=0)
            }
            colonnes_courses = ("Date", "Hippodrome", "Course", "Distance", "Arrivee", "Top3_Recente", "CG_Top3", "Trio_Top6")
            manquantes = [nom for nom in colonnes_courses if nom not in entetes_courses]
            if manquantes:
                raise ValueError(f"Colonnes manquantes dans 'Courses_Stats' : {', '.join(manquantes)}")
            courses = [
                [str(ligne[entetes_courses[nom]] or "") for nom in colonnes_courses]
                for ligne in feuille_courses.iter_rows(min_row=2, values_only=True)
                if ligne[entetes_courses["Date"]]
            ]
        return paris, courses
    finally:
        classeur.close()


def _tableau_financier(paris):
    strategies = {}
    for ligne in paris:
        nom = f"{ligne[4]} ({ligne[5]})" if ligne[5] else ligne[4]
        stats = strategies.setdefault(nom, [0, 0, 0.0, 0.0])
        mise = arch._flt(ligne[7])
        gain = _gain_resultat(ligne[8])
        stats[0] += 1
        stats[1] += int(_est_gagne(ligne[8]))
        stats[2] += mise
        stats[3] += gain

    lignes = []
    for nom, (tickets, gagnes, mise, gains) in sorted(strategies.items()):
        net = gains - mise
        lignes.append({
            "Stratégie / Profil": nom,
            "Tickets": tickets,
            "Gagnés": gagnes,
            "Réussite": f"{gagnes / tickets * 100:.1f}%" if tickets else "0,0%",
            "Total misé": f"{mise:.2f} €",
            "Total encaissé": f"{gains:.2f} €",
            "Bénéfice net": f"{net:+.2f} €",
            "ROI": f"{net / mise * 100:+.1f}%" if mise else "0,0%",
        })
    return lignes


def _tableau_hippodromes(courses):
    hippos = {}
    for ligne in courses:
        hippo = str(ligne[1]).strip().upper() or "INCONNU"
        stats = hippos.setdefault(hippo, [0, 0, 0, 0, 0])
        stats[0] += 1
        stats[1] += int(ligne[6] == "OUI")
        stats[2] += int(ligne[7] == "OUI")
        distance = arch._flt(str(ligne[3]).replace("m", ""))
        if distance >= 2700:
            stats[3] += 1
            stats[4] += int(ligne[7] == "OUI")

    lignes = []
    for hippo, (total, cg, trio, longues, trio_long) in sorted(hippos.items(), key=lambda item: item[1][0], reverse=True):
        lignes.append({
            "Hippodrome": hippo,
            "Courses": total,
            "CG Top 3": cg,
            "% CG": f"{cg / total * 100:.1f}%" if total else "0,0%",
            "Trio Top 6": trio,
            "% Trio": f"{trio / total * 100:.1f}%" if total else "0,0%",
            "Courses >= 2700 m": longues,
            "Trio >= 2700 m": trio_long,
            "% Trio longue": f"{trio_long / longues * 100:.1f}%" if longues else "-",
        })
    return lignes


def _exporter_xlsx(tickets):
    classeur = openpyxl.Workbook()
    feuille = classeur.active
    feuille.title = "Tickets du jour"
    feuille.append(ENTETES_PARIS_ARCHIVE + ["Gain (€)"])
    for ticket in tickets:
        feuille.append(ticket[:9] + [ticket[10], ticket[9]])
    feuille.freeze_panes = "A2"
    feuille.auto_filter.ref = feuille.dimensions
    for colonne in feuille.columns:
        largeur = max(len(str(cellule.value or "")) for cellule in colonne)
        feuille.column_dimensions[colonne[0].column_letter].width = min(max(largeur + 2, 12), 40)
    sortie = BytesIO()
    classeur.save(sortie)
    classeur.close()
    sortie.seek(0)
    return sortie.getvalue()


def main():
    st.set_page_config(page_title="TurfAnalyste Mobile", page_icon="🏇", layout="centered")
    st.markdown(
        """
        <style>
        .block-container { max-width: 760px; padding: 1rem 1rem 2rem; }
        div[data-baseweb="tab"] { min-height: 3rem; padding: .65rem .55rem; }
        div[data-testid="stButton"] button, div[data-testid="stDownloadButton"] button {
            min-height: 2.8rem; width: 100%;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.title("TurfAnalyste Mobile")
    st.caption("Classements PMU, tickets et suivi des archives")

    date_course = st.date_input("Date des courses", value=date.today())
    date_str = date_course.strftime("%d%m%Y")
    actualiser = st.button("Actualiser les données PMU")

    if actualiser or st.session_state.get("pmu_date") != date_str:
        st.session_state["pmu_date"] = date_str
        st.session_state["pmu_courses_cache"] = {}
        try:
            with st.spinner("Chargement des réunions de trot..."):
                st.session_state["pmu_reunions"] = mt.lire_reunions_trot(date_str)
            st.session_state["pmu_erreur_reunions"] = ""
        except Exception as erreur:
            st.session_state["pmu_reunions"] = []
            st.session_state["pmu_erreur_reunions"] = str(erreur)

    reunions = st.session_state.get("pmu_reunions", [])
    if st.session_state.get("pmu_erreur_reunions"):
        st.error(f"Impossible de charger le programme PMU : {st.session_state['pmu_erreur_reunions']}")

    courses = []
    drivers_etoiles = mt.charger_drivers()
    drivers_deplacement = set()
    reunion_label = ""
    if reunions:
        libelles = [
            f"R{reunion.get('numOfficiel')} - {reunion.get('hippodrome', {}).get('libelleCourt', 'Hippodrome')}"
            for reunion, _ in reunions
        ]
        choix_reunion = st.selectbox("Réunion de trot", libelles)
        index_reunion = libelles.index(choix_reunion)
        reunion, courses_trot = reunions[index_reunion]
        numero_reunion = reunion.get("numOfficiel")
        reunion_label = choix_reunion
        st.session_state["pmu_erreur_courses"] = ""
        cle_cache = (date_str, str(numero_reunion), tuple(drivers_etoiles))
        cache_courses = st.session_state.setdefault("pmu_courses_cache", {})
        if actualiser:
            cache_courses.clear()
        if cle_cache not in cache_courses:
            try:
                with st.spinner("Chargement des partants et calcul des classements..."):
                    cache_courses[cle_cache] = mt.charger_courses_reunion(
                        date_str, numero_reunion, courses_trot, drivers_etoiles
                    )
                st.session_state["pmu_erreur_courses"] = ""
            except Exception as erreur:
                st.session_state["pmu_erreur_courses"] = str(erreur)
        courses = cache_courses.get(cle_cache, [])
        hippodrome = reunion.get("hippodrome", {})
        drivers_deplacement = _drivers_deplacement_12(
            courses,
            drivers_etoiles,
            (
                hippodrome.get("libelleCourt", ""),
                hippodrome.get("libelleLong", ""),
            ),
        )
        if st.session_state.get("pmu_erreur_courses"):
            st.error(f"Impossible de charger les partants : {st.session_state['pmu_erreur_courses']}")
    else:
        st.info("Aucune réunion de trot trouvée pour cette date.")

    tickets, coups_surs, outsiders = construire_tickets_jour(
        courses, date_str, reunion_label, drivers_etoiles, drivers_deplacement
    )
    tab_tickets, tab_classements, tab_archives = st.tabs([
        "Tickets & Coups Sûrs",
        "Classements par Course",
        "Archives & Stats",
    ])

    with tab_tickets:
        st.subheader("Coups sûrs du jour")
        for titre, selections in (("Coups sûrs", coups_surs), ("Meilleurs outsiders", outsiders)):
            st.markdown(f"**{titre}**")
            if not selections:
                st.caption("Aucune sélection disponible.")
            for selection in selections:
                course = selection["course"]
                cheval = selection["cheval"]
                cote = f"{selection['cote']:.1f}" if selection["cote"] else "indisponible"
                etoile = " · Driver étoilé" if selection["etoile"] else ""
                st.write(
                    f"Course {course['num']} — N°{cheval['num']} {cheval['nom']} "
                    f"· Forme récente {cheval['rec']} pts · Cote {cote}{etoile}"
                )
        st.subheader("Tickets calculés")
        if tickets:
            st.dataframe(
                [dict(zip(COLONNES_TICKETS, ticket)) for ticket in tickets],
                hide_index=True,
                width="stretch",
                alt="Tickets du jour, résultats, gains et partants Dépl. 1-2",
            )
        else:
            st.info("Les tickets apparaîtront après le chargement d'une réunion.")

    with tab_classements:
        st.subheader("Classements des partants")
        st.caption("Les scores utilisent le barème Forme Générale, Récente et Passée ainsi que le bonus des drivers étoilés.")
        st.caption("Drivers étoilés : " + (", ".join(drivers_etoiles) if drivers_etoiles else "aucun"))
        if courses:
            libelles_courses = [
                f"Course {course['num']} — {course['libelle']} ({course['distance']} m)"
                for course in courses
            ]
            choix_course = st.selectbox("Course", libelles_courses)
            course = courses[libelles_courses.index(choix_course)]
            arrivee = course.get("arrivee", [])
            if arrivee:
                st.caption("Arrivée : " + " - ".join(map(str, arrivee[:5])))
            classements = []
            for cheval in course.get("chevaux", []):
                driver = str(cheval.get("driver", ""))
                etoile = any(driver_etoile in driver.upper() for driver_etoile in drivers_etoiles)
                if _cle_driver(driver) in drivers_deplacement:
                    driver = f"{driver} [DÉPL. 1-2]"
                classements.append({
                    "N°": cheval["num"],
                    "Cheval": cheval["nom"],
                    "Driver": driver,
                    "Étoilé": "Oui" if etoile else "",
                    "Cote": cheval["cote"] or "-",
                    "Forme récente": cheval["rec"],
                    "Rg récent": cheval["rg_rec"],
                    "Forme générale": cheval["gen"],
                    "Rg général": cheval["rg_gen"],
                    "Forme passée": cheval["pas"],
                    "Rg passé": cheval["rg_pas"],
                    "Ferrage": cheval["ferrage"],
                    "7 dernières sorties": cheval["sorties"],
                })
            st.dataframe(
                classements,
                hide_index=True,
                width="stretch",
                alt="Classements des partants et badges des drivers qualifiés",
            )
        else:
            st.info("Aucun classement à afficher.")

    with tab_archives:
        st.subheader("Historique et rentabilité")
        fichier = st.file_uploader(
            "Importer historique_turf.xlsx",
            type=["xlsx"],
            help="Le classeur importé est consulté pour cette session et ne remplace pas le fichier local.",
        )
        try:
            if fichier is not None:
                paris, courses_archivees = _records_paris_classeur(fichier.getvalue())
                origine = "Classeur importé"
            else:
                paris = [
                    list(ligne[:9])
                    + [
                        _gain_historique(ligne[8]),
                        ligne[9] if len(ligne) > 9 else "",
                    ]
                    for ligne in arch.charger_paris()
                ]
                courses_archivees = arch.charger_courses_stats()
                origine = "Archives locales"
            st.caption(origine)
            if paris:
                st.dataframe(
                    _tableau_financier(paris),
                    hide_index=True,
                    width="stretch",
                    alt="Rentabilité des stratégies archivées",
                )
                st.markdown("**Historique des paris**")
                st.dataframe(
                    [dict(zip(COLONNES_TICKETS, ligne)) for ligne in reversed(paris)],
                    hide_index=True,
                    width="stretch",
                    alt="Historique détaillé des tickets archivés",
                )
            else:
                st.info("Aucun pari archivé dans ce classeur.")
            stats_hippodromes = _tableau_hippodromes(courses_archivees)
            if stats_hippodromes:
                st.markdown("**Statistiques par hippodrome**")
                st.dataframe(
                    stats_hippodromes,
                    hide_index=True,
                    width="stretch",
                    alt="Réussite des stratégies par hippodrome",
                )
        except Exception as erreur:
            st.error(f"Impossible de lire les archives : {erreur}")

        st.markdown("**Export des tickets du jour**")
        st.download_button(
            "Télécharger l'export Excel",
            data=_exporter_xlsx(tickets),
            file_name=f"tickets_pmu_{date_str}.xlsx",
            mime=MIME_XLSX,
        )


if __name__ == "__main__":
    main()

import json
import os
import re
import requests

DOSSIER_APP = os.path.dirname(os.path.abspath(__file__))
FICHIER_DRIVERS = os.path.join(DOSSIER_APP, "drivers_etoiles.json")
BASE_URL = "https://" + "online.turfinfo.api.pmu.fr" + "/rest/client/61/programme/"

DRIVERS_DEFAUT = [
    "ABRIVARD", "RAFFIN", "BAZIRE", "NIVARD", "ROCHARD",
    "THOMAIN", "VERCRUYSSE", "GELORMINI", "MOTTIEZ", "LAGADEUC"
]

BAREME = {
    "1": 50, "2": 40, "3": 30, "4": 20, "5": 10,
    "6": 5, "7": 5, "8": 3, "9": 2,
    "R": 0, "0": -5, "D": -10
}

def charger_drivers():
    if os.path.exists(FICHIER_DRIVERS):
        try:
            with open(FICHIER_DRIVERS, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    sauvegarder_drivers(DRIVERS_DEFAUT)
    return list(DRIVERS_DEFAUT)

def sauvegarder_drivers(liste):
    propre = sorted(list(set(d.strip().upper() for d in liste if d.strip())))
    with open(FICHIER_DRIVERS, "w", encoding="utf-8") as f:
        json.dump(propre, f, ensure_ascii=False, indent=2)

def extraire_7_sorties(musique_brute):
    if not musique_brute:
        return []
    propre = re.sub(r"\(\d+\)", " ", str(musique_brute)).upper()
    tokens = re.findall(r"([0-9DRAT])[AMPO]", propre)
    if not tokens:
        tokens = re.findall(r"[0-9DRAT]", propre)
    return [("D" if t in ("A", "T") else t) for t in tokens[:7]]

def calculer_notes_cheval(partant, drivers_etoiles):
    sorties = extraire_7_sorties(partant.get("musique", ""))
    pts = [BAREME.get(s, 0) for s in sorties]
    while len(pts) < 7:
        pts.append(0)

    driver_nom = str(partant.get("driver", "")).upper()
    bonus_drv = 50 if any(d in driver_nom for d in drivers_etoiles) else 0

    ferrage = str(partant.get("deferre", "")).upper()
    bonus_fer = 50 if any(f in ferrage for f in ("QUATRE", "ANTERIEURS", "POSTERIEURS", "D4", "DA", "DP")) else 0
    bonus = bonus_drv + bonus_fer

    fer_court = "D4" if "QUATRE" in ferrage else ("DA" if "ANTERIEURS" in ferrage else ("DP" if "POSTERIEURS" in ferrage else "Ferré"))
    cote = partant.get("dernierRapportDirect", {}).get("rapport", 0) or partant.get("dernierRapportReference", {}).get("rapport", 0)

    return {
        "num": partant.get("numPmu", 0),
        "nom": partant.get("nom", ""),
        "driver": partant.get("driver", ""),
        "ferrage": fer_court,
        "sorties": " ".join(sorties),
        "cote": cote,
        "gen": sum(pts[0:7]) + bonus,
        "rec": sum(pts[0:4]) + bonus,
        "pas": sum(pts[3:7]) + bonus
    }

def lire_reunions_trot(date_str):
    rep = requests.get(BASE_URL + date_str, timeout=10)
    rep.raise_for_status()
    reunions = rep.json().get("programme", {}).get("reunions", [])
    res = []
    for r in reunions:
        c_trot = [
            c for c in r.get("courses", [])
            if any(m in (c.get("discipline", "") + " " + c.get("specialite", "")).upper() for m in ("TROT", "ATTELE", "MONTE"))
        ]
        if c_trot:
            res.append((r, c_trot))
    return res

def lire_rapports_pmu(date_str, num_r, num_c):
    rapports = {"sg": {}, "cp": {}, "cg": {}, "trio": 0.0, "trio_base": 0.0}
    try:
        rep = requests.get(f"{BASE_URL}{date_str}/R{num_r}/C{num_c}/rapports-definitifs?specialisation=INTERNET", timeout=6)
        if rep.status_code == 200:
            for pari in rep.json():
                tp = str(pari.get("typePari", "")).upper()
                for r in pari.get("rapports", []):
                    div = (r.get("dividendePourUnEuro") or 0) / 100.0
                    comb = r.get("combinaison", [])
                    if tp in ("E_SIMPLE_GAGNANT", "SIMPLE_GAGNANT") and len(comb) == 1:
                        rapports["sg"][comb[0]] = div
                    elif tp == "COUPLE_PLACE" and len(comb) == 2:
                        rapports["cp"][tuple(sorted(comb))] = div
                    elif tp == "COUPLE_GAGNANT" and len(comb) == 2:
                        rapports["cg"][tuple(sorted(comb))] = div
                    elif tp in ("E_TRIO", "TRIO") and div > 0:
                        if tp == "TRIO" or rapports["trio_base"] == 0:
                            rapports["trio_base"] = div
                            rapports["trio"] = round(div / 2.0, 2)  # Flexi 50% (10 €)
                    elif tp == "TRIO_ORDRE" and div > 0 and rapports["trio"] == 0:
                        rapports["trio"] = round(div / 2.0, 2)
    except Exception:
        pass
    return rapports

def charger_courses_reunion(date_str, num_r, courses_trot, drivers_etoiles):
    resultat = []
    for c in courses_trot:
        num_c = c.get("numOrdre")
        rep_p = requests.get(f"{BASE_URL}{date_str}/R{num_r}/C{num_c}/participants", timeout=10)
        if rep_p.status_code == 200:
            partants = [p for p in rep_p.json().get("participants", []) if p.get("statut") == "PARTANT"]
            notes = [calculer_notes_cheval(p, drivers_etoiles) for p in partants]
            for crit, cle in (("gen", "rg_gen"), ("rec", "rg_rec"), ("pas", "rg_pas")):
                for rang, chv in enumerate(sorted(notes, key=lambda x: x[crit], reverse=True), start=1):
                    chv[cle] = rang
            notes.sort(key=lambda x: x["rg_gen"])
            arrivee = c.get("ordreArrivee", [])
            arr_flat = [a[0] for a in arrivee if a] if arrivee else []
            rapports = lire_rapports_pmu(date_str, num_r, num_c) if arr_flat else {"sg": {}, "cp": {}, "cg": {}, "trio": 0.0, "trio_base": 0.0}
            resultat.append({
                "num": num_c,
                "libelle": c.get("libelle", ""),
                "distance": c.get("distance", 0),
                "discipline": c.get("discipline", ""),
                "chevaux": notes,
                "arrivee": arr_flat,
                "rapports": rapports
            })
    return resultat

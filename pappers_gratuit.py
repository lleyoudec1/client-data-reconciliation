"""
Enrichissement d'une liste de SIREN via l'API Annuaire des Entreprises (gratuite, sans clé).
API : https://recherche-entreprises.api.gouv.fr

Champs récupérés :
  - domaine_activite      : code NAF + secteur d'activité
  - entreprise_cessee     : Oui / Non
  - entreprise_employeuse : Oui / Non
  - effectif              : tranche de salariés
  - representants         : dirigeants (nom, prénom, qualité)

Usage :
  1. Renseignez les variables de configuration ci-dessous.
  2. Lancez : python pappers_gratuit.py
  3. Le fichier de résultats est créé à côté du fichier d'entrée.

Dépendances : pip install requests pandas openpyxl
"""

import sys
import time
import requests
import pandas as pd
from pathlib import Path

# ─────────────────────────────────────────────
#  CONFIGURATION — À MODIFIER
# ─────────────────────────────────────────────

INPUT_FILE   = r"chemin\vers\votre\fichier_clients.xlsx"   # Chemin vers votre fichier (xlsx ou csv)
SIREN_COLUMN = "SIREN"           # Nom de la colonne SIREN, ou None pour détection auto
OUTPUT_FILE  = None              # Fichier de sortie, ou None pour auto (resultats_<input>.xlsx)
DELAY        = 1                 # Secondes entre chaque requête (respecter l'API)

# ─────────────────────────────────────────────
#  TABLES DE CORRESPONDANCE
# ─────────────────────────────────────────────

TRANCHE_EFFECTIF = {
    "NN": "Non employeur",
    "00": "0 salarié",
    "01": "1-2 salariés",
    "02": "3-5 salariés",
    "03": "6-9 salariés",
    "11": "10-19 salariés",
    "12": "20-49 salariés",
    "21": "50-99 salariés",
    "22": "100-199 salariés",
    "31": "200-249 salariés",
    "32": "250-499 salariés",
    "41": "500-999 salariés",
    "42": "1 000-1 999 salariés",
    "51": "2 000-4 999 salariés",
    "52": "5 000-9 999 salariés",
    "53": "10 000 salariés et plus",
}

SECTION_NAF = {
    "A": "Agriculture, sylviculture et pêche",
    "B": "Industries extractives",
    "C": "Industrie manufacturière",
    "D": "Production et distribution d'énergie",
    "E": "Eau, assainissement, gestion des déchets",
    "F": "Construction",
    "G": "Commerce, réparation d'automobiles",
    "H": "Transports et entreposage",
    "I": "Hébergement et restauration",
    "J": "Information et communication",
    "K": "Activités financières et d'assurance",
    "L": "Activités immobilières",
    "M": "Activités spécialisées, scientifiques et techniques",
    "N": "Activités de services administratifs et de soutien",
    "O": "Administration publique",
    "P": "Enseignement",
    "Q": "Santé humaine et action sociale",
    "R": "Arts, spectacles et activités récréatives",
    "S": "Autres activités de services",
    "T": "Ménages en tant qu'employeurs",
    "U": "Activités extra-territoriales",
}

# ─────────────────────────────────────────────
#  FONCTIONS
# ─────────────────────────────────────────────

API_URL = "https://recherche-entreprises.api.gouv.fr/search"


def detect_siren_column(df):
    """Trouve automatiquement la colonne contenant les numéros SIREN."""
    for col in df.columns:
        if "siren" in col.lower():
            return col
    # Cherche une colonne avec des valeurs à 9 chiffres
    for col in df.columns:
        sample = df[col].dropna().astype(str).str.strip()
        if sample.str.match(r"^\d{9}$").mean() > 0.8:
            return col
    return None


def query_siren(siren):
    """Interroge l'API pour un SIREN et retourne un dict de résultats."""
    siren_str = str(siren).strip().zfill(9)

    try:
        response = requests.get(
            API_URL,
            params={"q": siren_str, "per_page": 1},
            timeout=15,
        )
        response.raise_for_status()
        data = response.json()
    except requests.exceptions.Timeout:
        return _empty_result("Timeout — API non disponible")
    except requests.exceptions.RequestException as e:
        return _empty_result(f"Erreur réseau : {e}")

    results = data.get("results", [])
    if not results:
        return _empty_result("SIREN introuvable")

    e = results[0]
    siege = e.get("siege", {})

    # — domaine_activite —
    code_naf = e.get("activite_principale") or siege.get("activite_principale", "")
    section  = e.get("section_activite_principale", "")
    libelle_section = SECTION_NAF.get(section, "")
    if code_naf and libelle_section:
        domaine_activite = f"{code_naf} — {libelle_section}"
    elif code_naf:
        domaine_activite = code_naf
    else:
        domaine_activite = "Non renseigné"

    # — entreprise_cessee —
    etat = e.get("etat_administratif") or siege.get("etat_administratif", "")
    if etat == "F":
        entreprise_cessee = "Oui"
    elif etat == "A":
        entreprise_cessee = "Non"
    else:
        entreprise_cessee = "Inconnu"

    # — entreprise_employeuse (depuis le siège) —
    employeur = siege.get("caractere_employeur", "")
    if employeur == "O":
        entreprise_employeuse = "Oui"
    elif employeur == "N":
        entreprise_employeuse = "Non"
    else:
        entreprise_employeuse = "Inconnu"

    # — effectif —
    tranche = e.get("tranche_effectif_salarie") or siege.get("tranche_effectif_salarie", "")
    annee   = e.get("annee_tranche_effectif_salarie") or siege.get("annee_tranche_effectif_salarie", "")
    if tranche:
        label = TRANCHE_EFFECTIF.get(str(tranche), f"Code {tranche}")
        effectif = f"{label} ({annee})" if annee else label
    else:
        effectif = "Non renseigné"

    # — representants (dirigeants) —
    dirigeants = e.get("dirigeants", [])
    parts = []
    for d in dirigeants:
        qualite = d.get("qualite", "")
        if d.get("type_dirigeant") == "personne physique":
            prenom = d.get("prenoms", "")
            nom    = d.get("nom", "")
            parts.append(f"{prenom} {nom} [{qualite}]".strip())
        else:
            denomination = d.get("denomination", "")
            parts.append(f"{denomination} [{qualite}]".strip())
    representants = " | ".join(parts) if parts else "Non renseigné"

    return {
        "domaine_activite":      domaine_activite,
        "entreprise_cessee":     entreprise_cessee,
        "entreprise_employeuse": entreprise_employeuse,
        "effectif":              effectif,
        "representants":         representants,
        "erreur":                "",
    }


def _empty_result(erreur):
    return {
        "domaine_activite":      "",
        "entreprise_cessee":     "",
        "entreprise_employeuse": "",
        "effectif":              "",
        "representants":         "",
        "erreur":                erreur,
    }


# ─────────────────────────────────────────────
#  PROGRAMME PRINCIPAL
# ─────────────────────────────────────────────

def main():
    input_path = Path(INPUT_FILE)
    if not input_path.exists():
        print(f"[ERREUR] Fichier introuvable : {input_path.resolve()}")
        sys.exit(1)

    # Lecture du fichier
    print(f"Lecture de {input_path.name}...")
    if input_path.suffix.lower() == ".csv":
        df = pd.read_csv(input_path, dtype=str)
    else:
        df = pd.read_excel(input_path, dtype=str)

    # Détection de la colonne SIREN
    col = SIREN_COLUMN or detect_siren_column(df)
    if col is None:
        print("[ERREUR] Colonne SIREN introuvable. Renseignez SIREN_COLUMN dans la configuration.")
        print(f"  Colonnes disponibles : {list(df.columns)}")
        sys.exit(1)
    print(f"Colonne SIREN détectée : « {col} »")

    sirens = df[col].dropna().astype(str).str.strip()
    total  = len(sirens)
    print(f"{total} SIREN à traiter.\n")

    # Requêtes API
    rows = []
    errors = 0
    for i, siren in enumerate(sirens, start=1):
        print(f"  [{i:>{len(str(total))}}/{total}] {siren} ...", end=" ", flush=True)
        result = query_siren(siren)
        result["siren_traite"] = siren
        rows.append(result)

        if result["erreur"]:
            print(f"ERREUR — {result['erreur']}")
            errors += 1
        else:
            print(f"OK — {result['entreprise_cessee'] == 'Non' and 'Active' or 'Cessée'} | {result['effectif']}")

        if i < total:
            time.sleep(DELAY)

    # Construction du fichier de sortie
    df_results = pd.DataFrame(rows)

    COLS_ORDRE = [
        "domaine_activite",
        "entreprise_cessee",
        "entreprise_employeuse",
        "effectif",
        "representants",
        "erreur",
    ]

    df_final = df.copy()
    df_final["siren_traite"] = sirens.values
    for col_out in COLS_ORDRE:
        df_final[col_out] = df_results[col_out].values

    df_final.drop(columns=["siren_traite"], inplace=True, errors="ignore")

    out_path = Path(OUTPUT_FILE) if OUTPUT_FILE else input_path.parent / f"resultats_{input_path.stem}.xlsx"
    df_final.to_excel(out_path, index=False)

    print(f"\n{'─'*50}")
    print(f"Terminé. {total - errors}/{total} SIREN enrichis avec succès.")
    print(f"Fichier de sortie : {out_path.resolve()}")
    if errors:
        print(f"  ({errors} erreur(s) — voir colonne « erreur » dans le fichier)")


if __name__ == "__main__":
    main()

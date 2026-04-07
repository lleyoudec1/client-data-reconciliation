"""
Enrichissement email d'une liste de clients B2B via SIREN.

Pour chaque entreprise sans email :
  1. Interroge l'API Annuaire des Entreprises pour récupérer le site web officiel
  2. Si absent, effectue une recherche DuckDuckGo
  3. Scrape les pages du site pour extraire les adresses email de contact

Colonnes ajoutées au fichier de sortie :
  - Email contact       : adresse email trouvée
  - Site web trouvé     : URL du site web
  - Source site web     : comment le site a été trouvé (API / DuckDuckGo)
  - Pages sources emails: pages scrapées ayant fourni l'email

Usage :
  1. Renseignez les variables de configuration ci-dessous.
  2. Lancez : python scrape_emails_from_siren.py
  3. Le fichier de résultats est écrit au chemin OUTPUT_FILE.

Dépendances : pip install requests pandas openpyxl duckduckgo_search beautifulsoup4
"""

import re
import sys
import time
import requests
import pandas as pd
from pathlib import Path
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from duckduckgo_search import DDGS

# ─────────────────────────────────────────────
#  CONFIGURATION — À MODIFIER
# ─────────────────────────────────────────────

INPUT_FILE   = r"chemin\vers\votre\fichier_clients_enrichi.xlsx"
OUTPUT_FILE  = r"chemin\vers\votre\fichier_clients_enrichi_emails.xlsx"
SIREN_COLUMN = "SIREN"
NOM_COLUMN   = "Nom"
EMAIL_COLUMN = "Email contact"   # Colonne à remplir (doit exister ou sera créée)

DELAY_API    = 0.5   # Secondes entre requêtes API Annuaire
DELAY_SCRAPE = 1.0   # Secondes entre scraping de pages

# ─────────────────────────────────────────────
#  CONSTANTES
# ─────────────────────────────────────────────

API_URL = "https://recherche-entreprises.api.gouv.fr/search"

# Pages de contact à scraper en priorité
CONTACT_PATHS = [
    "/contact", "/contact.html", "/contact.php",
    "/nous-contacter", "/contactez-nous",
    "/about", "/a-propos",
    "/mentions-legales",
]

EMAIL_REGEX = re.compile(
    r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"
)

# Domaines email à exclure (génériques / non pertinents)
EXCLUDE_DOMAINS = {
    "exemple.fr", "example.com", "exemple.com",
    "sentry.io", "wixpress.com", "wordpress.com",
    "schemas.microsoft.com",
}

# ─────────────────────────────────────────────
#  FONCTIONS — API
# ─────────────────────────────────────────────

def get_website_from_api(siren):
    """Retourne l'URL du site web officiel depuis l'API Annuaire, ou None."""
    try:
        resp = requests.get(
            API_URL,
            params={"q": str(siren).strip(), "per_page": 1},
            timeout=10,
        )
        if resp.status_code == 429:
            print("    [Rate limit API] pause 5s...")
            time.sleep(5)
            return None
        resp.raise_for_status()
        results = resp.json().get("results", [])
        if results:
            return results[0].get("siege", {}).get("site_internet") or None
    except requests.exceptions.RequestException:
        pass
    return None


def get_website_from_ddg(nom, ville=None):
    """Recherche le site web via DuckDuckGo et retourne l'URL ou None."""
    query = f"{nom} {ville or ''} site officiel".strip()
    try:
        with DDGS() as ddg:
            results = list(ddg.text(query, max_results=3))
        for r in results:
            url = r.get("href", "")
            # Filtre les résultats génériques (annuaires, réseaux sociaux)
            if any(x in url for x in ["linkedin", "facebook", "societe.com", "pappers", "verif.com"]):
                continue
            return url
    except Exception:
        pass
    return None

# ─────────────────────────────────────────────
#  FONCTIONS — SCRAPING
# ─────────────────────────────────────────────

def extract_emails_from_html(html):
    """Extrait les adresses email d'une page HTML, en filtrant les faux positifs."""
    emails = set(EMAIL_REGEX.findall(html))
    filtered = set()
    for email in emails:
        domain = email.split("@")[-1].lower()
        if domain not in EXCLUDE_DOMAINS and not domain.endswith(".png") and not domain.endswith(".jpg"):
            filtered.add(email.lower())
    return filtered


def scrape_emails_from_site(base_url):
    """
    Scrape le site web pour trouver des emails.
    Essaie la page d'accueil puis les pages de contact.
    Retourne (set_emails, liste_pages_sources).
    """
    headers = {"User-Agent": "Mozilla/5.0 (compatible; data-enrichment-bot/1.0)"}
    found_emails = set()
    pages_scraped = []

    # Normalise l'URL de base
    if not base_url.startswith("http"):
        base_url = "https://" + base_url

    parsed = urlparse(base_url)
    root = f"{parsed.scheme}://{parsed.netloc}"

    urls_to_try = [base_url] + [root + path for path in CONTACT_PATHS]

    for url in urls_to_try:
        try:
            resp = requests.get(url, headers=headers, timeout=8, allow_redirects=True)
            if resp.status_code != 200:
                continue
            emails = extract_emails_from_html(resp.text)
            if emails:
                found_emails.update(emails)
                pages_scraped.append(url)
                if len(found_emails) >= 3:  # Suffisamment d'emails trouvés
                    break
            time.sleep(DELAY_SCRAPE)
        except requests.exceptions.RequestException:
            continue

    return found_emails, pages_scraped


def pick_best_email(emails):
    """
    Choisit le meilleur email parmi une liste.
    Préfère contact@, info@, accueil@ aux adresses personnelles.
    """
    if not emails:
        return None
    priority_prefixes = ["contact", "info", "accueil", "hello", "bonjour", "commercial", "direction"]
    for prefix in priority_prefixes:
        for email in emails:
            if email.startswith(prefix + "@"):
                return email
    return sorted(emails)[0]  # Alphabétique par défaut

# ─────────────────────────────────────────────
#  PROGRAMME PRINCIPAL
# ─────────────────────────────────────────────

def main():
    input_path = Path(INPUT_FILE)
    if not input_path.exists():
        print(f"[ERREUR] Fichier introuvable : {input_path.resolve()}")
        sys.exit(1)

    print(f"Lecture de {input_path.name}...")
    df = pd.read_excel(input_path, dtype=str)
    df = df.fillna("")

    # Vérifie les colonnes nécessaires
    for col in [SIREN_COLUMN, NOM_COLUMN]:
        if col not in df.columns:
            print(f"[ERREUR] Colonne introuvable : « {col} »")
            print(f"  Colonnes disponibles : {list(df.columns)}")
            sys.exit(1)

    # Crée la colonne email si elle n'existe pas
    if EMAIL_COLUMN not in df.columns:
        df[EMAIL_COLUMN] = ""

    # Crée les colonnes de suivi
    for col in ["Site web trouvé", "Source site web", "Pages sources emails"]:
        if col not in df.columns:
            df[col] = ""

    # Sélectionne les lignes à traiter
    def siren_valide(s):
        return bool(re.match(r"^\d{9}$", str(s).strip()))

    mask = (
        df[SIREN_COLUMN].apply(siren_valide) &
        (df[EMAIL_COLUMN].str.strip() == "")
    )
    indices = df[mask].index.tolist()
    total = len(indices)

    print(f"{len(df)} lignes totales | {total} lignes à traiter (SIREN valide + sans email)\n")

    errors = 0
    for count, idx in enumerate(indices, start=1):
        row = df.loc[idx]
        siren = str(row[SIREN_COLUMN]).strip()
        nom   = str(row[NOM_COLUMN]).strip()

        print(f"  [{count:>{len(str(total))}}/{total}] {nom} ({siren}) ...", flush=True)

        # Étape 1 — Site web via API
        website = get_website_from_api(siren)
        source  = "API Annuaire" if website else None
        time.sleep(DELAY_API)

        # Étape 2 — Site web via DuckDuckGo si non trouvé
        if not website:
            ville = str(row.get("Ville", "")).strip()
            website = get_website_from_ddg(nom, ville)
            source  = "DuckDuckGo" if website else None

        if not website:
            print("    → Site web introuvable")
            errors += 1
            continue

        df.at[idx, "Site web trouvé"] = website
        df.at[idx, "Source site web"] = source
        print(f"    → Site : {website} ({source})")

        # Étape 3 — Scraping emails
        emails, pages = scrape_emails_from_site(website)
        email = pick_best_email(emails)

        if email:
            df.at[idx, EMAIL_COLUMN]          = email
            df.at[idx, "Pages sources emails"] = " | ".join(pages)
            print(f"    → Email trouvé : {email}")
        else:
            print("    → Aucun email trouvé")
            errors += 1

    # Sauvegarde
    output_path = Path(OUTPUT_FILE)
    df.to_excel(output_path, index=False)

    print(f"\n{'─'*50}")
    print(f"Terminé. {total - errors}/{total} emails enrichis.")
    print(f"Fichier de sortie : {output_path.resolve()}")


if __name__ == "__main__":
    main()

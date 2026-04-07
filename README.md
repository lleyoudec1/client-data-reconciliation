# Client Data Reconciliation — Pipeline d'enrichissement B2B

Pipeline Python pour enrichir une base de données clients B2B à partir de numéros SIREN, en utilisant des APIs publiques gratuites et du scraping de sites web.

## Contexte

Ce projet automatise l'enrichissement d'un fichier clients B2B (~200 entreprises) en deux étapes :

1. **Enrichissement des données entreprise** via l'API Annuaire des Entreprises (data.gouv.fr)
2. **Recherche d'emails de contact** via scraping de sites web

Aucune clé API ni abonnement payant requis.

---

## Pipeline

```
clients_b2b.xlsx
      │
      ▼
[1] pappers_gratuit.py
      │  → domaine_activité, statut, effectif, dirigeants
      ▼
clients_b2b_enrichi.xlsx
      │
      ▼
[2] scrape_emails_from_siren.py
      │  → email de contact, site web
      ▼
clients_b2b_enrichi_emails.xlsx
```

---

## Scripts

### 1. `pappers_gratuit.py` — Enrichissement entreprise

Lit un fichier Excel contenant des numéros SIREN et ajoute 5 colonnes :

| Colonne ajoutée | Description |
|---|---|
| `domaine_activite` | Code NAF / libellé d'activité principale |
| `entreprise_cessee` | Entreprise active ou cessée (booléen) |
| `entreprise_employeuse` | Employeur ou non (booléen) |
| `effectif` | Tranche d'effectif salarié |
| `representants` | Dirigeants principaux |

**Source :** [API Annuaire des Entreprises](https://recherche-entreprises.api.gouv.fr) — gratuite, sans inscription.

**Paramètres à configurer :**
```python
INPUT_FILE = r"chemin\vers\clients_b2b.xlsx"
SIREN_COLUMN = "SIREN"  # Nom exact de la colonne SIREN dans le fichier
```

**Exécution :**
```bash
python pappers_gratuit.py
```

Durée estimée : ~1 min 10 sec pour 220 entreprises (délai de 0,3 s entre requêtes).

---

### 2. `scrape_emails_from_siren.py` — Recherche d'emails

Pour chaque entreprise sans email dans le fichier :
1. Interroge l'API Annuaire pour récupérer le site web officiel
2. Si absent, effectue une recherche DuckDuckGo
3. Scrape les pages du site pour extraire les adresses email

**Colonnes ajoutées :**

| Colonne | Description |
|---|---|
| `Email contact` | Adresse email trouvée |
| `Site web trouvé` | URL du site web |
| `Source site web` | Comment le site a été trouvé (API / recherche) |
| `Pages sources emails` | Pages scrapées ayant fourni l'email |

**Comportement intelligent :**
- Ignore les lignes avec un SIREN invalide
- Ignore les lignes ayant déjà un email renseigné
- Préserve toutes les colonnes d'origine

**Paramètres à configurer :**
```python
INPUT_FILE = r"chemin\vers\clients_b2b_enrichi.xlsx"
OUTPUT_FILE = r"chemin\vers\clients_b2b_enrichi_emails.xlsx"
SIREN_COLUMN = "SIREN"
EMAIL_COLUMN = "Email contact"
```

**Exécution :**
```bash
python scrape_emails_from_siren.py
```

Durée estimée : 15–25 min pour ~170 entreprises (délai de 0,5 s entre requêtes).

---

## Installation

**Prérequis :** Python 3.10+

```bash
pip install requests pandas openpyxl duckduckgo_search beautifulsoup4
```

---

## Format du fichier d'entrée

Le fichier Excel doit contenir au minimum :

| SIREN | Nom | Ville |
|---|---|---|
| 123456789 | Entreprise A | Paris |
| 987654321 | Entreprise B | Lyon |
| 456789123 | Entreprise C | Marseille |

- Les SIRENs invalides (non numériques, mauvaise longueur) sont ignorés automatiquement.
- Les autres colonnes sont préservées telles quelles dans le fichier de sortie.

---

## Gestion des erreurs

| Erreur | Cause | Comportement |
|---|---|---|
| HTTP 429 | Rate limiting API | Logged, ligne ignorée |
| SIREN invalide | Format incorrect | Skipped silentement |
| Site non scrapable | Timeout / accès refusé | Email laissé vide |
| DuckDuckGo sans résultat | Nom d'entreprise trop générique | Email laissé vide |

---

## Stack technique

- **Python** — pandas, requests, openpyxl, beautifulsoup4
- **API Annuaire des Entreprises** — `recherche-entreprises.api.gouv.fr`
- **DuckDuckGo Search** — bibliothèque `duckduckgo_search`
- **Excel (.xlsx)** — format d'entrée et de sortie

---

## Structure du projet

```
.
├── README.md
├── pappers_gratuit.py          # Étape 1 : enrichissement données entreprise
├── scrape_emails_from_siren.py # Étape 2 : recherche emails
├── clients_b2b.xlsx            # Fichier d'entrée (non versionné)
└── .gitignore
```

---

## Limites connues

- L'API Annuaire ne retourne que les dirigeants principaux (pas tous les mandataires)
- Le scraping d'emails dépend de la qualité et structure des sites web
- DuckDuckGo peut retourner des résultats non pertinents pour des noms d'entreprises génériques
- Les APIs publiques peuvent être temporairement indisponibles

---

## Licence

MIT

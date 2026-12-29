"""Configuration globale de l'application ICAE Streamlit."""
import os
import unicodedata
from pathlib import Path

# ── Chemins ────────────────────────────────────────────────────────────────
APP_DIR = Path(__file__).resolve().parent


def _trouver_dossier(*candidats) -> Path:
    """Premier dossier existant, en remontant depuis l'application."""
    for parent in APP_DIR.parents:
        for rel in candidats:
            if (parent / rel).is_dir():
                return parent / rel
    return APP_DIR / "donnees"          # absent : l'application propose le chargement


# Classeurs pays et CEMAC. Peut être imposé par la variable ICAE_DOSSIER_CLASSEURS.
CONSOLIDES = Path(os.environ.get("ICAE_DOSSIER_CLASSEURS") or _trouver_dossier(
    "01_Classeurs_ICAE", "Livrable_Final/01_Classeurs_ICAE",
    "Livrables/01_ICAE_Consolides_Corriges"))
CEMAC_TEMPLATE = CONSOLIDES / "ICAE_CEMAC_Consolide.xlsx"
ASSETS = APP_DIR / "assets"
LOGO_PATH = ASSETS / "logo_beac.jpg"

# ── Pays (ordre BEAC : CMR, RCA, CNG, GAB, GNQ, TCD) ──────────────────────
COUNTRY_CODES = ["CMR", "RCA", "CNG", "GAB", "GNQ", "TCD"]
COUNTRY_NAMES = {
    "CMR": "Cameroun",
    "RCA": "République centrafricaine",
    "CNG": "Congo",
    "GAB": "Gabon",
    "GNQ": "Guinée équatoriale",
    "TCD": "Tchad",
}

_DU = {"CMR": "du Cameroun", "RCA": "de la République centrafricaine", "CNG": "du Congo",
       "GAB": "du Gabon", "GNQ": "de la Guinée équatoriale", "TCD": "du Tchad",
       "CEMAC": "de la CEMAC"}
_AU = {"CMR": "au Cameroun", "RCA": "en République centrafricaine", "CNG": "au Congo",
       "GAB": "au Gabon", "GNQ": "en Guinée équatoriale", "TCD": "au Tchad",
       "CEMAC": "dans la CEMAC"}


_LE = {"CMR": "le Cameroun", "RCA": "la République centrafricaine", "CNG": "le Congo",
       "GAB": "le Gabon", "GNQ": "la Guinée équatoriale", "TCD": "le Tchad"}


def le_pays(code: str) -> str | None:
    """« le Cameroun » ; None si ce n'est pas un code pays."""
    return _LE.get(code)


def nom_pays(code: str) -> str:
    return "CEMAC" if code == "CEMAC" else COUNTRY_NAMES.get(code, code)


def etiquette_pays(code: str) -> str:
    """« CMR — Cameroun »"""
    return "CEMAC" if code == "CEMAC" else f"{code} — {nom_pays(code)}"


def du_pays(code: str) -> str:
    """« du Cameroun », « de la Guinée équatoriale »…"""
    return _DU.get(code, f"de {code}")


def au_pays(code: str) -> str:
    """« au Cameroun », « en Guinée équatoriale »…"""
    return _AU.get(code, f"pour {code}")


# ── Secteurs ──────────────────────────────────────────────────────────────
# Les classeurs écrivent les secteurs sans accents : clé sans accents → libellé
_SECTEURS = {
    "produits de base": "Produits de base",
    "demande privee": "Demande privée",
    "secteur public": "Secteur public",
    "financement du secteur prive": "Financement du secteur privé",
}


def cle_secteur(nom: str) -> str:
    """Nom en minuscules et sans accents, pour les comparaisons."""
    t = unicodedata.normalize("NFKD", str(nom)).encode("ascii", "ignore").decode()
    return " ".join(t.lower().split())


def libelle_secteur(nom: str) -> str:
    return _SECTEURS.get(cle_secteur(nom), str(nom))


# Année de base par défaut de l'agrégat CEMAC
ANNEE_BASE_CEMAC = 2023

PIB_REF_YEAR = "2019"
# Poids PIB de référence (milliards FCFA) — source : ICAE_CEMAC_Consolide.xlsx
# Volumes chaînés de 2019
PIB_2014 = {
    "CMR": 22310.90,
    "RCA": 830.35,
    "CNG": 4346.14,
    "GAB": 3297.98,
    "GNQ": 5046.69,
    "TCD": 8637.90,
}
PIB_TOTAL = sum(PIB_2014.values())
POIDS_PIB = {k: v / PIB_TOTAL for k, v in PIB_2014.items()}

# ── Constantes de calcul ──────────────────────────────────────────────────
SYM_FACTOR = 200          # C = 200*(X-X_1)/(X+X_1)
I_INIT = 100              # valeur initiale de l'indice récursif
DENOM_FLOOR = 1e-9        # plancher pour division par zéro dans TCS
SIGMA_FLOOR = 1e-6        # plancher écart-type
SUM_M_CAP = 199.999       # cap sur sum_m pour éviter explosions

# ── Couleurs ──────────────────────────────────────────────────────────────
# Palette contrôlée pour le daltonisme ; une couleur = toujours la même entité
COULEURS = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17"]
COULEUR_AUTRE = "#6a4ce2"
ENCRE = "#191919"          # valeurs observées et totaux
COULEURS_SECTEURS = dict(zip(_SECTEURS, COULEURS))
COULEURS_PAYS = dict(zip(COUNTRY_CODES, COULEURS))
COULEURS_MODELES = dict(zip(["Bridge", "U-MIDAS", "PC", "DFM"], COULEURS))
COLOR_HIST = "#1F4E79"     # bleu foncé – données historiques
COLOR_HIST_BG = "#DCE6F1"  # bleu clair – fond historique
COLOR_FCST = "#E26B0A"     # orange foncé – prévisions
COLOR_FCST_BG = "#FDE9D9"  # orange clair – fond prévisions

# ── Mode cloud ────────────────────────────────────────────────────────────
# Vrai sur Hugging Face : pas de dossier partagé, et fichiers effacés à chaque redémarrage
# (sauf les comptes, sur le disque durable : voir core/acces.py)
CLOUD_MODE = bool(os.environ.get("SPACE_ID"))

# ── Modèles Nowcast ───────────────────────────────────────────────────────
NOWCAST_MODELS = ["Bridge", "U-MIDAS", "PC", "DFM"]

# ── Types d'agrégation par défaut pour les variables connues ──────────────
# "sum" = Flux (somme), "mean" = Taux/Indice (moyenne), "last" = Stock (fin de période)
# Clefs en minuscules partielles pour le matching par label.
_STOCK_KEYWORDS = [
    "monnaie", "m2", "masse monétaire", "masse mon",
    "circulation fiduciaire", "crédit à l'économie", "crédit a l'economie",
    "créances nettes", "creances_nettes", "crédit",
    "inverse créances", "inverse_creances", "inverse du taux",
]
_RATE_KEYWORDS = [
    "taux", "inverse", "ipc", "variation m2", "ratio",
    "créances douteuses", "créances en souffrance",
    "creances_douteuses", "taux_creances",
]

def get_default_agg_type(var_name: str) -> str:
    """Retourne le type d'agrégation par défaut pour une variable.

    Returns 'sum' (flux), 'mean' (taux/indice) ou 'last' (stock).
    """
    vl = var_name.lower()
    for kw in _STOCK_KEYWORDS:
        if kw in vl:
            return "last"
    for kw in _RATE_KEYWORDS:
        if kw in vl:
            return "mean"
    return "sum"  # défaut = flux

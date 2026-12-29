"""État partagé entre les modules : un « dossier » par pays.

Chaque dossier réunit le classeur d'origine, les données utilisées, les paramètres
et le calcul. Les modules lisent tous le même dossier : ils ne peuvent plus
mélanger les données de deux pays.
"""
import hashlib

import pandas as pd
import streamlit as st

from config import CLOUD_MODE, CONSOLIDES, etiquette_pays
from core.icae_engine import calculer_pays
from core.periodes import label_trimestre, mois_annee
from io_utils.excel_reader import (
    detecter_pays, feuille_par_defaut, lire_classeur_pays, lire_tableau, noms_feuilles)
from io_utils.export_pays import ecrire_classeur_pays
from ui.acces import controler_pays, pays_autorises

LIBELLES_SIGMA = {
    "fixed": "Fixe (année de base)",
    "rolling": "Glissant",
    "uniform": "Uniforme (1/σ = 1)",
}


def empreinte(contenu: bytes) -> str:
    """Identifiant court d'un fichier, pour les clés des widgets."""
    return hashlib.sha1(contenu).hexdigest()[:10]


@st.cache_data(show_spinner="Lecture du classeur…", max_entries=16)
def lire(contenu: bytes, nom: str, feuille_donnees: str = "Donnees_calcul",
         feuille_codif: str = "Codification") -> dict:
    return lire_classeur_pays(contenu, nom, feuille_donnees, feuille_codif)


# ── Dossiers pays ─────────────────────────────────────────────────────────
def dossiers() -> dict:
    """Dossiers calculés pendant la session, limités aux pays autorisés."""
    tous = st.session_state.setdefault("dossiers", {})
    return {c: d for c, d in tous.items() if c in pays_autorises()}


def deposer(pays: str, *, source: bytes, nom: str, feuille_donnees: str,
            donnees: pd.DataFrame, codification: pd.DataFrame, base_year: int,
            sigma_mode: str, rolling_window: int = 12,
            prevues: pd.DataFrame | None = None) -> dict:
    """Calcule l'ICAE et range le dossier du pays. Lève ValueError si impossible."""
    calcul = calculer_pays(donnees, codification, base_year, sigma_mode, rolling_window)
    st.session_state["version"] = st.session_state.get("version", 0) + 1
    d = dict(pays=pays, source=source, nom=nom, feuille_donnees=feuille_donnees,
             donnees=donnees, codification=codification, base_year=base_year,
             sigma_mode=sigma_mode, rolling_window=rolling_window, prevues=prevues,
             calcul=calcul, version=st.session_state["version"])
    st.session_state.setdefault("dossiers", {})[pays] = d
    return d


def excel_pays(d: dict) -> bytes:
    return ecrire_classeur_pays(d["source"], d["calcul"], d["codification"], d["donnees"],
                                d["pays"], d["prevues"], d["feuille_donnees"])


def icae_date(d: dict) -> pd.Series:
    """ICAE mensuel indexé par date."""
    r = d["calcul"]["results"]
    return pd.Series(r["icae"].values, index=pd.DatetimeIndex(r["dates"]))


def libelles(codification: pd.DataFrame) -> dict:
    """{code: « CODE — Libellé »}"""
    return {r.Code: f"{r.Code} — {r.Label}" for r in codification.itertuples()}


def premier_trimestre_prevu(d: dict) -> str | None:
    """Premier trimestre dont l'ICAE dépend de valeurs prévues (« 2026-T1 »)."""
    if d["prevues"] is None:
        return None
    actives = d["calcul"]["results"]["active_cols"]
    lignes = d["prevues"][actives].any(axis=1)
    return label_trimestre(d["donnees"]["Date"][lignes.values].min()) if lignes.any() else None


# ── Choix d'un classeur ───────────────────────────────────────────────────
def fichiers_du_dossier(pays: list | None = None) -> dict:
    """{nom: chemin} des classeurs pays du dossier partagé, selon les droits."""
    pays = pays_autorises() if pays is None else pays
    if CLOUD_MODE or not CONSOLIDES.is_dir():
        return {}
    out = {}
    for p in sorted(CONSOLIDES.glob("ICAE_*_Consolide*.xlsx")):
        code, _ = detecter_pays(p.name)
        if code in pays:
            out[p.name] = p
    return out


SESSION = "Pays déjà calculé"


def choisir_classeur(cle: str, libelle: str = "Classeur ICAE du pays (.xlsx)",
                     session: bool = False) -> tuple:
    """Choix de la source. Retourne (source choisie, contenu, nom) ; contenu None si absent.

    La liste des sources ne dépend pas des calculs déjà faits : sinon le choix en
    cours, et le fichier chargé, seraient perdus après chaque calcul.
    """
    dossier = fichiers_du_dossier()
    options = [SESSION] * session + ["Importer un fichier"]
    if dossier:
        options.append("Dossier des classeurs ICAE")
    if session and f"{cle}_source" not in st.session_state and not dossiers():
        st.session_state[f"{cle}_source"] = "Importer un fichier"
    source = st.radio("Source des données", options, horizontal=True, key=f"{cle}_source")
    if source == "Importer un fichier":
        f = st.file_uploader(libelle, type=["xlsx"], key=f"{cle}_upload")
        return source, (f.getvalue() if f else None), (f.name if f else None)
    if source == "Dossier des classeurs ICAE":
        nom = st.selectbox("Fichier", list(dossier), key=f"{cle}_fichier")
        st.caption(f"Dossier : {CONSOLIDES}")
        return source, dossier[nom].read_bytes(), nom
    return source, None, None


def fixer_pays(pays: str | None, cle: str) -> str:
    """Pays détecté, sinon demandé à l'utilisateur ; contrôle ensuite les droits."""
    if pays is None:
        st.warning("Le pays n'a pas pu être déterminé, ni par le nom du fichier, ni par "
                   "les codes des variables. Choisissez-le.")
        pays = st.selectbox("Pays du fichier", pays_autorises(), index=None,
                            format_func=etiquette_pays, key=f"{cle}_pays",
                            placeholder="Choisissez un pays")
        if pays is None:
            st.stop()
    controler_pays(pays)
    return pays


def choisir_dossier(cle: str) -> dict:
    """Dossier d'un pays déjà calculé pendant la session."""
    ds = dossiers()
    if not ds:
        st.info("Aucun pays n'a encore été calculé. Lancez le calcul dans le **Module 1**, "
                "ou importez un fichier.")
        st.stop()
    # Le dernier pays calculé est proposé ; un choix fait ensuite est conservé jusqu'au calcul suivant
    dernier = max(ds, key=lambda p: ds[p]["version"])
    return ds[st.selectbox("Pays", list(ds), list(ds).index(dernier), format_func=etiquette_pays,
                           key=f"{cle}_dossier_{ds[dernier]['version']}")]


def donnees_observees(d: dict) -> pd.DataFrame:
    """Données d'un dossier sans les valeurs prévues dans le Module 2."""
    if d["prevues"] is None:
        return d["donnees"]
    cols = [c for c in d["donnees"].columns if c != "Date"]
    df = d["donnees"].copy()
    df[cols] = df[cols].mask(d["prevues"][cols].values)
    pleines = df[cols].notna().any(axis=1)
    return df.loc[:pleines[pleines].index[-1]]


def choisir_mois(libelle: str, mois: list, defaut: int, cle: str):
    """Liste déroulante de mois en français."""
    return st.selectbox(libelle, mois, index=defaut, format_func=mois_annee, key=cle)


# ── Chargement commun aux Modules 2 et 3 ──────────────────────────────────
def charger_donnees(cle: str, freq: str = "Mensuelle") -> dict | None:
    """Séries à utiliser : pays déjà calculé, classeur ICAE ou simple tableau.

    Retourne None si rien n'est encore choisi, sinon {id, pays, nom, source, donnees,
    codification, base_year, sigma_mode, rolling_window, feuille_donnees, libelles}.
    `codification` vaut None pour un simple tableau : l'ICAE n'est alors pas calculable.
    """
    libelle = "Classeur ICAE du pays, ou tableau avec les dates en première colonne (.xlsx)"
    if freq == "Mensuelle":
        source, contenu, nom = choisir_classeur(cle, libelle, session=True)
        if source == SESSION:
            d = choisir_dossier(cle)
            return {**{c: d[c] for c in ("pays", "nom", "source", "codification", "base_year",
                                         "sigma_mode", "rolling_window", "feuille_donnees")},
                    "donnees": donnees_observees(d), "libelles": libelles(d["codification"]),
                    "id": f"session_{d['pays']}_{empreinte(d['source'])}"}
    else:
        f = st.file_uploader(f"Fichier de données {freq.lower()}s (.xlsx)", type=["xlsx"],
                             key=f"{cle}_upload_{freq}")
        contenu, nom = (f.getvalue(), f.name) if f else (None, None)
    if contenu is None:
        return None
    k = empreinte(contenu)
    try:
        feuilles = noms_feuilles(contenu)
        if freq == "Mensuelle" and {"Donnees_calcul", "Codification"} <= set(feuilles):
            lu = lire(contenu, nom)
            for a in lu["avertissements"]:
                st.warning(a)
            pays = fixer_pays(lu["pays"], f"{cle}_{k}")
            base = dict(codification=lu["codification"], base_year=lu["base_year"],
                        sigma_mode=lu["sigma_mode"], rolling_window=12,
                        feuille_donnees="Donnees_calcul")
            deja = dossiers().get(pays)
            if deja and deja["source"] == contenu:      # mêmes réglages que le Module 1
                base = {c: deja[c] for c in base}
            return {**base, "pays": pays, "nom": nom, "source": contenu, "id": k,
                    "donnees": lu["donnees"], "libelles": libelles(base["codification"])}
        feuille = feuilles[0]
        if len(feuilles) > 1:
            feuille = st.selectbox("Feuille", feuilles, feuille_par_defaut(contenu, feuilles, freq),
                                   key=f"{cle}_feuille_{k}")
        t, _ = lire_tableau(contenu, feuille, freq)
        for a in t.attrs["avertissements"]:
            st.warning(a)
    except Exception as e:
        st.error(f"❌ Lecture impossible : {e}")
        st.stop()
    pays = detecter_pays(nom)[0]
    if pays:
        controler_pays(pays)
    donnees = t.reset_index(drop=True)
    donnees.insert(0, "Date", t.index.to_timestamp())
    return dict(id=f"{k}_{feuille}", pays=pays, nom=nom, source=contenu, donnees=donnees,
                codification=None, base_year=None, sigma_mode=None, rolling_window=None,
                feuille_donnees=feuille, libelles={c: c for c in t.columns})

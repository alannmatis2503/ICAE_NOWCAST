"""Lecture et contrôle des classeurs Excel ICAE."""
import ast
import io
import zipfile
import operator
import re

import numpy as np
import openpyxl
import pandas as pd

from config import COUNTRY_CODES, COUNTRY_NAMES, cle_secteur
from core.periodes import est_annee, parse_trimestre


def list_sheets(filepath) -> list:
    """Liste les feuilles d'un fichier Excel."""
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    names = wb.sheetnames
    wb.close()
    return names


def read_consignes(filepath, sheet="Consignes") -> dict:
    """Lit l'année de base dans la feuille Consignes (2023 par défaut)."""
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    base_year = 2023
    for row in wb[sheet].iter_rows(min_row=1, max_row=40, max_col=2, values_only=True):
        if len(row) > 1 and str(row[0] or "").strip().lower().startswith("année de base"):
            try:
                base_year = int(float(row[1]))
            except (TypeError, ValueError):
                pass
            break
    wb.close()
    return {"base_year": base_year}


def read_codification(filepath, sheet="Codification") -> pd.DataFrame:
    """Lit la feuille Codification et normalise ses noms de colonnes."""
    df = pd.read_excel(filepath, sheet_name=sheet, engine="openpyxl")
    motifs = [("code", "Code"), ("label", "Label"), ("libell", "Label"),
              ("unit", "Unite_Source"), ("source", "Unite_Source"),
              ("sect", "Secteur"), ("prior", "PRIOR"), ("stat", "Statut")]
    col_map = {}
    for c in df.columns:
        cible = next((nom for m, nom in motifs if m in str(c).lower()), None)
        if cible and cible not in col_map.values():
            col_map[c] = cible
    return df.rename(columns=col_map)


def rename_columns_to_codes(donnees: pd.DataFrame,
                            codification: pd.DataFrame) -> pd.DataFrame:
    """Renomme les colonnes de Donnees_calcul (libellés) en codes."""
    if not {"Code", "Label"} <= set(codification.columns):
        return donnees
    l2c = {str(l).strip(): c for l, c in zip(codification["Label"], codification["Code"])}
    return donnees.rename(columns={
        c: l2c[str(c).strip()] for c in donnees.columns
        if c != "Date" and str(c).strip() in l2c})


def read_donnees_calcul(filepath, sheet="Donnees_calcul") -> pd.DataFrame:
    """Lit les séries mensuelles brutes (dates en première colonne)."""
    df = pd.read_excel(filepath, sheet_name=sheet, engine="openpyxl")
    if df.shape[1] == 0:
        return pd.DataFrame({"Date": pd.to_datetime([])})
    df = df.rename(columns={df.columns[0]: "Date"})
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    # Lignes sans date et colonnes sans en-tête : éléments parasites de la feuille
    df = df.dropna(subset=["Date"]).reset_index(drop=True)
    return df[[c for c in df.columns if not str(c).startswith("Unnamed")]]


# ────────────────────────────────────────────────────────────────────────────
# Lecture complète et contrôlée d'un classeur pays
# ────────────────────────────────────────────────────────────────────────────
FEUILLES_REQUISES = ("Codification", "Donnees_calcul")
_OPERATEURS = {ast.Add: operator.add, ast.Sub: operator.sub,
               ast.Mult: operator.mul, ast.Div: operator.truediv}


def evaluer_arithmetique(formule: str):
    """Valeur d'une formule purement numérique (« =113.93+1 »), sinon None."""
    def ev(n):
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return float(n.value)
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            return -ev(n.operand) if isinstance(n.op, ast.USub) else ev(n.operand)
        if isinstance(n, ast.BinOp) and type(n.op) in _OPERATEURS:
            return _OPERATEURS[type(n.op)](ev(n.left), ev(n.right))
        raise ValueError
    try:
        return ev(ast.parse(formule.lstrip("="), mode="eval").body)
    except (ValueError, SyntaxError, ZeroDivisionError):
        return None


def detecter_pays(nom: str, codes=()) -> tuple:
    """(code pays ou None, avertissement ou "").

    Le préfixe des codes de variables (CMR01…) prime sur le nom du fichier.
    """
    par_nom = [c for c in COUNTRY_CODES
               if re.search(rf"(?<![A-Z]){c}(?![A-Z])", str(nom).upper())]
    par_nom = par_nom[0] if len(par_nom) == 1 else None
    prefixes = {str(c).strip().upper()[:3] for c in codes if str(c).strip()}
    par_codes = [c for c in COUNTRY_CODES if c in prefixes]
    par_codes = par_codes[0] if len(par_codes) == 1 else None
    if par_nom and par_codes and par_nom != par_codes:
        return par_codes, (f"Le nom du fichier indique {par_nom}, mais ses variables "
                           f"sont codées {par_codes} : il est traité comme {par_codes}.")
    return par_codes or par_nom, ""


def verifier_type_classeur(feuilles: list) -> None:
    """Lève une erreur explicite si le fichier n'est pas un classeur ICAE pays."""
    if all(f in feuilles for f in FEUILLES_REQUISES):
        return
    if "Poids_PIB" in feuilles or "ICAE_Pays" in feuilles:
        raise ValueError("Ce fichier est le classeur CEMAC, alors qu'un classeur pays "
                         "est attendu ici. L'agrégat CEMAC se calcule dans le Module 4.")
    if any("pib" in f.lower() for f in feuilles):
        raise ValueError("Ce fichier semble contenir des données de PIB : il s'utilise "
                         "dans le Module 3. Un classeur ICAE pays est attendu ici.")
    manque = [f for f in FEUILLES_REQUISES if f not in feuilles]
    raise ValueError("Feuille(s) absente(s) : " + ", ".join(manque)
                     + f". Feuilles trouvées : {', '.join(feuilles)}.")


def noms_feuilles(contenu: bytes) -> list:
    """Noms des feuilles. ValueError si le fichier n'est pas un classeur .xlsx lisible."""
    try:
        with zipfile.ZipFile(io.BytesIO(contenu)) as z:
            z.getinfo("xl/workbook.xml")
        wb = openpyxl.load_workbook(io.BytesIO(contenu), read_only=True)
    except Exception:
        raise ValueError("ce fichier n'est pas un classeur Excel lisible. Il est peut-être abîmé ou "
                         "protégé par un mot de passe. Ouvrez-le dans Excel, puis enregistrez-le au "
                         "format .xlsx") from None
    noms = wb.sheetnames
    wb.close()
    return noms


def feuille_par_defaut(contenu: bytes, feuilles: list, freq: str) -> int:
    """Rang de la première feuille dont les dates ont la fréquence voulue, sinon 0."""
    for i, f in enumerate(feuilles):
        dates = pd.read_excel(io.BytesIO(contenu), sheet_name=f, usecols=[0], engine="openpyxl")
        if dates.shape[1] and detecter_frequence(dates.iloc[:, 0]) == freq:
            return i
    return 0


def _valeurs_formules_perdues(contenu: bytes, donnees: pd.DataFrame, sheet: str) -> list:
    """Complète les cellules de formule enregistrées sans valeur.

    C'est le cas d'un classeur réenregistré par un programme. Retourne les
    cellules dont la formule n'a pas pu être évaluée.
    """
    wb = openpyxl.load_workbook(io.BytesIO(contenu), read_only=True)
    lignes = wb[sheet].iter_rows(values_only=True)
    entetes = list(next(lignes))
    par_date = {d: i for i, d in enumerate(donnees["Date"])}
    echecs = []
    for ligne in lignes:
        formules = [(n, v) for n, v in zip(entetes[1:], ligne[1:])
                    if isinstance(v, str) and v.startswith("=") and n in donnees.columns]
        if not formules:
            continue
        i = par_date.get(pd.to_datetime(ligne[0], errors="coerce"))
        if i is None:
            continue
        for nom, v in formules:
            if pd.isna(donnees.at[i, nom]):
                val = evaluer_arithmetique(v)
                if val is None:
                    echecs.append(f"{nom} ({donnees.at[i, 'Date']:%Y-%m})")
                else:
                    donnees.at[i, nom] = val
    wb.close()
    return echecs


def _sigma_mode(contenu: bytes, n_codes: int) -> str:
    """« uniform » si la ligne 1/σ du classeur est entièrement fixée à 1."""
    wb = openpyxl.load_workbook(io.BytesIO(contenu), read_only=True)
    if "CALCUL_ICAE" not in wb.sheetnames:
        return "fixed"
    if "Pond_glissantes" in wb.sheetnames:         # classeur exporté en mode glissant
        return "rolling"
    ligne = next(wb["CALCUL_ICAE"].iter_rows(
        min_row=1, max_row=1, min_col=2, max_col=1 + n_codes, values_only=True), ())
    ligne = [str(v).strip().lstrip("=") for v in ligne if v is not None]
    wb.close()
    return "uniform" if ligne and all(v in ("1", "1.0") for v in ligne) else "fixed"


def lire_classeur_pays(contenu: bytes, nom: str, sheet_donnees: str = "Donnees_calcul",
                       sheet_codif: str = "Codification") -> dict:
    """Lit un classeur pays et contrôle son contenu.

    Retourne {nom, pays, base_year, sigma_mode, codification, donnees,
    avertissements, feuilles}. `donnees` : colonne Date + une colonne par code.
    Lève ValueError avec un message lisible si le fichier n'est pas exploitable.
    """
    noms_feuilles(contenu)      # message clair si le fichier est illisible
    feuilles = list_sheets(io.BytesIO(contenu))
    if (sheet_donnees, sheet_codif) == ("Donnees_calcul", "Codification"):
        verifier_type_classeur(feuilles)
    avert = []
    codif = read_codification(io.BytesIO(contenu), sheet=sheet_codif)
    manque = [c for c in ("Code", "Label", "Secteur", "PRIOR") if c not in codif.columns]
    if manque:
        raise ValueError(f"Feuille « {sheet_codif} » : colonne(s) absente(s) : "
                         + ", ".join(manque))
    codif = codif.dropna(subset=["Code"]).reset_index(drop=True)
    codif["Code"] = codif["Code"].astype(str).str.strip()
    if codif["Code"].duplicated().any():
        raise ValueError("Codes en double dans la codification : "
                         + ", ".join(codif.loc[codif["Code"].duplicated(), "Code"]))
    codif["PRIOR"] = pd.to_numeric(codif["PRIOR"], errors="coerce").fillna(0.0).astype(float)
    if "Statut" not in codif.columns:
        codif["Statut"] = "Actif"
    codif["Statut"] = codif["Statut"].fillna("Actif").astype(str)

    donnees = read_donnees_calcul(io.BytesIO(contenu), sheet=sheet_donnees)
    if donnees.empty:
        raise ValueError(f"Feuille « {sheet_donnees} » : aucune date reconnue en "
                         "première colonne.")
    echecs = _valeurs_formules_perdues(contenu, donnees, sheet_donnees)
    if echecs:
        avert.append("Cellules contenant une formule sans valeur enregistrée, traitées "
                     "comme vides : " + ", ".join(echecs[:8])
                     + ("…" if len(echecs) > 8 else "")
                     + ". Ouvrez puis enregistrez le classeur dans Excel pour les récupérer.")
    donnees = rename_columns_to_codes(donnees, codif)
    absentes = [c for c in codif["Code"] if c not in donnees.columns]
    if absentes:
        avert.append("Variables de la codification absentes des données : "
                     + ", ".join(absentes))
        codif = codif[~codif["Code"].isin(absentes)].reset_index(drop=True)
    if codif.empty:
        raise ValueError("Aucune variable de la codification n'a été retrouvée dans "
                         f"la feuille « {sheet_donnees} ».")
    codes = codif["Code"].tolist()
    inconnues = [str(c) for c in donnees.columns if c != "Date" and c not in codes]
    if inconnues:
        avert.append("Colonnes de données sans code, ignorées : " + ", ".join(inconnues))
    donnees = donnees[["Date"] + codes].copy()
    donnees[codes] = donnees[codes].apply(pd.to_numeric, errors="coerce")
    if donnees["Date"].duplicated().any():
        avert.append("Dates en double : seule la dernière ligne de chaque date est gardée.")
        donnees = donnees.drop_duplicates("Date", keep="last")
    donnees = donnees.sort_values("Date").reset_index(drop=True)
    # Lignes finales sans aucune donnée (mois préparés à l'avance)
    pleines = donnees[codes].notna().any(axis=1)
    if not pleines.any():
        raise ValueError(f"Feuille « {sheet_donnees} » : aucune valeur numérique.")
    donnees = donnees.loc[:pleines[pleines].index[-1]]

    pays, msg = detecter_pays(nom, codes)
    if msg:
        avert.append(msg)
    base = (read_consignes(io.BytesIO(contenu))["base_year"]
            if "Consignes" in feuilles else 2023)
    return {"nom": nom, "pays": pays, "base_year": base,
            "sigma_mode": _sigma_mode(contenu, len(codes)), "codification": codif,
            "donnees": donnees, "avertissements": avert, "feuilles": feuilles}


# ────────────────────────────────────────────────────────────────────────────
# Tableaux simples (séries à prévoir, indicateurs, PIB)
# ────────────────────────────────────────────────────────────────────────────
FREQ_PERIODE = {"Mensuelle": "M", "Trimestrielle": "Q", "Annuelle": "Y"}


def _periode(v, freq: str):
    """Valeur de la première colonne d'un tableau → période ; NaT si illisible."""
    if freq == "Trimestrielle":
        return parse_trimestre(v)
    if est_annee(v):
        return pd.Period(int(float(v)), freq="Y") if freq == "Annuelle" else pd.NaT
    d = pd.NaT if isinstance(v, (int, float)) else pd.to_datetime(v, errors="coerce")
    return pd.NaT if pd.isna(d) else d.to_period(FREQ_PERIODE[freq])


def detecter_frequence(valeurs: pd.Series) -> str | None:
    """Fréquence d'une colonne de dates : Mensuelle, Trimestrielle, Annuelle ou None."""
    v = valeurs.dropna()
    if v.empty:
        return None
    if v.map(est_annee).all():
        return "Annuelle"
    lues = pd.Series([parse_trimestre(x) for x in v]).notna()
    if lues.sum() < max(2, 0.8 * len(v)):
        return None
    if v.map(lambda x: isinstance(x, str) and re.search("[TQ]", x.upper()) is not None).all():
        return "Trimestrielle"
    d = pd.Series([_periode(x, "Mensuelle") for x in v]).dropna().sort_values()
    ecart = np.median(np.diff([p.ordinal for p in d]))
    return "Mensuelle" if ecart < 2 else "Trimestrielle" if ecart < 6 else "Annuelle"


def lire_tableau(contenu: bytes, feuille: str, freq: str | None = None) -> tuple:
    """Tableau « période en première colonne, une série par colonne suivante ».

    Retourne (DataFrame indexé par période et sans trou, fréquence).
    """
    df = pd.read_excel(io.BytesIO(contenu), sheet_name=feuille, engine="openpyxl")
    if df.shape[1] < 2:
        raise ValueError(f"La feuille « {feuille} » doit contenir une colonne de dates "
                         "et au moins une colonne de valeurs.")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(subset=[df.columns[0]])
    trouvee = detecter_frequence(df.iloc[:, 0])
    if trouvee is None:
        raise ValueError(f"La première colonne de la feuille « {feuille} » "
                         f"(« {df.columns[0]} ») ne contient pas de dates reconnues. "
                         "Écritures acceptées : 2024-01-01, 2024T1, 2024.")
    if freq and trouvee != freq:
        raise ValueError(f"La feuille « {feuille} » contient des données de fréquence "
                         f"« {trouvee.lower()} », alors que la fréquence « {freq.lower()} » "
                         "est attendue.")
    code = FREQ_PERIODE[trouvee]
    vals = df.iloc[:, 1:].apply(pd.to_numeric, errors="coerce")
    vals = vals.loc[:, vals.notna().any().values
                    & ~vals.columns.str.startswith("Unnamed")]
    vals.index = pd.PeriodIndex([_periode(v, trouvee) for v in df.iloc[:, 0]], freq=code)
    vals = vals[vals.index.notna()]
    if vals.empty or vals.shape[1] == 0:
        raise ValueError(f"La feuille « {feuille} » ne contient aucune valeur numérique.")
    if vals.index.has_duplicates:
        raise ValueError(f"La feuille « {feuille} » contient plusieurs lignes pour une même "
                         f"période : {vals.index[vals.index.duplicated()][0]}.")
    vals = vals.sort_index()
    pleines = np.flatnonzero(vals.notna().any(axis=1))
    vals = vals.iloc[pleines[0]:pleines[-1] + 1]
    return vals.reindex(pd.period_range(vals.index[0], vals.index[-1], freq=code)), trouvee


def pays_du_libelle(texte) -> str | None:
    """Code du pays (ou « CEMAC ») désigné par un libellé ou un code."""
    t = cle_secteur(texte)
    for c in COUNTRY_CODES:
        if t == c.lower() or cle_secteur(COUNTRY_NAMES[c]) in t:
            return c
    alias = {"centrafri": "RCA", "guinee equ": "GNQ", "cemac": "CEMAC", "zone beac": "CEMAC"}
    return next((c for m, c in alias.items() if m in t), detecter_pays(texte)[0])


def lire_pib_annuel(contenu: bytes, feuille: str) -> pd.DataFrame:
    """PIB annuel par pays, années en lignes ou pays en lignes.

    Retourne un DataFrame indexé par année, une colonne par code pays.
    """
    df = pd.read_excel(io.BytesIO(contenu), sheet_name=feuille, engine="openpyxl")
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if df.shape[1] < 2:
        raise ValueError(f"La feuille « {feuille} » ne contient pas de tableau de PIB.")
    df = df.dropna(subset=[df.columns[0]])
    t = df.set_index(df.columns[0])
    if not df.iloc[:, 0].map(est_annee).all():
        t = t.T
        t = t[[est_annee(a) for a in t.index]]
    t.index = [int(float(a)) for a in t.index]
    codes = [pays_du_libelle(c) for c in t.columns]
    t = t.loc[:, [c in COUNTRY_CODES for c in codes]]
    t.columns = [c for c in codes if c in COUNTRY_CODES]
    if t.empty or t.shape[1] == 0:
        raise ValueError(f"La feuille « {feuille} » n'a pas la forme attendue : une ligne par "
                         "année et une colonne par pays, ou l'inverse.")
    if t.columns.has_duplicates:
        raise ValueError("Plusieurs séries de PIB pour un même pays : "
                         + ", ".join(sorted(set(t.columns[t.columns.duplicated()]))))
    return t.apply(pd.to_numeric, errors="coerce").dropna(how="all").sort_index()

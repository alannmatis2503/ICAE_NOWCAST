"""Contrôle des données saisies : rien n'est corrigé ni ignoré sans être signalé."""
import re

import numpy as np
import pandas as pd

from core.periodes import lire_date, mois_annee

MAX_CITES = 8                    # nombre d'éléments cités dans un message
FENETRE_ATYPIQUE = 24            # derniers mois examinés pour les valeurs inhabituelles
_ESPACES = re.compile(r"[\s\u00a0\u202f']")


def citer(elements: list, n: int = MAX_CITES) -> str:
    """« a, b, c… (12 au total) »"""
    elements = [str(e) for e in elements]
    suite = f"… ({len(elements)} au total)" if len(elements) > n else ""
    return ", ".join(elements[:n]) + suite


def lire_nombre(v) -> float:
    """Nombre, y compris écrit en texte « 1 234,5 ». NaN si ce n'est pas un nombre.

    S'il n'y a qu'une virgule, elle est décimale. Avec un point et une virgule, le
    dernier des deux est décimal : « 1.234,5 » et « 1,234.5 » valent 1234,5.
    """
    if isinstance(v, bool) or v is None:
        return np.nan
    if not isinstance(v, str):
        x = pd.to_numeric(v, errors="coerce")
        return float(x) if np.ndim(x) == 0 and pd.notna(x) else np.nan
    t = _ESPACES.sub("", v).replace("−", "-")
    if "," in t and "." in t:
        t = t.replace("." if t.rfind(",") > t.rfind(".") else ",", "")
    t = t.replace(",", ".")
    return float(t) if re.fullmatch(r"[+-]?\d+(\.\d*)?([eE][+-]?\d+)?", t) else np.nan


def convertir(df: pd.DataFrame, reperes: list) -> tuple:
    """Colonnes numériques et messages sur les cases écrites en texte.

    reperes : libellé de chaque ligne (mois, trimestre…), pour situer les cases.
    """
    out, lus, refuses = {}, [], []
    for j, c in enumerate(df.columns):
        s = df.iloc[:, j]
        if s.dtype != object:
            out[j] = pd.to_numeric(s, errors="coerce").astype(float)
            continue
        out[j] = pd.Series([lire_nombre(v) for v in s], index=s.index, dtype=float)
        for repere, brut, x in zip(reperes, s, out[j]):
            if isinstance(brut, str) and brut.strip():
                (refuses if pd.isna(x) else lus).append(
                    f"{c} ({repere}) « {brut.strip()[:20]} »")
    messages = []
    if lus:
        messages.append("Nombres écrits en texte, convertis : " + citer(lus)
                        + ". Vérifiez-les, puis corrigez le classeur.")
    if refuses:
        messages.append("Cases qui ne contiennent pas un nombre, traitées comme vides : "
                        + citer(refuses) + ".")
    r = pd.DataFrame(out, index=df.index)
    r.columns = df.columns
    return r, messages


def controler_dates(dates: pd.Series) -> tuple:
    """Dates lues une à une. Retourne (premier jour de chaque mois, lignes non reconnues)."""
    lues = pd.Series([lire_date(v) for v in dates], index=dates.index, dtype="datetime64[ns]")
    mauvaises = [str(v).strip()[:20] for v, d in zip(dates, lues)
                 if pd.isna(d) and v is not None and str(v).strip() not in ("", "nan", "NaT")]
    return lues.dt.to_period("M").dt.to_timestamp(), mauvaises


def mois_absents(dates) -> list:
    """Mois manquants entre la première et la dernière date."""
    p = pd.PeriodIndex(pd.to_datetime(pd.Series(list(dates))), freq="M")
    if len(p) == 0:
        return []
    return [mois_annee(x.to_timestamp())
            for x in pd.period_range(p.min(), p.max(), freq="M").difference(p)]


def exiger_mois_consecutifs(dates) -> None:
    """Un mois absent décalerait tous les glissements annuels suivants : calcul refusé."""
    absents = mois_absents(dates)
    if absents:
        raise ValueError(
            f"mois absent(s) dans les données : {citer(absents)}. Sans ces lignes, les glissements "
            "annuels seraient faux. Ajoutez-les dans le classeur, puis rechargez-le.")


def cases_vides(donnees: pd.DataFrame, codes: list) -> list:
    """« CMR01 (mai 2024) » : cases vides entre la première et la dernière valeur."""
    out = []
    for c in codes:
        s = donnees[c]
        if s.notna().any():
            s = s.loc[s.first_valid_index():s.last_valid_index()]
            vides = donnees.loc[s.index[s.isna()], "Date"].tolist()
            if vides:
                suite = f" et {len(vides) - 1} autres mois" if len(vides) > 1 else ""
                out.append(f"{c} ({mois_annee(vides[0])}{suite})")
    return out


def valeurs_atypiques(donnees: pd.DataFrame, codes: list,
                      fenetre: int = FENETRE_ATYPIQUE) -> list:
    """Valeurs récentes sans rapport avec le passé de la variable.

    Une valeur est signalée si elle sort nettement de l'intervalle des mois voisins (les
    36 précédents et les 12 suivants) : plus de 4 fois le haut, ou moins du quart du bas.
    Les deux valeurs extrêmes de chaque côté sont écartées de l'intervalle, sinon deux
    erreurs proches se cacheraient l'une l'autre. Une série irrégulière a un intervalle
    large : elle n'est pas signalée à chaque mois.
    """
    out = []
    n = len(donnees)
    for c in codes:
        v = donnees[c].to_numpy(dtype=float)
        for t in range(max(0, n - fenetre), n):
            if np.isnan(v[t]):
                continue
            autres = np.concatenate([v[max(0, t - 36):t], v[t + 1:t + 13]])
            autres = autres[~np.isnan(autres)]
            if len(autres) < 12:
                continue
            autres.sort()
            bas, haut = autres[2], autres[-3]
            if bas > 0 and not bas / 4 <= v[t] <= 4 * haut:
                out.append(f"{c} ({mois_annee(donnees['Date'].iat[t])}) : "
                           + f"{v[t]:,.6g}".replace(",", " ").replace(".", ","))
    return out

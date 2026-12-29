"""Rédaction assistée des notes : phrases déduites des seuls chiffres calculés.

Les mêmes chiffres donnent toujours le même texte. Rien n'est affirmé sur les
causes (contexte international, cours des matières premières…) : c'est à
l'analyste de l'ajouter.
"""
import numpy as np
import pandas as pd

from config import cle_secteur, du_pays, le_pays, libelle_secteur
from core.periodes import parse_trimestre

_ORDINAL = {1: "premier", 2: "deuxième", 3: "troisième", 4: "quatrième"}
_SECTEUR = {
    "produits de base": "les produits de base",
    "demande privee": "la demande privée",
    "secteur public": "le secteur public",
    "financement du secteur prive": "le financement du secteur privé",
}
SEUIL = 0.05                       # en dessous, l'arrondi à une décimale donne 0,0


def fr(x, decimales: int = 1, signe: bool = False) -> str:
    """Nombre à la française : « 1 234,5 », « +3,2 »."""
    x = round(float(x), decimales) + 0.0
    t = f"{x:{'+' if signe else ''},.{decimales}f}"
    return t.replace(",", "\u202f").replace(".", ",").replace("-", "−")


def en_lettres(trimestre) -> str:
    """« quatrième trimestre 2025 »"""
    p = parse_trimestre(trimestre)
    return f"{_ORDINAL[p.quarter]} trimestre {p.year}"


def _liste(elements: list) -> str:
    return elements[0] if len(elements) == 1 else ", ".join(elements[:-1]) + " et " + elements[-1]


def _apres(ga) -> str:
    """« une hausse de 2,2 % », « une baisse de 3,2 % »"""
    if abs(ga) < SEUIL:
        return "une stabilité"
    return f"une {'hausse' if ga > 0 else 'baisse'} de {fr(abs(ga))} %"


def _verbe(ga, conditionnel: bool) -> str:
    if abs(ga) < SEUIL:
        return "resterait stable" if conditionnel else "est resté stable"
    if conditionnel:
        return f"{'progresserait' if ga > 0 else 'reculerait'} de {fr(abs(ga))} %"
    return f"a {'progressé' if ga > 0 else 'reculé'} de {fr(abs(ga))} %"


def scenario(ga, precedent) -> tuple:
    """(clé, libellé) de la situation, d'après le GA et celui du trimestre comparé."""
    if ga is None or pd.isna(ga):
        return "inconnu", "évolution indéterminée"
    if precedent is None or pd.isna(precedent):
        return ("croissance", "croissance") if ga >= SEUIL else (
            ("contraction", "contraction") if ga <= -SEUIL else ("stable", "stabilité"))
    a, b = round(float(ga), 1), round(float(precedent), 1)
    if abs(a) < SEUIL:
        return "stable", "stagnation de l'activité"
    if a > 0:
        if b < 0:
            return "reprise", "retour à la croissance"
        if a > b:
            return "acceleration", "accélération de la croissance"
        return ("ralentissement", "ralentissement de la croissance") if a < b else (
            "maintien", "croissance au même rythme")
    if b >= 0:
        return "retournement", "retournement à la baisse"
    if a < b:
        return "contraction_aggravee", "accentuation de la contraction"
    return ("contraction_attenuee", "atténuation de la contraction") if a > b else (
        "contraction_maintien", "contraction au même rythme")


_ACCROCHE = {        # (constat, perspective)
    "croissance": ("L'activité économique {de} a progressé", "L'activité économique {de} progresserait"),
    "contraction": ("L'activité économique {de} a reculé", "L'activité économique {de} reculerait"),
    "stable": ("L'activité économique {de} est restée stable",
               "L'activité économique {de} resterait stable"),
    "reprise": ("L'activité économique {de} a renoué avec la croissance",
                "L'activité économique {de} renouerait avec la croissance"),
    "acceleration": ("La croissance de l'activité économique {de} s'est accélérée",
                     "La croissance de l'activité économique {de} s'accélérerait"),
    "ralentissement": ("La croissance de l'activité économique {de} a ralenti",
                       "La croissance de l'activité économique {de} ralentirait"),
    "maintien": ("La croissance de l'activité économique {de} s'est maintenue",
                 "La croissance de l'activité économique {de} se maintiendrait"),
    "retournement": ("L'activité économique {de} s'est retournée à la baisse",
                     "L'activité économique {de} se retournerait à la baisse"),
    "contraction_aggravee": ("Le recul de l'activité économique {de} s'est accentué",
                             "Le recul de l'activité économique {de} s'accentuerait"),
    "contraction_attenuee": ("Le recul de l'activité économique {de} s'est atténué",
                             "Le recul de l'activité économique {de} s'atténuerait"),
    "contraction_maintien": ("L'activité économique {de} a continué de reculer",
                             "L'activité économique {de} continuerait de reculer"),
}


def _nom(c: str) -> str:
    return le_pays(c) or _SECTEUR.get(cle_secteur(c), f"le secteur « {libelle_secteur(c)} »")


def phrase_contributions(ligne: pd.Series | None, ga: float, conditionnel: bool = False) -> str:
    """Contributions au GA : d'abord celles qui vont dans le sens de l'évolution."""
    if ligne is None or ligne.dropna().empty:
        return ""
    v = ligne.dropna().astype(float)
    v = v[v.abs() >= SEUIL]
    if v.empty:
        return ("Toutes les contributions seraient proches de zéro." if conditionnel
                else "Toutes les contributions sont proches de zéro.")

    def ecrire(s):
        return _liste([f"{_nom(c)} ({fr(x, signe=True)} point{'s' if abs(x) >= 2 else ''})"
                       for c, x in s.items()])

    pos, neg = v[v > 0].sort_values(ascending=False), v[v < 0].sort_values()
    sens, contre = (neg, pos) if ga < 0 else (pos, neg)
    phrases = []
    if len(sens):
        phrases.append(("Ce recul " if ga < 0 else "Cette hausse ")
                       + ("s'expliquerait" if conditionnel else "s'explique")
                       + f" surtout par {ecrire(sens)}.")
    if len(contre):
        if ga < 0:
            verbe = "limiterait" if conditionnel else "a limité"
            verbe_pl, fin = ("limiteraient" if conditionnel else "ont limité"), "la baisse"
        else:
            verbe = "pèserait" if conditionnel else "a pesé"
            verbe_pl, fin = ("pèseraient" if conditionnel else "ont pesé"), "sur l'évolution d'ensemble"
        # « les produits de base » est un pluriel même seul
        pluriel = len(contre) > 1 or _nom(contre.index[0]).startswith("les ")
        phrases.append(f"En sens inverse, {ecrire(contre)} {verbe_pl if pluriel else verbe} {fin}.")
    return " ".join(phrases)


def _valeur(q: pd.DataFrame, col: str, i: int):
    if col not in q or i < 0 or i >= len(q) or pd.isna(q[col].iloc[i]):
        return None
    return float(q[col].iloc[i])


def texte_evolution(entite: str, q: pd.DataFrame, contrib: pd.DataFrame | None, i: int) -> dict:
    """Section 1. q : colonnes trimestre, GA_Trim, GT_Trim. i : position du trimestre."""
    ga, prec, an = (_valeur(q, "GA_Trim", j) for j in (i, i - 1, i - 4))
    trim, p = en_lettres(q["trimestre"].iloc[i]), parse_trimestre(q["trimestre"].iloc[i])
    cle, libelle = scenario(ga, prec)
    de = du_pays(entite)
    comparaisons = []
    if prec is not None:
        comparaisons.append(f"{_apres(prec)} au trimestre précédent")
    if an is not None:
        comparaisons.append(f"{_apres(an)} au {_ORDINAL[p.quarter]} trimestre {p.year - 1}")
    p1 = (f"Au {trim}, l'Indice Composite des Activités Économiques (ICAE) {de} {_verbe(ga, False)} "
          "en glissement annuel" + (", après " + " et ".join(comparaisons) if comparaisons else "")
          + ".")
    paras = [p1]
    c = phrase_contributions(contrib.iloc[i] if contrib is not None else None, ga)
    if c:
        paras.append(c)
    gt = _valeur(q, "GT_Trim", i)
    if gt is not None:
        paras.append(f"Par rapport au trimestre précédent, l'indice {_verbe(gt, False)}.")
    return {"scenario": cle, "libelle": libelle, "paragraphes": paras,
            "accroche": f"{_ACCROCHE[cle][0].format(de=de)} au {trim}."}


def texte_perspectives(entite: str, q: pd.DataFrame, contrib: pd.DataFrame | None, i: int, j: int,
                       prevu: bool) -> dict:
    """Section 2 : trimestre j comparé au trimestre récent i."""
    ga, rec = _valeur(q, "GA_Trim", j), _valeur(q, "GA_Trim", i)
    trim, de = en_lettres(q["trimestre"].iloc[j]), du_pays(entite)
    cle, libelle = scenario(ga, rec)
    paras = [f"Au {trim}, l'ICAE {de} {_verbe(ga, True)} en glissement annuel, après "
             f"{_apres(rec)} au {en_lettres(q['trimestre'].iloc[i])}."]
    c = phrase_contributions(contrib.iloc[j] if contrib is not None else None, ga, True)
    if c:
        paras.append(c)
    if prevu:
        paras.append("Cette projection prolonge les séries qui composent l'indice à partir de leur "
                     "seule évolution passée. Elle ne tient pas compte d'un choc ou d'une décision "
                     "qui ne serait pas encore visible dans les données.")
    return {"scenario": cle, "libelle": libelle, "paragraphes": paras,
            "accroche": f"{_ACCROCHE[cle][1].format(de=de)} au {trim}."}


def texte_nowcast(entite: str, modele: str, ga: pd.Series, dernier: pd.Period) -> list:
    """Phrases sur les trimestres estimés. ga : GA du PIB prolongé, indexé par trimestre."""
    futurs = [q for q in ga.dropna().index if q > dernier]
    if not futurs:
        return [f"Les indicateurs s'arrêtent avant ou en même temps que le PIB {du_pays(entite)} "
                f"({en_lettres(dernier)}) : aucun trimestre nouveau n'est estimé."]
    phrases = []
    for q in futurs[:4]:
        phrases.append(f"Selon le modèle **{modele}**, le PIB {du_pays(entite)} "
                       f"{_verbe(ga[q], True)} en glissement annuel au **{en_lettres(q)}**"
                       + (f", après {_apres(ga[q - 1])} au trimestre précédent"
                          if pd.notna(ga.get(q - 1, np.nan)) else "") + ".")
    return phrases

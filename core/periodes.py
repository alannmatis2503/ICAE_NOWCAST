"""Dates et trimestres : lecture tolérante et libellés en français."""
import re
import numpy as np
import pandas as pd

MOIS_FR = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
           "août", "septembre", "octobre", "novembre", "décembre"]
_RE_AN_TRIM = re.compile(r"^\s*(\d{4})\s*[-_/ ]?\s*[TQ]\s*([1-4])\s*$", re.I)
_RE_TRIM_AN = re.compile(r"^\s*[TQ]\s*([1-4])\s*[-_/ ]?\s*(\d{4})\s*$", re.I)


def parse_trimestre(val):
    """Convertit « 2014T1 », « 2014-Q1 », « T1 2014 » ou une date en Period trimestrielle.

    Retourne pd.NaT si la valeur n'est pas reconnue.
    (pd.to_datetime lit « 2014T2 » comme février 2014 : ne pas l'utiliser ici.)
    """
    if isinstance(val, pd.Period):
        return val.asfreq("Q")
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return pd.NaT
    if isinstance(val, str):
        m = _RE_AN_TRIM.match(val)
        if m:
            return pd.Period(year=int(m[1]), quarter=int(m[2]), freq="Q")
        m = _RE_TRIM_AN.match(val)
        if m:
            return pd.Period(year=int(m[2]), quarter=int(m[1]), freq="Q")
    if isinstance(val, (int, float, np.integer, np.floating)):
        return pd.NaT  # une année seule n'est pas un trimestre
    ts = pd.to_datetime(val, errors="coerce")
    return pd.NaT if pd.isna(ts) else ts.to_period("Q")


def label_trimestre(p) -> str:
    """Period trimestrielle → « 2025-T4 » (même libellé que les classeurs)."""
    p = parse_trimestre(p)
    return "" if pd.isna(p) else f"{p.year}-T{p.quarter}"


def mois_annee(d) -> str:
    """Date → « mars 2026 »."""
    d = pd.Timestamp(d)
    return f"{MOIS_FR[d.month - 1]} {d.year}"


def est_annee(v) -> bool:
    """Vrai si la valeur est une année entière plausible."""
    if isinstance(v, str):
        v = v.strip()
        return v.isdigit() and 1900 < int(v) < 2100
    return (isinstance(v, (int, float, np.integer, np.floating))
            and not isinstance(v, bool) and not pd.isna(v)
            and float(v) == int(v) and 1900 < v < 2100)

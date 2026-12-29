"""Dates et trimestres : lecture tolérante et libellés en français."""
import re
import unicodedata

import numpy as np
import pandas as pd

MOIS_FR = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
           "août", "septembre", "octobre", "novembre", "décembre"]
_RE_AN_TRIM = re.compile(r"^\s*(\d{4})\s*[-_/ ]?\s*[TQ]\s*([1-4])\s*$", re.I)
_RE_TRIM_AN = re.compile(r"^\s*[TQ]\s*([1-4])\s*[-_/ ]?\s*(\d{4})\s*$", re.I)


_MOIS_ABR = {"jan": 1, "fev": 2, "feb": 2, "mar": 3, "avr": 4, "apr": 4, "mai": 5, "may": 5,
             "juin": 6, "jun": 6, "juil": 7, "jul": 7, "aou": 8, "aug": 8, "sep": 9,
             "oct": 10, "nov": 11, "dec": 12}
_RE_AMJ = re.compile(r"(\d{4})[-/.](\d{1,2})(?:[-/.](\d{1,2}))?(?:[T ]\d{1,2}:\d{2}.*)?")
_RE_JMA = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?: \d{1,2}:\d{2}.*)?")
_RE_MA = re.compile(r"(\d{1,2})[-/.](\d{4})")
_RE_NOM = re.compile(r"(?:(\d{1,2})(?:er)?[-/. ]+)?([a-z]+)[-/. ]+(\d{4}|\d{2})")


def lire_date(val) -> pd.Timestamp:
    """Date d'une cellule, avec les écritures françaises en texte ; NaT sinon.

    « 01/02/2025 » est le 1er février (pd.to_datetime lit le 2 janvier). Sont aussi
    lus : 2025-02, 02/2025, févr. 2025, févr.-25, et un numéro de date Excel.
    """
    if val is None or isinstance(val, bool):
        return pd.NaT
    if isinstance(val, (int, float, np.integer, np.floating)):
        # Numéro de jour d'Excel, entre 1954 et 2119
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(int(val), "D")
                if not np.isnan(val) and 20000 <= val <= 80000 else pd.NaT)
    if not isinstance(val, str):
        return pd.to_datetime(val, errors="coerce")
    t = unicodedata.normalize("NFKD", val).encode("ascii", "ignore").decode().strip().lower()
    a = m = None
    j = 1
    if r := _RE_AMJ.fullmatch(t):
        a, m, j = int(r[1]), int(r[2]), int(r[3] or 1)
    elif r := _RE_JMA.fullmatch(t):
        j, m, a = int(r[1]), int(r[2]), int(r[3])
        if m > 12 >= j:                 # « 02/13/2025 » ne peut être que l'ordre américain
            j, m = m, j
    elif r := _RE_MA.fullmatch(t):
        m, a = int(r[1]), int(r[2])
    elif r := _RE_NOM.fullmatch(t):
        m = next((n for abr, n in _MOIS_ABR.items() if r[2].startswith(abr)), None)
        j, a = int(r[1] or 1), int(r[3]) + (2000 if len(r[3]) == 2 else 0)
    try:
        return pd.Timestamp(year=a, month=m, day=j) if a and m else pd.NaT
    except ValueError:
        return pd.NaT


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
    ts = lire_date(val)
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

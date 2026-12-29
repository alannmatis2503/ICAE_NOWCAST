"""Moteur d'agrégation CEMAC."""
import numpy as np
import pandas as pd
from config import POIDS_PIB, COUNTRY_CODES
from core.periodes import label_trimestre


def rebaser(serie: pd.Series, base_year: int) -> pd.Series:
    """Ramène une série indexée par date à 100 en moyenne sur base_year."""
    ref = serie[serie.index.year == base_year].dropna()
    if len(ref) < 3:
        raise ValueError(f"moins de 3 mois disponibles en {base_year}")
    return 100.0 * serie / ref.mean()


def _parts(df: pd.DataFrame, codes: list, poids: dict) -> pd.DataFrame:
    """Part de chaque pays dans le niveau de l'ICAE CEMAC (poids × indice).

    Les poids sont renormalisés sur les pays disponibles à chaque date.
    """
    w = pd.Series({c: float(poids.get(c, 0.0)) for c in codes})
    dispo = df[codes].notna().astype(float).mul(w, axis=1)
    total = dispo.sum(axis=1)
    poids_eff = dispo.div(total.replace(0, np.nan), axis=0)
    parts = (df[codes] * poids_eff).fillna(0.0)
    parts[total <= 0] = np.nan
    return parts


def compute_icae_cemac(icae_dict: dict, poids: dict = None,
                       base_year: int = 2023) -> pd.DataFrame:
    """ICAE CEMAC : rebasage de chaque pays sur base_year, puis moyenne pondérée.

    icae_dict : {code: série mensuelle indexée par date}
    Retourne un DataFrame indexé par mois : {code} (rebasé), {code}_brut,
    ICAE_CEMAC, GA, GT. Lève ValueError si un pays ne couvre pas base_year.
    """
    poids = poids or POIDS_PIB
    brut, rebase, refus = {}, {}, []
    for code in COUNTRY_CODES:
        s = icae_dict.get(code)
        if s is None or s.dropna().empty:
            continue
        s = pd.Series(np.asarray(s, dtype=float),
                      index=pd.to_datetime(s.index).to_period("M").to_timestamp())
        try:
            rebase[code] = rebaser(s, base_year)
            brut[f"{code}_brut"] = s
        except ValueError as e:
            refus.append(f"{code} ({e})")
    if refus:
        raise ValueError("Rebasage impossible pour : " + ", ".join(refus)
                         + ". Élargissez la période ou changez l'année de base.")
    if not rebase:
        return pd.DataFrame()

    df = pd.concat([pd.DataFrame(rebase), pd.DataFrame(brut)], axis=1).sort_index()
    df = df.dropna(how="all")
    df = df.reindex(pd.date_range(df.index[0], df.index[-1], freq="MS", name="Date"))
    codes = list(rebase)
    df["ICAE_CEMAC"] = _parts(df, codes, poids).sum(axis=1, min_count=1)
    df["GA"] = (df["ICAE_CEMAC"] / df["ICAE_CEMAC"].shift(12) - 1) * 100
    df["GT"] = (df["ICAE_CEMAC"] / df["ICAE_CEMAC"].shift(1) - 1) * 100
    return df


def contributions_pays(df: pd.DataFrame, poids: dict, lag: int) -> pd.DataFrame:
    """Contributions des pays au GA CEMAC (lag = 12 en mensuel, 4 en trimestriel).

    Contribution = [part_t - part_{t-lag}] / ICAE_CEMAC_{t-lag} × 100.
    La somme des pays est égale au GA.
    """
    codes = [c for c in COUNTRY_CODES if c in df.columns]
    parts = _parts(df, codes, poids)
    return (parts - parts.shift(lag)).div(df["ICAE_CEMAC"].shift(lag), axis=0) * 100


def quarterly_cemac(df_monthly: pd.DataFrame, poids: dict = None) -> pd.DataFrame:
    """ICAE CEMAC trimestriel : moyenne trimestrielle par pays, puis agrégation.

    `complet` est faux si un pays n'a pas ses trois mois dans le trimestre.
    """
    poids = poids or POIDS_PIB
    codes = [c for c in COUNTRY_CODES if c in df_monthly.columns]
    cols = codes + [f"{c}_brut" for c in codes]
    quarter = pd.PeriodIndex(df_monthly.index, freq="Q")
    q = df_monthly[cols].groupby(quarter).mean()
    n = df_monthly[codes].groupby(quarter).count()
    q["ICAE_CEMAC"] = _parts(q, codes, poids).sum(axis=1, min_count=1)
    q["complet"] = (n == 3).all(axis=1)
    au_moins_un = (n == 3).any(axis=1)
    while len(q) and not au_moins_un.loc[q.index[0]]:
        q = q.iloc[1:]
    q["GA_Trim"] = (q["ICAE_CEMAC"] / q["ICAE_CEMAC"].shift(4) - 1) * 100
    q["GT_Trim"] = (q["ICAE_CEMAC"] / q["ICAE_CEMAC"].shift(1) - 1) * 100
    q.insert(0, "Trimestre", [label_trimestre(p) for p in q.index])
    q.index.name = "quarter"
    return q.reset_index()

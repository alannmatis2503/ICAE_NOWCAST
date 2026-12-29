"""Trimestrialisation et contributions sectorielles."""
import numpy as np
import pandas as pd


from core.periodes import label_trimestre


def quarterly_mean(monthly_series: pd.Series,
                   dates: pd.Series) -> pd.DataFrame:
    """ICAE trimestriel = moyenne des mois du trimestre.

    Les premiers trimestres incomplets sont écartés (comme dans les classeurs).
    Un dernier trimestre incomplet est conservé et signalé par complet=False.
    """
    df = pd.DataFrame({"date": pd.to_datetime(dates).values,
                       "value": np.asarray(monthly_series, dtype=float)})
    df = df.dropna(subset=["value"])
    df["quarter"] = df["date"].dt.to_period("Q")
    q = df.groupby("quarter").agg(
        icae_trim=("value", "mean"),
        debut=("date", "min"),
        fin=("date", "max"),
        n=("value", "count"),
    )
    if len(q):
        q = q.reindex(pd.period_range(q.index[0], q.index[-1], freq="Q", name="quarter"))
        q["n"] = q["n"].fillna(0).astype(int)
    q = q.reset_index()
    while len(q) and q["n"].iloc[0] < 3:
        q = q.iloc[1:].reset_index(drop=True)
    q["complet"] = q["n"] == 3
    q["trimestre"] = [label_trimestre(p) for p in q["quarter"]]
    return q


def calc_ga_trim(icae_trim: pd.Series) -> pd.Series:
    """GA trimestriel = (ICAE_T - ICAE_{T-4}) / ICAE_{T-4} * 100."""
    return (icae_trim / icae_trim.shift(4) - 1) * 100


def calc_gt_trim(icae_trim: pd.Series) -> pd.Series:
    """GT trimestriel = (ICAE_T - ICAE_{T-1}) / ICAE_{T-1} * 100."""
    return (icae_trim / icae_trim.shift(1) - 1) * 100


def contributions_sectorielles(m_df: pd.DataFrame, codification: pd.DataFrame,
                               dates: pd.Series) -> pd.DataFrame:
    """
    Calcule les contributions sectorielles mensuelles puis trimestrielles.
    m_df : contributions par variable (m_{j,t})
    codification : doit contenir 'Code' et 'Secteur'
    """
    code_to_sector = dict(zip(codification["Code"], codification["Secteur"]))
    sectors = {}
    for col in m_df.columns:
        sect = code_to_sector.get(col, "Autre")
        sect = "Autre" if pd.isna(sect) or not str(sect).strip() else str(sect).strip()
        if sect not in sectors:
            sectors[sect] = []
        sectors[sect].append(col)

    contrib = pd.DataFrame(index=m_df.index)
    contrib["Date"] = pd.to_datetime(dates).values
    for sect, cols in sectors.items():
        # min_count=1 : un mois sans aucune donnée reste vide
        contrib[sect] = m_df[cols].sum(axis=1, min_count=1)

    return contrib


def contributions_ga_trim(points: pd.DataFrame, codification: pd.DataFrame,
                          dates: pd.Series, q: pd.DataFrame) -> pd.DataFrame:
    """Contributions sectorielles au glissement annuel trimestriel (points de %).

    points : contributions mensuelles en points d'indice (points_contribution).
    Le cumul des points d'un secteur donne sa part du niveau de l'ICAE ; la
    contribution au GA est la variation sur quatre trimestres de la moyenne
    trimestrielle de ce cumul, rapportée à l'ICAE du même trimestre de l'année
    précédente. La somme des secteurs est égale au GA, sans facteur correctif.
    """
    secteurs = contributions_sectorielles(points, codification, dates)
    cols = [c for c in secteurs.columns if c != "Date"]
    cumul = secteurs[cols].cumsum()
    cumul["_q"] = pd.to_datetime(dates).dt.to_period("Q").values
    cumul_q = cumul.groupby("_q")[cols].mean().reindex(q["quarter"])
    base = pd.Series(q["icae_trim"].values, index=cumul_q.index).shift(4)
    out = (cumul_q - cumul_q.shift(4)).div(base, axis=0) * 100
    out = out.reset_index(drop=True)
    out["trimestre"] = q["trimestre"].values
    return out


def agg_m_to_q(monthly_df: pd.DataFrame, dates: pd.Series,
               agg_types: dict = None) -> pd.DataFrame:
    """
    Agrège des séries mensuelles en trimestriel.
    agg_types : dict {col: 'stock'|'flow'|'mean'}, défaut='mean'
    - stock : dernière valeur non-NA du trimestre
    - flow : somme ; un trimestre incomplet est ramené à trois mois
      (moyenne des mois disponibles × 3), sinon il paraîtrait en forte baisse
    - mean : moyenne
    """
    if agg_types is None:
        agg_types = {}

    df = monthly_df.copy()
    df["_date"] = pd.to_datetime(dates).values
    df["_quarter"] = df["_date"].dt.to_period("Q")

    cols = [c for c in df.columns if not c.startswith("_")]
    result_frames = []

    for col in cols:
        agg_type = agg_types.get(col, "mean")
        if agg_type == "stock":
            q_series = df.groupby("_quarter")[col].apply(
                lambda s: s.dropna().iloc[-1] if s.dropna().shape[0] > 0 else np.nan
            )
        elif agg_type == "flow":
            q_series = df.groupby("_quarter")[col].mean() * 3
        else:
            q_series = df.groupby("_quarter")[col].mean()
        result_frames.append(q_series.rename(col))

    result = pd.concat(result_frames, axis=1)
    result.index.name = "quarter"
    return result.reset_index()

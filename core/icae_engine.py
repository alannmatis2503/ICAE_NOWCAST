"""Moteur de calcul ICAE — réimplémentation fidèle du pipeline R Shiny."""
import numpy as np
import pandas as pd
from config import SYM_FACTOR, I_INIT, DENOM_FLOOR, SIGMA_FLOOR, SUM_M_CAP
from core.controles import citer, exiger_mois_consecutifs
from core.periodes import mois_annee


# ────────────────────────────────────────────────────────────────────────────
# 1. Taux de Croissance Symétrique (TCS)
# ────────────────────────────────────────────────────────────────────────────
def calc_sym_growth(series: pd.Series) -> pd.Series:
    """C_t = 200 * (X_t - X_{t-1}) / (X_t + X_{t-1})"""
    x = series.astype(float)
    x_prev = x.shift(1)
    denom = x + x_prev
    denom = denom.where(denom.abs() >= DENOM_FLOOR, np.nan)
    return SYM_FACTOR * (x - x_prev) / denom


def calc_sym_growth_df(df: pd.DataFrame) -> pd.DataFrame:
    """Applique le TCS à toutes les colonnes d'un DataFrame."""
    return df.apply(calc_sym_growth)


# ────────────────────────────────────────────────────────────────────────────
# 2. Écart-type (fixe ou glissant)
# ────────────────────────────────────────────────────────────────────────────
def fixed_sigma(tcs_df: pd.DataFrame, base_rows: range) -> pd.Series:
    """σ_j = STDEV(TCS_j sur l'année de base). Retourne un σ par variable."""
    subset = tcs_df.iloc[base_rows]
    sigma = subset.std(ddof=1)
    # Écart-type nul ou non calculable : poids nul, comme IFERROR(1/STDEV(..),0)
    return sigma.where(sigma > SIGMA_FLOOR)


def rolling_sigma(tcs_df: pd.DataFrame, window: int = 12,
                  min_obs: int = 4) -> pd.DataFrame:
    """σ_{j,t} = rolling std sur les `window` mois précédents (excluant t)."""
    shifted = tcs_df.shift(1)
    sigma = shifted.rolling(window=window, min_periods=min_obs).std(ddof=1)
    return sigma.where(sigma > SIGMA_FLOOR)


# ────────────────────────────────────────────────────────────────────────────
# 3. Pondérations & signal filtré
# ────────────────────────────────────────────────────────────────────────────
def calc_weights_fixed(tcs_df: pd.DataFrame, sigma: pd.Series,
                       priors: pd.Series) -> dict:
    """Mode écart-type fixe : pondérations constantes dans le temps."""
    omega = (1.0 / sigma).fillna(0.0)                # ω_j = 1/σ_j
    a = omega / omega.sum()                          # a_j normalisé
    ab = a * priors                                  # a×b
    pond_finale = ab / ab.sum()                      # pondération finale
    m = tcs_df.multiply(pond_finale, axis=1)         # contributions
    sum_m = m.sum(axis=1)                            # signal composite
    return {
        "omega": omega, "a": a, "pond_finale": pond_finale,
        "m": m, "sum_m": sum_m,
    }


def calc_weights_rolling(tcs_df: pd.DataFrame, sigma_df: pd.DataFrame,
                         priors: pd.Series) -> dict:
    """Mode écart-type glissant : pondérations varient dans le temps."""
    omega_df = 1.0 / sigma_df
    # Pondérer par les priors
    omega_rho = omega_df.multiply(priors, axis=1)
    # Normaliser ligne par ligne
    row_sums = omega_rho.sum(axis=1)
    sf = omega_rho.div(row_sums, axis=0)
    m = tcs_df * sf
    sum_m = m.sum(axis=1)
    return {
        "omega": omega_df, "sf": sf, "pond_finale": sf,
        "m": m, "sum_m": sum_m,
    }


# ────────────────────────────────────────────────────────────────────────────
# 4. Indice récursif
# ────────────────────────────────────────────────────────────────────────────
def calc_I_recursive(sum_m: pd.Series, I0: float = I_INIT,
                     start_idx: int = 0) -> pd.Series:
    """I_t = I_{t-1} * (200 + Σm_t) / (200 - Σm_t)"""
    I = pd.Series(np.nan, index=sum_m.index, dtype=float)
    I.iloc[start_idx] = I0
    for t in range(start_idx + 1, len(sum_m)):
        sm = sum_m.iloc[t]
        if pd.isna(sm) or pd.isna(I.iloc[t - 1]):
            continue
        if abs(sm) >= SUM_M_CAP:
            continue
        denom = SYM_FACTOR - sm
        if abs(denom) < DENOM_FLOOR:
            continue
        I.iloc[t] = I.iloc[t - 1] * (SYM_FACTOR + sm) / denom
    return I


# ────────────────────────────────────────────────────────────────────────────
# 5. Normalisation base 100
# ────────────────────────────────────────────────────────────────────────────
def normalize_base100(I: pd.Series, dates: pd.Series,
                      base_year: int) -> pd.Series:
    """ICAE_t = 100 * I_t / mean(I sur l'année de base)"""
    mask = dates.dt.year == base_year
    I_base = I[mask].dropna()
    if len(I_base) < 3:
        raise ValueError(
            f"Pas assez d'observations ({len(I_base)}) pour l'année de base {base_year}"
        )
    B0 = I_base.mean()
    return 100.0 * I / B0


# ────────────────────────────────────────────────────────────────────────────
# 6. Pipeline complet
# ────────────────────────────────────────────────────────────────────────────
def priors_effectifs(codification: pd.DataFrame) -> pd.Series:
    """PRIOR par code, mis à 0 pour les variables au statut « Inactif »."""
    priors = pd.to_numeric(
        pd.Series(codification["PRIOR"].values, index=codification["Code"].values),
        errors="coerce").fillna(0.0).astype(float)
    if "Statut" in codification.columns:
        inactif = (codification["Statut"].fillna("Actif").astype(str)
                   .str.strip().str.lower().str.startswith("inact"))
        priors[inactif.values] = 0.0
    return priors


def points_contribution(m: pd.DataFrame, icae: pd.Series) -> pd.DataFrame:
    """Contribution de chaque variable à la variation mensuelle de l'ICAE, en points.

    L'indice récursif I_t = I_{t-1}(200+S)/(200-S) vérifie exactement
        I_t - I_{t-1} = S_t × (I_t + I_{t-1}) / 200,   S_t = Σ_j m_{j,t}
    d'où une part m_{j,t} × (I_t + I_{t-1}) / 200 pour chaque variable, sans résidu.
    """
    return m.fillna(0.0).mul((icae + icae.shift(1)) / SYM_FACTOR, axis=0)


def run_icae_pipeline(donnees: pd.DataFrame, priors: pd.Series,
                      base_year: int, base_rows: range = None,
                      sigma_mode: str = "fixed",
                      rolling_window: int = 12) -> dict:
    """
    Pipeline complet ICAE.

    Parameters
    ----------
    donnees : DataFrame avec colonne 'Date' + colonnes variables
    priors : Series indexée par code variable (scores PRIOR médians)
    base_year : année de base (ex: 2023)
    base_rows : lignes de l'année de base (déduites des dates si None)
    sigma_mode : "fixed" (1/σ de l'année de base), "rolling" (σ glissant)
                 ou "uniform" (1/σ = 1 : poids = PRIOR, cas de la Guinée Équatoriale)
    rolling_window : fenêtre si mode rolling

    Returns
    -------
    dict avec toutes les étapes intermédiaires et le résultat final
    """
    dates = pd.to_datetime(donnees["Date"])
    exiger_mois_consecutifs(dates)
    if base_rows is None:
        positions = np.flatnonzero((dates.dt.year == base_year).values)
        if len(positions) < 3:
            raise ValueError(
                f"L'année de base {base_year} n'est pas couverte par les données "
                f"({dates.min():%Y-%m} à {dates.max():%Y-%m})."
            )
        base_rows = range(positions[0], positions[-1] + 1)
    data_cols = [c for c in donnees.columns if c != "Date"]
    df = donnees[data_cols].astype(float)

    # Aligner les priors sur les colonnes
    priors_aligned = priors.reindex(data_cols).fillna(0)
    active_mask = priors_aligned > 0
    active_cols = priors_aligned[active_mask].index.tolist()
    if not active_cols:
        raise ValueError("Aucune variable active : tous les PRIOR sont nuls ou les "
                         "variables sont au statut « Inactif ».")

    # Étape 2 : TCS
    tcs = calc_sym_growth_df(df)

    # Colonnes actives seulement pour le calcul
    tcs_active = tcs[active_cols]
    priors_active = priors_aligned[active_cols]

    # Étape 3 : Pondérations
    if sigma_mode in ("fixed", "uniform"):
        sigma = (fixed_sigma(tcs_active, base_rows) if sigma_mode == "fixed"
                 else pd.Series(1.0, index=active_cols))
        weights = calc_weights_fixed(tcs_active, sigma, priors_active)
    else:
        sigma_df = rolling_sigma(tcs_active, window=rolling_window)
        weights = calc_weights_rolling(tcs_active, sigma_df, priors_active)

    # L'indice démarre le mois qui précède le premier signal et s'arrête au dernier
    # mois renseigné (au-delà, il est vide et non constant)
    renseigne = np.flatnonzero(weights["m"].notna().any(axis=1).values)
    if len(renseigne) == 0:
        raise ValueError("Les variables actives ne contiennent aucune donnée exploitable.")
    start_pos, n_utile = max(int(renseigne[0]) - 1, 0), int(renseigne[-1]) + 1
    sum_m = weights["sum_m"].copy()
    sum_m.iloc[:start_pos + 1] = np.nan
    sum_m.iloc[n_utile:] = np.nan

    # Étape 4 : Indice récursif
    I = calc_I_recursive(sum_m, I0=I_INIT, start_idx=start_pos)

    manque = np.flatnonzero(I.iloc[start_pos:n_utile].isna().values)
    if len(manque):
        t = start_pos + int(manque[0])
        cause = weights["m"].iloc[t].abs().idxmax()
        raise ValueError(
            f"l'indice ne peut pas être calculé à partir de {mois_annee(dates.iloc[t])}, à cause de la "
            f"variable {cause} (changement de signe ou valeur proche de zéro). Vérifiez cette valeur, "
            "ou passez la variable au statut « Inactif ».")

    # Étape 5 : Normalisation
    # Le premier mois ne fait qu'amorcer l'indice : il n'a pas de taux de croissance
    # et n'est pas publié (comme dans les classeurs de référence).
    I_publie = I.copy()
    I_publie.iloc[start_pos] = np.nan
    icae = normalize_base100(I_publie, dates, base_year)
    points = points_contribution(weights["m"], icae.fillna(I * (icae / I).median()))

    # GA mensuel
    ga_monthly = (icae / icae.shift(12) - 1) * 100

    return {
        "dates": dates,
        "tcs": tcs,
        "tcs_active": tcs_active,
        "weights": weights,
        "sum_m": sum_m,
        "indice": I_publie,
        "icae": icae,
        "ga_monthly": ga_monthly,
        "active_cols": active_cols,
        "priors": priors_active,
        "pond_finale": weights["pond_finale"],
        "base_year": base_year,
        "base_rows": base_rows,
        "sigma_mode": sigma_mode,
        "rolling_window": rolling_window,
        "sigma": sigma if sigma_mode != "rolling" else None,
        "n_utile": n_utile,
        # Variables actives sans poids : aucun écart-type sur l'année de base
        "ecartees": ([c for c in active_cols if not weights["pond_finale"][c] > 0]
                     if sigma_mode != "rolling" else []),
        "points": points,
    }


def message_ecartees(results: dict) -> str | None:
    """Avertissement si des variables actives n'ont aucun poids dans l'indice."""
    if not results["ecartees"]:
        return None
    return (f"Variables actives sans poids dans l'indice : {citer(results['ecartees'])}. Elles n'ont "
            f"pas de variation mesurable en {results['base_year']}, l'année de base (données absentes "
            "ou constantes).")


# ────────────────────────────────────────────────────────────────────────────
# 7. Calcul complet d'un pays (utilisé par les Modules 1, 2 et 4)
# ────────────────────────────────────────────────────────────────────────────
def calculer_pays(donnees: pd.DataFrame, codification: pd.DataFrame | None,
                  base_year: int, sigma_mode: str = "fixed",
                  rolling_window: int = 12) -> dict:
    """ICAE mensuel, trimestriel et contributions, avec les mêmes règles partout.

    Retourne {results, quarterly, contrib_trim}.
    """
    from core.quarterly import (
        quarterly_mean, calc_ga_trim, calc_gt_trim, contributions_ga_trim)

    if codification is not None and {"Code", "PRIOR"} <= set(codification.columns):
        priors = priors_effectifs(codification)
    else:
        cols = [c for c in donnees.columns if c != "Date"]
        priors = pd.Series(1.0, index=cols)
        codification = pd.DataFrame({"Code": cols, "Secteur": "Autre", "PRIOR": 1.0})
    results = run_icae_pipeline(donnees, priors, base_year, sigma_mode=sigma_mode,
                                rolling_window=rolling_window)
    q = quarterly_mean(results["icae"], results["dates"])
    q["GA_Trim"] = calc_ga_trim(q["icae_trim"])
    q["GT_Trim"] = calc_gt_trim(q["icae_trim"])
    contrib = contributions_ga_trim(results["points"], codification,
                                    results["dates"], q)
    return {"results": results, "quarterly": q, "contrib_trim": contrib}

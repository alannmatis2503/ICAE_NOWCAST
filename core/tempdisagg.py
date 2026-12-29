"""
Désagrégation temporelle : annuel → trimestriel ou mensuel.

Méthodes :
  1. Chow-Lin (maximum de vraisemblance) avec indicateurs haute fréquence
  2. Fernandez / Ecotrim avec indicateurs haute fréquence
  3. Denton-Cholette (sans indicateur) et répartition uniforme
Dans tous les cas, les sous-périodes somment exactement à la valeur annuelle.
"""
import numpy as np
import pandas as pd
from scipy.optimize import minimize_scalar
from scipy.linalg import cho_factor, cho_solve

# Nombre de sous-périodes par fréquence cible
_FREQ_S = {"Trimestrielle": 4, "Mensuelle": 12}


# ────────────────────────────────────────────────────────────────────────────
# Matrice d'agrégation C (somme s sous-périodes → annuel)
# ────────────────────────────────────────────────────────────────────────────
def _build_C(n_sub: int, n_years: int, s: int = 4) -> np.ndarray:
    """Matrice C (n_years × n_sub) telle que C @ y_hf = y_a."""
    C = np.zeros((n_years, n_sub))
    for i in range(n_years):
        C[i, i * s: i * s + s] = 1.0
    return C


# ────────────────────────────────────────────────────────────────────────────
# Chow-Lin max-log-likelihood
# ────────────────────────────────────────────────────────────────────────────
def _ar1_vcov(n: int, rho: float) -> np.ndarray:
    """Matrice de variance-covariance AR(1) : Σ_{ij} = rho^|i-j|."""
    idx = np.arange(n)
    return rho ** np.abs(idx[:, None] - idx[None, :])


def _gls(y_a, X_a, Sigma_a):
    """MCG : retourne (beta, résidus, forme quadratique u'Σ⁻¹u, log|Σ|)."""
    L, low = cho_factor(Sigma_a)
    beta = np.linalg.solve(X_a.T @ cho_solve((L, low), X_a),
                           X_a.T @ cho_solve((L, low), y_a))
    u = y_a - X_a @ beta
    return beta, u, float(u @ cho_solve((L, low), u)), 2 * np.sum(np.log(np.diag(L)))


def _chow_lin_objective(rho: float, y_a: np.ndarray, X_hf: np.ndarray,
                        C: np.ndarray) -> float:
    """Opposé de la log-vraisemblance concentrée (variance éliminée)."""
    try:
        Sigma_a = C @ _ar1_vcov(X_hf.shape[0], rho) @ C.T
        _, _, quad, log_det = _gls(y_a, C @ X_hf, Sigma_a)
    except np.linalg.LinAlgError:
        return 1e15
    n_a = len(y_a)
    return 0.5 * (n_a * np.log(max(quad, 1e-300) / n_a) + log_det)


def chow_lin(y_a: np.ndarray, X_hf: np.ndarray, s: int = 4) -> np.ndarray:
    """
    Chow-Lin maxlog : désagrège y_a (annuel) en sous-périodes
    en utilisant X_hf (régresseur haute fréquence).

    Parameters
    ----------
    s : nombre de sous-périodes par an (4=trim, 12=mensuel)

    Returns : y_hf estimé (n_sub,)
    """
    n_a = len(y_a)
    n_hf = X_hf.shape[0]
    C = _build_C(n_hf, n_a, s)

    # rho limité à [0 ; 0,99] : un rho négatif crée des trimestres en dents de scie
    res = minimize_scalar(
        _chow_lin_objective, bounds=(0.0, 0.99), method="bounded",
        args=(y_a, X_hf, C),
    )
    Sigma_q = _ar1_vcov(n_hf, res.x)
    Sigma_a = C @ Sigma_q @ C.T
    beta, u_a, _, _ = _gls(y_a, C @ X_hf, Sigma_a)
    return X_hf @ beta + Sigma_q @ C.T @ np.linalg.solve(Sigma_a, u_a)


# ────────────────────────────────────────────────────────────────────────────
# Denton-Cholette (sans indicateur)
# ────────────────────────────────────────────────────────────────────────────
def denton_cholette(y_a: np.ndarray, n_sub: int, s: int = 4) -> np.ndarray:
    """
    Denton-Cholette additif sans indicateur.

    Minimise Σ (y_t - y_{t-1})² sous la contrainte que les sous-périodes de
    chaque année somment à la valeur annuelle (résolution exacte du système
    de Lagrange).
    """
    n_a = len(y_a)
    C = _build_C(n_sub, n_a, s)
    D = _diff_matrix(n_sub)
    K = np.block([[D.T @ D, C.T], [C, np.zeros((n_a, n_a))]])
    return np.linalg.solve(K, np.concatenate([np.zeros(n_sub), y_a]))[:n_sub]


# ────────────────────────────────────────────────────────────────────────────
# Ecotrim / Fernandez
# ────────────────────────────────────────────────────────────────────────────
def _diff_matrix(n: int) -> np.ndarray:
    """Matrice de différences premières D (n-1 × n)."""
    D = np.zeros((n - 1, n))
    for i in range(n - 1):
        D[i, i] = -1.0
        D[i, i + 1] = 1.0
    return D


def fernandez(y_a: np.ndarray, X_hf: np.ndarray | None = None,
              s: int = 4) -> np.ndarray:
    """
    Méthode de Fernandez (1981), utilisée dans Ecotrim : résidus en marche
    aléatoire. Sans indicateur, elle équivaut à Denton-Cholette.
    """
    n_a = len(y_a)
    n_hf = n_a * s
    if X_hf is None:
        return denton_cholette(y_a, n_hf, s)
    C = _build_C(n_hf, n_a, s)
    marche = np.tril(np.ones((n_hf, n_hf)))
    Sigma = marche @ marche.T
    Sigma_a = C @ Sigma @ C.T
    beta, u_a, _, _ = _gls(y_a, C @ X_hf, Sigma_a)
    return X_hf @ beta + Sigma @ C.T @ np.linalg.solve(Sigma_a, u_a)


# ────────────────────────────────────────────────────────────────────────────
# Pipeline complet
# ────────────────────────────────────────────────────────────────────────────
NOMS_METHODES = {
    "chow-lin": "Chow-Lin", "ecotrim": "Ecotrim (Fernandez)",
    "denton": "Denton-Cholette", "uniforme": "Répartition uniforme (÷ {s})",
}
MIN_ANNEES_INDICATEUR = 5


def _indicateur_synthetique(hf: pd.DataFrame, periodes: pd.PeriodIndex):
    """Constante + première composante principale des indicateurs, sur `periodes`."""
    from sklearn.decomposition import PCA
    from sklearn.preprocessing import StandardScaler
    X = hf.reindex(periodes).apply(pd.to_numeric, errors="coerce")
    X = X.loc[:, X.notna().mean() >= 0.8]
    X = X.interpolate(limit_direction="both")
    X = X.loc[:, X.std() > 0]
    if X.shape[1] == 0:
        return None
    pc1 = PCA(n_components=1).fit_transform(StandardScaler().fit_transform(X)).ravel()
    return np.column_stack([np.ones(len(periodes)), pc1])


def disaggregate_annual(
    y_annual: pd.Series,
    target_freq: str = "Trimestrielle",
    hf_indicator: pd.DataFrame = None,
    method: str | None = None,
) -> pd.Series:
    """
    Désagrège une série annuelle vers la fréquence cible.

    y_annual : série indexée par année
    target_freq : "Trimestrielle" ou "Mensuelle"
    hf_indicator : indicateurs à la fréquence cible, **indexés par période**.
        Ils sont rapprochés de la série annuelle par date. Les années non
        couvertes en entier par les indicateurs sont traitées par Denton-Cholette.
    method : "chow-lin", "ecotrim", "denton", "uniforme" ou None (automatique)

    Retourne une série indexée par période. Ses attributs disent ce qui a
    réellement été fait : attrs["methode"], attrs["remplacee"], attrs["note"].
    """
    s = _FREQ_S.get(target_freq, 4)
    freq = "Q" if s == 4 else "M"
    y = pd.Series(pd.to_numeric(y_annual, errors="coerce").values,
                  index=[int(a) for a in y_annual.index]).dropna().sort_index()
    if len(y) < 2:
        raise ValueError("Il faut au moins deux années pour désagréger une série.")
    if not np.array_equal(y.index, np.arange(y.index[0], y.index[-1] + 1)):
        raise ValueError("La série annuelle comporte des années manquantes ou en double.")
    idx = pd.period_range(
        pd.Period(year=y.index[0], month=1, freq="M").asfreq(freq),
        periods=len(y) * s, freq=freq)
    demande = method or ("chow-lin" if hf_indicator is not None else "denton")
    note = ""

    if demande == "uniforme":
        valeurs, utilisee = np.repeat(y.values / s, s), "uniforme"
    else:
        valeurs, utilisee = denton_cholette(y.values.astype(float), len(idx), s), "denton"
        if demande in ("chow-lin", "ecotrim"):
            if hf_indicator is None or hf_indicator.empty:
                note = "aucun indicateur fourni"
            else:
                valeurs, utilisee, note = _avec_indicateur(
                    y, idx, valeurs, hf_indicator, demande, s, freq)

    out = pd.Series(valeurs, index=idx, name="disagg")
    out.attrs["methode"] = NOMS_METHODES[utilisee].format(s=s)
    out.attrs["remplacee"] = utilisee != demande
    out.attrs["note"] = note
    return out


def _avec_indicateur(y, idx, valeurs, hf_indicator, demande, s, freq):
    """Applique Chow-Lin / Fernandez aux années couvertes par les indicateurs."""
    hf = hf_indicator.copy()
    hf.index = pd.PeriodIndex(hf.index, freq=freq)
    hf = hf[~hf.index.duplicated(keep="last")].dropna(how="all")
    n_par_an = pd.Series(1, index=hf.index.year).groupby(level=0).sum()
    couvertes = [a for a in y.index if n_par_an.get(a, 0) == s]
    X = None
    if len(couvertes) >= MIN_ANNEES_INDICATEUR and np.array_equal(
            couvertes, np.arange(couvertes[0], couvertes[-1] + 1)):
        masque = np.isin(idx.year, couvertes)
        X = _indicateur_synthetique(hf, idx[masque])
    if X is None:
        return valeurs, "denton", (
            f"indicateurs complets sur {len(couvertes)} année(s) commune(s), "
            f"{MIN_ANNEES_INDICATEUR} années consécutives requises")
    valeurs = valeurs.copy()
    fn = chow_lin if demande == "chow-lin" else fernandez
    valeurs[masque] = fn(y.loc[couvertes].values.astype(float), X, s=s)
    reste = [str(a) for a in y.index if a not in couvertes]
    note = (f"indicateurs utilisés pour {couvertes[0]}–{couvertes[-1]} ; "
            f"Denton-Cholette pour {', '.join(reste)}") if reste else ""
    return valeurs, demande, note

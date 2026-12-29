"""Moteur Nowcast — Bridge, U-MIDAS, PC, DFM-lite."""
import numpy as np
import pandas as pd
from sklearn.decomposition import PCA
from sklearn.preprocessing import StandardScaler
from core.periodes import parse_trimestre


def _safe_ols(X: np.ndarray, y: np.ndarray):
    """OLS avec protection contre les matrices singulières."""
    try:
        from numpy.linalg import lstsq
        beta, _, _, _ = lstsq(X, y, rcond=None)
        return beta
    except Exception:
        return None


def _idx_to_qkey(idx) -> list[str]:
    """Convertit n'importe quel index trimestriel en clés 'YYYYQn'."""
    keys = []
    for v in idx:
        if hasattr(v, 'year') and hasattr(v, 'quarter'):
            keys.append(f"{v.year}Q{v.quarter}")
        else:
            p = parse_trimestre(v)
            if pd.isna(p):
                raise ValueError(f"Trimestre non reconnu : {v!r}")
            keys.append(f"{p.year}Q{p.quarter}")
    return keys


MIN_TRIMESTRES = 12


def _prepare_data(pib_q: pd.Series, hf_q: pd.DataFrame) -> dict | str:
    """Aligne PIB et indicateurs par trimestre.

    Les trimestres pour lesquels les indicateurs existent mais pas encore le PIB
    sont conservés : ce sont eux que le nowcast doit estimer.
    Retourne un dict, ou un message d'erreur (str).
    """
    pib = pd.Series(pd.to_numeric(pib_q, errors="coerce").values,
                    index=pd.PeriodIndex(_idx_to_qkey(pib_q.index), freq="Q"))
    if pib.index.has_duplicates:
        return ("Le PIB contient plusieurs valeurs pour un même trimestre : "
                "vérifiez la colonne de dates.")
    pib = pib.dropna().sort_index()
    hf = hf_q.apply(pd.to_numeric, errors="coerce")
    hf.index = pd.PeriodIndex(_idx_to_qkey(hf_q.index), freq="Q")
    hf = hf[~hf.index.duplicated(keep="last")].sort_index().dropna(how="all")
    if pib.empty or hf.empty:
        return "Le PIB ou les indicateurs ne contiennent aucune valeur exploitable."

    communs = pib.index.intersection(hf.index)
    if len(communs) < MIN_TRIMESTRES:
        return (f"Période commune trop courte ({len(communs)} trimestres, minimum "
                f"{MIN_TRIMESTRES}). PIB : {pib.index[0]}–{pib.index[-1]}, "
                f"indicateurs : {hf.index[0]}–{hf.index[-1]}.")
    idx = pd.period_range(communs[0], hf.index[-1], freq="Q")
    y = pib.reindex(idx)
    if y.loc[:communs[-1]].isna().any():
        return "Le PIB comporte des trimestres manquants à l'intérieur de la période."
    X = hf.reindex(idx)
    # Un indicateur presque vide sur la période d'estimation n'est pas utilisable
    X = X.loc[:, X.loc[:communs[-1]].notna().mean() >= 0.5]
    n_vides = int(X.isna().sum().sum())
    X = X.interpolate(limit_direction="both")
    X = X.loc[:, X.loc[:communs[-1]].std() > 0]
    if X.shape[1] == 0:
        return "Aucun indicateur n'est exploitable sur la période commune."
    return {
        "y": y, "X": X, "n_obs": int(y.notna().sum()),
        "_align_info": {
            "pib_range": f"{pib.index[0]} – {pib.index[-1]}",
            "hf_range": f"{hf.index[0]} – {hf.index[-1]}",
            "common_range": f"{communs[0]} – {communs[-1]}",
            "n_hf_beyond_pib": int((idx > communs[-1]).sum()),
            "n_pib_before_hf": int((pib.index < hf.index[0]).sum()),
            "n_valeurs_completees": n_vides,
        },
    }


# ────────────────────────────────────────────────────────────────────────────
# Régresseurs de chaque modèle. Tout ce qui est estimé (standardisation, ACP,
# choix des indicateurs) l'est sur les n_train premiers trimestres seulement.
# ────────────────────────────────────────────────────────────────────────────
def _facteurs(X: pd.DataFrame, n_train: int, k: int) -> np.ndarray:
    k = max(1, min(k, X.shape[1], n_train - 2))
    scaler = StandardScaler().fit(X.values[:n_train])
    Z = scaler.transform(X.values)
    return PCA(n_components=k).fit(Z[:n_train]).transform(Z)


def _plus_correles(X: pd.DataFrame, y: np.ndarray, n_train: int, k: int) -> list:
    corr = {}
    for col in X.columns:
        x = X[col].values[:n_train]
        if np.std(x) > 0:
            corr[col] = abs(np.corrcoef(y[:n_train], x)[0, 1])
    return sorted(corr, key=corr.get, reverse=True)[:k]


def _retard(x: np.ndarray, k: int) -> np.ndarray:
    return np.concatenate([np.full(k, np.nan), x[:len(x) - k]]) if k else x.astype(float)


def _regresseurs(modele: str, X: pd.DataFrame, y: np.ndarray, n_train: int,
                 n_components: int) -> np.ndarray:
    """PC : k facteurs ; U-MIDAS : meilleur indicateur et 2 retards ;
    DFM : facteur 1 et son retard ; Bridge : DFM + 2 indicateurs retardés."""
    if modele == "PC":
        cols = list(_facteurs(X, n_train, n_components).T)
    elif modele == "U-MIDAS":
        best = X[_plus_correles(X, y, n_train, 1)[0]].values
        cols = [_retard(best, k) for k in (0, 1, 2)]
    else:
        f = _facteurs(X, n_train, 1)[:, 0]
        cols = [f, _retard(f, 1)]
        if modele == "Bridge":
            cols += [_retard(X[v].values, 1) for v in _plus_correles(X, y, n_train, 2)]
    return np.column_stack([np.ones(len(X))] + cols)


SPECIFICATIONS = {"ga": "Glissement annuel (recommandé)", "niveau": "Niveau"}


def _glissement(X: pd.DataFrame, n_train: int) -> pd.DataFrame:
    """Glissement annuel des indicateurs, borné à ±100 % (séries proches de zéro ou négatives)."""
    g = (X - X.shift(4)) / X.shift(4).abs()
    g = g.replace([np.inf, -np.inf], np.nan).clip(-1, 1).iloc[4:]
    g = g.loc[:, g.iloc[:n_train - 4].notna().mean() >= 0.5].interpolate(limit_direction="both")
    g = g.loc[:, g.iloc[:n_train - 4].std() > 0]
    if g.shape[1] == 0:
        raise ValueError("aucun indicateur n'a de glissement annuel exploitable")
    return g


def _niveaux(ga: np.ndarray, y: np.ndarray, n_connus: int) -> np.ndarray:
    """PIB = PIB d'un an plus tôt × (1 + GA). Au-delà d'un an, on part du PIB déjà estimé."""
    out = np.full(len(y), np.nan)
    for t in range(4, len(y)):
        out[t] = (y[t - 4] if t - 4 < n_connus else out[t - 4]) * (1 + ga[t])
    return out


def _estimer(modele: str, data: dict, n_train: int, n_components: int,
             specification: str = "ga") -> np.ndarray:
    """PIB estimé à tous les trimestres, à partir des n_train premiers seulement."""
    y = data["y"].values.astype(float)
    if specification == "niveau":
        return _regression(modele, data["X"], y, n_train, n_components)
    ga = np.full(len(y), np.nan)
    ga[4:] = y[4:] / y[:-4] - 1
    ga[4:] = _regression(modele, _glissement(data["X"], n_train), ga[4:], n_train - 4, n_components)
    return _niveaux(ga, y, n_train)


def _regression(modele: str, X: pd.DataFrame, y: np.ndarray, n_train: int,
                n_components: int) -> np.ndarray:
    """Régression de y sur les régresseurs du modèle : n_train premières lignes, appliquée à tout."""
    R = _regresseurs(modele, X, y, n_train, n_components)
    ok = ~np.isnan(R).any(axis=1)
    app = ok & (np.arange(len(y)) < n_train)
    if app.sum() <= R.shape[1]:
        raise ValueError(f"{int(app.sum())} trimestres d'estimation pour "
                         f"{R.shape[1]} coefficients")
    # Mise à l'échelle des colonnes, pour un calcul numérique stable
    ech = np.maximum(np.abs(R[app]).max(axis=0), 1e-12)
    beta = _safe_ols(R[app] / ech, y[app])
    out = np.full(len(y), np.nan)
    out[ok] = (R[ok] / ech) @ beta
    return out


# ────────────────────────────────────────────────────────────────────────────
# Métriques
# ────────────────────────────────────────────────────────────────────────────
def compute_metrics(actual: np.ndarray, predicted: np.ndarray) -> dict:
    """RMSE, MAE, MAPE."""
    mask = ~(np.isnan(actual) | np.isnan(predicted))
    a, p = actual[mask], predicted[mask]
    if len(a) == 0:
        return {"rmse": np.nan, "mae": np.nan, "mape": np.nan}
    rmse = np.sqrt(np.mean((a - p) ** 2))
    mae = np.mean(np.abs(a - p))
    mape = np.mean(np.abs((a - p) / a)) * 100 if np.all(a != 0) else np.nan
    return {"rmse": rmse, "mae": mae, "mape": mape}


# ────────────────────────────────────────────────────────────────────────────
# Pipeline complet
# ────────────────────────────────────────────────────────────────────────────
MODELES = ["Bridge", "U-MIDAS", "PC", "DFM"]


def run_nowcast(pib_q: pd.Series, hf_q: pd.DataFrame, models: list = None,
                h_test: int = 4, n_components: int = 3, specification: str = "ga") -> dict:
    """Estime les modèles en deux temps.

    1. Validation : estimation sans les h_test derniers trimestres de PIB, puis
       comparaison aux valeurs observées (mesures « out »).
    2. Estimation finale sur tout le PIB observé, prolongée aux trimestres pour
       lesquels seuls les indicateurs sont disponibles.

    specification : « ga », les modèles expliquent le glissement annuel du PIB par celui des
    indicateurs ; « niveau », le niveau du PIB par le niveau des indicateurs.
    "_repere" : erreurs de validation si l'on prolonge simplement le dernier GA connu.
    Retourne {modele: {forecast, validation, metrics, correlation}} et, si besoin,
    "_errors" (liste) et "_align" (dict).
    """
    data = _prepare_data(pib_q, hf_q)
    if isinstance(data, str):
        return {"_errors": [data]}
    y, n = data["y"], data["n_obs"]
    idx = y.index
    h_test = max(2, min(h_test, n - 8))
    results, errors = {}, []
    for nom in models or MODELES:
        try:
            final = pd.Series(_estimer(nom, data, n, n_components, specification), index=idx)
            valid = pd.Series(_estimer(nom, data, n - h_test, n_components,
                                       specification), index=idx)
        except Exception as e:  # un modèle en échec ne bloque pas les autres
            errors.append(f"{nom} : {e}")
            continue
        obs = y.iloc[:n]
        ok = final.iloc[:n].notna()
        results[nom] = {
            "forecast": final,
            "validation": valid.iloc[n - h_test:n],
            "metrics": {
                "in_sample": compute_metrics(obs.values, final.iloc[:n].values),
                "out_sample": compute_metrics(obs.iloc[n - h_test:].values,
                                              valid.iloc[n - h_test:n].values),
            },
            "correlation": float(np.corrcoef(obs[ok], final.iloc[:n][ok])[0, 1]),
        }
    if errors:
        results["_errors"] = errors
    v, k = y.values.astype(float), n - h_test
    naif = _niveaux(np.full(len(v), v[k - 1] / v[k - 5] - 1), v, k)
    results["_repere"] = compute_metrics(v[k:n], naif[k:n])
    results["_align"] = data["_align_info"]
    return results


def serie_prolongee(pib_q: pd.Series, forecast: pd.Series) -> pd.Series:
    """PIB observé, prolongé par le nowcast après le dernier trimestre connu."""
    obs = pib_q.dropna()
    obs = pd.Series(obs.values, index=pd.PeriodIndex(_idx_to_qkey(obs.index), freq="Q"))
    return pd.concat([obs, forecast[forecast.index > obs.index[-1]].dropna()])

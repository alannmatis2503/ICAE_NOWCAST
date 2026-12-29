"""Moteur de prévision univariée — méthodes naïves, ARIMA et ETS."""
import importlib.util
import warnings
import numpy as np
import pandas as pd

# Périodicité saisonnière par fréquence
SEASON_MAP = {"Mensuelle": 12, "Trimestrielle": 4, "Annuelle": 1}
# Nombre d'observations utilisées par la tendance linéaire, par périodicité
FENETRE_TENDANCE = {12: 24, 4: 12, 1: 10}

NOMS_METHODES = {
    "MM3": "Moyenne mobile (3 dernières périodes)",
    "MM6": "Moyenne mobile (6 dernières périodes)",
    "MM12": "Moyenne mobile (12 dernières périodes)",
    "TL": "Tendance linéaire",
    "NS": "Naïve saisonnière (même période de l'année précédente)",
    "CS": "Croissance saisonnière (année précédente × croissance annuelle récente)",
    "ARIMA": "ARIMA automatique",
    "ETS": "Lissage exponentiel (Holt-Winters)",
}


def arima_disponible() -> bool:
    return importlib.util.find_spec("pmdarima") is not None


def get_methods_for_frequency(freq: str) -> list:
    """Retourne les méthodes de prévision pertinentes pour la fréquence."""
    if freq == "Annuelle":
        methodes = ["MM3", "TL", "ARIMA"]
    else:
        methodes = ["MM3", "MM6", "MM12", "TL", "NS", "CS", "ARIMA", "ETS"]
    return [m for m in methodes if m != "ARIMA" or arima_disponible()]


def preparer_serie(series: pd.Series) -> np.ndarray:
    """Retire les vides de début et de fin, interpole les vides intérieurs."""
    s = pd.to_numeric(series, errors="coerce").reset_index(drop=True)
    if s.notna().sum() == 0:
        return np.array([])
    s = s.loc[s.first_valid_index(): s.last_valid_index()]
    return s.interpolate().values.astype(float)


# ────────────────────────────────────────────────────────────────────────────
# Méthodes : fonctions (valeurs, horizon, saison) → np.ndarray
# ────────────────────────────────────────────────────────────────────────────
def forecast_mm(vals, h: int, window: int) -> np.ndarray:
    """Moyenne des `window` dernières observations, répétée sur l'horizon."""
    vals = np.asarray(vals, dtype=float)
    if len(vals) < window:
        return np.full(h, np.nan)
    return np.full(h, vals[-window:].mean())


def forecast_naive_seasonal(vals, h: int, season: int = 12) -> np.ndarray:
    """X_{t+h} = X_{t+h-s}, prolongé au-delà d'une saison."""
    vals = np.asarray(vals, dtype=float)
    if len(vals) < season:
        return np.full(h, np.nan)
    return np.array([vals[len(vals) - season + i % season] for i in range(h)])


def forecast_seasonal_growth(vals, h: int, season: int = 12) -> np.ndarray:
    """X_{t+h} = X_{t+h-s} × X_t / X_{t-s}, prolongé au-delà d'une saison."""
    vals = np.asarray(vals, dtype=float)
    n = len(vals)
    if n < season + 1 or vals[-1 - season] == 0:
        return np.full(h, np.nan)
    g = vals[-1] / vals[-1 - season]
    return np.array([vals[n - season + i % season] * g ** (i // season + 1)
                     for i in range(h)])


def forecast_trend_linear(vals, h: int, window: int = 24) -> np.ndarray:
    """Droite ajustée sur les `window` dernières observations, puis prolongée."""
    vals = np.asarray(vals, dtype=float)
    w = min(window, len(vals))
    if w < 3:
        return np.full(h, np.nan)
    return np.polyval(np.polyfit(np.arange(w), vals[-w:], 1), np.arange(w, w + h))


def _ajuster_arima(vals, season):
    import pmdarima as pm
    saisonnier = season > 1 and len(vals) >= 2 * season + 5
    return pm.auto_arima(
        vals, seasonal=saisonnier, m=season if saisonnier else 1, stepwise=True,
        suppress_warnings=True, error_action="ignore",
        max_order=5, max_p=3, max_q=3)


def forecast_arima(vals, h: int, season: int = 12) -> np.ndarray:
    """ARIMA sélectionné automatiquement (pmdarima)."""
    if len(vals) < max(2 * season, 10):
        return np.full(h, np.nan)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return np.asarray(_ajuster_arima(vals, season).predict(n_periods=h), dtype=float)


def forecast_ets(vals, h: int, season: int = 12) -> np.ndarray:
    """Holt-Winters additif (statsmodels)."""
    from statsmodels.tsa.holtwinters import ExponentialSmoothing
    if len(vals) < max(2 * season, 10):
        return np.full(h, np.nan)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        fit = ExponentialSmoothing(
            np.asarray(vals, dtype=float), trend="add",
            seasonal="add" if season > 1 else None,
            seasonal_periods=season if season > 1 else None,
            initialization_method="estimated").fit(optimized=True)
        return np.asarray(fit.forecast(h), dtype=float)


def _methode(nom: str, season: int):
    if nom.startswith("MM"):
        return lambda v, h: forecast_mm(v, h, int(nom[2:]))
    return {
        "NS": lambda v, h: forecast_naive_seasonal(v, h, season),
        "CS": lambda v, h: forecast_seasonal_growth(v, h, season),
        "TL": lambda v, h: forecast_trend_linear(v, h, FENETRE_TENDANCE.get(season, 24)),
        "ARIMA": lambda v, h: forecast_arima(v, h, season),
        "ETS": lambda v, h: forecast_ets(v, h, season),
    }[nom]


# ────────────────────────────────────────────────────────────────────────────
# Backtesting : prévisions à une période, sur les dernières observations
# ────────────────────────────────────────────────────────────────────────────
def _previsions_glissantes(nom, vals, debut, season) -> np.ndarray:
    n = len(vals)
    if nom == "ARIMA":
        # La spécification est choisie une seule fois sur l'échantillon initial,
        # puis le modèle est mis à jour à chaque observation (bien plus rapide).
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            modele = _ajuster_arima(vals[:debut], season)
            preds = []
            for t in range(debut, n):
                preds.append(float(np.asarray(modele.predict(n_periods=1))[0]))
                modele.update(vals[t:t + 1], maxiter=5)
        return np.array(preds)
    fn = _methode(nom, season)
    return np.array([fn(vals[:t], 1)[0] for t in range(debut, n)])


def calculer_erreurs(obs, prev, echelle: float) -> dict:
    """MAPE, MAE, RMSE. MAPE vide si une observation est proche de zéro."""
    obs, prev = np.asarray(obs, float), np.asarray(prev, float)
    ok = ~(np.isnan(obs) | np.isnan(prev))
    if ok.sum() < 2:
        return {"mape": np.nan, "mae": np.nan, "rmse": np.nan}
    a, p = obs[ok], prev[ok]
    # Sous 1 % du niveau moyen de la série, l'erreur relative n'a plus de sens
    mape_ok = echelle > 0 and np.abs(a).min() >= 0.01 * echelle
    return {
        "mape": float(np.mean(np.abs((a - p) / a)) * 100) if mape_ok else np.nan,
        "mae": float(np.mean(np.abs(a - p))),
        "rmse": float(np.sqrt(np.mean((a - p) ** 2))),
    }


def backtest_method(vals, nom: str, bt_window: int, season: int) -> dict:
    """Validation glissante sur les `bt_window` dernières observations (au plus)."""
    vals = np.asarray(vals, dtype=float)
    n = len(vals)
    minimum = {"MM3": 3, "MM6": 6, "MM12": 12, "TL": 3, "NS": season,
               "CS": season + 1}.get(nom, max(2 * season, 10))
    debut = max(n - bt_window, minimum)
    if n - debut < 2:
        return {"mape": np.nan, "mae": np.nan, "rmse": np.nan,
                "observe": np.array([]), "prevu": np.array([])}
    prev = _previsions_glissantes(nom, vals, debut, season)
    err = calculer_erreurs(vals[debut:], prev, float(np.mean(np.abs(vals))))
    return {**err, "observe": vals[debut:], "prevu": prev}


def meilleure_methode(backtesting: dict, critere: str = "mape") -> str | None:
    """Méthode à l'erreur la plus faible ; MAE si le MAPE n'est pas calculable.

    None si aucune méthode n'a pu être évaluée : rien n'est alors recommandé.
    """
    for c in (critere, "mae"):
        valides = {m: bt[c] for m, bt in backtesting.items()
                   if np.isfinite(bt.get(c, np.nan))}
        if valides:
            return min(valides, key=valides.get)
    return None


def run_all_forecasts(series: pd.Series, h: int, methods: list,
                      bt_window: int = 12, freq: str = "Mensuelle") -> dict:
    """Prévisions et backtesting d'une série.

    La prévision part de la **dernière observation de la variable**. Si la série
    s'arrête avant la fin du tableau, les périodes manquantes sont aussi prévues :
    - complement : valeurs prévues pour ces périodes manquantes
    - forecasts  : valeurs prévues pour les h périodes suivantes
    """
    season = SEASON_MAP.get(freq, 12)
    s = pd.to_numeric(series, errors="coerce").reset_index(drop=True)
    manquants = len(s) - 1 - int(s.last_valid_index()) if s.notna().any() else 0
    vals = preparer_serie(s)

    forecasts, complement, backtesting, erreurs = {}, {}, {}, {}
    for m in methods:
        try:
            tout = np.asarray(_methode(m, season)(vals, manquants + h), dtype=float)
            backtesting[m] = backtest_method(vals, m, bt_window, season)
        except Exception as e:  # une méthode en échec ne bloque pas les autres
            erreurs[m] = f"{type(e).__name__} : {e}"
            tout = np.full(manquants + h, np.nan)
            backtesting[m] = {"mape": np.nan, "mae": np.nan, "rmse": np.nan,
                              "observe": np.array([]), "prevu": np.array([])}
        complement[m], forecasts[m] = tout[:manquants], tout[manquants:]

    return {"forecasts": forecasts, "complement": complement,
            "backtesting": backtesting, "erreurs": erreurs,
            "n_manquants": manquants, "season": season,
            "best_method": meilleure_methode(backtesting)}

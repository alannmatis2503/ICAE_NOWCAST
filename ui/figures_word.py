"""Graphiques des notes Word, dessinés avec matplotlib.

Plotly a besoin de Chrome (kaleido) pour produire une image : absent du poste,
il laissait la note sans graphique. matplotlib n'a besoin de rien d'autre.
"""
import io

import matplotlib

matplotlib.use("Agg")
import numpy as np
import pandas as pd
from matplotlib.figure import Figure
from matplotlib.ticker import FuncFormatter

from config import COULEURS_MODELES, ENCRE
from core.nowcast_engine import serie_prolongee
from core.periodes import label_trimestre
from ui.charts import couleur_serie, nom_serie

_FR = FuncFormatter(lambda v, _: f"{v:,.10g}".replace(",", " ").replace(".", ",")
                     .replace("-", "−"))


def _axes():
    fig = Figure(figsize=(9, 4.8), dpi=200)
    ax = fig.add_subplot()
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.grid(axis="y", color="#ececec", linewidth=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(colors="#444444", labelsize=9, length=0)
    ax.yaxis.set_major_formatter(_FR)
    return fig, ax


def _etiquettes_x(ax, labels):
    pas = max(1, int(np.ceil(len(labels) / 9)))
    pos = list(range(len(labels) - 1, -1, -pas))[::-1]     # le dernier trimestre est toujours écrit
    ax.set_xticks(pos, [labels[i] for i in pos])


def _png(fig, ax) -> bytes:
    h, l = ax.get_legend_handles_labels()
    ax.legend(h, l, loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=min(3, len(l)),
              frameon=False, fontsize=9)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", facecolor="white")
    return buf.getvalue()


def figure_contributions(trimestres: list, contrib: pd.DataFrame | None, ga,
                         idx_prevu: int | None = None) -> bytes:
    """Contributions empilées et GA de l'ICAE. Sans contributions : GA seul."""
    fig, ax = _axes()
    ga = np.asarray(ga, dtype=float)
    x, n = np.arange(len(ga)), len(ga)
    k = n if idx_prevu is None else idx_prevu
    if contrib is not None:
        haut, bas = np.zeros(n), np.zeros(n)
        for c in contrib.columns:
            v = contrib[c].fillna(0).to_numpy(float)
            base = np.where(v >= 0, haut, bas)
            for tranche, prevu in ((slice(0, k), False), (slice(k, n), True)):
                if x[tranche].size:
                    ax.bar(x[tranche], v[tranche], 0.68, bottom=base[tranche],
                           color=couleur_serie(c), edgecolor="white", linewidth=1,
                           alpha=0.55 if prevu else 1, hatch="///" if prevu else None,
                           label=None if prevu and k > 0 else nom_serie(c))
            haut, bas = haut + np.maximum(v, 0), bas + np.minimum(v, 0)
    ax.axhline(0, color="#9c9c9c", linewidth=1)
    if k > 0:
        ax.plot(x[:k], ga[:k], color=ENCRE, linewidth=2, marker="o", markersize=5,
                label="GA de l'ICAE (%)")
    if k < n:
        a = max(k - 1, 0)
        ax.plot(x[a:], ga[a:], color=ENCRE, linewidth=2, linestyle=":", marker="o", markersize=5,
                markerfacecolor="white", markevery=slice(k - a, None),
                label="GA de l'ICAE, perspectives (%)")
    for i in {n - 1, max(k - 1, 0)}:                       # dernier observé et dernier prévu
        if np.isfinite(ga[i]):
            ax.annotate(f"{ga[i]:.1f}".replace(".", ",").replace("-", "−"), (i, ga[i]), xytext=(0, 8),
                        textcoords="offset points", ha="center", fontsize=9, fontweight="bold",
                        color=ENCRE, bbox=dict(facecolor="white", edgecolor="none", pad=1, alpha=0.8))
    ax.margins(y=0.12)
    _etiquettes_x(ax, list(trimestres))
    ax.set_ylabel("Points de %", fontsize=9, color="#444444")
    return _png(fig, ax)


def figure_nowcast(pib: pd.Series, modeles: dict, n_trim: int = 20) -> bytes:
    """GA du PIB observé et du PIB prolongé par chaque modèle."""
    pib = pib.dropna()
    prol = {m: serie_prolongee(pib, r["forecast"]) for m, r in modeles.items()}
    tous = sorted(set().union(*(s.index for s in prol.values())))[-n_trim:]
    fig, ax = _axes()
    x = np.arange(len(tous))
    observe = np.array([p <= pib.index[-1] for p in tous])
    ga = ((pib / pib.shift(4) - 1) * 100).reindex(tous)
    ax.plot(x, ga, color=ENCRE, linewidth=2.5, marker="o", markersize=4, label="PIB observé")
    if (~observe).any():
        ax.axvspan(observe.sum() - 0.5, len(tous) - 0.5, color="#666666", alpha=0.08, linewidth=0)
        for m, s in prol.items():
            g = ((s / s.shift(4) - 1) * 100).reindex(tous).to_numpy()
            g[: max(observe.sum() - 1, 0)] = np.nan
            ax.plot(x, g, color=COULEURS_MODELES[m], linewidth=2, marker="o", markersize=4,
                    label=f"Nowcast {m}")
    ax.axhline(0, color="#9c9c9c", linewidth=1)
    _etiquettes_x(ax, [label_trimestre(p) for p in tous])
    ax.set_ylabel("Glissement annuel (%)", fontsize=9, color="#444444")
    return _png(fig, ax)

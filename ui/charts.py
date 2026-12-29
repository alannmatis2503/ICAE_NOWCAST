"""Graphiques Plotly de l'application.

Une couleur désigne toujours le même secteur, le même pays ou le même modèle,
quel que soit le filtre. Les valeurs observées et les totaux sont en noir.
"""
import numpy as np
import pandas as pd
import plotly.graph_objects as go

from config import (
    COULEUR_AUTRE, COULEURS, COULEURS_MODELES, COULEURS_PAYS, COULEURS_SECTEURS,
    ENCRE, cle_secteur, libelle_secteur, nom_pays)
from core.nowcast_engine import serie_prolongee
from core.periodes import label_trimestre


def couleur_serie(nom: str) -> str:
    """Couleur fixe d'un secteur ou d'un pays (code ou nom)."""
    if nom in COULEURS_PAYS:
        return COULEURS_PAYS[nom]
    for code, c in COULEURS_PAYS.items():
        if nom == nom_pays(code):
            return c
    return COULEURS_SECTEURS.get(cle_secteur(nom), COULEUR_AUTRE)


def nom_serie(nom: str) -> str:
    return nom_pays(nom) if nom in COULEURS_PAYS else libelle_secteur(nom)


def _mise_en_page(fig, titre, y, x="", categorie=False) -> go.Figure:
    fig.update_layout(
        title=dict(text=titre, font=dict(size=16)), template="plotly_white",
        hovermode="x unified", separators=", ", bargap=0.25,
        legend=dict(orientation="h", yanchor="top", y=-0.16, xanchor="left", x=0),
        margin=dict(l=60, r=20, t=50, b=40), height=460)
    fig.update_yaxes(title=y, zeroline=True, zerolinecolor="#9c9c9c", gridcolor="#ececec")
    fig.update_xaxes(title=x, showgrid=False)
    if categorie:
        fig.update_xaxes(type="category", nticks=16)
    return fig


def _ligne(x, y, nom, couleur, **k):
    trait = dict(color=couleur, width=k.pop("largeur", 2), dash=k.pop("tirets", "solid"))
    return go.Scatter(x=x, y=y, name=nom, line=trait, mode=k.pop("mode", "lines"),
                      hovertemplate="%{y:,.2f}", **k)


def chart_icae(x, series: dict, titre: str, debut_prevu=None, categorie=False) -> go.Figure:
    """Niveaux d'indice. series : {nom: valeurs} ; la première est mise en avant.

    debut_prevu : première date prévue ; la suite est tracée en tirets.
    """
    fig = go.Figure()
    x = pd.Index(x)
    for i, (nom, v) in enumerate(series.items()):
        v = np.asarray(v, dtype=float)
        coul = (ENCRE if len(series) > 1 else COULEURS[0]) if i == 0 else couleur_serie(nom)
        large = 3 if i == 0 and len(series) > 1 else 2
        if i == 0 and debut_prevu is not None and (x >= debut_prevu).any():
            k = int(np.argmax(x >= debut_prevu))
            fig.add_trace(_ligne(x[:k], v[:k], nom, coul, largeur=large))
            fig.add_trace(_ligne(x[max(k - 1, 0):], v[max(k - 1, 0):], f"{nom} (avec prévisions)",
                                 coul, largeur=large, tirets="dot"))
        else:
            fig.add_trace(_ligne(x, v, nom_serie(nom) if i else nom, coul, largeur=large))
    fig.update_layout(showlegend=len(fig.data) > 1)
    return _mise_en_page(fig, titre, "Indice", categorie=categorie)


def chart_ga(x, ga, titre: str, nom="Glissement annuel") -> go.Figure:
    fig = go.Figure(_ligne(x, ga, nom, COULEURS[0], fill="tozeroy",
                           fillcolor="rgba(37,125,224,0.12)"))
    return _mise_en_page(fig, titre, "%")


def chart_contributions(x, contrib: pd.DataFrame, total, titre: str, nom_total: str,
                        unite="Points de %", idx_prevu: int | None = None,
                        categorie=False, suffixe="avec prévisions") -> go.Figure:
    """Barres empilées des contributions et courbe du total, qui en est la somme.

    idx_prevu : position à partir de laquelle les valeurs reposent sur des prévisions.
    """
    fig = go.Figure()
    x = list(x)
    prevu = np.arange(len(x)) >= (len(x) if idx_prevu is None else idx_prevu)
    for c in contrib.columns:
        fig.add_trace(go.Bar(
            x=x, y=contrib[c], name=nom_serie(c), hovertemplate="%{y:,.2f}",
            marker=dict(color=couleur_serie(c), opacity=np.where(prevu, 0.55, 1.0),
                        pattern=dict(shape=np.where(prevu, "/", "")),
                        line=dict(color="white", width=1 if len(x) <= 60 else 0))))
    total = np.asarray(total, dtype=float)
    if idx_prevu is not None and prevu.any():
        k = max(idx_prevu, 1)
        fig.add_trace(_ligne(x[:k], total[:k], nom_total, ENCRE, mode="lines+markers"))
        fig.add_trace(_ligne(x[k - 1:], total[k - 1:], f"{nom_total} — {suffixe}", ENCRE,
                             mode="lines+markers", tirets="dot"))
    else:
        fig.add_trace(_ligne(x, total, nom_total, ENCRE,
                             mode="lines+markers" if len(x) <= 60 else "lines"))
    fig.update_layout(barmode="relative")
    return _mise_en_page(fig, titre, unite, categorie=categorie)


def chart_ga_pays(x, ga: pd.DataFrame, total, titre: str) -> go.Figure:
    """GA de chaque pays et GA de la CEMAC."""
    fig = go.Figure()
    for c in ga.columns:
        fig.add_trace(_ligne(list(x), ga[c], nom_serie(c), couleur_serie(c)))
    fig.add_trace(_ligne(list(x), total, "CEMAC", ENCRE, largeur=3, mode="lines+markers"))
    return _mise_en_page(fig, titre, "%", categorie=True)


def chart_previsions(dates_hist, hist, dates_prev, previsions: dict, retenue, titre) -> go.Figure:
    """Historique et prévisions ; seule la méthode retenue est mise en avant."""
    fig = go.Figure(_ligne(dates_hist, hist, "Observé", ENCRE))
    hist = pd.Series(np.asarray(hist, dtype=float), index=pd.Index(dates_hist)).dropna()
    x = [hist.index[-1], *dates_prev]
    for m, v in previsions.items():
        if m != retenue:
            fig.add_trace(_ligne(x, [hist.iloc[-1], *v], m, "#9c9c9c", largeur=1, tirets="dot"))
    if retenue in previsions:
        fig.add_trace(_ligne(x, [hist.iloc[-1], *previsions[retenue]], f"{retenue} (retenue)",
                             COULEURS[1], largeur=3, mode="lines+markers"))
    return _mise_en_page(fig, titre, "Valeur")


def _trim(idx) -> list:
    return [label_trimestre(p) for p in idx]


def chart_nowcast(pib: pd.Series, modeles: dict, titre: str) -> go.Figure:
    """PIB observé, et estimation de chaque modèle y compris après le dernier PIB."""
    fig = go.Figure()
    tous = sorted(set(pib.index).union(*(m["forecast"].index for m in modeles.values())))
    fig.add_trace(_ligne(_trim(tous), pib.reindex(tous), "PIB observé", ENCRE, largeur=3))
    for nom, m in modeles.items():
        fc = m["forecast"].reindex(tous)
        fig.add_trace(_ligne(_trim(tous), fc, nom, COULEURS_MODELES[nom], mode="lines"))
    _zone_estimee(fig, tous, pib.dropna().index[-1])
    return _mise_en_page(fig, titre, "PIB", categorie=True)


def chart_ga_nowcast(pib: pd.Series, modeles: dict, titre: str) -> go.Figure:
    """GA du PIB observé, puis du PIB prolongé par chaque modèle."""
    fig = go.Figure()
    pib = pib.dropna()
    prol = {n: serie_prolongee(pib, m["forecast"]) for n, m in modeles.items()}
    tous = sorted(set().union(*(s.index for s in prol.values())))
    ga = (pib / pib.shift(4) - 1) * 100
    fig.add_trace(_ligne(_trim(tous), ga.reindex(tous), "PIB observé", ENCRE, largeur=3))
    for nom, s in prol.items():
        g = ((s / s.shift(4) - 1) * 100).reindex(tous)
        g[[p < pib.index[-1] for p in tous]] = np.nan      # raccord au dernier point observé
        fig.add_trace(_ligne(_trim(tous), g, nom, COULEURS_MODELES[nom], mode="lines+markers"))
    _zone_estimee(fig, tous, pib.index[-1])
    return _mise_en_page(fig, titre, "%", categorie=True)


def _zone_estimee(fig, tous, dernier) -> None:
    n = sum(p > dernier for p in tous)
    if n:
        fig.add_vrect(x0=len(tous) - n - 0.5, x1=len(tous) - 0.5, fillcolor="#666666",
                      opacity=0.08, line_width=0, annotation_text="Estimé",
                      annotation_position="top left")

"""Désagrégation temporelle (Module 2) et choix d'agrégation des indicateurs."""

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from config import COULEURS, ENCRE, get_default_agg_type
from core.quarterly import agg_m_to_q
from core.tempdisagg import disaggregate_annual
from io_utils.excel_reader import feuille_par_defaut, lire_tableau, noms_feuilles
from io_utils.export_pib import LIB_AGG, ecrire_desagregation
from ui.components import telecharger
from ui.etat import charger_donnees, empreinte

METHODES = {
    "chow-lin": "Chow-Lin (avec indicateurs)",
    "ecotrim": "Fernandez / Ecotrim (avec indicateurs)",
    "denton": "Denton-Cholette (sans indicateur)",
    "uniforme": "Répartition uniforme",
}
TYPES = {"sum": "flow", "mean": "mean", "last": "stock"}


def choisir_agregation(variables: list, libelles: dict, cle: str) -> dict:
    """Passage mensuel → trimestriel de chaque indicateur : {variable: flow|mean|stock}."""
    with st.expander("⚙️ Passage du mensuel au trimestriel"):
        st.caption("Flux : somme (production, exportations). Taux : moyenne (prix, ratios). "
                   "Stock : dernière valeur (monnaie, crédit). Le choix proposé vient du libellé.")
        cols, out = st.columns(3), {}
        for i, v in enumerate(variables):
            defaut = TYPES[get_default_agg_type(str(libelles.get(v, v)))]
            out[v] = cols[i % 3].selectbox(
                str(libelles.get(v, v)), list(LIB_AGG), index=list(LIB_AGG).index(defaut),
                format_func=LIB_AGG.get, key=f"{cle}_agg_{v}")
    return out


def _indicateurs(freq: str, id_annuel: str) -> pd.DataFrame | None:
    """Indicateurs à la fréquence cible, indexés par période."""
    if not st.toggle("Utiliser des indicateurs mensuels ou trimestriels", key="dg_avec",
                     help="Leur profil sert à répartir la valeur annuelle dans l'année."):
        return None
    natures = ["Mensuelle"] + ["Trimestrielle"] * (freq == "Trimestrielle")
    nature = st.radio("Fréquence des indicateurs", natures, horizontal=True, key=f"dg_nat_{freq}")
    base = charger_donnees("dg", nature)
    if base is None:
        st.info("Choisissez les indicateurs, ou désactivez l'option ci-dessus.")
        st.stop()
    lib = base["libelles"]
    variables = [c for c in base["donnees"].columns if c != "Date"]
    choisies = st.multiselect("Indicateurs", variables, variables[:8], format_func=lib.get,
                              key=f"dg_ind_{base['id']}",
                              help="Leur première composante principale sert d'indicateur unique.")
    if not choisies:
        st.warning("Choisissez au moins un indicateur.")
        st.stop()
    d = base["donnees"]
    if nature == "Mensuelle" and freq == "Trimestrielle":
        agg = choisir_agregation(choisies, lib, f"dg_{base['id']}")
        return agg_m_to_q(d[choisies], d["Date"], agg).set_index("quarter")
    return d[choisies].set_axis(pd.PeriodIndex(d["Date"], freq=freq[0].replace("T", "Q")))


def page_desagregation() -> None:
    st.info("Transforme une série annuelle en série trimestrielle ou mensuelle. La somme des "
            "périodes d'une année redonne toujours la valeur annuelle.")
    st.header("1. Série annuelle")
    f = st.file_uploader("Fichier annuel : années en première colonne (.xlsx)", type=["xlsx"],
                         key="dg_annuel")
    if f is None:
        if "desagregation" in st.session_state:
            _resultats(st.session_state["desagregation"])
        return
    contenu = f.getvalue()
    k = empreinte(contenu)
    try:
        feuilles = noms_feuilles(contenu)
        feuille = st.selectbox("Feuille", feuilles, feuille_par_defaut(contenu, feuilles, "Annuelle"),
                               key=f"dg_feuille_{k}")
        an, _ = lire_tableau(contenu, feuille, "Annuelle")
    except ValueError as e:
        st.error(f"❌ Lecture impossible : {e}")
        return
    for a in an.attrs["avertissements"]:
        st.warning(a)
    an.index = an.index.year
    with st.expander("Voir les données"):
        st.dataframe(an, width="stretch")
    voulues = st.multiselect("Séries à désagréger", list(an.columns), list(an.columns)[:3],
                             key=f"dg_series_{k}_{feuille}")

    st.header("2. Méthode")
    freq = st.radio("Fréquence voulue", ["Trimestrielle", "Mensuelle"], horizontal=True,
                    key="dg_freq")
    hf = _indicateurs(freq, k)
    possibles = list(METHODES) if hf is not None else ["denton", "uniforme"]
    methode = st.selectbox("Méthode", possibles, format_func=METHODES.get,
                           key=f"dg_methode_{hf is not None}")
    if methode == "uniforme":
        st.warning("La répartition uniforme donne la même valeur à toutes les périodes d'une "
                   "année : le glissement annuel est alors identique toute l'année.")
    if st.button("🚀 Lancer la désagrégation", type="primary", key="dg_calcul",
                 disabled=not voulues):
        series, erreurs = {}, []
        for v in voulues:
            try:
                series[v] = disaggregate_annual(an[v], freq, hf, methode)
            except ValueError as e:
                erreurs.append(f"{v} : {e}")
        for e in erreurs:
            st.error(e)
        if series:
            n = st.session_state["dg_n"] = st.session_state.get("dg_n", 0) + 1
            st.session_state["desagregation"] = dict(
                series=series, annuels={v: an[v] for v in series}, freq=freq, version=n)
    if "desagregation" in st.session_state:
        _resultats(st.session_state["desagregation"])


def _resultats(r: dict) -> None:
    st.header(f"3. Résultats — fréquence {r['freq'].lower()}")
    for v, s in r["series"].items():
        texte = f"**{v}** : {s.attrs['methode']}" + (
            f" ({s.attrs['note']})" if s.attrs["note"] else "")
        if s.attrs["remplacee"]:
            st.warning(texte + ". La méthode demandée n'était pas applicable.")
        else:
            st.success(texte)
    v = st.selectbox("Série affichée", list(r["series"]), key=f"dg_vue_{r['version']}")
    s = r["series"][v]
    pas = 4 if r["freq"] == "Trimestrielle" else 12
    fig = go.Figure(go.Scatter(x=s.index.to_timestamp(), y=s.values, name=r["freq"],
                               line=dict(color=COULEURS[0], width=2)))
    an = r["annuels"][v].dropna()
    x = pd.to_datetime([f"{a}-{m}-01" for a in an.index for m in ("01", "12")])
    fig.add_trace(go.Scatter(x=x, y=np.repeat(an.values / pas, 2), name=f"Valeur annuelle / {pas}",
                             line=dict(color=ENCRE, width=1, dash="dot")))
    fig.update_layout(template="plotly_white", hovermode="x unified", title=v,
                      legend=dict(orientation="h", y=-0.15))
    st.plotly_chart(fig, width="stretch", key="dg_g")
    t = pd.DataFrame(r["series"])
    t.index = [str(p).replace("Q", "-T") for p in t.index]
    st.dataframe(t, width="stretch", column_config={"_index": "Période"})
    st.header("4. Export")
    telecharger("📥 Télécharger la désagrégation", f"Desagregation_{r['freq']}.xlsx",
                lambda: ecrire_desagregation(r["series"], r["annuels"], r["freq"]), "dg",
                r["version"])

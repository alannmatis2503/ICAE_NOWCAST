"""Module 3 — Nowcast du PIB trimestriel."""
from datetime import datetime

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from config import COULEURS, ENCRE, NOWCAST_MODELS, etiquette_pays, nom_pays
from core.icae_engine import priors_effectifs
from core.nowcast_engine import SPECIFICATIONS, run_nowcast, serie_prolongee
from core.periodes import label_trimestre, mois_annee
from core.quarterly import agg_m_to_q
from core.redaction import fr
from core.tempdisagg import disaggregate_annual
from io_utils.excel_reader import lire_tableau, noms_feuilles, pays_du_libelle
from io_utils.export_pib import ecrire_nowcast, meilleur_modele
from ui.charts import chart_ga_nowcast, chart_nowcast
from ui.components import erreur_calcul, telecharger
from ui.desagregation import METHODES, choisir_agregation
from ui.etat import charger_donnees, dossiers, empreinte, fixer_pays
from ui.acces import pays_autorises

SEL_CODIF, SEL_ACP, SEL_TOUTES = ("Variables actives de la codification",
                                  "ACP et corrélation avec le PIB", "Toutes les variables")


# ══════════════════════════════════════════════════════════════════════════
#  Données
# ══════════════════════════════════════════════════════════════════════════
def charger_pib(pays: str) -> tuple | None:
    """(série indexée par période, fréquence, identifiant) du PIB choisi."""
    f = st.file_uploader("Fichier du PIB (.xlsx)", type=["xlsx"], key="m3_pib",
                         help="Périodes en première colonne (2014 ou 2014T1), une colonne par "
                              "pays ou par série.")
    if f is None:
        return None
    contenu = f.getvalue()
    k = empreinte(contenu)
    lues, refus = {}, []
    try:
        feuilles = noms_feuilles(contenu)
    except ValueError as e:
        st.error(f"❌ Lecture impossible : {e}.")
        return None
    for feuille in feuilles:
        try:
            t, freq = lire_tableau(contenu, feuille)
            if freq in ("Annuelle", "Trimestrielle"):
                lues[feuille] = (t, freq)
        except ValueError as e:
            refus.append(str(e))
    if not lues:
        st.error("Aucune feuille ne contient un PIB annuel ou trimestriel. " + " ".join(refus))
        return None

    def du_pays_choisi(feuille):
        return [c for c in lues[feuille][0].columns if pays_du_libelle(c) == pays]

    avec = [x for x in lues if du_pays_choisi(x)]
    c1, c2 = st.columns(2)
    feuille = c1.selectbox("Feuille", list(lues), key=f"m3_pib_f_{k}_{pays}",
                           index=list(lues).index(avec[0]) if avec else 0,
                           format_func=lambda x: f"{x} ({lues[x][1].lower()})")
    t, freq = lues[feuille]
    for a in t.attrs["avertissements"]:
        st.warning(a)
    cols, trouvees = list(t.columns), du_pays_choisi(feuille)
    col = c2.selectbox("Série du PIB", cols, key=f"m3_pib_c_{k}_{feuille}_{pays}",
                       index=cols.index(trouvees[0]) if trouvees
                       else (0 if len(cols) == 1 else None),
                       placeholder="Choisissez la colonne du pays")
    if col is None:
        st.warning(f"Aucune colonne de cette feuille ne porte le nom de {nom_pays(pays)}.")
        return None
    autre = pays_du_libelle(col)
    if autre and autre != pays:
        st.warning(f"⚠️ La colonne « {col} » semble correspondre à {nom_pays(autre)}, alors que les "
                   f"indicateurs sont ceux de {nom_pays(pays)}.")
    s = t[col].dropna()
    s = s.reindex(pd.period_range(s.index[0], s.index[-1], freq=t.index.freq))
    if s.isna().any():
        st.error(f"Le PIB comporte des périodes manquantes : {s.index[s.isna()][0]}…")
        return None
    return s, freq, f"{k}_{feuille}_{col}"


# ══════════════════════════════════════════════════════════════════════════
#  Sélection par ACP et corrélation
# ══════════════════════════════════════════════════════════════════════════
def selection_acp(donnees: pd.DataFrame, agg: dict, pib_annuel: pd.Series, lib: dict,
                  k: str) -> list | None:
    """Variables bien représentées par l'ACP et corrélées au PIB, sur données annuelles."""
    from sklearn.decomposition import PCA
    from sklearn.preprocessing import StandardScaler

    variables = list(agg)
    an = donnees["Date"].dt.year
    n_mois = donnees[variables].groupby(an).count()
    g = donnees[variables].groupby(an)
    x = pd.DataFrame({v: {"flow": g[v].sum, "mean": g[v].mean, "stock": g[v].last}[agg[v]]()
                      for v in variables}).where(n_mois == 12)
    en_taux = st.toggle("Travailler sur les taux de croissance annuels", key=f"m3_acp_taux_{k}",
                        help="Deux séries qui augmentent toutes les deux sont corrélées en niveau, "
                             "même sans lien entre elles. Les taux de croissance évitent ce biais, "
                             "mais font perdre une année.")
    y = pib_annuel.copy()
    if en_taux:
        x, y = x.pct_change(fill_method=None) * 100, y.pct_change(fill_method=None) * 100
    x = x.replace([np.inf, -np.inf], np.nan).loc[x.index.intersection(y.dropna().index)]
    x = x.loc[:, (x.notna().mean() >= 0.7) & (x.std() > 0)].dropna()
    if len(x) < 5 or x.shape[1] < 2:
        st.warning(f"L'ACP demande au moins 5 années complètes et 2 variables ; {len(x)} année(s) "
                   f"et {x.shape[1]} variable(s) sont disponibles. Utilisez un autre mode de "
                   "sélection.")
        return None
    y = y.loc[x.index]
    z = StandardScaler().fit_transform(x)
    n_comp = min(5, x.shape[1], len(x) - 1)
    acp = PCA(n_components=n_comp).fit(z)
    pcs = acp.transform(z)
    axes = [f"Axe {i + 1}" for i in range(n_comp)]
    # Corrélation de chaque variable, et du PIB, avec les axes : cercle des corrélations
    cor = pd.DataFrame([[np.corrcoef(x[v], pcs[:, i])[0, 1] for i in range(n_comp)] for v in x],
                       index=x.columns, columns=axes)
    r_pib = x.corrwith(y)
    pib_axes = [np.corrcoef(y, pcs[:, i])[0, 1] for i in range(2)]
    part = acp.explained_variance_ratio_ * 100
    st.caption(f"{len(x)} années ({x.index[0]}–{x.index[-1]}), {x.shape[1]} variables. Le PIB est "
               "projeté sur les axes, il n'intervient pas dans leur calcul.")

    c1, c2 = st.columns(2)
    with c1:
        t = np.linspace(0, 2 * np.pi, 120)
        fig = go.Figure(go.Scatter(x=np.cos(t), y=np.sin(t), mode="lines", hoverinfo="skip",
                                   line=dict(color="#9c9c9c", width=1)))
        fig.add_trace(go.Scatter(x=cor["Axe 1"], y=cor["Axe 2"], mode="markers+text", text=cor.index,
                                 textposition="top center", marker=dict(color=COULEURS[0], size=9),
                                 customdata=[lib[v] for v in cor.index],
                                 hovertemplate="%{customdata}<br>%{x:.2f} ; %{y:.2f}<extra></extra>"))
        fig.add_trace(go.Scatter(x=[pib_axes[0]], y=[pib_axes[1]], mode="markers+text",
                                 text=["<b>PIB</b>"], textposition="top center",
                                 marker=dict(color=ENCRE, size=13, symbol="star"),
                                 hovertemplate="PIB<br>%{x:.2f} ; %{y:.2f}<extra></extra>"))
        fig.update_layout(title="Cercle des corrélations", template="plotly_white", height=520,
                          showlegend=False)
        fig.update_xaxes(title=f"Axe 1 ({part[0]:.0f} % de la variance)", range=[-1.15, 1.15])
        fig.update_yaxes(title=f"Axe 2 ({part[1]:.0f} %)", range=[-1.15, 1.15], scaleanchor="x")
        st.plotly_chart(fig, width="stretch", key="m3_g_cercle")
    with c2:
        o = r_pib.reindex(r_pib.abs().sort_values().index)
        fig = go.Figure(go.Bar(x=o.values, y=list(o.index), orientation="h",
                               marker_color=COULEURS[0], customdata=[lib[v] for v in o.index],
                               hovertemplate="%{customdata} : %{x:.2f}<extra></extra>"))
        fig.update_layout(title="Corrélation avec le PIB", template="plotly_white", height=520)
        fig.update_xaxes(range=[-1, 1])
        st.plotly_chart(fig, width="stretch", key="m3_g_cor")
    c1, c2 = st.columns(2)
    s_cor = c1.slider("Corrélation minimale avec le PIB (valeur absolue)", 0.0, 1.0, 0.5, 0.05,
                      key=f"m3_seuil_cor_{k}")
    s_acp = c2.slider("Corrélation minimale avec l'axe 1 (valeur absolue)", 0.0, 1.0, 0.3, 0.05,
                      key=f"m3_seuil_acp_{k}")
    gardees = [v for v in x if abs(r_pib[v]) >= s_cor and abs(cor.loc[v, "Axe 1"]) >= s_acp]
    st.dataframe(pd.DataFrame({
        "Variable": [lib[v] for v in x], "Corrélation avec le PIB": r_pib.values,
        **{a: cor[a].values for a in axes[:3]}, "Retenue": [v in gardees for v in x]}),
        width="stretch", hide_index=True)
    st.info(f"**{len(gardees)} variables** respectent les deux seuils ; elles sont reprises "
            "ci-dessous.")
    return gardees


# ══════════════════════════════════════════════════════════════════════════
#  Paramètres et calcul
# ══════════════════════════════════════════════════════════════════════════
def configurer(nowcasts: dict) -> str | None:
    """Données, paramètres et calcul. Retourne le pays à afficher."""
    st.header("1. Indicateurs mensuels")
    base = charger_donnees("m3")
    if base is None:
        if not nowcasts:
            st.info("Choisissez les indicateurs mensuels d'un pays.")
            return None
        st.info("Nowcasts calculés pendant cette session. Chargez des données pour en lancer un "
                "nouveau.")
        return st.selectbox("Pays affiché", list(nowcasts), format_func=etiquette_pays,
                            key="m3_ancien")
    pays = fixer_pays(base["pays"], f"m3_{base['id']}")
    k, donnees, lib = f"{pays}_{base['id']}", base["donnees"], dict(base["libelles"])
    prolonge = dossiers().get(pays)
    if prolonge and prolonge["source"] == base["source"] and prolonge["prevues"] is not None:
        if st.toggle("Utiliser les séries prolongées dans le Module 2", True, key=f"m3_prol_{k}"):
            donnees = prolonge["donnees"]
    st.success(f"**{etiquette_pays(pays)}** : indicateurs de {mois_annee(donnees['Date'].iloc[0])} "
               f"à {mois_annee(donnees['Date'].iloc[-1])}.")
    variables = [c for c in donnees.columns if c != "Date" and donnees[c].notna().any()]

    st.header("2. PIB")
    lu = charger_pib(pays)
    if lu is None:
        st.info("Chargez le fichier du PIB pour continuer.")
        return pays if pays in nowcasts else None
    pib, freq_pib, id_pib = lu
    methode = None
    if freq_pib == "Annuelle":
        st.info(f"PIB **annuel**, {pib.index[0]}–{pib.index[-1]}. Le nowcast est trimestriel : la "
                "série est d'abord trimestrialisée.")
        methode = st.selectbox("Méthode de trimestrialisation", list(METHODES),
                               format_func=METHODES.get, key="m3_trim")
        if methode == "uniforme":
            st.warning("La répartition uniforme donne quatre trimestres égaux : le modèle ne peut "
                       "pas apprendre le profil trimestriel. À éviter pour un nowcast.")
        pib_annuel = pib.set_axis(pib.index.year)
    else:
        st.info(f"PIB **trimestriel**, de {label_trimestre(pib.index[0])} à "
                f"{label_trimestre(pib.index[-1])}.")
        g = pib.groupby(pib.index.year)
        pib_annuel = g.sum()[g.count() == 4]

    st.header("3. Choix des indicateurs")
    options = [SEL_CODIF] * (base["codification"] is not None) + [SEL_ACP, SEL_TOUTES]
    mode = st.radio("Sélection proposée", options, horizontal=True, key=f"m3_sel_{k}")
    agg = choisir_agregation(variables, lib, f"m3_{k}")
    proposees, contexte = variables, mode
    if mode == SEL_CODIF:
        p = priors_effectifs(base["codification"])
        proposees = [v for v in variables if p.get(v, 0) > 0]
    elif mode == SEL_ACP:
        proposees = selection_acp(donnees, agg, pib_annuel, lib, k)
        if proposees is None:
            return pays if pays in nowcasts else None
        contexte += "_".join(proposees)
    choisies = st.multiselect("Indicateurs utilisés", variables, proposees, format_func=lib.get,
                              key=f"m3_vars_{k}_{contexte}")

    st.header("4. Modèles et calcul")
    spec = st.radio("Les modèles expliquent le PIB en", list(SPECIFICATIONS),
                    format_func=SPECIFICATIONS.get, horizontal=True, key="m3_spec",
                    help="Glissement annuel : la croissance du PIB est expliquée par celle des "
                         "indicateurs, puis appliquée au PIB d'un an plus tôt. Niveau : le PIB est "
                         "expliqué directement ; l'estimation peut faire un saut par rapport au "
                         "dernier PIB connu.")
    c1, c2, c3 = st.columns(3)
    modeles = c1.multiselect("Modèles", NOWCAST_MODELS, NOWCAST_MODELS, key="m3_modeles")
    n_fact = c2.slider("Nombre de facteurs (modèle PC)", 1, 5, 2, key="m3_facteurs")
    h_test = c3.slider("Trimestres de validation", 2, 8, 4, key="m3_test",
                       help="Les derniers trimestres de PIB connus sont retirés, puis estimés : "
                            "l'écart mesure la qualité réelle de chaque modèle.")
    if not choisies or not modeles:
        st.warning("Choisissez au moins un indicateur et un modèle.")
        return pays if pays in nowcasts else None
    hf_q = agg_m_to_q(donnees[choisies], donnees["Date"], {v: agg[v] for v in choisies})
    hf_q = hf_q.set_index("quarter").dropna(how="all")
    fin_pib = pib.index[-1].asfreq("Q", how="end")
    n_est = max(0, hf_q.index[-1].ordinal - fin_pib.ordinal)
    if n_est:
        st.success(f"**{n_est} trimestre(s) à estimer** après le dernier PIB connu "
                   f"({label_trimestre(fin_pib)}) : jusqu'à {label_trimestre(hf_q.index[-1])}.")
    else:
        st.warning(f"⚠️ Les indicateurs s'arrêtent à {label_trimestre(hf_q.index[-1])} et le PIB à "
                   f"{label_trimestre(fin_pib)} : aucun trimestre nouveau ne peut être estimé. "
                   "Prolongez les indicateurs dans le **Module 2**.")
    der = donnees["Date"].iloc[-1]
    if der.month % 3:
        st.warning(f"Le dernier trimestre d'indicateurs est incomplet (il s'arrête en "
                   f"{mois_annee(der)}). Les flux sont ramenés à trois mois.")
    param = (id_pib, methode, tuple(choisies), tuple(agg[v] for v in choisies), tuple(modeles),
             n_fact, h_test, spec, len(donnees), base["id"])
    lancer = st.button("🚀 Lancer le Nowcast", type="primary", key="m3_calcul")
    zone = st.container()            # place fixe : les onglets ne sont pas réinitialisés
    if lancer:
        with zone:
            try:
                with st.spinner("Estimation des modèles…"):
                    pib_q, note = pib, ""
                    if methode:
                        pib_q = disaggregate_annual(pib_annuel, "Trimestrielle", hf_q, methode)
                        note = pib_q.attrs["methode"] + (
                            f" ({pib_q.attrs['note']})" if pib_q.attrs["note"] else "")
                    r = run_nowcast(pib_q, hf_q, modeles, h_test, n_fact, spec)
                erreurs, align = r.pop("_errors", []), r.pop("_align", {})
                repere = r.pop("_repere", None)
                if not r:
                    raise ValueError(" ".join(erreurs))
            except Exception as e:
                erreur_calcul(e, "Nowcast impossible")
                return pays if pays in nowcasts else None
            n = st.session_state["m3_n"] = st.session_state.get("m3_n", 0) + 1
            nowcasts[pays] = dict(
                pays=pays, pib=pib_q, modeles=r, erreurs=erreurs, param=param, version=n,
                repere=repere, specification=spec,
                hf=donnees[["Date"] + choisies], agregation={v: agg[v] for v in choisies},
                libelles=lib, pib_annuel=pib_annuel if methode else None, note=note,
                params={"Pays": nom_pays(pays), "Modèles": ", ".join(r),
                        "PIB expliqué en": SPECIFICATIONS[spec].split(" (")[0],
                        "Facteurs (PC)": n_fact, "Trimestres de validation": h_test,
                        "Repère : dernier GA prolongé, RMSE de validation": f"{repere['rmse']:.1f}",
                        "Période d'estimation": align.get("common_range", ""),
                        "Trimestrialisation du PIB": note or "PIB déjà trimestriel",
                        "Indicateurs": ", ".join(str(lib[v]) for v in choisies)})
            st.success("✅ Nowcast terminé.")
    if pays in nowcasts and nowcasts[pays]["param"] != param:
        zone.warning("⚠️ Le nowcast ci-dessous a été calculé avec d'autres données ou paramètres. "
                   "Relancez le calcul pour le mettre à jour.")
    return pays if pays in nowcasts else None


# ══════════════════════════════════════════════════════════════════════════
#  Résultats
# ══════════════════════════════════════════════════════════════════════════
def afficher(nc: dict) -> None:
    pays, modeles, pib = nc["pays"], nc["modeles"], nc["pib"].dropna()
    st.header(f"5. Résultats — {nom_pays(pays)}")
    for e in nc["erreurs"]:
        st.warning(f"Modèle non estimé — {e}")
    if nc["note"]:
        st.caption(f"PIB trimestrialisé : {nc['note']}.")
    best = meilleur_modele(modeles)
    dernier = pib.index[-1]
    prol = {m: serie_prolongee(pib, r["forecast"]) for m, r in modeles.items()}
    futurs = sorted({q for s in prol.values() for q in s.index if q > dernier})
    if futurs:
        s = prol[best]
        cols = st.columns(min(len(futurs), 6))
        for c, q in zip(cols, futurs):
            ga = (s.get(q, np.nan) / s.get(q - 4, np.nan) - 1) * 100
            c.metric(f"PIB {label_trimestre(q)}",
                     f"{s.get(q, np.nan):,.0f}".replace(",", " "),
                     f"{ga:+.1f} % sur un an".replace(".", ","))
        st.caption(f"Modèle {best}, à l'erreur de validation la plus faible."
                   + (" Les trimestres suivants sont dans l'onglet Tableau." if len(futurs) > 6
                      else ""))
        rmse, rep = modeles[best]["metrics"]["out_sample"]["rmse"], nc["repere"]["rmse"]
        if rmse >= rep:
            st.warning("Sur les trimestres de validation, aucun modèle ne fait mieux que le simple "
                       "prolongement du dernier glissement annuel connu (RMSE de "
                       f"{fr(rmse)} contre {fr(rep)}). À interpréter avec prudence.")
        ga = pd.DataFrame({m: (s / s.shift(4) - 1) * 100 for m, s in prol.items()}).loc[futurs]
        ecart = (ga.max(axis=1) - ga.min(axis=1)).max()
        if ecart > 5:
            st.warning(f"Les modèles s'écartent jusqu'à {fr(ecart)} points de glissement annuel : "
                       "l'estimation est fragile.")
    else:
        st.info("Aucun trimestre après le dernier PIB connu : seuls l'ajustement et la validation "
                "sont affichés.")
    t1, t2, t3, t4 = st.tabs(["Glissement annuel", "Niveaux", "Performance des modèles", "Tableau"])
    with t1:
        st.plotly_chart(chart_ga_nowcast(pib, modeles, "Glissement annuel du PIB, observé puis "
                                         f"estimé — {nom_pays(pays)}"), width="stretch",
                        key="m3_g_ga")
    with t2:
        st.plotly_chart(chart_nowcast(pib, modeles, f"PIB observé et estimations — {nom_pays(pays)}"),
                        width="stretch", key="m3_g_niv")
    with t3:
        st.dataframe(tableau_performance(modeles, nc["repere"]), width="stretch",
                     hide_index=True)
        st.caption(f"Modèle recommandé : **{best}**, au RMSE de validation le plus faible. "
                   "« Ajustement » : écart sur la période d'estimation. « Validation » : écart sur "
                   "des trimestres que le modèle n'a pas vus ; c'est la mesure à retenir. "
                   "« Repère » : dernier glissement annuel connu, simplement prolongé. Un modèle "
                   "n'est utile que s'il fait mieux.")
    with t4:
        idx = sorted(set().union(*(s.index for s in prol.values())))[-16:]
        t = pd.DataFrame({"PIB observé": pib.reindex(idx)})
        for m, s in prol.items():
            t[f"PIB — {m}"] = s.reindex(idx).where([q > dernier for q in idx])
        t["GA observé (%)"] = ((pib / pib.shift(4) - 1) * 100).reindex(idx)
        for m, s in prol.items():
            t[f"GA — {m} (%)"] = ((s / s.shift(4) - 1) * 100).reindex(idx).where(
                [q > dernier for q in idx])
        t.index = [label_trimestre(q) for q in idx]
        st.dataframe(t.iloc[::-1], width="stretch", column_config={"_index": "Trimestre"})
    st.header("6. Export")
    telecharger("📥 Télécharger le nowcast", f"Nowcast_{pays}_{datetime.now():%Y-%m-%d}.xlsx",
                lambda: ecrire_nowcast(nc), f"m3_{pays}", nc["version"])


def tableau_performance(modeles: dict, repere: dict) -> pd.DataFrame:
    lignes = []
    for m, r in modeles.items():
        a, v = r["metrics"]["in_sample"], r["metrics"]["out_sample"]
        lignes.append({"Modèle": m, "RMSE (validation)": v["rmse"], "MAE (validation)": v["mae"],
                       "MAPE % (validation)": v["mape"], "RMSE (ajustement)": a["rmse"],
                       "MAE (ajustement)": a["mae"], "MAPE % (ajustement)": a["mape"],
                       "Corrélation": r["correlation"]})
    lignes.append({"Modèle": "Repère", "RMSE (validation)": repere["rmse"],
                   "MAE (validation)": repere["mae"], "MAPE % (validation)": repere["mape"]})
    return pd.DataFrame(lignes).round(3)


st.title("🔮 Module 3 — Nowcast")
tous = st.session_state.setdefault("nowcast", {})
visibles = {p: n for p, n in tous.items() if p in pays_autorises()}
choisi = configurer(tous if len(visibles) == len(tous) else visibles)
if choisi:
    afficher(tous[choisi])

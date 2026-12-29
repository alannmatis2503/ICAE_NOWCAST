"""Module 2 — Prévisions univariées et désagrégation temporelle."""
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st

from config import du_pays, etiquette_pays
from core.forecast_engine import (
    NOMS_METHODES, arima_disponible, get_methods_for_frequency, meilleure_methode,
    run_all_forecasts)
from core.icae_engine import priors_effectifs
from core.periodes import label_trimestre, mois_annee
from io_utils.export_previsions import ecrire_previsions
from ui.charts import chart_previsions
from ui.components import erreur_calcul, telecharger
from ui.desagregation import page_desagregation
from ui.etat import charger_donnees, deposer, dossiers, excel_pays, premier_trimestre_prevu

PAS = {"Mensuelle": "MS", "Trimestrielle": "QS", "Annuelle": "YS"}
UNITE = {"Mensuelle": "mois", "Trimestrielle": "trimestres", "Annuelle": "années"}
ETIQUETTE = {"Mensuelle": mois_annee, "Trimestrielle": label_trimestre,
             "Annuelle": lambda d: str(pd.Timestamp(d).year)}


def nom_methode(m: str) -> str:
    return f"{m} — {NOMS_METHODES[m]}"


# ══════════════════════════════════════════════════════════════════════════
#  Paramètres et calcul
# ══════════════════════════════════════════════════════════════════════════
def configurer(runs: dict) -> dict | None:
    """Choix des données et des paramètres. Retourne la prévision à afficher, s'il y en a."""
    st.header("1. Fréquence et données")
    freq = st.radio("Fréquence des séries", list(PAS), horizontal=True, key="m2_freq")
    base = charger_donnees("m2", freq)
    if base is None:
        if not runs:
            st.info("Choisissez les données à prolonger.")
            return None
        st.info("Prévisions calculées pendant cette session. Chargez un fichier pour en lancer "
                "de nouvelles.")
        return runs[st.selectbox("Prévision", list(runs), index=len(runs) - 1,
                                 format_func=lambda i: runs[i]["titre"], key="m2_anciennes")]

    k, donnees, etq = f"{freq}_{base['id']}", base["donnees"], ETIQUETTE[freq]
    variables = [c for c in donnees.columns if c != "Date"]
    dates = donnees["Date"].tolist()
    qui = etiquette_pays(base["pays"]) if base["pays"] else base["nom"]
    st.success(f"**{qui}** : {len(variables)} variables, de {etq(dates[0])} à {etq(dates[-1])}.")
    with st.expander("Voir les données"):
        st.dataframe(donnees.assign(Date=[etq(d) for d in dates]), width="stretch",
                     hide_index=True)
    c1, c2 = st.columns(2)
    debut = c1.selectbox("Début de la période", dates, 0, format_func=etq, key=f"m2_debut_{k}")
    fin = c2.selectbox("Fin de la période", dates, len(dates) - 1, format_func=etq,
                       key=f"m2_fin_{k}")
    if debut >= fin:
        st.error("Le début de la période doit précéder la fin.")
        return None
    donnees = donnees[donnees["Date"].between(debut, fin)].reset_index(drop=True)

    st.header("2. Paramètres de prévision")
    c1, c2 = st.columns(2)
    u = UNITE[freq]
    with c1:
        horizon = st.slider(f"Horizon de prévision ({u})", 1,
                            {"Mensuelle": 24, "Trimestrielle": 12, "Annuelle": 5}[freq],
                            {"Mensuelle": 3, "Trimestrielle": 4, "Annuelle": 2}[freq],
                            key=f"m2_h_{freq}")
        fut = pd.date_range(donnees["Date"].iloc[-1], periods=horizon + 1, freq=PAS[freq])[1:]
        st.caption(f"Prévisions jusqu'à {etq(fut[-1])}.")
        bt = st.slider(f"Fenêtre de test ({u})", 2,
                       {"Mensuelle": 36, "Trimestrielle": 16, "Annuelle": 5}[freq],
                       {"Mensuelle": 12, "Trimestrielle": 8, "Annuelle": 3}[freq],
                       key=f"m2_bt_{freq}",
                       help="Chacune des dernières observations est prévue avec les seules données "
                            "qui la précèdent. L'erreur mesurée sert à choisir la méthode.")
    with c2:
        dispo = get_methods_for_frequency(freq)
        methodes = st.multiselect(
            "Méthodes de prévision", dispo, [m for m in dispo if m not in ("ARIMA", "ETS")],
            format_func=nom_methode, key=f"m2_meth_{freq}",
            help="ARIMA et ETS sont nettement plus longs à calculer.")
        if not arima_disponible():
            st.caption("ARIMA n'est pas proposé : le composant « pmdarima » n'est pas installé "
                       "sur ce poste.")
        options = ["Toutes les variables", "Choisir les variables"]
        actives = []
        if base["codification"] is not None:
            p = priors_effectifs(base["codification"])
            actives = [v for v in variables if p.get(v, 0) > 0]
            options.insert(0, "Variables actives de l'ICAE")
        choix = st.radio("Variables à prévoir", options, key=f"m2_vars_{k}")
        voulues = {"Variables actives de l'ICAE": actives}.get(choix, variables)
        if choix == "Choisir les variables":
            voulues = st.multiselect("Variables", variables, actives or variables[:5],
                                     format_func=base["libelles"].get, key=f"m2_sel_{k}")

    st.header("3. Calcul")
    if not methodes or not voulues:
        st.warning("Choisissez au moins une méthode et une variable.")
        return None
    param = (debut, fin, horizon, bt, tuple(methodes), tuple(voulues))
    lancer = st.button("🚀 Lancer les prévisions", type="primary", key="m2_calcul")
    zone = st.container()            # place fixe : les onglets ne sont pas réinitialisés
    if lancer:
        with zone:
            minimum = {"Mensuelle": 24, "Trimestrielle": 8, "Annuelle": 4}[freq]
            barre, res, courtes, erreurs = st.progress(0.0), {}, [], []
            for i, v in enumerate(voulues):
                barre.progress(i / len(voulues), f"{base['libelles'][v]}…")
                if donnees[v].notna().sum() < minimum:
                    courtes.append(base["libelles"][v])
                    continue
                res[v] = run_all_forecasts(donnees[v], horizon, methodes, bt, freq)
                erreurs += [f"{v}, {m} : {e}" for m, e in res[v]["erreurs"].items()]
            barre.empty()
            if not res:
                st.error(f"Aucune série n'a les {minimum} observations nécessaires.")
                return None
            n = st.session_state["m2_n"] = st.session_state.get("m2_n", 0) + 1
            runs[k] = dict(
                id=n, titre=f"{qui} — {freq.lower()}", base=base, donnees=donnees, resultats=res,
                dates_futures=fut, methodes=methodes, freq=freq, libelles=base["libelles"],
                pays=base["pays"], actives=actives, param=param, courtes=courtes, erreurs=erreurs,
                critere="MAPE", choix={}, corrections={})
            st.success(f"✅ {len(res)} variables prolongées jusqu'à {etq(fut[-1])}.")
    ctx = runs.get(k)
    if ctx:
        ctx["base"] = base               # réglages à jour, s'ils ont changé dans le Module 1
    if ctx and (ctx["param"] != param or not ctx["donnees"].equals(donnees)):
        zone.warning("⚠️ Les prévisions ci-dessous ont été calculées avec d'autres données ou paramètres. "
                   "Relancez le calcul pour les mettre à jour.")
    return ctx


# ══════════════════════════════════════════════════════════════════════════
#  Résultats
# ══════════════════════════════════════════════════════════════════════════
def _couleur_mape(v):
    if pd.isna(v):
        return "background-color:#f0f0f0"
    fond, texte = next((f, t) for seuil, f, t in (
        (5, "#d4edda", "#155724"), (10, "#fff3cd", "#6b5000"), (20, "#fde8d0", "#8a4100"),
        (np.inf, "#f8d7da", "#721c24")) if v < seuil)
    return f"background-color:{fond};color:{texte}"


def onglet_methodes(ctx: dict) -> dict:
    """Comparaison des méthodes et choix par variable. Retourne {variable: méthode}."""
    res, methodes, lib = ctx["resultats"], ctx["methodes"], ctx["libelles"]
    criteres = ["MAPE", "MAE", "RMSE"]
    crit = st.radio("Critère de comparaison", criteres, criteres.index(ctx["critere"]),
                    horizontal=True, key=f"m2_crit_{ctx['id']}",
                    help="MAPE : erreur moyenne en %. MAE et RMSE : erreurs dans l'unité de la "
                         "variable, à ne comparer que sur une même ligne.")
    if crit != ctx["critere"]:
        ctx.update(critere=crit, choix={})
    recommandee = {v: meilleure_methode(r["backtesting"], crit.lower()) for v, r in res.items()}
    t = pd.DataFrame({m: {lib[v]: r["backtesting"][m][crit.lower()] for v, r in res.items()}
                      for m in methodes}).loc[[lib[v] for v in res]]
    style = t.style.format("{:.2f}" if crit == "MAPE" else "{:,.2f}")
    if crit == "MAPE":
        style = style.map(_couleur_mape)
    else:
        style = style.highlight_min(axis=1, props="font-weight:bold;background-color:#d4edda")
    st.dataframe(style, width="stretch", column_config={"_index": "Variable"})
    if crit == "MAPE":
        st.caption("Vert : moins de 5 %. Jaune : 5 à 10 %. Orange : 10 à 20 %. Rouge : plus de "
                   "20 %. Gris : une valeur proche de zéro rend le pourcentage sans signification, "
                   "la recommandation se fait alors sur la MAE.")
    st.subheader("Méthode retenue par variable")
    st.caption("La méthode à l'erreur la plus faible est proposée. Vous pouvez la changer.")
    retenues, cols = {}, st.columns(3)
    for i, v in enumerate(res):
        possibles = [m for m in methodes if np.isfinite(res[v]["forecasts"][m]).all()]
        defaut = ctx["choix"].get(v, recommandee[v])
        with cols[i % 3]:
            retenues[v] = st.selectbox(
                lib[v], possibles, index=possibles.index(defaut) if defaut in possibles else None,
                format_func=lambda m, v=v: m + (" (recommandée)" if m == recommandee[v] else ""),
                key=f"m2_m_{ctx['id']}_{crit}_{v}", placeholder="Choisissez une méthode")
    for v, m in retenues.items():
        if v in ctx["choix"] and ctx["choix"][v] != m:
            ctx["corrections"].pop(v, None)      # la correction portait sur l'ancienne méthode
    ctx["choix"] = retenues
    return retenues


def _tableau_prevu(ctx: dict, retenues: dict) -> pd.DataFrame:
    """Valeurs calculées, à partir de la première période manquante d'une variable."""
    n = len(ctx["donnees"])
    recul = max(r["n_manquants"] for r in ctx["resultats"].values())
    dates = list(ctx["donnees"]["Date"].iloc[n - recul:]) + list(ctx["dates_futures"])
    t = pd.DataFrame({"Date": dates})
    for v, r in ctx["resultats"].items():
        m = retenues[v]
        prevu = (np.concatenate([r["complement"][m], r["forecasts"][m]]) if m
                 else np.full(r["n_manquants"] + len(ctx["dates_futures"]), np.nan))
        obs = ctx["donnees"][v].iloc[n - recul: n - r["n_manquants"]]
        t[v] = np.concatenate([obs.to_numpy(float), prevu])
    return t


def onglet_edition(ctx: dict, retenues: dict) -> pd.DataFrame:
    """Corrections manuelles. Retourne les valeurs finales (Date + variables)."""
    etq, lib = ETIQUETTE[ctx["freq"]], ctx["libelles"]
    calcul = _tableau_prevu(ctx, retenues)
    observe = pd.DataFrame({v: np.arange(len(calcul)) < len(calcul) - r["n_manquants"]
                            - len(ctx["dates_futures"]) for v, r in ctx["resultats"].items()})
    st.caption("Dernières valeurs observées, pour comparaison")
    fin = ctx["donnees"].tail(12)
    st.dataframe(fin.assign(Date=[etq(d) for d in fin["Date"]])[["Date", *ctx["resultats"]]],
                 width="stretch", hide_index=True)
    st.markdown("**Prévisions — cliquez sur une cellule pour la corriger**")
    cle = f"m2_edit_{ctx['id']}_{abs(hash(tuple(retenues.items())))}"
    if cle not in st.session_state or ctx.get("cle_edition") != cle:
        t = calcul.copy()
        for v, corr in ctx["corrections"].items():
            for i, x in corr.items():
                t.loc[i, v] = x
        ctx.update(depart=t.assign(Date=[etq(d) for d in t["Date"]]), cle_edition=cle)
    editee = st.data_editor(
        ctx["depart"], width="stretch", hide_index=True, num_rows="fixed", key=cle,
        disabled=["Date"],
        column_config={v: st.column_config.NumberColumn(v, help=lib[v], format="%.2f")
                       for v in ctx["resultats"]})
    finales, ignorees, ctx["corrections"] = calcul.copy(), [], {}
    for v in ctx["resultats"]:
        x = pd.to_numeric(editee[v], errors="coerce")
        change = ~(np.isclose(x, calcul[v], rtol=1e-9, atol=0) | (x.isna() & calcul[v].isna()))
        if (change & observe[v]).any():
            ignorees.append(v)
        change &= ~observe[v]
        finales.loc[change, v] = x[change]
        if change.any():
            ctx["corrections"][v] = x[change].to_dict()
    if ignorees:
        st.warning("Modification ignorée sur des valeurs observées : " + ", ".join(ignorees)
                   + ". Corrigez-les dans le classeur d'origine.")
    if ctx["corrections"]:
        st.info(f"{sum(map(len, ctx['corrections'].values()))} valeur(s) corrigée(s) à la main : "
                + ", ".join(ctx["corrections"]))
    return finales


def onglet_graphique(ctx: dict, retenues: dict) -> None:
    v = st.selectbox("Variable", list(ctx["resultats"]), format_func=ctx["libelles"].get,
                     key=f"m2_graph_{ctx['id']}")
    r, etq = ctx["resultats"][v], ETIQUETTE[ctx["freq"]]
    n, manq = len(ctx["donnees"]), r["n_manquants"]
    montre = {"Mensuelle": 36, "Trimestrielle": 16, "Annuelle": 12}[ctx["freq"]]
    hist = ctx["donnees"].iloc[max(0, n - manq - montre): n - manq]
    dates = list(ctx["donnees"]["Date"].iloc[n - manq:]) + list(ctx["dates_futures"])
    st.plotly_chart(chart_previsions(
        hist["Date"], hist[v], dates,
        {m: np.concatenate([r["complement"][m], r["forecasts"][m]]) for m in ctx["methodes"]},
        retenues[v], ctx["libelles"][v]), width="stretch", key="m2_g")
    if manq:
        st.caption(f"Cette variable s'arrête à {etq(hist['Date'].iloc[-1])} : les périodes "
                   "manquantes sont aussi prévues.")
    st.dataframe(pd.DataFrame([{"Méthode": nom_methode(m), **{
        c: r["backtesting"][m][c.lower()] for c in ("MAPE", "MAE", "RMSE")}}
        for m in ctx["methodes"]]), width="stretch", hide_index=True)


def valider(ctx: dict, finales: pd.DataFrame) -> None:
    """Prolonge les séries du pays et recalcule son ICAE."""
    base, donnees = ctx["base"], ctx["donnees"]
    etendu = pd.concat([donnees, pd.DataFrame({"Date": ctx["dates_futures"]})],
                       ignore_index=True)
    prevues = pd.DataFrame(False, index=etendu.index, columns=etendu.columns)
    debut = len(etendu) - len(finales)
    for v, r in ctx["resultats"].items():
        lignes = np.arange(len(donnees) - r["n_manquants"], len(etendu))
        etendu.loc[lignes, v] = finales[v].to_numpy()[lignes - debut]
        prevues.loc[lignes, v] = etendu.loc[lignes, v].notna()
    deposer(ctx["pays"], source=base["source"], nom=base["nom"],
            feuille_donnees=base["feuille_donnees"], donnees=etendu,
            codification=base["codification"], base_year=base["base_year"],
            sigma_mode=base["sigma_mode"], rolling_window=base["rolling_window"], prevues=prevues)


def afficher(ctx: dict) -> None:
    st.header(f"4. Résultats — {ctx['titre']}")
    if ctx["courtes"]:
        st.warning("Séries trop courtes, non prévues : " + ", ".join(ctx["courtes"]))
    if ctx["erreurs"]:
        with st.expander(f"⚠️ {len(ctx['erreurs'])} calcul(s) en échec"):
            st.write("\n".join(f"- {e}" for e in ctx["erreurs"]))
    t1, t2, t3 = st.tabs(["Comparaison et choix des méthodes", "Graphiques", "Correction manuelle"])
    with t1:
        retenues = onglet_methodes(ctx)
    with t2:
        onglet_graphique(ctx, retenues)
    with t3:
        finales = onglet_edition(ctx, retenues)
    sans = [v for v, m in retenues.items() if m is None]
    if sans:
        st.warning("Aucune méthode retenue pour : " + ", ".join(sans))

    st.header("5. Export des prévisions")
    version = (ctx["id"], tuple(retenues.items()), repr(ctx["corrections"]))
    telecharger("📥 Télécharger les prévisions",
                f"Previsions_{ctx['pays'] or 'series'}_{ctx['freq']}_{datetime.now():%Y-%m-%d}.xlsx",
                lambda: ecrire_previsions(ctx, retenues, finales), "m2_prev", version,
                type_="secondary")

    st.header("6. ICAE avec les séries prolongées")
    if ctx["base"]["codification"] is None or ctx["pays"] is None:
        st.info("Le recalcul de l'ICAE demande un classeur ICAE mensuel (feuilles Codification et "
                "Donnees_calcul).")
        return
    oubliees = [ctx["libelles"][v] for v in ctx["actives"] if v not in ctx["resultats"]]
    if oubliees:
        st.warning("Variables actives de l'ICAE non prolongées ; les mois prévus seraient calculés "
                   "sans elles : " + ", ".join(oubliees))
    if st.button("✅ Valider et recalculer l'ICAE", type="primary", key="m2_valider"):
        try:
            with st.spinner("Recalcul de l'ICAE…"):
                valider(ctx, finales)
            ctx["valide"] = version
        except Exception as e:
            erreur_calcul(e, "Recalcul impossible")
            return
    d = dossiers().get(ctx["pays"])
    if d is None or d["prevues"] is None or "valide" not in ctx:
        return
    if ctx["valide"] != version:
        st.warning("⚠️ Les prévisions ont changé depuis la dernière validation. Validez de nouveau.")
    tp = premier_trimestre_prevu(d)
    st.success(f"✅ ICAE {du_pays(ctx['pays'])} recalculé. Les Modules 1, 3, 4 et 5 utilisent "
               "maintenant les séries prolongées.")
    q = d["calcul"]["quarterly"].tail(6)
    st.dataframe(pd.DataFrame({
        "Trimestre": q["trimestre"], "ICAE": q["icae_trim"], "GA (%)": q["GA_Trim"],
        "GT (%)": q["GT_Trim"], "Mois": q["n"],
        "Nature": ["avec prévisions" if tp and t >= tp else "observé" for t in q["trimestre"]]}),
        width="stretch", hide_index=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        telecharger("📥 Télécharger l'ICAE recalculé",
                    f"ICAE_{ctx['pays']}_Series_Prolongees.xlsx", lambda: excel_pays(d),
                    f"m2_icae_{ctx['pays']}", d["version"])
    if c2.button("🔮 Aller au Nowcast", key="m2_vers_m3"):
        st.switch_page("ecrans/3_nowcast.py")
    if c3.button("📋 Aller aux rapports", key="m2_vers_m5"):
        st.switch_page("ecrans/5_rapports.py")


st.title("📈 Module 2 — Prévisions")
mode = st.radio("Mode", ["Prévision univariée", "Désagrégation temporelle"], horizontal=True,
                key="m2_mode")
if mode == "Désagrégation temporelle":
    page_desagregation()
else:
    contexte = configurer(st.session_state.setdefault("previsions", {}))
    if contexte:
        afficher(contexte)

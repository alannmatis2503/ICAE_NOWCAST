"""Module 1 — Calcul ICAE."""
import pandas as pd
import streamlit as st

from config import etiquette_pays, nom_pays
from core.icae_engine import message_ecartees, priors_effectifs
from core.periodes import mois_annee
from core.quarterly import contributions_sectorielles
from ui.charts import chart_contributions, chart_ga, chart_icae, nom_serie
from ui.components import erreur_calcul, telecharger
from ui.etat import (
    LIBELLES_SIGMA, choisir_classeur, choisir_dossier, choisir_mois, deposer, dossiers,
    empreinte, excel_pays, fixer_pays, libelles, lire, premier_trimestre_prevu)

st.title("📊 Module 1 — Calcul ICAE")
st.header("1. Données")
source, contenu, nom = choisir_classeur("m1")

if contenu is None and not dossiers():
    st.info("Chargez le classeur ICAE d'un pays pour commencer.")
    st.stop()

if contenu is not None:
    k = empreinte(contenu)
    feuille_d, feuille_c = "Donnees_calcul", "Codification"
    try:
        lu = lire(contenu, nom)
    except Exception as e:
        erreur_calcul(e, "Lecture impossible")
        st.stop()
    pays = fixer_pays(lu["pays"], f"m1_{k}")
    codif, donnees = lu["codification"], lu["donnees"]
    codes = codif["Code"].tolist()
    for a in lu["avertissements"]:
        st.warning(a)
    mois = donnees["Date"].tolist()
    st.success(f"**{etiquette_pays(pays)}** : {len(codes)} variables, de {mois_annee(mois[0])} "
               f"à {mois_annee(mois[-1])}.")

    # ── Paramètres ───────────────────────────────────────────────────────
    st.header("2. Paramètres")
    c1, c2 = st.columns(2)
    with c1:
        debut = choisir_mois("Début de la période", mois, 0, f"m1_debut_{k}")
    with c2:
        fin = choisir_mois("Fin de la période", mois, len(mois) - 1, f"m1_fin_{k}")
    if debut >= fin:
        st.error("Le début de la période doit précéder la fin.")
        st.stop()
    retenues = donnees[donnees["Date"].between(debut, fin)].reset_index(drop=True)

    c1, c2, c3 = st.columns(3)
    par_an = retenues["Date"].dt.year.value_counts()
    annees = sorted(int(a) for a in par_an[par_an == 12].index)
    if not annees:
        st.error("La période choisie ne contient aucune année complète : l'année de base ne "
                 "peut pas être fixée. Élargissez la période.")
        st.stop()
    with c1:
        base = lu["base_year"]
        base_year = st.selectbox(
            "Année de base", annees, key=f"m1_base_{k}",
            index=annees.index(base) if base in annees else len(annees) - 1,
            help="Années dont les douze mois sont dans la période choisie.")
        if base not in annees:
            st.warning(f"L'année de base du classeur ({base}) n'est pas couverte par la période.")
    with c2:
        sigma_mode = st.radio("Écart-type", list(LIBELLES_SIGMA), key=f"m1_sigma_{k}",
                              index=list(LIBELLES_SIGMA).index(lu["sigma_mode"]),
                              format_func=LIBELLES_SIGMA.get,
                              help="« Uniforme » : le poids d'une variable ne dépend que de son "
                                   "PRIOR. C'est le réglage du classeur de la Guinée équatoriale.")
    fenetre = 12
    with c3:
        if sigma_mode == "rolling":
            fenetre = st.slider("Fenêtre glissante (mois)", 6, 36, 12, key=f"m1_fenetre_{k}")

    # ── Variables ────────────────────────────────────────────────────────
    st.header("3. Variables et pondérations")
    st.caption("Le PRIOR et le statut sont modifiables. Une variable « Inactif » ou de PRIOR nul "
               "n'entre pas dans l'indice.")
    affichage = codif.assign(Statut=[
        "Inactif" if str(s).strip().lower().startswith("inact") else "Actif"
        for s in codif["Statut"]])
    editee = st.data_editor(
        affichage, width="stretch", hide_index=True, num_rows="fixed", key=f"m1_codif_{k}",
        disabled=[c for c in affichage.columns if c not in ("PRIOR", "Statut")],
        column_config={
            "PRIOR": st.column_config.NumberColumn("PRIOR", min_value=0.0, step=0.5),
            "Statut": st.column_config.SelectboxColumn("Statut", options=["Actif", "Inactif"],
                                                       required=True)})
    actives = priors_effectifs(editee)
    actives = actives[actives > 0].index.tolist()
    st.info(f"**{len(actives)} variables actives** sur {len(codes)}")
    dernieres = {v: retenues.loc[retenues[v].notna(), "Date"].max() for v in actives}
    dernieres = {v: d for v, d in dernieres.items() if pd.notna(d)}
    courtes = {v: d for v, d in dernieres.items() if d < max(dernieres.values())}
    if courtes:
        st.warning(
            "Ces variables actives s'arrêtent avant les autres ; les derniers mois sont calculés "
            "sans elles. Le **Module 2** peut les prolonger.\n\n"
            + "\n".join(f"- {v} : dernière donnée en {mois_annee(d)}" for v, d in courtes.items()))

    # ── Calcul ───────────────────────────────────────────────────────────
    st.header("4. Calcul")
    d = dossiers().get(pays)
    if d and d["prevues"] is not None and d["source"] == contenu:
        st.info("Ce pays contient des prévisions validées dans le Module 2. Un nouveau calcul ici "
                "repart des données du classeur, sans ces prévisions.")
    lancer = st.button("🚀 Lancer le calcul ICAE", type="primary", key="m1_calcul")
    zone = st.container()            # place fixe : les onglets ne sont pas réinitialisés
    if lancer:
        with zone:
            try:
                with st.spinner("Calcul en cours…"):
                    d = deposer(pays, source=contenu, nom=nom, feuille_donnees=feuille_d,
                                donnees=retenues, codification=editee, base_year=base_year,
                                sigma_mode=sigma_mode, rolling_window=fenetre)
                st.success("✅ Calcul terminé.")
            except Exception as e:
                erreur_calcul(e)
                st.stop()
    if d is None:
        st.stop()
    a_jour = (d["source"] == contenu and d["base_year"] == base_year
              and d["sigma_mode"] == sigma_mode and d["rolling_window"] == fenetre
              and d["codification"].equals(editee)
              and (d["prevues"] is not None or d["donnees"].equals(retenues)))
    if not a_jour:
        zone.warning("⚠️ Les résultats ci-dessous correspondent à un calcul antérieur : le fichier "
                   "ou les paramètres ont changé depuis. Relancez le calcul.")
else:
    st.info("Résultats calculés pendant cette session. Chargez un classeur pour un nouveau calcul.")
    d = choisir_dossier("m1")

# ── Résultats ─────────────────────────────────────────────────────────────
pays, res, q = d["pays"], d["calcul"]["results"], d["calcul"]["quarterly"]
v = d["version"]
st.header(f"5. Résultats — {nom_pays(pays)}")
dates = pd.DatetimeIndex(res["dates"])
if message_ecartees(res):
    st.warning(message_ecartees(res))
publies = [m for m, x in zip(dates, res["icae"]) if pd.notna(x)]
debut_prevu = None
if d["prevues"] is not None:
    lignes = d["prevues"][res["active_cols"]].any(axis=1).values
    debut_prevu = dates[lignes].min() if lignes.any() else None
    if debut_prevu is not None:
        st.info(f"Séries prolongées dans le Module 2 : à partir de {mois_annee(debut_prevu)}, "
                "l'indice repose en partie sur des prévisions.")

c1, c2 = st.columns(2)
with c1:
    a = choisir_mois("Afficher depuis", publies, 0, f"m1_aff_debut_{pays}_{v}")
with c2:
    b = choisir_mois("jusqu'à", publies, len(publies) - 1, f"m1_aff_fin_{pays}_{v}")
if a > b:
    st.error("Le début de l'affichage doit précéder la fin.")
    st.stop()
vus = (dates >= a) & (dates <= b)

complets = q[q["complet"] & q["GA_Trim"].notna()]
if len(complets):
    t = complets.iloc[-1]
    c1, c2, c3 = st.columns(3)
    c1.metric(f"ICAE — {t['trimestre']}", f"{t['icae_trim']:.1f}".replace(".", ","))
    c2.metric("Glissement annuel", f"{t['GA_Trim']:+.1f} %".replace(".", ","))
    c3.metric("Glissement trimestriel", f"{t['GT_Trim']:+.1f} %".replace(".", ","))

onglets = st.tabs(["Trimestriel", "ICAE mensuel", "GA mensuel", "Contributions mensuelles",
                   "Pondérations", "Données"])
with onglets[0]:
    trim_vus = (q["quarter"].dt.end_time >= a) & (q["quarter"].dt.start_time <= b)
    qv = q[trim_vus & q["GA_Trim"].notna()]
    if qv.empty:
        st.info("Le glissement annuel demande au moins cinq trimestres d'indice.")
    else:
        ct = d["calcul"]["contrib_trim"].loc[qv.index].drop(columns="trimestre")
        tp = premier_trimestre_prevu(d)
        noms = qv["trimestre"].tolist()
        st.plotly_chart(chart_contributions(
            noms, ct, qv["GA_Trim"], f"Contributions sectorielles au GA de l'ICAE — {nom_pays(pays)}",
            "GA de l'ICAE (%)", idx_prevu=noms.index(tp) if tp in noms else None, categorie=True),
            width="stretch", key="m1_g_trim")
        st.caption("La somme des contributions est égale au glissement annuel. Contribution d'un "
                   "secteur : variation sur un an de sa part dans le niveau de l'ICAE, rapportée à "
                   "l'ICAE du même trimestre de l'année précédente.")
    if not q["complet"].iloc[-1]:
        st.warning(f"{q['trimestre'].iloc[-1]} ne compte que {q['n'].iloc[-1]} mois : sa moyenne "
                   "est provisoire.")
    table = q[trim_vus].join(d["calcul"]["contrib_trim"].drop(columns="trimestre").rename(
        columns=lambda s: f"Contribution — {nom_serie(s)}"))
    st.dataframe(table.drop(columns=["quarter", "debut", "fin"]).set_index("trimestre").rename(
        columns={"icae_trim": "ICAE", "n": "Mois", "complet": "Complet", "GA_Trim": "GA (%)",
                 "GT_Trim": "GT (%)"}).iloc[::-1], width="stretch",
        column_config={"_index": "Trimestre"})
with onglets[1]:
    st.plotly_chart(chart_icae(dates[vus], {"ICAE": res["icae"][vus]},
                               f"ICAE — {nom_pays(pays)} (base 100 en {d['base_year']})",
                               debut_prevu), width="stretch", key="m1_g_icae")
with onglets[2]:
    st.plotly_chart(chart_ga(dates[vus], res["ga_monthly"][vus],
                             f"Glissement annuel de l'ICAE — {nom_pays(pays)}"),
                    width="stretch", key="m1_g_ga")
with onglets[3]:
    pts = contributions_sectorielles(res["points"], d["codification"], res["dates"])
    pts = pts.drop(columns="Date").div(res["icae"].shift(1), axis=0) * 100
    var = (res["icae"] / res["icae"].shift(1) - 1) * 100
    fig = chart_contributions(dates[vus], pts[vus], var[vus],
                              f"Contributions à la variation mensuelle — {nom_pays(pays)}",
                              "Variation mensuelle (%)")
    st.plotly_chart(fig, width="stretch", key="m1_g_mens")
with onglets[4]:
    pond = res["pond_finale"]
    if isinstance(pond, pd.DataFrame):
        st.caption("Écart-type glissant : les poids changent chaque mois. Dernier mois affiché.")
        pond = pond.dropna(how="all").iloc[-1]
    pond = (pond * 100).rename(libelles(d["codification"])).sort_values(ascending=False)
    st.dataframe(pond.rename("Poids (%)").to_frame(), width="stretch", column_config={
        "_index": "Variable",
        "Poids (%)": st.column_config.ProgressColumn(format="%.1f", min_value=0.0,
                                                     max_value=float(pond.max()))})
with onglets[5]:
    st.dataframe(pd.DataFrame({
        "Mois": dates.strftime("%Y-%m"), "ICAE": res["icae"], "GA (%)": res["ga_monthly"],
        "Indice avant rebasage": res["indice"], "Taux composite Σm": res["sum_m"]})[vus],
        width="stretch", hide_index=True)

# ── Export ────────────────────────────────────────────────────────────────
st.header("6. Export")
st.caption("Le classeur exporté reprend le fichier d'origine. Toutes les étapes du calcul y sont "
           "en formules : modifier une donnée dans Excel met les résultats à jour.")
telecharger("📥 Télécharger le classeur ICAE", f"ICAE_{pays}_Consolide_OUT.xlsx",
            lambda: excel_pays(d), f"m1_{pays}", v)

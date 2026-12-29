"""Module 4 — Agrégation CEMAC (ICAE et PIB Nowcast)."""

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from config import (
    ANNEE_BASE_CEMAC, CEMAC_TEMPLATE, COUNTRY_CODES, ENCRE, PIB_2014, PIB_REF_YEAR,
    etiquette_pays, nom_pays)
from core.cemac_engine import compute_icae_cemac, contributions_pays, quarterly_cemac
from core.icae_engine import calculer_pays, message_ecartees
from core.nowcast_engine import serie_prolongee
from core.periodes import label_trimestre, mois_annee
from io_utils.excel_reader import lire_pib_annuel, noms_feuilles
from io_utils.export_cemac import ecrire_classeur_cemac
from ui.acces import acces_cemac
from ui.charts import chart_contributions, chart_ga, chart_ga_pays, chart_icae, couleur_serie
from ui.components import erreur_calcul, telecharger
from ui.etat import choisir_mois, dossiers, empreinte, fichiers_du_dossier, icae_date, lire

if not acces_cemac():
    st.error("🔒 Votre compte n'a pas accès à l'agrégat CEMAC.")
    st.stop()


@st.cache_data(show_spinner=False, max_entries=16)
def icae_fichier(contenu: bytes, nom: str) -> tuple:
    """(pays, ICAE mensuel indexé par date, avertissements) avec les réglages du classeur."""
    lu = lire(contenu, nom)
    if lu["pays"] is None:
        raise ValueError("pays non reconnu, ni par le nom du fichier, ni par les codes")
    r = calculer_pays(lu["donnees"], lu["codification"], lu["base_year"], lu["sigma_mode"])
    r = r["results"]
    return lu["pays"], pd.Series(r["icae"].values, index=pd.DatetimeIndex(r["dates"])), \
        lu["avertissements"] + [m for m in [message_ecartees(r)] if m]


def rassembler() -> dict:
    """{pays: (ICAE mensuel, provenance)}"""
    source = st.radio("Source des ICAE", ["Dossier des classeurs ICAE", "Importer des fichiers",
                                          "Pays déjà calculés"], horizontal=True, key="m4_source")
    fichiers = []
    if source == "Importer des fichiers":
        charges = st.file_uploader("Classeurs ICAE des pays (.xlsx) — plusieurs fichiers à la fois",
                                   type=["xlsx"], accept_multiple_files=True, key="m4_upload")
        fichiers = [(f.name, f.getvalue()) for f in charges]
    elif source == "Dossier des classeurs ICAE":
        trouves = fichiers_du_dossier(COUNTRY_CODES)
        if not trouves:
            st.info("Aucun classeur trouvé dans le dossier. Importez les fichiers.")
        fichiers = [(n, p.read_bytes()) for n, p in
                    sorted(trouves.items(), key=lambda x: x[1].stat().st_mtime)]
    out, barre = {}, st.progress(0.0) if fichiers else None
    for i, (nom, contenu) in enumerate(fichiers):
        barre.progress(i / len(fichiers), f"Calcul de {nom}…")
        try:
            pays, serie, avert = icae_fichier(contenu, nom)
        except Exception as e:
            st.error(f"❌ {nom} : {e}")
            continue
        if pays in out:
            st.warning(f"Deux fichiers pour {nom_pays(pays)} : « {nom} » est utilisé, "
                       f"« {out[pays][1]} » est ignoré.")
        out[pays] = (serie, nom)
        for a in avert:
            st.warning(f"{nom} : {a}")
    if barre:
        barre.empty()
    session = dossiers()
    if source == "Pays déjà calculés" and not session:
        st.info("Aucun pays n'a encore été calculé dans le Module 1.")
    elif session and (source == "Pays déjà calculés" or st.toggle(
            "Remplacer par les résultats calculés pendant la session ("
            + ", ".join(session) + ")", True, key="m4_session",
            help="Pour utiliser les réglages et les prévisions des Modules 1 et 2.")):
        for p, d in session.items():
            out[p] = (icae_date(d), d["nom"] + (" (Module 2, avec prévisions)"
                                                if d["prevues"] is not None else " (Module 1)"))
    return {p: out[p] for p in COUNTRY_CODES if p in out}


# ── PIB Nowcast ───────────────────────────────────────────────────────────
def pib_nowcast() -> None:
    """Agrégation des nowcasts des pays. Ne dépend pas du calcul de l'ICAE CEMAC."""
    st.header("PIB Nowcast")
    nowcasts = {p: n for p, n in st.session_state.get("nowcast", {}).items() if p in COUNTRY_CODES}
    if not nowcasts:
        st.info("Lancez le **Module 3** pour un ou plusieurs pays : leurs nowcasts sont agrégés ici.")
        return
    communs = [x for x in ("Bridge", "U-MIDAS", "PC", "DFM")
               if all(x in n["modeles"] for n in nowcasts.values())]
    if not communs:
        st.warning("Aucun modèle n'a été estimé pour tous les pays.")
        return
    modele_nc = st.selectbox("Modèle", communs, key="m4_modele")
    prol = pd.DataFrame({p: serie_prolongee(n["pib"], n["modeles"][modele_nc]["forecast"])
                         for p, n in nowcasts.items()}).sort_index()
    dernier = {p: n["pib"].dropna().index[-1] for p, n in nowcasts.items()}
    absents = [nom_pays(p) for p in COUNTRY_CODES if p not in nowcasts]
    nom_total = "CEMAC" if not absents else "Total des pays disponibles"
    if absents:
        st.warning("Nowcast absent pour : " + ", ".join(absents) + ". Le total affiché ne porte que sur "
                   + ", ".join(nom_pays(p) for p in nowcasts) + ".")
    complet = prol.dropna()
    somme = complet.sum(axis=1)
    ga_tot = (somme / somme.shift(4) - 1) * 100
    ga_pays = (prol / prol.shift(4) - 1) * 100
    idx = ga_pays.dropna(how="all").index[-16:]
    fig = go.Figure()
    for p in prol:
        fig.add_trace(go.Scatter(x=[label_trimestre(i) for i in idx], y=ga_pays[p].reindex(idx),
                                 name=nom_pays(p), line=dict(color=couleur_serie(p), width=2)))
    fig.add_trace(go.Scatter(x=[label_trimestre(i) for i in idx], y=ga_tot.reindex(idx), name=nom_total,
                             line=dict(color=ENCRE, width=3), mode="lines+markers"))
    fig.update_layout(title=f"Glissement annuel du PIB, prolongé par le modèle {modele_nc}",
                      template="plotly_white", hovermode="x unified", yaxis_title="%",
                      legend=dict(orientation="h", y=-0.15))
    fig.update_xaxes(type="category")
    st.plotly_chart(fig, width="stretch", key="m4_g7")
    t = prol.reindex(idx).rename(columns=nom_pays)
    t[f"PIB — {nom_total}"] = somme.reindex(idx)
    t[f"GA — {nom_total} (%)"] = ga_tot.reindex(idx)
    t["Nature"] = ["observé" if all(i <= d for d in dernier.values()) else "estimé" if all(
        i > d for d in dernier.values()) else "en partie estimé" for i in idx]
    st.dataframe(t.set_axis([label_trimestre(i) for i in idx]).iloc[::-1], width="stretch",
                 column_config={"_index": "Trimestre"})
    st.caption("Le total est la somme des PIB trimestriels, sur les trimestres disponibles pour tous "
               "les pays affichés. Les PIB doivent être dans la même unité.")


def terminer() -> None:
    """Fin de page anticipée : la partie Nowcast reste affichée."""
    pib_nowcast()
    st.stop()


st.title("🌍 Module 4 — Agrégation CEMAC")
st.header("1. ICAE des pays")
icaes = rassembler()
if not icaes:
    terminer()
bornes = {p: (s.dropna().index[0], s.dropna().index[-1]) for p, (s, _) in icaes.items()}
st.dataframe(pd.DataFrame([{
    "Pays": etiquette_pays(p), "Source": icaes[p][1], "Début": mois_annee(a), "Fin": mois_annee(b),
    "Minimum": icaes[p][0].min(), "Maximum": icaes[p][0].max()} for p, (a, b) in bornes.items()]),
    width="stretch", hide_index=True)
hors = [nom_pays(p) for p, (s, _) in icaes.items()
        if s.loc["2015":].max() > 200 or s.loc["2015":].min() < 50]
if hors:
    st.warning("Valeurs hors de l'intervalle 50–200 depuis 2015 pour : " + ", ".join(hors)
               + ". Vérifiez les données sources ou l'année de base.")
manquants = [nom_pays(p) for p in COUNTRY_CODES if p not in icaes]
if manquants:
    st.warning("Pays manquants : " + ", ".join(manquants) + ". L'agrégat ne porterait pas sur "
               "l'ensemble de la CEMAC.")

# ── Paramètres ────────────────────────────────────────────────────────────
st.header("2. Paramètres")
cle_pays = "_".join(icaes)
inclus = st.multiselect("Pays inclus", list(icaes), list(icaes), format_func=etiquette_pays,
                        key=f"m4_inclus_{cle_pays}")
if not inclus:
    st.warning("Choisissez au moins un pays.")
    terminer()
debut_tot = min(bornes[p][0] for p in inclus)
fin_tot = max(bornes[p][1] for p in inclus)
debut_com = max(bornes[p][0] for p in inclus)
fin_com = min(bornes[p][1] for p in inclus)
if debut_com >= fin_com:
    st.error("Les pays choisis n'ont aucune période commune.")
    terminer()
mois = list(pd.date_range(debut_tot, fin_tot, freq="MS"))
c1, c2, c3 = st.columns(3)
k = f"{'_'.join(inclus)}_{debut_tot:%y%m}_{fin_tot:%y%m}_{debut_com:%y%m}_{fin_com:%y%m}"
with c1:
    debut = choisir_mois("Début", mois, mois.index(debut_com), f"m4_debut_{k}")
with c2:
    fin = choisir_mois("Fin", mois, mois.index(fin_com), f"m4_fin_{k}")
st.caption(f"Période couverte par tous les pays : {mois_annee(debut_com)} – {mois_annee(fin_com)}.")
if debut >= fin:
    st.error("Le début doit précéder la fin.")
    terminer()
if debut < debut_com or fin > fin_com:
    st.warning("Hors de la période commune, l'agrégat ne porte que sur les pays disponibles : les "
               "évolutions mêlent croissance et changement de composition.")
annees = [a for a in range(debut.year, fin.year + 1)
          if max(debut, debut_com) <= pd.Timestamp(a, 1, 1)
          and pd.Timestamp(a, 12, 1) <= min(fin, fin_com)]
if not annees:
    st.error("Aucune année complète commune à tous les pays dans cette période.")
    terminer()
with c3:
    base_year = st.selectbox(
        "Année de base commune", annees, key=f"m4_base_{debut:%y%m}_{fin:%y%m}_{k}",
        index=annees.index(ANNEE_BASE_CEMAC) if ANNEE_BASE_CEMAC in annees else len(annees) - 1,
        help="Chaque ICAE est ramené à 100 cette année-là avant d'être agrégé.")

st.subheader("Pondérations")
pib, annee_pib, cle_pib = dict(PIB_2014), PIB_REF_YEAR, "defaut"
with st.expander("📂 Utiliser les PIB d'un fichier"):
    st.caption("Tableau annuel : années en lignes et pays en colonnes, ou l'inverse. Les pays sont "
               "reconnus par leur code ou leur nom.")
    f = st.file_uploader("Fichier du PIB (.xlsx)", type=["xlsx"], key="m4_pib")
    if f:
        contenu = f.getvalue()
        try:
            feuilles = noms_feuilles(contenu)
            feuille = st.selectbox("Feuille", feuilles, key=f"m4_pib_f_{empreinte(contenu)}")
            t = lire_pib_annuel(contenu, feuille)
            for a in t.attrs["avertissements"]:
                st.warning(a)
            absents = [nom_pays(p) for p in inclus if p not in t.columns]
            if absents:
                raise ValueError("PIB absent pour : " + ", ".join(absents))
            ok = [int(a) for a in t.index[(t[inclus] > 0).all(axis=1)]]
            if not ok:
                raise ValueError("aucune année n'a de PIB pour tous les pays inclus")
            an = st.selectbox("Année des poids", ok[::-1], key=f"m4_pib_a_{empreinte(contenu)}",
                              index=ok[::-1].index(int(PIB_REF_YEAR))
                              if int(PIB_REF_YEAR) in ok else 0)
            pib = {p: float(t.loc[an].get(p, float("nan"))) for p in COUNTRY_CODES}
            annee_pib, cle_pib = str(an), f"{empreinte(contenu)}_{feuille}_{an}"
            st.success(f"✅ PIB {an} appliqués.")
        except ValueError as e:
            st.error(f"❌ {e}. Les poids par défaut sont conservés.")
col = f"PIB {annee_pib} (milliards FCFA)"
edite = st.data_editor(
    pd.DataFrame({"Code": inclus, "Pays": [nom_pays(p) for p in inclus],
                  col: [pib[p] for p in inclus]}),
    disabled=["Code", "Pays"], hide_index=True, width="stretch",
    key=f"m4_poids_{cle_pib}_{'_'.join(inclus)}",
    column_config={col: st.column_config.NumberColumn(col, min_value=0.0, format="%.2f")})
pib = {p: float(x) if pd.notna(x) else 0.0 for p, x in zip(edite["Code"], edite[col])}
total = sum(pib.values())
if total <= 0 or min(pib.values()) <= 0:
    st.error("Chaque pays inclus doit avoir un PIB positif.")
    terminer()
poids = {p: x / total for p, x in pib.items()}
st.caption("Poids : " + " · ".join(f"{nom_pays(p)} {100 * w:.1f} %".replace(".", ",")
                                   for p, w in poids.items()))

# ── Calcul ────────────────────────────────────────────────────────────────
st.header("3. Calcul")
param = (debut, fin, base_year, tuple(pib.items()), tuple(
    (p, icaes[p][1], round(float(icaes[p][0].sum()), 6)) for p in inclus))
lancer = st.button("🚀 Calculer l'ICAE CEMAC", type="primary", key="m4_calcul")
zone = st.container()            # place fixe : les onglets ne sont pas réinitialisés
if lancer:
    with zone:
        try:
            m = compute_icae_cemac({p: icaes[p][0].loc[debut:fin] for p in inclus}, poids, base_year)
            q = quarterly_cemac(m, poids)
            prevus = [d for d in (dossiers().get(p) for p in inclus if "Module 2" in icaes[p][1]) if d]
            prevu = min((d["donnees"]["Date"][d["prevues"][d["calcul"]["results"]["active_cols"]]
                                              .any(axis=1).values].min() for d in prevus), default=None)
            n = st.session_state["m4_n"] = st.session_state.get("m4_n", 0) + 1
            st.session_state["cemac"] = dict(
                mensuel=m, trimestriel=q, poids=poids, pib=pib, annee_pib=annee_pib,
                base_year=base_year,
                versions={p: d["version"] for p, d in dossiers().items()
                          if p in inclus and "(Module" in icaes[p][1]},
                sources={p: icaes[p][1] for p in inclus}, param=param, version=n,
                contrib_mens=contributions_pays(m, poids, 12), contrib_trim=contributions_pays(q, poids, 4),
                premier_prevu=label_trimestre(prevu) if pd.notna(prevu) else None)
            st.success("✅ ICAE CEMAC calculé.")
        except Exception as e:
            erreur_calcul(e)
            terminer()
if "cemac" not in st.session_state:
    terminer()
r = st.session_state["cemac"]
if r["param"] != param:
    zone.warning("⚠️ Les résultats ci-dessous correspondent à d'autres données ou paramètres. "
               "Relancez le calcul pour les mettre à jour.")

# ── Résultats ─────────────────────────────────────────────────────────────
m, q, pays = r["mensuel"], r["trimestriel"], list(r["poids"])
v = r["version"]
st.header("4. Résultats")
if len(pays) < len(COUNTRY_CODES):
    st.warning("Agrégat partiel : " + ", ".join(nom_pays(p) for p in pays) + ".")
c1, c2 = st.columns(2)
with c1:
    a = choisir_mois("Afficher depuis", list(m.index), 0, f"m4_aff_debut_{v}")
with c2:
    b = choisir_mois("jusqu'à", list(m.index), len(m) - 1, f"m4_aff_fin_{v}")
if a > b:
    st.error("Le début de l'affichage doit précéder la fin.")
    terminer()
mv = (m.index >= a) & (m.index <= b)
qv = (q["quarter"].dt.end_time >= a) & (q["quarter"].dt.start_time <= b)
ok = q[q["complet"] & q["GA_Trim"].notna()]
if len(ok):
    t = ok.iloc[-1]
    c1, c2, c3 = st.columns(3)
    c1.metric(f"ICAE CEMAC — {t['Trimestre']}", f"{t['ICAE_CEMAC']:.1f}".replace(".", ","))
    c2.metric("Glissement annuel", f"{t['GA_Trim']:+.1f} %".replace(".", ","))
    c3.metric("Glissement trimestriel", f"{t['GT_Trim']:+.1f} %".replace(".", ","))

qa = q[qv & q["GA_Trim"].notna()]
trims = qa["Trimestre"].tolist()
tabs = st.tabs(["Contributions trimestrielles", "GA trimestriel des pays", "ICAE trimestriel",
                "ICAE mensuel", "GA mensuel", "Contributions mensuelles", "Données"])
with tabs[0]:
    if qa.empty:
        st.info("Le glissement annuel demande au moins cinq trimestres.")
    else:
        pp = r["premier_prevu"]
        st.plotly_chart(chart_contributions(
            trims, r["contrib_trim"].loc[qa.index], qa["GA_Trim"],
            "Contributions des pays au GA de l'ICAE CEMAC", "GA de l'ICAE CEMAC (%)",
            idx_prevu=trims.index(pp) if pp in trims else None, categorie=True),
            width="stretch", key="m4_g1")
        st.caption("La somme des contributions est égale au glissement annuel de l'agrégat.")
        st.dataframe(r["contrib_trim"].loc[qa.index].rename(columns=nom_pays).assign(
            **{"GA CEMAC (%)": qa["GA_Trim"]}).set_axis(trims).iloc[::-1], width="stretch",
            column_config={"_index": "Trimestre"})
with tabs[1]:
    ga = (q[pays] / q[pays].shift(4) - 1) * 100
    if not qa.empty:
        st.plotly_chart(chart_ga_pays(trims, ga.loc[qa.index], qa["GA_Trim"],
                                      "Glissement annuel des ICAE"), width="stretch", key="m4_g2")
    st.dataframe(ga.loc[qa.index].rename(columns=nom_pays).assign(CEMAC=qa["GA_Trim"])
                 .set_axis(trims).iloc[::-1], width="stretch",
                 column_config={"_index": "Trimestre"})
with tabs[2]:
    vus = q[qv]
    st.plotly_chart(chart_icae(vus["Trimestre"], {"ICAE CEMAC": vus["ICAE_CEMAC"],
                                                  **{p: vus[p] for p in pays}},
                               f"ICAE trimestriel (base 100 en {r['base_year']})", categorie=True),
                    width="stretch", key="m4_g3")
    if not q["complet"].iloc[-1]:
        st.warning(f"{q['Trimestre'].iloc[-1]} est incomplet pour au moins un pays : valeur "
                   "provisoire.")
with tabs[3]:
    st.plotly_chart(chart_icae(m.index[mv], {"ICAE CEMAC": m["ICAE_CEMAC"][mv],
                                             **{p: m[p][mv] for p in pays}},
                               f"ICAE mensuel (base 100 en {r['base_year']})"), width="stretch",
                    key="m4_g4")
with tabs[4]:
    st.plotly_chart(chart_ga(m.index[mv], m["GA"][mv], "Glissement annuel de l'ICAE CEMAC"),
                    width="stretch", key="m4_g5")
with tabs[5]:
    st.plotly_chart(chart_contributions(m.index[mv], r["contrib_mens"][mv], m["GA"][mv],
                                        "Contributions des pays au GA mensuel",
                                        "GA de l'ICAE CEMAC (%)"), width="stretch", key="m4_g6")
with tabs[6]:
    st.dataframe(m[mv][["ICAE_CEMAC", "GA", "GT", *pays]].rename(
        columns={"ICAE_CEMAC": "ICAE CEMAC", "GA": "GA (%)", "GT": "GT (%)",
                 **{p: nom_pays(p) for p in pays}}).set_axis(
        m.index[mv].strftime("%Y-%m")).iloc[::-1], width="stretch",
        column_config={"_index": "Mois"})

# ── Export ────────────────────────────────────────────────────────────────
st.header("5. Export")
modele = CEMAC_TEMPLATE.read_bytes() if CEMAC_TEMPLATE.is_file() else None
telecharger("📥 Télécharger le classeur CEMAC", "ICAE_CEMAC_Consolide_OUT.xlsx",
            lambda: ecrire_classeur_cemac(m, q, r["pib"], r["annee_pib"], r["base_year"],
                                          r["sources"], modele), "m4", v)

pib_nowcast()

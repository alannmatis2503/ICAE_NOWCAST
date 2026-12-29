"""Module 5 — Notes Word (ICAE et Nowcast)."""
from datetime import datetime

import pandas as pd
import streamlit as st

from config import LOGO_PATH, du_pays, etiquette_pays, nom_pays
from core.controles import lire_nombre
from core.icae_engine import calculer_pays
from core.nowcast_engine import serie_prolongee
from core.periodes import label_trimestre, parse_trimestre
from core.redaction import fr, texte_evolution, texte_perspectives
from io_utils.excel_reader import detecter_pays, lire_feuille, noms_feuilles
from io_utils.export_pib import meilleur_modele
from io_utils.word_report import generate_note_icae, generate_note_nowcast
from ui.acces import acces_cemac, pays_autorises
from ui.charts import chart_contributions, chart_ga_nowcast
from ui.components import MIME_DOCX, telecharger
from ui.etat import dossiers, empreinte, fixer_pays, lire, premier_trimestre_prevu
from ui.figures_word import figure_contributions, figure_nowcast

figure_note = st.cache_data(show_spinner=False, max_entries=32)(figure_contributions)


# ══════════════════════════════════════════════════════════════════════════
#  Sources de la note ICAE : {entite, q, contrib, prevu, version}
# ══════════════════════════════════════════════════════════════════════════
def _de_calcul(pays, calcul, prevu, version) -> dict:
    return dict(entite=pays, q=calcul["quarterly"], prevu=prevu, version=version,
                contrib=calcul["contrib_trim"].drop(columns="trimestre"))


def depuis_session() -> dict | None:
    choix = {p: "pays" for p in dossiers()}
    if acces_cemac() and "cemac" in st.session_state:
        choix["CEMAC"] = "cemac"
    if not choix:
        st.info("Aucun résultat pour le moment. Calculez l'ICAE d'un pays dans le **Module 1**"
                + (" ou l'agrégat dans le **Module 4**" if acces_cemac() else "")
                + ", ou importez un fichier.")
        return None
    e = st.selectbox("Pays ou zone", list(choix), format_func=etiquette_pays, key="m5_entite")
    if e != "CEMAC":
        d = dossiers()[e]
        return _de_calcul(e, d["calcul"], premier_trimestre_prevu(d), f"s{d['version']}")
    r = st.session_state["cemac"]
    if len(r["poids"]) < 6:
        st.warning("Cet agrégat ne porte que sur : " + ", ".join(map(nom_pays, r["poids"])) + ".")
    if any(p in dossiers() and dossiers()[p]["version"] != v for p, v in r["versions"].items()):
        st.warning("⚠️ L'ICAE d'un pays a été recalculé depuis cet agrégat. Relancez le Module 4 pour "
                   "mettre la note à jour.")
    q = r["trimestriel"].rename(columns={"Trimestre": "trimestre", "ICAE_CEMAC": "icae_trim"})
    return dict(entite=e, q=q, contrib=r["contrib_trim"], prevu=r["premier_prevu"],
                version=f"c{r['version']}")


def _colonne(df, *motifs):
    return next((c for c in df.columns for m in motifs
                 if str(c).lower().strip().replace(" ", "_").startswith(m)), None)


def _table_trimestrielle(contenu: bytes) -> tuple:
    """(table trimestrielle, contributions ou None) d'un fichier libre."""
    feuilles = {f: lire_feuille(contenu, f) for f in noms_feuilles(contenu)}
    q = contrib = None
    for df in feuilles.values():
        ct, cga, cic = (_colonne(df, "trim"), _colonne(df, "ga"), _colonne(df, "icae"))
        if q is None and ct is not None and (cga is not None or cic is not None):
            t = pd.DataFrame({"p": [parse_trimestre(v) for v in df[ct]]})
            for nom, c in (("GA_Trim", cga), ("icae_trim", cic), ("GT_Trim", _colonne(df, "gt"))):
                if c is not None:
                    t[nom] = [lire_nombre(v) for v in df[c]]
            q = t.dropna(subset=["p"]).drop_duplicates("p").set_index("p").sort_index()
    if q is None:
        raise ValueError("aucune feuille ne contient une colonne « Trimestre » et une colonne "
                         "« GA_Trim » ou « ICAE_Trim »")
    if q.empty:
        raise ValueError("les trimestres ne sont pas reconnus (écritures acceptées : 2024T1, "
                         "2024-T1, T1 2024)")
    q = q.reindex(pd.period_range(q.index[0], q.index[-1], freq="Q"))
    if "icae_trim" in q:
        for col, k in (("GA_Trim", 4), ("GT_Trim", 1)):
            if col not in q:
                q[col] = (q["icae_trim"] / q["icae_trim"].shift(k) - 1) * 100
    for nom, df in feuilles.items():
        ct = _colonne(df, "trim")
        if "contrib" in nom.lower() and ct is not None:
            c = df.drop(columns=ct).map(lire_nombre).dropna(axis=1, how="all")
            c.index = [parse_trimestre(v) for v in df[ct]]
            contrib = c[~c.index.isna() & ~c.index.duplicated()].reindex(q.index)
            contrib = contrib.reset_index(drop=True)
            break
    q.insert(0, "trimestre", [label_trimestre(p) for p in q.index])
    q["complet"] = True
    return q.reset_index(drop=True), contrib


def depuis_fichier() -> dict | None:
    st.caption("Classeur ICAE d'un pays, y compris un classeur exporté par l'application ; ou "
               "tableau avec une colonne Trimestre (2024T1) et une colonne GA_Trim (%). "
               "ICAE_Trim, GT_Trim et une feuille Contributions sont facultatifs.")
    f = st.file_uploader("Fichier (.xlsx)", type=["xlsx"], key="m5_upload")
    if f is None:
        return None
    contenu = f.getvalue()
    k = empreinte(contenu)
    try:
        feuilles = noms_feuilles(contenu)
        if {"Codification", "Donnees_calcul"} <= set(feuilles):
            lu = lire(contenu, f.name)
            for a in lu["avertissements"]:
                st.warning(a)
            pays = fixer_pays(lu["pays"], f"m5_{k}")
            calcul = calculer_pays(lu["donnees"], lu["codification"], lu["base_year"],
                                   lu["sigma_mode"])
            return _de_calcul(pays, calcul, None, f"f{k}")
        q, contrib = _table_trimestrielle(contenu)
    except ValueError as e:
        st.error(f"❌ Lecture impossible : {e}")
        return None
    entites = pays_autorises() + ["CEMAC"] * acces_cemac()
    lu = "CEMAC" if "CEMAC" in f.name.upper() else detecter_pays(f.name)[0]
    e = st.selectbox("Pays ou zone du fichier", entites, key=f"m5_ent_{k}",
                     index=entites.index(lu) if lu in entites else None,
                     format_func=etiquette_pays, placeholder="Choisissez")
    if e is None:
        return None
    return dict(entite=e, q=q, contrib=contrib, prevu=None, version=f"f{k}")


# ══════════════════════════════════════════════════════════════════════════
#  Note ICAE
# ══════════════════════════════════════════════════════════════════════════
def zone(libelle: str, cle: str, defaut: str, hauteur=100) -> str:
    """Zone de texte dont la saisie est conservée quand on change de page."""
    memoire = st.session_state.setdefault("textes_notes", {})
    memoire[cle] = st.text_area(libelle, memoire.get(cle, defaut), height=hauteur, key=cle)
    return memoire[cle]


def section(s: dict, titre: str, texte: dict, i: int, prefixe: str) -> dict:
    """Graphique et textes d'une section. i : position du trimestre commenté."""
    st.header(titre)
    q, contrib = s["q"], s["contrib"]
    trims = q["trimestre"].tolist()
    gauche, droite = st.columns(2)
    with gauche:
        premiers = [t for t, g in zip(trims[:i + 1], q["GA_Trim"]) if pd.notna(g)]
        debut = st.selectbox("Le graphique commence au", premiers, max(0, len(premiers) - 8),
                             key=f"{prefixe}_debut")
        a = trims.index(debut)
        noms, ga = trims[a:i + 1], q["GA_Trim"].iloc[a:i + 1]
        c = contrib.iloc[a:i + 1].reset_index(drop=True) if contrib is not None else None
        k = noms.index(s["prevu"]) if s["prevu"] in noms else None
        parts = "pays" if s["entite"] == "CEMAC" else "secteurs"
        st.plotly_chart(chart_contributions(
            noms, c if c is not None else pd.DataFrame(), ga, "", "GA de l'ICAE (%)", idx_prevu=k,
            categorie=True, suffixe="perspectives"), width="stretch", key=f"{prefixe}_g")
        if c is None:
            st.caption("Le fichier ne contient pas de contributions : seul le glissement annuel est "
                       "tracé.")
        cols = [x for x in ("trimestre", "icae_trim", "GA_Trim", "GT_Trim") if x in q]
        st.dataframe(q.iloc[a:i + 1][cols].rename(columns={
            "trimestre": "Trimestre", "icae_trim": "ICAE", "GA_Trim": "GA (%)",
            "GT_Trim": "GT (%)"}).iloc[::-1], width="stretch", hide_index=True)
    with droite:
        accroche = zone("Accroche", f"{prefixe}_acc", texte["accroche"], 70)
        paras = [zone(f"Paragraphe {n}", f"{prefixe}_p{n}", p)
                 for n, p in enumerate(texte["paragraphes"], start=1)]
        paras.append(zone("Complément de l'analyste (facultatif)", f"{prefixe}_plus", "", 120))
    legende = f"Glissement annuel de l'ICAE {du_pays(s['entite'])}" + (
        f" et contributions des {parts}" if c is not None else "")
    return dict(accroche=accroche, paragraphes=paras, legende=legende,
                figure=(noms, c, ga.tolist(), k))


def note_icae() -> None:
    source = st.radio("Source des données", ["Résultats de l'application", "Importer un fichier"],
                      horizontal=True, key="m5_source")
    s = depuis_session() if source == "Résultats de l'application" else depuis_fichier()
    if s is None:
        return
    q = s["q"]
    trims = q["trimestre"].tolist()
    valides = [t for t, g, ok in zip(trims, q["GA_Trim"], q["complet"]) if pd.notna(g) and ok]
    partiels = [t for t, g, ok in zip(trims, q["GA_Trim"], q["complet"]) if pd.notna(g) and not ok]
    if not valides:
        st.error("Aucun trimestre complet n'a de glissement annuel : il faut au moins cinq "
                 "trimestres d'indice.")
        return
    if s["prevu"] in valides and valides.index(s["prevu"]) > 0:
        defaut = valides.index(s["prevu"]) - 1        # dernier trimestre entièrement observé
    else:
        defaut = max(0, len(valides) - 2) if s["prevu"] is None else len(valides) - 1
    st.subheader("Trimestres commentés")
    cle = f"m5_{s['entite']}_{s['version']}"
    c1, c2 = st.columns(2)
    recent = c1.selectbox("Évolution récente", valides, defaut, key=f"{cle}_recent")
    suivants = [t for t in valides + partiels if trims.index(t) > trims.index(recent)]
    sans = "Sans perspectives"
    persp = c2.selectbox("Perspectives", suivants + [sans], 0, key=f"{cle}_persp_{recent}")
    if partiels:
        st.caption("Trimestre incomplet, donc provisoire : " + ", ".join(partiels))
    if not suivants:
        st.info("Aucun trimestre n'est disponible après celui-ci. Prolongez les séries dans le "
                "**Module 2** pour écrire des perspectives.")
    i = trims.index(recent)
    if s["prevu"] and recent >= s["prevu"]:
        st.warning(f"⚠️ {recent} repose en partie sur des prévisions.")
    t1 = texte_evolution(s["entite"], q, s["contrib"], i)
    st.info(f"🎯 **Situation détectée** : {t1['libelle']} — GA de {fr(q['GA_Trim'].iloc[i])} % au "
            f"{recent}")
    ev = section(s, f"1. Évolution récente — {recent}", t1, i, f"{cle}_{recent}")
    pe = None
    if persp != sans:
        j = trims.index(persp)
        prevu = s["prevu"] is not None and persp >= s["prevu"]
        if not prevu and source == "Résultats de l'application":
            st.info(f"Les données de {persp} viennent du classeur, et non d'une prévision du "
                    "Module 2.")
        t2 = texte_perspectives(s["entite"], q, s["contrib"], i, j, prevu)
        pe = section({**s, "prevu": s["prevu"] or persp}, f"2. Perspectives — {persp}", t2, j,
                     f"{cle}_{recent}_{persp}")

    st.header("Document Word")
    st.caption("Relisez les textes : ils décrivent les chiffres, pas les causes. Le document "
               "contient les graphiques affichés ci-dessus.")

    def fabriquer():
        for x in filter(None, (ev, pe)):
            x["image"] = figure_note(*x["figure"])
        return generate_note_icae(s["entite"], recent, ev, pe, LOGO_PATH)

    telecharger("📥 Télécharger la Note ICAE (Word)", f"Note_ICAE_{s['entite']}_{recent}.docx",
                fabriquer, "m5_icae", (cle, repr(ev), repr(pe)), MIME_DOCX)


# ══════════════════════════════════════════════════════════════════════════
#  Note Nowcast
# ══════════════════════════════════════════════════════════════════════════
def note_nowcast() -> None:
    tous = {p: n for p, n in st.session_state.get("nowcast", {}).items() if p in pays_autorises()}
    if not tous:
        st.info("Aucun nowcast pour le moment. Lancez d'abord le **Module 3**.")
        return
    choisis = st.multiselect("Pays de la note", list(tous), list(tous), format_func=etiquette_pays,
                             key="m5_nc_pays_" + "_".join(tous))
    if not choisis:
        st.warning("Choisissez au moins un pays.")
        return
    tous = {p: tous[p] for p in choisis}
    perf, best = {}, {}
    for p, nc in tous.items():
        best[p] = meilleur_modele(nc["modeles"])
        perf[p] = pd.DataFrame([{
            "Modèle": m, "RMSE (validation)": r["metrics"]["out_sample"]["rmse"],
            "MAE (validation)": r["metrics"]["out_sample"]["mae"],
            "MAPE % (validation)": r["metrics"]["out_sample"]["mape"],
            "Corrélation": r["correlation"]} for m, r in nc["modeles"].items()])
        st.subheader(nom_pays(p))
        pib = nc["pib"].dropna()
        s = serie_prolongee(pib, nc["modeles"][best[p]]["forecast"])
        if s.index[-1] <= pib.index[-1]:
            st.warning("Aucun trimestre n'est estimé après le dernier PIB connu : la note ne "
                       "contiendra que l'évaluation des modèles.")
        st.plotly_chart(chart_ga_nowcast(pib, nc["modeles"], ""), width="stretch",
                        key=f"m5_nc_{p}")
        st.dataframe(perf[p].round(3), width="stretch", hide_index=True)
        st.caption(f"Modèle retenu dans la note : **{best[p]}** (RMSE de validation le plus faible).")
    telecharger("📥 Télécharger la Note Nowcast (Word)",
                f"Note_Nowcast_{datetime.now():%Y-%m-%d}.docx",
                lambda: generate_note_nowcast(
                    tous, {p: figure_nowcast(n["pib"], n["modeles"]) for p, n in tous.items()},
                    best, perf, LOGO_PATH), "m5_nowcast",
                tuple((p, n["version"]) for p, n in tous.items()), MIME_DOCX)


st.title("📋 Module 5 — Rapports")
genre = st.radio("Type de note", ["Note ICAE", "Note Nowcast"], horizontal=True, key="m5_type")
if genre == "Note ICAE":
    note_icae()
else:
    note_nowcast()

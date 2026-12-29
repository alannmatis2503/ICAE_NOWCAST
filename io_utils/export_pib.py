"""Exports du nowcast et de la désagrégation temporelle."""
from datetime import datetime

import numpy as np
import pandas as pd

from config import nom_pays
from core.periodes import label_trimestre
from io_utils.classeur import Classeur, FOND_PREVISION, L, POLICE_PREVISION, POLICE_SAISIE

F_NB, F_PCT = "#,##0.00", "0.00"
LIB_AGG = {"flow": "Flux (somme)", "mean": "Taux (moyenne)", "stock": "Stock (dernier)"}


def ecrire_nowcast(nc: dict) -> bytes:
    """Classeur du nowcast d'un pays.

    nc : {pays, pib (série trimestrielle), modeles {nom: résultat}, params,
          hf (Date + variables), agregation {var: type}, libelles, pib_annuel ou None}
    """
    modeles, pib = nc["modeles"], nc["pib"].dropna()
    noms = list(modeles)
    nm = len(noms)
    idx = pd.PeriodIndex(sorted(set(pib.index)
                                | set().union(*(set(modeles[m]["forecast"].index) for m in noms))),
                         freq="Q")
    dernier = pib.index[-1]
    cl = Classeur()

    # ── Résultats ──
    ws = cl.nouvelle("Resultats")
    cl.entetes(ws, 1, ["Trimestre", "PIB observé"] + noms
               + [f"PIB prolongé — {m}" for m in noms]
               + ["GA PIB observé (%)"] + [f"GA {m} (%)" for m in noms])
    c_pr, c_ga = 3 + nm, 3 + 2 * nm
    prol = {m: pib.reindex(idx).fillna(modeles[m]["forecast"].reindex(idx).where(idx > dernier))
            for m in noms}
    obs = pib.reindex(idx)
    for t, q in enumerate(idx):
        r = t + 2
        nowc = q > dernier
        deco = dict(police=POLICE_PREVISION, fond=FOND_PREVISION) if nowc else {}
        cl.val(ws, r, 1, label_trimestre(q), **deco)
        cl.val(ws, r, 2, obs.iat[t], F_NB)
        for j, m in enumerate(noms):
            cl.val(ws, r, 3 + j, modeles[m]["forecast"].reindex(idx).iat[t], F_NB, **deco)
            c = L(3 + j)
            cl.formule(ws, r, c_pr + j, f'IF(ISNUMBER($B{r}),$B{r},IF(ISNUMBER({c}{r}),{c}{r},""))',
                       prol[m].iat[t], F_NB, **deco)
        if t >= 4:
            cl.formule(ws, r, c_ga, f'IF(AND(ISNUMBER(B{r}),ISNUMBER(B{r - 4})),'
                       f'(B{r}/B{r - 4}-1)*100,"")', (obs.iat[t] / obs.iat[t - 4] - 1) * 100, F_PCT)
            for j, m in enumerate(noms):
                c = L(c_pr + j)
                cl.formule(ws, r, c_ga + 1 + j, f'IF(AND(ISNUMBER({c}{r}),ISNUMBER({c}{r - 4})),'
                           f'({c}{r}/{c}{r - 4}-1)*100,"")',
                           (prol[m].iat[t] / prol[m].iat[t - 4] - 1) * 100, F_PCT, **deco)
    for j in range(1, c_ga + nm + 1):
        ws.column_dimensions[L(j)].width = 12 if j == 1 else 17
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"
    lig = {q: t + 2 for t, q in enumerate(idx)}

    # ── Validation hors échantillon ──
    wv = cl.nouvelle("Validation")
    cl.entetes(wv, 1, ["Trimestre", "PIB observé"] + noms)
    qv = list(modeles[noms[0]]["validation"].index)
    for i, q in enumerate(qv):
        r = i + 2
        cl.val(wv, r, 1, label_trimestre(q))
        cl.formule(wv, r, 2, f"Resultats!B{lig[q]}", obs.loc[q], F_NB)
        for j, m in enumerate(noms):
            cl.val(wv, r, 3 + j, modeles[m]["validation"].loc[q], F_NB)
    for j in range(1, 3 + nm):
        wv.column_dimensions[L(j)].width = 17

    # ── Performance ──
    wp = cl.nouvelle("Performance")
    cl.entetes(wp, 1, ["Modèle", "RMSE (ajustement)", "MAE (ajustement)", "MAPE % (ajustement)",
                       "RMSE (validation)", "MAE (validation)", "MAPE % (validation)",
                       "Corrélation (ajustement)", "Recommandé"])
    for j, m in enumerate(noms):
        r, x = j + 2, modeles[m]
        f = x["forecast"].dropna()
        com = [q for q in f.index if q in pib.index]
        a, b = lig[com[0]], lig[com[-1]]
        cl.val(wp, r, 1, m)
        plages = [(f"Resultats!$B${a}:$B${b}", f"Resultats!${L(3 + j)}${a}:${L(3 + j)}${b}",
                   x["metrics"]["in_sample"], 2),
                  (f"Validation!$B$2:$B${len(qv) + 1}",
                   f"Validation!${L(3 + j)}$2:${L(3 + j)}${len(qv) + 1}",
                   x["metrics"]["out_sample"], 5)]
        for o, p, mes, c0 in plages:
            cl.formule(wp, r, c0, f"SQRT(SUMXMY2({o},{p})/COUNT({p}))", mes["rmse"], F_NB)
            cl.formule(wp, r, c0 + 1, f"SUMPRODUCT(ABS({o}-{p}))/COUNT({p})", mes["mae"], F_NB)
            if pd.notna(mes["mape"]):
                cl.formule(wp, r, c0 + 2, f"100*SUMPRODUCT(ABS(({o}-{p})/{o}))/COUNT({p})",
                           mes["mape"], F_PCT)
        cl.formule(wp, r, 8, f"CORREL({plages[0][0]},{plages[0][1]})", x["correlation"], "0.000")
        rm = f"$E$2:$E${nm + 1}"
        cl.formule(wp, r, 9, f'IF(E{r}=MIN({rm}),"Oui","")',
                   "Oui" if m == meilleur_modele(modeles) else "")
    for j in range(1, 10):
        wp.column_dimensions[L(j)].width = 20
    wp.row_dimensions[1].height = 32

    # ── PIB annuel et contrôle de la trimestrialisation ──
    if nc.get("pib_annuel") is not None:
        _controle_annuel(cl, "PIB_Annuel", {"PIB": nc["pib_annuel"]}, "Resultats", {"PIB": "B"},
                         idx, len(idx))

    # ── Indicateurs mensuels et trimestriels ──
    if nc.get("hf") is not None:
        _indicateurs(cl, nc)

    par = nc["params"]
    cl.notes("Notes_export", f"Nowcast du PIB — {nom_pays(nc['pays'])}", [
        ("Fichier produit le", f"{datetime.now():%d/%m/%Y %H:%M}, par l'application ICAE"),
        *[(str(k), str(v)) for k, v in par.items()], ("", ""),
        ("Fond orange", "Trimestres estimés, postérieurs au dernier PIB connu."),
        ("Valeurs sans formule", "Les estimations des modèles (Bridge, U-MIDAS, PC, DFM) sont "
         "copiées de l'application : elles reposent sur une analyse en composantes principales "
         "et une régression qu'Excel ne refait pas. Les PIB prolongés, les glissements annuels, "
         "les mesures d'erreur et les agrégations trimestrielles sont en formules."),
        ("Ajustement / validation", "Ajustement : écart sur la période d'estimation. Validation : "
         "les derniers trimestres sont retirés, puis estimés comme s'ils étaient inconnus. "
         "C'est la mesure à retenir pour comparer les modèles."),
        ("GA des modèles", "Calculé sur le PIB observé, prolongé par l'estimation du modèle."),
    ])
    return cl.octets()


def meilleur_modele(modeles: dict) -> str | None:
    """Modèle au plus faible RMSE de validation."""
    r = {m: x["metrics"]["out_sample"]["rmse"] for m, x in modeles.items()
         if pd.notna(x["metrics"]["out_sample"]["rmse"])}
    return min(r, key=r.get) if r else None


def _indicateurs(cl: Classeur, nc: dict) -> None:
    hf, agg, lib = nc["hf"].sort_values("Date").reset_index(drop=True), nc["agregation"], nc["libelles"]
    vars_ = [c for c in hf.columns if c != "Date"]
    wm, wq = cl.nouvelle("Indicateurs_mensuels"), cl.nouvelle("Indicateurs_trim")
    cl.entetes(wm, 1, ["Date"] + [lib.get(v, v) for v in vars_])
    cl.entetes(wq, 1, ["Trimestre"] + [lib.get(v, v) for v in vars_])
    cl.val(wq, 2, 1, "Agrégation")
    for j, v in enumerate(vars_):
        cl.val(wq, 2, 2 + j, LIB_AGG[agg.get(v, "mean")])
    for i in range(len(hf)):
        cl.val(wm, i + 2, 1, hf["Date"].iat[i], r"yyyy\-mm")
        for j, v in enumerate(vars_):
            cl.val(wm, i + 2, 2 + j, hf[v].iat[i], F_NB)
    trim = pd.to_datetime(hf["Date"]).dt.to_period("Q")
    for r, (q, g) in enumerate(hf.groupby(trim), start=3):
        cl.val(wq, r, 1, label_trimestre(q))
        a, b = g.index[0] + 2, g.index[-1] + 2
        for j, v in enumerate(vars_):
            c, x, t = L(2 + j), g[v].dropna(), agg.get(v, "mean")
            p = f"Indicateurs_mensuels!{c}{a}:{c}{b}"
            if t == "stock":
                f, val = f'IFERROR(INDEX({p},MATCH(10^300,{p},1),1),"")', x.iloc[-1] if len(x) else np.nan
            elif t == "flow":
                f, val = f'IFERROR(AVERAGE({p})*3,"")', x.mean() * 3
            else:
                f, val = f'IFERROR(AVERAGE({p}),"")', x.mean()
            cl.formule(wq, r, 2 + j, f, val, F_NB)
    for ws in (wm, wq):
        for j in range(1, len(vars_) + 2):
            ws.column_dimensions[L(j)].width = 12 if j == 1 else 18
        ws.row_dimensions[1].height = 45
    wm.freeze_panes, wq.freeze_panes = "B2", "B3"


def _controle_annuel(cl, nom, annuels: dict, feuille: str, cols: dict, idx, n: int) -> None:
    """Valeurs annuelles d'origine et écart avec la somme des sous-périodes."""
    ws = cl.nouvelle(nom)
    ent = ["Année"]
    for v in annuels:
        ent += [f"{v} — annuel", f"{v} — somme des sous-périodes", f"{v} — écart"]
    cl.entetes(ws, 1, ent)
    annees = sorted(set().union(*(set(int(a) for a in s.dropna().index) for s in annuels.values())))
    for r, a in enumerate(annees, start=2):
        cl.val(ws, r, 1, a, "0")
        pos = np.flatnonzero(idx.year == a)
        for j, (v, s) in enumerate(annuels.items()):
            c = 2 + 3 * j
            if a not in s.index or pd.isna(s.loc[a]):
                continue
            x = float(s.loc[a])
            cl.val(ws, r, c, x, F_NB, police=POLICE_SAISIE)
            if len(pos):
                k = cols[v]
                cl.formule(ws, r, c + 1, f"SUM({feuille}!{k}{pos[0] + 2}:{k}{pos[-1] + 2})", x, F_NB)
                cl.formule(ws, r, c + 2, f"ROUND({L(c + 1)}{r}-{L(c)}{r},4)", 0.0, F_NB)
    for j in range(1, len(ent) + 1):
        ws.column_dimensions[L(j)].width = 10 if j == 1 else 20
    ws.row_dimensions[1].height = 32


def ecrire_desagregation(series: dict, annuels: dict, freq: str) -> bytes:
    """Séries désagrégées et contrôle : la somme redonne la valeur annuelle."""
    idx = pd.PeriodIndex(sorted(set().union(*(set(s.index) for s in series.values()))),
                         freq="Q" if freq == "Trimestrielle" else "M")
    cl = Classeur()
    ws = cl.nouvelle("Desagregation")
    noms = list(series)
    cl.entetes(ws, 1, ["Période"] + noms)
    lig_an = {v: {int(a): r for r, a in enumerate(sorted(
        set().union(*(set(int(x) for x in s.dropna().index) for s in annuels.values()))), start=2)}
        for v in noms}
    s_an = 4 if freq == "Trimestrielle" else 12
    for t, p in enumerate(idx):
        cl.val(ws, t + 2, 1, label_trimestre(p) if s_an == 4 else f"{p.year}-{p.month:02d}")
        for j, v in enumerate(noms):
            x = series[v].get(p, np.nan)
            if pd.notna(x) and series[v].attrs["methode"].startswith("Répartition uniforme"):
                cl.formule(ws, t + 2, 2 + j, f"Controle!{L(2 + 3 * j)}{lig_an[v][p.year]}/{s_an}",
                           x, F_NB)
            else:
                cl.val(ws, t + 2, 2 + j, x, F_NB)
    ws.column_dimensions["A"].width = 12
    for j in range(2, len(noms) + 2):
        ws.column_dimensions[L(j)].width = 22
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"
    _controle_annuel(cl, "Controle", {v: annuels[v] for v in noms}, "Desagregation",
                     {v: L(2 + j) for j, v in enumerate(noms)}, idx, len(idx))
    cl.notes("Notes_export", "Désagrégation temporelle — notes sur ce fichier", [
        ("Fichier produit le", f"{datetime.now():%d/%m/%Y %H:%M}, par l'application ICAE"),
        ("Fréquence", freq), ("", ""),
        *[(v, series[v].attrs["methode"] + (f" ({series[v].attrs['note']})"
                                            if series[v].attrs["note"] else "")) for v in noms],
        ("Valeurs sans formule", "Chow-Lin, Ecotrim et Denton-Cholette résolvent un système "
         "matriciel : leurs résultats sont copiés. La feuille Controle vérifie par formule que "
         "la somme de chaque année redonne la valeur annuelle."),
    ])
    return cl.octets()

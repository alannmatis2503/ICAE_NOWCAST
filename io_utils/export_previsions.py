"""Export des prévisions univariées, en formules quand la méthode s'écrit en formule."""
from datetime import datetime

import numpy as np
import pandas as pd

from core.forecast_engine import FENETRE_TENDANCE, NOMS_METHODES
from core.periodes import label_trimestre
from io_utils.classeur import (
    Classeur, FOND_PREVISION, FOND_SAISIE, L, POLICE_PREVISION, POLICE_SAISIE)

F_NB = "#,##0.00"
SANS_FORMULE = ("ARIMA", "ETS")


def _etiquette(d, freq):
    d = pd.Timestamp(d)
    return {"Mensuelle": f"{d:%Y-%m}", "Trimestrielle": label_trimestre(d)}.get(freq, f"{d.year}")


def _formule_prevision(m: str, col: str, der: int, k: int, s: int, n_obs: int) -> str:
    """Formule Excel de la prévision à k périodes de la ligne `der` (Donnees_Completes)."""
    D = "Donnees_Completes!"
    if m.startswith("MM"):
        w = int(m[2:])
        return f"AVERAGE({D}${col}${der - w + 1}:${col}${der})"
    if m == "TL":
        w = min(FENETRE_TENDANCE.get(s, 24), n_obs)
        p = f"${der - w + 1}:${{c}}${der}"
        ys = f"{D}${col}" + p.format(c=col)
        xs = f"{D}$B" + p.format(c="B")
        return f"AVERAGE({ys})+SLOPE({ys},{xs})*({D}$B${der}+{k}-AVERAGE({xs}))"
    ref = f"{D}${col}${der - s + 1 + (k - 1) % s}"
    if m == "NS":
        return ref
    return f"{ref}*({D}${col}${der}/{D}${col}${der - s})^{(k - 1) // s + 1}"


def ecrire_previsions(ctx: dict, retenues: dict, valeurs: pd.DataFrame) -> bytes:
    """Classeur des prévisions.

    ctx : {donnees, resultats {var: run_all_forecasts}, dates_futures, methodes, freq,
           libelles {var: libellé}, pays}
    retenues : {var: méthode retenue ou None}
    valeurs : valeurs finales (Date + variables) pour les périodes futures et les
              périodes manquantes, corrections manuelles comprises
    """
    donnees, res, freq = ctx["donnees"], ctx["resultats"], ctx["freq"]
    methodes, lib = ctx["methodes"], ctx["libelles"]
    toutes = [c for c in donnees.columns if c != "Date"]
    prevues = [v for v in toutes if v in res]
    dates = list(pd.to_datetime(donnees["Date"])) + list(ctx["dates_futures"])
    n, h = len(donnees), len(ctx["dates_futures"])
    finales = valeurs.set_index("Date")
    col = {v: L(3 + j) for j, v in enumerate(toutes)}
    nm = len(methodes)

    cl = Classeur()
    wd, wp, wb, wt = (cl.nouvelle(x) for x in (
        "Donnees_Completes", "Previsions", "Backtesting", "Backtest_Detail"))

    # ── Previsions : une ligne par variable et par date ──
    cl.entetes(wp, 1, ["Variable", "Libellé", "Période"] + methodes
               + ["Méthode retenue", "Valeur calculée", "Correction manuelle", "Valeur retenue"])
    c_ret, c_calc, c_cor, c_fin = 4 + nm, 5 + nm, 6 + nm, 7 + nm
    lien, sans_formule, r = {}, set(), 2
    for v in prevues:
        x = res[v]
        serie = pd.to_numeric(donnees[v], errors="coerce").reset_index(drop=True)
        manq, s = x["n_manquants"], x["season"]
        i_der = n - 1 - manq
        n_obs = i_der - int(serie.first_valid_index()) + 1
        for k in range(1, manq + h + 1):
            i = i_der + k
            cl.val(wp, r, 1, v)
            cl.val(wp, r, 2, lib.get(v, v))
            cl.val(wp, r, 3, _etiquette(dates[i], freq))
            for j, m in enumerate(methodes):
                p = (x["complement"][m][k - 1] if k <= manq else x["forecasts"][m][k - 1 - manq])
                if pd.isna(p):
                    cl.val(wp, r, 4 + j, None)
                    continue
                # La formule n'est écrite que si sa fenêtre ne contient aucun vide
                # interpolé : sinon Excel ne retrouverait pas la même valeur.
                w = {"NS": s, "CS": s + 1, "TL": min(FENETRE_TENDANCE.get(s, 24), n_obs)}.get(
                    m, int(m[2:]) if m.startswith("MM") else 0)
                if m in SANS_FORMULE or serie.iloc[i_der - w + 1:i_der + 1].isna().any():
                    cl.val(wp, r, 4 + j, p, F_NB, police=POLICE_SAISIE)
                    sans_formule.add(m)
                else:
                    cl.formule(wp, r, 4 + j, _formule_prevision(m, col[v], i_der + 2, k, s, n_obs),
                               p, F_NB)
            m = retenues.get(v)
            cl.val(wp, r, c_ret, m, police=POLICE_SAISIE, fond=FOND_SAISIE)
            calc = np.nan
            if m:
                calc = x["complement"][m][k - 1] if k <= manq else x["forecasts"][m][k - 1 - manq]
            cl.formule(wp, r, c_calc, f'IFERROR(INDEX(D{r}:{L(3 + nm)}{r},1,MATCH({L(c_ret)}{r},'
                       f'$D$1:${L(3 + nm)}$1,0)),"")', calc, F_NB)
            fin = finales[v].get(dates[i], np.nan)
            corrige = pd.notna(fin) and (pd.isna(calc) or abs(fin - calc) > 1e-9 * max(1, abs(calc)))
            cl.val(wp, r, c_cor, fin if corrige else None, F_NB, police=POLICE_SAISIE,
                   fond=FOND_SAISIE)
            cl.formule(wp, r, c_fin, f"IF(ISNUMBER({L(c_cor)}{r}),{L(c_cor)}{r},{L(c_calc)}{r})",
                       fin, F_NB, police=POLICE_PREVISION, fond=FOND_PREVISION)
            lien[(v, i)] = (r, fin)
            r += 1
    for j, larg in enumerate([14, 42, 11] + [15] * nm + [16, 16, 18, 16], start=1):
        wp.column_dimensions[L(j)].width = larg
    wp.freeze_panes = "D2"

    # ── Donnees_Completes : historique, puis liens vers les prévisions ──
    cl.entetes(wd, 1, ["Période", "N°"] + [lib.get(v, v) for v in toutes])
    for i, d in enumerate(dates):
        cl.val(wd, i + 2, 1, _etiquette(d, freq))
        cl.val(wd, i + 2, 2, i + 1, "0")
        for j, v in enumerate(toutes):
            if (v, i) in lien:
                ligne, val = lien[(v, i)]
                cl.formule(wd, i + 2, 3 + j, f"Previsions!{L(c_fin)}{ligne}", val, F_NB,
                           police=POLICE_PREVISION, fond=FOND_PREVISION)
            elif i < n:
                cl.val(wd, i + 2, 3 + j, donnees[v].iat[i], F_NB)
    for j in range(1, len(toutes) + 3):
        wd.column_dimensions[L(j)].width = 11 if j < 3 else 18
    wd.row_dimensions[1].height = 45
    wd.freeze_panes = "C2"

    # ── Backtest_Detail : observé, prévu, erreurs ──
    cl.entetes(wt, 1, ["Variable", "Période", "Observé"] + [f"Prévu {m}" for m in methodes]
               + [f"Erreur abs. {m}" for m in methodes] + [f"Erreur rel. {m}" for m in methodes])
    r, blocs = 2, {}
    for v in prevues:
        x = res[v]
        nb = max((len(x["backtesting"][m]["observe"]) for m in methodes), default=0)
        if nb == 0:
            continue
        i_der = n - 1 - x["n_manquants"]
        blocs[v] = (r, r + nb - 1)
        for t in range(nb):
            i = i_der - nb + 1 + t
            cl.val(wt, r, 1, v)
            cl.val(wt, r, 2, _etiquette(dates[i], freq))
            brut = pd.to_numeric(donnees[v], errors="coerce").iat[i]
            obs = next(x["backtesting"][m]["observe"] for m in methodes
                       if len(x["backtesting"][m]["observe"]) == nb)[t]
            if pd.notna(brut):
                cl.formule(wt, r, 3, f"Donnees_Completes!{col[v]}{i + 2}", obs, F_NB)
            else:
                cl.val(wt, r, 3, obs, F_NB)         # mois manquant interpolé
            for j, m in enumerate(methodes):
                pv = x["backtesting"][m]["prevu"]
                p = pv[t - (nb - len(pv))] if t >= nb - len(pv) else np.nan
                cl.val(wt, r, 4 + j, p, F_NB)
                c = L(4 + j)
                cl.formule(wt, r, 4 + nm + j, f'IF(ISNUMBER({c}{r}),ABS($C{r}-{c}{r}),"")',
                           abs(obs - p), F_NB)
                cl.formule(wt, r, 4 + 2 * nm + j, f'IF(ISNUMBER({c}{r}),IFERROR(ABS(($C{r}-{c}{r})'
                           f'/$C{r}),""),"")', abs((obs - p) / obs) if obs else np.nan, "0.0%")
            r += 1
    for j in range(1, 4 + 3 * nm):
        wt.column_dimensions[L(j)].width = 15
    wt.row_dimensions[1].height = 30
    wt.freeze_panes = "D2"

    # ── Backtesting : MAPE, MAE, RMSE et recommandation ──
    crit = ["MAPE (%)", "MAE", "RMSE"]
    ent = ["Variable", "Libellé"] + [f"{c} — {m}" for c in crit for m in methodes] + [
        "Méthode recommandée", "Méthode retenue"]
    cl.entetes(wb, 1, ent)
    for j, m in enumerate(methodes * 3):           # codes seuls, pour la recherche
        cl.val(wb, 2, 3 + j, m)
    for r, v in enumerate(prevues, start=3):
        x = res[v]
        cl.val(wb, r, 1, v)
        cl.val(wb, r, 2, lib.get(v, v))
        for j, m in enumerate(methodes):
            bt = x["backtesting"][m]
            if v not in blocs or not np.isfinite(bt["mae"]):
                continue
            a, b = blocs[v]
            ea, er = L(4 + nm + j), L(4 + 2 * nm + j)
            ref_a = f"Backtest_Detail!{ea}{a}:{ea}{b}"
            if np.isfinite(bt["mape"]):
                cl.formule(wb, r, 3 + j, f"100*AVERAGE(Backtest_Detail!{er}{a}:{er}{b})",
                           bt["mape"], F_NB)
            else:
                cl.val(wb, r, 3 + j, "n. s.")
            cl.formule(wb, r, 3 + nm + j, f"AVERAGE({ref_a})", bt["mae"], F_NB)
            cl.formule(wb, r, 3 + 2 * nm + j, f"SQRT(SUMSQ({ref_a})/COUNT({ref_a}))",
                       bt["rmse"], F_NB)
        p1, p2 = f"{L(3)}{r}:{L(2 + nm)}{r}", f"{L(3 + nm)}{r}:{L(2 + 2 * nm)}{r}"
        tete = f"$C$2:${L(2 + nm)}$2"
        cl.formule(wb, r, 3 + 3 * nm, f'IF(COUNT({p1})>0,INDEX({tete},1,MATCH(MIN({p1}),{p1},0)),'
                   f'IF(COUNT({p2})>0,INDEX({tete},1,MATCH(MIN({p2}),{p2},0)),"Aucune"))',
                   x["best_method"] or "Aucune")
        cl.val(wb, r, 4 + 3 * nm, retenues.get(v))
    wb.column_dimensions["B"].width = 42
    for j in range(3, 5 + 3 * nm):
        wb.column_dimensions[L(j)].width = 14
    wb.row_dimensions[1].height = 45
    wb.freeze_panes = "C3"

    lignes = [
        ("Fichier produit le", f"{datetime.now():%d/%m/%Y %H:%M}, par l'application ICAE"),
        ("Fréquence", freq), ("Horizon", f"{h} période(s) après la dernière date du tableau"),
        ("", ""),
        ("Cellules modifiables", "Fond jaune de la feuille Previsions : la méthode retenue et la "
         "correction manuelle. Donnees_Completes se met à jour."),
        ("Fond orange", "Valeurs prévues. Une série qui s'arrête avant les autres est d'abord "
         "complétée jusqu'à la fin du tableau, puis prolongée."),
        ("Valeurs en bleu", "Résultats copiés de l'application, sans formule : ARIMA et ETS sont "
         "estimés par un algorithme qu'Excel ne peut pas reproduire. Il en va de même quand un "
         "mois manquant a été interpolé dans la fenêtre de calcul."),
        ("Backtest", "Chaque observation récente est prévue avec les seules données qui la "
         "précèdent. Les prévisions de ce test sont copiées ; les erreurs sont en formules."),
        ("n. s.", "MAPE non significatif : une observation est proche de zéro. La recommandation "
         "se fait alors sur la MAE."),
    ] + [(m, NOMS_METHODES[m]) for m in methodes]
    cl.notes("Notes_export", "Prévisions univariées — notes sur ce fichier", lignes)
    return cl.octets()

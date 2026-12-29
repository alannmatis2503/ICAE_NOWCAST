"""Export du classeur ICAE d'un pays, entièrement en formules Excel.

Le classeur d'origine est conservé (consignes, avis des experts, styles, feuilles
annexes). Les feuilles de calcul sont réécrites avec la même disposition :
Donnees_calcul → CALCUL_ICAE → Contrib → Contrib_GA → Resultats_Trim.
"""
from datetime import datetime

import numpy as np
import pandas as pd

from config import COUNTRY_NAMES
from core.icae_engine import SIGMA_FLOOR, fixed_sigma
from core.periodes import label_trimestre, lire_date
from core.quarterly import contributions_sectorielles
from openpyxl.utils import column_index_from_string as ord_col

from io_utils.classeur import (
    Classeur, FOND_PREVISION, L, POLICE_PREVISION, copier_style, derniere_ligne)

L0 = 16                 # ligne de CALCUL_ICAE du premier mois
F_DATE = r"yyyy\-mm"
F_TCS, F_IND, F_PCT = "0.000000", "0.0000", "0.00"
LIBELLES_SIGMA = {
    "fixed": "Fixe : 1/σ calculé sur l'année de base",
    "rolling": "Glissant : 1/σ calculé sur les {w} mois précédents",
    "uniform": "Uniforme : 1/σ = 1 pour toutes les variables (pondérations = PRIOR)",
}


def _maj_codification(cl: Classeur, codif: pd.DataFrame) -> tuple:
    """Reporte PRIOR et Statut. Retourne (ligne par code, colonne PRIOR, colonne Statut)."""
    ws = cl.wb["Codification"]
    col = {}
    for c in ws[1]:
        t = str(c.value or "").lower()
        for cle in ("code", "prior", "stat"):
            if cle in t:
                col.setdefault(cle, c.column)
    if "stat" not in col:
        col["stat"] = ws.max_column + 1
        cl.val(ws, 1, col["stat"], "Statut")
        copier_style(ws.cell(1, col["prior"]), ws.cell(1, col["stat"]))
    lignes = {}
    for i in range(2, derniere_ligne(ws, col["code"]) + 1):
        code = str(ws.cell(i, col["code"]).value or "").strip()
        if code:
            lignes[code] = i
    for r in codif.itertuples():
        i = lignes[r.Code]
        if ws.cell(i, col["prior"]).value != r.PRIOR:
            cl.val(ws, i, col["prior"], r.PRIOR)
        if ws.cell(i, col["stat"]).value != r.Statut:
            cl.val(ws, i, col["stat"], r.Statut)
    return lignes, L(col["prior"]), L(col["stat"])


def _maj_donnees(cl: Classeur, feuille: str, donnees: pd.DataFrame, codif: pd.DataFrame,
                 prevues: pd.DataFrame | None) -> tuple:
    """Ajoute les valeurs prévues. Retourne ({date: ligne}, {code: colonne})."""
    ws = cl.wb[feuille]
    entetes = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    cols = {}
    for r in codif.itertuples():
        cols[r.Code] = entetes.get(str(r.Label).strip(), entetes.get(r.Code))
    lignes = {}
    for i in range(2, derniere_ligne(ws) + 1):
        brut = ws.cell(i, 1).value
        d = lire_date(brut)
        if pd.notna(d):
            d = d.replace(day=1).normalize()
            lignes[d] = i
            if brut != d:                # date en texte ou en fin de mois : même date que l'application
                cl.val(ws, i, 1, d, F_DATE)
    derniere = max(lignes.values())
    for n, d in enumerate(donnees["Date"]):
        nouvelle = d not in lignes
        if nouvelle:
            derniere += 1
            lignes[d] = derniere
            c = cl.val(ws, derniere, 1, d)
            copier_style(ws.cell(derniere - 1, 1), c)
        for code, col in cols.items():
            est_prevue = prevues is not None and bool(prevues[code].iat[n])
            if est_prevue or nouvelle:
                c = cl.val(ws, lignes[d], col, donnees[code].iat[n])
                copier_style(ws.cell(lignes[d] - 1, col), c)
                if est_prevue:
                    c.fill, c.font = FOND_PREVISION, POLICE_PREVISION
            elif isinstance(ws.cell(lignes[d], col).value, str) and \
                    ws.cell(lignes[d], col).data_type != "f":
                # Nombre écrit en texte : converti, sinon Excel l'ignorerait
                cl.val(ws, lignes[d], col, donnees[code].iat[n])
    return lignes, cols


def _etendre_styles(ws, ligne_modele: int, ligne_debut: int, ligne_fin: int, n_col: int):
    """Donne aux lignes ajoutées la mise en forme de la ligne modèle."""
    for i in range(ligne_debut, ligne_fin + 1):
        for j in range(1, n_col + 1):
            copier_style(ws.cell(ligne_modele, j), ws.cell(i, j))


def _ordre_secteurs(cl: Classeur, noms: list) -> list:
    """Ordre des secteurs du classeur d'origine, sinon ordre d'apparition."""
    if "Resultats_Trim" in cl.wb.sheetnames:
        existants = [c.value for c in cl.wb["Resultats_Trim"][1]][6:]
        return ([s for s in existants if s in noms]
                + [s for s in noms if s not in existants])
    return noms


def ecrire_classeur_pays(source: bytes, calcul: dict, codification: pd.DataFrame,
                         donnees: pd.DataFrame, pays: str,
                         prevues: pd.DataFrame | None = None,
                         feuille_donnees: str = "Donnees_calcul") -> bytes:
    """Classeur complet du pays.

    calcul : sortie de core.icae_engine.calculer_pays
    donnees : données utilisées pour ce calcul (Date + codes)
    prevues : mêmes dimensions que donnees, vrai pour les valeurs prévues
    """
    res, q, ctrim = calcul["results"], calcul["quarterly"], calcul["contrib_trim"]
    codes = codification["Code"].tolist()
    nv, n = len(codes), len(donnees)
    dates = pd.to_datetime(donnees["Date"]).reset_index(drop=True)
    glissant = res["sigma_mode"] == "rolling"
    n_utile = res["n_utile"]
    base = 100.0 / float((res["icae"] / res["indice"]).median())   # moyenne de l'année de base
    debut = int(res["indice"].first_valid_index())                 # premier mois publié
    nom_icae = f"ICAE_{pays}"

    cl = Classeur(source)
    lig_codif, c_prior, c_stat = _maj_codification(cl, codification)
    lig_don, col_don = _maj_donnees(cl, feuille_donnees, donnees, codification, prevues)
    don = f"'{feuille_donnees}'" if not feuille_donnees.isidentifier() else feuille_donnees

    # ════════════════ CALCUL_ICAE ════════════════
    ws = cl.feuille("CALCUL_ICAE")
    fin = L0 + n - 1
    c_sm, c_ind, c_base, c_ic, c_ga, c_gt = range(nv + 3, nv + 9)
    a, z = "B", L(nv + 1)
    max_avant = derniere_ligne(ws)
    cl.effacer(ws, L0)
    if fin > max_avant and max_avant > L0 + 1:
        _etendre_styles(ws, max_avant - 1, max_avant + 1, fin, c_gt)
    for lig, texte in {1: "Inv_Ecart_Type", 2: "Pondération (a)", 9: "PRIOR MEDIAN (b)",
                       11: "(a × b)", 12: "Pondération finale", 15: "Date"}.items():
        if ws.cell(lig, 1).value is None:
            cl.val(ws, lig, 1, texte)
    b0, b1 = L0 + res["base_rows"][0], L0 + res["base_rows"][-1]
    tcs2 = res["tcs"][codes] / 100.0
    priors = res["priors"].reindex(codes).fillna(0.0)
    if not glissant:
        s = fixed_sigma(res["tcs"][codes], res["base_rows"]) / 100.0
        inv = (pd.Series(1.0, index=codes) if res["sigma_mode"] == "uniform"
               else (1.0 / s).fillna(0.0))
        pa = inv / inv.sum()
        pab = pa * priors
        pf = pab / pab.sum()
    for j, r in enumerate(codification.itertuples(), start=2):
        c, k = L(j), r.Code
        cl.formule(ws, 9, j, f'IF(LEFT(LOWER(Codification!${c_stat}${lig_codif[k]}),5)='
                   f'"inact",0,Codification!${c_prior}${lig_codif[k]})',
                   priors[k], None if ws.cell(9, j).has_style else "0.00")
        cl.val(ws, 14, j, k)
        cl.val(ws, 15, j, r.Label)
        if glissant:
            for lig in (1, 2, 11, 12):
                cl.val(ws, lig, j, None)
            continue
        plage = f"{c}${b0}:{c}${b1}"
        if res["sigma_mode"] == "uniform":
            f1 = "1"
        elif np.nan_to_num(tcs2[k].iloc[res["base_rows"]].std()) > 0 and inv[k] == 0:
            # σ nul aux arrondis près : poids nul, comme dans l'application
            f1 = f"IFERROR(IF(STDEV({plage})>{SIGMA_FLOOR / 100:.8f},1/STDEV({plage}),0),0)"
        else:
            f1 = f"IFERROR(1/STDEV({plage}),0)"
        cl.formule(ws, 1, j, f1, inv[k])
        cl.formule(ws, 2, j, f"IFERROR({c}1/SUM(${a}$1:${z}$1),0)", pa[k])
        cl.formule(ws, 11, j, f"{c}2*{c}9", pab[k])
        cl.formule(ws, 12, j, f"IFERROR({c}11/SUM(${a}$11:${z}$11),0)", pf[k])
    if glissant:
        cl.val(ws, 1, 2, "Écart-type glissant : voir la feuille Pond_glissantes")
    for col, code, lib in ((c_sm, None, "Σm"), (c_ind, None, "Indice"),
                           (c_base, None, f"Base {res['base_year']}"),
                           (c_ic, "ICAE", nom_icae), (c_ga, "GA (%)", "GA (%)"),
                           (c_gt, "GT (%)", "GT (%)")):
        if code and ws.cell(14, col).value is None:
            cl.val(ws, 14, col, code)
        cl.val(ws, 15, col, lib)

    sm2, ind = res["sum_m"] / 100.0, res["indice"] / 100.0
    ic, ga = res["icae"], res["ga_monthly"]
    S, I, B, C, G = L(c_sm), L(c_ind), L(c_base), L(c_ic), L(c_ga)
    cl.formule(ws, L0, 1, f"{don}!A{lig_don[dates[0]]}", dates[0], F_DATE)
    if glissant:
        brut = (1.0 / (res_sigma_glissant(res) / 100.0)).mul(res["priors"], axis=1)
        brut = brut.reindex(columns=codes).fillna(0.0)
        total = brut.sum(axis=1)
    for t in range(1, n):
        r = L0 + t
        ld, lp = lig_don[dates[t]], lig_don[dates[t - 1]]
        cl.formule(ws, r, 1, f"{don}!A{ld}", dates[t], F_DATE)
        for j, k in enumerate(codes, start=2):
            x, y = f"{don}!{L(col_don[k])}{ld}", f"{don}!{L(col_don[k])}{lp}"
            cl.formule(ws, r, j, f'IF(AND(ISNUMBER({x}),ISNUMBER({y})),'
                       f'IFERROR(2*({x}-{y})/({x}+{y}),""),"")', tcs2[k].iat[t], F_TCS)
        if t < debut or t >= n_utile:
            continue
        if glissant:
            f_sm = (f'IFERROR(SUMPRODUCT({a}{r}:{z}{r},Pond_glissantes!{a}{t + 1}:{z}{t + 1})'
                    f'/Pond_glissantes!{L(nv + 3)}{t + 1},0)')
        else:
            f_sm = f'IFERROR(SUMPRODUCT({a}{r}:{z}{r},${a}$12:${z}$12),"")'
        cl.formule(ws, r, c_sm, f_sm, sm2.iat[t], F_TCS)
        prec = "" if t == debut else f"{I}{r - 1}*"
        cl.formule(ws, r, c_ind, f'IFERROR({prec}(2+{S}{r})/(2-{S}{r}),"")', ind.iat[t], F_TCS)
        cl.formule(ws, r, c_base, f"AVERAGE({I}${b0}:{I}${b1})", base / 100.0, F_TCS)
        cl.formule(ws, r, c_ic, f'IFERROR(100*{I}{r}/{B}{r},"")', ic.iat[t], F_IND)
        if t - 12 >= debut:
            cl.formule(ws, r, c_ga, f'IFERROR(({C}{r}/{C}{r - 12}-1)*100,"")', ga.iat[t], F_PCT)
        if t - 14 >= debut:
            cl.formule(ws, r, c_gt, f'IFERROR(AVERAGE({G}{r - 2}:{G}{r}),"")',
                       ga.iloc[t - 2:t + 1].mean(), F_PCT)
    if prevues is not None:
        for t in np.flatnonzero(prevues[res["active_cols"]].any(axis=1).values):
            for j in [1, c_ic, c_ga]:
                ws.cell(L0 + t, j).fill = FOND_PREVISION

    if glissant:
        _feuille_glissante(cl, codes, brut, total, dates, res["rolling_window"], n)
    elif "Pond_glissantes" in cl.wb.sheetnames:
        del cl.wb["Pond_glissantes"]

    # ════════════════ Contrib : contributions à Σm ════════════════
    wc = cl.feuille("Contrib")
    max_avant = derniere_ligne(wc)
    m2 = (res["weights"]["m"] / 100.0).reindex(columns=codes)
    m2 = m2.where(m2.notna(), (tcs2 * 0.0).where(tcs2.notna()))   # inactives : 0
    if glissant:                          # mois sans aucun σ calculable : vide
        m2 = m2.where(total.gt(0), axis=0)
    sect_m = contributions_sectorielles(res["weights"]["m"], codification, dates)
    par_secteur = {}
    secteur = codification["Secteur"].fillna("").astype(str).str.strip().replace("", "Autre")
    for k, sct in zip(codes, secteur):
        par_secteur.setdefault(sct, []).append(k)
    secteurs = _ordre_secteurs(cl, list(par_secteur))
    ns, c_s = len(secteurs), nv + 3
    modele = [wc.cell(1, 1), wc.cell(1, nv + 1)]
    cl.effacer(wc, 1)
    if n > max_avant > 2:
        _etendre_styles(wc, max_avant - 1, max_avant + 1, n, c_s + ns - 1)
    cl.val(wc, 1, 1, "Date")
    for j, r in enumerate(codification.itertuples(), start=2):
        cl.val(wc, 1, j, r.Label)
    for s_, nom in enumerate(secteurs):
        copier_style(modele[1], cl.val(wc, 1, c_s + s_, nom))
    col_v = {k: L(j) for j, k in enumerate(codes, start=2)}
    for t in range(1, n):
        r, rc = t + 1, L0 + t
        cl.formule(wc, r, 1, f"CALCUL_ICAE!A{rc}", dates[t], F_DATE)
        for k in codes:
            c = col_v[k]
            poids = (f"Pond_glissantes!{c}{r}/Pond_glissantes!${L(nv + 3)}{r}" if glissant
                     else f"CALCUL_ICAE!{c}$12")
            f = f'IF(ISNUMBER(CALCUL_ICAE!{c}{rc}),{poids}*CALCUL_ICAE!{c}{rc},"")'
            cl.formule(wc, r, ord_col(c), f'IFERROR({f},"")' if glissant else f,
                       m2[k].iat[t], F_TCS)
        if t >= n_utile:
            continue
        for s_, nom in enumerate(secteurs):
            v = sect_m[nom].iat[t] / 100.0 if nom in sect_m else 0.0
            cl.formule(wc, r, c_s + s_,
                       "SUM(" + ",".join(f"{col_v[k]}{r}" for k in par_secteur[nom]) + ")",
                       0.0 if pd.isna(v) else v, F_TCS)

    # ════════════════ Contrib_GA : points d'indice et cumuls ════════════════
    wg = cl.nouvelle("Contrib_GA")
    c_p, c_c = 2, ns + 3
    cl.entetes(wg, 1, ["Date"] + [f"{s_} — points" for s_ in secteurs] + [None]
               + [f"{s_} — cumul" for s_ in secteurs] + [None, "Contrôle : cumul − ICAE"])
    pts = contributions_sectorielles(res["points"], codification, dates)
    cumul = {s_: 0.0 for s_ in secteurs}
    for t in range(debut, n_utile):
        r, rc = t + 1, L0 + t
        cl.formule(wg, r, 1, f"CALCUL_ICAE!A{rc}", dates[t], F_DATE)
        prec = (f"100/CALCUL_ICAE!${B}${rc}" if t == debut else f"CALCUL_ICAE!${C}{rc - 1}")
        for s_, nom in enumerate(secteurs):
            v = pts[nom].iat[t] if nom in pts else 0.0
            v = 0.0 if pd.isna(v) else v
            cumul[nom] += v
            cl.formule(wg, r, c_p + s_, f"Contrib!{L(c_s + s_)}{r}*"
                       f"(CALCUL_ICAE!${C}{rc}+{prec})/2", v, F_IND)
            cl.formule(wg, r, c_c + s_, (f"{L(c_p + s_)}{r}" if t == debut else
                       f"{L(c_c + s_)}{r - 1}+{L(c_p + s_)}{r}"), cumul[nom], F_IND)
        cl.formule(wg, r, c_c + ns + 1, f"ROUND(SUM({L(c_c)}{r}:{L(c_c + ns - 1)}{r})"
                   f"-(CALCUL_ICAE!${C}{rc}-100/CALCUL_ICAE!${B}${L0 + debut}),6)", 0.0, F_IND)
    for j in range(1, c_c + ns + 2):
        wg.column_dimensions[L(j)].width = 14 if j == 1 else 20
    wg.row_dimensions[1].height = 42
    wg.freeze_panes = "B2"

    # ════════════════ Resultats_Trim ════════════════
    wt = cl.feuille("Resultats_Trim")
    max_avant = derniere_ligne(wt)
    modele_ent = wt.cell(1, 7)
    cl.effacer(wt, 1)
    nq = len(q)
    if nq + 1 > max_avant > 2:
        _etendre_styles(wt, max_avant - 1, max_avant + 1, nq + 1, 6 + ns)
    c_k = 8 + ns                                    # première contribution au GA
    c_som, c_ec, c_cp = c_k + ns, c_k + ns + 1, c_k + ns + 2
    entetes = (["Trimestre", "Début", "Fin", f"{nom_icae}_Trim", "GA Trim (%)", "GT Trim (%)"]
               + secteurs + [None] + [f"Contribution au GA — {s_} (pts)" for s_ in secteurs]
               + ["Somme des contributions", "Écart au GA", "Trimestre complet"])
    for j, nom in enumerate(entetes, start=1):
        if nom:
            c = cl.val(wt, 1, j, nom)
            if j > 6:
                copier_style(modele_ent, c)
    ligne_mois = {d: L0 + t for t, d in enumerate(dates)}
    for i in range(nq):
        r, e = i + 2, q.iloc[i]
        cl.val(wt, r, 1, label_trimestre(e["quarter"]))
        if e["n"] == 0:
            continue
        r0, r1 = ligne_mois[e["debut"]], ligne_mois[e["fin"]]
        cl.formule(wt, r, 2, f"CALCUL_ICAE!A{r0}", e["debut"], F_DATE)
        cl.formule(wt, r, 3, f"CALCUL_ICAE!A{r1}", e["fin"], F_DATE)
        cl.formule(wt, r, 4, f"AVERAGE(CALCUL_ICAE!{C}{r0}:{C}{r1})", e["icae_trim"], F_PCT)
        for j, lag, nom in ((5, 4, "GA_Trim"), (6, 1, "GT_Trim")):
            if i >= lag:
                cl.formule(wt, r, j, f'IFERROR((D{r}/D{r - lag}-1)*100,"")', e[nom], F_PCT)
        k0, k1 = r0 - L0 + 1, r1 - L0 + 1           # lignes de Contrib et Contrib_GA
        for s_, nom in enumerate(secteurs):
            v = (sect_m[nom].iloc[k0 - 1:k1].fillna(0).mean() / 100.0) if nom in sect_m else 0.0
            c = L(c_s + s_)
            copier_style(wt.cell(r, 4), cl.formule(
                wt, r, 7 + s_, f"AVERAGE(Contrib!{c}{k0}:{c}{k1})", v))
            wt.cell(r, 7 + s_).number_format = F_TCS
        if i >= 4 and q["n"].iat[i - 4]:
            a0 = ligne_mois[q["debut"].iat[i - 4]] - L0 + 1
            a1 = ligne_mois[q["fin"].iat[i - 4]] - L0 + 1
            for s_, nom in enumerate(secteurs):
                c = L(c_c + s_)
                v = ctrim[nom].iat[i] if nom in ctrim else 0.0
                cl.formule(wt, r, c_k + s_, f"100*(AVERAGE(Contrib_GA!{c}{k0}:{c}{k1})-"
                           f"AVERAGE(Contrib_GA!{c}{a0}:{c}{a1}))/$D{r - 4}",
                           0.0 if pd.isna(v) else v, F_PCT)
            cl.formule(wt, r, c_som, f"SUM({L(c_k)}{r}:{L(c_som - 1)}{r})", e["GA_Trim"], F_PCT)
            cl.formule(wt, r, c_ec, f"ROUND({L(c_som)}{r}-E{r},6)", 0.0, F_PCT)
        cl.formule(wt, r, c_cp, f'IF(COUNT(CALCUL_ICAE!{C}{r0}:{C}{r1})=3,"Oui","Non")',
                   "Oui" if e["complet"] else "Non")
    for j in range(c_k, c_cp + 1):
        wt.column_dimensions[L(j)].width = 20

    # ════════════════ Consignes et notes ════════════════
    if "Consignes" in cl.wb.sheetnames:
        w = cl.wb["Consignes"]
        maj = {"variables actives": int((priors > 0).sum()),
               "année de base": int(res["base_year"]),
               "lignes base": f"{b0}:{b1}",
               "première date": f"{dates[0]:%Y-%m-%d}",
               "dernière date": f"{dates[n - 1]:%Y-%m-%d}"}
        for i in range(1, derniere_ligne(w) + 1):
            t = str(w.cell(i, 1).value or "").strip().lower()
            for cle, v in maj.items():
                if t.startswith(cle):
                    cl.val(w, i, 2, v)
    _notes(cl, pays, res, dates, prevues, codification)
    return cl.octets()


def res_sigma_glissant(res: dict) -> pd.DataFrame:
    """σ glissant par variable active (échelle 200), tel qu'utilisé par le calcul."""
    return 1.0 / res["weights"]["omega"].replace(0, np.nan)


def _feuille_glissante(cl, codes, brut, total, dates, w, n):
    """PRIOR / σ des w mois précédents (au moins 4 observations), par mois."""
    ws = cl.nouvelle("Pond_glissantes")
    nv = len(codes)
    cl.entetes(ws, 1, ["Date"] + codes + [None, "Total"])
    for t in range(1, n):
        r, rc = t + 1, L0 + t
        cl.formule(ws, r, 1, f"CALCUL_ICAE!A{rc}", dates[t], F_DATE)
        for j, k in enumerate(codes, start=2):
            c = L(j)
            if t < 2:
                cl.val(ws, r, j, 0)
                continue
            plage = f"CALCUL_ICAE!{c}{max(rc - w, L0 + 1)}:{c}{rc - 1}"
            cl.formule(ws, r, j, f"IF(COUNT({plage})>=4,IFERROR(CALCUL_ICAE!{c}$9/"
                       f"STDEV({plage}),0),0)", brut[k].iat[t], F_IND)
        cl.formule(ws, r, nv + 3, f"SUM(B{r}:{L(nv + 1)}{r})", total.iat[t], F_IND)
    ws.freeze_panes = "B2"


def _notes(cl, pays, res, dates, prevues, codif):
    lignes = [
        ("Pays", f"{COUNTRY_NAMES.get(pays, pays)} ({pays})"),
        ("Fichier produit le", f"{datetime.now():%d/%m/%Y %H:%M}, par l'application ICAE"),
        ("Période de calcul", f"{dates.iloc[0]:%Y-%m} à {dates.iloc[-1]:%Y-%m}"),
        ("Année de base", int(res["base_year"])),
        ("Écart-type", LIBELLES_SIGMA[res["sigma_mode"]].format(w=res["rolling_window"])),
        ("", ""),
        ("Cellules modifiables", "Codification (PRIOR, Statut) et Donnees_calcul. Toutes les "
         "autres feuilles se recalculent : elles ne contiennent que des formules."),
        ("PRIOR", "La ligne 9 de CALCUL_ICAE reprend la colonne PRIOR de la feuille "
         "Codification ; une variable au statut « Inactif » compte pour 0."),
        ("Cellules vides", "Un taux de croissance n'est calculé que si le mois et le mois "
         "précédent sont renseignés. Une cellule vide n'est pas lue comme un zéro."),
        ("Contrib", "Contribution de chaque variable au taux composite Σm."),
        ("Contrib_GA", "Points d'indice : contribution à Σm × moyenne de l'ICAE du mois et du "
         "mois précédent. Leur somme est exactement la variation mensuelle de l'ICAE. "
         "Le cumul donne la part de chaque secteur dans le niveau de l'ICAE."),
        ("Contribution au GA", "Feuille Resultats_Trim : moyenne trimestrielle du cumul, moins "
         "celle du même trimestre de l'année précédente, rapportée à l'ICAE trimestriel "
         "de l'année précédente. La somme des secteurs est égale au GA ; la colonne "
         "« Écart au GA » le vérifie."),
        ("GT (%) de CALCUL_ICAE", "Formule du classeur d'origine conservée : moyenne sur trois "
         "mois du GA mensuel, et non un glissement trimestriel. Le glissement "
         "trimestriel se lit dans Resultats_Trim."),
    ]
    if prevues is not None and prevues[codif["Code"].tolist()].any().any():
        lignes.insert(6, ("Valeurs prévues", "Cellules sur fond orange dans Donnees_calcul "
                          f"({int(prevues[codif['Code'].tolist()].sum().sum())} valeurs)"))
    cl.notes("Notes_export", f"ICAE {COUNTRY_NAMES.get(pays, pays)} — notes sur ce fichier", lignes)

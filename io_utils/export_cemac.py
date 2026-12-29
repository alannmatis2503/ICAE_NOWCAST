"""Export du classeur CEMAC, en formules, avec la disposition du classeur de référence."""
from datetime import datetime

import numpy as np
import pandas as pd

from config import COUNTRY_CODES, COUNTRY_NAMES
from core.cemac_engine import contributions_pays
from io_utils.classeur import (
    Classeur, L, POLICE_NOTE, POLICE_SAISIE, POLICE_TITRE, copier_style)

F_DATE, F_IND, F_PCT, F_POIDS = r"yyyy\-mm", "0.00", "0.00", "0.0000"
N = len(COUNTRY_CODES)
AN_BASE = "'AnnéeBase'!$B$3"


def _poids_dispo(ligne: int, cols: list) -> str:
    """Somme des poids des pays dont la cellule de la ligne contient un nombre."""
    return "+".join(f"IF(ISNUMBER({c}{ligne}),Poids_PIB!$C${4 + i},0)"
                    for i, c in enumerate(cols))


def _formule_cemac(ligne: int, cols: list) -> str:
    num = "+".join(f"IF(ISNUMBER({c}{ligne}),{c}{ligne}*Poids_PIB!$C${4 + i},0)"
                   for i, c in enumerate(cols))
    return f'IFERROR(({num})/({_poids_dispo(ligne, cols)}),"")'


def _poids_eff(df: pd.DataFrame, codes: list, poids: dict) -> pd.DataFrame:
    w = df[codes].notna().astype(float).mul(pd.Series({c: poids[c] for c in codes}), axis=1)
    return w.div(w.sum(axis=1).replace(0, np.nan), axis=0)


def _contributions(cl, nom, titre, premiere_col, df, codes, poids, source, col_reb, col_tot,
                   lag, etiquettes, fmt_etiq):
    """Feuille de contributions : indices, poids, contributions au GT puis au GA."""
    ws = cl.feuille(nom)
    dernier = ws.max_row
    modeles = {j: ws.cell(5, j) for j in range(1, 30)}
    cl.effacer(ws, 4)
    if ws.cell(1, 1).value is None:
        cl.val(ws, 1, 1, titre, police=POLICE_TITRE)
        for j, t in ((2, "ICAE rebasé par pays"), (8, "Poids PIB"),
                     (15, "Contribution au glissement " + ("mensuel" if lag == 12 else "trimestriel")),
                     (23, "Contribution au glissement annuel")):
            cl.val(ws, 2, j, t, police=POLICE_TITRE)
    noms = [COUNTRY_NAMES[c] for c in COUNTRY_CODES]
    cl.entetes(ws, 3, [premiere_col] + noms + noms + [None] + noms + ["GT de l'ICAE CEMAC (pts)"]
               + [None] + noms + ["GA de l'ICAE CEMAC (pts)"])
    pe = _poids_eff(df, codes, poids)
    cgt, cga = contributions_pays(df, poids, 1), contributions_pays(df, poids, lag)
    l0 = 4
    for t in range(len(df)):
        r = l0 + t
        rs = r + source[1]                             # ligne correspondante de la source
        if isinstance(etiquettes, str):
            cl.formule(ws, r, 1, f"{source[0]}!{etiquettes}{rs}", df.index[t], fmt_etiq)
        else:
            cl.val(ws, r, 1, etiquettes[t])
        sel = [L(2 + i) for i in range(N)]
        for i, c in enumerate(COUNTRY_CODES):
            a = L(2 + i)
            v = df[c].iat[t] if c in codes else np.nan
            cl.formule(ws, r, 2 + i, f"{source[0]}!{col_reb[i]}{rs}", v, F_IND)
            cl.formule(ws, r, 8 + i, f'IFERROR(IF(ISNUMBER({a}{r}),Poids_PIB!$C${4 + i}/'
                       f'({_poids_dispo(r, sel)}),0),0)',
                       pe[c].iat[t] if c in codes and pd.notna(pe[c].iat[t]) else 0.0, F_POIDS)
        for col0, k, src in ((15, 1, cgt), (23, lag, cga)):
            if t < k:
                continue
            for i, c in enumerate(COUNTRY_CODES):
                a, w = L(2 + i), L(8 + i)
                v = src[c].iat[t] if c in codes else 0.0
                cl.formule(ws, r, col0 + i,
                           f'IFERROR(100*(IF(ISNUMBER({a}{r}),{w}{r}*{a}{r},0)'
                           f'-IF(ISNUMBER({a}{r - k}),{w}{r - k}*{a}{r - k},0))/'
                           f'{source[0]}!${col_tot}{rs - k},"")', v, F_PCT)
            tot = 100 * (df["ICAE_CEMAC"].iat[t] / df["ICAE_CEMAC"].iat[t - k] - 1)
            cl.formule(ws, r, col0 + N, f"SUM({L(col0)}{r}:{L(col0 + N - 1)}{r})",
                       0.0 if pd.isna(tot) else tot, F_PCT)
    if l0 + len(df) - 1 > dernier > 5:
        for r in range(dernier + 1, l0 + len(df)):
            for j, m in modeles.items():
                f = ws.cell(r, j).number_format
                copier_style(m, ws.cell(r, j))
                ws.cell(r, j).number_format = f
    ws.freeze_panes = "B4"
    return ws


def _graphique(ws, n: int, titre: str) -> None:
    """Contributions empilées et GA, sur la feuille elle-même (données liées)."""
    from openpyxl.chart import BarChart, LineChart, Reference
    ws._charts = []
    debut = max(8, 4 + n - 20)
    fin = 3 + n
    if fin <= debut:
        return
    cats = Reference(ws, min_col=1, min_row=debut, max_row=fin)
    b = BarChart()
    b.type, b.grouping, b.overlap = "col", "stacked", 100
    couleurs = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]
    from openpyxl.chart import Series
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import StrRef
    for i in range(N):
        s = Series(Reference(ws, min_col=23 + i, min_row=debut, max_row=fin))
        s.tx = SeriesLabel(strRef=StrRef(f"'{ws.title}'!${L(23 + i)}$3"))
        s.graphicalProperties.solidFill = couleurs[i]
        b.series.append(s)
    b.set_categories(cats)
    li = LineChart()
    s = Series(Reference(ws, min_col=23 + N, min_row=debut, max_row=fin))
    s.tx = SeriesLabel(strRef=StrRef(f"'{ws.title}'!${L(23 + N)}$3"))
    s.graphicalProperties.line.solidFill = "C00000"
    s.graphicalProperties.line.width = 28000
    li.series.append(s)
    b += li
    b.title, b.height, b.width = titre, 10, 24
    b.y_axis.title = "Points de pourcentage"
    b.legend.position = "b"
    b.roundedCorners = False
    b.legend.overlay = b.title.overlay = b.y_axis.title.overlay = False
    b.x_axis.delete = b.y_axis.delete = False
    b.x_axis.tickLblPos = "low"
    ws.add_chart(b, "AE3")


def ecrire_classeur_cemac(mensuel: pd.DataFrame, trimestriel: pd.DataFrame, pib: dict,
                          annee_pib: str, base_year: int, sources: dict = None,
                          modele: bytes | None = None) -> bytes:
    """Classeur CEMAC complet.

    mensuel, trimestriel : sorties de core.cemac_engine
    pib : PIB en niveau par pays (0 pour un pays exclu de l'agrégat)
    sources : {code: nom du classeur utilisé}
    modele : classeur de référence dont la mise en forme est reprise
    """
    codes = [c for c in COUNTRY_CODES if c in mensuel.columns]
    pib = {c: float(pib.get(c, 0.0)) if c in codes else 0.0 for c in COUNTRY_CODES}
    total = sum(pib.values())
    poids = {c: v / total for c, v in pib.items()}
    noms = [COUNTRY_NAMES[c] for c in COUNTRY_CODES]
    cl = Classeur(modele)

    # ── Poids ──
    ws = cl.feuille("Poids_PIB")
    cl.effacer(ws, 1)
    cl.val(ws, 1, 1, f"Pondérations CEMAC — PIB {annee_pib} (milliards FCFA)", police=POLICE_TITRE)
    cl.entetes(ws, 3, ["Code", "Pays", f"PIB {annee_pib}", "Poids", "Fichier source"])
    for i, c in enumerate(COUNTRY_CODES):
        r = 4 + i
        cl.val(ws, r, 1, c)
        cl.val(ws, r, 2, noms[i])
        cl.val(ws, r, 3, pib[c], "#,##0.00", police=POLICE_SAISIE)
        cl.formule(ws, r, 4, f"C{r}/SUM($C$4:$C$9)", poids[c], "0.00%")
        cl.val(ws, r, 5, (sources or {}).get(c) if c in codes else "Pays non inclus")
    cl.val(ws, 10, 2, "Total")
    cl.formule(ws, 10, 3, "SUM(C4:C9)", total, "#,##0.00")
    cl.formule(ws, 10, 4, "SUM(D4:D9)", 1.0, "0.00%")
    for col, l in zip("ABCDE", (8, 28, 16, 12, 38)):
        ws.column_dimensions[col].width = l

    # ── Année de base ──
    ws = cl.feuille("AnnéeBase")
    if ws.cell(1, 1).value is None:
        cl.val(ws, 1, 1, "Année de base (paramétrable)", police=POLICE_TITRE)
        cl.val(ws, 3, 1, "Année")
        cl.val(ws, 5, 1, "Modifiez B3 pour changer l'année de base du rebasage")
    cl.val(ws, 3, 2, int(base_year), police=POLICE_SAISIE)

    # ── ICAE_Pays (mensuel) ──
    ws = cl.feuille("ICAE_Pays")
    n, l0 = len(mensuel), 5
    fin, avant = l0 + n - 1, ws.max_row
    modeles = {j: ws.cell(6, j) for j in range(1, 18)}
    cl.effacer(ws, l0)
    if ws.cell(1, 1).value is None:
        cl.val(ws, 1, 1, "ICAE CEMAC — Indicateur Composite de l'Activité Économique",
               police=POLICE_TITRE)
        cl.val(ws, 2, 1, "Approche : rebasage par pays puis agrégation pondérée", police=POLICE_NOTE)
        cl.val(ws, 3, 3, "ICAE brut")
        cl.val(ws, 3, 9, "ICAE rebasé (base = AnnéeBase!B3)")
    cl.entetes(ws, 4, ["Date", "Mois"] + [f"{x} (brut)" for x in noms]
               + [f"{x} (rebasé)" for x in noms] + ["ICAE CEMAC", "GA (%)", "GT (%)"])
    plage_d = f"$A${l0}:$A${fin}"
    for t, (d, e) in enumerate(mensuel.iterrows()):
        r = l0 + t
        cl.val(ws, r, 1, d, F_DATE)
        cl.formule(ws, r, 2, f"MONTH(A{r})", d.month, "0")
        for i, c in enumerate(COUNTRY_CODES):
            b = L(3 + i)
            cl.val(ws, r, 3 + i, e[f"{c}_brut"] if c in codes else None, F_IND)
            cl.formule(ws, r, 9 + i, f'IF(ISNUMBER({b}{r}),IFERROR(100*{b}{r}/AVERAGEIFS('
                       f'{b}${l0}:{b}${fin},{plage_d},">="&DATE({AN_BASE},1,1),'
                       f'{plage_d},"<="&DATE({AN_BASE},12,31)),""),"")',
                       e[c] if c in codes else np.nan, F_IND)
        cl.formule(ws, r, 15, _formule_cemac(r, [L(9 + i) for i in range(N)]),
                   e["ICAE_CEMAC"], F_IND)
        if t >= 12:
            cl.formule(ws, r, 16, f'IFERROR((O{r}/O{r - 12}-1)*100,"")', e["GA"], F_PCT)
        if t >= 1:
            cl.formule(ws, r, 17, f'IFERROR((O{r}/O{r - 1}-1)*100,"")', e["GT"], F_PCT)
    if fin > avant > 6:
        for r in range(avant + 1, fin + 1):
            for j, m in modeles.items():
                f = ws.cell(r, j).number_format
                copier_style(m, ws.cell(r, j))
                ws.cell(r, j).number_format = f
    ws.freeze_panes = "C5"

    # ── ICAE_Trimestriel ──
    ws = cl.feuille("ICAE_Trimestriel")
    avant = ws.max_row
    modeles = {j: ws.cell(5, j) for j in range(1, 19)}
    cl.effacer(ws, 4)
    if ws.cell(1, 1).value is None:
        cl.val(ws, 1, 1, "ICAE CEMAC — Données trimestrielles", police=POLICE_TITRE)
    cl.entetes(ws, 3, ["Trimestre", "Début", "Fin"] + [f"{x} (brut)" for x in noms]
               + [f"{x} (rebasé)" for x in noms]
               + ["ICAE CEMAC", "GA Trim (%)", "GT Trim (%)", "Trimestre complet"])
    ligne = {d: l0 + t for t, d in enumerate(mensuel.index)}
    for t in range(len(trimestriel)):
        r, q = 4 + t, trimestriel.iloc[t]
        debut = q["quarter"].start_time.normalize()
        mois = [ligne[d] for d in pd.date_range(debut, periods=3, freq="MS") if d in ligne]
        m0, m1 = mois[0], mois[-1]
        cl.val(ws, r, 1, q["Trimestre"])
        cl.val(ws, r, 2, debut, F_DATE)
        cl.formule(ws, r, 3, f"EDATE(B{r},2)", debut + pd.DateOffset(months=2), F_DATE)
        for i, c in enumerate(COUNTRY_CODES):
            for dec, src, nom in ((4, 3, f"{c}_brut"), (10, 9, c)):
                k = L(src + i)
                cl.formule(ws, r, dec + i, f'IFERROR(AVERAGE(ICAE_Pays!{k}{m0}:{k}{m1}),"")',
                           q[nom] if c in codes else np.nan, F_IND)
        cl.formule(ws, r, 16, _formule_cemac(r, [L(10 + i) for i in range(N)]),
                   q["ICAE_CEMAC"], F_IND)
        if t >= 4:
            cl.formule(ws, r, 17, f'IFERROR((P{r}/P{r - 4}-1)*100,"")', q["GA_Trim"], F_PCT)
        if t >= 1:
            cl.formule(ws, r, 18, f'IFERROR((P{r}/P{r - 1}-1)*100,"")', q["GT_Trim"], F_PCT)
        cl.formule(ws, r, 19, f'IF(COUNT(ICAE_Pays!C{m0}:H{m1})={3 * len(codes)},"Oui","Non")',
                   "Oui" if q["complet"] else "Non")
    if 3 + len(trimestriel) > avant > 5:
        for r in range(avant + 1, 4 + len(trimestriel)):
            for j, m in modeles.items():
                f = ws.cell(r, j).number_format
                copier_style(m, ws.cell(r, j))
                ws.cell(r, j).number_format = f

    # ── Contributions ──
    ordre = list(range(1, N + 1))
    qi = trimestriel.set_index("quarter")
    ws = _contributions(cl, "Contributions_Trim",
                        "Contributions des pays au glissement de l'ICAE CEMAC", "Trimestre",
                        qi, codes, poids, ("ICAE_Trimestriel", 0), [L(9 + k) for k in ordre],
                        "P", 4, list(trimestriel["Trimestre"]), None)
    _graphique(ws, len(qi), "Contributions des pays au GA de l'ICAE CEMAC")
    _contributions(cl, "Contributions_Mens",
                   "Contributions mensuelles des pays au glissement de l'ICAE CEMAC", "Date",
                   mensuel, codes, poids, ("ICAE_Pays", 1), [L(8 + k) for k in ordre],
                   "O", 12, "A", F_DATE)

    cl.notes("Notes_export", "ICAE CEMAC — notes sur ce fichier", [
        ("Fichier produit le", f"{datetime.now():%d/%m/%Y %H:%M}, par l'application ICAE"),
        ("Pays inclus", ", ".join(COUNTRY_NAMES[c] for c in codes)),
        ("Poids", f"PIB {annee_pib} saisis ou importés dans le Module 4. Un pays sans donnée "
         "à une date est écarté et les poids des autres sont ramenés à 100 %."),
        ("Cellules modifiables", "En bleu : PIB (Poids_PIB, colonne C) et année de base "
         "(AnnéeBase, B3). Toutes les autres cellules calculées se mettent à jour."),
        ("ICAE brut", "Valeurs issues du classeur de chaque pays, dans sa propre année de base. "
         "Ce sont les seules valeurs copiées ; tout le reste est en formules."),
        ("Rebasage", f"Chaque ICAE est ramené à 100 en moyenne sur {base_year} avant "
         "l'agrégation. Sans cela, le Tchad (base 2015) pèserait plus que son poids."),
        ("Contribution d'un pays au GA", "100 × (poids × indice de la période − poids × indice "
         "un an avant) / ICAE CEMAC un an avant. La somme des pays est égale au GA."),
        ("Unités", "Tous les glissements et contributions sont en points de pourcentage."),
    ])
    return cl.octets()

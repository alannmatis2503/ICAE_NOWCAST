"""Génération des notes Word (.docx) — Note ICAE et Note Nowcast."""
import io
import re
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from config import du_pays, nom_pays
from core.nowcast_engine import serie_prolongee
from core.periodes import label_trimestre, mois_annee
from core.redaction import en_lettres, fr, texte_nowcast

POLICE = "Times New Roman"


def _document(taille: int, logo: Path | None) -> Document:
    doc = Document()
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.left_margin = s.right_margin = Cm(2.5)
        s.top_margin = s.bottom_margin = Cm(2)
    for nom, t in (("Normal", taille), ("Heading 1", taille + 1), ("Heading 2", taille)):
        st = doc.styles[nom]
        st.font.name, st.font.size = POLICE, Pt(t)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:asciiTheme"), "")
        rf = st.element.rPr.rFonts
        for a in list(rf.attrib):
            if a.endswith("Theme"):
                del rf.attrib[a]
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), POLICE)
        st.font.color.rgb = RGBColor(0, 0, 0)
        if nom != "Normal":
            st.font.bold = True
    doc.styles["Normal"].paragraph_format.space_after = Pt(8)
    if logo and Path(logo).is_file():
        doc.add_picture(str(logo), width=Cm(3.5))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    return doc


def _texte(doc, texte: str, gras=False, taille=None, centre=False, style=None, suite=False):
    """Paragraphe ; les passages entre ** ** sont en gras."""
    p = doc.add_paragraph(style=style)
    for i, morceau in enumerate(re.split(r"\*\*(.+?)\*\*", str(texte))):
        if morceau:
            run = p.add_run(morceau)
            run.bold = gras or i % 2 == 1
            if taille:
                run.font.size = Pt(taille)
    p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if centre
                   else None if style else WD_ALIGN_PARAGRAPH.JUSTIFY)
    p.paragraph_format.keep_with_next = suite
    return p


def _figure(doc, titre: str, image: bytes) -> None:
    if not image:
        raise ValueError(f"graphique absent ({titre})")
    _texte(doc, titre, gras=True, taille=11, centre=True, suite=True)
    doc.add_picture(io.BytesIO(image), width=Cm(16))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


def _tableau(doc, df: pd.DataFrame, decimales=2) -> None:
    t = doc.add_table(rows=1, cols=len(df.columns))
    t.style, t.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    lignes = [list(df.columns)] + df.values.tolist()
    for i, ligne in enumerate(lignes):
        cellules = t.rows[0].cells if i == 0 else t.add_row().cells
        for j, v in enumerate(ligne):
            nombre = isinstance(v, (int, float)) and not isinstance(v, bool)
            p = cellules[j].paragraphs[0]
            run = p.add_run(("—" if pd.isna(v) else fr(v, decimales)) if nombre else str(v))
            run.font.size, run.bold = Pt(9), i == 0
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if nombre else (
                WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER)
    entete = t.rows[0]._tr.get_or_add_trPr()          # en-tête répété d'une page à l'autre
    entete.append(entete.makeelement(qn("w:tblHeader"), {}))
    doc.add_paragraph()


def _octets(doc) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ────────────────────────────────────────────────────────────────────────────
# Note ICAE
# ────────────────────────────────────────────────────────────────────────────
def generate_note_icae(entite: str, trimestre: str, evolution: dict,
                       perspectives: dict | None = None, logo: Path | None = None) -> bytes:
    """Note ICAE d'un pays ou de la CEMAC.

    evolution, perspectives : {accroche, paragraphes, image, legende}.
    Sans perspectives, la seconde section n'est pas écrite.
    """
    doc = _document(12, logo)
    titre = (f"Évolution de l'Indice Composite des Activités Économiques (ICAE) {du_pays(entite)} "
             f"au {en_lettres(trimestre)}")
    if perspectives:
        titre += " et perspectives à court terme"
    _texte(doc, titre.upper(), gras=True, taille=14, centre=True)
    sections = [("Évolution récente", evolution)]
    if perspectives:
        sections.append(("Perspectives à court terme", perspectives))
    for n, (nom, s) in enumerate(sections, start=1):
        doc.add_heading(nom, level=1)
        _texte(doc, s["accroche"], gras=True)
        for p in s["paragraphes"]:
            if p.strip():
                _texte(doc, p.strip())
        _figure(doc, f"Figure {n} : {s['legende']}", s["image"])
    _texte(doc, "Source : BEAC, calculs de l'application ICAE.", taille=10)
    return _octets(doc)


# ────────────────────────────────────────────────────────────────────────────
# Note Nowcast
# ────────────────────────────────────────────────────────────────────────────
_NOMBRE = {1: "Un modèle a été estimé", 2: "Deux modèles ont été estimés",
           3: "Trois modèles ont été estimés", 4: "Quatre modèles ont été estimés"}
_MODELES = {
    "Bridge": "**Bridge** (équation de pont) : le PIB est expliqué par le facteur commun des "
              "indicateurs, par ce facteur au trimestre précédent, et par les deux indicateurs les "
              "plus corrélés au PIB, retardés d'un trimestre.",
    "U-MIDAS": "**U-MIDAS** : le PIB est expliqué par l'indicateur le plus corrélé, au trimestre "
               "courant et aux deux trimestres précédents.",
    "PC": "**PC** (régression sur composantes principales) : les indicateurs sont résumés en "
          "quelques composantes, qui expliquent le PIB.",
    "DFM": "**DFM** (modèle à facteur, version simplifiée) : le PIB est expliqué par le facteur "
           "commun des indicateurs et par sa valeur au trimestre précédent.",
}


def generate_note_nowcast(nowcasts: dict, images: dict, meilleurs: dict, performances: dict,
                          logo: Path | None = None, date=None) -> bytes:
    """Note technique du nowcast.

    nowcasts : {pays: résultat du Module 3} ; images, meilleurs, performances : par pays.
    """
    date = date or pd.Timestamp.now()
    doc = _document(12, logo)
    noms = [nom_pays(p) for p in nowcasts]
    _texte(doc, "NOTE TECHNIQUE SUR L'ESTIMATION EN TEMPS RÉEL (NOWCAST) DU PRODUIT INTÉRIEUR BRUT — "
           + mois_annee(date).upper(), gras=True, taille=14, centre=True)

    doc.add_heading("I. Objet", level=1)
    _texte(doc, "Le nowcast estime le PIB des trimestres récents avant la publication des comptes "
           "nationaux, à partir d'indicateurs mensuels disponibles plus tôt. La présente note porte "
           "sur : " + ", ".join(noms) + ".")

    doc.add_heading("II. Indicateurs utilisés", level=1)
    _texte(doc, "Les indicateurs mensuels sont ramenés au trimestre selon leur nature : somme pour "
           "les flux, moyenne pour les taux et les prix, dernière valeur pour les stocks.")
    for p, nc in nowcasts.items():
        variables = [c for c in nc["hf"].columns if c != "Date"]
        _texte(doc, f"**{nom_pays(p)}** — {len(variables)} indicateur(s) :", suite=True)
        for v in variables:
            x = _texte(doc, nc["libelles"].get(v, v), taille=11, style="List Bullet")
            x.paragraph_format.space_after = Pt(0)
        doc.add_paragraph()

    doc.add_heading("III. Méthode", level=1)
    utilises = [m for m in _MODELES if any(m in nc["modeles"] for nc in nowcasts.values())]
    _texte(doc, _NOMBRE[len(utilises)] + ". Les derniers trimestres de PIB connus sont "
           "retirés, puis estimés comme s'ils étaient inconnus : l'erreur ainsi mesurée (validation) "
           "sert à comparer les modèles.")
    if any(nc["specification"] == "ga" for nc in nowcasts.values()):
        _texte(doc, "Les modèles relient le glissement annuel du PIB à celui des indicateurs ; le "
               "taux obtenu est appliqué au PIB du même trimestre de l'année précédente.")
    for m in utilises:
        _texte(doc, _MODELES[m])

    doc.add_heading("IV. Résultats", level=1)
    for n, (p, nc) in enumerate(nowcasts.items(), start=1):
        best, pib = meilleurs[p], nc["pib"].dropna()
        dernier = pib.index[-1]
        doc.add_heading(f"{n}. {nom_pays(p)}", level=2)
        if nc["note"]:
            _texte(doc, f"Le PIB annuel a été trimestrialisé par la méthode suivante : {nc['note']}.")
        perf = performances[p]
        _tableau(doc, perf[["Modèle"] + [c for c in perf if "validation" in c] + ["Corrélation"]])
        rmse = perf.set_index("Modèle").loc[best, "RMSE (validation)"]
        _texte(doc, f"Le modèle **{best}** a l'erreur de validation la plus faible (RMSE de "
               f"{fr(rmse)}, dans l'unité du PIB fourni)." if len(perf) > 1 else
               f"Le modèle **{best}** a une erreur de validation (RMSE) de {fr(rmse)}, dans l'unité "
               "du PIB fourni.")
        rep = nc["repere"]["rmse"]
        if rmse >= rep:
            _texte(doc, "Sur cette période, prolonger le dernier glissement annuel connu aurait donné "
                   f"une erreur inférieure ou égale (RMSE de {fr(rep)}) : l'estimation est à prendre "
                   "avec prudence.")
        prol = {m: serie_prolongee(pib, r["forecast"]) for m, r in nc["modeles"].items()}
        ga = {m: (s / s.shift(4) - 1) * 100 for m, s in prol.items()}
        for phrase in texte_nowcast(p, best, ga[best], dernier):
            _texte(doc, phrase)
        futurs = sorted({q for s in ga.values() for q in s.dropna().index if q > dernier})[:4]
        if futurs:
            _texte(doc, "Glissement annuel du PIB estimé par chaque modèle (%)", gras=True,
                   taille=11, centre=True, suite=True)
            _tableau(doc, pd.DataFrame({"Trimestre": [label_trimestre(q) for q in futurs], **{
                m: [float(s.get(q, float("nan"))) for q in futurs] for m, s in ga.items()}}), 1)
        _figure(doc, f"Figure {n} : Glissement annuel du PIB {du_pays(p)}, observé puis estimé",
                images[p])

    doc.add_heading("V. Précautions de lecture", level=1)
    _texte(doc, "Ces estimations dépendent des indicateurs disponibles et seront révisées avec eux "
           "et avec les comptes nationaux. Quand les modèles s'écartent nettement les uns des autres, "
           "l'estimation est à considérer comme fragile.")
    p = _texte(doc, f"Note produite le {date.day} {mois_annee(date)} par l'application ICAE et PIB "
               "Nowcast — BEAC, DERSRI.", taille=10)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    return _octets(doc)

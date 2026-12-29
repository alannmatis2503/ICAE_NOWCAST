"""Écriture de cellules « formule + valeur » dans un classeur Excel.

openpyxl enregistre une formule sans son résultat : la cellule reste vide dans un
aperçu, en mode protégé ou pour un autre programme, jusqu'au recalcul par Excel.
`Classeur` mémorise la valeur de chaque formule et l'inscrit dans le fichier.
"""
import datetime as dt
import io
import math
import re
import zipfile
from copy import copy
from xml.sax.saxutils import escape

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.utils.datetime import to_excel

FOND_ENTETE = PatternFill("solid", fgColor="1F4E79")
FOND_PREVISION = PatternFill("solid", fgColor="FDE9D9")
FOND_SAISIE = PatternFill("solid", fgColor="FFF2CC")
POLICE = "Arial"
POLICE_ENTETE = Font(name=POLICE, bold=True, color="FFFFFF", size=10)
POLICE_NORMALE = Font(name=POLICE, size=10)
POLICE_SAISIE = Font(name=POLICE, size=10, color="0000FF")
POLICE_PREVISION = Font(name=POLICE, size=10, color="C55A11", bold=True)
POLICE_TITRE = Font(name=POLICE, size=13, bold=True, color="1F4E79")
POLICE_NOTE = Font(name=POLICE, size=9, italic=True, color="595959")


def _propre(v):
    """NaN, NaT et types numpy → valeurs acceptées par openpyxl."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, np.generic):
        v = v.item()
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, float) and math.isinf(v):
        return None
    return v


def cellules(ws) -> dict:
    """{(ligne, colonne): cellule} des seules cellules présentes dans la feuille.

    iter_rows et max_row parcourent aussi tout l'espace vide : une case oubliée à la
    ligne 400 000 bloquait l'export plusieurs minutes.
    """
    return dict(ws._cells)


def derniere_ligne(ws, colonne: int = 1) -> int:
    """Dernière ligne dont la colonne donnée contient une valeur (au moins 1)."""
    return max((i for (i, j), c in cellules(ws).items()
                if j == colonne and str(c.value if c.value is not None else "").strip()), default=1)


def copier_style(source, cible) -> None:
    if source.has_style:
        cible._style = copy(source._style)


class Classeur:
    """Classeur openpyxl dont les formules gardent leur valeur à l'enregistrement."""

    def __init__(self, source: bytes | None = None):
        self.valeurs = {}                    # {feuille: {coordonnée: valeur}}
        if source is None:
            self.wb = openpyxl.Workbook()
            self.wb.remove(self.wb.active)
            return
        self.wb = openpyxl.load_workbook(io.BytesIO(source))
        cache = openpyxl.load_workbook(io.BytesIO(source), data_only=True)
        for ws in self.wb:
            vals = self.valeurs.setdefault(ws.title, {})
            en_cache = cellules(cache[ws.title])
            for pos, c in cellules(ws).items():
                if c.data_type == "f":
                    vals[c.coordinate] = en_cache[pos].value if pos in en_cache else None

    # ── Feuilles ──────────────────────────────────────────────────────────
    def feuille(self, nom: str, avant: str | None = None):
        """Feuille existante ou nouvelle feuille."""
        if nom in self.wb.sheetnames:
            return self.wb[nom]
        pos = self.wb.sheetnames.index(avant) if avant in self.wb.sheetnames else None
        self.valeurs.setdefault(nom, {})
        return self.wb.create_sheet(nom, pos)

    def nouvelle(self, nom: str):
        """Feuille vierge ; remplace celle du même nom."""
        if nom in self.wb.sheetnames:
            del self.wb[nom]
        self.valeurs[nom] = {}
        return self.wb.create_sheet(nom)

    # ── Cellules ──────────────────────────────────────────────────────────
    def val(self, ws, ligne: int, col: int, valeur, fmt=None, police=None, fond=None):
        """Écrit une valeur (None efface la cellule)."""
        c = ws.cell(ligne, col)
        c.value = _propre(valeur)
        if c.data_type == "f":           # texte commençant par « = » : reste un texte
            c.data_type = "s"
        self.valeurs.setdefault(ws.title, {}).pop(c.coordinate, None)
        return self._habille(c, fmt, police, fond)

    def formule(self, ws, ligne: int, col: int, formule: str, valeur, fmt=None,
                police=None, fond=None):
        """Écrit une formule et mémorise son résultat (NaN = texte vide)."""
        c = ws.cell(ligne, col)
        c.value = formule if formule.startswith("=") else "=" + formule
        v = _propre(valeur)
        self.valeurs.setdefault(ws.title, {})[c.coordinate] = "" if v is None else v
        return self._habille(c, fmt, police, fond)

    @staticmethod
    def _habille(c, fmt, police, fond):
        if fmt:
            c.number_format = fmt
        if police:
            c.font = police
        elif not c.has_style or c.font.name == "Calibri" and c.font.sz == 11:
            c.font = POLICE_NORMALE
        if fond:
            c.fill = fond
        return c

    def entetes(self, ws, ligne: int, noms: list, col: int = 1):
        for j, nom in enumerate(noms):
            if nom is None:
                continue
            c = self.val(ws, ligne, col + j, nom, police=POLICE_ENTETE, fond=FOND_ENTETE)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def effacer(self, ws, ligne_min: int, ligne_max: int = None, col_min: int = 1,
                col_max: int = None):
        for (i, j), c in cellules(ws).items():
            if (c.value is not None and ligne_min <= i <= (ligne_max or i)
                    and col_min <= j <= (col_max or j)):
                c.value = None
                self.valeurs.get(ws.title, {}).pop(c.coordinate, None)

    def notes(self, nom: str, titre: str, lignes: list):
        """Feuille d'explications : liste de textes ou de couples (libellé, valeur)."""
        ws = self.nouvelle(nom)
        self.val(ws, 1, 1, titre, police=POLICE_TITRE)
        for i, ligne in enumerate(lignes, start=3):
            couple = ligne if isinstance(ligne, tuple) else (ligne,)
            for j, v in enumerate(couple, start=1):
                c = self.val(ws, i, j, v)
                c.alignment = Alignment(wrap_text=j > 1, vertical="top")
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 100
        return ws

    # ── Enregistrement ────────────────────────────────────────────────────
    def octets(self) -> bytes:
        """Contenu du fichier .xlsx, formules accompagnées de leur valeur."""
        self.wb.calculation.fullCalcOnLoad = True
        brut = io.BytesIO()
        self.wb.save(brut)
        sortie = io.BytesIO()
        with zipfile.ZipFile(brut) as zin, zipfile.ZipFile(
                sortie, "w", zipfile.ZIP_DEFLATED) as zout:
            # openpyxl numérote les feuilles dans l'ordre du classeur
            chemins = {f"xl/worksheets/sheet{i}.xml": ws.title
                       for i, ws in enumerate(self.wb.worksheets, start=1)}
            for info in zin.infolist():
                contenu = zin.read(info.filename)
                titre = chemins.get(info.filename)
                if titre is not None:
                    contenu = _injecter(contenu.decode("utf-8"),
                                        self.valeurs.get(titre, {})).encode("utf-8")
                zout.writestr(info, contenu)
        return sortie.getvalue()


# [^<]* : une formule ne contient jamais « < » dans le XML (écrit &lt;)
_CELLULE = re.compile(
    r'<c r="([A-Z]+\d+)"([^>]*)>(<f[^>]*>[^<]*</f>|<f[^>]*/>)(?:<v\s*/>|<v></v>)\s*</c>')


def _injecter(xml: str, valeurs: dict) -> str:
    def remplace(m):
        coord, attrs, f = m.groups()
        v = valeurs.get(coord)
        attrs = re.sub(r'\s+t="[^"]*"', "", attrs)
        if v is None:
            return f'<c r="{coord}"{attrs}>{f}</c>'
        if isinstance(v, bool):
            return f'<c r="{coord}"{attrs} t="b">{f}<v>{int(v)}</v></c>'
        if isinstance(v, (dt.datetime, dt.date)):
            v = to_excel(v)
        if isinstance(v, (int, float)):
            return f'<c r="{coord}"{attrs}>{f}<v>{v!r}</v></c>'
        type_ = "e" if str(v).startswith("#") else "str"
        return f'<c r="{coord}"{attrs} t="{type_}">{f}<v>{escape(str(v))}</v></c>'
    return _CELLULE.sub(remplace, xml)


__all__ = ["Classeur", "L", "copier_style", "cellules", "derniere_ligne", "FOND_PREVISION", "FOND_SAISIE",
           "POLICE_PREVISION", "POLICE_SAISIE", "POLICE_NOTE", "POLICE_TITRE",
           "POLICE_NORMALE", "POLICE_ENTETE", "FOND_ENTETE"]

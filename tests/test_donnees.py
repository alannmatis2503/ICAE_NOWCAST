"""Données imparfaites : tout écart est signalé, et aucun chiffre faux n'est produit en silence.

Le classeur est fabriqué ici : ces tests n'ont pas besoin des classeurs de référence.
"""
import io
import subprocess
import sys
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from core.controles import lire_nombre
from core.icae_engine import calculer_pays, message_ecartees
from core.periodes import lire_date
from io_utils.excel_reader import lire_classeur_pays, lire_pib_annuel, lire_tableau
from io_utils.export_pays import ecrire_classeur_pays

DATES = pd.date_range("2021-01-01", "2025-12-01", freq="MS")
CODES = {"CMR01": "Pétrole", "CMR02": "Ciment", "CMR03": "TVA"}
N, DON = "ICAE_CMR.xlsx", "Donnees_calcul"


def classeur(modifier=None) -> bytes:
    hasard = np.random.default_rng(1)
    wb = openpyxl.Workbook()
    c = wb.active
    c.title = "Codification"
    c.append(["Code", "Label", "Secteur", "PRIOR", "Statut"])
    for (code, lib), s in zip(CODES.items(), ["Produits de base", "Demande privee", "Secteur public"]):
        c.append([code, lib, s, 2.5, "Actif"])
    d = wb.create_sheet(DON)
    d.append(["Date"] + list(CODES.values()))
    x = 1000 * np.exp(np.cumsum(hasard.normal(.003, .03, (len(DATES), 3)), axis=0))
    for jour, v in zip(DATES, x):
        d.append([jour.to_pydatetime()] + [round(float(a), 1) for a in v])
    wb.create_sheet("Consignes").append(["Année de base", 2023])
    if modifier:
        modifier(wb)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def calcul(contenu):
    lu = lire_classeur_pays(contenu, N)
    return lu, calculer_pays(lu["donnees"], lu["codification"], lu["base_year"], lu["sigma_mode"])


def ligne(mois) -> int:
    return DATES.get_loc(pd.Timestamp(mois + "-01")) + 2


def poser(mois, valeur, col=2):
    def f(wb):
        c = wb[DON].cell(ligne(mois), col)
        c.value = valeur(c.value) if callable(valeur) else valeur
    return f


REF = calcul(classeur())[1]["quarterly"]


def ga(contenu):
    return calcul(contenu)[1]["quarterly"]["GA_Trim"]


def avertissements(contenu) -> str:
    return " | ".join(lire_classeur_pays(contenu, N)["avertissements"])


# ── Lecture des dates et des nombres ──────────────────────────────────────
@pytest.mark.parametrize("texte, attendu", [
    ("01/02/2025", "2025-02-01"), ("1.2.2025", "2025-02-01"), ("2025-02", "2025-02-01"),
    ("02/2025", "2025-02-01"), ("févr. 2025", "2025-02-01"), ("août-25", "2025-08-01"),
    ("1er janvier 2025", "2025-01-01"), ("2025-02-01 00:00:00", "2025-02-01"),
    ("02/13/2025", "2025-02-13"), (45689, "2025-02-01")])
def test_dates_francaises(texte, attendu):
    assert lire_date(texte) == pd.Timestamp(attendu)


@pytest.mark.parametrize("v", ["", "total", "31/02/2025", None, float("nan"), 12, "2025"])
def test_dates_refusees(v):
    assert pd.isna(lire_date(v))


@pytest.mark.parametrize("texte, attendu", [
    ("1 234,5", 1234.5), ("1\u202f234,5", 1234.5), ("1.234,5", 1234.5), ("1,234.5", 1234.5),
    ("-3,2", -3.2), ("−3,2", -3.2), (12, 12.0), ("n.d.", None), ("12 %", None), (True, None)])
def test_nombres_en_texte(texte, attendu):
    x = lire_nombre(texte)
    assert np.isnan(x) if attendu is None else x == attendu


# ── Classeur pays ─────────────────────────────────────────────────────────
def test_classeur_sain_sans_message():
    assert avertissements(classeur()) == ""


def test_mois_absent_refuse():
    with pytest.raises(ValueError, match="mai 2024"):
        calcul(classeur(lambda wb: wb[DON].delete_rows(ligne("2024-05"))))


def test_mois_absent_refuse_aussi_par_le_calcul():
    lu = lire_classeur_pays(classeur(), N)
    with pytest.raises(ValueError, match="mois absent"):
        calculer_pays(lu["donnees"].drop(index=40), lu["codification"], 2023)


def test_mois_en_double():
    def f(wb):
        v = [c.value for c in wb[DON][ligne("2025-06")]]
        wb[DON].append([pd.Timestamp("2025-06-30").to_pydatetime()] + v[1:])
    assert "Mois en double : juin 2025" in avertissements(classeur(f))
    pd.testing.assert_series_equal(ga(classeur(f)), REF["GA_Trim"])


@pytest.mark.parametrize("fmt", ["%d/%m/%Y", "%Y-%m", "%m/%Y"])
def test_dates_en_texte(fmt):
    def f(wb):
        for i, d in enumerate(DATES, start=2):
            wb[DON].cell(i, 1).value = d.strftime(fmt)
    pd.testing.assert_series_equal(ga(classeur(f)), REF["GA_Trim"])


def test_dates_de_fin_de_mois():
    def f(wb):
        for i, d in enumerate(DATES, start=2):
            wb[DON].cell(i, 1).value = (d + pd.offsets.MonthEnd(0)).to_pydatetime()
    pd.testing.assert_series_equal(ga(classeur(f)), REF["GA_Trim"])


def test_nombre_en_texte_converti_et_signale():
    c = classeur(poser("2025-03", lambda v: f"{v:,.1f}".replace(",", " ").replace(".", ",")))
    assert "convertis : CMR01 (mars 2025)" in avertissements(c)
    pd.testing.assert_series_equal(ga(c), REF["GA_Trim"])


@pytest.mark.parametrize("valeur", ["n.d.", None, "#N/A"])
def test_case_sans_nombre_signalee(valeur):
    assert "CMR01 (mars 2025)" in avertissements(classeur(poser("2025-03", valeur)))


@pytest.mark.parametrize("valeur", [lambda v: v * 10, lambda v: v / 10, 0, 1e-8])
def test_valeur_inhabituelle_signalee(valeur):
    assert "inhabituelles" in avertissements(classeur(poser("2025-03", valeur)))


def test_deux_valeurs_inhabituelles_de_suite():
    """Cas réel : deux mois sans donnée saisis 0,00000001 et 0,0000001."""
    def f(wb):
        poser("2025-07", 1e-8)(wb)
        poser("2025-08", 1e-7)(wb)
    a = avertissements(classeur(f))
    assert "CMR01 (juillet 2025)" in a and "CMR01 (août 2025)" in a


def test_indice_interrompu_refuse():
    with pytest.raises(ValueError, match="mars 2025.*CMR01"):
        calcul(classeur(poser("2025-03", lambda v: -v)))


def test_prior_en_texte():
    def f(wb):
        wb["Codification"]["D2"] = "2,5"
    pd.testing.assert_series_equal(ga(classeur(f)), REF["GA_Trim"])

    def illisible(wb):
        wb["Codification"]["D2"] = "fort"
    assert "PRIOR illisible" in avertissements(classeur(illisible))


@pytest.mark.parametrize("statut, retenu", [("inactive", "Inactif"), ("Désactivé", "Inactif"),
                                            ("Non", "Inactif"), ("ACTIF", "Actif"), (None, "Actif")])
def test_statuts(statut, retenu):
    def f(wb):
        wb["Codification"]["E2"] = statut
    assert lire_classeur_pays(classeur(f), N)["codification"]["Statut"][0] == retenu


def test_statut_inconnu_signale():
    def f(wb):
        wb["Codification"]["E2"] = "à voir"
    assert "Statut non reconnu" in avertissements(classeur(f))


def test_variable_sans_poids_signalee():
    def f(wb):
        for i in range(ligne("2022-12"), ligne("2023-12") + 1):
            wb[DON].cell(i, 2).value = 1000.0
    assert "CMR01" in message_ecartees(calcul(classeur(f))[1]["results"])
    assert message_ecartees(calcul(classeur())[1]["results"]) is None


# ── Tableaux simples ──────────────────────────────────────────────────────
def octets(df) -> bytes:
    b = io.BytesIO()
    df.to_excel(b, index=False)
    return b.getvalue()


def test_tableau_dates_et_nombres_en_texte():
    d = pd.date_range("2022-01-01", periods=36, freq="MS")
    t = pd.DataFrame({"Date": d.strftime("%d/%m/%Y"), "X": [f"{v},5" for v in range(36)], "Y": ["n.d."] * 36})
    r, freq = lire_tableau(octets(t), "Sheet1", "Mensuelle")
    assert freq == "Mensuelle" and list(r["X"][:2]) == [0.5, 1.5] and len(r) == 36
    messages = " ".join(r.attrs["avertissements"])
    assert "convertis" in messages and "Colonnes sans aucun nombre, ignorées : Y" in messages


def test_tableau_periode_absente():
    t = pd.DataFrame({"T": ["2024T1", "2024T2", "2024T4", "2025T1"], "PIB": [1.0, 2, 3, 4]})
    r, _ = lire_tableau(octets(t), "Sheet1")
    assert "2024Q3" in " ".join(r.attrs["avertissements"]) and len(r) == 5


def test_pib_annuel_en_texte():
    t = pd.DataFrame({"Année": [2022, 2023], "Cameroun": ["1 000,5", "2 000"], "Gabon": [1.0, 2.0]})
    r = lire_pib_annuel(octets(t), "Sheet1")
    assert r.loc[2022, "CMR"] == 1000.5 and r.attrs["avertissements"]


# ── Export ────────────────────────────────────────────────────────────────
def exporter(contenu):
    lu, c = calcul(contenu)
    return openpyxl.load_workbook(io.BytesIO(ecrire_classeur_pays(
        contenu, c, lu["codification"], lu["donnees"], "CMR")))


def test_libelle_qui_ressemble_a_une_formule():
    piege = '=HYPERLINK("http://exemple.invalid","clic")'

    def f(wb):
        for c in (wb["Codification"]["B2"], wb[DON]["B1"]):
            c.value, c.data_type = piege, "s"
    wb = exporter(classeur(f))
    actives = [c.coordinate for ws in wb for r in ws.iter_rows() for c in r
               if c.data_type == "f" and "HYPERLINK" in str(c.value)]
    assert actives == [] and wb["CALCUL_ICAE"]["B15"].value == piege


def test_export_des_textes_convertis():
    """Excel ignorerait un nombre écrit en texte : l'export le remplace par un vrai nombre."""
    def f(wb):
        poser("2025-03", "1 234,5")(wb)
        wb[DON].cell(ligne("2025-04"), 1).value = "01/04/2025"
    ws = exporter(classeur(f))[DON]
    assert ws.cell(ligne("2025-03"), 2).value == 1234.5
    assert ws.cell(ligne("2025-04"), 1).value == pd.Timestamp("2025-04-01")


@pytest.mark.parametrize("feuille", ["Consignes", "Codification", DON])
def test_case_oubliee_tres_bas(feuille, tmp_path):
    """Une case oubliée à la ligne 400 000 ne bloque ni la lecture ni l'export (30 s au plus)."""
    def f(wb):
        wb[feuille].cell(400_000, 60).value = " "
    (tmp_path / "c.xlsx").write_bytes(classeur(f))
    code = ("import sys; sys.path[:0]=[r'%s', r'%s']; import test_donnees as t; "
            "t.exporter(open(sys.argv[1],'rb').read())" % (APP, APP / "tests"))
    subprocess.run([sys.executable, "-c", code, str(tmp_path / "c.xlsx")], check=True, timeout=30)

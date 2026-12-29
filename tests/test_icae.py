"""Tests automatiques. Les classeurs de référence sont ceux du dossier 01_Classeurs_ICAE.

Lancer : python -m pytest tests
"""
import io
import sys
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config import CEMAC_TEMPLATE, CONSOLIDES, COUNTRY_CODES, POIDS_PIB, du_pays
from core import acces
from core.cemac_engine import compute_icae_cemac, contributions_pays, quarterly_cemac
from core.forecast_engine import meilleure_methode, run_all_forecasts
from core.icae_engine import calculer_pays
from core.nowcast_engine import run_nowcast
from core.periodes import label_trimestre, parse_trimestre
from core.quarterly import agg_m_to_q
from core.redaction import fr, scenario, texte_evolution
from core.tempdisagg import disaggregate_annual
from io_utils.excel_reader import (
    detecter_pays, lire_classeur_pays, lire_pib_annuel, lire_tableau, pays_du_libelle)
from io_utils.export_pays import ecrire_classeur_pays

FICHIERS = {c: next(iter(sorted(CONSOLIDES.glob(f"ICAE_{c}_Consolide*.xlsx"), reverse=True)), None)
            for c in COUNTRY_CODES}
besoin = pytest.mark.skipif(any(f is None for f in FICHIERS.values()),
                            reason=f"classeurs de référence absents de {CONSOLIDES}")
_cache = {}


def calcul(code):
    if code not in _cache:
        lu = lire_classeur_pays(FICHIERS[code].read_bytes(), FICHIERS[code].name)
        _cache[code] = lu, calculer_pays(lu["donnees"], lu["codification"], lu["base_year"],
                                         lu["sigma_mode"])
    return _cache[code]


def reference(code) -> pd.Series:
    """ICAE mensuel enregistré dans le classeur (colonne « ICAE » de CALCUL_ICAE)."""
    ws = openpyxl.load_workbook(FICHIERS[code], data_only=True, read_only=True)["CALCUL_ICAE"]
    lignes = list(ws.iter_rows(min_row=14, values_only=True))
    entetes = [[str(x or "").strip().upper() for x in l] for l in lignes[:2]]
    col = next(l.index("ICAE") for l in entetes if "ICAE" in l)
    s = {pd.Timestamp(l[0]): l[col] for l in lignes[2:]
         if hasattr(l[0], "year") and isinstance(l[col], (int, float))}
    return pd.Series(s, dtype=float)


# ── ICAE des pays ─────────────────────────────────────────────────────────
@besoin
@pytest.mark.parametrize("code", COUNTRY_CODES)
def test_icae_egal_au_classeur(code):
    _, c = calcul(code)
    r = c["results"]
    s = pd.Series(r["icae"].values, index=pd.DatetimeIndex(r["dates"])).dropna()
    ref = reference(code)
    # Tchad : avant 2014, le classeur lit les cellules vides comme des zéros
    ref = ref[ref.index >= "2015"] if code == "TCD" else ref
    commun = s.index.intersection(ref.index)
    assert len(commun) > 100
    ga = lambda x: (x / x.shift(12) - 1).dropna()
    np.testing.assert_allclose(ga(s[commun]), ga(ref[commun]), atol=1e-9)


@besoin
@pytest.mark.parametrize("code", COUNTRY_CODES)
def test_contributions_sommant_au_ga(code):
    _, c = calcul(code)
    somme = c["contrib_trim"].drop(columns="trimestre").sum(axis=1, min_count=1)
    np.testing.assert_allclose(somme.dropna(), c["quarterly"]["GA_Trim"].dropna(), atol=1e-8)


@besoin
def test_statut_inactif_equivaut_a_prior_nul():
    lu, base = calcul("CMR")
    v = base["results"]["active_cols"][0]
    a, b = lu["codification"].copy(), lu["codification"].copy()
    a.loc[a["Code"] == v, "Statut"] = "Inactif"
    b.loc[b["Code"] == v, "PRIOR"] = 0.0
    x, y = (calculer_pays(lu["donnees"], k, lu["base_year"])["results"]["icae"] for k in (a, b))
    pd.testing.assert_series_equal(x, y)
    assert abs(x - base["results"]["icae"]).max() > 0.1


@besoin
def test_guinee_equatoriale_poids_uniformes():
    assert calcul("GNQ")[0]["sigma_mode"] == "uniform"


# ── CEMAC ─────────────────────────────────────────────────────────────────
@besoin
def test_cemac_egal_au_classeur():
    icaes = {}
    for code in COUNTRY_CODES:
        r = calcul(code)[1]["results"]
        icaes[code] = pd.Series(r["icae"].values, index=pd.DatetimeIndex(r["dates"]))
    m = compute_icae_cemac(icaes, POIDS_PIB, 2023)
    q = quarterly_cemac(m, POIDS_PIB)
    ga = q.set_index("Trimestre")["GA_Trim"]
    ws = openpyxl.load_workbook(CEMAC_TEMPLATE, data_only=True)["ICAE_Trimestriel"]
    lignes = list(ws.iter_rows(min_row=3, values_only=True))
    col = lignes[0].index("GA Trim (%)")
    ref = {l[0]: l[col] * 100 for l in lignes[1:] if isinstance(l[col], (int, float))}
    for t in sorted(ref)[-4:]:
        assert ga[t] == pytest.approx(ref[t], abs=1e-3)     # PIB arrondis au centième
    somme = contributions_pays(q, POIDS_PIB, 4).sum(axis=1, min_count=1)
    np.testing.assert_allclose(somme.dropna(), q["GA_Trim"].dropna(), atol=1e-8)


# ── Prévisions ────────────────────────────────────────────────────────────
def test_saison_trimestrielle():
    s = pd.Series(np.tile([1.0, 2.0, 3.0, 4.0], 6))
    r = run_all_forecasts(s, 4, ["NS", "MM3"], 8, "Trimestrielle")
    np.testing.assert_allclose(r["forecasts"]["NS"], [1, 2, 3, 4])
    assert r["best_method"] == "NS"


def test_prevision_depuis_la_derniere_observation():
    s = pd.Series(list(range(1, 31)) + [np.nan, np.nan], dtype=float)
    r = run_all_forecasts(s, 3, ["TL"], 6, "Mensuelle")
    np.testing.assert_allclose(r["complement"]["TL"], [31, 32])
    np.testing.assert_allclose(r["forecasts"]["TL"], [33, 34, 35])


def test_aucune_recommandation_sans_score():
    assert meilleure_methode({"MM3": {"mape": np.nan, "mae": np.nan}}) is None


# ── Désagrégation et nowcast ──────────────────────────────────────────────
@pytest.mark.parametrize("methode", ["chow-lin", "ecotrim", "denton", "uniforme"])
def test_desagregation_conserve_les_totaux(methode):
    an = pd.Series([100.0, 108, 111, 120, 131, 135, 150, 149], index=range(2015, 2023))
    q = pd.period_range("2015Q1", "2022Q4", freq="Q")
    hf = pd.DataFrame({"x": np.linspace(20, 40, 32) + np.tile([0, 2, 1, 3], 8)}, index=q)
    r = disaggregate_annual(an, "Trimestrielle", hf, methode)
    np.testing.assert_allclose(r.groupby(r.index.year).sum(), an, rtol=1e-9)
    assert not r.attrs["remplacee"]
    if methode != "uniforme":
        assert (r.diff().dropna().abs() > 1e-9).all()


@pytest.mark.parametrize("spec", ["ga", "niveau"])
def test_nowcast_estime_apres_le_dernier_pib(spec):
    q = pd.period_range("2015Q1", "2025Q4", freq="Q")
    rng = np.random.default_rng(0)
    x = 100 + np.cumsum(rng.normal(1, 1, len(q)))
    hf = pd.DataFrame({"a": x, "b": 2 * x + rng.normal(0, 0.1, len(q))}, index=q)
    r = run_nowcast(pd.Series(10 * x, index=q).iloc[:-2], hf, h_test=4, n_components=1,
                    specification=spec)
    for m in ("Bridge", "U-MIDAS", "PC", "DFM"):
        assert r[m]["forecast"].index[-1] == q[-1]
        assert r[m]["forecast"].iloc[-2:].values == pytest.approx(10 * x[-2:], rel=0.02)


def test_flux_d_un_trimestre_incomplet():
    d = pd.Series(pd.date_range("2025-01-01", periods=5, freq="MS"))
    q = agg_m_to_q(pd.DataFrame({"v": [10.0] * 5}), d, {"v": "flow"})
    assert q["v"].tolist() == [30, 30]


# ── Lecture des fichiers ──────────────────────────────────────────────────
@pytest.mark.parametrize("texte", ["2014T2", "2014-Q2", "T2 2014", "2014-T2"])
def test_trimestres(texte):
    assert parse_trimestre(texte) == pd.Period("2014Q2")
    assert label_trimestre(texte) == "2014-T2"


def _xlsx(df) -> bytes:
    b = io.BytesIO()
    df.to_excel(b, index=False, sheet_name="F")
    return b.getvalue()


def test_lecture_pib_dans_les_deux_sens():
    a = pd.DataFrame({"Date": [2022, 2023], "  ZONE BEAC": [9, 9], "  Cameroun": [1.0, 2],
                      "Rép. Centrafricaine": [3.0, 4]})
    b = pd.DataFrame({"Pays": ["CMR", "RCA"], "2022": [1.0, 3], "2023": [2.0, 4]})
    for t in (a, b):
        r = lire_pib_annuel(_xlsx(t), "F")
        assert r.loc[2023, "CMR"] == 2 and r.loc[2022, "RCA"] == 3 and list(r) == ["CMR", "RCA"]


def test_lecture_tableau_trimestriel():
    t, f = lire_tableau(_xlsx(pd.DataFrame({"P": ["2014T1", "2014T2", "2014T4"], "v": [1, 2, 4]})), "F")
    assert f == "Trimestrielle" and len(t) == 4 and np.isnan(t["v"].iloc[2])


def test_pays():
    assert pays_du_libelle("Congo") == "CNG" and pays_du_libelle("Guinée Equatoriale") == "GNQ"
    assert detecter_pays("ICAE_CMR.xlsx", ["CNG01"])[0] == "CNG"


def test_fichier_illisible():
    with pytest.raises(ValueError, match="pas un classeur Excel lisible"):
        lire_classeur_pays(b"abc", "ICAE_CMR.xlsx")


def test_classeur_non_reconnu():
    with pytest.raises(ValueError, match="Feuille"):
        lire_classeur_pays(_xlsx(pd.DataFrame({"a": [1]})), "x.xlsx")


# ── Exports ───────────────────────────────────────────────────────────────
@besoin
def test_export_pays_en_formules():
    lu, c = calcul("CMR")
    octets = ecrire_classeur_pays(FICHIERS["CMR"].read_bytes(), c, lu["codification"],
                                  lu["donnees"], "CMR", None, "Donnees_calcul")
    f = openpyxl.load_workbook(io.BytesIO(octets))
    v = openpyxl.load_workbook(io.BytesIO(octets), data_only=True)
    n = 0
    for nom in ("CALCUL_ICAE", "Contrib", "Contrib_GA", "Resultats_Trim"):
        for lf, lv in zip(f[nom].iter_rows(), v[nom].iter_rows()):
            for a, b in zip(lf, lv):
                if isinstance(a.value, str) and a.value.startswith("="):
                    n += 1
                    assert not str(b.value).startswith("#"), (nom, a.coordinate, b.value)
    assert n > 10_000


@besoin
def test_reimport_de_l_export():
    lu, c = calcul("GNQ")
    octets = ecrire_classeur_pays(FICHIERS["GNQ"].read_bytes(), c, lu["codification"],
                                  lu["donnees"], "GNQ", None, "Donnees_calcul")
    r = lire_classeur_pays(octets, "export.xlsx")
    assert (r["pays"], r["sigma_mode"], r["base_year"]) == ("GNQ", "uniform", lu["base_year"])
    c2 = calculer_pays(r["donnees"], r["codification"], r["base_year"], r["sigma_mode"])
    np.testing.assert_allclose(c2["results"]["icae"], c["results"]["icae"], rtol=1e-12)


# ── Rédaction ─────────────────────────────────────────────────────────────
@pytest.mark.parametrize("ga, prec, attendu", [
    (2, -1, "reprise"), (-1, 2, "retournement"), (-3, -1, "contraction_aggravee"),
    (-1, -3, "contraction_attenuee"), (4, 2, "acceleration"), (2, 4, "ralentissement"),
    (2.01, 2.04, "maintien"), (0.01, 2, "stable"), (np.nan, 1, "inconnu")])
def test_scenarios(ga, prec, attendu):
    assert scenario(ga, prec)[0] == attendu


def test_texte_sans_double_negation():
    q = pd.DataFrame({"trimestre": [f"2025-T{i}" for i in (1, 2)], "GA_Trim": [1.0, -3.2]})
    t = texte_evolution("GNQ", q, None, 1)["paragraphes"][0]
    assert "de la Guinée équatoriale a reculé de 3,2 %" in t and "−" not in t
    assert fr(-1234.56) == "−1\u202f234,6" and du_pays("CMR") == "du Cameroun"


# ── Accès en ligne ────────────────────────────────────────────────────────
def test_acces_en_ligne(tmp_path, monkeypatch):
    monkeypatch.setenv("ICAE_FICHIER_COMPTES", str(tmp_path / "c.json"))
    monkeypatch.setattr(acces, "CLOUD_MODE", True)
    assert acces.comptes() == {}
    with pytest.raises(ValueError):                     # un visiteur ne peut pas devenir admin
        acces.creer_premier_admin("intrus", "Intrus", "motdepasse-0")
    monkeypatch.setenv("ICAE_ADMIN_MOT_DE_PASSE", "motdepasse-1")
    assert acces.verifier("admin", "motdepasse-1") and acces.droits("admin")["admin"]
    acces.enregistrer("agent", "Agent", ["GAB"], False, "motdepasse-2")
    texte = acces.exporter()
    (tmp_path / "c.json").unlink()                      # redémarrage du Space
    assert acces.droits("agent") is None
    monkeypatch.setenv("ICAE_COMPTES", texte)
    assert acces.verifier("agent", "motdepasse-2") and acces.droits("agent")["pays"] == ["GAB"]


# ── Accès ─────────────────────────────────────────────────────────────────
def test_droits(tmp_path, monkeypatch):
    monkeypatch.setenv("ICAE_FICHIER_COMPTES", str(tmp_path / "c.json"))
    if hasattr(acces, "FICHIER"):
        monkeypatch.setattr(acces, "FICHIER", tmp_path / "c.json")
    acces.creer_premier_admin("chef", "Chef", "motdepasse-1")
    acces.enregistrer("cmr", "Agent", ["CMR"], False, "motdepasse-2")
    d = acces.droits("cmr")
    assert d["pays"] == ["CMR"] and not d["cemac"] and not d["admin"]
    assert acces.verifier("cmr", "motdepasse-2") and not acces.verifier("cmr", "faux")
    assert acces.droits("inconnu") is None
    assert "motdepasse" not in (tmp_path / "c.json").read_text(encoding="utf-8")
    with pytest.raises(ValueError):
        acces.creer_premier_admin("autre", "Autre", "motdepasse-3")

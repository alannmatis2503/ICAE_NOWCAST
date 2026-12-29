"""Connexion, sessions et envois de fichiers."""
import asyncio
import os
import re
import socket
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path

import pytest

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from core import acces

MDP = "motdepasse-1"


@pytest.fixture
def chef(tmp_path, monkeypatch):
    monkeypatch.setenv("ICAE_FICHIER_COMPTES", str(tmp_path / "c.json"))
    monkeypatch.delenv("ICAE_ADMIN_MOT_DE_PASSE", raising=False)
    monkeypatch.delenv("ICAE_COMPTES", raising=False)
    acces._essais.clear()
    acces.creer_premier_admin("chef", "Chef", MDP)
    yield "chef"
    acces._essais.clear()


def essayer(n, poste):
    refus = 0
    for _ in range(n):
        try:
            acces.verifier("chef", "faux-faux", poste)
        except ValueError:
            refus += 1
    return refus


# ── Essais de mot de passe ────────────────────────────────────────────────
def test_essais_simultanes_limites(chef, monkeypatch):
    evalues = []
    vrai = acces._empreinte
    monkeypatch.setattr(acces, "_empreinte", lambda *a: evalues.append(1) or vrai(*a))
    fils = [threading.Thread(target=essayer, args=(1, "poste-a")) for _ in range(30)]
    [f.start() for f in fils]
    [f.join() for f in fils]
    assert len(evalues) == acces.LIMITE_POSTE[0]


def test_un_visiteur_ne_bloque_pas_l_administrateur(chef):
    assert essayer(8, "visiteur") == 3
    assert acces.verifier(chef, MDP, "bureau")
    with pytest.raises(ValueError, match="Trop de tentatives"):
        acces.verifier(chef, MDP, "visiteur")


def test_limite_par_compte(chef, monkeypatch):
    monkeypatch.setattr(acces, "LIMITE_COMPTE", (6, 600))
    assert sum(essayer(1, f"poste-{i}") for i in range(10)) == 4


def test_blocage_leve_apres_le_delai(chef, monkeypatch):
    essayer(6, "bureau")
    t = time.time()
    monkeypatch.setattr(acces.time, "time", lambda: t + acces.LIMITE_POSTE[1] + 1)
    assert acces.verifier(chef, MDP, "bureau")


@pytest.mark.parametrize("m", ["12345678", "password", "aaaaaaaa", "monchef-99"])
def test_mots_de_passe_trop_simples(chef, m):
    with pytest.raises(ValueError, match="trop simple"):
        acces.enregistrer(chef, "Chef", [], True, m)


# ── Sessions ──────────────────────────────────────────────────────────────
def test_changer_le_mot_de_passe_ferme_les_sessions(chef):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(APP / "app.py"), default_timeout=60).run()
    at.text_input[0].set_value(chef)
    at.text_input[1].set_value(MDP)
    at.button[0].click().run()
    assert not at.exception and any("Se déconnecter" in b.label for b in at.button)
    at.run()
    assert any("Se déconnecter" in b.label for b in at.button)          # toujours connecté
    acces.enregistrer(chef, "Chef", [], True, "autre-secret-7")
    at.run()
    assert any(b.label == "Se connecter" for b in at.button)
    assert "a changé" in at.info[0].value


# ── Comptes conservés en ligne ────────────────────────────────────────────
@pytest.fixture
def en_ligne(tmp_path, monkeypatch):
    for v in ("ICAE_FICHIER_COMPTES", "ICAE_COMPTES", "ICAE_ADMIN_IDENTIFIANT"):
        monkeypatch.delenv(v, raising=False)
    monkeypatch.setenv("ICAE_ADMIN_MOT_DE_PASSE", MDP)
    monkeypatch.setattr(acces, "CLOUD_MODE", True)
    monkeypatch.setattr(acces, "APP_DIR", tmp_path / "app")
    monkeypatch.setattr(acces, "DISQUE_DURABLE", tmp_path / "data")
    (tmp_path / "data").mkdir()
    monkeypatch.setattr(acces.os.path, "ismount", lambda p: Path(p) == tmp_path / "data")
    acces._essais.clear()
    yield tmp_path
    acces._essais.clear()


def test_comptes_conserves_apres_redemarrage(en_ligne):
    acces.enregistrer("agent", "Agent", ["GAB"], False, "phrase-de-test")
    assert (en_ligne / "data" / "comptes.json").exists() and not (en_ligne / "app").exists()
    acces._admin_secret.cache_clear()                   # redémarrage : la mémoire est vide
    assert acces.verifier("agent", "phrase-de-test")
    acces.supprimer("agent")
    assert acces.droits("agent") is None


def test_ancien_mot_de_passe_admin_refuse_apres_changement(en_ligne, monkeypatch):
    acces.enregistrer("agent", "Agent", ["GAB"], False, "phrase-de-test")
    assert "admin" not in (en_ligne / "data" / "comptes.json").read_text(encoding="utf-8").replace('"admin": ', "")
    monkeypatch.setenv("ICAE_ADMIN_MOT_DE_PASSE", "nouveau-secret")
    assert not acces.verifier("admin", MDP) and acces.verifier("admin", "nouveau-secret")
    monkeypatch.setenv("ICAE_ADMIN_IDENTIFIANT", "direction")          # l'ancien compte disparaît
    assert set(acces.comptes()) == {"direction", "agent"}


def test_sans_disque_durable(en_ligne, monkeypatch):
    monkeypatch.setattr(acces.os.path, "ismount", lambda p: False)
    assert not acces.stockage_durable()
    assert acces.chemin_comptes() == en_ligne / "app" / "donnees_acces" / "comptes.json"


# ── Serveur réel, avec les réglages du Space ──────────────────────────────
@pytest.fixture(scope="module")
def serveur(tmp_path_factory):
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    env = {**os.environ, "SPACE_ID": "essai/local", "ICAE_ADMIN_MOT_DE_PASSE": MDP, "PYTHONUTF8": "1",
           "ICAE_FICHIER_COMPTES": str(tmp_path_factory.mktemp("s") / "c.json")}
    p = subprocess.Popen(
        [sys.executable, "-m", "streamlit", "run", "app.py", f"--server.port={port}",
         "--server.headless=true", "--server.enableXsrfProtection=false"],
        cwd=APP, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        for _ in range(120):
            try:
                urllib.request.urlopen(f"http://localhost:{port}/_stcore/health", timeout=2)
                break
            except OSError:
                time.sleep(0.5)
        else:
            pytest.fail("le serveur n'a pas démarré")
        yield port
    finally:
        p.terminate()
        p.wait(20)


async def _session_anonyme(port, action, page="", recus=None):
    """Ouvre `page` comme un visiteur, puis lance `action(identifiant de session)`.

    Les messages envoyés au navigateur sont ajoutés à `recus`.
    """
    from streamlit.proto.BackMsg_pb2 import BackMsg
    from streamlit.proto.ForwardMsg_pb2 import ForwardMsg
    from tornado.httpclient import HTTPRequest
    from tornado.websocket import websocket_connect
    ws = await websocket_connect(HTTPRequest(
        f"ws://localhost:{port}/_stcore/stream", headers={"Sec-WebSocket-Protocol": "streamlit"}))
    m = BackMsg()
    m.rerun_script.query_string = ""
    m.rerun_script.page_name = page
    await ws.write_message(m.SerializeToString(), binary=True)
    session, fini = None, False
    while not fini:
        r = ForwardMsg()
        r.ParseFromString(await asyncio.wait_for(ws.read_message(), 60))
        if recus is not None:
            recus.append(str(r))
        if r.WhichOneof("type") == "new_session":
            session = r.new_session.initialize.session_id
        fini = r.WhichOneof("type") == "script_finished"
    out = await asyncio.get_running_loop().run_in_executor(None, action, session)
    ws.close()
    return out


@pytest.mark.parametrize("page", ["documentation", "accueil", "acces", "icae"])
def test_aucune_page_sans_connexion(serveur, page):
    """Un dossier nommé « pages » s'ouvrait sans connexion jusqu'à la première connexion."""
    assert not (APP / "pages").exists()
    recus = []
    asyncio.run(_session_anonyme(serveur, lambda session: None, page, recus))
    recu = "".join(recus)
    assert "Se connecter" in recu
    assert "Parcours habituel" not in recu and "Modules disponibles" not in recu


def test_envoi_refuse_sans_connexion(serveur):
    corps = (b'--x\r\nContent-Disposition: form-data; name="f"; filename="a.bin"\r\n'
             b"Content-Type: application/octet-stream\r\n\r\n" + b"0" * 1000 + b"\r\n--x--\r\n")

    def envoyer(session):
        assert session
        q = urllib.request.Request(f"http://localhost:{serveur}/_stcore/upload_file/{session}/abc", corps,
                                   {"Content-Type": "multipart/form-data; boundary=x"}, method="PUT")
        try:
            return urllib.request.urlopen(q, timeout=20).status
        except urllib.error.HTTPError as e:
            return e.code
    assert asyncio.run(_session_anonyme(serveur, envoyer)) >= 400


def test_fichier_des_comptes_non_publie(serveur):
    for chemin in ("donnees_acces/comptes.json", "app/static/config.py", "../config.py"):
        try:
            contenu = urllib.request.urlopen(f"http://localhost:{serveur}/{chemin}", timeout=20).read()
        except urllib.error.HTTPError as e:
            assert e.code in (403, 404)
            continue
        assert b"<!doctype html>" in contenu.lower()                    # page d'accueil, pas le fichier
        assert b"empreinte" not in contenu


# ── Réglages ──────────────────────────────────────────────────────────────
def test_reglages_du_serveur():
    config = (APP / ".streamlit/config.toml").read_text(encoding="utf-8")
    assert re.search(r'^address = "localhost"', config, re.M)           # poste fermé au réseau
    docker = (APP / "Dockerfile").read_text(encoding="utf-8")
    assert "--server.address=0.0.0.0" in docker                         # mais ouvert en ligne


def test_controle_des_envois(monkeypatch):
    from types import SimpleNamespace as N
    from ui import envois
    recus = []
    memoire = N(add_file=lambda session_id, file: recus.append(session_id), file_storage={})
    monkeypatch.setattr(envois.runtime, "exists", lambda: True)
    monkeypatch.setattr(envois.runtime, "get_instance", lambda: N(_uploaded_file_mgr=memoire))
    monkeypatch.setattr(envois, "_connectees", {"agent"})
    envois.proteger()
    memoire.add_file(session_id="agent", file=N(data=b"x"))
    with pytest.raises(envois.EnvoiRefuse):
        memoire.add_file(session_id="intrus", file=N(data=b"x"))
    memoire.file_storage["agent"] = {"a": N(data=b"x" * 10)}
    monkeypatch.setattr(envois, "QUOTA", 10)
    with pytest.raises(envois.EnvoiRefuse):
        memoire.add_file(session_id="agent", file=N(data=b"x"))
    assert recus == ["agent"]

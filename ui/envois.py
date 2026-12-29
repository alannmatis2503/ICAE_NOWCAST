"""Fichiers envoyés au serveur : réservés aux personnes connectées.

En ligne, Streamlit accepte par défaut les fichiers de tout visiteur, même arrêté à la
page de connexion : la mémoire du serveur pourrait être saturée. Il ne propose pas de
réglage pour cela, d'où ce contrôle ajouté devant sa mémoire de fichiers. S'il ne peut
pas être posé (autre version de Streamlit), l'application fonctionne sans lui et le
signale dans son journal ; tests/test_securite.py le vérifie.
"""
import logging

from streamlit import runtime
from streamlit.runtime.scriptrunner import get_script_run_ctx

QUOTA = 200_000_000                      # octets gardés par session
_connectees = set()


class EnvoiRefuse(PermissionError):
    pass


def _session() -> str | None:
    ctx = get_script_run_ctx(suppress_warning=True)
    return ctx.session_id if ctx else None


def autoriser() -> None:
    if (s := _session()) is None:
        return
    if runtime.exists():                 # oublie les sessions terminées
        actives = {x for x in _connectees if runtime.get_instance().is_active_session(x)}
        _connectees.intersection_update(actives)
    _connectees.add(s)


def interdire() -> None:
    _connectees.discard(_session())


def proteger() -> None:
    """Pose le contrôle, une seule fois par serveur."""
    if not runtime.exists():
        return
    try:
        memoire = runtime.get_instance()._uploaded_file_mgr
        if getattr(memoire, "_controle_icae", False):
            return
        ajouter, stock = memoire.add_file, memoire.file_storage
    except AttributeError as e:
        logging.getLogger(__name__).warning("Contrôle des envois non posé : %s", e)
        return

    def add_file(session_id, file):
        if session_id not in _connectees:
            raise EnvoiRefuse("envoi refusé : visiteur non connecté")
        deja = sum(len(f.data) for f in list(stock.get(session_id, {}).values()))
        if deja + len(file.data) > QUOTA:
            raise EnvoiRefuse("envoi refusé : trop de fichiers dans cette session")
        return ajouter(session_id=session_id, file=file)

    memoire.add_file = add_file
    memoire._controle_icae = True

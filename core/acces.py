"""Comptes utilisateurs et droits d'accès par pays et à la CEMAC.

Les comptes sont enregistrés dans un fichier JSON local. Les mots de passe n'y
figurent pas : seule leur empreinte scrypt, avec un sel propre à chacun, est écrite.

En ligne, ce fichier est effacé à chaque redémarrage. Deux variables secrètes le complètent :
- ICAE_ADMIN_MOT_DE_PASSE : crée l'administrateur (ICAE_ADMIN_IDENTIFIANT, « admin » par défaut) ;
- ICAE_COMPTES : contenu du fichier des comptes, à recopier depuis la page « Gestion des accès ».
"""
import functools
import hashlib
import hmac
import json
import os
import re
import secrets
import tempfile
import threading
import time
from pathlib import Path

from config import APP_DIR, CLOUD_MODE, COUNTRY_CODES

ENTITES = COUNTRY_CODES + ["CEMAC"]
LONGUEUR_MIN = 8
MAX_ECHECS, DUREE_BLOCAGE = 5, 60          # tentatives, secondes
_verrou = threading.Lock()
_echecs = {}                               # {identifiant: (nombre, date du dernier échec)}


def chemin_comptes() -> Path:
    return Path(os.environ.get("ICAE_FICHIER_COMPTES")
                or APP_DIR / "donnees_acces" / "comptes.json")


def _lire() -> dict:
    p = chemin_comptes()
    if p.exists():
        tous = json.loads(p.read_text(encoding="utf-8"))["utilisateurs"]
    else:
        tous = json.loads(os.environ.get("ICAE_COMPTES") or '{"utilisateurs": {}}')["utilisateurs"]
    mdp = os.environ.get("ICAE_ADMIN_MOT_DE_PASSE")
    if mdp:
        ident = _controler(os.environ.get("ICAE_ADMIN_IDENTIFIANT") or "admin", mdp)
        tous[ident] = _admin_secret(mdp)
    return tous


@functools.lru_cache(maxsize=1)
def _admin_secret(mot_de_passe: str) -> dict:
    """Administrateur défini par variable secrète. Le mot de passe se change dans la variable."""
    sel = secrets.token_hex(16)
    return {"nom": "Administrateur", "admin": True, "entites": ENTITES, "sel": sel,
            "empreinte": _empreinte(mot_de_passe, sel)}


def exporter() -> str:
    """Contenu à placer dans la variable secrète ICAE_COMPTES (empreintes, sans mot de passe)."""
    return json.dumps({"utilisateurs": _lire()}, ensure_ascii=False)


def _ecrire(comptes: dict) -> None:
    p = chemin_comptes()
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=p.parent, suffix=".tmp")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump({"utilisateurs": comptes}, f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)


def _empreinte(mot_de_passe: str, sel: str) -> str:
    return hashlib.scrypt(mot_de_passe.encode("utf-8"), salt=bytes.fromhex(sel),
                          n=2 ** 14, r=8, p=1).hex()


def _controler(identifiant: str, mot_de_passe: str | None) -> str:
    identifiant = str(identifiant).strip().lower()
    if not re.fullmatch(r"[a-z0-9._-]{3,40}", identifiant):
        raise ValueError("Identifiant : 3 à 40 caractères, lettres sans accent, "
                         "chiffres, point, tiret ou tiret bas.")
    if mot_de_passe is not None and len(mot_de_passe) < LONGUEUR_MIN:
        raise ValueError(f"Mot de passe : au moins {LONGUEUR_MIN} caractères.")
    return identifiant


def comptes() -> dict:
    """{identifiant: {nom, admin, entites}}, sans les empreintes."""
    return {k: {c: v[c] for c in ("nom", "admin", "entites")} for k, v in _lire().items()}


def enregistrer(identifiant: str, nom: str, entites: list, admin: bool = False,
                mot_de_passe: str | None = None) -> str:
    """Crée ou modifie un compte. Mot de passe None : inchangé."""
    identifiant = _controler(identifiant, mot_de_passe)
    with _verrou:
        tous = _lire()
        ancien = tous.get(identifiant)
        if ancien is None and mot_de_passe is None:
            raise ValueError("Un mot de passe est nécessaire pour créer un compte.")
        compte = dict(ancien or {})
        compte.update(nom=nom.strip() or identifiant, admin=bool(admin),
                      entites=[e for e in ENTITES if e in entites])
        if mot_de_passe is not None:
            compte["sel"] = secrets.token_hex(16)
            compte["empreinte"] = _empreinte(mot_de_passe, compte["sel"])
        tous[identifiant] = compte
        if not any(c["admin"] for c in tous.values()):
            raise ValueError("Il doit rester au moins un administrateur.")
        _ecrire(tous)
    return identifiant


def creer_premier_admin(identifiant: str, nom: str, mot_de_passe: str) -> str:
    """Premier compte ; refusé si un compte existe déjà."""
    if CLOUD_MODE:       # sinon, le premier visiteur deviendrait administrateur
        raise ValueError("En ligne, l'administrateur est défini par une variable secrète.")
    if _lire():
        raise ValueError("Un compte existe déjà.")
    return enregistrer(identifiant, nom, ENTITES, True, mot_de_passe)


def supprimer(identifiant: str) -> None:
    with _verrou:
        tous = _lire()
        tous.pop(identifiant, None)
        if not any(c["admin"] for c in tous.values()):
            raise ValueError("Il doit rester au moins un administrateur.")
        _ecrire(tous)


def verifier(identifiant: str, mot_de_passe: str) -> bool:
    """Vrai si le mot de passe est correct. Lève ValueError si le compte est bloqué."""
    identifiant = str(identifiant).strip().lower()
    n, quand = _echecs.get(identifiant, (0, 0.0))
    if n >= MAX_ECHECS:
        reste = DUREE_BLOCAGE - (time.time() - quand)
        if reste > 0:
            raise ValueError(f"Trop de tentatives. Réessayez dans {int(reste) + 1} s.")
        n = 0
    compte = _lire().get(identifiant)
    # Même durée de calcul que le compte existe ou non
    attendu = compte["empreinte"] if compte else "0" * 128
    calcule = _empreinte(mot_de_passe, compte["sel"] if compte else "00" * 16)
    if hmac.compare_digest(attendu, calcule) and compte:
        _echecs.pop(identifiant, None)
        return True
    _echecs[identifiant] = (n + 1, time.time())
    return False


def droits(identifiant: str | None) -> dict | None:
    """Droits actuels du compte (relus à chaque appel), None s'il n'existe plus."""
    compte = comptes().get(identifiant) if identifiant else None
    if compte is None:
        return None
    entites = ENTITES if compte["admin"] else compte["entites"]
    return {**compte, "entites": list(entites),
            "pays": [e for e in entites if e != "CEMAC"], "cemac": "CEMAC" in entites}

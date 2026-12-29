"""Comptes utilisateurs et droits d'accès par pays et à la CEMAC.

Les comptes sont enregistrés dans un fichier JSON local. Les mots de passe n'y
figurent pas : seule leur empreinte scrypt, avec un sel propre à chacun, est écrite.

En ligne :
- ICAE_ADMIN_MOT_DE_PASSE (variable secrète) crée l'administrateur, « admin » par défaut
  (ICAE_ADMIN_IDENTIFIANT). Ce compte n'est jamais écrit dans le fichier : un ancien mot de
  passe ne doit pas survivre au changement du secret ;
- le fichier est sur le disque durable branché au Space (bucket privé, voir DISQUE_DURABLE) ;
- sans ce disque, il est effacé à chaque redémarrage. ICAE_COMPTES (variable secrète) peut alors
  contenir les comptes, à recopier depuis la page « Gestion des accès ».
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
DISQUE_DURABLE = Path("/data")
LONGUEUR_MIN = 8
# Essais de connexion : (nombre, durée en secondes), par poste puis pour le compte entier.
# La limite par poste évite qu'un visiteur bloque l'administrateur en se trompant exprès.
LIMITE_POSTE, LIMITE_COMPTE = (5, 60), (50, 600)
TROP_SIMPLES = {"password", "motdepasse", "administrateur", "azertyuiop", "qwertyuiop", "azerty123",
                "qwerty123", "password1", "motdepasse1", "beac2026", "icae2026"}
_verrou = threading.Lock()
_verrou_essais = threading.Lock()
_calculs = threading.Semaphore(2)          # une empreinte demande 16 Mo de mémoire
_essais = {}                               # {(identifiant, poste ou None): [dates des essais]}


def stockage_durable() -> bool:
    """Vrai si les comptes en ligne survivent au redémarrage (disque réellement branché)."""
    return CLOUD_MODE and os.path.ismount(DISQUE_DURABLE)


def chemin_comptes() -> Path:
    dossier = DISQUE_DURABLE if stockage_durable() else APP_DIR / "donnees_acces"
    return Path(os.environ.get("ICAE_FICHIER_COMPTES") or dossier / "comptes.json")


def _admin_du_secret() -> str | None:
    """Identifiant de l'administrateur défini par variable secrète, None s'il n'y en a pas."""
    mdp = os.environ.get("ICAE_ADMIN_MOT_DE_PASSE")
    return _controler(os.environ.get("ICAE_ADMIN_IDENTIFIANT") or "admin", mdp) if mdp else None


def _lire() -> dict:
    p = chemin_comptes()
    if p.exists():
        tous = json.loads(p.read_text(encoding="utf-8"))["utilisateurs"]
    else:
        tous = json.loads(os.environ.get("ICAE_COMPTES") or '{"utilisateurs": {}}')["utilisateurs"]
    ident = _admin_du_secret()
    if ident:
        tous[ident] = _admin_secret(os.environ["ICAE_ADMIN_MOT_DE_PASSE"])
    return tous


def _sans_admin_du_secret(tous: dict) -> dict:
    ident = _admin_du_secret()
    return {k: c for k, c in tous.items() if k != ident}


@functools.lru_cache(maxsize=1)
def _admin_secret(mot_de_passe: str) -> dict:
    """Administrateur défini par variable secrète. Le mot de passe se change dans la variable."""
    sel = secrets.token_hex(16)
    return {"nom": "Administrateur", "admin": True, "entites": ENTITES, "sel": sel,
            "empreinte": _empreinte(mot_de_passe, sel)}


def exporter() -> str:
    """Contenu à placer dans la variable secrète ICAE_COMPTES (empreintes, sans mot de passe)."""
    return json.dumps({"utilisateurs": _sans_admin_du_secret(_lire())}, ensure_ascii=False)


def _ecrire(comptes: dict) -> None:
    p = chemin_comptes()
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=p.parent, suffix=".tmp")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump({"utilisateurs": _sans_admin_du_secret(comptes)}, f, ensure_ascii=False, indent=2)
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


def _refuser_trop_simple(mot_de_passe: str, identifiant: str) -> None:
    m = mot_de_passe.lower()
    if m in TROP_SIMPLES or m.isdigit() or len(set(m)) < 4 or identifiant in m:
        raise ValueError("Mot de passe trop simple : évitez les suites de chiffres, les mots courants "
                         "et l'identifiant. Une phrase courte convient bien.")


def comptes() -> dict:
    """{identifiant: {nom, admin, entites}}, sans les empreintes."""
    return {k: {c: v[c] for c in ("nom", "admin", "entites")} for k, v in _lire().items()}


def enregistrer(identifiant: str, nom: str, entites: list, admin: bool = False,
                mot_de_passe: str | None = None) -> str:
    """Crée ou modifie un compte. Mot de passe None : inchangé."""
    identifiant = _controler(identifiant, mot_de_passe)
    if mot_de_passe is not None:
        _refuser_trop_simple(mot_de_passe, identifiant)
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


def _reserver_essai(identifiant: str, poste: str) -> float:
    """Compte l'essai AVANT de vérifier le mot de passe : des essais simultanés comptent tous.

    Lève ValueError si une limite est atteinte. Retourne la date de l'essai.
    """
    t = time.time()
    with _verrou_essais:
        for cle in [c for c, d in _essais.items() if t - d[-1] > LIMITE_COMPTE[1]]:
            del _essais[cle]
        cles = [((identifiant, poste), *LIMITE_POSTE), ((identifiant, None), *LIMITE_COMPTE)]
        for cle, maximum, duree in cles:
            recents = [x for x in _essais.get(cle, []) if t - x < duree]
            if len(recents) >= maximum:
                raise ValueError("Trop de tentatives. Réessayez dans "
                                 f"{int(duree - (t - recents[0])) + 1} s.")
        for cle, _, duree in cles:
            _essais[cle] = [x for x in _essais.get(cle, []) if t - x < duree] + [t]
    return t


def verifier(identifiant: str, mot_de_passe: str, poste: str = "") -> bool:
    """Vrai si le mot de passe est correct. Lève ValueError après trop d'essais.

    poste : adresse du visiteur, si elle est connue.
    """
    identifiant = str(identifiant).strip().lower()[:40]
    t = _reserver_essai(identifiant, poste)
    compte = _lire().get(identifiant)
    # Même durée de calcul que le compte existe ou non
    attendu = compte["empreinte"] if compte else "0" * 128
    with _calculs:
        calcule = _empreinte(mot_de_passe[:200], compte["sel"] if compte else "00" * 16)
    if hmac.compare_digest(attendu, calcule) and compte:
        with _verrou_essais:
            _essais.pop((identifiant, poste), None)
            reste = [x for x in _essais.get((identifiant, None), []) if x != t]
            _essais[(identifiant, None)] = reste
            if not reste:
                del _essais[(identifiant, None)]
        return True
    return False


def jeton(identifiant: str | None) -> str | None:
    """Marque du mot de passe actuel : elle change avec lui, ce qui ferme les sessions ouvertes."""
    compte = _lire().get(identifiant) if identifiant else None
    return hashlib.sha256(compte["empreinte"].encode()).hexdigest() if compte else None


def droits(identifiant: str | None) -> dict | None:
    """Droits actuels du compte (relus à chaque appel), None s'il n'existe plus."""
    compte = comptes().get(identifiant) if identifiant else None
    if compte is None:
        return None
    entites = ENTITES if compte["admin"] else compte["entites"]
    return {**compte, "entites": list(entites),
            "pays": [e for e in entites if e != "CEMAC"], "cemac": "CEMAC" in entites}

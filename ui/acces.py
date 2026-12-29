"""Connexion et contrôle des droits dans l'interface."""
import streamlit as st

from config import CLOUD_MODE, nom_pays
from core import acces
from ui import envois


def _connecter(identifiant: str) -> None:
    # Aucune donnée de la session précédente ne doit rester visible
    st.session_state.clear()
    st.session_state["utilisateur"] = identifiant
    st.session_state["jeton"] = acces.jeton(identifiant)
    envois.autoriser()


def deconnecter() -> None:
    st.session_state.clear()
    envois.interdire()


def _poste() -> str:
    """Adresse du visiteur, telle que la transmet le serveur ; vide si elle est inconnue."""
    try:
        return str(st.context.headers.get("X-Forwarded-For") or st.context.ip_address or "")[:200]
    except Exception:
        return ""


def _premier_compte() -> None:
    if CLOUD_MODE:
        st.title("Application à configurer")
        st.info("Aucun compte n'est défini. Le propriétaire du Space doit ajouter le secret "
                "**ICAE_ADMIN_MOT_DE_PASSE** (au moins 8 caractères) dans *Settings → Variables and "
                "secrets*. L'application redémarre ensuite, et l'identifiant est **admin**.")
        return
    st.title("Première ouverture")
    st.write("Aucun compte n'existe encore. Créez le compte **administrateur** : il a accès "
             "à tous les pays et à la CEMAC, et il crée les autres comptes.")
    with st.form("premier_compte"):
        nom = st.text_input("Nom affiché")
        ident = st.text_input("Identifiant")
        mdp = st.text_input("Mot de passe", type="password",
                            help=f"Au moins {acces.LONGUEUR_MIN} caractères")
        mdp2 = st.text_input("Confirmez le mot de passe", type="password")
        if st.form_submit_button("Créer le compte administrateur", type="primary"):
            if mdp != mdp2:
                st.error("Les deux mots de passe sont différents.")
            else:
                try:
                    _connecter(acces.creer_premier_admin(ident, nom, mdp))
                    st.rerun()
                except ValueError as e:
                    st.error(str(e))


def _formulaire_connexion() -> None:
    st.title("Connexion")
    with st.form("connexion"):
        ident = st.text_input("Identifiant")
        mdp = st.text_input("Mot de passe", type="password")
        if st.form_submit_button("Se connecter", type="primary"):
            try:
                if acces.verifier(ident, mdp, _poste()):
                    _connecter(ident.strip().lower())
                    st.rerun()
                st.error("Identifiant ou mot de passe incorrect.")
            except ValueError as e:
                st.error(str(e))
    st.caption("Mot de passe oublié : l'administrateur peut en définir un nouveau.")


def exiger_connexion() -> dict:
    """Droits de l'utilisateur connecté. Affiche la connexion et s'arrête sinon."""
    utilisateur = st.session_state.get("utilisateur")
    droits = acces.droits(utilisateur)
    if droits is not None and acces.jeton(utilisateur) != st.session_state.get("jeton"):
        deconnecter()                    # mot de passe changé depuis l'ouverture de la session
        droits = None
        st.info("Le mot de passe de ce compte a changé. Connectez-vous de nouveau.")
    if droits is None:
        try:
            existe = bool(acces.comptes())
        except (ValueError, KeyError):
            st.error("Les comptes n'ont pas pu être lus : vérifiez les variables secrètes "
                     "ICAE_ADMIN_MOT_DE_PASSE (au moins 8 caractères) et ICAE_COMPTES, puis le fichier "
                     "comptes.json.")
            st.stop()
        if existe:
            _formulaire_connexion()
        else:
            _premier_compte()
        st.stop()
    st.session_state["droits"] = droits
    return droits


def pays_autorises() -> list:
    return st.session_state["droits"]["pays"]


def acces_cemac() -> bool:
    return st.session_state["droits"]["cemac"]


def controler_pays(code: str) -> None:
    """Arrête la page si l'utilisateur n'a pas accès à ce pays."""
    if code not in pays_autorises():
        st.error(f"🔒 Votre compte n'a pas accès aux données de ce pays : {nom_pays(code)}. "
                 "Adressez-vous à l'administrateur.")
        st.stop()

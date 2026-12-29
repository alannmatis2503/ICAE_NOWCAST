"""Gestion des accès (administrateurs)."""
import pandas as pd
import streamlit as st

from config import CLOUD_MODE, etiquette_pays
from core import acces

if not st.session_state["droits"]["admin"]:
    st.error("🔒 Page réservée aux administrateurs.")
    st.stop()

st.title("🔐 Gestion des accès")
st.write("Chaque compte ouvre les données d'un ou plusieurs pays, et éventuellement "
         "l'agrégat CEMAC (Module 4 et note CEMAC). Un administrateur a tous les accès.")

message = st.session_state.pop("_message_acces", None)
if message:
    st.success(message)

comptes = acces.comptes()
st.dataframe(pd.DataFrame([
    {"Identifiant": k, "Nom": c["nom"], "Administrateur": "Oui" if c["admin"] else "Non",
     "Accès": "Tous" if c["admin"] else ", ".join(c["entites"]) or "Aucun"}
    for k, c in comptes.items()]), hide_index=True, width="stretch")

NOUVEAU = "➕ Nouveau compte"
choix = st.selectbox("Compte à créer ou à modifier", [NOUVEAU] + list(comptes))
c = comptes.get(choix, {"nom": "", "admin": False, "entites": []})
creation = choix == NOUVEAU

# Clé renouvelée après chaque enregistrement : le formulaire repart vide, sans les accès précédents
n = st.session_state.get("_n_acces", 0)
with st.form(f"compte_{choix}_{n}"):
    ident = st.text_input("Identifiant", value="" if creation else choix,
                          disabled=not creation, key=f"a_id_{choix}_{n}")
    nom = st.text_input("Nom affiché", value=c["nom"], key=f"a_nom_{choix}_{n}")
    entites = st.multiselect("Accès", acces.ENTITES, default=c["entites"],
                             format_func=etiquette_pays, key=f"a_ent_{choix}_{n}")
    admin = st.checkbox("Administrateur", value=c["admin"], key=f"a_adm_{choix}_{n}")
    mdp = st.text_input("Mot de passe" if creation else
                        "Nouveau mot de passe (laisser vide pour ne pas le changer)",
                        type="password", key=f"a_mdp_{choix}_{n}")
    if st.form_submit_button("Enregistrer", type="primary"):
        try:
            if creation and ident.strip().lower() in comptes:
                raise ValueError("Cet identifiant existe déjà.")
            enregistre = acces.enregistrer(ident, nom, entites, admin, mdp or None)
            if enregistre == st.session_state["utilisateur"]:
                st.session_state["jeton"] = acces.jeton(enregistre)     # reste connecté
            st.session_state["_n_acces"] = n + 1
            st.session_state["_message_acces"] = f"✅ Compte « {ident} » enregistré."
            st.rerun()
        except ValueError as e:
            st.error(str(e))

if not creation and choix != st.session_state["utilisateur"]:
    if st.checkbox(f"Je confirme la suppression du compte « {choix} »", key=f"conf_{choix}"):
        if st.button("Supprimer ce compte"):
            try:
                acces.supprimer(choix)
                st.session_state["_message_acces"] = f"Compte « {choix} » supprimé."
                st.rerun()
            except ValueError as e:
                st.error(str(e))

if acces.stockage_durable():
    st.info("Les comptes créés ici sont **conservés automatiquement**, même quand l'application redémarre. "
            "Le mot de passe du compte défini par le secret **ICAE_ADMIN_MOT_DE_PASSE** se change dans "
            "ce secret, pas ici.")
elif CLOUD_MODE:
    st.warning("En ligne, les comptes créés ici sont effacés au redémarrage du Space. Pour les "
               "conserver, copiez le texte ci-dessous dans le secret **ICAE_COMPTES** (*Settings → "
               "Variables and secrets*). Il contient les empreintes des mots de passe : ne le "
               "publiez pas.")
    with st.expander("Texte à copier dans ICAE_COMPTES"):
        st.code(acces.exporter(), language=None, wrap_lines=True)

st.info("Ces droits limitent ce que chacun peut faire **dans l'application**. Ils ne protègent "
        "pas les fichiers Excel eux-mêmes. Si chacun installe l'application sur son poste, "
        "il peut s'y créer un compte administrateur : protégez alors le dossier des classeurs "
        "avec Windows ou le réseau. Pour un vrai cloisonnement, installez-la sur un seul serveur.")

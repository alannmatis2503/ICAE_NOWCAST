"""Composants d'interface réutilisables."""
import traceback

import streamlit as st

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def telecharger(label: str, nom: str, fabrique, cle: str, version, mime: str = MIME_XLSX,
                type_: str = "primary") -> None:
    """Téléchargement en un clic.

    fabrique : fonction sans argument qui produit le fichier. Elle n'est appelée
    qu'une fois par `version` du contenu ; une erreur est affichée, jamais masquée.
    """
    memoire = st.session_state.setdefault("_fichiers", {})
    if memoire.get(cle, (None,))[0] != version:
        try:
            with st.spinner("Préparation du fichier…"):
                memoire[cle] = (version, fabrique())
        except Exception as e:
            st.error(f"Le fichier « {nom} » n'a pas pu être produit : {e}")
            with st.expander("Détails techniques"):
                st.code(traceback.format_exc())
            return
    st.download_button(label, data=memoire[cle][1], file_name=nom, mime=mime,
                       key=f"dl_{cle}", type=type_, on_click="ignore")


def erreur_calcul(e: Exception, titre: str = "Calcul impossible") -> None:
    """Message lisible pour une erreur prévue, détails pour une erreur inattendue."""
    st.error(f"❌ {titre} : {e}")
    if not isinstance(e, ValueError):
        with st.expander("Détails techniques"):
            st.code(traceback.format_exc())

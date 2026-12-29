"""Styles CSS personnalisés."""

CUSTOM_CSS = """
<style>
    /* En-tête */
    .main .block-container { padding-top: 1rem; }
    
    /* Tableaux */
    .stDataFrame { font-size: 0.85rem; }
    
    /* Couleurs historique / prévision */
    .hist-cell { background-color: #DCE6F1; color: #1F4E79; }
    .fcst-cell { background-color: #FDE9D9; color: #E26B0A; font-weight: bold; }
    
    /* Métriques */
    .metric-good { color: #28a745; font-weight: bold; }
    .metric-ok { color: #ffc107; font-weight: bold; }
    .metric-bad { color: #dc3545; font-weight: bold; }
    
    /* Sidebar */
    [data-testid="stSidebar"] { min-width: 280px; }
    
    /* Contraste suffisant pour les textes secondaires */
    [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: #595959; opacity: 1; }

    /* « Missing Submit Button », affiché en anglais le temps que le bouton se charge.
       Les messages de l'application, eux, sont dans un stElementContainer. */
    [data-testid="stForm"] :not([data-testid="stElementContainer"]) > .stAlert { display: none; }

    /* Titres */
    h1 { color: #1F4E79; }
    h2 { color: #2E75B6; border-bottom: 2px solid #2E75B6; padding-bottom: 5px; }
</style>
"""


def inject_css():
    """Injecte le CSS personnalisé dans la page."""
    import streamlit as st
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
    # Streamlit déclare ses pages en anglais : le navigateur proposait de les traduire
    with st.sidebar:
        st.html("<script>document.documentElement.lang = 'fr'</script>",
                unsafe_allow_javascript=True)

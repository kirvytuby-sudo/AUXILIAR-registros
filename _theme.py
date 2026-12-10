"""
_theme.py — Tema compartido para todas las páginas del Auxiliar de Registros.

Paleta unificada:
  Primary:       #DB2777  (blue-600)
  Primary dark:  #0F2A52  (blue-700)  — headers, status bars
  Primary mid:   #EC4899  (blue-500)  — elementos secundarios, hover
  Light border:  #C7D5EE  (blue-200)  — bordes, separadores
  Pale bg:       #F4F7FC  (blue-50)   — fondos de campos
  Page bg:       #F0F6FF              — fondo de página

Uso:
    import _theme
    _theme.aplicar_header("💼 Pagos Bancarios", "PDF → Excel consolidado")
"""
import streamlit as st

_BASE_CSS = """
<style>
/* ══════════════════════════════════════════════════
   FONDO Y SUPERFICIE
   ══════════════════════════════════════════════════ */
[data-testid="stAppViewContainer"] { background: #F4F7FC; }
[data-testid="stSidebar"]          { background: #0F2A52; }
[data-testid="stSidebar"] * { color: #BFD4F2 !important; }
[data-testid="stSidebar"] [data-testid="stNavLink"] {
    border-radius: 8px !important;
    font-weight: 500 !important;
}
[data-testid="stSidebar"] [data-testid="stNavLink"]:hover {
    background: rgba(236,72,153,.22) !important;
    border-radius: 8px !important;
    color: #FFFFFF !important;
}
[data-testid="stSidebar"] [data-testid="stNavLink"][aria-current="page"] {
    background: #EC4899 !important;
    border-radius: 8px !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
}
[data-testid="stSidebar"] [data-testid="stNavLink"][aria-current="page"] * {
    color: #FFFFFF !important;
}
[data-testid="stNavSectionHeader"] p,
[data-testid="stNavSectionHeader"] span {
    color: #F9A8D4 !important;
}

/* ══════════════════════════════════════════════════
   ANIMACIONES GLOBALES
   ══════════════════════════════════════════════════ */
@keyframes _fi  { from{opacity:0}                              to{opacity:1} }
@keyframes _fiu { from{opacity:0;transform:translateY(14px)}  to{opacity:1;transform:translateY(0)} }
@keyframes _hdr { from{opacity:0;transform:translateY(-8px) scale(.99)} to{opacity:1;transform:translateY(0) scale(1)} }
@keyframes _sid { from{opacity:0;transform:translateX(-8px)}  to{opacity:1;transform:translateX(0)} }

section[data-testid="stMain"] > div:first-child { animation: _fi .4s ease both; }
div[data-baseweb="tab-panel"]                    { animation: _fiu .30s ease both; }
div[data-testid="stAlert"]                       { animation: _sid .32s ease both; }

/* ══════════════════════════════════════════════════
   HEADER DE MÓDULO
   ══════════════════════════════════════════════════ */
.page-header {
    background: linear-gradient(135deg, #0F2A52 0%, #1E3A8A 100%);
    padding: 16px 26px;
    border-radius: 10px;
    margin-bottom: 18px;
    box-shadow: 0 4px 16px rgba(29,78,216,.18);
    animation: _hdr .40s cubic-bezier(.22,.61,.36,1) both;
    transition: box-shadow .22s;
}
.page-header:hover { box-shadow: 0 8px 28px rgba(29,78,216,.28); }
.page-header h1 {
    margin: 0;
    font-size: 1.45rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: .2px;
}
.page-header p {
    margin: 4px 0 0;
    font-size: .88rem;
    color: #BFD4F2;
}

/* ══════════════════════════════════════════════════
   BOTONES
   ══════════════════════════════════════════════════ */
button[data-testid="baseButton-primary"] {
    background: #DB2777 !important;
    border: none !important;
    color: #fff !important;
    font-weight: 600 !important;
    border-radius: 8px !important;
    transition: background .15s, transform .15s, box-shadow .15s !important;
}
button[data-testid="baseButton-primary"]:hover {
    background: #BE185D !important;
    transform: translateY(-2px) !important;
    box-shadow: 0 4px 14px rgba(219,39,119,.32) !important;
}
button[data-testid="baseButton-secondary"],
button[data-testid="baseButton-secondaryFormSubmit"] {
    border: 1.5px solid #C7D5EE !important;
    color: #0F2A52 !important;
    background: #F4F7FC !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    transition: background .15s, border-color .15s, transform .15s, box-shadow .15s !important;
}
button[data-testid="baseButton-secondary"]:hover,
button[data-testid="baseButton-secondaryFormSubmit"]:hover {
    background: #E4ECF8 !important;
    border-color: #EC4899 !important;
    transform: translateY(-1px) !important;
    box-shadow: 0 3px 10px rgba(59,130,246,.20) !important;
}

/* ══════════════════════════════════════════════════
   FILE UPLOADER
   ══════════════════════════════════════════════════ */
section[data-testid="stFileUploadDropzone"] {
    border: 2px dashed #C7D5EE !important;
    border-radius: 10px !important;
    background: #FFFFFF !important;
    transition: border-color .20s, background .20s, box-shadow .20s !important;
}
section[data-testid="stFileUploadDropzone"]:hover {
    border-color: #EC4899 !important;
    background: #F4F7FC !important;
    box-shadow: 0 0 0 3px rgba(59,130,246,.12) !important;
}

/* ══════════════════════════════════════════════════
   MÉTRICAS
   ══════════════════════════════════════════════════ */
div[data-testid="metric-container"] {
    background: #FFFFFF;
    border: 1px solid #C7D5EE;
    border-radius: 10px;
    padding: 10px 14px !important;
    transition: transform .18s, box-shadow .18s !important;
}
div[data-testid="metric-container"]:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 4px 16px rgba(59,130,246,.14) !important;
}
div[data-testid="metric-container"] [data-testid="stMetricLabel"] {
    color: #EC4899 !important;
    font-weight: 700 !important;
    font-size: .80rem !important;
    text-transform: uppercase;
    letter-spacing: .4px;
}
div[data-testid="metric-container"] [data-testid="stMetricValue"] {
    color: #0F2A52 !important;
    font-weight: 800 !important;
}

/* ══════════════════════════════════════════════════
   EXPANDERS
   ══════════════════════════════════════════════════ */
details[data-testid="stExpander"] {
    border: 1px solid #C7D5EE !important;
    border-radius: 10px !important;
    background: #FFFFFF !important;
}
details[data-testid="stExpander"] > summary {
    color: #0F2A52 !important;
    font-weight: 600 !important;
    border-radius: 8px !important;
    transition: background .16s !important;
}
details[data-testid="stExpander"] > summary:hover {
    background: rgba(59,130,246,.07) !important;
}

/* ══════════════════════════════════════════════════
   TABS
   ══════════════════════════════════════════════════ */
button[data-baseweb="tab"] {
    font-weight: 700 !important;
    font-size: .90rem !important;
    letter-spacing: .15px;
    padding: 10px 20px !important;
    color: #64748B !important;
    transition: color .16s !important;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: #0F2A52 !important;
}
div[data-baseweb="tab-highlight"] {
    background-color: #DB2777 !important;
    height: 3px !important;
    border-radius: 3px 3px 0 0 !important;
}
div[data-baseweb="tab-border"] {
    background-color: #C7D5EE !important;
}

/* ══════════════════════════════════════════════════
   INPUTS / SELECTBOX / SLIDER
   ══════════════════════════════════════════════════ */
div[data-testid="stTextInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stSelectbox"] > div > div {
    border-color: #C7D5EE !important;
    border-radius: 8px !important;
    transition: border-color .16s, box-shadow .16s !important;
}
div[data-testid="stTextInput"] input:focus,
div[data-testid="stNumberInput"] input:focus {
    border-color: #EC4899 !important;
    box-shadow: 0 0 0 3px rgba(59,130,246,.15) !important;
}
/* Valor sobre el control: pastilla fucsia con número blanco, legible */
div[data-testid="stSlider"] [data-testid="stSliderThumbValue"],
div[data-testid="stSlider"] [data-testid="stThumbValue"] {
    background: #DB2777 !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
    font-size: .85rem !important;
    padding: 2px 8px !important;
    border-radius: 6px !important;
    min-width: 0 !important;
}
/* Extremos (mín. y máx.): texto normal, sin caja de color */
div[data-testid="stSlider"] [data-testid="stSliderTickBarMin"],
div[data-testid="stSlider"] [data-testid="stSliderTickBarMax"] {
    background: transparent !important;
    color: #0F2A52 !important;
    font-weight: 600 !important;
    font-size: .8rem !important;
}

/* ══════════════════════════════════════════════════
   DATAFRAMES Y TABLAS
   ══════════════════════════════════════════════════ */
[data-testid="stDataFrame"] { border: 1px solid #C7D5EE !important; border-radius: 8px; }
[data-testid="stDataEditor"] { border: 1.5px solid #C7D5EE !important; border-radius: 0 0 8px 8px !important; }
[data-testid="stDataEditor"] td:focus-within {
    outline: 2px solid #EC4899 !important;
    background: #F4F7FC !important;
}

/* ══════════════════════════════════════════════════
   ALERTAS
   ══════════════════════════════════════════════════ */
div[data-testid="stAlert"][data-baseweb="notification"] {
    border-radius: 8px !important;
    border-left-width: 4px !important;
}

/* ══════════════════════════════════════════════════
   SIDEBAR — NAV SECTION HEADERS
   ══════════════════════════════════════════════════ */
[data-testid="stNavSectionHeader"] {
    border-top: 1px solid rgba(249,168,212,.25) !important;
    margin-top: 10px !important;
    padding-top: 8px !important;
}
[data-testid="stNavSectionHeader"] p,
[data-testid="stNavSectionHeader"] span {
    font-size: .64rem !important;
    font-weight: 800 !important;
    text-transform: uppercase !important;
    letter-spacing: .7px !important;
    color: #F9A8D4 !important;
    opacity: 1 !important;
}

/* ══════════════════════════════════════════════════
   LINK BUTTONS
   ══════════════════════════════════════════════════ */
div[data-testid="stLinkButton"] a {
    transition: transform .16s, box-shadow .16s !important;
    border-radius: 8px !important;
}
div[data-testid="stLinkButton"] a:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 4px 14px rgba(37,99,235,.22) !important;
}

/* ══════════════════════════════════════════════════
   SCROLLBAR
   ══════════════════════════════════════════════════ */
::-webkit-scrollbar       { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: #F4F7FC; }
::-webkit-scrollbar-thumb { background: #C7D5EE; border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: #EC4899; }

/* ══════════════════════════════════════════════════
   OCULTAR MENÚ / FOOTER
   ══════════════════════════════════════════════════ */
#MainMenu { visibility: hidden; }
footer    { visibility: hidden; }
</style>
"""


def aplicar_header(titulo: str, subtitulo: str = "") -> None:
    """Renderiza el header estándar con la paleta unificada."""
    sub = f"<p>{subtitulo}</p>" if subtitulo else ""
    st.markdown(
        f"{_BASE_CSS}<div class='page-header'><h1>{titulo}</h1>{sub}</div>",
        unsafe_allow_html=True,
    )


def solo_css() -> None:
    """Aplica solo el CSS base sin header (para páginas con diseño propio)."""
    st.markdown(_BASE_CSS, unsafe_allow_html=True)

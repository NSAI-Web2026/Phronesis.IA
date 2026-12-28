# -*- coding: utf-8 -*-
"""Phronesis.IA — Rien n'est trop complexe."""

import io
import os
from pathlib import Path

import streamlit as st

try:
    from google import genai
    from google.genai import types
except Exception:
    genai = None
    types = None

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    from docx import Document
except Exception:
    Document = None


# ============================================================
# CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Phronesis.IA — Rien n'est trop complexe",
    page_icon="🌌",
    layout="wide",
    initial_sidebar_state="expanded",
)

APP_NAME = "Phronesis.IA"
TAGLINE = "RIEN N'EST TROP COMPLEXE"
FLASH_MODEL = "gemini-2.5-flash"
PRO_MODEL = "gemini-2.5-pro"

SESSION_LIMIT = 20
COMPLEX_SESSION_LIMIT = 5
SEARCH_SESSION_LIMIT = 8
MAX_FILE_MB = 15

BASE_DIR = Path(__file__).parent
LOGO_PATH = BASE_DIR / "Phronesis_IA_LOGO.png"
ICON_PATH = BASE_DIR / "Phronesis_IA_ICON.png"

LANGUAGES = [
    "Français", "English", "Español", "Deutsch", "Italiano", "Português",
    "Nederlands", "العربية", "中文", "日本語", "한국어", "Русский",
    "Türkçe", "हिन्दी", "বাংলা", "اردو", "فارسی", "Ελληνικά",
    "עברית", "Polski", "Українська", "Română", "Magyar", "Čeština",
    "Slovenčina", "Български", "Српски", "Hrvatski", "Slovenščina",
    "Dansk", "Svenska", "Norsk", "Suomi", "Íslenska", "ไทย",
    "Tiếng Việt", "Bahasa Indonesia", "Bahasa Melayu", "Filipino",
    "Kiswahili", "Afrikaans", "Shqip", "Հայերեն", "ქართული",
    "Azərbaycanca", "Қазақша", "O‘zbekcha", "नेपाली", "मराठी",
    "தமிழ்", "తెలుగు", "ಕನ್ನಡ", "മലയാളം", "ગુજરાતી", "ਪੰਜਾਬੀ",
    "Català", "Euskara", "Galego",
]

UI = {
    "Français": {
        "language": "Langue des réponses", "mode": "Mode de réflexion",
        "normal": "Normal", "complex": "Complexe", "search": "Recherche Web",
        "upload": "Ajouter des fichiers", "new": "Nouvelle conversation",
        "clear": "Effacer l'historique", "history": "Conversations récentes",
        "welcome": "Que souhaitez-vous accomplir aujourd'hui ?",
        "placeholder": "Posez votre question à Phronesis.IA…",
        "send_hint": "Entrée pour envoyer • Maj + Entrée pour aller à la ligne",
        "normal_left": "Questions restantes en mode Normal",
        "complex_left": "Questions restantes en mode Complexe",
        "search_left": "Recherches Web restantes",
        "file_help": "PDF, DOCX, TXT, MD, CSV ou images — 15 Mo maximum par fichier.",
        "no_key": "La configuration du service IA est indisponible. Réessayez plus tard.",
        "error": "Une erreur est survenue pendant la génération de la réponse.",
        "limit_normal": "Limite du mode Normal atteinte pour cette session.",
        "limit_complex": "Limite du mode Complexe atteinte pour cette session.",
        "limit_search": "Limite de recherches Web atteinte pour cette session.",
        "file_error": "Impossible de lire le fichier",
        "footer": "Phronesis.IA • Rien n'est trop complexe.",
        "quick": "Actions rapides",
        "summarize": "Résumer", "explain": "Expliquer simplement",
        "ideas": "Trouver des idées",
    },
    "English": {
        "language": "Response language", "mode": "Reasoning mode",
        "normal": "Normal", "complex": "Complex", "search": "Web search",
        "upload": "Add files", "new": "New conversation",
        "clear": "Clear history", "history": "Recent conversations",
        "welcome": "What would you like to accomplish today?",
        "placeholder": "Ask Phronesis.IA anything…",
        "send_hint": "Enter to send • Shift + Enter for a new line",
        "normal_left": "Normal questions remaining",
        "complex_left": "Complex questions remaining",
        "search_left": "Web searches remaining",
        "file_help": "PDF, DOCX, TXT, MD, CSV or images — 15 MB maximum per file.",
        "no_key": "The AI service is not configured. Please try again later.",
        "error": "An error occurred while generating the answer.",
        "limit_normal": "The Normal mode limit has been reached for this session.",
        "limit_complex": "The Complex mode limit has been reached for this session.",
        "limit_search": "The Web search limit has been reached for this session.",
        "file_error": "Unable to read file",
        "footer": "Phronesis.IA • Nothing is too complex.",
        "quick": "Quick actions", "summarize": "Summarize",
        "explain": "Explain simply", "ideas": "Generate ideas",
    },
    "Español": {
        "language": "Idioma de las respuestas", "mode": "Modo de razonamiento",
        "normal": "Normal", "complex": "Complejo", "search": "Búsqueda web",
        "upload": "Añadir archivos", "new": "Nueva conversación",
        "clear": "Borrar historial", "history": "Conversaciones recientes",
        "welcome": "¿Qué te gustaría conseguir hoy?",
        "placeholder": "Haz tu pregunta a Phronesis.IA…",
        "send_hint": "Enter para enviar • Mayús + Enter para una nueva línea",
        "normal_left": "Preguntas restantes en modo Normal",
        "complex_left": "Preguntas restantes en modo Complejo",
        "search_left": "Búsquedas web restantes",
        "file_help": "PDF, DOCX, TXT, MD, CSV o imágenes — máximo 15 MB por archivo.",
        "no_key": "El servicio de IA no está configurado. Inténtalo más tarde.",
        "error": "Se produjo un error al generar la respuesta.",
        "limit_normal": "Se alcanzó el límite del modo Normal en esta sesión.",
        "limit_complex": "Se alcanzó el límite del modo Complejo en esta sesión.",
        "limit_search": "Se alcanzó el límite de búsquedas web en esta sesión.",
        "file_error": "No se puede leer el archivo",
        "footer": "Phronesis.IA • Nada es demasiado complejo.",
        "quick": "Acciones rápidas", "summarize": "Resumir",
        "explain": "Explicar fácilmente", "ideas": "Encontrar ideas",
    },
}

SYSTEM_PROMPT = """
Tu nom est Phronesis.IA. Tu es un assistant polyvalent, rigoureux, clair et utile.
Réponds dans la langue choisie par l'utilisateur. Adapte ton niveau d'explication
à la demande. Pour les questions scolaires, explique les étapes et aide à comprendre.
N'invente jamais une source, une citation, un chiffre ou un fait. Signale clairement
les incertitudes. Si la recherche Web est activée, utilise les résultats disponibles
et distingue les informations vérifiées de tes connaissances générales.
Respecte la sécurité, la vie privée et les limites légales. Ne demande jamais à
l'utilisateur de partager une clé API, un mot de passe ou une donnée confidentielle.
"""

# ============================================================
# STYLE
# ============================================================

st.markdown(
    """
    <style>
    :root { color-scheme: dark; }
    html, body, [data-testid="stAppViewContainer"] {
        background: #020713 !important;
        color: #edf6ff !important;
    }
    [data-testid="stAppViewContainer"] {
        background-image:
          radial-gradient(circle at 12% 8%, rgba(0,132,255,.13), transparent 28%),
          radial-gradient(circle at 88% 18%, rgba(0,75,180,.12), transparent 25%) !important;
    }
    [data-testid="stHeader"] {
        background: rgba(2,7,19,.92) !important;
        height: 2.8rem !important;
    }
    .block-container {
        max-width: 1180px !important;
        padding-top: 2.2rem !important;
        padding-bottom: 2rem !important;
    }
    [data-testid="stAppViewContainer"] .main .block-container:has(.ns-hero) {
        padding-top: 3.2rem !important;
    }
    .ns-brand-name {
        color: #f3f8ff;
        font-size: clamp(2.2rem, 5vw, 4.1rem);
        line-height: 1.05;
        font-weight: 850;
        letter-spacing: -.045em;
        text-shadow: 0 0 28px rgba(0,157,255,.22);
    }
    .ns-chat-brand {
        color: #eaf5ff;
        font-size: 1.08rem;
        font-weight: 800;
        letter-spacing: .04em;
        margin: 0 0 14px;
    }
    .ns-chat-brand span {
        color: #56baff;
        font-size: .68rem;
        letter-spacing: .18em;
        display: block;
        margin-top: 3px;
    }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg,#06142b 0%,#020916 100%) !important;
        border-right: 1px solid rgba(0,157,255,.35);
    }
    [data-testid="stSidebar"] * { color: #e8f4ff; }
    h1,h2,h3,p,label,span,div { }
    .ns-topbar {
        border: 1px solid rgba(0,157,255,.38);
        background: rgba(4,17,38,.78);
        border-radius: 14px;
        padding: 13px 18px;
        margin-bottom: 22px;
        color: #d9edff;
        letter-spacing: .12em;
        font-size: .78rem;
        text-align: center;
    }
    .ns-hero {
        text-align: center;
        padding: 4px 0 12px 0;
        margin: 0 auto;
        max-width: 850px;
    }
    .ns-hero img {
        width: 112px !important;
        max-width: 28vw !important;
        margin: 0 auto 10px;
        filter: drop-shadow(0 0 22px rgba(0,145,255,.24));
    }
    .ns-tagline {
        color: #54baff;
        font-size: .78rem;
        font-weight: 800;
        letter-spacing: .28em;
        margin-top: 8px;
    }
    .ns-welcome {
        color: #dceeff;
        text-align: center;
        font-size: 1.15rem;
        margin: 18px 0 24px 0;
    }
    .ns-footer {
        border-top: 1px solid rgba(0,157,255,.2);
        margin-top: 35px;
        padding-top: 16px;
        color: #7794b5;
        text-align: center;
        font-size: .78rem;
        letter-spacing: .08em;
    }
    [data-testid="stChatMessage"] {
        background: rgba(7,22,44,.68);
        border: 1px solid rgba(62,151,226,.16);
        border-radius: 14px;
        padding: 12px;
    }
    [data-testid="stChatInput"] {
        border-color: rgba(0,157,255,.45) !important;
    }
    [data-testid="stChatInput"] textarea {
        color: #f3f8ff !important;
        background: #07162b !important;
        -webkit-text-fill-color: #f3f8ff !important;
    }
    [data-testid="stChatInput"] textarea::placeholder {
        color: #91a9c5 !important;
        -webkit-text-fill-color: #91a9c5 !important;
    }
    [data-testid="stTextInput"] input,
    [data-testid="stTextArea"] textarea {
        color: #f3f8ff !important;
        background: #07162b !important;
    }
    [data-testid="stSelectbox"] label,
    [data-testid="stRadio"] label,
    [data-testid="stToggle"] label {
        color: #d9eaff !important;
    }
    [data-testid="stSelectbox"] [data-baseweb="select"] > div,
    [data-baseweb="select"] > div {
        background: #071a34 !important;
        border: 1px solid rgba(0,157,255,.5) !important;
        color: #f2f8ff !important;
    }
    [data-testid="stSelectbox"] [data-baseweb="select"] input,
    [data-testid="stSelectbox"] [data-baseweb="select"] span,
    [data-baseweb="select"] *,
    [data-baseweb="popover"] *,
    [data-baseweb="menu"] *,
    [role="listbox"] *,
    [role="option"] {
        color: #f2f8ff !important;
        -webkit-text-fill-color: #f2f8ff !important;
    }
    [data-baseweb="popover"],
    [data-baseweb="popover"] > div,
    [data-baseweb="menu"],
    [role="listbox"] {
        background: #07152b !important;
        border-color: rgba(0,157,255,.35) !important;
    }
    [role="option"] { background: #07152b !important; }
    [role="option"]:hover,
    [aria-selected="true"] { background: #12345a !important; }
    .stButton > button {
        border: 1px solid rgba(0,157,255,.5);
        background: linear-gradient(110deg,#082448,#063b69);
        color: #f3f9ff !important;
        border-radius: 10px;
        transition: .2s ease;
    }
    .stButton > button:hover {
        border-color: #42b9ff;
        background: #0b3760;
    }
    [data-testid="stFileUploader"] section {
        background: rgba(5,19,39,.65);
        border: 1px dashed rgba(0,157,255,.4);
    }
    hr { border-color: rgba(0,157,255,.2) !important; }
    @media (max-width: 700px) {
        .block-container { padding-top: 1.4rem !important; }
        [data-testid="stAppViewContainer"] .main .block-container:has(.ns-hero) {
            padding-top: 1.8rem !important;
        }
        .ns-topbar { font-size: .65rem; padding: 10px; }
        .ns-tagline { letter-spacing: .16em; }
        .ns-brand-name { font-size: 2.35rem; }
    } 
/* FORCER LE MODE SOMBRE PARTOUT */
:root {
    color-scheme: dark !important;
    background: #020713 !important;
}

html, body, .stApp,
[data-testid="stApp"],
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
[data-testid="stBottom"],
[data-testid="stBottom"] > div,
[data-testid="stChatInput"] {
    background-color: #020713 !important;
    color: #edf6ff !important;
    color-scheme: dark !important;
}

/* ZONE DE SAISIE */
[data-testid="stBottom"] {
    background: #020713 !important;
}

[data-testid="stChatInput"] {
    background: #07162b !important;
    border: 1px solid rgba(0,157,255,.5) !important;
    border-radius: 14px !important;
}

[data-testid="stChatInput"] textarea {
    background: #07162b !important;
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}

[data-testid="stChatInput"] textarea::placeholder {
    color: #91a9c5 !important;
    -webkit-text-fill-color: #91a9c5 !important;
}

/* BARRE DU BAS */
[data-testid="stBottom"] button {
    background: #0b2747 !important;
    color: white !important;
    border-color: #087dcc !important;
}

/* CORRECTION DU MENU DES LANGUES */
div[data-baseweb="popover"],
div[data-baseweb="popover"] > div,
div[data-baseweb="menu"],
div[data-baseweb="menu"] ul,
ul[role="listbox"],
li[role="option"],
div[role="option"] {
    background-color: #07152b !important;
    color: #f2f8ff !important;
    border-color: rgba(0,157,255,.4) !important;
}

li[role="option"] *,
div[role="option"] * {
    color: #f2f8ff !important;
    -webkit-text-fill-color: #f2f8ff !important;
}

li[role="option"]:hover,
li[aria-selected="true"] {
    background-color: #12345a !important;
}

/* CORRECTION DU BAS DE L'APPLICATION */
[data-testid="stBottom"],
[data-testid="stBottomBlockContainer"],
[data-testid="stBottomBlockContainer"] > div {
    background: #020713 !important;
    background-image: none !important;
    color: #edf6ff !important;
}

[data-testid="stBottom"]::before,
[data-testid="stBottomBlockContainer"]::before {
    background: #020713 !important;
}

/* ZONE DE CHAT */
[data-testid="stChatInput"],
[data-testid="stChatInput"] > div,
[data-testid="stChatInput"] form {
    background: #07162b !important;
    border-color: rgba(0,157,255,.5) !important;
    color: white !important;
}

    </style>
    """,
    unsafe_allow_html=True,
)

# ============================================================
# SESSION STATE
# ============================================================

DEFAULTS = {
    "messages": [],
    "history": [],
    "language": "Français",
    "mode": "Normal",
    "web_search": False,
    "normal_count": 0,
    "complex_count": 0,
    "search_count": 0,
    "last_error": "",
}
for key, value in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = value

lang = st.session_state.language
ui = UI.get(lang, UI["English"])


# ============================================================
# HELPERS
# ============================================================

def get_secret(name: str):
    try:
        value = st.secrets.get(name)
        if value:
            return value
    except Exception:
        pass
    return os.getenv(name)


@st.cache_resource(show_spinner=False)
def create_client():
    api_key = get_secret("GEMINI_API_KEY")
    if not api_key or genai is None:
        return None
    try:
        if types is not None:
            try:
                return genai.Client(
                    api_key=api_key,
                    http_options=types.HttpOptions(timeout=60000),
                )
            except Exception:
                pass
        return genai.Client(api_key=api_key)
    except Exception:
        return None


def extract_file_content(uploaded_file):
    """Return readable text or a Gemini image part."""
    name = uploaded_file.name
    suffix = Path(name).suffix.lower()
    data = uploaded_file.getvalue()

    if len(data) > MAX_FILE_MB * 1024 * 1024:
        raise ValueError(f"{name} dépasse la limite de {MAX_FILE_MB} Mo.")

    if suffix in {".txt", ".md", ".csv"}:
        return f"\n\n--- Fichier : {name} ---\n" + data.decode("utf-8", errors="replace")

    if suffix == ".pdf":
        if PdfReader is None:
            raise ValueError("Le module pypdf n'est pas installé.")
        reader = PdfReader(io.BytesIO(data))
        pages = []
        for number, page in enumerate(reader.pages, start=1):
            pages.append(f"[Page {number}]\n{page.extract_text() or ''}")
        return f"\n\n--- PDF : {name} ---\n" + "\n".join(pages)

    if suffix == ".docx":
        if Document is None:
            raise ValueError("Le module python-docx n'est pas installé.")
        doc = Document(io.BytesIO(data))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" | ".join(cell.text.strip() for cell in row.cells))
        return f"\n\n--- DOCX : {name} ---\n" + "\n".join(parts)

    if suffix in {".png", ".jpg", ".jpeg", ".webp"}:
        if types is None:
            raise ValueError("Le traitement des images n'est pas disponible.")
        mime = {
            ".png": "image/png", ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg", ".webp": "image/webp",
        }[suffix]
        return types.Part.from_bytes(data=data, mime_type=mime)

    raise ValueError(f"Format non pris en charge : {suffix}")


def build_contents(user_prompt, attachment_parts):
    contents = []

    # Le message actuel a déjà été ajouté à session_state.messages
    # avant l'appel à cette fonction : on l'exclut de l'historique
    # pour éviter d'envoyer la question deux fois à Gemini.
    history = st.session_state.messages
    if (
        history
        and history[-1].get("role") == "user"
        and history[-1].get("content") == user_prompt
    ):
        history = history[:-1]

    for message in history[-12:]:
        role = "user" if message["role"] == "user" else "model"
        contents.append({"role": role, "parts": [{"text": message["content"]}]})

    user_parts = [{"text": user_prompt}]
    for item in attachment_parts:
        if isinstance(item, str):
            user_parts.append({"text": item})
        else:
            user_parts.append(item)
    contents.append({"role": "user", "parts": user_parts})
    return contents


def generate_answer(client, user_prompt, attachment_parts, use_search):
    model = PRO_MODEL if st.session_state.mode == "Complex" else FLASH_MODEL
    contents = build_contents(user_prompt, attachment_parts)

    config_kwargs = {
        "system_instruction": (
            SYSTEM_PROMPT
            + "\nLangue de réponse demandée : "
            + st.session_state.language
            + "."
        ),
        "temperature": 0.7,
    }

    try:
        if use_search:
            if types is None:
                raise RuntimeError("La recherche Web n'est pas disponible dans cette version.")
            config_kwargs["tools"] = [types.Tool(google_search=types.GoogleSearch())]

        config = types.GenerateContentConfig(**config_kwargs) if types else None
        response = client.models.generate_content(
            model=model,
            contents=contents,
            config=config,
        )
        answer = getattr(response, "text", None)
        if not answer:
            answer = "Je n'ai pas pu produire de réponse exploitable. Essaie de reformuler."
        return answer, bool(use_search)
    except Exception as exc:
        # If the Google Search tool is unsupported, retry once without it.
        message = str(exc).lower()
        search_related = use_search and any(
            term in message for term in
            ("google_search", "google search", "unsupported tool",
             "tool is not supported", "tools are not supported",
             "unknown field", "unexpected keyword")
        )
        if search_related:
            try:
                config_kwargs.pop("tools", None)
                config = types.GenerateContentConfig(**config_kwargs) if types else None
                response = client.models.generate_content(
                    model=model,
                    contents=contents,
                    config=config,
                )
                answer = getattr(response, "text", None) or "Je n'ai pas pu produire de réponse exploitable."
                return answer, False
            except Exception as retry_exc:
                raise retry_exc
        raise


def get_error_message(exc):
    message = str(exc).lower()
    if "429" in message or "resource_exhausted" in message or "quota" in message:
        return "Le service a atteint sa limite temporaire. Réessaie un peu plus tard."
    if "api key" in message or "api_key" in message or "unauthorized" in message:
        return "La configuration du service est incorrecte. Contacte l'administrateur de l'application."
    if "404" in message or "not_found" in message:
        return "Le modèle demandé n'est pas disponible. Vérifie la configuration du modèle."
    return f"{ui['error']} ({type(exc).__name__})"


def start_new_conversation():
    if st.session_state.messages:
        st.session_state.history.insert(
            0, st.session_state.messages.copy()
        )
        st.session_state.history = st.session_state.history[:10]
    st.session_state.messages = []


# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:
    if ICON_PATH.exists():
        st.image(str(ICON_PATH), width=86)
    st.markdown(f"### {APP_NAME}")
    st.caption(TAGLINE)
    st.divider()

    selected_language = st.selectbox(
        ui["language"],
        LANGUAGES,
        index=LANGUAGES.index(st.session_state.language)
        if st.session_state.language in LANGUAGES else 0,
    )
    if selected_language != st.session_state.language:
        st.session_state.language = selected_language
        st.rerun()

    lang = st.session_state.language
    ui = UI.get(lang, UI["English"])

    st.markdown(f"**{ui['mode']}**")
    mode_choice = st.radio(
        "mode_choice",
        [ui["normal"], ui["complex"]],
        index=0 if st.session_state.mode == "Normal" else 1,
        label_visibility="collapsed",
    )
    st.session_state.mode = "Normal" if mode_choice == ui["normal"] else "Complex"

    st.toggle(ui["search"], key="web_search")
    st.caption(
        f"{ui['normal_left']} : "
        f"{max(0, SESSION_LIMIT - st.session_state.normal_count)}/"
        f"{SESSION_LIMIT}"
    )
    st.caption(
        f"{ui['complex_left']} : "
        f"{max(0, COMPLEX_SESSION_LIMIT - st.session_state.complex_count)}/"
        f"{COMPLEX_SESSION_LIMIT}"
    )
    st.caption(
        f"{ui['search_left']} : "
        f"{max(0, SEARCH_SESSION_LIMIT - st.session_state.search_count)}/"
        f"{SEARCH_SESSION_LIMIT}"
    )

    st.divider()
    st.markdown(f"**{ui['upload']}**")
    uploaded_files = st.file_uploader(
        ui["file_help"],
        type=["png", "jpg", "jpeg", "webp", "pdf", "txt", "md", "csv", "docx"],
        accept_multiple_files=True,
        help=ui["file_help"],
    )

    st.divider()
    if st.button(ui["new"], use_container_width=True):
        start_new_conversation()
        st.rerun()

    if st.button(ui["clear"], use_container_width=True):
        st.session_state.messages = []
        st.session_state.history = []
        st.rerun()

    if st.session_state.history:
        st.markdown(f"**{ui['history']}**")
        for index, conversation in enumerate(st.session_state.history):
            first_user = next(
                (m["content"] for m in conversation if m["role"] == "user"),
                "Conversation",
            )
            label = first_user[:32] + ("…" if len(first_user) > 32 else "")
            if st.button(label, key=f"history_{index}", use_container_width=True):
                current = st.session_state.messages
                if current:
                    st.session_state.history.insert(0, current.copy())
                st.session_state.messages = conversation.copy()
                st.session_state.history.pop(index + (1 if current else 0))
                st.rerun()


# ============================================================
# MAIN INTERFACE
# ============================================================

if st.session_state.messages:
    # Compact conversation header; the large welcome branding is hidden
    # after the first user message.
    st.markdown(
        f'<div class="ns-chat-brand">{APP_NAME}'
        f'<span>{TAGLINE}</span></div>',
        unsafe_allow_html=True,
    )
else:
    # Use the icon instead of the old logo artwork containing the old slogan.
    st.markdown('<div class="ns-hero">', unsafe_allow_html=True)
    if ICON_PATH.exists():
        st.image(str(ICON_PATH), width=112)
    st.markdown(
        f'<div class="ns-brand-name">{APP_NAME}</div>'
        f'<div class="ns-tagline">{TAGLINE}</div>',
        unsafe_allow_html=True,
    )
    st.markdown('</div>', unsafe_allow_html=True)
    st.markdown(
        f'<div class="ns-welcome">{ui["welcome"]}</div>',
        unsafe_allow_html=True,
    )
    st.markdown(f"**{ui['quick']}**")
    quick_cols = st.columns(3)
    quick_prompts = [
        (ui["summarize"], "Aide-moi à résumer un sujet clairement."),
        (ui["explain"], "Explique-moi simplement un sujet difficile."),
        (ui["ideas"], "Aide-moi à trouver des idées originales."),
    ]
    for col, (label, prompt_text) in zip(quick_cols, quick_prompts):
        with col:
            if st.button(label, use_container_width=True):
                st.session_state["quick_prompt"] = prompt_text
                st.rerun()

# Conversation transcript
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])

prompt = st.chat_input(ui["placeholder"])
quick_prompt = st.session_state.pop("quick_prompt", "")
user_prompt = quick_prompt or prompt

if user_prompt:
    mode = st.session_state.mode
    search_enabled = bool(st.session_state.web_search)

    if mode == "Normal" and st.session_state.normal_count >= SESSION_LIMIT:
        st.warning(ui["limit_normal"])
        st.stop()
    if mode == "Complex" and st.session_state.complex_count >= COMPLEX_SESSION_LIMIT:
        st.warning(ui["limit_complex"])
        st.stop()
    if search_enabled and st.session_state.search_count >= SEARCH_SESSION_LIMIT:
        st.warning(ui["limit_search"])
        st.stop()

    client = create_client()
    if client is None:
        st.error(ui["no_key"])
        st.stop()

    attachment_parts = []
    attachment_names = []
    if uploaded_files:
        for uploaded in uploaded_files:
            try:
                attachment_parts.append(extract_file_content(uploaded))
                attachment_names.append(uploaded.name)
            except Exception as exc:
                st.error(f"{ui['file_error']} « {uploaded.name} » : {exc}")
        if uploaded_files and not attachment_parts:
            st.stop()

    st.session_state.messages.append({"role": "user", "content": user_prompt})
    with st.chat_message("user"):
        st.markdown(user_prompt)
        if attachment_names:
            st.caption("Fichiers joints : " + ", ".join(attachment_names))

    with st.chat_message("assistant"):
        with st.spinner("Phronesis.IA réfléchit…"):
            try:
                answer, search_used = generate_answer(
                    client, user_prompt, attachment_parts, search_enabled
                )
                st.markdown(answer)
                st.session_state.messages.append(
                    {"role": "assistant", "content": answer}
                )
                if mode == "Normal":
                    st.session_state.normal_count += 1
                else:
                    st.session_state.complex_count += 1
                if search_used:
                    st.session_state.search_count += 1
            except Exception as exc:
                error_text = get_error_message(exc)
                st.error(error_text)
                if st.session_state.messages and st.session_state.messages[-1]["role"] == "user":
                    st.session_state.messages.pop()

    st.rerun()

st.markdown(
    f'<div class="ns-footer">{ui["footer"]}</div>',
    unsafe_allow_html=True,
)

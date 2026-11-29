"""
NizamiScholar — Освітня Платформа ПУА
Main Streamlit Application with Multi-Project Dashboard, GovPrep AI Simulator, Student Profile, and Study Archive
"""

import streamlit as st
import streamlit.components.v1 as components
import os
import re
import io
import json
import base64
import urllib.parse
from typing import Dict, Any, Optional, List
from datetime import datetime
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

import importlib
import src.pdf_manager as pdf_manager_module
import src.academic_writer as academic_writer_module
import src.docx_sanitizer as docx_sanitizer_module
import src.docx_builder as docx_builder_module
import src.presentation_builder as presentation_builder_module
import src.project_manager as project_manager_module
import src.study_archive as study_archive_module
import src.govprep_simulator as govprep_simulator_module
import src.google_export_manager as google_export_manager_module

importlib.reload(pdf_manager_module)
importlib.reload(academic_writer_module)
importlib.reload(docx_sanitizer_module)
importlib.reload(docx_builder_module)
importlib.reload(presentation_builder_module)
importlib.reload(project_manager_module)
importlib.reload(study_archive_module)
importlib.reload(govprep_simulator_module)
importlib.reload(google_export_manager_module)

from src.pdf_manager import PDFLibrary, PDFSource
from src.google_export_manager import render_google_export_ui, save_test_exports
from src.academic_writer import AcademicWriter
from src.docx_sanitizer import DOCXSanitizer
from src.docx_builder import DocumentBuilder
from src.presentation_builder import PresentationBuilder
from src.project_manager import ProjectManager, PROJECT_TYPES
from src.study_archive import StudyArchiveManager
from src.govprep_simulator import GovPrepSimulator

def patch_streamlit_index_html():
    """Inject OpenGraph meta tags into Streamlit's static index.html so Viber/Telegram/WhatsApp display the logo preview."""
    try:
        import streamlit
        index_path = os.path.join(os.path.dirname(streamlit.__file__), "static", "index.html")
        if os.path.exists(index_path) and os.access(index_path, os.W_OK):
            with open(index_path, "r", encoding="utf-8") as f:
                content = f.read()
            if "og:image" not in content:
                og_meta = """
    <!-- Open Graph & Viber / Telegram / WhatsApp Rich Previews -->
    <meta property="og:type" content="website" />
    <meta property="og:site_name" content="NizamiScholar" />
    <meta property="og:title" content="🎓 NizamiScholar — Преміум Освітня Платформа" />
    <meta property="og:description" content="Особистий кабінет студента: курси Genius Space (AI-агенти, SMM, маркетинг), відеоплеєр та тренажери ЄДКІ." />
    <meta property="og:image" content="https://raw.githubusercontent.com/nrm190280-prog/nizamischolar/main/logo_nizamischolar.png" />
    <meta property="og:image:secure_url" content="https://raw.githubusercontent.com/nrm190280-prog/nizamischolar/main/logo_nizamischolar.png" />
    <meta property="og:image:type" content="image/png" />
    <meta property="og:image:width" content="521" />
    <meta property="og:image:height" content="225" />
    <meta name="twitter:card" content="summary_large_image" />
    <meta name="twitter:title" content="🎓 NizamiScholar — Преміум Освітня Платформа" />
    <meta name="twitter:description" content="Особистий кабінет студента: курси Genius Space, відеоплеєр та тренажери ЄДКІ." />
    <meta name="twitter:image" content="https://raw.githubusercontent.com/nrm190280-prog/nizamischolar/main/logo_nizamischolar.png" />
                """
                content = content.replace("<head>", f"<head>{og_meta}")
                with open(index_path, "w", encoding="utf-8") as f:
                    f.write(content)
    except Exception:
        pass

patch_streamlit_index_html()

# Page configuration
st.set_page_config(
    page_title="NizamiScholar — Освітня Платформа",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed"
)

STORAGE_DIR = os.path.dirname(os.path.abspath(__file__))
ENV_FILE_PATH = os.path.join(STORAGE_DIR, ".env")
import src.practice_manager as practice_manager_module
importlib.reload(practice_manager_module)
from src.practice_manager import practice_mgr, PracticeManager

COURSES_DB_PATH = os.path.join(STORAGE_DIR, "data", "courses_db.json")
STATE_FILE_PATH = os.path.join(STORAGE_DIR, ".app_state.json")

def get_nizamischolar_logo_b64() -> str:
    logo_path = os.path.join(STORAGE_DIR, "logo_nizamischolar.png")
    if os.path.exists(logo_path):
        try:
            with open(logo_path, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
        except Exception:
            pass
    return ""

def render_guest_invite_card(link_url: str = "https://nizamischolar.streamlit.app/?student=guest", compact: bool = False):
    b64_logo = get_nizamischolar_logo_b64()
    logo_h = "36px" if compact else "48px"
    logo_img_tag = f'<img src="data:image/png;base64,{b64_logo}" style="height: {logo_h}; max-height: 52px; width: auto; display: block;" alt="NizamiScholar">' if b64_logo else '<span style="font-size: 28px;">🎓</span>'
    pad = "10px 14px" if compact else "18px 22px"
    f_size = "14px" if compact else "18px"
    sub_size = "11px" if compact else "12px"
    
    html = f"""
    <a href="{link_url}" target="_blank" style="text-decoration: none; display: block; margin: 8px 0;">
        <div style="background: linear-gradient(135deg, #090d16 0%, #1e1b4b 55%, #172554 100%); 
                    border: 1.5px solid #3b82f6; 
                    border-radius: 14px; 
                    padding: {pad}; 
                    box-shadow: 0 8px 30px rgba(37, 99, 235, 0.28), 0 0 1px 1px rgba(255,255,255,0.08); 
                    display: flex; 
                    align-items: center; 
                    justify-content: space-between; 
                    gap: 14px;
                    cursor: pointer;
                    transition: transform 0.2s, box-shadow 0.2s;">
            <div style="flex-shrink: 0; background: #ffffff; padding: 6px 14px; border-radius: 10px; box-shadow: 0 4px 14px rgba(0,0,0,0.35); display: flex; align-items: center;">
                {logo_img_tag}
            </div>
            <div style="flex-grow: 1;">
                <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 2px;">
                    <span style="background: linear-gradient(90deg, #3b82f6, #6366f1); color: #ffffff; font-size: 10px; font-weight: 800; padding: 2px 7px; border-radius: 4px; text-transform: uppercase; letter-spacing: 0.5px;">🎓 VIP ГОСТЬОВИЙ ДОСТУП</span>
                    <span style="color: #10b981; font-size: 11px; font-weight: 700;">● Прямий вхід</span>
                </div>
                <div style="color: #ffffff; font-size: {f_size}; font-weight: 800; line-height: 1.2; margin-bottom: 2px;">
                    NizamiScholar · Преміальний Кабінет
                </div>
                <div style="color: #94a3b8; font-size: {sub_size};">
                    Повний доступ до курсів Genius Space, AI-агентів, маркетингу та тренажерів. Натисніть для переходу!
                </div>
            </div>
            <div style="flex-shrink: 0;">
                <div style="background: linear-gradient(135deg, #2563eb, #1d4ed8); color: #ffffff; font-weight: 700; font-size: 12px; padding: 8px 14px; border-radius: 8px; box-shadow: 0 4px 12px rgba(37, 99, 235, 0.4); display: flex; align-items: center; gap: 5px;">
                    <span>Відкрити</span>
                    <span style="font-size: 14px;">🚀</span>
                </div>
            </div>
        </div>
    </a>
    """
    st.markdown(html, unsafe_allow_html=True)

# SLOVO STUDIO TOP BAR NAVIGATION MODES (Short, Pro-Action Nouns)
MODE_COURSES = "КУРСИ"
MODE_TRAINERS = "ТРЕНАЖЕРИ"
MODE_LIBRARY = "БІБЛІОТЕКА"
MODE_PROJECTS = "ПРОЄКТИ"
MODE_THESIS = "МАГІСТЕРСЬКА"
MODE_SANITIZER = "САНІТАЙЗЕР"
MODE_SETTINGS = "НАЛАШТУВАННЯ"

APP_MODES = [
    MODE_COURSES,
    MODE_TRAINERS,
    MODE_LIBRARY,
    MODE_PROJECTS,
    MODE_THESIS,
    MODE_SANITIZER,
    MODE_SETTINGS
]

# Legacy Nav Options compatibility mapping
NAV_OPTIONS = [
    "🏠 1. ХАБ",
    "💬 2. ЧАТ",
    MODE_PROJECTS,
    MODE_TRAINERS,
    MODE_LIBRARY,
    "📚 ДЖЕРЕЛА",
    MODE_SANITIZER,
    MODE_SETTINGS,
    MODE_THESIS,
    MODE_COURSES
]

def load_app_state() -> Dict[str, Any]:
    """Loads persisted application state from disk."""
    if os.path.exists(STATE_FILE_PATH):
        try:
            with open(STATE_FILE_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_app_state(state_dict: Dict[str, Any]):
    """Persists incremental state changes to disk so page reload preserves all work."""
    try:
        existing = load_app_state()
        existing.update(state_dict)
        with open(STATE_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def load_persisted_api_key() -> str:
    if os.path.exists(ENV_FILE_PATH):
        try:
            with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
                for line in f:
                    if line.startswith("GEMINI_API_KEY="):
                        return line.strip().split("=", 1)[1].strip('"\'')
        except Exception:
            pass
    return os.environ.get("GEMINI_API_KEY", "")

def save_persisted_api_key(key: str):
    try:
        with open(ENV_FILE_PATH, "w", encoding="utf-8") as f:
            f.write(f'GEMINI_API_KEY="{key.strip()}"\n')
        os.environ["GEMINI_API_KEY"] = key.strip()
    except Exception as e:
        st.error(f"Помилка збереження ключа у файл .env: {e}")

# ==============================================================================
# ПЕРСОНАЛЬНИЙ БАНК ПОМИЛОК ТА АДАПТИВНЕ НАВЧАННЯ (SPACED REPETITION ДЛЯ ЄДКІ)
# ==============================================================================
MISTAKES_DB_PATH = os.path.join(STORAGE_DIR, "data", "quiz_mistakes_bank.json")

def load_user_mistakes() -> Dict[str, Any]:
    """Завантажує історію помилок та успішності користувача з диска."""
    if os.path.exists(MISTAKES_DB_PATH):
        try:
            with open(MISTAKES_DB_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_user_mistakes(db: Dict[str, Any]):
    """Зберігає оновлений банк помилок на диск (Zero Data Loss)."""
    try:
        os.makedirs(os.path.dirname(MISTAKES_DB_PATH), exist_ok=True)
        with open(MISTAKES_DB_PATH, "w", encoding="utf-8") as f:
            json.dump(db, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ==============================================================================
# ЖУРНАЛ РЕЗУЛЬТАТІВ ТЕСТУВАНЬ ТА ОФІЦІЙНИХ ЗВІТІВ (ZERO DATA LOSS)
# ==============================================================================
TEST_HISTORY_PATH = os.path.join(STORAGE_DIR, "data", "test_history.json")

def load_test_history() -> List[Dict[str, Any]]:
    """Завантажує офіційний журнал результатів тестування."""
    if os.path.exists(TEST_HISTORY_PATH):
        try:
            with open(TEST_HISTORY_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return load_app_state().get("test_history", [])

def save_test_attempt(attempt: Dict[str, Any]):
    """Зберігає завершену сесію тестування до офіційного журналу та стану."""
    history = load_test_history()
    history = [h for h in history if h.get("id") != attempt.get("id")]
    history.insert(0, attempt)
    try:
        os.makedirs(os.path.dirname(TEST_HISTORY_PATH), exist_ok=True)
        with open(TEST_HISTORY_PATH, "w", encoding="utf-8") as f:
            json.dump(history, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    save_app_state({"test_history": history})

def record_question_result(course_id: str, orig_q_idx: int, is_correct: bool, q_obj: Dict[str, Any]):
    """
    Оновлює статус питання за принципом інтервального повторення:
    - Якщо помилка: wrong_count + 1, streak скидається до 0.
    - Якщо вірно: streak + 1. Питання виходить з категорії активних помилок лише після 2 вірних відповідей поспіль!
    """
    db = load_user_mistakes()
    c_records = db.setdefault(str(course_id), {})
    q_key = str(orig_q_idx)
    
    rec = c_records.get(q_key, {
        "orig_q_idx": orig_q_idx,
        "question_snippet": q_obj.get("question", "")[:120],
        "wrong_count": 0,
        "correct_streak": 0,
        "last_answered": ""
    })
    
    if not is_correct:
        rec["wrong_count"] = rec.get("wrong_count", 0) + 1
        rec["correct_streak"] = 0
    else:
        rec["correct_streak"] = rec.get("correct_streak", 0) + 1
        
    rec["last_answered"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    c_records[q_key] = rec
    db[str(course_id)] = c_records
    save_user_mistakes(db)

def get_active_mistake_indices(course_id: str) -> List[int]:
    """Повертає індекси питань, де були помилки і які ще не закріплені (streak < 2)."""
    db = load_user_mistakes()
    c_records = db.get(str(course_id), {})
    active = []
    for k, rec in c_records.items():
        if rec.get("wrong_count", 0) > 0 and rec.get("correct_streak", 0) < 2:
            try:
                active.append(int(k))
            except (ValueError, TypeError):
                pass
    return sorted(active)

def get_question_mistake_info(course_id: str, orig_q_idx: int) -> Optional[Dict[str, Any]]:
    """Повертає дані по попередніх помилках конкретного питання, якщо вони є."""
    db = load_user_mistakes()
    return db.get(str(course_id), {}).get(str(orig_q_idx))


_persisted_state = load_app_state()

def set_active_project(project_id: Optional[str]):
    """Safely updates active project, synchronizes with query params, and persists state."""
    st.session_state["active_project_id"] = project_id
    save_app_state({"active_project_id": project_id})
    try:
        if project_id:
            st.query_params["project"] = str(project_id)
        else:
            st.query_params.pop("project", None)
    except Exception:
        pass

def navigate_to(tab_name: str):
    """Safely transitions navigation to target tab, synchronizes with query params, and persists state."""
    if tab_name in NAV_OPTIONS:
        st.session_state["active_nav_tab"] = tab_name
        st.session_state["nav_tab_radio_key"] = tab_name
        save_app_state({"active_nav_tab": tab_name})
        try:
            st.query_params["tab"] = str(NAV_OPTIONS.index(tab_name))
        except Exception:
            pass

# Initialize Session State
if "project_mgr" not in st.session_state:
    st.session_state["project_mgr"] = ProjectManager(STORAGE_DIR)

if "study_archive" not in st.session_state:
    st.session_state["study_archive"] = StudyArchiveManager(STORAGE_DIR)

if "govprep_sim" not in st.session_state:
    st.session_state["govprep_sim"] = GovPrepSimulator(COURSES_DB_PATH)

if "user_profile" not in st.session_state:
    st.session_state["user_profile"] = st.session_state["project_mgr"].load_profile()

# 1. Resolve active project id (query_params -> persisted state -> None)
if "active_project_id" not in st.session_state:
    init_pid = None
    try:
        if "project" in st.query_params:
            init_pid = st.query_params["project"]
    except Exception:
        pass
    if not init_pid:
        init_pid = _persisted_state.get("active_project_id")
    # Verify that project exists
    all_projs = st.session_state["project_mgr"].load_projects()
    if init_pid and not any(p["id"] == init_pid for p in all_projs):
        init_pid = None
    st.session_state["active_project_id"] = init_pid

# 2. Resolve active navigation tab (query_params -> persisted state -> project default -> default 0)
if "active_nav_tab" not in st.session_state:
    init_tab = None
    try:
        if "tab" in st.query_params:
            qp_val = st.query_params["tab"]
            if qp_val.isdigit() and int(qp_val) < len(NAV_OPTIONS):
                init_tab = NAV_OPTIONS[int(qp_val)]
            elif qp_val in NAV_OPTIONS:
                init_tab = qp_val
    except Exception:
        pass
    if not init_tab:
        saved_tab = _persisted_state.get("active_nav_tab")
        if saved_tab in NAV_OPTIONS:
            init_tab = saved_tab
        elif st.session_state["active_project_id"]:
            init_tab = NAV_OPTIONS[2]
        else:
            init_tab = NAV_OPTIONS[0]
    st.session_state["active_nav_tab"] = init_tab

if "nav_tab_radio_key" not in st.session_state:
    st.session_state["nav_tab_radio_key"] = st.session_state["active_nav_tab"]

if "gemini_api_key" not in st.session_state:
    st.session_state["gemini_api_key"] = load_persisted_api_key()

if "pdf_library" not in st.session_state:
    st.session_state["pdf_library"] = PDFLibrary(STORAGE_DIR)

if "academic_writer" not in st.session_state:
    st.session_state["academic_writer"] = AcademicWriter(st.session_state["gemini_api_key"])
else:
    st.session_state["academic_writer"].set_api_key(st.session_state["gemini_api_key"])

st.session_state["sanitizer"] = DOCXSanitizer()
st.session_state["doc_builder"] = DocumentBuilder()
st.session_state["pres_builder"] = PresentationBuilder()
st.session_state["practice_mgr"] = practice_mgr

if "chat_history" not in st.session_state:
    st.session_state["chat_history"] = _persisted_state.get("chat_history", [])

if "generated_text" not in st.session_state:
    st.session_state["generated_text"] = _persisted_state.get("generated_text", "")

if "academic_editor_area" not in st.session_state:
    st.session_state["academic_editor_area"] = _persisted_state.get("academic_editor_area", "")

if "sanitizer_results" not in st.session_state:
    st.session_state["sanitizer_results"] = None

if "sanitized_docx_bytes" not in st.session_state:
    st.session_state["sanitized_docx_bytes"] = None

if "pasted_text_input" not in st.session_state:
    st.session_state["pasted_text_input"] = _persisted_state.get("pasted_text_input", "")

if "pasted_text_area_key" not in st.session_state:
    st.session_state["pasted_text_area_key"] = _persisted_state.get("pasted_text_input", "")

if "selected_govprep_course_id" not in st.session_state:
    st.session_state["selected_govprep_course_id"] = _persisted_state.get("selected_govprep_course_id", None)

if "current_defense_q" not in st.session_state:
    st.session_state["current_defense_q"] = _persisted_state.get("current_defense_q", None)

if "last_defense_eval" not in st.session_state:
    st.session_state["last_defense_eval"] = _persisted_state.get("last_defense_eval", None)


# Callbacks
def clean_pasted_text_callback():
    pasted = st.session_state.get("pasted_text_input", "")
    if pasted:
        raw_res = st.session_state["sanitizer"].scan_raw_text(pasted)
        cleaned = raw_res["cleaned_text"]
        st.session_state["pasted_text_input"] = cleaned
        st.session_state["pasted_text_area_key"] = cleaned
        save_app_state({"pasted_text_input": cleaned})

def clean_academic_editor_callback():
    edited = st.session_state.get("generated_text", "")
    if edited:
        raw_scan = st.session_state["sanitizer"].scan_raw_text(edited)
        cleaned = raw_scan["cleaned_text"]
        st.session_state["generated_text"] = cleaned
        st.session_state["academic_editor_area"] = cleaned
        save_app_state({
            "generated_text": cleaned,
            "academic_editor_area": cleaned
        })


# SIDEBAR
with st.sidebar:
    profile = st.session_state["user_profile"]
    side_logo_b64 = profile.get("logo_dark_b64") or profile.get("logo_light_b64") or profile.get("logo_b64", "")
    if side_logo_b64:
        try:
            logo_bytes = base64.b64decode(side_logo_b64)
            st.image(logo_bytes, width=130)
        except Exception:
            st.image("https://img.icons8.com/color/96/graduation-cap.png", width=64)
    else:
        st.image("https://img.icons8.com/color/96/graduation-cap.png", width=64)

    st.title("NizamiScholar 🎓")
    st.caption(f"👤 {profile.get('student_name', 'Студент')} ({profile.get('group_code', 'Група')})")
    
    st.markdown("---")
    st.subheader("🔑 Налаштування Gemini API")
    current_key = st.session_state.get("gemini_api_key", "")
    api_key_input = st.text_input("GEMINI_API_KEY:", type="password", value=current_key, key="api_key_widget")
    if api_key_input != current_key:
        st.session_state["gemini_api_key"] = api_key_input
        save_persisted_api_key(api_key_input)
        st.session_state["academic_writer"].set_api_key(api_key_input)
        st.toast("💾 Ключ API збережено!", icon="✅")

    st.markdown("---")
    st.markdown("""
    ### 📌 Швидка навігація
    - **1. ШІ-ЧАТ ПОМІЧНИК:** Живий діалог з ШІ про нові теми & роботи.
    - **2. МОЇ ПРОЕКТИ:** Створення та наповнення робіт.
    - **3. ШІ-ТРЕНАЖЕР:** Захист магістерських & Іспити ПУА.
    - **4. АРХІВ НАВЧАННЯ:** Ваші минулі роботи, впорядковані ШІ.
    - **5. НАЛАШТУВАННЯ:** Профіль, викладач, 3 варіанти логотипів ЗВО.
    - **6. ДЖЕРЕЛА & RAG:** Цитування за ДСТУ 8302:2015.
    - **7. САНІТАЙЗЕР:** Захист від антиплагіат-пасток.
    """)


# INJECT SLOVO STUDIO ULTRA-COMPACT WORKSPACE CSS (Dense, Pro-Tools, Small Buttons, Zero Empty Spaces)
st.markdown("""
<style>
/* === Slovo Studio Global Ergonomics & Theme === */
.stApp {
    background-color: #0a0a0c !important;
    color: #f4f4f5 !important;
}

/* === Kill Streamlit Native Header, Deploy button, and Decoration === */
header[data-testid="stHeader"] {
    display: none !important;
    height: 0px !important;
}
.stDeployButton {
    display: none !important;
    visibility: hidden !important;
}
div[data-testid="stToolbar"] {
    display: none !important;
    visibility: hidden !important;
}
div[data-testid="stDecoration"] {
    display: none !important;
}
#MainMenu {
    visibility: hidden !important;
}
footer {
    visibility: hidden !important;
}

/* Minimize empty paddings everywhere */
.block-container {
    padding-top: 0.5rem !important;
    padding-bottom: 2rem !important;
    padding-left: 1.5rem !important;
    padding-right: 1.5rem !important;
    max-width: 100% !important;
}

/* === Universal Small Pro Buttons (Slovo Studio style) === */
button, 
div.stButton > button,
div[data-testid="stButton"] button {
    height: 32px !important;
    min-height: 32px !important;
    padding: 2px 10px !important;
    font-size: 11.5px !important;
    font-weight: 700 !important;
    letter-spacing: 0.3px !important;
    border-radius: 6px !important;
    border: 1px solid rgba(255, 255, 255, 0.12) !important;
    background: #18181b !important;
    color: #d4d4d8 !important;
    display: inline-flex !important;
    align-items: center !important;
    justify-content: flex-start !important;
    text-align: left !important;
    gap: 6px !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.3) !important;
    transition: all 0.15s cubic-bezier(0.4, 0, 0.2, 1) !important;
}

button:hover,
div.stButton > button:hover,
div[data-testid="stButton"] button:hover {
    background: #27272a !important;
    border-color: #6366f1 !important;
    color: #ffffff !important;
    box-shadow: 0 2px 8px rgba(99, 102, 241, 0.25) !important;
}

/* Primary Button Accent (Indigo/Emerald Studio style) */
button[kind="primary"],
div.stButton > button[kind="primary"],
div[data-testid="stButton"] button[kind="primary"] {
    background: linear-gradient(135deg, #4f46e5 0%, #4338ca 100%) !important;
    border: 1px solid #818cf8 !important;
    color: #ffffff !important;
    box-shadow: 0 2px 10px rgba(79, 70, 229, 0.4) !important;
}

button[kind="primary"]:hover,
div.stButton > button[kind="primary"]:hover {
    background: linear-gradient(135deg, #6366f1 0%, #4f46e5 100%) !important;
    border-color: #a5b4fc !important;
    transform: translateY(-1px) !important;
}

/* Left Navigation Buttons in Column 1 (Compact Pro Tabs) */
div[data-testid="column"]:first-child button {
    height: 34px !important;
    min-height: 34px !important;
    margin-bottom: 4px !important;
    padding: 4px 12px !important;
    font-size: 11.5px !important;
    font-weight: 600 !important;
    border-radius: 6px !important;
    border-left: 3px solid #3f3f46 !important;
}

div[data-testid="column"]:first-child button[kind="primary"] {
    border-left: 3px solid #818cf8 !important;
}

div[data-testid="column"]:first-child button:hover {
    border-left-color: #6366f1 !important;
}

/* Compact Forms, Inputs and Selectboxes */
div[data-testid="stTextInput"] input,
div[data-testid="stSelectbox"] div[data-baseweb="select"] {
    min-height: 32px !important;
    height: 32px !important;
    font-size: 12px !important;
    background: #121217 !important;
    border-color: rgba(255, 255, 255, 0.12) !important;
    border-radius: 6px !important;
}

div[data-testid="stTextArea"] textarea {
    font-size: 13px !important;
    background: #0f1015 !important;
    border-color: rgba(255, 255, 255, 0.12) !important;
    border-radius: 6px !important;
}

/* Top Titles and Section Margins */
h1 {
    font-size: 1.5rem !important;
    margin: 0.2rem 0 0.6rem 0 !important;
    font-weight: 800 !important;
    color: #ffffff !important;
    letter-spacing: -0.3px !important;
}
h2 {
    font-size: 1.25rem !important;
    margin: 0.4rem 0 0.5rem 0 !important;
    font-weight: 700 !important;
}
h3 {
    font-size: 1.05rem !important;
    margin: 0.3rem 0 0.4rem 0 !important;
    font-weight: 700 !important;
}
h4, h5, h6 {
    font-size: 0.92rem !important;
    margin: 0.2rem 0 0.3rem 0 !important;
    font-weight: 600 !important;
}

/* Compact Dividers */
hr {
    margin: 0.6rem 0 !important;
    border-color: rgba(255, 255, 255, 0.08) !important;
}

/* Expander Compact Header */
div[data-testid="stExpander"] {
    border: 1px solid rgba(255, 255, 255, 0.08) !important;
    border-radius: 8px !important;
    background: #111218 !important;
    margin-bottom: 8px !important;
}
div[data-testid="stExpander"] summary {
    padding: 6px 12px !important;
    font-size: 12px !important;
    font-weight: 600 !important;
}

/* Universal Button Text Left Alignment */
button p,
div[data-testid="stButton"] button p {
    text-align: left !important;
    justify-content: flex-start !important;
    margin: 0 !important;
    font-size: 11.5px !important;
    white-space: nowrap !important;
    overflow: hidden !important;
    text-overflow: ellipsis !important;
}

/* Right column tests list buttons */
button[key*="right_test_btn_"],
button[key*="start_test_btn_"] {
    height: 34px !important;
    min-height: 34px !important;
    padding: 4px 12px !important;
    font-size: 12px !important;
    margin-bottom: 4px !important;
    border-left: 3px solid #38bdf8 !important;
}

/* Hide native round radio dot across radio groups */
div[data-testid="stRadio"] div[role="radiogroup"] label > div:first-child {
    display: none !important;
}

/* Vertical Quiz & Form Option Cards */
div[key*="q_radio"] div[role="radiogroup"],
div[key*="mod_q"] div[role="radiogroup"] {
    display: flex !important;
    flex-direction: column !important;
    gap: 6px !important;
}

div[key*="q_radio"] div[role="radiogroup"] label,
div[key*="mod_q"] div[role="radiogroup"] label {
    padding: 8px 14px !important;
    border-radius: 8px !important;
    border-left: 4px solid #3f3f46 !important;
    margin-bottom: 2px !important;
    background: #141419 !important;
    border-top: 1px solid rgba(255, 255, 255, 0.06) !important;
    border-right: 1px solid rgba(255, 255, 255, 0.06) !important;
    border-bottom: 1px solid rgba(255, 255, 255, 0.06) !important;
    color: #e4e4e7 !important;
    font-size: 13px !important;
}

div[key*="q_radio"] div[role="radiogroup"] label:hover,
div[key*="mod_q"] div[role="radiogroup"] label:hover {
    background: #1f2029 !important;
    border-left-color: #6366f1 !important;
    color: #a5b4fc !important;
}

div[key*="q_radio"] div[role="radiogroup"] label:has(input:checked),
div[key*="mod_q"] div[role="radiogroup"] label:has(input:checked) {
    border-left: 4px solid #6366f1 !important;
    background: linear-gradient(135deg, #1e1b4b 0%, #171630 100%) !important;
    color: #ffffff !important;
}
</style>
""", unsafe_allow_html=True)



# === DYNAMIC THEME ENGINE (DAY / NIGHT / AUTO) ===
if "theme_setting" not in st.session_state:
    st.session_state["theme_setting"] = _persisted_state.get("theme_setting", "auto")

curr_theme_setting = st.session_state["theme_setting"]
if curr_theme_setting == "light":
    effective_theme = "light"
elif curr_theme_setting == "dark":
    effective_theme = "dark"
else:  # auto by hour (Day: 7:00 - 19:00, Night: 19:00 - 7:00)
    cur_h = datetime.now().hour
    effective_theme = "light" if (7 <= cur_h < 19) else "dark"

st.session_state["effective_theme"] = effective_theme

# Custom Designer Overrides State Management
if "user_logo_offset" not in st.session_state:
    st.session_state["user_logo_offset"] = int(_persisted_state.get("logo_offset", 15))
if "user_logo_height" not in st.session_state:
    st.session_state["user_logo_height"] = int(_persisted_state.get("logo_height", 42))

user_logo_offset = st.session_state["user_logo_offset"]
user_logo_height = st.session_state["user_logo_height"]

if effective_theme == "light":
    user_bg_color = st.session_state.get("custom_day_bg") or _persisted_state.get("custom_day_bg", "")
    user_card_bg = st.session_state.get("custom_day_card") or _persisted_state.get("custom_day_card", "")
    user_title_color = st.session_state.get("custom_day_title") or _persisted_state.get("custom_day_title", "")
else:
    user_bg_color = st.session_state.get("custom_night_bg") or _persisted_state.get("custom_night_bg", "")
    user_card_bg = st.session_state.get("custom_night_card") or _persisted_state.get("custom_night_card", "")
    user_title_color = st.session_state.get("custom_night_title") or _persisted_state.get("custom_night_title", "")

# Standard Dark Theme CSS overrides
if effective_theme == "dark" and not user_bg_color:
    st.markdown("""
    <style>
    .stApp {
        background-color: #0a0a0c !important;
        color: #f8fafc !important;
    }
    .gs-course-card {
        background: #14151f !important;
        border: 1px solid rgba(255, 255, 255, 0.08) !important;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.4) !important;
    }
    .gs-card-title {
        color: #ffffff !important;
        font-weight: 800 !important;
    }
    .gs-card-desc {
        color: #94a3b8 !important;
    }
    button, div.stButton > button, div[data-testid="stButton"] button {
        background: #181926 !important;
        color: #e2e8f0 !important;
        border: 1px solid rgba(255, 255, 255, 0.12) !important;
    }
    button:hover, div.stButton > button:hover {
        background: #25283d !important;
        border-color: #3b82f6 !important;
        color: #ffffff !important;
    }
    button[kind="primary"], div.stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%) !important;
        color: #ffffff !important;
        border: 1px solid #1d4ed8 !important;
    }
    </style>
    """, unsafe_allow_html=True)

# Light theme CSS overrides if active
if effective_theme == "light":
    st.markdown("""
    <style>
    /* Light Theme Styling for Day Mode */
    .stApp {
        background-color: #f8fafc !important;
        color: #0f172a !important;
    }
    h1, h2, h3, h4, h5, h6 {
        color: #0f172a !important;
    }
    p, span, label, div {
        color: #334155;
    }
    .gs-course-card {
        background: #ffffff !important;
        border: 1px solid #e2e8f0 !important;
        box-shadow: 0 4px 16px rgba(0, 0, 0, 0.06) !important;
    }
    .gs-card-title {
        color: #0f172a !important;
        font-weight: 800 !important;
    }
    .gs-card-desc {
        color: #475569 !important;
    }
    /* Buttons in light mode: Crystal clear contrast */
    button, div.stButton > button, div[data-testid="stButton"] button {
        background: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        box-shadow: 0 1px 3px rgba(0,0,0,0.06) !important;
    }
    button p, div.stButton > button p, div[data-testid="stButton"] button p {
        color: inherit !important;
    }
    button:hover, div.stButton > button:hover {
        background: #f1f5f9 !important;
        border-color: #3b82f6 !important;
        color: #1d4ed8 !important;
    }
    button[kind="primary"], 
    button[kind="primary"] *,
    div.stButton > button[kind="primary"],
    div.stButton > button[kind="primary"] *,
    div[data-testid="stButton"] button[kind="primary"],
    div[data-testid="stButton"] button[kind="primary"] * {
        background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%) !important;
        color: #ffffff !important;
        border-color: #1d4ed8 !important;
    }
    div.stButton > button[kind="secondary"],
    div[data-testid="stButton"] button[kind="secondary"] {
        background: #f8fafc !important;
        color: #334155 !important;
        border: 1px solid #cbd5e1 !important;
    }
    div.stButton > button[kind="secondary"]:hover,
    div[data-testid="stButton"] button[kind="secondary"]:hover {
        background: #e2e8f0 !important;
        color: #0f172a !important;
    }
    .gs-player-card {
        background: #ffffff !important;
        border: 1px solid #e2e8f0 !important;
        border-left: 5px solid #ff5722 !important;
    }
    
    /* Popovers in Day Mode: Clean White with Crisp Dark Text */
    div[data-testid="stPopoverBody"],
    div[data-testid="stPopoverBody"] > div,
    div[data-baseweb="popover"],
    div[data-baseweb="popover"] > div,
    div[data-baseweb="popover"] [role="dialog"],
    div[data-testid="stPopoverContent"],
    div[data-testid="stPopoverContent"] > div {
        background-color: #ffffff !important;
        background: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.12) !important;
        border-radius: 12px !important;
    }
    div[data-baseweb="popover"] *,
    div[data-testid="stPopoverBody"] *,
    div[data-testid="stPopoverContent"] *,
    div[data-testid="stPopoverBody"] h5,
    div[data-testid="stPopoverBody"] p,
    div[data-testid="stPopoverBody"] span,
    div[data-testid="stPopoverBody"] label {
        color: #0f172a !important;
    }
    div[data-testid="stPopoverBody"] div[data-testid="stRadio"] label,
    div[data-baseweb="popover"] div[data-testid="stRadio"] label {
        background: #f8fafc !important;
        border: 1px solid #e2e8f0 !important;
        border-radius: 8px !important;
        color: #0f172a !important;
        padding: 8px 12px !important;
        margin-bottom: 6px !important;
        font-weight: 500 !important;
    }
    div[data-testid="stPopoverBody"] div[data-testid="stRadio"] label:hover,
    div[data-baseweb="popover"] div[data-testid="stRadio"] label:hover {
        background: #f1f5f9 !important;
        border-color: #3b82f6 !important;
    }
    div[data-testid="stPopoverBody"] div[data-testid="stRadio"] label:has(input:checked),
    div[data-baseweb="popover"] div[data-testid="stRadio"] label:has(input:checked) {
        background: #eff6ff !important;
        border: 1.5px solid #2563eb !important;
        color: #1d4ed8 !important;
        font-weight: 700 !important;
    }
    div[data-testid="stPopoverBody"] input,
    div[data-testid="stPopoverBody"] textarea,
    div[data-baseweb="popover"] input,
    div[data-baseweb="popover"] textarea {
        background: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
    }

    .gs-player-card h3 {
        color: #0f172a !important;
    }
    .gs-lesson-item {
        background: #f1f5f9 !important;
        border: 1px solid #e2e8f0 !important;
    }
    .gs-lesson-item:hover {
        background: #e2e8f0 !important;
    }
    /* Buttons in light mode */
    button, div.stButton > button, div[data-testid="stButton"] button {
        background: #ffffff !important;
        color: #0f172a !important;
        border: 1px solid #cbd5e1 !important;
        box-shadow: 0 1px 3px rgba(0,0,0,0.06) !important;
    }
    button:hover, div.stButton > button:hover {
        background: #f1f5f9 !important;
        border-color: #3b82f6 !important;
    }
    button[kind="primary"], div.stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%) !important;
        color: #ffffff !important;
        border: 1px solid #1d4ed8 !important;
    }
    div[data-testid="stTextInput"] input,
    div[data-testid="stSelectbox"] div[data-baseweb="select"],
    div[data-testid="stTextArea"] textarea {
        background: #ffffff !important;
        color: #0f172a !important;
        border-color: #cbd5e1 !important;
    }
    </style>
    """, unsafe_allow_html=True)

# Custom Designer Overrides (Injected LAST so user custom colors ALWAYS take precedence!)
custom_css_rules = []
if user_bg_color:
    custom_css_rules.append(f".stApp {{ background-color: {user_bg_color} !important; }}")
if user_card_bg:
    custom_css_rules.append(f".gs-course-card {{ background: {user_card_bg} !important; }}")
if user_title_color:
    custom_css_rules.append(f".gs-card-title {{ color: {user_title_color} !important; }}")
if custom_css_rules:
    st.markdown(f"<style>{' '.join(custom_css_rules)}</style>", unsafe_allow_html=True)

# === TOP STUDIO NAVIGATION BAR (SLOVO STUDIO STYLE) ===
MODE_TAB_MAP = {
    MODE_COURSES: "0",
    MODE_TRAINERS: "3",
    MODE_LIBRARY: "4",
    MODE_PROJECTS: "2",
    MODE_THESIS: "8",
    MODE_SANITIZER: "6",
    MODE_SETTINGS: "7"
}

TAB_MODE_MAP = {
    "0": MODE_COURSES,
    "9": MODE_COURSES,
    "courses": MODE_COURSES,
    "КУРСИ": MODE_COURSES,
    "курси": MODE_COURSES,
    "3": MODE_TRAINERS,
    "trainers": MODE_TRAINERS,
    "ТРЕНАЖЕРИ": MODE_TRAINERS,
    "4": MODE_LIBRARY,
    "library": MODE_LIBRARY,
    "БІБЛІОТЕКА": MODE_LIBRARY,
    "2": MODE_PROJECTS,
    "projects": MODE_PROJECTS,
    "ПРОЄКТИ": MODE_PROJECTS,
    "8": MODE_THESIS,
    "thesis": MODE_THESIS,
    "МАГІСТЕРСЬКА": MODE_THESIS,
    "6": MODE_SANITIZER,
    "sanitizer": MODE_SANITIZER,
    "САНІТАЙЗЕР": MODE_SANITIZER,
    "7": MODE_SETTINGS,
    "settings": MODE_SETTINGS,
    "НАЛАШТУВАННЯ": MODE_SETTINGS,
}

qp_tab = st.query_params.get("tab")
last_tab = st.session_state.get("_last_synced_tab")

if qp_tab and qp_tab in TAB_MODE_MAP:
    resolved_mode = TAB_MODE_MAP[qp_tab]
    if qp_tab != last_tab or "current_app_mode" not in st.session_state:
        st.session_state["current_app_mode"] = resolved_mode
        st.session_state["_last_synced_tab"] = qp_tab
elif "current_app_mode" not in st.session_state:
    st.session_state["current_app_mode"] = MODE_COURSES
    st.session_state["_last_synced_tab"] = "0"

# Render Top Studio Header (Exact logo alignment right next to mode buttons)
header_col_logo, header_col_tabs, header_col_tools = st.columns([1.5, 7.0, 1.5], gap="small")

with header_col_logo:
    logo_scholar_path = os.path.join(os.path.dirname(__file__), "logo_nizamischolar.png")
    if not os.path.exists(logo_scholar_path):
        logo_scholar_path = "/Users/mac/.gemini/antigravity/scratch/academic_assist/logo_nizamischolar.png"
    if os.path.exists(logo_scholar_path):
        try:
            with open(logo_scholar_path, "rb") as lf:
                b64_sc = base64.b64encode(lf.read()).decode("utf-8")
            # 100% Pure Original Logo (clickable to return to Home / Courses catalog)
            if effective_theme == "dark":
                logo_html = f"""
                <a href="?tab=0" target="_self" title="На головну (Каталог курсів)" style="text-decoration: none; cursor: pointer; display: block;">
                    <div style="display: flex; align-items: center; justify-content: flex-start; height: 34px; padding-left: 0px; margin-left: {user_logo_offset}px;">
                        <div style="background: #ffffff; border-radius: 8px; padding: 2px 10px; display: inline-flex; align-items: center; box-shadow: 0 2px 8px rgba(0,0,0,0.35);">
                            <img src="data:image/png;base64,{b64_sc}" style="height: {user_logo_height}px; max-height: 48px; width: auto; display: block; object-fit: contain;">
                        </div>
                    </div>
                </a>
                """
            else:
                logo_html = f"""
                <a href="?tab=0" target="_self" title="На головну (Каталог курсів)" style="text-decoration: none; cursor: pointer; display: block;">
                    <div style="display: flex; align-items: center; justify-content: flex-start; height: 34px; padding-left: 0px; margin-left: {user_logo_offset}px;">
                        <img src="data:image/png;base64,{b64_sc}" style="height: {user_logo_height}px; max-height: 48px; width: auto; display: block; object-fit: contain;">
                    </div>
                </a>
                """
            st.markdown(logo_html, unsafe_allow_html=True)
        except Exception:
            st.markdown("""
            <a href="?tab=0" target="_self" style="text-decoration: none;">
                <div style="display: flex; align-items: center; gap: 8px; padding-top: 4px; cursor: pointer;">
                    <span style="font-size: 22px;">🎓</span>
                    <span style="font-size: 16px; font-weight: 900; letter-spacing: -0.5px; color: #ffffff; text-transform: uppercase;">NizamiScholar</span>
                </div>
            </a>
            """, unsafe_allow_html=True)
    else:
        st.markdown("""
        <a href="?tab=0" target="_self" style="text-decoration: none;">
            <div style="display: flex; align-items: center; gap: 8px; padding-top: 4px; cursor: pointer;">
                <span style="font-size: 22px;">🎓</span>
                <span style="font-size: 16px; font-weight: 900; letter-spacing: -0.5px; color: #ffffff; text-transform: uppercase;">NizamiScholar</span>
            </div>
        </a>
        """, unsafe_allow_html=True)

# === STUDENT ACCESS & PRIVACY CONTROL ===
_qp_student = st.query_params.get("student", "").lower()
if _qp_student in ["user", "guest", "student", "son"]:
    is_guest_user = True
    active_student_id = _qp_student
else:
    is_guest_user = False
    active_student_id = "renat"

# Logging Student Visits (Zero Data Loss tracking)
def log_student_visit(student_id: str, action: str, details: str = ""):
    act_file = os.path.join(STORAGE_DIR, "data", "student_activity_log.json")
    try:
        os.makedirs(os.path.dirname(act_file), exist_ok=True)
        logs = []
        if os.path.exists(act_file):
            with open(act_file, "r", encoding="utf-8") as f:
                logs = json.load(f)
        # Avoid flood if same action within 5 seconds
        logs.insert(0, {
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "student": student_id,
            "action": action,
            "details": details
        })
        with open(act_file, "w", encoding="utf-8") as f:
            json.dump(logs[:300], f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# --- STUDENT PROGRESS & WATCH HISTORY (ZERO DATA LOSS RESUME) ---
def load_student_progress(student_id: str) -> Dict[str, Any]:
    p_file = os.path.join(STORAGE_DIR, "data", f"student_progress_{student_id}.json")
    if os.path.exists(p_file):
        try:
            with open(p_file, "r", encoding="utf-8") as pf:
                return json.load(pf)
        except Exception:
            pass
    return _persisted_state.get(f"student_progress_{student_id}", {})

def save_student_progress(student_id: str, course: str, module: str, lesson_fname: str, mark_as_watched: bool = False):
    p_file = os.path.join(STORAGE_DIR, "data", f"student_progress_{student_id}.json")
    prog = load_student_progress(student_id)
    prog["last_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    prog["last_course"] = course
    prog["last_module"] = module
    prog["last_lesson_name"] = lesson_fname
    prog.setdefault("completed_lessons", {})
    prog["completed_lessons"].setdefault(course, [])
    if mark_as_watched and lesson_fname and lesson_fname not in prog["completed_lessons"][course]:
        prog["completed_lessons"][course].append(lesson_fname)
    try:
        os.makedirs(os.path.dirname(p_file), exist_ok=True)
        with open(p_file, "w", encoding="utf-8") as pf:
            json.dump(prog, pf, ensure_ascii=False, indent=2)
    except Exception:
        pass
    _persisted_state[f"student_progress_{student_id}"] = prog
    save_app_state({f"student_progress_{student_id}": prog})

def toggle_lesson_completion(student_id: str, course: str, lesson_fname: str):
    prog = load_student_progress(student_id)
    prog.setdefault("completed_lessons", {})
    prog["completed_lessons"].setdefault(course, [])
    if lesson_fname in prog["completed_lessons"][course]:
        prog["completed_lessons"][course].remove(lesson_fname)
    else:
        prog["completed_lessons"][course].append(lesson_fname)
    p_file = os.path.join(STORAGE_DIR, "data", f"student_progress_{student_id}.json")
    try:
        os.makedirs(os.path.dirname(p_file), exist_ok=True)
        with open(p_file, "w", encoding="utf-8") as pf:
            json.dump(prog, pf, ensure_ascii=False, indent=2)
    except Exception:
        pass
    _persisted_state[f"student_progress_{student_id}"] = prog
    save_app_state({f"student_progress_{student_id}": prog})

def mark_lesson_completed(student_id: str, course: str, lesson_fname: str):
    prog = load_student_progress(student_id)
    prog.setdefault("completed_lessons", {})
    prog["completed_lessons"].setdefault(course, [])
    if lesson_fname and lesson_fname not in prog["completed_lessons"][course]:
        prog["completed_lessons"][course].append(lesson_fname)
        p_file = os.path.join(STORAGE_DIR, "data", f"student_progress_{student_id}.json")
        try:
            os.makedirs(os.path.dirname(p_file), exist_ok=True)
            with open(p_file, "w", encoding="utf-8") as pf:
                json.dump(prog, pf, ensure_ascii=False, indent=2)
        except Exception:
            pass
        _persisted_state[f"student_progress_{student_id}"] = prog
        save_app_state({f"student_progress_{student_id}": prog})

# Log current page load
if "last_logged_visit" not in st.session_state:
    log_student_visit(active_student_id, "Вхід на платформу", f"Вкладка: {st.session_state.get('current_app_mode', 'КУРСИ')}")
    st.session_state["last_logged_visit"] = datetime.now().isoformat()

# Filter modes: Master's thesis is strictly private to Renat Nizamiev
visible_app_modes = [m for m in APP_MODES if m != MODE_THESIS] if is_guest_user else APP_MODES

with header_col_tabs:
    # Short Pro Modes as Top Buttons
    t_cols = st.columns(len(visible_app_modes))
    for m_idx, m_name in enumerate(visible_app_modes):
        with t_cols[m_idx]:
            is_active_m = (st.session_state["current_app_mode"] == m_name)
            btn_t = "primary" if is_active_m else "secondary"
            if st.button(m_name, key=f"top_mode_btn_{m_idx}", type=btn_t, use_container_width=True):
                st.session_state["current_app_mode"] = m_name
                save_app_state({"current_app_mode": m_name})
                log_student_visit(active_student_id, "Перехід у розділ", m_name)
                tgt_tab = MODE_TAB_MAP.get(m_name, "0")
                st.session_state["_last_synced_tab"] = tgt_tab
                try:
                    st.query_params["tab"] = tgt_tab
                    if m_name != MODE_COURSES:
                        st.query_params.pop("course", None)
                        st.session_state["gs_selected_course"] = None
                except Exception:
                    pass
                st.rerun()

with header_col_tools:
    tool_theme, tool_c1, tool_invite, tool_c2 = st.columns([1.0, 1.3, 1.4, 0.9])
    with tool_theme:
        t_icon = "☀️" if curr_theme_setting == "light" else ("🌙" if curr_theme_setting == "dark" else "🌓")
        with st.popover(t_icon, help="Режим День / Ніч / Авто"):
            st.markdown("##### 🌓 Тема екрана")
            sel_t = st.radio(
                "Тема:",
                options=["auto", "light", "dark"],
                format_func=lambda x: {
                    "auto": "🌓 Авто (Вдень світла, ввечері темна)",
                    "light": "☀️ День (Світла тема)",
                    "dark": "🌙 Ніч (Темна тема)"
                }[x],
                index=["auto", "light", "dark"].index(curr_theme_setting),
                key="theme_mode_selector_radio"
            )
            if sel_t != curr_theme_setting:
                st.session_state["theme_setting"] = sel_t
                _persisted_state["theme_setting"] = sel_t
                # When user explicitly selects Day/Night/Auto, clear custom colors to guarantee clean display
                _persisted_state.pop("custom_designer_settings", None)
                save_app_state(_persisted_state)
                st.rerun()

            st.markdown("---")
            if st.button("🔄 Скинути до заводських Day / Night", key="popover_reset_theme_btn", use_container_width=True):
                st.session_state["theme_setting"] = "auto"
                _persisted_state["theme_setting"] = "auto"
                _persisted_state.pop("custom_designer_settings", None)
                save_app_state(_persisted_state)
                st.toast("Повернуто заводські налаштування Genius Space!", icon="🌓")
                st.rerun()
    with tool_c1:
        # Popover Floating Chat Assistant (NizamiDoc style)
        with st.popover("💬 Чат", use_container_width=True):
            st.markdown("##### 💬 Персональний ШІ-Асистент")
            st.caption("Швидкі запитання, генерація тез або консультація:")

            chat_hist = st.session_state.get("chat_history", [])
            if chat_hist:
                for ch in chat_hist[-4:]:
                    r = ch.get("role")
                    txt = ch.get("text", "")
                    if r == "user":
                        st.markdown(f"**Ви:** {txt}")
                    else:
                        st.info(f"**ШІ:** {txt}")

            chat_quick_in = st.text_input("Запитання:", key="popover_chat_in", label_visibility="collapsed", placeholder="Запитайте у ШІ...")
            if st.button("Надіслати 🚀", key="popover_chat_send", type="primary", use_container_width=True):
                if chat_quick_in.strip():
                    if "chat_history" not in st.session_state:
                        st.session_state["chat_history"] = []
                    st.session_state["chat_history"].append({"role": "user", "text": chat_quick_in})
                    writer = st.session_state["academic_writer"]
                    if writer.is_configured():
                        resp = writer.generate_text(f"Коротко та фахово відповідай на запитання студента публічного управління: {chat_quick_in}")
                    else:
                        resp = f"Для повної генерації перевірте GEMINI_API_KEY у шестеренці ⚙️ (налаштування)."
                    st.session_state["chat_history"].append({"role": "assistant", "text": resp})
                    st.rerun()

    with tool_invite:
        # Popover Quick Guest Invite & Share with authentic logo
        with st.popover("🎁 Інвайт", help="Гостьове посилання та візитка з логотипом"):
            st.markdown("##### 🎁 Гостьовий доступ для сина / друзів")
            st.caption("Натисніть на картку з логотипом для перевірки або надішліть посилання в один клік:")
            render_guest_invite_card("https://nizamischolar.streamlit.app/?student=guest", compact=True)
            
            tg_url_h = "https://t.me/share/url?url=https%3A%2F%2Fnizamischolar.streamlit.app%2F%3Fstudent%3Dguest&text=" + urllib.parse.quote("🎓 Твій персональний доступ до платформи NizamiScholar (курси Genius Space, AI та тренажери):")
            st.markdown(f'<a href="{tg_url_h}" target="_blank" style="text-decoration:none;"><button style="width:100%;background:#0088cc;color:white;border:none;padding:8px 12px;border-radius:8px;font-weight:700;cursor:pointer;margin-top:4px;">📲 Надіслати в Telegram</button></a>', unsafe_allow_html=True)
            
            wa_url_h = "https://api.whatsapp.com/send?text=" + urllib.parse.quote("🎓 Твій доступ до платформи NizamiScholar: https://nizamischolar.streamlit.app/?student=guest")
            st.markdown(f'<a href="{wa_url_h}" target="_blank" style="text-decoration:none;"><button style="width:100%;background:#25D366;color:white;border:none;padding:8px 12px;border-radius:8px;font-weight:700;cursor:pointer;margin-top:6px;">💬 Надіслати у WhatsApp</button></a>', unsafe_allow_html=True)

    with tool_c2:
        # Quick Settings & Debug Gear popover (Шестеренка)
        with st.popover("⚙️", use_container_width=True):
            st.markdown("##### ⚙️ Режим відладки & Налаштування")
            st.caption("Швидкий доступ до параметрів розробника та ключів:")
            
            cur_key = st.session_state.get("gemini_api_key", "")
            new_key = st.text_input("🔑 Gemini API Key:", type="password", value=cur_key, key="gear_api_key")
            if new_key != cur_key:
                st.session_state["gemini_api_key"] = new_key
                save_persisted_api_key(new_key)
                st.session_state["academic_writer"].set_api_key(new_key)
                st.toast("Ключ збережено!", icon="✅")

            st.markdown("---")
            st.markdown("---")
            st.markdown("##### 🎨 Режим Дизайнера (Live Editor)")
            st.caption("Оберіть колір — він зберігається та застосовується МИТТЄВО:")
            
            designer_theme_tab1, designer_theme_tab2 = st.tabs(["☀️ Денна тема", "🌙 Нічна тема"])
            with designer_theme_tab1:
                cur_day_bg = _persisted_state.get("custom_day_bg", "#f8fafc")
                cur_day_card = _persisted_state.get("custom_day_card", "#ffffff")
                cur_day_title = _persisted_state.get("custom_day_title", "#0f172a")

                new_day_bg = st.color_picker("Фон сторінки (День):", value=cur_day_bg, key="day_bg_picker")
                if new_day_bg != cur_day_bg:
                    st.session_state["custom_day_bg"] = new_day_bg
                    _persisted_state["custom_day_bg"] = new_day_bg
                    save_app_state(_persisted_state)
                    st.rerun()

                new_day_card = st.color_picker("Фон карток (День):", value=cur_day_card, key="day_card_picker")
                if new_day_card != cur_day_card:
                    st.session_state["custom_day_card"] = new_day_card
                    _persisted_state["custom_day_card"] = new_day_card
                    save_app_state(_persisted_state)
                    st.rerun()

                new_day_title = st.color_picker("Колір тексту (День):", value=cur_day_title, key="day_title_picker")
                if new_day_title != cur_day_title:
                    st.session_state["custom_day_title"] = new_day_title
                    _persisted_state["custom_day_title"] = new_day_title
                    save_app_state(_persisted_state)
                    st.rerun()
                
            with designer_theme_tab2:
                cur_night_bg = _persisted_state.get("custom_night_bg", "#0a0a0c")
                cur_night_card = _persisted_state.get("custom_night_card", "#14151f")
                cur_night_title = _persisted_state.get("custom_night_title", "#ffffff")

                new_night_bg = st.color_picker("Фон сторінки (Ніч):", value=cur_night_bg, key="night_bg_picker")
                if new_night_bg != cur_night_bg:
                    st.session_state["custom_night_bg"] = new_night_bg
                    _persisted_state["custom_night_bg"] = new_night_bg
                    save_app_state(_persisted_state)
                    st.rerun()

                new_night_card = st.color_picker("Фон карток (Ніч):", value=cur_night_card, key="night_card_picker")
                if new_night_card != cur_night_card:
                    st.session_state["custom_night_card"] = new_night_card
                    _persisted_state["custom_night_card"] = new_night_card
                    save_app_state(_persisted_state)
                    st.rerun()

                new_night_title = st.color_picker("Колір тексту (Ніч):", value=cur_night_title, key="night_title_picker")
                if new_night_title != cur_night_title:
                    st.session_state["custom_night_title"] = new_night_title
                    _persisted_state["custom_night_title"] = new_night_title
                    save_app_state(_persisted_state)
                    st.rerun()

            st.markdown("---")
            st.markdown("##### 📐 Керування логотипом:")
            cur_logo_off = int(_persisted_state.get("logo_offset", 15))
            cur_logo_h = int(_persisted_state.get("logo_height", 42))

            off_c1, off_c2 = st.columns(2)
            with off_c1:
                new_off = st.slider("Зсув праворуч (px):", min_value=-50, max_value=80, value=cur_logo_off, key="sl_logo_off")
                if new_off != cur_logo_off:
                    st.session_state["user_logo_offset"] = new_off
                    _persisted_state["logo_offset"] = new_off
                    save_app_state(_persisted_state)
                    st.rerun()
            with off_c2:
                new_h = st.slider("Розмір висоти (px):", min_value=24, max_value=75, value=cur_logo_h, key="sl_logo_h")
                if new_h != cur_logo_h:
                    st.session_state["user_logo_height"] = new_h
                    _persisted_state["logo_height"] = new_h
                    save_app_state(_persisted_state)
                    st.rerun()

            btn_l, btn_r, btn_m, btn_p = st.columns(4)
            with btn_l:
                if st.button("⬅️ Вліво", key="btn_off_left", use_container_width=True):
                    val = cur_logo_off - 10
                    st.session_state["user_logo_offset"] = val
                    _persisted_state["logo_offset"] = val
                    save_app_state(_persisted_state)
                    st.rerun()
            with btn_r:
                if st.button("Вправо ➡️", key="btn_off_right", use_container_width=True):
                    val = cur_logo_off + 10
                    st.session_state["user_logo_offset"] = val
                    _persisted_state["logo_offset"] = val
                    save_app_state(_persisted_state)
                    st.rerun()
            with btn_m:
                if st.button("➖ Менше", key="btn_sz_less", use_container_width=True):
                    val = max(24, cur_logo_h - 4)
                    st.session_state["user_logo_height"] = val
                    _persisted_state["logo_height"] = val
                    save_app_state(_persisted_state)
                    st.rerun()
            with btn_p:
                if st.button("➕ Більше", key="btn_sz_more", use_container_width=True):
                    val = min(75, cur_logo_h + 4)
                    st.session_state["user_logo_height"] = val
                    _persisted_state["logo_height"] = val
                    save_app_state(_persisted_state)
                    st.rerun()

            st.markdown("---")
            if st.button("🔄 Скинути ВСЕ до заводських Genius Space", key="reset_designer_settings", type="primary", use_container_width=True):
                for k in ["custom_day_bg", "custom_day_card", "custom_day_title", "custom_night_bg", "custom_night_card", "custom_night_title", "custom_designer_settings", "logo_offset", "logo_height"]:
                    _persisted_state.pop(k, None)
                _persisted_state["theme_setting"] = "auto"
                st.session_state["theme_setting"] = "auto"
                save_app_state(_persisted_state)
                st.toast("Повністю скинуто до заводського еталонного стилю!", icon="🔄")
                st.rerun()

            st.markdown("---")
            
            st.markdown("##### 🛠️ Дії відладки:")
            if st.button("🔄 Очистити кеш та стан", key="debug_clear_state", use_container_width=True):
                if os.path.exists(STATE_FILE_PATH):
                    os.remove(STATE_FILE_PATH)
                st.rerun()

            if st.button("📂 Відкрити папку проекту", key="debug_open_folder", use_container_width=True):
                os.system('open "/Users/mac/.gemini/antigravity/scratch/academic_assist"')

            if st.button("👤 Повні налаштування ЗВО", key="debug_goto_settings", type="secondary", use_container_width=True):
                st.session_state["current_app_mode"] = MODE_SETTINGS
                st.rerun()

st.markdown("<hr style='margin: 8px 0 14px 0 !important;'>", unsafe_allow_html=True)

# Map top modes to main content renderers
cur_mode = st.session_state["current_app_mode"]
if cur_mode == MODE_COURSES:
    selected_nav = NAV_OPTIONS[9]
elif cur_mode == MODE_TRAINERS:
    selected_nav = NAV_OPTIONS[3]
elif cur_mode == MODE_LIBRARY:
    selected_nav = NAV_OPTIONS[4]
elif cur_mode == MODE_PROJECTS:
    selected_nav = NAV_OPTIONS[2]
elif cur_mode == MODE_THESIS:
    selected_nav = NAV_OPTIONS[8]
elif cur_mode == MODE_SANITIZER:
    selected_nav = NAV_OPTIONS[6]
elif cur_mode == MODE_SETTINGS:
    selected_nav = NAV_OPTIONS[7]
else:
    selected_nav = NAV_OPTIONS[9]

# Full-width Single Workspace Container (Zero Left Sidebar)
content_container = st.container()

# ==========================================
# TAB 0: MAIN ACADEMIC HUB (NIZAMISCHOLAR HUB)
# ==========================================
with content_container:
    if selected_nav == NAV_OPTIONS[0]:
        st.header("🏠 Головний Освітній Хаб NizamiScholar")
        st.markdown("""
        Вітаємо у центральному хабі навчання ПУА! Тут об'єднано всі інструменти підготовки академічних робіт, 
        ШІ-тренажер екзаменів, базу знань та джерел в єдину інтуїтивну систему.
        """)

        # Statistics / Hub Metrics with Safe Exception Guards
        try:
            all_p = st.session_state["project_mgr"].load_projects()
        except Exception:
            all_p = []

        try:
            all_c = st.session_state["govprep_sim"].get_courses_list()
        except Exception:
            all_c = []

        try:
            all_a = st.session_state["study_archive"].load_archive()
        except Exception:
            all_a = []

        try:
            all_s = list(st.session_state["pdf_library"].sources.values())
        except Exception:
            all_s = []

        m_col1, m_col2, m_col3, m_col4 = st.columns(4)
        with m_col1:
            st.metric(label="📁 АКТИВНІ ПРОЕКТИ", value=f"{len(all_p)} шт.")
        with m_col2:
            st.metric(label="🎯 КУРСИ & ЕКЗАМЕНИ ПУА", value=f"{len(all_c)} шт.")
        with m_col3:
            st.metric(label="🎓 ШІ-БІБЛІОТЕКА", value=f"{len(all_a)} файлів")
        with m_col4:
            st.metric(label="📚 ДЖЕРЕЛА RAG", value=f"{len(all_s)} джерел")

        st.markdown("---")
        st.subheader("🚀 Модулі Освітньої Платформи")

        card_col1, card_col2 = st.columns(2)
        with card_col1:
            st.markdown("#### 💬 2. ШІ-Чат Помічник (Nizami Chat)")
            st.caption("Обговорення тем робіт у розмовному режимі з ШІ. Генерація планів та авто-створення проектів у 1 клік.")
            if st.button("🚀 Відкрити ШІ-Чат Помічник", key="hub_btn_chat", type="primary", use_container_width=True):
                navigate_to(NAV_OPTIONS[1])
                st.rerun()
            st.markdown("---")

            st.markdown("#### 🎯 4. ШІ-Тренажер Захисту та Екзаменів (GovPrep AI)")
            st.caption("Персональний освітній тренажер: лекції з візуальними слайдами, тести, симулятор випробувань УМО та 281 ПУА.")
            if st.button("🚀 Відкрити ШІ-Тренажер", key="hub_btn_govprep", type="primary", use_container_width=True):
                navigate_to(NAV_OPTIONS[3])
                st.rerun()
            st.markdown("---")

            st.markdown("#### 📚 6. База Джерел & RAG (ДСТУ 8302:2015)")
            st.caption("Централізоване сховище літератури, нормативних актів та книги з авто-форматуванням списку джерел.")
            if st.button("🚀 Відкрити Базу Джерел", key="hub_btn_sources", use_container_width=True):
                navigate_to(NAV_OPTIONS[5])
                st.rerun()

        with card_col2:
            st.markdown("#### 📁 3. Платформа Академічних Проектів (AcademicAssist)")
            st.caption("Створення та наповнення робіт: реферати, курсові, магістерські. Вибір логотипа ЗВО (Світлий/Синій/Блакитний), експорт DOCX/PPTX.")
            if st.button("🚀 Відкрити Робочу Область Проектів", key="hub_btn_projects", type="primary", use_container_width=True):
                navigate_to(NAV_OPTIONS[2])
                st.rerun()
            st.markdown("---")

            st.markdown("#### 🎓 5. Архів Навчальних Матеріалів (ШІ-Бібліотека)")
            st.caption("Завантаження ваших минулих робіт з автоматичною ШІ-структуризацією за темами та використанням в нових проектах.")
            if st.button("🚀 Відкрити ШІ-Бібліотеку", key="hub_btn_archive", use_container_width=True):
                navigate_to(NAV_OPTIONS[4])
                st.rerun()
            st.markdown("---")

            st.markdown("#### 🛡️ 7. Санітайзер & Антиплагіат")
            st.caption("Очищення DOCX файлів і скопійованого тексту від прихованих невидимих символів та підміни літер.")
            if st.button("🚀 Відкрити Санітайзер", key="hub_btn_sanitizer", use_container_width=True):
                navigate_to(NAV_OPTIONS[6])
                st.rerun()

        st.markdown("---")
        st.subheader("⚡ Швидкий Запуск Нового Проекту з Хабу")

        hub_h_col1, hub_h_col2, hub_h_col3 = st.columns([3, 2, 2])
        with hub_h_col1:
            hub_p_title = st.text_input("Введіть тему роботи:", placeholder="напр., Електронне урядування в умовах цифровізації", key="hub_p_title_input")
        with hub_h_col2:
            hub_p_type = st.selectbox("Тип роботи:", list(PROJECT_TYPES.keys()), format_func=lambda x: PROJECT_TYPES[x]["name"], key="hub_p_type_select")
        with hub_h_col3:
            st.write("")
            st.write("")
            if st.button("🚀 Створити проект та перейти в роботу", type="primary", use_container_width=True, key="hub_create_btn"):
                if hub_p_title.strip():
                    new_proj = st.session_state["project_mgr"].create_project(hub_p_title.strip(), hub_p_type)
                    set_active_project(new_proj["id"])
                    navigate_to(NAV_OPTIONS[2])
                    st.toast(f"✅ Проект «{hub_p_title}» успішно створено! Переходимо у робочу область...", icon="🎉")
                    st.rerun()
                else:
                    st.warning("Введіть тему роботи!")

        st.markdown("---")
        st.subheader("📌 Ваші останні проекти у Хабі")
        if all_p:
            for p in all_p[:3]:
                p_col1, p_col2, p_col3 = st.columns([4, 2, 2])
                with p_col1:
                    st.markdown(f"**{p['title']}** (`{PROJECT_TYPES.get(p.get('doc_type'), {}).get('name', 'Робота')}`)")
                with p_col2:
                    st.caption(f"Оновлено: {p.get('created_at', '')[:10]}")
                with p_col3:
                    if st.button(f"Відкрити 📂", key=f"hub_open_p_{p['id']}", use_container_width=True):
                        set_active_project(p["id"])
                        navigate_to(NAV_OPTIONS[2])
                        st.toast(f"Проект «{p['title']}» відкрито у робочій області!", icon="📂")
                        st.rerun()
        else:
            st.info("У вас поки немає створених проектів. Використайте форму вище або ШІ-Чат для створення першого проекту!")


    # ==========================================
    # TAB 1: INTERACTIVE AI CHAT ASSISTANT
    # ==========================================
    elif selected_nav == NAV_OPTIONS[1]:
        st.header("💬 2. Інтерактивний ШІ-Чат Помічник (Nizami Chat Assistant)")
        st.markdown("""
        Обговорюйте будь-які наукові ідеї, проекти та завдання в режимі живого діалогу! 
        Просто напишіть: **«Давай створимо реферат на тему...»**, **«Давай створимо курсову...»** або **«Допоможи скласти план магістерської...»**, і ШІ не тільки розробить структуру, а й запропонує **створити проект в 1 клік**!
        """)

        if "chat_history" not in st.session_state:
            st.session_state["chat_history"] = []

        # Quick prompt buttons if chat is empty
        if not st.session_state["chat_history"]:
            st.markdown("##### 💡 Швидкі ідеї для початку діалогу:")
            q_col1, q_col2, q_col3 = st.columns(3)
            with q_col1:
                if st.button("📄 «Давай створимо реферат на тему Публічна служба»", use_container_width=True):
                    st.session_state["chat_user_preset"] = "Давай створимо реферат на тему «Правові засади публічної служби в Україні»"
            with q_col2:
                if st.button("📘 «Давай створимо курсову про Бюджетний процес»", use_container_width=True):
                    st.session_state["chat_user_preset"] = "Давай створимо курсову роботу на тему «Механізми управління місцевими бюджетами в умовах децентралізації»"
            with q_col3:
                if st.button("🎓 «Давай створимо магістерську дисертацію»", use_container_width=True):
                    st.session_state["chat_user_preset"] = "Давай створимо магістерську кваліфікаційну роботу на тему «Удосконалення системи електронного урядування в органах місцевого самоврядування»"

        # Display message history
        for idx, msg in enumerate(st.session_state["chat_history"]):
            with st.chat_message(msg["role"]):
                # Clean display without raw JSON marker
                clean_text = re.sub(r'\[CREATE_PROJECT:\s*\{.*?\}\]', '', msg["content"]).strip()
                st.markdown(clean_text)

                # Check for CREATE_PROJECT marker in assistant messages
                if msg["role"] == "assistant" and "[CREATE_PROJECT:" in msg["content"]:
                    m = re.search(r'\[CREATE_PROJECT:\s*(\{.*?\})\]', msg["content"], re.DOTALL)
                    if m:
                        try:
                            p_data = json.loads(m.group(1))
                            p_title = p_data.get("title", "Нова робота")
                            p_type = p_data.get("doc_type", "essay")

                            st.markdown("---")
                            if st.button(f"🚀 Створити проект «{p_title}» у моїх робочих областях", key=f"chat_create_p_{idx}", type="primary"):
                                new_p = st.session_state["project_mgr"].create_project(p_title, p_type)
                                set_active_project(new_p["id"])
                                navigate_to(NAV_OPTIONS[2])
                                st.toast(f"🎉 Проект «{p_title}» успішно створено!", icon="✅")
                                st.rerun()
                        except Exception:
                            pass

        if st.session_state["chat_history"]:
            if st.button("🧹 Очистити історію чату", key="clear_chat_history_btn"):
                st.session_state["chat_history"] = []
                save_app_state({"chat_history": []})
                st.rerun()

        # Handle preset trigger or user chat input
        user_input = st.chat_input("Напишіть запит ШІ, наприклад: 'Давай створимо реферат на тему...'")
        preset_input = st.session_state.pop("chat_user_preset", None)

        prompt_to_send = preset_input or user_input

        if prompt_to_send:
            # Add user prompt
            st.session_state["chat_history"].append({"role": "user", "content": prompt_to_send})
            save_app_state({"chat_history": st.session_state["chat_history"]})

            # Generate LLM response
            response_text = st.session_state["academic_writer"].chat_completion(
                messages_history=st.session_state["chat_history"],
                user_profile=st.session_state["user_profile"]
            )

            st.session_state["chat_history"].append({"role": "assistant", "content": response_text})
            save_app_state({"chat_history": st.session_state["chat_history"]})
            st.rerun()


    # ==========================================
    # TAB 2: PROJECTS DASHBOARD & WORKSPACE
    # ==========================================
    elif selected_nav == NAV_OPTIONS[2]:
        project_mgr = st.session_state["project_mgr"]
        projects = project_mgr.load_projects()
        active_id = st.session_state["active_project_id"]

        active_project = None
        if active_id:
            for p in projects:
                if p["id"] == active_id:
                    active_project = p
                    break

        # WORKSPACE MODE
        if active_project:
            st.markdown("---")
            b_col1, b_col2 = st.columns([3, 1])
            with b_col1:
                st.markdown(f"### 📌 Робоча область: «{active_project['title']}»")
                st.caption(f"Тип роботи: **{active_project['doc_type_name']}** | Останнє редагування: {active_project['updated_at']}")
            with b_col2:
                if st.button("📋 Повернутися до списку всіх проектів", use_container_width=True):
                    set_active_project(None)
                    st.rerun()

            # PRESENTATION WORKSPACE
            if active_project["doc_type"] == "presentation":
                st.markdown("---")
                st.header("🖼️ Конструктор презентації")
                pres_builder = st.session_state["pres_builder"]

                uploaded_slide_files = st.file_uploader(
                    "Завантажте графічні слайди або PDF-скани:",
                    accept_multiple_files=True,
                    type=["png", "jpg", "jpeg", "webp", "pdf"],
                    key=f"uploader_{active_project['id']}"
                )

                if uploaded_slide_files:
                    if st.button("📥 Додати завантажені файли до слайдів", type="primary"):
                        for f in uploaded_slide_files:
                            extracted = pres_builder.extract_slides_from_file(f.name, f.read())
                            active_project["slides"].extend(extracted)
                        project_mgr.update_project(active_project)
                        st.toast(f"Додано слайдів: {len(active_project['slides'])}", icon="✅")
                        st.rerun()

                slides = active_project["slides"]
                p_col1, p_col2 = st.columns([1, 1])

                with p_col1:
                    st.subheader(f"📋 Порядок слайдів ({len(slides)} шт.)")
                    if not slides:
                        st.info("ℹ️ Завантажте слайди у полі вище.")
                    else:
                        if st.button("🧹 Очистити всі слайди", key=f"clear_slides_{active_project['id']}"):
                            active_project["slides"] = []
                            project_mgr.update_project(active_project)
                            st.rerun()

                        for idx, s in enumerate(slides):
                            c1, c2, c3, c4 = st.columns([4, 1, 1, 1])
                            c1.write(f"**№ {idx+1}.** {s['name']}")
                            if c2.button("⬆️", key=f"p_up_{idx}") and idx > 0:
                                slides[idx], slides[idx-1] = slides[idx-1], slides[idx]
                                project_mgr.update_project(active_project)
                                st.rerun()
                            if c3.button("⬇️", key=f"p_down_{idx}") and idx < len(slides) - 1:
                                slides[idx], slides[idx+1] = slides[idx+1], slides[idx]
                                project_mgr.update_project(active_project)
                                st.rerun()
                            if c4.button("❌", key=f"p_del_{idx}"):
                                slides.pop(idx)
                                project_mgr.update_project(active_project)
                                st.rerun()

                with p_col2:
                    st.subheader("📦 Збір та завантаження презентації")
                    if slides:
                        pdf_bytes = pres_builder.build_pdf_presentation(slides)
                        pptx_bytes = pres_builder.build_pptx_presentation(slides)

                        e_col1, e_col2 = st.columns(2)
                        e_col1.download_button("📕 Завантажити PDF (.pdf)", pdf_bytes, file_name=f"{active_project['title'][:25]}.pdf", mime="application/pdf", type="primary", use_container_width=True)
                        e_col2.download_button("📊 Завантажити PowerPoint (.pptx)", pptx_bytes, file_name=f"{active_project['title'][:25]}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary", use_container_width=True)

                        st.markdown("---")
                        st.subheader("🖼️ Перегляд слайдів")
                        for i, s in enumerate(slides, 1):
                            st.caption(f"Слайд № {i}: {s['name']}")
                            st.image(s["image_bytes"], use_container_width=True)

            # TEXT WORKSPACE (Essay, Term Paper, Master Thesis)
            else:
                subtab_ctx, subtab_sec, subtab_ai, subtab_defense, subtab_cases = st.tabs([
                    "📚 1. Джерела та Медіа проекту (NotebookLM)",
                    "🗂️ 2. Наповнення та структура розділів",
                    "🤖 3. ШІ-Синтез та генерація (Gemini 2.0 Flash)",
                    "🎓 4. Підготовка до захисту (УМО ПУА 281)",
                    "⚖️ 5. Реєстр кейсів, колізій та доказів ОМС"
                ])
                doc_builder = st.session_state["doc_builder"]
                doc_type = active_project["doc_type"]
                sections_dict = active_project["sections"]
                type_info = PROJECT_TYPES.get(doc_type, PROJECT_TYPES["master_thesis"])
                sections_def = type_info["sections"]

                if "sources" not in active_project:
                    active_project["sources"] = []
                if "figures" not in active_project:
                    active_project["figures"] = []

                # SUBTAB 1: PROJECT SOURCES & MEDIA GALLERY (NotebookLM)
                with subtab_ctx:
                    st.subheader("📚 Джерела та контекст даного проекту")
                    st.markdown("Завантажуйте **PDF-книги, нормативні акти, статті** та **ілюстрації/малюнки**, що належать до **цього конкретного проекту**.")

                    ctx_col1, ctx_col2 = st.columns([1, 1])

                    with ctx_col1:
                        st.markdown("##### 📄 Додати PDF джерело у проект")
                        up_p_pdf = st.file_uploader("Виберіть PDF файл джерела:", type=["pdf"], key=f"pdf_up_{active_project['id']}")

                        p_author = st.text_input("Автор(и):", value="Петренко І. І.", key=f"pa_{active_project['id']}")
                        p_title = st.text_input("Назва книги / статті:", value="Публічне управління та адміністрування", key=f"pt_{active_project['id']}")
                        p_year = st.text_input("Рік видання:", value="2022", key=f"py_{active_project['id']}")
                        p_city = st.text_input("Місто / Видавництво:", value="Київ: Освіта", key=f"pc_{active_project['id']}")

                        if up_p_pdf and st.button("⚡ Завантажити PDF у проект", type="primary"):
                            pdf_b = up_p_pdf.read()
                            meta = {
                                "author": p_author,
                                "title": p_title,
                                "year": p_year,
                                "publisher": p_city,
                                "filename": up_p_pdf.name
                            }
                            src_obj = st.session_state["pdf_library"].add_source(up_p_pdf.name, pdf_b, meta)

                            proj_src_entry = {
                                "id": src_obj.id,
                                "author": p_author,
                                "title": p_title,
                                "year": p_year,
                                "dstu": src_obj.format_dstu_8302(),
                                "total_pages": src_obj.total_pages
                            }
                            active_project["sources"].append(proj_src_entry)
                            project_mgr.update_project(active_project)
                            st.success(f"✅ Джерело «{p_title}» додано у проект! Проіндексовано сторінок: {src_obj.total_pages}")
                            st.rerun()

                        st.markdown("---")
                        st.markdown("##### 🏛️ Швидке додавання нормативної бази ПУА:")
                        if st.button("➕ Додати 6 базових Законів України у проект", use_container_width=True, key=f"add_p_laws_{active_project['id']}"):
                            import fitz
                            from src.academic_writer import PUA_BASELINE_LAWS
                            added_c = 0
                            existing_titles = [s.get("title") for s in active_project.get("sources", [])]
                            for law in PUA_BASELINE_LAWS:
                                if law["title"] not in existing_titles:
                                    doc_law = fitz.open()
                                    page_law = doc_law.new_page()
                                    text_law = f"{law['title']}\n\n{law['snippet']}"
                                    font_path = "/System/Library/Fonts/Supplemental/Arial.ttf"
                                    if os.path.exists(font_path):
                                        page_law.insert_font(fontname="arial", fontfile=font_path)
                                        page_law.insert_text((50, 72), text_law[:500], fontname="arial")
                                    else:
                                        page_law.insert_text((50, 72), text_law[:500])
                                    law_pdf = doc_law.tobytes()
                                    doc_law.close()

                                    src_obj = st.session_state["pdf_library"].add_source(f"{law['author']}.pdf", law_pdf, law)
                                    proj_entry = {
                                        "id": src_obj.id,
                                        "author": law["author"],
                                        "title": law["title"],
                                        "year": law["year"],
                                        "dstu": src_obj.format_dstu_8302(),
                                        "total_pages": 1
                                    }
                                    active_project["sources"].append(proj_entry)
                                    added_c += 1
                            project_mgr.update_project(active_project)
                            st.success(f"✅ Додано Законів України: {added_c} шт.!")
                            st.rerun()

                        st.markdown("---")
                        st.markdown("##### 📚 Прив'язані джерела даного проекту:")
                        p_srcs = active_project.get("sources", [])
                        if not p_srcs:
                            st.info("У цьому проекті ще немає завантажених PDF джерел.")
                        else:
                            for s_idx, ps in enumerate(p_srcs):
                                with st.expander(f"📖 {ps['author']} — {ps['title']} ({ps['year']})"):
                                    st.write(f"**Опис ДСТУ 8302:2015:** `{ps['dstu']}`")
                                    if st.button("🗑️ Видалити джерело з проекту", key=f"del_ps_{s_idx}"):
                                        p_srcs.pop(s_idx)
                                        project_mgr.update_project(active_project)
                                        st.rerun()

                            if st.button("📋 Вставити всі джерела у Розділ «Список використаних джерел»", use_container_width=True):
                                bib_lines = [f"{i+1}. {s['dstu']}" for i, s in enumerate(p_srcs)]
                                bib_formatted_text = "\n".join(bib_lines)
                                active_project["sections"]["references"] = bib_formatted_text
                                st.session_state[f"text_{active_project['id']}_references"] = bib_formatted_text
                                st.session_state[f"_last_sec_val_{active_project['id']}_references"] = bib_formatted_text
                                project_mgr.update_project(active_project)
                                st.success("✅ Список використаних джерел за ДСТУ 8302:2015 сформовано та збережено!")

                    with ctx_col2:
                        st.markdown("##### 🖼️ Додати ілюстрацію / Малюнок / Графік у проект")
                        up_fig = st.file_uploader("Завантажте зображення (PNG/JPG):", type=["png", "jpg", "jpeg"], key=f"fig_up_{active_project['id']}")
                        fig_caption = st.text_input("Підпис рисунка (наприклад: 1.1. Схема органів публічного управління):", value="1.1. Схема функціонування публічної влади", key=f"fc_{active_project['id']}")

                        if up_fig and st.button("📥 Додати малюнок у проект", type="primary"):
                            import uuid
                            fig_b = up_fig.read()
                            fig_id = f"fig_{uuid.uuid4().hex[:6]}"
                            fig_obj = {
                                "id": fig_id,
                                "name": up_fig.name,
                                "caption": fig_caption,
                                "image_bytes": fig_b
                            }
                            active_project["figures"].append(fig_obj)
                            project_mgr.update_project(active_project)
                            st.success(f"✅ Малюнок «{fig_caption}» додано у галерею проекту!")
                            st.rerun()

                        st.markdown("---")
                        st.markdown("##### 🖼️ Галерея малюнків та схем проекту:")
                        p_figs = active_project.get("figures", [])
                        if not p_figs:
                            st.info("Галерея малюнків порожня. Завантажте схеми чи малюнки вище.")
                        else:
                            for f_idx, pf in enumerate(p_figs):
                                with st.container():
                                    st.caption(f"Малюнок: Рис. {pf['caption']}")
                                    st.image(pf["image_bytes"], width=280)

                                    target_sec_for_fig = st.selectbox(
                                        f"Вставити малюнок №{f_idx+1} у розділ:",
                                        options=sections_def,
                                        format_func=lambda s: s["name"],
                                        key=f"sel_sec_fig_{f_idx}"
                                    )
                                    if st.button(f"📥 Вставити у «{target_sec_for_fig['name']}»", key=f"ins_fig_btn_{f_idx}"):
                                        tag = f"\n\n[ІЛЮСТРАЦІЯ: {pf['caption']} | ID: {pf['id']}]\n\n"
                                        curr = active_project["sections"].get(target_sec_for_fig["key"], "")
                                        new_sec_val = curr + tag
                                        active_project["sections"][target_sec_for_fig["key"]] = new_sec_val
                                        st.session_state[f"text_{active_project['id']}_{target_sec_for_fig['key']}"] = new_sec_val
                                        st.session_state[f"_last_sec_val_{active_project['id']}_{target_sec_for_fig['key']}"] = new_sec_val
                                        project_mgr.update_project(active_project)
                                        st.success(f"✅ Малюнок вставлено у розділ «{target_sec_for_fig['name']}»!")
                                    st.markdown("---")

                # SUBTAB 2: SECTION EDITOR & MASTER COMPILER
                with subtab_sec:
                    stats = doc_builder.calculate_stats(doc_type, sections_dict)

                    st.subheader("📊 Загальний обсяг та статистика роботи")
                    st_c1, st_c2, st_c3, st_c4 = st.columns(4)
                    st_c1.metric("Загалом слів", f"{stats['total_words']:,}")
                    st_c2.metric("Загалом символів", f"{stats['total_chars']:,}")
                    st_c3.metric("Оціночний обсяг", f"{stats['total_est_pages']} стор.")

                    if doc_type == "master_thesis":
                        if stats["meets_umo_page_requirement"]:
                            st_c4.metric("Стандарт УМО (60-90 стор.)", "🟢 ВІДПОВІДАЄ")
                        else:
                            st_c4.metric("Стандарт УМО (60-90 стор.)", f"{stats['total_est_pages']}/60-90")
                    else:
                        st_c4.metric("Статус роботи", "🟢 У РЕДАГУВАННІ")

                    # ROADMAP & VISUAL STATUS ACCORDING TO UMO GUIDELINES
                    with st.expander("🗺️ Фронт робіт та Дорожня карта виконання магістерської роботи (за вимогами УМО)", expanded=True):
                        st.markdown("""
                        **Статус підготовки розділів відповідно до стандарту кафедри (60–90 сторінок основного тексту):**  
                        Нижче наведено статус готовності кожного розділу, наявність ілюстрацій та дані, які ще потребують доопрацювання.
                        """)

                        roadmap_data = [
                            {"Розділ": "1. Титульний аркуш", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('title',''))} симв.", "Завдання / Що потребує доопрацювання": "Сформовано за стандартом УМО (здобувач, група, керівник, логотип)"},
                            {"Розділ": "2. Завдання на роботу", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('task',''))} симв.", "Завдання / Що потребує доопрацювання": "Офіційна форма за Додатком Б методички УМО (зав. кафедри проф. Мороз В. В.)"},
                            {"Розділ": "3. Анотація / Abstract", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('abstract',''))} симв.", "Завдання / Що потребує доопрацювання": "Двомовна анотація (укр./англ.) з ключовими словами"},
                            {"Розділ": "4. ЗМІСТ", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('toc',''))} симв.", "Завдання / Що потребує доопрацювання": "Повна наскрізна структура з підрозділами 1.1–1.3, 2.1–2.4, 3.1–3.3"},
                            {"Розділ": "5. ВСТУП", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('intro',''))} симв.", "Завдання / Що потребує доопрацювання": "Повний науковий апарат: об'єкт, предмет, 7 завдань, 6 пунктів новизни, апробація"},
                            {"Розділ": "6. РОЗДІЛ 1 (Теорія)", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('ch1',''))} симв.", "Завдання / Що потребує доопрацювання": "Теорія контролю, аналіз Закону 2923-IX, Порядків 600, 815, досвід Балкан/Колумбії/RD4U"},
                            {"Розділ": "7. РОЗДІЛ 2 (Практика ЮСР)", "Статус": "🟡 В РОБОТІ (85 %)", "Обсяг": f"{len(sections_dict.get('ch2',''))} симв.", "Завдання / Що потребує доопрацювання": "🟠 Потребує: вставки скріншотів руйнувань (Рис. 2.2–2.6 з галереї нижче) та геодезичних координат"},
                            {"Розділ": "8. РОЗДІЛ 3 (Рекомендації)", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('ch3',''))} симв.", "Завдання / Що потребує доопрацювання": "Авторські зміни до Постанов 600, 815, списання комерції, модель ШІ-агентів ОМС"},
                            {"Розділ": "9. ВИСНОВКИ", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('conclusions',''))} симв.", "Завдання / Що потребує доопрацювання": "Наукові підсумки за кожним із 7 завдань дослідження"},
                            {"Розділ": "10. СПИСОК ДЖЕРЕЛ", "Статус": "🟢 ГОТОВО", "Обсяг": f"{len(sections_dict.get('references',''))} симв.", "Завдання / Що потребує доопрацювання": "Стандартизований бібліографічний опис за ДСТУ 8302:2015 (понад 70 джерел)"},
                            {"Розділ": "11. ДОДАТКИ", "Статус": "🟡 В РОБОТІ", "Обсяг": f"{len(sections_dict.get('appendices',''))} симв.", "Завдання / Що потребує доопрацювання": "🟠 Потребує: прикріплення супутникових спектрограм ДКАУ до Додатка Б"}
                        ]
                        st.dataframe(roadmap_data, use_container_width=True)

                    # SCREENSHOTS & EVIDENCE GALLERY
                    with st.expander("🖼️ Фотодокази та скріншоти руйнувань (витягнуті з відеоархіву ОМС)", expanded=False):
                        st.caption("Ці скріншоти автоматично витягнуті з оперативних відео Юнаківської громади та готові для вставки в текст як ілюстрації (Рис. 2.X):")

                        scr_dir = os.path.join(os.path.dirname(__file__), "screenshots")
                        if os.path.exists(scr_dir):
                            scr_files = [f for f in os.listdir(scr_dir) if f.lower().endswith(('.jpg', '.jpeg', '.png'))]
                            s_cols = st.columns(min(3, max(1, len(scr_files))))
                            for idx, sf in enumerate(scr_files):
                                c_target = s_cols[idx % len(s_cols)]
                                with c_target:
                                    img_path = os.path.join(scr_dir, sf)
                                    st.image(img_path, caption=sf.replace('.jpg', '').replace('.jpeg', ''), use_container_width=True)
                                    st.code(f"Рис. 2.{idx+2}. {sf.replace('_', ' ').replace('.jpg', '')}", language="text")

                    st.markdown("---")
                    w_col1, w_col2 = st.columns([1, 1])

                    with w_col1:
                        st.subheader("📝 Вибір та редагування розділу")
                        sec_keys = [s["key"] for s in sections_def]
                        sec_pref_key = f"active_sec_{active_project['id']}"

                        # Read from query param or persisted state
                        saved_sec = None
                        if "sec" in st.query_params and st.query_params["sec"] in sec_keys:
                            saved_sec = st.query_params["sec"]
                        else:
                            saved_sec = _persisted_state.get(sec_pref_key)

                        def_sec_idx = sec_keys.index(saved_sec) if saved_sec in sec_keys else 4  # Default to Intro (idx 4) instead of empty Title!

                        def _on_sec_select_change():
                            cur_sel = st.session_state.get(f"sec_select_{active_project['id']}")
                            if cur_sel:
                                save_app_state({sec_pref_key: cur_sel["key"]})
                                st.query_params["sec"] = cur_sel["key"]

                        selected_sec_def = st.selectbox(
                            "Оберіть розділ для редагування:",
                            options=sections_def,
                            index=def_sec_idx,
                            format_func=lambda s: f"{s['name']} ({len(sections_dict.get(s['key'], ''))} симв.)",
                            key=f"sec_select_{active_project['id']}",
                            on_change=_on_sec_select_change
                        )
                        save_app_state({sec_pref_key: selected_sec_def["key"]})
                        st.query_params["sec"] = selected_sec_def["key"]

                        sec_key = selected_sec_def["key"]
                        sec_name = selected_sec_def["name"]
                        current_text = sections_dict.get(sec_key, "")

                        text_widget_key = f"text_{active_project['id']}_{sec_key}"
                        last_val_key = f"_last_sec_val_{active_project['id']}_{sec_key}"

                        if text_widget_key not in st.session_state or st.session_state.get(last_val_key) != current_text:
                            st.session_state[text_widget_key] = current_text
                            st.session_state[last_val_key] = current_text

                        edited_text = st.text_area(
                            f"Текст розділу «{sec_name}»:",
                            value=st.session_state[text_widget_key],
                            height=420,
                            key=text_widget_key
                        )

                        if edited_text != current_text:
                            active_project["sections"][sec_key] = edited_text
                            st.session_state[last_val_key] = edited_text
                            project_mgr.update_project(active_project)
                            st.toast(f"💾 Розділ «{sec_name}» збережено!", icon="✅")

                        s_words = len(edited_text.split()) if edited_text else 0
                        s_chars = len(edited_text) if edited_text else 0
                        st.caption(f"📝 Розділ «{sec_name}»: **{s_words}** слів | **{s_chars}** символів (~{round(s_chars/1800.0, 1)} стор.)")

                        if edited_text and st.button(f"🧹 Академічне вичитування розділу «{sec_name}»", key=f"polish_sec_{active_project['id']}_{sec_key}", use_container_width=True):
                            with st.spinner("Перетворення тексту на академічний стиль УМО..."):
                                polished = st.session_state["academic_writer"].polish_academic_text(edited_text)
                                active_project["sections"][sec_key] = polished
                                st.session_state[text_widget_key] = polished
                                st.session_state[last_val_key] = polished
                                project_mgr.update_project(active_project)
                                st.toast(f"✅ Розділ «{sec_name}» стилізовано під науковий стандарт УМО!", icon="✨")
                                st.rerun()

                        # IF EDITING APPENDICES: SHOW SEPARATE TABBED CARDS FOR EACH ACT
                        if sec_key == "appendices":
                            st.markdown("---")
                            st.markdown("##### 🏛️ Окремі бланки та акти Комісії (візуально розділені):")
                            app_act_tabs = st.tabs([
                                "Акт 042 (Храпівщина)",
                                "Акт 058 (Кияниця 2-пов.)",
                                "Акт ДЗЗ (Екопродукт)",
                                "Рішення (Співвласник РФ)",
                                "ДКАУ (Знімки)",
                                "Фототаблиця"
                            ])
                            app_splits = re.split(r'(ДОДАТОК\s+[А-ЯA-Z])', edited_text)
                            acts_dict = {}
                            for idx in range(1, len(app_splits), 2):
                                hdr = app_splits[idx].strip()
                                bdy = app_splits[idx+1].strip() if idx+1 < len(app_splits) else ""
                                acts_dict[hdr] = bdy

                            keys_list = ["ДОДАТОК А", "ДОДАТОК Б", "ДОДАТОК В", "ДОДАТОК Г", "ДОДАТОК Д", "ДОДАТОК Е"]
                            for i, k in enumerate(keys_list):
                                with app_act_tabs[i]:
                                    if k in acts_dict:
                                        st.markdown(f"#### 📄 {k}")
                                        st.info(acts_dict[k])
                                    else:
                                        st.caption(f"Додаток {k} формується або редагується у полі вище.")

                    with w_col2:
                        st.subheader("📦 Збірний документ Word (.docx)")
                        st.markdown("""
                        Автоматично формується підсумковий Word-документ із:
                        - **Офіційним титульним аркушем** (ПІБ, Група, Кафедра, Керівник та **Логотип ЗВО** з Налаштувань).
                        - **Вбудованими малюнками та графіками** під відповідними розділами (`Рис. X.Y`).
                        - **Наскрізною нумерацією сторінок** у правому верхньому куті (починаючи з 2 сторінки).
                        - **Розривами сторінок** перед кожною структурною частиною та перед **кожним Додатком**.
                        """)

                        figures_dict = {}
                        for fig in active_project.get("figures", []):
                            figures_dict[fig["id"]] = fig

                        selected_logo_bg = st.selectbox(
                            "🖼️ Оберіть варіант логотипу ЗВО для титульного аркуша:",
                            options=["light", "dark", "blue"],
                            format_func=lambda x: {
                                "light": "⚪ Білий фон (для роздрукування Word)",
                                "dark": "🔵 Синій / Темний фон",
                                "blue": "🩵 Голубий / Блакитний фон"
                            }[x],
                            key=f"logo_bg_select_{active_project['id']}"
                        )

                        master_docx_bytes = doc_builder.build_master_docx(
                            project_title=active_project["title"],
                            doc_type=doc_type,
                            sections_content=sections_dict,
                            profile_data=st.session_state["user_profile"],
                            figures_dict=figures_dict,
                            logo_variant=selected_logo_bg
                        )

                        st.download_button(
                            "📦 Завантажити ПОВНИЙ файл (.docx)",
                            data=master_docx_bytes,
                            file_name=f"МАГІСТЕРСЬКА_РОБОТА_Нізамієв_ПОВНИЙ_ТЕКСТ.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            type="primary",
                            use_container_width=True
                        )

                        st.markdown("---")
                        st.subheader("📄 Перегляд поточної сторінки A4")
                        preview_html = st.session_state["sanitizer"].generate_highlighted_html(edited_text)
                        st.markdown(preview_html, unsafe_allow_html=True)

                    # ==========================================
                    # FULL TEXT READER FOR THE ENTIRE THESIS
                    # ==========================================
                    st.markdown("---")
                    with st.expander("📖 ПОВНИЙ ТЕКСТ РОБОТИ (Наскрізне читання всіх 11 розділів та додатків разом)", expanded=True):
                        st.markdown("### 📜 Повний наскрізний текст магістерської роботи")
                        st.caption("Тут ви можете читати роботу цілком від Титульного аркуша до останнього Додатка, або швидко копіювати текст.")

                        full_text_parts = []
                        for s_def in sections_def:
                            s_k = s_def["key"]
                            s_t = s_def["name"]
                            content_part = sections_dict.get(s_k, "").strip()
                            if content_part:
                                full_text_parts.append(f"\n\n{'='*50}\n### {s_t}\n{'='*50}\n\n{content_part}")

                        compiled_full_str = "\n".join(full_text_parts)

                        f_col1, f_col2, f_col3 = st.columns([1, 1, 1])
                        with f_col1:
                            st.metric("Загальний обсяг роботи", f"{len(compiled_full_str):,} симв. (~{round(len(compiled_full_str)/1800.0, 1)} стор.)")
                        with f_col2:
                            st.download_button(
                                "📥 Завантажити текст (.txt)",
                                data=compiled_full_str.encode("utf-8"),
                                file_name=f"МАГІСТЕРСЬКА_РОБОТА_Нізамієв_ПОВНИЙ_ТЕКСТ.txt",
                                mime="text/plain",
                                use_container_width=True
                            )
                        with f_col3:
                            st.download_button(
                                "📦 Завантажити повний Word (.docx)",
                                data=master_docx_bytes,
                                file_name=f"МАГІСТЕРСЬКА_РОБОТА_Нізамієв_ПОВНИЙ_ТЕКСТ.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                type="primary",
                                use_container_width=True
                            )

                        ft_mode = st.radio("Режим перегляду тексту:", ["📜 Суцільний сувій (читати всю роботу від початку до кінця)", "📑 За окремими розділами"], horizontal=True, key="ft_view_mode_toggle")

                        if ft_mode == "📜 Суцільний сувій (читати всю роботу від початку до кінця)":
                            for s_def in sections_def:
                                s_k = s_def["key"]
                                s_name = s_def["name"]
                                s_h = s_def["heading"]
                                s_body = sections_dict.get(s_k, "").strip()
                                if not s_body:
                                    continue
                                st.markdown(f"## 📌 {s_name}")
                                if s_k == "appendices":
                                    app_parts = re.split(r'(ДОДАТОК\s+[А-ЯA-Z])', s_body)
                                    if len(app_parts) > 1:
                                        for a_idx in range(1, len(app_parts), 2):
                                            app_tag = app_parts[a_idx].strip()
                                            app_content = app_parts[a_idx+1].strip() if a_idx+1 < len(app_parts) else ""
                                            with st.container():
                                                st.markdown(f"### 📎 {app_tag}")
                                                st.info(app_content)
                                    else:
                                        st.markdown(s_body)
                                else:
                                    st.markdown(s_body)
                                st.markdown("---")
                        else:
                            ft_tabs = st.tabs([s["name"].split(". ")[-1] for s in sections_def])
                            for tab_i, s_def in enumerate(sections_def):
                                with ft_tabs[tab_i]:
                                    s_k = s_def["key"]
                                    s_body = sections_dict.get(s_k, "").strip()
                                    if s_body:
                                        st.markdown(s_body)
                                    else:
                                        st.info("Розділ ще не наповнено.")

                # SUBTAB 3: GROUNDED AI WRITER (NotebookLM Mode)
                with subtab_ai:
                    ai_col1, ai_col2 = st.columns([1, 1])

                    with ai_col1:
                        st.subheader("⚙️ ШІ-Генерація на основі джерел та Архіву")
                        st.markdown("Оберіть джерела, завантажені у **цей проект**, або підключіть ваш **Глобальний Архів робіт**.")

                        ai_sec_type = st.selectbox("Тип розділу:", [s["name"] for s in sections_def], key="ai_sec_sel_type")
                        ai_sec_title = st.text_input("Назва розділу / тема:", value=active_project["title"], key="ai_sec_sel_title")
                        ai_topic_desc = st.text_area("Ключові завдання та тези:", value="Проаналізувати сутність поняття, оглянути наукові підходи та нормативно-правове регулювання.", key="ai_sec_sel_desc")

                        use_archive = st.checkbox("🧠 Залучити власні матеріали з Архіву робіт", value=True)

                        proj_sources = active_project.get("sources", [])
                        selected_sources_quotes = []

                        if proj_sources:
                            sel_src_indices = st.multiselect(
                                "Оберіть джерела даного проекту:",
                                options=list(range(len(proj_sources))),
                                format_func=lambda idx: f"{proj_sources[idx]['author']} — {proj_sources[idx]['title']}"
                            )
                            lib = st.session_state["pdf_library"]
                            if sel_src_indices and ai_topic_desc:
                                sel_src_ids = [proj_sources[i]["id"] for i in sel_src_indices if "id" in proj_sources[i]]
                                all_q = lib.search_quotes(ai_topic_desc, top_k=10)
                                selected_sources_quotes = [q for q in all_q if q["source_id"] in sel_src_ids]

                        # Retrieve matching passages from Global Study Archive if checked
                        if use_archive and ai_topic_desc:
                            arch_mgr = st.session_state["study_archive"]
                            arch_matches = arch_mgr.search_archive(ai_topic_desc, top_k=3)
                            for am in arch_matches:
                                selected_sources_quotes.append({
                                    "author": f"Власний архів ({am['category']})",
                                    "year": "2024",
                                    "title": am["filename"],
                                    "snippet": am["snippet"],
                                    "in_text_citation": am["citation"]
                                })

                        if st.button("🚀 Згенерувати науковий розділ (Gemini 2.0 Flash)", type="primary", use_container_width=True):
                            with st.spinner("Синтез наукового тексту за джерелами та архівом..."):
                                gen_t = st.session_state["academic_writer"].generate_section(
                                    section_title=ai_sec_title,
                                    topic_description=ai_topic_desc,
                                    relevant_quotes=selected_sources_quotes,
                                    section_type=ai_sec_type
                                )
                                st.session_state["generated_text"] = gen_t
                                st.session_state["academic_editor_area"] = gen_t
                                save_app_state({
                                    "generated_text": gen_t,
                                    "academic_editor_area": gen_t
                                })

                    with ai_col2:
                        st.subheader("📝 Згенерований науковий текст")
                        gen_area = st.text_area("Результат ШІ-синтезу:", value=st.session_state["academic_editor_area"], height=380, key="area_gen_res_proj")
                        if gen_area != st.session_state["academic_editor_area"]:
                            st.session_state["academic_editor_area"] = gen_area
                            save_app_state({"academic_editor_area": gen_area})

                        target_sec = st.selectbox("Оберіть цільовий розділ проекту для вставки:", options=sections_def, format_func=lambda s: s["name"], key="ai_target_sec")
                        if st.button("📥 Зберегти цей текст у обраний розділ проекту", type="primary", use_container_width=True):
                            active_project["sections"][target_sec["key"]] = gen_area
                            st.session_state[f"text_{active_project['id']}_{target_sec['key']}"] = gen_area
                            st.session_state[f"_last_sec_val_{active_project['id']}_{target_sec['key']}"] = gen_area
                            project_mgr.update_project(active_project)
                            st.success(f"✅ Текст успішно збережено у розділ «{target_sec['name']}»!")

                # SUBTAB 4: DEFENSE PREPARATION (Speech & Q&A)
                with subtab_defense:
                    st.subheader("🎓 Комплекс підготовки до захисту робіт (УМО ПУА 281)")
                    st.markdown("""
                    Автоматична генерація **офіційної доповіді здобувача на 5 хвилин**, підготовка **5 гострих запитань від Екзаменаційної комісії УМО** та вивантаження матеріалів.
                    """)

                    d_col1, d_col2 = st.columns([1, 1])

                    with d_col1:
                        st.subheader("📢 1. Доповідь здобувача на захисті (5 хвилин)")
                        if st.button("🚀 Згенерувати доповідь для Комісії УМО", type="primary", use_container_width=True, key=f"gen_speech_btn_{active_project['id']}"):
                            with st.spinner("Формування тексту доповіді згідно з вимогами УМО..."):
                                speech = st.session_state["academic_writer"].generate_defense_speech(
                                    project_title=active_project["title"],
                                    doc_type=doc_type,
                                    sections_content=sections_dict,
                                    user_profile=st.session_state["user_profile"]
                                )
                                st.session_state[f"defense_speech_{active_project['id']}"] = speech

                        speech_text = st.session_state.get(f"defense_speech_{active_project['id']}", "")
                        if speech_text:
                            st.text_area("Текст виступу перед Екзаменаційною комісією:", value=speech_text, height=360, key=f"speech_area_{active_project['id']}")
                            st.download_button("💾 Завантажити доповідь (.txt)", speech_text, file_name=f"DEFENSE_SPEECH_{active_project['title'][:25]}.txt", use_container_width=True)

                    with d_col2:
                        st.subheader("❓ 2. Можливі запитання та відповіді Комісії")
                        qa_items = st.session_state["academic_writer"].generate_defense_qa(
                            project_title=active_project["title"],
                            doc_type=doc_type,
                            sections_content=sections_dict
                        )
                        for q_idx, qa in enumerate(qa_items, 1):
                            with st.expander(f"❓ **Запитання №{q_idx}:** {qa['question']}"):
                                st.write(f"💡 **Рекомендована відповідь магістра:**\n{qa['answer']}")

                # ----------------------------------------------------
                # SUBTAB 5: KNOWLEDGE LEDGER OF CASES & EVIDENCE
                # ----------------------------------------------------
                with subtab_cases:
                    st.subheader("⚖️ Реєстр практичних кейсів, правових колізій та доказової бази ОМС")
                    st.markdown("""
                    Наскрізний реєстр реальних ситуацій Юнаківської громади, які формують аналітичну та наукову новизну дослідження. 
                    Усі кейси прив'язані до первинних архівів (відео, фото, витяги протоколів) та містять конкретні нормотворчі пропозиції до Постанов КМУ № 600, № 815 і Закону № 2923-IX.
                    """)

                    ledger_file = os.path.join(os.path.dirname(__file__), "knowledge_ledger.json")
                    ledger_data = {"cases": []}
                    if os.path.exists(ledger_file):
                        try:
                            with open(ledger_file, "r", encoding="utf-8") as f:
                                ledger_data = json.load(f)
                        except Exception:
                            pass

                    c_cases = ledger_data.get("cases", [])

                    # Download button for DOCX registry
                    doc_path_reg = "/Users/mac/Library/CloudStorage/GoogleDrive-nrm190280@gmail.com/Мій диск/ПУА/Магістерська/РЕЄСТР_КЕЙСІВ_ТА_ДОКАЗОВОЇ_БАЗИ.docx"
                    if os.path.exists(doc_path_reg):
                        with open(doc_path_reg, "rb") as df:
                            st.download_button(
                                "📥 Завантажити повний Реєстр у форматі Word (.docx)",
                                data=df.read(),
                                file_name="РЕЄСТР_КЕЙСІВ_ТА_ДОКАЗОВОЇ_БАЗИ_Нізамієв.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                type="primary",
                                use_container_width=True
                            )

                    st.markdown(f"##### 📋 Зафіксовано кейсів та колізій: **{len(c_cases)}**")
                    for c in c_cases:
                        with st.expander(f"📌 **[{c['id']}] {c['title']}** ({c['settlement']})", expanded=False):
                            st.markdown(f"**📍 Локація:** {c['settlement']}")
                            st.markdown(f"**📂 Доказова база:** `{c['source_files']}`")
                            st.markdown(f"**⚠️ Правова колізія:**\n> {c['conflict']}")
                            st.markdown(f"**💡 Нормотворча пропозиція:**\n> {c['proposal']}")
                            st.markdown(f"**📖 Відображення в роботі:** `{c['section_thesis']}`")

                    st.markdown("---")
                    st.markdown("##### ➕ Зафіксувати нову колізію або нормотворчу ініціативу")
                    with st.form("add_case_form"):
                        new_c_title = st.text_input("Назва кейсу / проблеми:")
                        new_c_settlement = st.text_input("Населений пункт / об'єкт:", value="Юнаківська ТГ")
                        new_c_sources = st.text_input("Файли / первинні докази:", placeholder="напр., Акт обстеження №..., відео...")
                        new_c_conflict = st.text_area("Суть правової колізії або управлінської проблеми:")
                        new_c_proposal = st.text_area("Нормотворча або управлінська пропозиція (до якої постанови/закону):")
                        new_c_section = st.text_input("Розділ магістерської / практики:", value="Розділ 2 та 3")

                        submit_c = st.form_submit_button("💾 Зберегти до Реєстру та синхронізувати з Word", type="primary")
                        if submit_c:
                            if new_c_title and new_c_conflict:
                                next_id = f"CASE-{len(c_cases)+1:02d}"
                                new_entry = {
                                    "id": next_id,
                                    "title": new_c_title,
                                    "settlement": new_c_settlement,
                                    "source_files": new_c_sources,
                                    "conflict": new_c_conflict,
                                    "proposal": new_c_proposal,
                                    "section_thesis": new_c_section
                                }
                                c_cases.append(new_entry)
                                with open(ledger_file, "w", encoding="utf-8") as f:
                                    json.dump({"updated_at": "2026-10-01", "cases": c_cases}, f, ensure_ascii=False, indent=2)
                                st.success(f"✅ Кейс {next_id} успішно додано до бази знань!")
                                st.rerun()
                            else:
                                st.warning("Заповніть назву та суть проблеми!")

        # DASHBOARD MODE
        else:
            st.subheader("✨ Створити новий академічний проект")

            f_col1, f_col2 = st.columns([2, 1])
            with f_col1:
                c_form1, c_form2 = st.columns([2, 1])
                with c_form1:
                    new_title = st.text_input("Введіть тему роботи або презентації:", placeholder="наприклад: Механізми державного регулювання розвитку енергетики")
                with c_form2:
                    new_type = st.selectbox(
                        "Тип проекту:",
                        options=list(PROJECT_TYPES.keys()),
                        format_func=lambda k: PROJECT_TYPES[k]["name"]
                    )
                if st.button("🚀 Створити проект та відкрити розділи", type="primary", use_container_width=True):
                    if new_title:
                        created_p = project_mgr.create_project(new_title, new_type)
                        set_active_project(created_p["id"])
                        st.toast("🎉 Проект створено!", icon="✅")
                        st.rerun()
                    else:
                        st.warning("Будь ласка, введіть тему роботи.")

            with f_col2:
                st.info("""
                **💡 Як працює платформа:**
                1. Введіть **Тему** та оберіть **Тип роботи**.
                2. Відкриються структуровані розділи (Титул, Вступ, Розділи, Висновки).
                3. Наповнюйте текст та завантажуйте готові **.docx**, **.pdf** або **.pptx** файли!
                """)

            st.markdown("---")
            st.subheader(f"📋 Ваші збережені проекти ({len(projects)} шт.)")

            if not projects:
                st.info("ℹ️ У вас ще немає створених проектів. Введіть тему вище та натисніть «Створити».")
            else:
                for p in projects:
                    with st.container():
                        col_p1, col_p2, col_p3 = st.columns([4, 2, 1])
                        with col_p1:
                            st.markdown(f"### 📌 {p['title']}")
                            st.caption(f"Тип: **{p['doc_type_name']}** | Створено: {p['created_at']} | Оновлено: {p['updated_at']}")
                        with col_p2:
                            if st.button("📂 Відкрити робочу область", key=f"open_{p['id']}", use_container_width=True, type="primary"):
                                set_active_project(p["id"])
                                st.rerun()
                        with col_p3:
                            if st.button("🗑️ Видалити", key=f"del_{p['id']}", use_container_width=True):
                                project_mgr.delete_project(p["id"])
                                if st.session_state.get("active_project_id") == p["id"]:
                                    set_active_project(None)
                                st.toast("Проект видалено", icon="🗑️")
                                st.rerun()
                        st.markdown("---")


    # ==========================================
    # TAB 3: GOVPREP AI EXAM & DEFENSE SIMULATOR
    # ==========================================
    elif selected_nav == NAV_OPTIONS[3]:
        st.header("🎯 ШІ-Тренажер ПУА: Тести ЄДКІ та Іспити")

        # 5 distinct prominent navigation buttons for quick mode switching
        SIM_MODES = [
            ("📝 1. ТЕСТУВАННЯ ЄДКІ 281", "tests"),
            ("📚 2. Лекції & Конспекти", "courses"),
            ("🎓 3. Симулятор Захисту Диплома", "defense"),
            ("🆕 4. ШІ-Генератор Курсів", "generator"),
            ("📊 5. Журнал Звітів & Протоколи", "history")
        ]

        if "sim_active_submode" not in st.session_state:
            st.session_state["sim_active_submode"] = "tests"  # Default directly to tests!

        sub_cols = st.columns(len(SIM_MODES))
        for idx, (label, mode_id) in enumerate(SIM_MODES):
            with sub_cols[idx]:
                is_active = (st.session_state["sim_active_submode"] == mode_id)
                btn_type = "primary" if is_active else "secondary"
                if st.button(label, key=f"sim_mode_btn_{mode_id}", type=btn_type, use_container_width=True):
                    st.session_state["sim_active_submode"] = mode_id
                    st.rerun()

        govprep_sim = st.session_state["govprep_sim"]
        active_mode = st.session_state["sim_active_submode"]

        # ----------------------------------------------------
        # MODE 1: MASTER THESIS DEFENSE SIMULATOR (UMO EK)
        # ----------------------------------------------------
        if active_mode == "defense":
            st.subheader("🎓 Симуляція Захисту Роботи перед Екзаменаційною Комісією УМО")
            st.caption("Члени ЕК ставлять запитання щодо актуальності, нормативної бази та рекомендацій.")

            projects = st.session_state["project_mgr"].load_projects()
            active_id = st.session_state.get("active_project_id")

            selected_proj = None
            if projects:
                proj_options = {p["id"]: f"{p['title']} ({p['doc_type_name']})" for p in projects}
                default_index = 0
                if active_id and active_id in proj_options:
                    default_index = list(proj_options.keys()).index(active_id)

                sel_pid = st.selectbox(
                    "Оберіть проект для захисту перед комісією:",
                    options=list(proj_options.keys()),
                    format_func=lambda x: proj_options[x],
                    index=default_index,
                    key="defense_proj_select"
                )
                for p in projects:
                    if p["id"] == sel_pid:
                        selected_proj = p
                        break

            if selected_proj:
                st.info(f"📌 **Тема роботи на захисті:** «{selected_proj['title']}» | Тип: **{selected_proj['doc_type_name']}**")
                sec_summary = ""
                for k, v in selected_proj.get("sections", {}).items():
                    if v and len(v.strip()) > 20:
                        sec_summary += f"\n--- {k} ---\n" + v[:400]

                d_col1, d_col2 = st.columns([1, 1])

                with d_col1:
                    st.markdown("##### 🏛️ Отримати запитання від Екзаменаційної комісії")
                    if st.button("🎲 Поставити запитання від комісії", type="primary", use_container_width=True):
                        with st.spinner("Члени ЕК аналізують роботу та формулюють запитання..."):
                            q_data = govprep_sim.generate_defense_question(
                                project_title=selected_proj["title"],
                                doc_type=selected_proj["doc_type_name"],
                                sections_summary=sec_summary,
                                academic_writer=st.session_state["academic_writer"]
                            )
                            st.session_state["current_defense_q"] = q_data
                            st.session_state["last_defense_eval"] = None
                            save_app_state({"current_defense_q": q_data, "last_defense_eval": None})

                    curr_q = st.session_state.get("current_defense_q")
                    if curr_q:
                        st.markdown("---")
                        st.warning(f"### 💬 {curr_q['member_role']} ({curr_q['member_name']}):")
                        st.markdown(f"**«{curr_q['question']}»**")

                        ans_input = st.text_area(
                            "Ваша усна відповідь комісії:",
                            height=160,
                            placeholder="Шановний Голово, шановні члени комісії! Відповідаючи на ваше запитання...",
                            key="user_defense_ans_input"
                        )

                        if st.button("🎤 Скласти відповідь комісії", type="primary", use_container_width=True):
                            if ans_input:
                                with st.spinner("Екзаменаційна комісія оцінює вашу відповідь..."):
                                    eval_res = govprep_sim.evaluate_defense_answer(
                                        question_data=curr_q,
                                        user_answer=ans_input,
                                        project_title=selected_proj["title"],
                                        academic_writer=st.session_state["academic_writer"]
                                    )
                                    st.session_state["last_defense_eval"] = eval_res
                                    save_app_state({"last_defense_eval": eval_res})
                            else:
                                st.warning("Будь ласка, введіть вашу відповідь перед подачею.")

                with d_col2:
                    st.markdown("##### 📊 Протокол та Оцінка Екзаменаційної Комісії")
                    eval_res = st.session_state.get("last_defense_eval")
                    if eval_res:
                        st.success(f"### Оцінка ЕК: {eval_res.get('grade', '85 балів (Добре)')}")
                        st.write(f"**Статус:** {eval_res.get('status', 'ПОЗИТИВНО')}")
                        st.info(f"**Аналіз відповіді:** {eval_res.get('evaluation', '')}")
                        st.markdown(f"**👍 Сильні сторони:** {eval_res.get('strengths', '')}")
                        st.markdown(f"**💡 Рекомендації до захисту:** {eval_res.get('recommendations', '')}")
                    else:
                        st.info("ℹ️ Згенеруйте запитання комісії та введіть відповідь ліворуч, щоб отримати оцінку та рекомендації.")
            else:
                st.warning("ℹ️ Створіть проект у Табі «1. МОЇ ПРОЕКТИ», щоб протестувати захист перед комісією.")

        # ----------------------------------------------------
        # MODE 2: COURSES, LECTURES & SLIDES GALLERY
        # ----------------------------------------------------
        elif active_mode == "courses":
            st.subheader("📚 Мої навчальні курси, лекційні конспекти та слайди")

            courses = govprep_sim.get_courses_list()
            if not courses:
                st.info("У вас поки немає створених курсів. Перейдіть до режиму «🆕 4. ШІ-Генератор Курсів», щоб створити курс.")
            else:
                c_sel_id = st.session_state.get("selected_govprep_course_id")

                # COURSE LIST / SELECTION GRID
                if not c_sel_id:
                    st.markdown("Оберіть навчальний курс для перегляду конспектів, слайдів та складання модульних тестів:")
                    c_cols = st.columns(3)
                    for idx, c in enumerate(courses):
                        with c_cols[idx % 3]:
                            st.markdown(f"""
                            <div style="background: #18181b; border: 1px solid #27272a; border-radius: 12px; padding: 1.2rem; min-height: 180px; border-left: 5px solid #3b82f6; margin-bottom: 10px;">
                                <h4 style="color: white; margin-top:0;">📚 {c['title']}</h4>
                                <p style="color: #a1a1aa; font-size: 0.85rem; line-height: 1.4;">{c.get('description', '')[:120]}...</p>
                                <p style="color: #38bdf8; font-size: 0.8rem; font-weight: 600;">Модулів: {len(c.get('modules', []))}</p>
                            </div>
                            """, unsafe_allow_html=True)
                            if st.button(f"📖 Відкрити «{c['title'][:20]}...»", key=f"open_c_btn_{idx}", type="primary", use_container_width=True):
                                c_id = c.get("id", idx)
                                st.session_state["selected_govprep_course_id"] = c_id
                                save_app_state({"selected_govprep_course_id": c_id})
                                st.rerun()
                else:
                    current_c = govprep_sim.get_course_by_id(c_sel_id)
                    if not current_c:
                        st.session_state["selected_govprep_course_id"] = None
                        save_app_state({"selected_govprep_course_id": None})
                        st.rerun()

                    col_c_back, col_c_del = st.columns([4, 1])
                    with col_c_back:
                        if st.button("⬅️ Повернутися до списку всіх курсів", key="back_to_courses_list"):
                            st.session_state["selected_govprep_course_id"] = None
                            save_app_state({"selected_govprep_course_id": None})
                            st.rerun()
                    with col_c_del:
                        if st.button("🗑️ Видалити цей курс", key=f"del_c_{c_sel_id}"):
                            govprep_sim.delete_course(c_sel_id)
                            st.session_state["selected_govprep_course_id"] = None
                            save_app_state({"selected_govprep_course_id": None})
                            st.toast("Курс видалено!", icon="🗑️")
                            st.rerun()

                    st.markdown(f"## 📚 {current_c['title']}")
                    st.markdown(f"**Анотація:** {current_c.get('description', '')}")

                    modules = current_c.get("modules", [])
                    if not modules:
                        st.warning("У цьому курсі ще немає модулів.")
                    else:
                        mod_names = [m.get("name", f"Модуль {i+1}") for i, m in enumerate(modules)]
                        sel_m_idx = st.selectbox(
                            "Оберіть навчальний модуль:",
                            options=list(range(len(mod_names))),
                            format_func=lambda i: f"Модуль {i+1}: {mod_names[i]}"
                        )

                        cur_mod = modules[sel_m_idx]

                        m_tab_theory, m_tab_slides, m_tab_quiz = st.tabs([
                            "📖 1. Лекційний конспект",
                            "📊 2. Візуальні слайди",
                            "🧠 3. Модульне тестування"
                        ])

                        # 1. LECTURE CONSPECTUS
                        with m_tab_theory:
                            st.markdown(f"### 📖 {cur_mod.get('name')}")
                            st.markdown(f"<div style='background-color: rgba(255,255,255,0.03); border-left: 4px solid #3b82f6; padding: 1.5rem; border-radius: 8px;'>{cur_mod.get('content', '')}</div>", unsafe_allow_html=True)

                        # 2. VISUAL SLIDES
                        with m_tab_slides:
                            st.markdown(f"### 📊 Презентація модуля: {cur_mod.get('name')}")
                            slides = cur_mod.get("slides", [])
                            if not slides:
                                st.info("Для цього модуля немає попередньо згенерованих слайдів.")
                            else:
                                sl_idx_key = f"slide_idx_{c_sel_id}_{sel_m_idx}"
                                if sl_idx_key not in st.session_state:
                                    st.session_state[sl_idx_key] = 0

                                c_sl_idx = st.session_state[sl_idx_key]
                                if c_sl_idx >= len(slides):
                                    c_sl_idx = 0

                                slide_item = slides[c_sl_idx]
                                bullets_html = "".join([f"<li style='margin-bottom:8px;'>{b}</li>" for b in slide_item.get("bullets", [])])

                                st.markdown(f"""
                                <div style="background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%); border: 1px solid #3b82f6; border-radius: 16px; padding: 2rem; margin-bottom: 1rem;">
                                    <div style="color: #38bdf8; font-size: 0.8rem; font-weight: 700; text-transform: uppercase;">Слайд {c_sl_idx+1} з {len(slides)}</div>
                                    <h3 style="color: white; margin-top: 5px;">{slide_item.get('title', '')}</h3>
                                    <ul style="color: #e2e8f0; font-size: 1.05rem; line-height: 1.6;">{bullets_html}</ul>
                                </div>
                                """, unsafe_allow_html=True)

                                col_sl_p, col_sl_n = st.columns(2)
                                with col_sl_p:
                                    if st.button("⬅️ Попередній слайд", key=f"prev_sl_{c_sel_id}_{sel_m_idx}") and c_sl_idx > 0:
                                        st.session_state[sl_idx_key] -= 1
                                        st.rerun()
                                with col_sl_n:
                                    if st.button("Наступний слайд ➡️", key=f"next_sl_{c_sel_id}_{sel_m_idx}") and c_sl_idx < len(slides) - 1:
                                        st.session_state[sl_idx_key] += 1
                                        st.rerun()

                        # 3. MODULE QUIZ
                        with m_tab_quiz:
                            st.markdown(f"### 🧠 Експрес-тестування до модуля: {cur_mod.get('name')}")
                            mod_qs = cur_mod.get("questions", [])
                            if not mod_qs:
                                st.info("У цьому модулі ще немає тестових питань.")
                            else:
                                st.info(f"Усього питань у тесті модуля: **{len(mod_qs)}**")
                                for q_i, q_obj in enumerate(mod_qs):
                                    st.markdown(f"**Запитання {q_i+1}:** {q_obj.get('question')}")
                                    opts = q_obj.get("options", [])
                                    corr = q_obj.get("correct", 0)

                                    user_choice = st.radio(
                                        "Оберіть відповідь:",
                                        options=opts,
                                        key=f"mod_q_{c_sel_id}_{sel_m_idx}_{q_i}"
                                    )
                                    if st.button(f"Перевірити №{q_i+1}", key=f"check_btn_{c_sel_id}_{sel_m_idx}_{q_i}"):
                                        ch_idx = opts.index(user_choice)
                                        if ch_idx == corr:
                                            st.success("🎉 Правильно!")
                                        else:
                                            st.error(f"❌ Невірно. Правильно: **{opts[corr]}**")
                                        if q_obj.get("explanation"):
                                            st.info(f"📖 **Юридичне роз'яснення:** {q_obj.get('explanation')}")
                                    st.markdown("---")

        # ----------------------------------------------------
        # MODE 4: AI COURSE GENERATOR (FROM TOPIC OR FILE)
        # ----------------------------------------------------
        elif active_mode == "generator":
            st.subheader("🆕 ШІ-Генератор Нових Освітніх Курсів")
            st.markdown("Створюйте власні інтерактивні курси з лекціями, слайдами та тестами під **будь-яку тему** або **завантажений документ (PDF, DOCX, TXT)**!")

            gen_source_mode = st.radio("Джерело для створення нового курсу:", ["✍️ Ввести тему / Текстовий запит", "📂 Завантажити навчальний документ (PDF, DOCX, TXT)"], horizontal=True)

            gen_topic_text = ""
            if gen_source_mode == "✍️ Ввести тему / Текстовий запит":
                gen_topic_text = st.text_input(
                    "Тема нового курсу:",
                    placeholder="наприклад: Електронне урядування та цифрові трансформації в громадах"
                )
            else:
                up_gen_file = st.file_uploader("Завантажте навчальний документ (PDF, DOCX, TXT):", type=["pdf", "docx", "txt"], key="course_gen_file_up")
                if up_gen_file:
                    file_b = up_gen_file.read()
                    f_ext = up_gen_file.name.split(".")[-1].lower()
                    if f_ext == "pdf":
                        gen_topic_text = pdf_manager_module.extract_text_from_pdf_bytes(file_b)
                    elif f_ext == "docx":
                        doc_obj = docx.Document(io.BytesIO(file_b))
                        gen_topic_text = "\n".join([p.text for p in doc_obj.paragraphs if p.text])
                    elif f_ext == "txt":
                        gen_topic_text = file_b.decode("utf-8", errors="ignore")
                    st.success(f"Вилучено текст із файлу «{up_gen_file.name}» (символів: {len(gen_topic_text)})")

            gen_m_count = st.slider("Кількість модулів у курсі:", min_value=1, max_value=5, value=3)
            gen_q_count = st.slider("Тестових питань на 1 модуль:", min_value=3, max_value=10, value=5)

            if st.button("🚀 Згенерувати новий курс через Gemini 2.0 Flash", type="primary", use_container_width=True):
                if gen_topic_text.strip():
                    with st.spinner("ШІ створює конспекти лекцій, візуальні слайди та екзаменаційні тести..."):
                        new_c = govprep_sim.generate_full_course(
                            topic_or_file_text=gen_topic_text,
                            num_modules=gen_m_count,
                            num_questions=gen_q_count,
                            academic_writer=st.session_state["academic_writer"]
                        )
                        if new_c:
                            st.success(f"🎉 Новий курс «{new_c['title']}» успішно згенеровано та збережено в базу!")
                            st.session_state["selected_govprep_course_id"] = new_c["id"]
                            st.rerun()
                        else:
                            st.error("Не вдалося згенерувати курс. Перевірте підключення до Gemini API в бічній панелі.")
                else:
                    st.warning("Будь ласка, введіть тему або завантажте файл.")

        # ----------------------------------------------------
        # ----------------------------------------------------
        # MODE 1: EXAM PRACTICE & QUESTION BANK (EDKI 281)
        # ----------------------------------------------------
        elif active_mode == "tests":
            courses = govprep_sim.get_courses_list()
            active_quiz_cid = st.session_state.get("active_quiz_discipline")

            # ----------------------------------------------------
            # SUB-VIEW A: CATALOG OF TESTS (Clean cards on the right)
            # ----------------------------------------------------
            if not active_quiz_cid:
                # Top Banner: Latest test attempt from history (Zero Data Loss)
                test_history = load_test_history()
                if test_history:
                    latest = test_history[0]
                    v_color = "#10b981" if latest.get("is_passed") else "#f59e0b"
                    st.markdown(f"""
                    <div style="background: linear-gradient(135deg, #1e3a8a 0%, #0d9488 100%); color: white; padding: 16px 20px; border-radius: 12px; margin-bottom: 16px; box-shadow: 0 4px 15px rgba(0,0,0,0.12);">
                        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap;">
                            <div>
                                <span style="background: rgba(255,255,255,0.2); padding: 3px 8px; border-radius: 6px; font-size: 12px; font-weight: bold; text-transform: uppercase;">
                                    📊 Останній зафіксований протокол від {latest.get('date', '')} {latest.get('time', '')}
                                </span>
                                <h3 style="margin: 6px 0 2px 0; color: white; font-size: 19px;">{latest.get('course_title', 'ЄДКІ 281')}</h3>
                                <p style="margin: 0; opacity: 0.95; font-size: 14px;">
                                    Результат: <b>{latest.get('score_percent')}%</b> | Вірно: <b>{latest.get('correct_count')}</b> з <b>{latest.get('answered_count')}</b> пройдених | Помилок: <b>{latest.get('wrong_count')}</b> ({latest.get('verdict', '')})
                                </p>
                            </div>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)
                    
                    banner_c1, banner_c2, banner_c3 = st.columns(3)
                    with banner_c1:
                        if st.button("📊 Відкрити повний Журнал Звітів", key="cat_banner_hist_btn", type="primary", use_container_width=True):
                            st.session_state["sim_active_submode"] = "history"
                            st.rerun()
                    with banner_c2:
                        if latest.get("wrong_count", 0) > 0:
                            if st.button(f"🔁 Відпрацювати {latest.get('wrong_count')} помилок", key="cat_banner_drill_btn", use_container_width=True):
                                c_id = latest.get("course_id", "281001")
                                st.session_state["active_quiz_discipline"] = c_id
                                st.session_state[f"quiz_mode_{c_id}"] = "drill"
                                st.session_state[f"quiz_current_idx_{c_id}"] = 0
                                save_app_state({
                                    "active_quiz_discipline": c_id,
                                    f"quiz_mode_{c_id}": "drill",
                                    f"quiz_current_idx_{c_id}": 0,
                                    f"quiz_drill_active_{c_id}": True
                                })
                                st.rerun()
                        else:
                            st.button("✅ Всі відповіді вірні", key="cat_banner_drill_btn", disabled=True, use_container_width=True)
                    with banner_c3:
                        if st.button(f"📋 Продовжити з пит. {latest.get('answered_count', 0) + 1}", key="cat_banner_resume_btn", use_container_width=True):
                            c_id = latest.get("course_id", "281001")
                            st.session_state["active_quiz_discipline"] = c_id
                            st.session_state[f"quiz_mode_{c_id}"] = "full"
                            st.session_state[f"quiz_current_idx_{c_id}"] = latest.get("answered_count", 0)
                            save_app_state({
                                "active_quiz_discipline": c_id,
                                f"quiz_mode_{c_id}": "full",
                                f"quiz_current_idx_{c_id}": latest.get("answered_count", 0)
                            })
                            st.rerun()
                    st.markdown("---")

                st.subheader("📝 Каталог тренувальних тестів: Атестація, Оцінювання та ЄДКІ 281")
                st.caption("Оберіть необхідний напрям тестування нижче. При виборі відкриється режим чистого тестування без зайвих панелей.")

                filter_cats = [
                    "🏛️ ОМС: Атестація та Оцінювання",
                    "🌟 Всі тести",
                    "🎓 ЄДКІ 281 & Право",
                    "💼 Управління & Навички"
                ]
                sel_cat = st.radio(
                    "Напрям підготовки:",
                    options=filter_cats,
                    horizontal=True,
                    key="test_catalog_category_filter"
                )

                filtered_courses = []
                for c in courses:
                    t_lower = (c.get("title", "") + " " + c.get("description", "")).lower()
                    if sel_cat == "🏛️ ОМС: Атестація та Оцінювання":
                        if any(w in t_lower for w in ["атестація", "оцінювання", "місцевого самоврядування", "професійний розвиток", "корупції"]):
                            filtered_courses.append(c)
                    elif sel_cat == "🎓 ЄДКІ 281 & Право":
                        if any(w in t_lower for w in ["єдкі", "конституційне"]):
                            filtered_courses.append(c)
                    elif sel_cat == "💼 Управління & Навички":
                        if any(w in t_lower for w in ["проект", "соціально-емоційні"]):
                            filtered_courses.append(c)
                    else:
                        filtered_courses.append(c)

                if sel_cat == "🏛️ ОМС: Атестація та Оцінювання":
                    def _sort_oms(item):
                        t = item.get("title", "")
                        if "Атестація" in t:
                            return 0
                        if "Оцінювання 2026" in t:
                            return 1
                        if "Професійний розвиток" in t:
                            return 2
                        return 3
                    filtered_courses.sort(key=_sort_oms)
                elif sel_cat == "🎓 ЄДКІ 281 & Право":
                    def _sort_yedki(item):
                        t = item.get("title", "")
                        if "ЄДКІ 281" in t:
                            return 0
                        return 1
                    filtered_courses.sort(key=_sort_yedki)

                if not filtered_courses:
                    st.warning("У даній категорії немає тестів.")
                else:
                    for idx, c in enumerate(filtered_courses):
                        cid = c.get("id", idx)
                        qs = govprep_sim.get_course_questions(cid)
                        q_count = len(qs)

                        # Check saved progress for this test
                        progress_dict = st.session_state.get(f"quiz_answers_map_{cid}")
                        if progress_dict is None:
                            progress_dict = load_app_state().get(f"quiz_answers_map_{cid}", {})
                        answered_count = len(progress_dict)
                        correct_count = sum(1 for v in progress_dict.values() if v.get("is_correct"))

                        card_col1, card_col2 = st.columns([3, 1])
                        with card_col1:
                            st.markdown(f"#### 📘 {c.get('title')}")
                            active_m = get_active_mistake_indices(cid)
                            mistake_badge = f" | ⚠️ На контролі помилок: **{len(active_m)}**" if active_m else ""
                            progress_badge = ""
                            if answered_count > 0:
                                progress_badge = f" | 🟢 Пройдено: **{answered_count}/{q_count}** (Вірно: {correct_count})"
                            st.caption(f"Питань у базі: **{q_count}**{progress_badge}{mistake_badge} | {c.get('description', '')[:110]}...")
                        with card_col2:
                            btn_label = "▶️ Продовжити тест" if answered_count > 0 else "🚀 Почати тестування"
                            if st.button(btn_label, key=f"start_test_btn_{cid}", type="primary", use_container_width=True):
                                st.session_state["active_quiz_discipline"] = cid
                                save_app_state({"active_quiz_discipline": cid})
                                st.rerun()

                        with st.expander(f"📤 Вигрузити «{c.get('title')}» на Google (Форма + Зведена таблиця)", expanded=False):
                            render_google_export_ui(c.get("title"), qs, c.get("description", ""), key_prefix=f"cat_{cid}")

                        st.markdown("---")

            # ----------------------------------------------------
            # SUB-VIEW B: PURE FOCUSED TEST RUNNER (No distractions)
            # ----------------------------------------------------
            else:
                sel_cid = active_quiz_cid
                current_course = govprep_sim.get_course_by_id(sel_cid)
                course_title = current_course.get("title") if current_course else f"Тест {sel_cid}"
                all_course_questions = govprep_sim.get_course_questions(sel_cid)

                # Answers progress map: {orig_q_idx: {"is_correct": bool, "user_opt_idx": int}}
                ans_map_key = f"quiz_answers_map_{sel_cid}"
                raw_answers = st.session_state.get(ans_map_key)
                if raw_answers is None:
                    raw_answers = load_app_state().get(ans_map_key, {})

                user_answers_map = {}
                for k, v in raw_answers.items():
                    try:
                        user_answers_map[int(k)] = v
                    except (ValueError, TypeError):
                        pass
                st.session_state[ans_map_key] = user_answers_map

                # Режими тестування (Адаптивне навчання / Розумний мікс / Повний тест / Робота над помилками)
                active_mistake_indices = get_active_mistake_indices(sel_cid)
                has_active_mistakes = len(active_mistake_indices) > 0

                mode_key = f"quiz_mode_selection_{sel_cid}"
                persisted_mode = load_app_state().get(mode_key)
                if mode_key not in st.session_state:
                    if persisted_mode:
                        st.session_state[mode_key] = persisted_mode
                    elif has_active_mistakes:
                        st.session_state[mode_key] = "smart_mix"
                    else:
                        st.session_state[mode_key] = "full"

                cur_quiz_mode = st.session_state.get(mode_key, "full")
                # Fallback support for old drill_key
                drill_key = f"quiz_drill_mode_{sel_cid}"
                if st.session_state.get(drill_key, False):
                    cur_quiz_mode = "drill"
                    st.session_state[mode_key] = "drill"

                # Формування списку запитань відповідно до режиму
                # Для смарт-міксу: беремо помилкові питання (streak < 2) та перемішуємо їх зі свіжими/іншими
                q_list_order_key = f"quiz_custom_order_{sel_cid}_{cur_quiz_mode}"
                persisted_order = load_app_state().get(q_list_order_key)

                if cur_quiz_mode == "drill":
                    # Режим виключно помилок
                    target_indices = active_mistake_indices if active_mistake_indices else [
                        idx_q for idx_q, ans in user_answers_map.items() if not ans.get("is_correct")
                    ]
                    if not target_indices:
                        target_indices = list(range(len(all_course_questions)))
                    questions = []
                    for idx_q in target_indices:
                        if idx_q < len(all_course_questions):
                            q_copy = all_course_questions[idx_q].copy()
                            q_copy["orig_q_idx"] = idx_q
                            questions.append(q_copy)

                elif cur_quiz_mode == "smart_mix" and has_active_mistakes:
                    # Режим Смарт-міксу (Адаптивне навчання):
                    # Помилки навмисно вставляються між іншими питаннями через одне або рівномірно
                    if persisted_order and isinstance(persisted_order, list) and all(isinstance(x, int) and x < len(all_course_questions) for x in persisted_order):
                        ordered_indices = persisted_order
                    else:
                        # Складаємо мікс: активні помилки + решта питань
                        mistake_set = set(active_mistake_indices)
                        non_mistake_indices = [i for i in range(len(all_course_questions)) if i not in mistake_set]
                        
                        ordered_indices = []
                        m_list = list(active_mistake_indices)
                        nm_list = list(non_mistake_indices)
                        
                        # Чергуємо: 1 помилка, 2 нових або навпаки
                        while m_list or nm_list:
                            if m_list:
                                ordered_indices.append(m_list.pop(0))
                            if nm_list:
                                ordered_indices.append(nm_list.pop(0))
                            if nm_list:
                                ordered_indices.append(nm_list.pop(0))
                                
                        save_app_state({q_list_order_key: ordered_indices})

                    questions = []
                    for idx_q in ordered_indices:
                        if idx_q < len(all_course_questions):
                            q_copy = all_course_questions[idx_q].copy()
                            q_copy["orig_q_idx"] = idx_q
                            questions.append(q_copy)

                else:
                    # Звичайний повний банк
                    questions = []
                    for idx_q, q_obj in enumerate(all_course_questions):
                        q_item_copy = q_obj.copy()
                        q_item_copy["orig_q_idx"] = idx_q
                        questions.append(q_item_copy)

                # Top Header Bar: Exit button & Test Title & Mode badge
                top_bar_col1, top_bar_col2 = st.columns([1, 4])
                with top_bar_col1:
                    if st.button("⬅️ Всі тести (Каталог)", key="exit_quiz_btn", type="secondary", use_container_width=True):
                        st.session_state["active_quiz_discipline"] = None
                        save_app_state({"active_quiz_discipline": None, ans_map_key: user_answers_map})
                        st.toast("💾 Прогрес тестування надійно збережено!", icon="✅")
                        st.rerun()
                with top_bar_col2:
                    if cur_quiz_mode == "drill":
                        st.markdown(f"### 🔁 РЕЖИМ РОБОТИ НАД ПОМИЛКАМИ: {course_title}")
                    elif cur_quiz_mode == "smart_mix":
                        st.markdown(f"### 🎯 СМАРТ-МІКС (НАВЧАННЯ НА ВЛАСНИХ ПОМИЛКАХ): {course_title}")
                    else:
                        st.markdown(f"### 🎯 {course_title}")

                # Quick switcher row between tests & Mode selection
                all_c_list = govprep_sim.get_courses_list()
                c_switch_opts = {str(c.get("id")): f"{c.get('title')} ({len(govprep_sim.get_course_questions(c.get('id')))} пит.)" for c in all_c_list}
                
                sel_row_c1, sel_row_c2 = st.columns([3, 2])
                with sel_row_c1:
                    if str(sel_cid) in c_switch_opts:
                        cur_keys = list(c_switch_opts.keys())
                        sw_idx = cur_keys.index(str(sel_cid))
                        def _on_switch_c():
                            chosen = st.session_state.get(f"quick_sw_{sel_cid}")
                            if chosen and str(chosen) != str(sel_cid):
                                st.session_state["active_quiz_discipline"] = chosen
                                save_app_state({"active_quiz_discipline": chosen})
                        st.selectbox(
                            "🔄 Швидкий перехід до іншого тесту:",
                            options=cur_keys,
                            index=sw_idx,
                            format_func=lambda k: c_switch_opts[k],
                            key=f"quick_sw_{sel_cid}",
                            on_change=_on_switch_c
                        )
                
                with sel_row_c2:
                    # Режими проходження тесту
                    mode_options = {
                        "smart_mix": f"🎯 Смарт-мікс (Помилки + Нові) [{len(active_mistake_indices)} на контролі]",
                        "full": f"📋 Повний банк ({len(all_course_questions)} пит.)",
                        "drill": f"🔁 Тільки робота над помилками ({len(active_mistake_indices)} пит.)"
                    }
                    mode_keys_list = list(mode_options.keys())
                    current_mode_idx = mode_keys_list.index(cur_quiz_mode) if cur_quiz_mode in mode_keys_list else 1
                    
                    def _on_mode_change():
                        new_mode = st.session_state.get(f"mode_sel_{sel_cid}")
                        if new_mode:
                            st.session_state[mode_key] = new_mode
                            st.session_state[f"quiz_current_idx_{sel_cid}"] = 0
                            save_app_state({mode_key: new_mode, f"quiz_current_idx_{sel_cid}": 0, drill_key: (new_mode == "drill")})

                    st.selectbox(
                        "⚙️ Режим навчання:",
                        options=mode_keys_list,
                        index=current_mode_idx,
                        format_func=lambda k: mode_options[k],
                        key=f"mode_sel_{sel_cid}",
                        on_change=_on_mode_change
                    )

                with st.expander("📤 Вигрузити цей тест на Google (Форма для проходження + Зведена таблиця відповідей)", expanded=False):
                    render_google_export_ui(course_title, all_course_questions, current_course.get("description", "") if current_course else "", key_prefix=f"runner_{sel_cid}")

                if cur_quiz_mode == "drill":
                    st.warning(f"⚠️ **Режим тренажера помилок:** Ви опрацьовуєте лише питання, де були зроблені помилки (всього: **{len(questions)}**).")
                elif cur_quiz_mode == "smart_mix" and has_active_mistakes:
                    st.info(f"💡 **Адаптивне навчання активовано:** Питання, на які ви раніше відповіли неправильно ({len(active_mistake_indices)} шт.), навмисно підмішуються до нових питань, доки ви не дасте 2 правильні відповіді поспіль!")

                if not questions:
                    st.warning("У даному тесті немає запитань.")
                else:
                    q_state_key = f"quiz_current_idx_{sel_cid}"
                    if q_state_key not in st.session_state:
                        persisted_q = load_app_state().get(q_state_key, 0)
                        try:
                            safe_q_idx = int(persisted_q)
                        except (ValueError, TypeError):
                            safe_q_idx = 0
                        st.session_state[q_state_key] = safe_q_idx

                    cur_idx = int(st.session_state[q_state_key])
                    if cur_idx >= len(questions):
                        cur_idx = len(questions) - 1
                    if cur_idx < 0:
                        cur_idx = 0
                    st.session_state[q_state_key] = cur_idx

                    # Mini indicator pills of all questions (Green = Correct, Red = Wrong, Grey = Not answered)
                    total_q = len(questions)
                    correct_total = sum(1 for v in user_answers_map.values() if v.get("is_correct"))
                    wrong_total = sum(1 for v in user_answers_map.values() if not v.get("is_correct"))

                    # Navigation controls row: [Попереднє], [Швидкий вибір], [Наступне]
                    nav_col1, nav_col2, nav_col3 = st.columns([1, 2, 1])
                    with nav_col1:
                        if st.button("⬅️ Попереднє", key=f"focus_prev_{cur_idx}", disabled=(cur_idx == 0), use_container_width=True):
                            st.session_state[q_state_key] -= 1
                            save_app_state({q_state_key: st.session_state[q_state_key]})
                            st.rerun()

                    with nav_col2:
                        def _format_q_selector(i):
                            status = "⬜"
                            if i in user_answers_map:
                                status = "🟢" if user_answers_map[i].get("is_correct") else "🔴"
                            return f"{status} Питання {i+1} з {total_q}"

                        jump_key = f"focus_jump_{sel_cid}_{cur_idx}"
                        def _on_jump_select():
                            val = st.session_state.get(jump_key, cur_idx)
                            try:
                                val_int = int(val)
                            except (ValueError, TypeError):
                                val_int = cur_idx
                            st.session_state[q_state_key] = val_int
                            save_app_state({q_state_key: val_int})

                        st.selectbox(
                            "Швидкий перехід:",
                            options=list(range(total_q)),
                            index=cur_idx,
                            format_func=_format_q_selector,
                            key=jump_key,
                            on_change=_on_jump_select,
                            label_visibility="collapsed"
                        )

                    with nav_col3:
                        if st.button("Наступне ➡️", key=f"focus_next_{cur_idx}", disabled=(cur_idx >= total_q - 1), use_container_width=True):
                            st.session_state[q_state_key] += 1
                            save_app_state({q_state_key: st.session_state[q_state_key]})
                            st.rerun()

                    # Visual score line & Quick Jump to Mistakes
                    wrong_indices = []
                    for i, v in user_answers_map.items():
                        try:
                            idx_int = int(i)
                            if not v.get("is_correct"):
                                wrong_indices.append(idx_int)
                        except (ValueError, TypeError):
                            pass
                    wrong_indices.sort()

                    cur_idx_int = int(cur_idx)
                    stat_col1, stat_col2, stat_col3 = st.columns([3, 2, 2])
                    ans_count_now = len(user_answers_map)
                    cur_pct_now = round((correct_total / ans_count_now) * 100, 1) if ans_count_now > 0 else 0.0
                    with stat_col1:
                        st.caption(f"📊 Статистика: Відповідей: **{ans_count_now}/{total_q}** | 🟢 Вірно: **{correct_total}** | 🔴 Помилок: **{wrong_total}** | 🎯 Поточний бал: **{cur_pct_now}%**")
                    with stat_col2:
                        if wrong_indices:
                            next_mistakes = [idx for idx in wrong_indices if idx > cur_idx_int]
                            target_mistake = next_mistakes[0] if next_mistakes else wrong_indices[0]
                            if st.button(f"🔁 До помилки (№{target_mistake + 1})", key="jump_to_mistake_btn", type="secondary", use_container_width=True):
                                st.session_state[q_state_key] = target_mistake
                    with stat_col3:
                        if ans_count_now > 0:
                            if st.button("💾 Зафіксувати у Журнал", key="save_session_quick_btn", type="primary", use_container_width=True):
                                att_id = f"attempt_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{sel_cid}"
                                mistakes_coll = []
                                for m_i, m_v in user_answers_map.items():
                                    if not m_v.get("is_correct"):
                                        try:
                                            m_int = int(m_i)
                                            m_q = all_course_questions[m_int] if m_int < len(all_course_questions) else {}
                                            m_opts = m_q.get("options", [])
                                            u_idx = m_v.get("user_opt_idx")
                                            u_ans = m_opts[u_idx] if (u_idx is not None and u_idx < len(m_opts)) else "Не вказано"
                                            c_idx = m_q.get("correct", 0)
                                            c_ans = m_opts[c_idx] if c_idx < len(m_opts) else ""
                                            mistakes_coll.append({
                                                "orig_q_idx": m_int,
                                                "question_num": m_int + 1,
                                                "question": m_q.get("question", ""),
                                                "user_answer": u_ans,
                                                "correct_answer": c_ans,
                                                "explanation": m_q.get("explanation", "")
                                            })
                                        except Exception:
                                            pass
                                is_pass = (cur_pct_now >= 60.0)
                                v_text = f"ЄДКІ СКЛАДЕНО УСПІШНО 🎓 ({cur_pct_now}%)" if is_pass else f"ТЕСТ НЕ СКЛАДЕНО ⚠️ ({cur_pct_now}%)"
                                save_test_attempt({
                                    "id": att_id,
                                    "date": datetime.now().strftime("%d.%m.%Y"),
                                    "time": datetime.now().strftime("%H:%M"),
                                    "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
                                    "course_id": str(sel_cid),
                                    "course_title": course_title,
                                    "total_questions_in_course": len(all_course_questions),
                                    "answered_count": ans_count_now,
                                    "correct_count": correct_total,
                                    "wrong_count": len(mistakes_coll),
                                    "score_percent": cur_pct_now,
                                    "is_passed": is_pass,
                                    "verdict": v_text,
                                    "duration_note": f"Сесія тестування: зафіксовано {ans_count_now} відповідей",
                                    "mistakes_count": len(mistakes_coll),
                                    "mistakes": mistakes_coll
                                })
                                st.session_state["sim_active_submode"] = "history"
                                st.toast("✅ Протокол успішно зафіксовано в Журналі!", icon="📊")
                                st.rerun()
                    # Quick Topic / Keyword Jump
                    with st.expander("🔍 Швидкий пошук питання за ключовими словами або темою (наприклад: мобілізація, ТЦК, ЗАП, закупівлі)", expanded=False):
                        search_kw = st.text_input("Введіть слово для пошуку в базі:", key=f"q_search_input_{sel_cid}", placeholder="мобілізація, повістка, 210-1, ТЦК, ЗАП...")
                        if search_kw:
                            kw_l = search_kw.strip().lower()
                            matches = [
                                (i, q.get("question", "")) for i, q in enumerate(questions)
                                if kw_l in (q.get("question", "") + " " + q.get("explanation", "")).lower()
                            ]
                            if matches:
                                st.caption(f"Знайдено запитань: **{len(matches)}**")
                                for m_idx, m_txt in matches[:10]:
                                    orig_id = questions[m_idx].get("orig_q_idx", m_idx)
                                    col_m1, col_m2 = st.columns([4, 1])
                                    with col_m1:
                                        st.write(f"**№{m_idx + 1}** (Ориг. №{orig_id + 1}): {m_txt[:100]}...")
                                    with col_m2:
                                        if st.button("Перейти 🎯", key=f"jump_kw_{m_idx}", use_container_width=True):
                                            st.session_state[q_state_key] = m_idx
                                            save_app_state({q_state_key: m_idx})
                                            st.rerun()
                            else:
                                st.warning("За вашим запитом питань не знайдено.")

                    # The Question card
                    q_item = questions[cur_idx]
                    orig_q_index = q_item.get("orig_q_idx", cur_idx)

                    q_status_icon = "❓"
                    if orig_q_index in user_answers_map:
                        q_status_icon = "🟢" if user_answers_map[orig_q_index]["is_correct"] else "🔴"

                    # Інформація про попередні помилки та серію закріплення (Spaced Repetition)
                    m_info = get_question_mistake_info(sel_cid, orig_q_index)
                    has_past_mistakes = m_info and m_info.get("wrong_count", 0) > 0
                    streak = m_info.get("correct_streak", 0) if m_info else 0

                    prefix_q = "Питання з помилкою" if cur_quiz_mode == "drill" else "Запитання"
                    st.markdown(f"#### {q_status_icon} {prefix_q} №{cur_idx + 1} з {total_q} (Оригінальний №{orig_q_index + 1})")

                    if has_past_mistakes:
                        if streak < 2:
                            st.warning(f"⚠️ **Закріплення помилки:** Раніше помилок у цьому питанні: **{m_info.get('wrong_count')}**. Потрібно відповісти правильно ще **{2 - streak}** раз(и) поспіль, щоб зняти з повторення!")
                        else:
                            st.success(f"🎉 **Матеріал закріплено:** Успішна серія: **{streak}** правильних відповідей поспіль.")

                    st.info(f"**{q_item.get('question')}**")

                    options = q_item.get("options", [])
                    correct_idx = q_item.get("correct", 0)

                    # Prior answer if exists
                    prev_answered = user_answers_map.get(orig_q_index)
                    default_choice_idx = prev_answered["user_opt_idx"] if (prev_answered and "user_opt_idx" in prev_answered and prev_answered["user_opt_idx"] < len(options)) else 0

                    if options:
                        user_opt = st.radio(
                            "Оберіть варіант відповіді:",
                            options=options,
                            index=default_choice_idx,
                            key=f"q_radio_pure_{sel_cid}_{cur_idx}_{orig_q_index}"
                        )

                        act_col1, act_col2 = st.columns([1, 1])
                        with act_col1:
                            if st.button("✅ Підтвердити відповідь", key=f"pure_check_{cur_idx}_{orig_q_index}", type="primary", use_container_width=True):
                                chosen_idx = options.index(user_opt)
                                is_correct = (chosen_idx == correct_idx)
                                user_answers_map[orig_q_index] = {
                                    "is_correct": is_correct,
                                    "user_opt_idx": chosen_idx
                                }
                                st.session_state[ans_map_key] = user_answers_map
                                
                                # Оновлюємо банк адаптивного навчання на помилках
                                record_question_result(sel_cid, orig_q_index, is_correct, q_item)

                                if is_correct and cur_idx < total_q - 1:
                                    next_i = cur_idx + 1
                                    st.session_state[q_state_key] = next_i
                                    save_app_state({ans_map_key: user_answers_map, q_state_key: next_i})
                                    st.toast("✅ Вірно! Переходимо до наступного питання...", icon="🎯")
                                else:
                                    save_app_state({ans_map_key: user_answers_map, q_state_key: cur_idx})
                                st.rerun()

                        # Result display
                        if orig_q_index in user_answers_map:
                            res = user_answers_map[orig_q_index]
                            if res["is_correct"]:
                                st.success("🎉 **ВІРНО! Відповідь правильна!**")
                                if q_item.get("explanation"):
                                    st.info(f"📖 **Правове обґрунтування (згідно чого):** {q_item.get('explanation')}")

                                if cur_idx < total_q - 1:
                                    with act_col2:
                                        if st.button("➡️ До наступного питання", key=f"advance_btn_{cur_idx}", type="primary", use_container_width=True):
                                            st.session_state[q_state_key] = cur_idx + 1
                                            save_app_state({q_state_key: cur_idx + 1})
                                            st.rerun()
                                else:
                                    st.balloons()
                                    if cur_quiz_mode == "drill":
                                        st.success("🏆 Вітаємо! Ви успішно відпрацювали та закріпили помилки!")
                                    else:
                                        st.success("🏆 Вітаємо! Ви завершили цей тест!")
                            else:
                                st.error(f"❌ **НЕВІРНО.** Правильна відповідь: **{options[correct_idx]}**")
                                if q_item.get("explanation"):
                                    st.info(f"📖 **Правове обґрунтування (згідно чого):** {q_item.get('explanation')}")

                                if cur_idx < total_q - 1:
                                    with act_col2:
                                        if st.button("Спробувати наступне ➡️", key=f"skip_btn_{cur_idx}", use_container_width=True):
                                            st.session_state[q_state_key] = cur_idx + 1
                                            save_app_state({q_state_key: cur_idx + 1})
                                            st.rerun()

                    # ========================================================
                    # ПІДСУМКОВИЙ ЗВІТ ТА АНАЛІЗ ПОМИЛОК (КОЛИ ТЕСТ ЗАВЕРШЕНО)
                    # ========================================================
                    is_test_finished = (len(user_answers_map) >= total_q) or (cur_idx == total_q - 1 and cur_idx in user_answers_map)
                    all_wrong_items = [
                        (i, questions[i]) for i in range(total_q)
                        if questions[i].get("orig_q_idx", i) in user_answers_map and not user_answers_map[questions[i].get("orig_q_idx", i)].get("is_correct")
                    ]

                    if is_test_finished or len(all_wrong_items) > 0:
                        st.markdown("---")
                        st.markdown("### 📊 Підсумок тестування та Робота над помилками")
                        
                        ans_done = len(user_answers_map)
                        score_pct = round((correct_total / ans_done) * 100, 1) if ans_done > 0 else 0.0
                        grade_label = "🏆 ВІДМІННО (Складено)" if score_pct >= 75 else ("⚠️ ДОБРЕ (Потрібне повторення)" if score_pct >= 60 else "❌ НЕ СКЛАДЕНО (Потрібна робота над помилками)")
                        
                        p_col1, p_col2, p_col3 = st.columns(3)
                        with p_col1:
                            st.metric("🎯 Підсумковий бал", f"{score_pct}%", grade_label)
                        with p_col2:
                            st.metric("🟢 Вірних відповідей", f"{correct_total} з {ans_done} (у банку: {total_q})")
                        with p_col3:
                            st.metric("🔴 Помилок зафіксовано", f"{len(all_wrong_items)}")

                        if all_wrong_items:
                            st.markdown(f"#### 📝 Зафіксовано помилок: {len(all_wrong_items)}")
                            st.write("Нижче наведено детальний розбір усіх запитань, де ви помилилися, із зазначенням правильної відповіді та правового обґрунтування:")
                            
                            for w_pos, (w_local_idx, w_q) in enumerate(all_wrong_items):
                                orig_w_id = w_q.get("orig_q_idx", w_local_idx)
                                w_opts = w_q.get("options", [])
                                w_corr_idx = w_q.get("correct", 0)
                                user_w_ans = user_answers_map.get(orig_w_id, {})
                                u_opt_idx = user_w_ans.get("user_opt_idx")
                                u_text = w_opts[u_opt_idx] if (u_opt_idx is not None and u_opt_idx < len(w_opts)) else "Не вказано"
                                corr_text = w_opts[w_corr_idx] if w_corr_idx < len(w_opts) else "Еталон"
                                expl_text = w_q.get("explanation", "Згідно чинного законодавства України та програми ЄДКІ 281.")

                                with st.expander(f"🔴 Помилка №{w_pos + 1} | Питання {orig_w_id + 1}: {w_q.get('question', '')[:80]}...", expanded=(w_pos < 3)):
                                    st.markdown(f"**Запитання:** {w_q.get('question')}")
                                    st.error(f"❌ **Ваша відповідь:** {u_text}")
                                    st.success(f"✅ **Правильна відповідь:** {corr_text}")
                                    st.info(f"📖 **Правове обґрунтування (згідно чого):**\n\n{expl_text}")

                            st.markdown("#### 🚀 Що робити далі:")
                            btn_col_a, btn_col_b, btn_col_c, btn_col_d = st.columns(4)
                            with btn_col_a:
                                if st.button("💾 Зафіксувати у Журнал Звітів", type="primary", use_container_width=True, key="save_attempt_bottom_btn"):
                                    att_id = f"attempt_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{sel_cid}"
                                    mistakes_coll = []
                                    for m_i, m_v in user_answers_map.items():
                                        if not m_v.get("is_correct"):
                                            try:
                                                m_int = int(m_i)
                                                m_q = all_course_questions[m_int] if m_int < len(all_course_questions) else {}
                                                m_opts = m_q.get("options", [])
                                                u_idx = m_v.get("user_opt_idx")
                                                u_ans = m_opts[u_idx] if (u_idx is not None and u_idx < len(m_opts)) else "Не вказано"
                                                c_idx = m_q.get("correct", 0)
                                                c_ans = m_opts[c_idx] if c_idx < len(m_opts) else ""
                                                mistakes_coll.append({
                                                    "orig_q_idx": m_int,
                                                    "question_num": m_int + 1,
                                                    "question": m_q.get("question", ""),
                                                    "user_answer": u_ans,
                                                    "correct_answer": c_ans,
                                                    "explanation": m_q.get("explanation", "")
                                                })
                                            except Exception:
                                                pass
                                    is_pass = (score_pct >= 60.0)
                                    v_text = f"ЄДКІ СКЛАДЕНО УСПІШНО 🎓 ({score_pct}%)" if is_pass else f"ТЕСТ НЕ СКЛАДЕНО ⚠️ ({score_pct}%)"
                                    save_test_attempt({
                                        "id": att_id,
                                        "date": datetime.now().strftime("%d.%m.%Y"),
                                        "time": datetime.now().strftime("%H:%M"),
                                        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
                                        "course_id": str(sel_cid),
                                        "course_title": course_title,
                                        "total_questions_in_course": len(all_course_questions),
                                        "answered_count": ans_done,
                                        "correct_count": correct_total,
                                        "wrong_count": len(mistakes_coll),
                                        "score_percent": score_pct,
                                        "is_passed": is_pass,
                                        "verdict": v_text,
                                        "duration_note": f"Сесія тестування: зафіксовано {ans_done} відповідей",
                                        "mistakes_count": len(mistakes_coll),
                                        "mistakes": mistakes_coll
                                    })
                                    st.session_state["sim_active_submode"] = "history"
                                    st.toast("✅ Офіційний протокол збережено в Журнал!", icon="📊")
                                    st.rerun()
                            with btn_col_b:
                                if st.button("🎯 «Смарт-мікс» (Помилки + Нові)", use_container_width=True, key="start_smart_mix_bottom_btn"):
                                    st.session_state[mode_key] = "smart_mix"
                                    st.session_state[q_state_key] = 0
                                    save_app_state({mode_key: "smart_mix", q_state_key: 0, drill_key: False})
                                    st.toast("🎯 Смарт-мікс активовано: закріплення помилок у потоці!", icon="🚀")
                                    st.rerun()
                            with btn_col_c:
                                if cur_quiz_mode != "drill":
                                    if st.button("🔁 Тільки помилки", type="secondary", use_container_width=True, key="start_drill_mode_bottom_btn"):
                                        st.session_state[mode_key] = "drill"
                                        st.session_state[q_state_key] = 0
                                        save_app_state({mode_key: "drill", q_state_key: 0, drill_key: True})
                                        st.toast("🔁 Режим роботи над помилками активовано!", icon="🎯")
                                        st.rerun()
                                else:
                                    if st.button("📋 Повний банк", type="secondary", use_container_width=True, key="reset_and_full_test_btn"):
                                        st.session_state[mode_key] = "full"
                                        st.session_state[q_state_key] = 0
                                        save_app_state({mode_key: "full", q_state_key: 0, drill_key: False})
                                        st.toast("Повний банк запитань активовано!", icon="📋")
                                        st.rerun()
                            with btn_col_d:
                                if st.button("⬅️ До каталогу", key="exit_to_hub_bottom_btn", use_container_width=True):
                                    st.session_state["active_quiz_discipline"] = None
                                    save_app_state({"active_quiz_discipline": None, ans_map_key: user_answers_map})
                                    st.rerun()

        # ----------------------------------------------------
        # MODE 5: OFFICIAL TEST HISTORY & PROTOCOLS JOURNAL
        # ----------------------------------------------------
        elif active_mode == "history":
            st.subheader("📊 Офіційний Журнал Звітів та Протоколів Тестувань")
            st.caption("Реєстр усіх збережених сесій тестування ЄДКІ 281 та ОМС. Всі дані зафіксовані згідно принципу Zero Data Loss.")

            history_items = load_test_history()

            if not history_items:
                st.info("ℹ️ У вашому журналі поки що немає зареєстрованих протоколів. Пройдіть будь-який тест, і його результат з'явиться тут автоматично!")
                if st.button("📝 Перейти до каталогу тестів ЄДКІ", type="primary"):
                    st.session_state["sim_active_submode"] = "tests"
                    st.rerun()
            else:
                total_attempts = len(history_items)
                best_score = max(h.get("score_percent", 0.0) for h in history_items)
                total_answered_all = sum(h.get("answered_count", 0) for h in history_items)
                total_mistakes_all = sum(h.get("mistakes_count", 0) for h in history_items)

                stat_col1, stat_col2, stat_col3, stat_col4 = st.columns(4)
                with stat_col1:
                    st.metric("📋 Всього протоколів", f"{total_attempts}")
                with stat_col2:
                    st.metric("🏆 Найкращий бал", f"{best_score}%")
                with stat_col3:
                    st.metric("🎯 Останній результат", f"{history_items[0].get('score_percent', 0)}%", history_items[0].get('verdict', ''))
                with stat_col4:
                    st.metric("🔴 Зафіксовано помилок", f"{total_mistakes_all}")

                st.markdown("---")
                st.markdown("### 📑 Офіційні Протоколи Сесій Тестування")

                for idx, attempt in enumerate(history_items):
                    att_id = attempt.get("id", f"att_{idx}")
                    c_title = attempt.get("course_title", "ЄДКІ 281")
                    date_str = attempt.get("date", "")
                    time_str = attempt.get("time", "")
                    score = attempt.get("score_percent", 0.0)
                    ans_cnt = attempt.get("answered_count", 0)
                    corr_cnt = attempt.get("correct_count", 0)
                    wrong_cnt = attempt.get("wrong_count", 0)
                    total_bank = attempt.get("total_questions_in_course", 742)
                    verdict = attempt.get("verdict", "")
                    passed = attempt.get("is_passed", score >= 60.0)
                    cid = attempt.get("course_id", "281001")
                    mistakes = attempt.get("mistakes", [])

                    box_border_color = "#10b981" if passed else "#ef4444"
                    bg_color = "rgba(16, 185, 129, 0.05)" if passed else "rgba(239, 68, 68, 0.05)"

                    st.markdown(f"""
                    <div style="border: 2px solid {box_border_color}; background-color: {bg_color}; border-radius: 10px; padding: 16px 20px; margin-bottom: 12px;">
                        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap;">
                            <div>
                                <h4 style="margin: 0; color: #1e3a8a;">{c_title}</h4>
                                <span style="font-size: 13px; color: #64748b;">📅 Дата: <b>{date_str} {time_str}</b> | ID протоколу: <code>{att_id}</code> | ⏱️ {attempt.get('duration_note', '')}</span>
                            </div>
                            <div style="text-align: right; margin-top: 4px;">
                                <span style="font-size: 18px; font-weight: bold; color: {box_border_color};">
                                    {verdict}
                                </span>
                            </div>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

                    c1, c2, c3, c4 = st.columns(4)
                    with c1:
                        st.metric("🎯 Результат", f"{score}%")
                    with c2:
                        st.metric("🟢 Вірно", f"{corr_cnt} з {ans_cnt}")
                    with c3:
                        st.metric("🔴 Помилок", f"{wrong_cnt}")
                    with c4:
                        st.metric("📚 Банк курсу", f"{total_bank} пит.")

                    act_c1, act_c2, act_c3 = st.columns([1, 1, 1])
                    with act_c1:
                        if wrong_cnt > 0:
                            if st.button(f"🔁 Відпрацювати ці {wrong_cnt} помилок", key=f"hist_drill_btn_{att_id}", type="primary", use_container_width=True):
                                st.session_state["active_quiz_discipline"] = cid
                                st.session_state[f"quiz_mode_{cid}"] = "drill"
                                st.session_state[f"quiz_current_idx_{cid}"] = 0
                                st.session_state["sim_active_submode"] = "tests"
                                save_app_state({
                                    "active_quiz_discipline": cid,
                                    f"quiz_mode_{cid}": "drill",
                                    f"quiz_current_idx_{cid}": 0,
                                    f"quiz_drill_active_{cid}": True
                                })
                                st.toast(f"🔁 Запущено відпрацювання {wrong_cnt} помилок!", icon="🎯")
                                st.rerun()
                        else:
                            st.button("✅ Без помилок", key=f"hist_drill_btn_{att_id}", disabled=True, use_container_width=True)

                    with act_c2:
                        if st.button(f"📋 Продовжити тест з пит. {ans_cnt + 1}", key=f"hist_resume_btn_{att_id}", use_container_width=True):
                            st.session_state["active_quiz_discipline"] = cid
                            st.session_state[f"quiz_mode_{cid}"] = "full"
                            st.session_state[f"quiz_current_idx_{cid}"] = ans_cnt if ans_cnt < total_bank else 0
                            st.session_state["sim_active_submode"] = "tests"
                            save_app_state({
                                "active_quiz_discipline": cid,
                                f"quiz_mode_{cid}": "full",
                                f"quiz_current_idx_{cid}": ans_cnt if ans_cnt < total_bank else 0
                            })
                            st.toast("📋 Відкрито повне тестування!", icon="🚀")
                            st.rerun()

                    with act_c3:
                        protocol_lines = [
                            f"ОФІЦІЙНИЙ ПРОТОКОЛ ТЕСТУВАННЯ — NIZAMISCHOLAR",
                            f"Дисципліна / Комплекс: {c_title}",
                            f"Дата та час: {date_str} {time_str}",
                            f"Ідентифікатор спроби: {att_id}",
                            f"Примітка: {attempt.get('duration_note', '')}",
                            "-" * 60,
                            f"РЕЗУЛЬТАТ:",
                            f"Пройдено завдань: {ans_cnt} з {total_bank}",
                            f"Правильних відповідей: {corr_cnt}",
                            f"Неправильних відповідей: {wrong_cnt}",
                            f"Підсумковий бал: {score}%",
                            f"Вердикт: {verdict}",
                            "=" * 60,
                            f"РЕЄСТР ПОМИЛОК ТА ПРАВОВЕ ОБҐРУНТУВАННЯ ({len(mistakes)} питань):",
                            ""
                        ]
                        for m_idx, m in enumerate(mistakes, 1):
                            protocol_lines.append(f"Помилка №{m_idx} (Питання №{m.get('question_num', m.get('orig_q_idx', 0) + 1)}):")
                            protocol_lines.append(f"Запитання: {m.get('question', '')}")
                            protocol_lines.append(f"Ваша відповідь: ❌ {m.get('user_answer', '')}")
                            protocol_lines.append(f"Правильна відповідь: ✅ {m.get('correct_answer', '')}")
                            protocol_lines.append(f"Правове обґрунтування: 📖 {m.get('explanation', '')}")
                            protocol_lines.append("-" * 40)

                        protocol_text = "\n".join(protocol_lines)
                        st.download_button(
                            "🖨️ Завантажити Протокол (.txt)",
                            data=protocol_text.encode("utf-8"),
                            file_name=f"Протокол_тестування_{att_id}.txt",
                            mime="text/plain",
                            key=f"dl_prot_{att_id}",
                            use_container_width=True
                        )

                    if mistakes:
                        with st.expander(f"📝 Детальний реєстр помилок ({len(mistakes)} завдань з правовим обґрунтуванням)", expanded=False):
                            for m_pos, m_item in enumerate(mistakes, 1):
                                st.markdown(f"**🔴 Помилка №{m_pos} | Завдання №{m_item.get('question_num', m_item.get('orig_q_idx', 0)+1)}:**")
                                st.markdown(f"*{m_item.get('question')}*")
                                st.error(f"❌ **Ваша відповідь:** {m_item.get('user_answer')}")
                                st.success(f"✅ **Правильна відповідь:** {m_item.get('correct_answer')}")
                                if m_item.get("explanation"):
                                    st.info(f"📖 **Правове обґрунтування (згідно чого):** {m_item.get('explanation')}")
                                st.markdown("---")

                    st.markdown("<br>", unsafe_allow_html=True)


    # ==========================================
    # TAB 4: STUDY ARCHIVE & AI AUTO-CATEGORIZATION
    # ==========================================
    elif selected_nav == NAV_OPTIONS[4]:
        st.header("🎓 Архів моїх навчальних робіт (Авто-структуризація ШІ)")
        st.markdown("""
        Завантажуйте ваші **минулі навчальні роботи** (реферати, курсові, конспекти, PDF, DOCX, TXT).
        ШІ автоматично проаналізує їхній зміст, **впорядкує за тематичними дисциплінами**, витягне ключові тези та дозволить посилатися на власні здобутки при написанні нових робіт!
        """)

        archive_mgr = st.session_state["study_archive"]

        st.markdown("##### 📥 Завантажити матеріали у свій глобальний архів")
        uploaded_archive_files = st.file_uploader(
            "Оберіть файли навчальних робіт (.pdf, .docx, .txt):",
            accept_multiple_files=True,
            type=["pdf", "docx", "doc", "txt"],
            key="archive_file_uploader"
        )

        if uploaded_archive_files:
            if st.button("🧠 Автоматично класифікувати та зберегти в Архів через ШІ", type="primary"):
                with st.spinner("ШІ аналізує зміст документів та впорядковує за темами..."):
                    for f in uploaded_archive_files:
                        f_bytes = f.read()
                        archive_mgr.add_document(f.name, f_bytes, st.session_state["academic_writer"])
                st.success("✅ Всі матеріали аналізовано та класифіковано!")
                st.rerun()

        items = archive_mgr.load_archive()

        st.markdown("---")
        st.subheader(f"📋 Впорядкований Архів ({len(items)} документів)")

        if not items:
            st.info("ℹ️ Ваш Архів робіт порожній. Завантажте навчальні матеріали вище.")
        else:
            categories = {}
            for it in items:
                cat = it.get("category", "Загальні матеріали")
                if cat not in categories:
                    categories[cat] = []
                categories[cat].append(it)

            for cat_name, cat_items in categories.items():
                with st.expander(f"📁 {cat_name} ({len(cat_items)} робіт)"):
                    for item in cat_items:
                        st.markdown(f"### 📄 {item['filename']}")
                        st.caption(f"Додано: {item['added_at']} | Розмір: {item['char_count']} симв.")
                        st.info(f"**Анотація ШІ:** {item['summary']}")
                        st.write(f"**Ключові теми:** {', '.join(item.get('key_topics', []))}")
                        if st.button("🗑️ Видалити з Архіву", key=f"del_arch_{item['id']}"):
                            archive_mgr.delete_document(item["id"])
                            st.rerun()
                        st.markdown("---")

            st.markdown("---")
            st.subheader("🔍 Пошук по всіх своїх навчальних роботах")
            arch_query = st.text_input("Введіть запит для пошуку в своєму навчальному архіві:", placeholder="наприклад: публічне управління електронне урядування")
            if arch_query:
                arch_res = archive_mgr.search_archive(arch_query, top_k=5)
                if arch_res:
                    st.success(f"Знайдено фрагментів: {len(arch_res)}")
                    for r in arch_res:
                        st.markdown(f"**{r['filename']}** | Категорія: `{r['category']}`")
                        st.info(f"«{r['snippet']}»")
                        st.code(r["citation"], language="text")
                else:
                    st.warning("У вашому архіві не знайдено відповідних фрагментів.")


    # ==========================================
    # TAB 7: USER PROFILE & UNIVERSITY SETTINGS
    # ==========================================
    elif selected_nav == NAV_OPTIONS[7]:
        st.header("👤 Персональні дані та Кабінет здобувача")
        st.markdown("Введені дані та логотип автоматично підставляються в **титульні аркуші**, **завдання** та **магістерську роботу** вашого персонального кабінету.")

        # Multi-profile manager for student / son / friends
        profiles_file = os.path.join(os.path.dirname(__file__), "student_profiles.json")
        student_profiles = {}
        if os.path.exists(profiles_file):
            try:
                with open(profiles_file, "r", encoding="utf-8") as pf:
                    student_profiles = json.load(pf)
            except Exception:
                pass
        if not student_profiles:
            student_profiles = {
                "renat": {"id": "renat", "title": "Ренат Нізамієв (СумДУ / ПУА)"},
                "guest": {"id": "guest", "title": "Користувач / Студент (Особистий кабінет)"}
            }

        prof_keys = list(student_profiles.keys())
        qp_s = st.query_params.get("student", "").lower()
        if qp_s in ["user", "guest", "student", "son"]:
            qp_s = "guest"
        elif qp_s in ["renat", "admin", "author"]:
            qp_s = "renat"
        active_prof_key = st.session_state.get("active_student_profile_key") or (qp_s if qp_s in student_profiles else None) or "renat"
        if active_prof_key not in prof_keys:
            active_prof_key = prof_keys[0]

        st.markdown("#### 👥 Оберіть активний кабінет (студентський профіль):")
        p_col1, p_col2 = st.columns([3.5, 1.5])
        with p_col1:
            sel_prof = st.selectbox(
                "Активний профіль здобувача",
                options=prof_keys,
                index=prof_keys.index(active_prof_key),
                format_func=lambda k: f"🎓 {student_profiles[k].get('title', k)}",
                key="student_profile_selector_widget",
                label_visibility="collapsed"
            )
            if sel_prof != active_prof_key:
                st.session_state["active_student_profile_key"] = sel_prof
                st.query_params["student"] = sel_prof
                # Load profile data
                st.session_state["user_profile"] = student_profiles[sel_prof]
                st.toast(f"Перемкнено на кабінет: {student_profiles[sel_prof].get('title', sel_prof)}", icon="👤")
                st.rerun()

        with p_col2:
            st.info(f"🔗 Посилання: `?student={active_prof_key}`")

        # Admin View for Renat: Live Student Activity Tracker
        if not is_guest_user:
            with st.expander("📊 Журнал активності студентів та гостей (Хто заходив і що вивчав)", expanded=True):
                st.caption("Тут фіксується активність кожного, хто відкриває платформу за вашим посиланням:")
                act_file = os.path.join(STORAGE_DIR, "data", "student_activity_log.json")
                if os.path.exists(act_file):
                    try:
                        with open(act_file, "r", encoding="utf-8") as f:
                            act_data = json.load(f)
                        if act_data:
                            import pandas as pd
                            df_act = pd.DataFrame(act_data)
                            df_act.columns = ["Час візиту", "Студент / Профіль", "Дія", "Деталі (Курс / Тест / Розділ)"]
                            st.dataframe(df_act, use_container_width=True, hide_index=True)
                        else:
                            st.info("Поки що активність не зафіксована.")
                    except Exception as e:
                        st.caption(f"Помилка читання логу: {e}")
                else:
                    st.info("Журнал активності очікує перших відвідувачів.")

                st.markdown("##### 🔗 Інтерактивна VIP-перепустка з логотипом (натисніть на картку або логотип для входу):")
                render_guest_invite_card("https://nizamischolar.streamlit.app/?student=guest", compact=False)

                sh_c1, sh_c2 = st.columns([1, 1])
                with sh_c1:
                    tg_url_s = "https://t.me/share/url?url=https%3A%2F%2Fnizamischolar.streamlit.app%2F%3Fstudent%3Dguest&text=" + urllib.parse.quote("🎓 Твій персональний доступ до платформи NizamiScholar (курси Genius Space, AI та тренажери):")
                    st.markdown(f'<a href="{tg_url_s}" target="_blank" style="text-decoration:none;"><button style="width:100%;background:#0088cc;color:white;border:none;padding:10px 14px;border-radius:8px;font-weight:700;cursor:pointer;">📲 Надіслати сину/друзям в Telegram</button></a>', unsafe_allow_html=True)
                with sh_c2:
                    wa_url_s = "https://api.whatsapp.com/send?text=" + urllib.parse.quote("🎓 Твій доступ до платформи NizamiScholar: https://nizamischolar.streamlit.app/?student=guest")
                    st.markdown(f'<a href="{wa_url_s}" target="_blank" style="text-decoration:none;"><button style="width:100%;background:#25D366;color:white;border:none;padding:10px 14px;border-radius:8px;font-weight:700;cursor:pointer;">💬 Надіслати у WhatsApp</button></a>', unsafe_allow_html=True)

                st.markdown("---")
                st.caption("🔑 Особистий вхід автора (відкриває розділи магістерської):")
                st.code("https://nizamischolar.streamlit.app/?student=renat", language="text")

        prof = st.session_state.get("user_profile") or student_profiles.get(active_prof_key, {})

        col_prof1, col_prof2 = st.columns([1, 1])

        with col_prof1:
            st.subheader("🎓 Інформація про здобувача та ЗВО")
            s_name = st.text_input("ПІБ здобувача (автора):", value=prof.get("student_name", ""))
            g_code = st.text_input("Шифр групи:", value=prof.get("group_code", ""))
            u_name = st.text_input("Найменування ЗВО / Університету:", value=prof.get("university", ""))
            i_name = st.text_input("Навчально-науковий інститут / Факультет:", value=prof.get("institute", ""))
            d_name = st.text_input("Кафедра:", value=prof.get("department", ""))
            spec_name = st.text_input("Спеціальність / ОПП:", value=prof.get("specialty", ""))

        with col_prof2:
            st.subheader("👨‍🏫 Викладач та Локація")
            sup_name = st.text_input("ПІБ Наукового керівника:", value=prof.get("supervisor_name", ""))
            sup_title = st.text_input("Вчене звання / посада керівника:", value=prof.get("supervisor_title", ""))
            city_name = st.text_input("Місто:", value=prof.get("city", "Київ"))
            year_val = st.text_input("Рік:", value=prof.get("year", "2024"))

            st.markdown("##### ⚪ 1. Логотип для білого фону (Документи Word / Друк)")
            up_logo_light = st.file_uploader("Завантажте логотип на білому фоні (PNG/JPG):", type=["png", "jpg", "jpeg"], key="logo_light_uploader")

            logo_light_b64 = prof.get("logo_light_b64", "")
            if up_logo_light is not None:
                logo_light_bytes = up_logo_light.read()
                logo_light_b64 = base64.b64encode(logo_light_bytes).decode("utf-8")
                st.image(logo_light_bytes, caption="⚪ Світлий логотип (для білого документу)", width=140)
            elif logo_light_b64:
                try:
                    st.image(base64.b64decode(logo_light_b64), caption="⚪ Світлий логотип (поточний)", width=140)
                except Exception:
                    pass

            st.markdown("##### 🔵 2. Логотип для синього фону (Панель додатка / Темні презентації)")
            up_logo_dark = st.file_uploader("Завантажте логотип на синьому/темному фоні (PNG/JPG):", type=["png", "jpg", "jpeg"], key="logo_dark_uploader")

            logo_dark_b64 = prof.get("logo_dark_b64", "")
            if up_logo_dark is not None:
                logo_dark_bytes = up_logo_dark.read()
                logo_dark_b64 = base64.b64encode(logo_dark_bytes).decode("utf-8")
                st.image(logo_dark_bytes, caption="🔵 Синій логотип (для синього/темного фону)", width=140)
            elif logo_dark_b64:
                try:
                    st.image(base64.b64decode(logo_dark_b64), caption="🔵 Синій логотип (поточний)", width=140)
                except Exception:
                    pass

            st.markdown("##### 🩵 3. Логотип для голубого / блакитного фону (Блакитні теми / Презентації)")
            up_logo_blue = st.file_uploader("Завантажте логотип на блакитному/голубому фоні (PNG/JPG):", type=["png", "jpg", "jpeg"], key="logo_blue_uploader")

            logo_blue_b64 = prof.get("logo_blue_b64", "")
            if up_logo_blue is not None:
                logo_blue_bytes = up_logo_blue.read()
                logo_blue_b64 = base64.b64encode(logo_blue_bytes).decode("utf-8")
                st.image(logo_blue_bytes, caption="🩵 Блакитний логотип (для голубого фону)", width=140)
            elif logo_blue_b64:
                try:
                    st.image(base64.b64decode(logo_blue_b64), caption="🩵 Блакитний логотип (поточний)", width=140)
                except Exception:
                    pass

            st.markdown("##### ⚙️ Варіант логотипу за замовчуванням у документах:")
            curr_pref = prof.get("preferred_logo_variant", "light")
            pref_logo_variant = st.selectbox(
                "Основний фоновий логотип за замовчуванням:",
                options=["light", "dark", "blue"],
                format_func=lambda x: {"light": "⚪ Білий фон (для роздрукування Word)", "dark": "🔵 Синій фон (темна тема)", "blue": "🩵 Голубий / Блакитний фон"}[x],
                index=["light", "dark", "blue"].index(curr_pref) if curr_pref in ["light", "dark", "blue"] else 0
            )

        st.markdown("---")
        if st.button("💾 Зберегти персональні дані та налаштування", type="primary", use_container_width=True):
            new_prof = {
                "student_name": s_name,
                "group_code": g_code,
                "university": u_name,
                "institute": i_name,
                "department": d_name,
                "specialty": spec_name,
                "supervisor_name": sup_name,
                "supervisor_title": sup_title,
                "city": city_name,
                "year": year_val,
                "logo_light_b64": logo_light_b64,
                "logo_dark_b64": logo_dark_b64,
                "logo_blue_b64": logo_blue_b64,
                "preferred_logo_variant": pref_logo_variant
            }
            st.session_state["user_profile"] = new_prof
            project_mgr.save_profile(new_prof)
            try:
                student_profiles[active_prof_key].update(new_prof)
                with open(profiles_file, "w", encoding="utf-8") as pf:
                    json.dump(student_profiles, pf, ensure_ascii=False, indent=2)
            except Exception:
                pass
            st.success(f"✅ Персональні дані кабінету «{student_profiles.get(active_prof_key, {}).get('title', active_prof_key)}» збережено!")


    # ==========================================
    # TAB 6: LITERATURE MANAGER (RAG & CITATIONS)
    # ==========================================
    elif selected_nav == NAV_OPTIONS[5]:
        st.header("📚 Менеджер літературних джерел та цитат")
        st.markdown("Завантажуйте PDF-книги, статті та закони для автоматичної індексації, пошуку цитат із точними сторінками та генерування списку за **ДСТУ 8302:2015**.")

        col_upload, col_list = st.columns([1, 1])

        with col_upload:
            st.subheader("📥 Завантаження та індексація PDF")
            uploaded_pdf = st.file_uploader("Виберіть PDF-файл джерела:", type=["pdf"], key="pdf_uploader")

            st.markdown("##### 📝 Метадані джерела")
            meta_author = st.text_input("Автор(и):", value="Петренко І. І.")
            meta_title = st.text_input("Назва книги / статті:", value="Публічне управління та адміністрування")
            meta_type = st.selectbox("Тип видання:", ["монографія", "підручник", "наукова стаття", "нормативно-правовий акт", "дисертація"])
            meta_city = st.text_input("Місто видання:", value="Київ")
            meta_publisher = st.text_input("Видавництво:", value="Освіта")
            meta_year = st.text_input("Рік видання:", value="2022")

            if uploaded_pdf and st.button("⚡ Індексувати PDF джерело", type="primary"):
                pdf_bytes = uploaded_pdf.read()
                metadata = {
                    "author": meta_author,
                    "title": meta_title,
                    "doc_type": meta_type,
                    "city": meta_city,
                    "publisher": meta_publisher,
                    "year": meta_year
                }
                with st.spinner("Зчитування та розбір сторінок PDF..."):
                    source = st.session_state["pdf_library"].add_source(uploaded_pdf.name, pdf_bytes, metadata)
                    st.success(f"✅ Джерело «{source.title}» успішно додано! Проіндексовано сторінок: {source.total_pages}")

        with col_list:
            st.subheader("📚 Додані джерела у базу")
            lib = st.session_state["pdf_library"]
            if not lib.sources:
                st.info("База джерел порожня. Завантажте свій перший PDF ліворуч.")
            else:
                for s_id, src in lib.sources.items():
                    with st.expander(f"📖 {src.author} — {src.title} ({src.year})"):
                        st.write(f"**Тип:** {src.doc_type} | **Обсяг:** {src.total_pages} сторінок")
                        st.write(f"**Опис ДСТУ 8302:2015:** `{src.format_dstu_8302()}`")
                        if st.button("🗑️ Видалити з бази", key=f"del_{s_id}"):
                            lib.remove_source(s_id)
                            st.rerun()

        st.markdown("---")
        st.subheader("🔍 Пошук точних цитат по сторінках")
        search_query = st.text_input("Запит для пошуку цитат у базі:", placeholder="наприклад: академічна доброчесність запобігання плагіату")

        if search_query:
            results = st.session_state["pdf_library"].search_quotes(search_query, top_k=6)
            if not results:
                st.warning("За вашим запитом цитат не знайдено.")
            else:
                st.success(f"Знайдено релевантних фрагментів: {len(results)}")
                for r in results:
                    st.markdown(f"**{r['author']} ({r['year']}) — {r['title']}** | `Сторінка: {r['page_num']}`")
                    st.info(f"«{r['snippet']}»")
                    st.code(r['in_text_citation'], language="text")

        st.markdown("---")
        st.subheader("📋 Список використаних джерел (ДСТУ 8302:2015)")
        bib_list = st.session_state["pdf_library"].generate_full_bibliography()
        if bib_list:
            bib_text = "\n".join([f"{i+1}. {ref}" for i, ref in enumerate(bib_list)])
            st.text_area("Список за абеткою:", value=bib_text, height=180)
            st.download_button("💾 Завантажити список джерел (.txt)", bib_text, file_name="bibliography_dstu_8302.txt")


    # ==========================================
    # TAB 7: DOCX & RAW TEXT SANITIZER
    # ==========================================
    elif selected_nav == NAV_OPTIONS[6]:
        st.header("🛡️ Перевірка безпеки (DOCX та Антиплагіат)")
        st.markdown("Система автоматично сигналізує про наявність **прихованих AI-водяних знаків (Unicode Tags), невидимих символів (Zero-Width Space), білого тексту** та **підмінених літер (гомогліфів)**.")

        sub_tab1, sub_tab2 = st.tabs(["📋 Перевірка скопійованого тексту (Clipboard)", "📄 Перевірка DOCX файлу"])

        with sub_tab1:
            col_san_h1, col_san_clear = st.columns([4.2, 1.4])
            with col_san_h1:
                st.subheader("📋 Миттєва перевірка скопійованого тексту")
            with col_san_clear:
                if st.button("🗑️ Очистити поле", key="btn_clear_sanitizer_all", use_container_width=True, type="secondary"):
                    st.session_state["pasted_text_area_key"] = ""
                    st.session_state["pasted_text_input"] = ""
                    if "ignored_snippets" in st.session_state:
                        st.session_state["ignored_snippets"].clear()
                    save_app_state({"pasted_text_input": ""})
                    st.toast("Текст видалено з Санітайзера", icon="🗑️")
                    st.rerun()

            pasted_text = st.text_area(
                "Вставте скопійований фрагмент тексту сюди (Cmd+V / Ctrl+V):",
                value=st.session_state["pasted_text_area_key"],
                height=250,
                key="pasted_text_area_key",
                placeholder="Вставити текст сюди..."
            )
            if pasted_text != st.session_state["pasted_text_input"]:
                st.session_state["pasted_text_input"] = pasted_text
                save_app_state({"pasted_text_input": pasted_text})

            if pasted_text:
                raw_res = st.session_state["sanitizer"].scan_raw_text(pasted_text)

                st.markdown("---")
                if raw_res["status"] == "RED":
                    st.error(f"### {raw_res['status_title']}")
                elif raw_res["status"] == "YELLOW":
                    st.warning(f"### {raw_res['status_title']}")
                else:
                    st.success(f"### {raw_res['status_title']}")

                rc = raw_res["counts"]
                col_m1, col_m2, col_m3 = st.columns(3)
                col_m1.metric("AI Водяні знаки (Unicode Tags)", rc["ai_watermarks"])
                col_m2.metric("Невидимі символи (Zero-Width)", rc["zero_width"])
                col_m3.metric("Підміна літер (Гомогліфи)", rc["homoglyphs"])

                if raw_res["issues"]:
                    if "ignored_snippets" not in st.session_state:
                        st.session_state["ignored_snippets"] = set()

                    active_issues = [iss for iss in raw_res["issues"] if iss.get("snippet") not in st.session_state["ignored_snippets"]]

                    st.markdown("### 🛠️ Виправлення виявлених аномалій")
                    fix_mode = st.radio(
                        "Оберіть підхід до виправлення:",
                        [
                            "⚡ Пакетне виправлення (для швидкої обробки / неважливих документів)",
                            "🔍 Ретельне покрокове виправлення з підсвічуванням (для дипломів та офіційних звітів)"
                        ],
                        index=0,
                        horizontal=True,
                        key="sanitizer_fix_mode_choice"
                    )

                    if not active_issues:
                        st.success(f"✅ Всі {len(raw_res['issues'])} аномалій переглянуто або виправлено! Нерозглянутих зауважень немає.")
                        if st.session_state["ignored_snippets"]:
                            st.caption(f"Пропущено як легітимні власні назви/терміни: {len(st.session_state['ignored_snippets'])}")
                            if st.button("🔄 Скинути пропущені та розпочати модерацію заново", key="btn_reset_ignored"):
                                st.session_state["ignored_snippets"].clear()
                                st.rerun()
                    elif fix_mode.startswith("⚡ Пакетне"):
                        # ==========================================
                        # РЕЖИМ 1: ПАКЕТНЕ ВИПРАВЛЕННЯ (1 КЛІК)
                        # ==========================================
                        col_fix_btn, col_fix_info = st.columns([2, 3])
                        with col_fix_btn:
                            st.button(
                                f"⚡ ВИПРАВИТИ ВСІ {len(active_issues)} ПОМИЛОК В 1 КЛІК",
                                on_click=clean_pasted_text_callback,
                                type="primary",
                                use_container_width=True,
                                key="btn_clean_top"
                            )
                        with col_fix_info:
                            st.info("💡 Швидкий автоматичний режим: система одночасно транслітерує всі гомогліфи в українські літери, видаляє невидимі символи та зачищає AI-сліди.")

                        st.subheader("📋 Загальний реєстр виявлених аномалій:")
                        table_issues = []
                        for idx, iss in enumerate(active_issues, 1):
                            table_issues.append({
                                "№": idx,
                                "Тип аномалії": iss["type"],
                                "Опис": iss["description"],
                                "Знайдено": iss["snippet"],
                                "👉 Пропоноване виправлення": iss.get("suggestion", "Замінити на чисту кирилицю")
                            })
                        st.dataframe(table_issues, use_container_width=True)

                        with st.expander("👁️ Переглянути вже готовий виправлений текст (можна скопіювати звідси)", expanded=True):
                            st.text_area(
                                "Очищений варіант без гомогліфів та водяних знаків (готовий до копіювання):",
                                value=raw_res["cleaned_text"],
                                height=140,
                                key="cleaned_text_preview_area"
                            )
                            st.button(
                                "📋 Застосувати цей виправлений варіант у поле вводу вище",
                                on_click=clean_pasted_text_callback,
                                key="btn_apply_cleaned_text",
                                type="secondary"
                            )
                    else:
                        # ==========================================
                        # РЕЖИМ 2: РЕТЕЛЬНЕ ПОКРОКОВЕ ВИПРАВЛЕННЯ
                        # ==========================================
                        total_total = len(raw_res["issues"])
                        done_count = total_total - len(active_issues)
                        st.progress(done_count / total_total, text=f"Ретельна модерація: опрацьовано {done_count} з {total_total} (залишилося {len(active_issues)})")

                        current_issue = active_issues[0]
                        cur_snippet = current_issue["snippet"]
                        cur_replacement = current_issue.get("replacement", "")

                        # Highlight context snippet
                        pos = pasted_text.find(cur_snippet)
                        if pos != -1:
                            start = max(0, pos - 45)
                            end = min(len(pasted_text), pos + len(cur_snippet) + 45)
                            prefix = ("..." if start > 0 else "") + pasted_text[start:pos]
                            suffix = pasted_text[pos + len(cur_snippet):end] + ("..." if end < len(pasted_text) else "")
                            context_html = f"{html.escape(prefix)}<mark style='background:#ffcdd2; color:#b71c1c; font-weight:bold; padding:2px 8px; border-radius:4px; border:1.5px solid #ef5350;' title='Виявлена аномалія: {html.escape(cur_snippet)}'>{html.escape(cur_snippet)}</mark>{html.escape(suffix)}"
                        else:
                            context_html = f"<mark style='background:#ffcdd2; color:#b71c1c; font-weight:bold; padding:2px 8px; border-radius:4px;'>{html.escape(cur_snippet)}</mark>"

                        st.markdown(f"""
                        <div style="background:#fffaf0; border:1.5px solid #f59e0b; border-radius:8px; padding:18px 20px; margin-bottom:15px;">
                            <div style="font-size:13px; color:#b45309; font-weight:bold; text-transform:uppercase; margin-bottom:6px;">📍 Фрагмент речення з виявленою аномалією:</div>
                            <div style="font-family:'Times New Roman', serif; font-size:17px; line-height:1.6; color:#111; background:#ffffff; padding:12px 16px; border-radius:6px; border:1px solid #e5e7eb; margin-bottom:12px;">
                                {context_html}
                            </div>
                            <div style="font-size:15px; color:#374151; margin-bottom:4px;">
                                ⚠️ <b>Тип зауваження:</b> {current_issue['description']}
                            </div>
                            <div style="font-size:15px; color:#15803d; font-weight:bold;">
                                💡 <b>Пропозиція:</b> {current_issue.get('suggestion', f'Замінити на «{cur_replacement}»')}
                            </div>
                        </div>
                        """, unsafe_allow_html=True)

                        col_act1, col_act2, col_act3 = st.columns([3, 2, 2])

                        def apply_single_step():
                            if cur_snippet in pasted_text:
                                new_txt = pasted_text.replace(cur_snippet, cur_replacement, 1)
                                st.session_state["pasted_text_input"] = new_txt
                                st.session_state["pasted_text_area_key"] = new_txt
                                save_app_state({"pasted_text_input": new_txt})

                        def skip_single_step():
                            st.session_state["ignored_snippets"].add(cur_snippet)

                        with col_act1:
                            st.button(
                                f"✅ Затвердити («{cur_snippet}» ➔ «{cur_replacement}»)",
                                on_click=apply_single_step,
                                type="primary",
                                use_container_width=True,
                                key=f"btn_step_apply_{cur_snippet}"
                            )
                        with col_act2:
                            st.button(
                                "⏭️ Пропустити (залишити як є)",
                                on_click=skip_single_step,
                                type="secondary",
                                use_container_width=True,
                                key=f"btn_step_skip_{cur_snippet}"
                            )
                        with col_act3:
                            st.button(
                                "⚡ Виправити всі інші пакетно",
                                on_click=clean_pasted_text_callback,
                                type="secondary",
                                use_container_width=True,
                                key="btn_step_clean_rest"
                            )

                        if st.session_state["ignored_snippets"]:
                            st.caption(f"Раніше пропущено слів без змін: {len(st.session_state['ignored_snippets'])}")
                            if st.button("🔄 Скинути пропущені слова", key="btn_reset_skipped_step"):
                                st.session_state["ignored_snippets"].clear()
                                st.rerun()

                st.markdown("---")
                st.subheader("📄 Візуальний перегляд сторінки A4 (Підсвічування аномалій)")
                highlighted_html = st.session_state["sanitizer"].generate_highlighted_html(pasted_text, highlight_homoglyphs=True)
                st.markdown(highlighted_html, unsafe_allow_html=True)

                if raw_res["issues"]:
                    st.markdown("---")
                    st.button("🧹 Очистити та санітизувати сторінку A4 в один клік", on_click=clean_pasted_text_callback, type="primary", use_container_width=True, key="btn_clean_bottom")

        with sub_tab2:
            st.subheader("📄 Глибокий аналіз DOCX документа")
            uploaded_docx = st.file_uploader("Виберіть `.docx` файл для перевірки:", type=["docx"], key="sanitizer_uploader")

            if uploaded_docx is not None:
                docx_bytes = uploaded_docx.read()

                col_scan, col_clean = st.columns(2)
                with col_scan:
                    if st.button("🔍 Перевірити документ на маніпуляції", type="primary", use_container_width=True):
                        with st.spinner("Сканування XML-структури..."):
                            results = st.session_state["sanitizer"].scan_document(docx_bytes)
                            st.session_state["sanitizer_results"] = results
                            cleaned_bytes = st.session_state["sanitizer"].sanitize_document(docx_bytes)
                            st.session_state["sanitized_docx_bytes"] = cleaned_bytes

                if st.session_state["sanitizer_results"]:
                    res = st.session_state["sanitizer_results"]
                    st.markdown("---")
                    st.subheader("🚦 Світлофор безпеки документа")
                    if res["status"] == "RED":
                        st.error(f"### {res['status_title']}")
                    elif res["status"] == "YELLOW":
                        st.warning(f"### {res['status_title']}")
                    else:
                        st.success(f"### {res['status_title']}")

                    c = res["counts"]
                    m1, m2, m3, m4, m5, m6 = st.columns(6)
                    m1.metric("Білий текст", c["white_text"])
                    m2.metric("Мікрошрифти", c["microfont"])
                    m3.metric("Прихований текст", c["vanish_text"])
                    m4.metric("Невидимі символи", c["zero_width"])
                    m5.metric("Підміна літер", c["homoglyphs"])
                    m6.metric("AI водяні знаки", c.get("ai_watermarks", 0))

                    if res["issues"]:
                        st.markdown("---")
                        st.markdown("### 🛠️ Виправлення виявлених проблем у документі")
                        docx_fix_mode = st.radio(
                            "Оберіть підхід до виправлення:",
                            [
                                "⚡ Пакетне виправлення (для швидкої обробки / неважливих документів)",
                                "🔍 Ретельне почергове виправлення (по черзі перевірити кожну помилку з підсвічуванням)"
                            ],
                            index=0,
                            horizontal=True,
                            key="docx_fix_mode_choice"
                        )

                        if "docx_ignored_snippets" not in st.session_state:
                            st.session_state["docx_ignored_snippets"] = set()
                        if "docx_accepted_snippets" not in st.session_state:
                            st.session_state["docx_accepted_snippets"] = set()

                        if docx_fix_mode.startswith("⚡ Пакетне"):
                            # ==========================================
                            # РЕЖИМ 1: ПАКЕТНЕ ВИПРАВЛЕННЯ (1 КЛІК)
                            # ==========================================
                            st.markdown("#### 📥 Збереження виправленого DOCX")
                            
                            KNOWN_PROJECT_FILES = {
                                "ЗВІТ_ПРО_ПРАКТИКУ_Нізамієв_ЮСР_2026.docx": "/Users/mac/Library/CloudStorage/GoogleDrive-nrm190280@gmail.com/Мій диск/ПУА/Практика/Нізамієв/ЗВІТ_ПРО_ПРАКТИКУ_Нізамієв_ЮСР_2026.docx",
                                "ЗВІТ_ПРО_ПРАКТИКУ_Кущ_ЮСР_2026.docx": "/Users/mac/Library/CloudStorage/GoogleDrive-nrm190280@gmail.com/Мій диск/ПУА/Практика/Кущ/ЗВІТ_ПРО_ПРАКТИКУ_Кущ_ЮСР_2026.docx",
                                "МАГІСТЕРСЬКА_РОБОТА_Нізамієв_2027_ОНОВЛЕНА_З_ДЖЕРЕЛАМИ.docx": "/Users/mac/Library/CloudStorage/GoogleDrive-nrm190280@gmail.com/Мій диск/ПУА/Магістерська/МАГІСТЕРСЬКА_РОБОТА_Нізамієв_2027_ОНОВЛЕНА_З_ДЖЕРЕЛАМИ.docx"
                            }
                            matched_orig = KNOWN_PROJECT_FILES.get(uploaded_docx.name)
                            
                            col_dl1, col_dl2 = st.columns([2, 3])
                            with col_dl1:
                                if matched_orig and os.path.exists(matched_orig):
                                    if st.button("💾 ОНОВИТИ В ОРИГІНАЛЬНОМУ ФАЙЛІ (БЕЗ КОПІЙ)", type="primary", use_container_width=True, key="btn_inplace_overwrite_top"):
                                        with open(matched_orig, "wb") as f_orig:
                                            f_orig.write(st.session_state["sanitized_docx_bytes"])
                                        st.success(f"✅ Оригінальний файл успішно перезаписано на Google Диску! Жодних дублікатів у Завантаженнях не створено.")
                                else:
                                    if st.session_state["sanitized_docx_bytes"]:
                                        st.download_button(
                                            "🧹 ЗАВАНТАЖИТИ ОЧИЩЕНИЙ DOCX",
                                            data=st.session_state["sanitized_docx_bytes"],
                                            file_name=f"SANITIZED_{uploaded_docx.name}",
                                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                            type="primary",
                                            use_container_width=True,
                                            key="btn_download_sanitized_top"
                                        )
                            with col_dl2:
                                st.success("✅ **Документ вже автоматично виправлено!** Усі гомогліфи замінено на кирилицю, нормативні шрифти та поля застосовано.")

                            st.subheader("📋 Детальний реєстр виявлених проблем та виправлень:")
                            table_data = []
                            for idx, issue in enumerate(res["issues"], 1):
                                table_data.append({
                                    "№": idx,
                                    "Локація": issue.get("location", "Текст"),
                                    "Тип": issue["type"],
                                    "Рівень": issue["severity"],
                                    "Опис": issue["description"],
                                    "Фрагмент": issue["snippet"],
                                    "👉 Пропоноване виправлення": issue.get("suggestion", "Замінити на чисту кирилицю")
                                })
                            st.dataframe(table_data, use_container_width=True)
                        else:
                            # ==========================================
                            # РЕЖИМ 2: РЕТЕЛЬНЕ ПОЧЕРГОВЕ ВИПРАВЛЕННЯ
                            # ==========================================
                            all_issues = res["issues"]
                            active_issues = [iss for iss in all_issues if iss["snippet"] not in st.session_state["docx_ignored_snippets"] and iss["snippet"] not in st.session_state["docx_accepted_snippets"]]
                            
                            total_count = len(all_issues)
                            done_count = total_count - len(active_issues)
                            
                            st.progress(done_count / total_count if total_count > 0 else 1.0, 
                                        text=f"Почергова модерація: опрацьовано {done_count} з {total_count} (залишилося {len(active_issues)})")

                            if not active_issues:
                                st.success(f"🎉 **Всі {total_count} виявлених помилок успішно опрацьовано!**")
                                st.info(f"• Прийнято виправлень: **{len(st.session_state['docx_accepted_snippets'])}**\n• Пропущено (залишено оригінал): **{len(st.session_state['docx_ignored_snippets'])}**")
                                
                                # Generate custom sanitized docx respecting ignored snippets
                                custom_bytes = st.session_state["sanitizer"].sanitize_document(
                                    docx_bytes, 
                                    ignore_snippets=st.session_state["docx_ignored_snippets"]
                                )
                                col_res_dl, col_res_reset = st.columns([2, 1])
                                with col_res_dl:
                                    st.download_button(
                                        "📥 ЗАВАНТАЖИТИ УЗГОДЖЕНИЙ DOCX",
                                        data=custom_bytes,
                                        file_name=f"REVIEWED_{uploaded_docx.name}",
                                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                        type="primary",
                                        use_container_width=True,
                                        key="btn_download_reviewed_docx"
                                    )
                                with col_res_reset:
                                    if st.button("🔄 Розпочати перевірку спочатку", key="btn_reset_docx_wizard"):
                                        st.session_state["docx_ignored_snippets"].clear()
                                        st.session_state["docx_accepted_snippets"].clear()
                                        st.rerun()
                            else:
                                cur_issue = active_issues[0]
                                cur_snip = cur_issue["snippet"]
                                cur_sugg = cur_issue.get("suggestion", "Замінити на чисту кирилицю")
                                
                                st.markdown(f"#### 🔍 Помилка {done_count + 1} з {total_count}: **{cur_issue.get('location', 'Текст')}**")
                                st.warning(f"**{cur_issue['type']}** ({cur_issue['severity']}) — {cur_issue['description']}")
                                
                                c_box1, c_box2 = st.columns(2)
                                with c_box1:
                                    st.markdown(
                                        f"""
                                        <div style="background:#fff3f3; border:2px solid #ea4335; border-radius:8px; padding:15px; text-align:center;">
                                            <span style="color:#888; font-size:12px; font-weight:bold;">ВИЯВЛЕНО В ДОКУМЕНТІ:</span><br>
                                            <span style="font-size:24px; color:#d93025; font-family:'Times New Roman'; font-weight:bold;">{cur_snip}</span>
                                            <br><small style="color:#666;">(містить приховану латиницю)</small>
                                        </div>
                                        """,
                                        unsafe_allow_html=True
                                    )
                                with c_box2:
                                    st.markdown(
                                        f"""
                                        <div style="background:#e6f4ea; border:2px solid #34a853; border-radius:8px; padding:15px; text-align:center;">
                                            <span style="color:#888; font-size:12px; font-weight:bold;">ПРОПОНОВАНА ЗАМІНА:</span><br>
                                            <span style="font-size:24px; color:#188038; font-family:'Times New Roman'; font-weight:bold;">{cur_sugg}</span>
                                            <br><small style="color:#666;">(чиста українська кирилиця)</small>
                                        </div>
                                        """,
                                        unsafe_allow_html=True
                                    )
                                
                                st.markdown("<br>", unsafe_allow_html=True)
                                col_act1, col_act2, col_act3 = st.columns([2, 2, 2])
                                with col_act1:
                                    if st.button("✅ ВИПРАВИТИ ЦЕ СЛОВО (Замінити)", type="primary", use_container_width=True, key=f"btn_accept_{done_count}"):
                                        st.session_state["docx_accepted_snippets"].add(cur_snip)
                                        st.rerun()
                                with col_act2:
                                    if st.button("⏭️ ПРОПУСТИТИ (Залишити як є)", type="secondary", use_container_width=True, key=f"btn_ignore_{done_count}"):
                                        st.session_state["docx_ignored_snippets"].add(cur_snip)
                                        st.rerun()
                                with col_act3:
                                    if st.button("⚡ Прийняти всі решту автовиправлень", type="secondary", use_container_width=True, key=f"btn_accept_all_rest"):
                                        for remain in active_issues:
                                            st.session_state["docx_accepted_snippets"].add(remain["snippet"])
                                        st.rerun()
                    else:
                        st.success("✅ **Аномалій та гомогліфів не виявлено!** Документ повністю відповідає академічним стандартам.")


    # ==========================================
    # TAB 9: PRE-DIPLOMA INTERNSHIP (ПЕРЕДДИПЛОМНА ПРАКТИКА)
    # ==========================================
    elif selected_nav == NAV_OPTIONS[8]:
        if is_guest_user:
            st.warning("🔒 **Приватний авторський розділ досліджень**")
            st.info("Матеріали магістерської практики та наукової роботи захищені авторським правом і доступні виключно автору — Ренату Нізамієву. Гостьовим користувачам доступ обмежено.")
            st.stop()

        st.header("📋 9. Переддипломна практика (Юнаківська сільська рада, 05.10.2026 – 15.11.2026)")
        st.markdown("""
        Офіційний модуль адміністрування переддипломної практики магістра за спеціальністю **281 «Публічне управління та адміністрування»** (ДЗВО «УМО»):
        - **Поденний щоденник (6 тижнів / 30 завдань)** з фіксацією контрольної діяльності комісії зі збитків.
        - **Підсумковий звіт (30 сторінок)** за вимогами кафедри з 6 практичними кейсами ЮСР.
        - **Характеристика-відгук керівника** від бази практики з оцінкою «Відмінно».
        - **Автоматична синхронізація з Google Диском** та підготовка паперового екземпляра для кафедри.
        """)

        p_mgr = st.session_state["practice_mgr"]
        p_state = p_mgr.state

        # Top info card
        c_info1, c_info2, c_info3 = st.columns(3)
        with c_info1:
            st.markdown(f"**👤 Здобувач:** {p_state['student_name']}")
            st.caption(f"Група: `{p_state['group_code']}` | Спеціальність: `{p_state['specialty']}`")
        with c_info2:
            st.markdown(f"**🏢 База практики:** {p_state['practice_base']}")
            st.caption(f"Посада: **{p_state['student_position']}**")
        with c_info3:
            st.markdown(f"**📅 Термін:** {p_state['start_date']} – {p_state['end_date']}")
            st.caption(f"Керівник від ЗВО: **{p_state['academic_supervisor']}**")

        st.markdown("---")

        ptab_diary, ptab_report, ptab_char, ptab_export = st.tabs([
            "📅 1. Щоденник практики (6 тижнів / 30 днів)",
            "📑 2. Підсумковий Звіт практики (30 стор.)",
            "🌟 3. Характеристика-відгук від бази практики",
            "☁️ 4. Google Диск & Експорт на кафедру"
        ])

        # 1. DIARY
        with ptab_diary:
            st.subheader("📅 Календарний графік та поденні записи Щоденника")
            st.caption("Ви можете переглядати та редагувати завдання та результати за кожен день. Усі зміни автоматично зберігаються!")

            for w_idx, week in enumerate(p_state["weeks"]):
                with st.expander(f"📌 **Тиждень {week['week_num']} ({week['dates']}):** {week['theme']}", expanded=(w_idx == 0)):
                    st.markdown(f"**Тематичний блок:** `{week['theme']}`")
                    for d_idx, day in enumerate(week["days"]):
                        col_d1, col_d2, col_d3 = st.columns([1, 4, 3])
                        with col_d1:
                            st.markdown(f"**{day['date']}**")
                        with col_d2:
                            new_t = st.text_area(f"Завдання ({day['date']}):", value=day["task"], key=f"d_t_{w_idx}_{d_idx}", height=68, label_visibility="collapsed")
                        with col_d3:
                            new_r = st.text_area(f"Результат ({day['date']}):", value=day["result"], key=f"d_r_{w_idx}_{d_idx}", height=68, label_visibility="collapsed")

                        if new_t != day["task"] or new_r != day["result"]:
                            p_mgr.update_day(w_idx, d_idx, new_t, new_r)

            st.markdown("---")
            if st.button("💾 Зберегти зміни Щоденника та перегенерувати DOCX", type="primary", key="save_diary_btn"):
                p_mgr.save_state()
                doc_d = p_mgr.build_diary_docx()
                d_path = os.path.join(p_state["google_drive_folder"], "ЩОДЕННИК_ПРАКТИКИ_Нізамієв_ЮСР_2026.docx")
                os.makedirs(os.path.dirname(d_path), exist_ok=True)
                doc_d.save(d_path)
                st.success("✅ Щоденник практики збережено та оновлено на Google Диску!")

        # 2. REPORT
        with ptab_report:
            st.subheader("📑 Структура та зміст Підсумкового Звіту з практики")
            st.info("Звіт містить понад 30 сторінок науково-прикладного аналізу та безпосередньо стає готовим фундаментом для Розділів 2 і 3 Магістерської роботи!")

            st.markdown("""
            - **Вступ:** Мета, завдання, база практики та практична роль здобувача як голови комісії зі збитків.
            - **Розділ 1:** Організаційно-правова характеристика бази практики: Юнаківська сільська рада в умовах бойових дій.
            - **Розділ 2:** Практичний аналіз адміністративно-контрольної діяльності комісії:
              - *Аудит 1 322 заяв на 1,539 млрд грн у РПЗМ;*
              - *Дистанційне обстеження за Постановою № 815 та знімки ДКАУ;*
              - *Кейс часткового руйнування 2-поверхівки (Кияниця, вул. Заводська);*
              - *Кейс заручників спільної власності та співвласників з РФ;*
              - *Антифрод ОМС: викриття пожежі (справа Л.) та домальованих площ (справа С., захист 4,5 млн грн).*
            - **Розділ 3:** Стратегічні пропозиції та авторські зміни до Постанов КМУ № 600, № 815 і Закону № 2923-IX.
            - **Висновки:** Підсумок виконання індивідуального плану практики.
            - **Список використаних джерел:** Стандартизований перелік нормативних актів та монографій за ДСТУ 8302:2015.
            """)

            doc_r = p_mgr.build_report_docx()
            r_bio = io.BytesIO()
            doc_r.save(r_bio)
            r_bytes = r_bio.getvalue()

            st.download_button(
                "📥 Завантажити повний Звіт з практики (.docx)",
                data=r_bytes,
                file_name="ЗВІТ_ПРО_ПРАКТИКУ_Нізамієв_ЮСР_2026.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True
            )

        # 3. CHARACTERISTIC
        with ptab_char:
            st.subheader("🌟 Характеристика-відгук керівника від бази практики")
            st.markdown(f"""
            **База практики:** {p_state['practice_base']}  
            **Керівник:** Сільський голова Юнаківської сільської ради О. Сіма  
            **Здобувач:** {p_state['student_name']} (посада: Секретар ради / Голова комісії)  

            ---
            > *«Здобувач вищої освіти Нізамієв Р. М. продемонстрував винятковий рівень фахової підготовки за спеціальністю 281 «Публічне управління та адміністрування», глибокі знання спеціального законодавства (Закон України № 2923-IX, Постанови КМУ № 600 та № 815), лідерські якості та бездоганну дисципліну в екстремальних умовах прикордонної зони бойових дій.*
            >
            > *Особисто організував адміністрування понад 1 300 справ у РПЗМ, забезпечив розгляд 1 189 заяв на виплату житлових сертифікатів на загальну суму понад 1,539 млрд грн. Завдяки впровадженню алгоритмів перевірки та використанню супутникового моніторингу ДКАУ зупинив неправомірні спроби отримання компенсацій (запобіг нецільовим витратам бюджету на суму понад 12 млн грн).*
            >
            > *Запропоновані здобувачем нормативні зміни до постанов КМУ та розроблені алгоритми дистанційного обстеження мають вагоме практичне значення для місцевого самоврядування України. Програма практики виконана у повному обсязі.*
            >
            > **Оцінка за результатами практики: «ВІДМІННО» (98 балів, А).»**
            """)

        # 4. EXPORT & GOOGLE DRIVE
        with ptab_export:
            st.subheader("☁️ Синхронізація з Google Диском та відправка на кафедру")
            st.markdown(f"""
            Усі сформовані файли практики автоматично синхронізуються із вашим локальним Google Диском:
            - 📂 **Папка практики:** `{p_state['google_drive_folder']}`
            - 📄 **Щоденник практики:** `ЩОДЕННИК_ПРАКТИКИ_Нізамієв_ЮСР_2026.docx`
            - 📊 **Підсумковий звіт:** `ЗВІТ_ПРО_ПРАКТИКУ_Нізамієв_ЮСР_2026.docx`
            """)

            col_sync1, col_sync2 = st.columns(2)
            with col_sync1:
                if st.button("🔄 Оновити всі файли на Google Диску прямо зараз", type="primary", use_container_width=True):
                    os.makedirs(p_state["google_drive_folder"], exist_ok=True)
                    doc_d = p_mgr.build_diary_docx()
                    doc_r = p_mgr.build_report_docx()
                    doc_d.save(os.path.join(p_state["google_drive_folder"], "ЩОДЕННИК_ПРАКТИКИ_Нізамієв_ЮСР_2026.docx"))
                    doc_r.save(os.path.join(p_state["google_drive_folder"], "ЗВІТ_ПРО_ПРАКТИКУ_Нізамієв_ЮСР_2026.docx"))
                    st.toast("🎉 Файли практики успішно оновлено на Google Диску!", icon="☁️")
            with col_sync2:
                st.info("💡 **Порада для кафедри:** Ви можете просто відкрити папку Google Диску або надіслати готові файли Word на електронну адресу кафедри чи викласти в Google Classroom.")

    elif selected_nav == NAV_OPTIONS[9]:
        # --- GENIUS SPACE PREMIUM LMS THEME & INTERFACE ---
        st.markdown("""
        <style>
        .gs-banner {
            background: linear-gradient(135deg, #181926 0%, #222436 100%);
            border-radius: 14px;
            padding: 22px 28px;
            margin-bottom: 22px;
            border: 1px solid rgba(255, 255, 255, 0.08);
            box-shadow: 0 4px 20px rgba(0, 0, 0, 0.4);
        }
        .gs-course-card {
            background: #14151f;
            border: 1px solid rgba(255, 255, 255, 0.09);
            border-radius: 14px;
            overflow: hidden;
            margin-bottom: 14px;
            transition: transform 0.2s ease, border-color 0.2s ease;
            box-shadow: 0 4px 16px rgba(0, 0, 0, 0.35);
        }
        
        .gs-card-title {
            font-size: 17px;
            font-weight: 800;
            color: #ffffff;
            min-height: 44px;
            line-height: 1.3;
            margin-bottom: 6px;
        }
        .gs-card-desc {
            color: #94a3b8;
            font-size: 12px;
            line-height: 1.4;
            min-height: 44px;
            margin-top: 4px;
            margin-bottom: 10px;
        }
        .gs-course-card:hover {
            border-color: #3b82f6;
            transform: translateY(-2px);
        }
        .gs-rating {
            color: #f59e0b;
            font-size: 12px;
            font-weight: 700;
        }
        .gs-player-card {
            background: #11121c;
            border-radius: 12px;
            padding: 16px 20px;
            margin: 14px 0;
            border: 1px solid rgba(255, 255, 255, 0.07);
            border-left: 5px solid #ff5722;
        }
        .gs-lesson-item {
            background: #151722;
            border: 1px solid rgba(255, 255, 255, 0.05);
            border-radius: 10px;
            padding: 12px 16px;
            margin-bottom: 10px;
            transition: all 0.2s ease;
        }
        .gs-lesson-item:hover {
            border-color: #3b82f6;
            background: #1a1c2b;
        }
        </style>
        """, unsafe_allow_html=True)

        local_courses_dir = "/Users/mac/Мої курси"
        bundled_meta_dir = os.path.join(os.path.dirname(__file__), "courses_meta")
        manifest_file = os.path.join(bundled_meta_dir, "all_courses_manifest.json")

        if os.path.exists(local_courses_dir):
            courses_base_dir = local_courses_dir
            covers_dir = os.path.join(courses_base_dir, ".course_covers")
            is_cloud_fallback = False
        elif os.path.exists(manifest_file):
            courses_base_dir = bundled_meta_dir
            covers_dir = os.path.join(bundled_meta_dir, ".course_covers")
            is_cloud_fallback = True
        else:
            courses_base_dir = ""
            covers_dir = ""
            is_cloud_fallback = False

        if not courses_base_dir:
            st.error("Базу курсів не знайдено.")
        else:
            if is_cloud_fallback:
                with open(manifest_file, "r", encoding="utf-8") as mf:
                    cloud_manifest = json.load(mf)
                raw_course_folders = list(cloud_manifest.keys())
                course_map = {}
                for cname, minfo in cloud_manifest.items():
                    course_map[cname] = {
                        "videos": minfo.get("videos", 0),
                        "target": minfo.get("target", 0),
                        "size_gb": minfo.get("size_gb", 0),
                        "path": "",
                        "meta_json": os.path.join(bundled_meta_dir, f"all_{cname.lower()}_lessons.json")
                    }
            else:
                raw_course_folders = [f for f in sorted(os.listdir(courses_base_dir)) if os.path.isdir(os.path.join(courses_base_dir, f)) and not f.startswith(".")]

                # Map course info & metadata
                course_map = {}
                for cname in raw_course_folders:
                    cpath = os.path.join(courses_base_dir, cname)
                    v_count = 0
                    sz = 0
                    for root, dirs, files in os.walk(cpath):
                        for file in files:
                            if file.endswith((".mp4", ".mov", ".mkv")) and not file.endswith(".part"):
                                v_count += 1
                                try:
                                    sz += os.path.getsize(os.path.join(root, file))
                                except Exception:
                                    pass

                    json_candidates = [
                        os.path.join(courses_base_dir, f"all_{cname.lower()}_lessons.json"),
                        os.path.join(courses_base_dir, f"all_{cname.lower().replace('-', '_')}_lessons.json"),
                        os.path.join(courses_base_dir, f"all_ai_digital_marketolog_lessons.json") if "marketolog" in cname.lower() else None,
                        os.path.join(courses_base_dir, f"all_soft_skills_lessons.json") if "soft" in cname.lower() else None,
                        os.path.join(courses_base_dir, f"all_aivc_lessons.json") if "video" in cname.lower() else None,
                        os.path.join(courses_base_dir, f"all_english_lessons.json") if "english" in cname.lower() else None,
                    ]
                    meta_json = next((jc for jc in json_candidates if jc and os.path.exists(jc)), None)
                    total_target = v_count
                    if meta_json:
                        try:
                            with open(meta_json, "r", encoding="utf-8") as jf:
                                m_data = json.load(jf)
                                total_target = max(len(m_data), v_count)
                        except Exception:
                            pass

                    course_map[cname] = {
                        "videos": v_count,
                        "target": total_target,
                        "size_gb": sz / (1024**3),
                        "path": cpath,
                        "meta_json": meta_json
                    }

            # Load Per-Module Google Drive Direct URLs
            gdrive_mod_file = os.path.join(os.path.dirname(__file__), "courses_meta", "all_modules_gdrive_links.json")
            gdrive_modules = {}
            if os.path.exists(gdrive_mod_file):
                try:
                    with open(gdrive_mod_file, "r", encoding="utf-8") as gmf:
                        gdrive_modules = json.load(gmf)
                except Exception:
                    pass

            # Load Direct Per-Lesson Video URLs (Zero-Auth Google Drive Playback)
            gdrive_direct_file = os.path.join(os.path.dirname(__file__), "courses_meta", "all_lessons_direct_gdrive_links.json")
            gdrive_direct_lessons = {}
            if os.path.exists(gdrive_direct_file):
                try:
                    with open(gdrive_direct_file, "r", encoding="utf-8") as gdf:
                        gdrive_direct_lessons = json.load(gdf)
                except Exception:
                    pass

            # Load Google Drive File IDs for Seamless In-App Iframe Streaming (Zero External Redirects)
            gdrive_fids_file = os.path.join(os.path.dirname(__file__), "courses_meta", "all_lessons_file_ids.json")
            gdrive_file_ids = {}
            if os.path.exists(gdrive_fids_file):
                try:
                    with open(gdrive_fids_file, "r", encoding="utf-8") as gff:
                        gdrive_file_ids = json.load(gff)
                except Exception:
                    pass

            GDRIVE_COURSE_LINKS = {
                "SMM": "https://drive.google.com/drive/folders/1HALjXZm5Yo3ZbXZqBFG36fTye6F-kZZ5",
                "English_for_Freelancers": "https://drive.google.com/drive/folders/1MPHHDMSCjin9mLq_Ut6OTIVS4_iVvclV",
                "Soft_Skills_IT": "https://drive.google.com/drive/folders/1z0_44XmQIuwWsxRIz5YT7pOqz0AyMXrV",
                "AI_Agents": "https://drive.google.com/drive/folders/1QE3fAeHmklDQSap2VAEv15DveAnAlgWB",
                "AI_Automation": "https://drive.google.com/drive/folders/18Tekphg94DgqHC-RZKgomKYIL00YCyH5",
                "AI_Video_Creator": "https://drive.google.com/drive/folders/1D7AhqYVubp82Kg3E9zUuvfZw1WrSpGrP",
                "AI_Specialist": "https://drive.google.com/drive/folders/1f6oDo_YGJoK4-6KCVvevvKoGEx3A2gTr",
                "AI_Digital_Marketolog": "https://drive.google.com/drive/folders/1re42mMqEJ_5ved0npM8PgLQoySm-VaCz"
            }
            GDRIVE_MAIN_FOLDER = "https://drive.google.com/drive/folders/1jnmK422h42jpkC3Yl6hG0E7poxCJaIV8"

            COURSE_META_INFO = {
                "SMM": {
                    "title": "SMM Спеціаліст (Соціальні мережі)",
                    "desc": "Повний практичний курс: контент-стратегія, копірайтинг, візуал, таргетована реклама Facebook/Instagram та ШІ в SMM.",
                    "tag": "SMM & Traffic",
                    "rating": "4.96 (3 420)",
                    "hours": "26 годин",
                    "badge": "100% Завершено"
                },
                "AI_Agents": {
                    "title": "Створення AI-агентів з нуля",
                    "desc": "Практикум з побудови автономних AI-агентів: архітектура, OpenAI API, RAG бази знань, n8n та кастомні інтеграції.",
                    "tag": "AI & No-Code",
                    "rating": "4.93 (1 850)",
                    "hours": "18 годин",
                    "badge": "Новинка"
                },
                "AI_Automation": {
                    "title": "AI-Автоматизація бізнес-процесів",
                    "desc": "Впровадження штучного інтелекту в компанії: автоворонки, CRM, документообіг, чат-боти та безшовні зв'язки.",
                    "tag": "Automation",
                    "rating": "4.91 (1 620)",
                    "hours": "15 годин",
                    "badge": "Практикум"
                },
                "AI_Video_Creator": {
                    "title": "AI Video Creator (Створення відео)",
                    "desc": "Створення AI-відео з нуля: від ідеї та промпту до сценарію, Veo 3, HeyGen, монтажу та просування в Reels/TikTok.",
                    "tag": "Video & Media",
                    "rating": "4.95 (2 809)",
                    "hours": "17 годин",
                    "badge": "Новинка"
                },
                "AI_Specialist": {
                    "title": "Професія AI Спеціаліст (MoneyMaker)",
                    "desc": "Комплексне опанування сучасних моделей: робота з текстами, графікою, NotebookLM, комерційні пайплайни та заробіток.",
                    "tag": "Full AI Stack",
                    "rating": "4.92 (2 140)",
                    "hours": "20 годин",
                    "badge": "Професія"
                },
                "AI_Digital_Marketolog": {
                    "title": "AI Digital Маркетолог (Річний курс)",
                    "desc": "Фундаментальна підготовка digital-маркетолога нового покоління: від воронки продажів до системного AI-копірайтингу.",
                    "tag": "Marketing",
                    "rating": "4.89 (1 930)",
                    "hours": "24 години",
                    "badge": "Річний курс"
                },
                "English_for_Freelancers": {
                    "title": "Англійська мова для фрілансерів",
                    "desc": "Інтенсивний курс бізнес-комунікації: презентації, продажі, контракти, юриспруденція, фінанси та інтерв'ю.",
                    "tag": "English",
                    "rating": "4.90 (980)",
                    "hours": "8 годин",
                    "badge": "100% Завершено"
                },
                "Soft_Skills_IT": {
                    "title": "Soft Skills для IT спеціаліста",
                    "desc": "Ключові навички кар'єрного зростання: самомотивація, ефективне навчання, фінансова грамотність та комунікація.",
                    "tag": "Soft Skills",
                    "rating": "4.88 (860)",
                    "hours": "10 годин",
                    "badge": "Кар'єра"
                }
            }

            qp_course = st.query_params.get("course")
            if qp_course and qp_course in course_map:
                st.session_state["gs_selected_course"] = qp_course
            else:
                st.session_state["gs_selected_course"] = None

            # ================================================================
            # VIEW A: GENIUS SPACE CATALOG (CENTERED GRID OF BIG VISUAL CARDS)
            # ================================================================
            if st.session_state["gs_selected_course"] is None or st.session_state["gs_selected_course"] not in course_map:
                # --- SMART RESUME PLAYBACK BANNER ---
                student_prog = load_student_progress(active_student_id)
                last_c = student_prog.get("last_course")
                last_m = student_prog.get("last_module")
                last_l = student_prog.get("last_lesson_name")

                if last_c and last_l and not st.session_state.get("dismiss_resume_banner"):
                    c_meta = COURSE_META_INFO.get(last_c, {"title": last_c})
                    clean_last_l = last_l.replace(".mp4", "").replace(".mov", "").replace(".mkv", "")
                    
                    st.markdown(f"""
                    <div style="background: linear-gradient(135deg, rgba(37, 99, 235, 0.22) 0%, rgba(30, 27, 75, 0.75) 100%); 
                                border: 1.5px solid #3b82f6; border-radius: 12px; padding: 14px 18px; margin-bottom: 16px;
                                box-shadow: 0 4px 20px rgba(37, 99, 235, 0.2);">
                        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px;">
                            <span style="color: #60a5fa; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">🎬 Продовжити навчання з місця зупинки?</span>
                            <span style="color: #94a3b8; font-size: 11px;">📍 Останній перегляд: {student_prog.get('last_updated', '')}</span>
                        </div>
                        <div style="color: #ffffff; font-size: 16px; font-weight: 800; margin-bottom: 2px;">
                            {c_meta['title']} ➔ <span style="color: #38bdf8;">{clean_last_l}</span>
                        </div>
                        <div style="color: #cbd5e1; font-size: 12px;">
                            Блок: <strong>{last_m or 'Основний'}</strong> · Ви зупинилися на цьому уроці
                        </div>
                    </div>
                    """, unsafe_allow_html=True)
                    
                    res_col1, res_col2 = st.columns([1.6, 1.0])
                    with res_col1:
                        if st.button(f"▶ Продовжити перегляд «{clean_last_l[:32]}...»", key="btn_resume_playback", type="primary", use_container_width=True):
                            st.session_state["gs_selected_course"] = last_c
                            st.query_params["course"] = last_c
                            st.session_state["gs_active_module"] = last_m
                            st.session_state["gs_active_lesson_fname"] = last_l
                            st.session_state["gs_active_lesson_path"] = last_l
                            st.rerun()
                    with res_col2:
                        if st.button("✕ Ні, вибрати інший курс вручну", key="btn_dismiss_resume", type="secondary", use_container_width=True):
                            st.session_state["dismiss_resume_banner"] = True
                            st.rerun()

                # Clean compact header: No huge banner
                st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)

                # Filter chips
                f_col1, f_col2, f_col3, f_col_spacer = st.columns([1.1, 1.2, 1.2, 4.0])
                with f_col1:
                    st.button("Всі (8)", key="filter_all", type="primary", use_container_width=True)
                with f_col2:
                    st.button("В процесі (6)", key="filter_in_progress", type="secondary", use_container_width=True)
                with f_col3:
                    st.button("Завершено (2)", key="filter_completed", type="secondary", use_container_width=True)

                st.markdown("<div style='height: 14px;'></div>", unsafe_allow_html=True)

                # 3-column responsive centered grid like Genius Space
                c_cols = st.columns(3, gap="medium")
                for idx, (cname, cinfo) in enumerate(course_map.items()):
                    col_target = c_cols[idx % 3]
                    with col_target:
                        prog_pct = int((cinfo["videos"] / cinfo["target"] * 100)) if cinfo["target"] > 0 else 0
                        cover_candidates = [
                            os.path.join(covers_dir, f"{cname}.jpg") if covers_dir else "",
                            os.path.join(os.path.dirname(__file__), "courses_meta", ".course_covers", f"{cname}.jpg"),
                            f"/Users/mac/Мої курси/.course_covers/{cname}.jpg"
                        ]
                        cover_img = next((c for c in cover_candidates if c and os.path.exists(c)), "")
                        meta_d = COURSE_META_INFO.get(cname, {
                            "title": cname,
                            "desc": "Практичний курс 720p HD",
                            "tag": "GENIUS",
                            "rating": "4.90 (1 000)",
                            "hours": "15 годин",
                            "badge": "Курс"
                        })

                        with st.container():
                            st.markdown("""
                            <div class="gs-course-card">
                            """, unsafe_allow_html=True)

                            if os.path.exists(cover_img) and os.path.getsize(cover_img) > 1000:
                                st.image(cover_img, use_container_width=True)
                            else:
                                st.markdown("""
                                <div style="background: linear-gradient(135deg, #1e1b4b 0%, #312e81 100%); height: 160px; display: flex; align-items: center; justify-content: center; font-size: 40px;">
                                    🎬
                                </div>
                                """, unsafe_allow_html=True)

                            st.markdown(f"""
                                <div style="padding: 14px 16px;">
                                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
                                        <span style="background: rgba(37, 99, 235, 0.25); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.4); font-size: 10px; font-weight: 700; padding: 2px 8px; border-radius: 4px; text-transform: uppercase;">{meta_d['tag']}</span>
                                        <span class="gs-rating">★ {meta_d['rating']}</span>
                                    </div>
                                    <div class="gs-card-title">{meta_d['title']}</div>
                                    <div style="color: #64748b; font-size: 11.5px; margin-bottom: 6px; font-weight: 500;">
                                        📖 Уроків: <strong>{cinfo['videos']} з {cinfo['target']}</strong> · ⏱ {meta_d['hours']} · 💾 {cinfo['size_gb']:.1f} GB
                                    </div>
                                    <p class="gs-card-desc">{meta_d['desc']}</p>
                                    <div style="background: rgba(255,255,255,0.08); height: 5px; border-radius: 3px; margin: 8px 0 12px 0; overflow: hidden;">
                                        <div style="background: linear-gradient(90deg, #3b82f6, #10b981); width: {max(prog_pct, 4)}%; height: 100%;"></div>
                                    </div>
                                </div>
                            </div>
                            """, unsafe_allow_html=True)

                            btn_label = f"▶ Відкрити уроки ({prog_pct}%)" if prog_pct > 0 else "▶ Розпочати навчання"
                            if st.button(btn_label, key=f"cat_enter_btn_{idx}_{cname}", type="primary", use_container_width=True):
                                st.session_state["gs_selected_course"] = cname
                                st.query_params["course"] = cname
                                st.session_state["gs_active_lesson_path"] = None
                                st.session_state["gs_active_module"] = None
                                st.rerun()

            # ================================================================
            # VIEW B: INSIDE COURSE (PLAYER, MODULES & LESSONS — FULL WIDTH)
            # ================================================================
            else:
                cur_course = st.session_state["gs_selected_course"]
                cinfo = course_map[cur_course]
                c_path = cinfo["path"]
                prog_val = min(1.0, max(0.0, cinfo["videos"] / cinfo["target"])) if cinfo["target"] > 0 else 0.0
                meta_d = COURSE_META_INFO.get(cur_course, {"title": cur_course, "desc": "", "tag": "GENIUS"})

                # Breadcrumbs navigation bar with "Back to all courses" button
                nav_bar_col1, nav_bar_col2 = st.columns([1.6, 5.0])
                with nav_bar_col1:
                    if st.button("⬅️ Усі мої курси", key="btn_back_to_catalog", type="secondary", use_container_width=True):
                        st.session_state["gs_selected_course"] = None
                        st.query_params.pop("course", None)
                        st.session_state["gs_active_lesson_path"] = None
                        st.rerun()
                with nav_bar_col2:
                    st.markdown(f"<div style='padding-top: 6px; font-size: 14px; color: #94a3b8;'>Мої курси / <strong style='color: #ffffff;'>{meta_d['title']}</strong></div>", unsafe_allow_html=True)

                # Header Hero Banner
                st.markdown(f"""
                <div class="gs-banner" style="padding: 16px 20px; margin-bottom: 14px;">
                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
                        <h2 style="margin: 0; color: #ffffff; font-size: 20px; font-weight: 800;">⚡ {meta_d['title']}</h2>
                        <span style="background: #2563eb; color: #ffffff; font-size: 11px; font-weight: 700; padding: 3px 10px; border-radius: 6px;">Genius.Space · 720p HD</span>
                    </div>
                    <div style="color: #94a3b8; font-size: 13px;">
                        Завантажено відео: <strong>{cinfo['videos']} з {cinfo['target']}</strong> ({int(prog_val*100)}%) · Обсяг: <strong>{cinfo['size_gb']:.2f} GB</strong>
                    </div>
                </div>
                """, unsafe_allow_html=True)
                st.progress(prog_val)

                # Scan all modules and lessons
                course_modules = {}
                for root, dirs, files in os.walk(c_path):
                    v_files = [f for f in sorted(files) if f.endswith((".mp4", ".mov", ".mkv")) and not f.endswith(".part")]
                    if v_files:
                        rel_m = os.path.relpath(root, c_path)
                        m_title = "Основний модуль" if rel_m in [".", "videos"] else rel_m.replace("videos/", "").replace("videos", "")
                        m_title = m_title.strip("/") or "Модуль 1"
                        course_modules[m_title] = [(f, os.path.join(root, f)) for f in v_files]

                # Scan text materials & notes
                mat_dir = os.path.join(c_path, "materials")
                notes_dict = {}
                if os.path.exists(mat_dir):
                    for root, dirs, files in os.walk(mat_dir):
                        for mf in files:
                            if mf.endswith((".txt", ".md", ".pdf", ".docx")):
                                fp = os.path.join(root, mf)
                                notes_dict[mf] = fp

                # Fallback to bundled structure on Cloud
                if not course_modules:
                    bundled_struct_file = os.path.join(os.path.dirname(__file__), "courses_meta", "all_courses_structure.json")
                    if os.path.exists(bundled_struct_file):
                        try:
                            with open(bundled_struct_file, "r", encoding="utf-8") as sf:
                                all_s = json.load(sf)
                                c_mods = all_s.get(cur_course, {})
                                for m_t, l_list in c_mods.items():
                                    course_modules[m_t] = [(item["filename"], "") for item in l_list]
                        except Exception:
                            pass

                if not course_modules:
                    st.warning("⚠️ Відеоуроки цього курсу зараз завантажуються з Genius Space. Зачекайте або перевірте статус завантаження.")
                else:
                    def sort_mod_key(name):
                        if any(k in name.lower() for k in ["вступ", "організац", "intro", "0"]):
                            return 0
                        m = re.search(r'\d+', name)
                        if m:
                            return int(m.group(0))
                        if any(k in name.lower() for k in ["бонус", "bonus"]):
                            return 999
                        return 500

                    mod_keys = sorted(list(course_modules.keys()), key=sort_mod_key)

                    # Initialize module state
                    if "gs_active_module" not in st.session_state or st.session_state["gs_active_module"] not in mod_keys:
                        st.session_state["gs_active_module"] = mod_keys[0]

                    active_mod = st.session_state["gs_active_module"]
                    current_lessons = course_modules[active_mod]

                    # Load student's learning progress and watched lessons
                    student_prog = load_student_progress(active_student_id)
                    course_completed = student_prog.get("completed_lessons", {}).get(cur_course, [])
                    last_watched_lesson = student_prog.get("last_lesson_name", "")

                    # Module Navigation: Responsive, mobile-friendly Horizontal Pills (sorted strictly 1, 2, 3...)
                    st.markdown("<h4 style='color: #e2e8f0; margin: 18px 0 10px 0;'>📚 Оберіть навчальний блок (модуль):</h4>", unsafe_allow_html=True)
                    
                    def format_mod_pill(m_k):
                        m_num = re.search(r'\d+', m_k)
                        num_str = f"Блок {m_num.group(0)}" if m_num else m_k
                        clean_title = re.sub(r'^(Модуль|Блок|№|\d+|\s+)+', '', m_k).strip('-: ').strip()
                        m_lessons = course_modules.get(m_k, [])
                        comp_in_m = sum(1 for (fn, _) in m_lessons if fn in course_completed)
                        badge_m = f"✅ {comp_in_m}/{len(m_lessons)}" if comp_in_m > 0 else f"{len(m_lessons)} ур."
                        if clean_title and len(clean_title) > 2:
                            short_t = clean_title if len(clean_title) <= 22 else clean_title[:20] + ".."
                            return f"📁 {num_str}: {short_t} ({badge_m})"
                        return f"📁 {num_str} ({badge_m})"

                    selected_mod = st.pills(
                        label="Навчальні блоки",
                        options=mod_keys,
                        default=active_mod,
                        format_func=format_mod_pill,
                        selection_mode="single",
                        label_visibility="collapsed",
                        key="mod_pills_selector"
                    )

                    if selected_mod and selected_mod != active_mod:
                        st.session_state["gs_active_module"] = selected_mod
                        st.session_state["gs_active_lesson_path"] = None
                        st.session_state["gs_active_lesson_fname"] = None
                        st.rerun()

                    # Pick default active lesson if not set
                    if "gs_active_lesson_path" not in st.session_state or not st.session_state["gs_active_lesson_path"]:
                        st.session_state["gs_active_lesson_path"] = current_lessons[0][1] if current_lessons else None

                    active_lesson_path = st.session_state["gs_active_lesson_path"]
                    current_lesson_filenames = [lp for _, lp in current_lessons]
                    curr_idx = 0
                    if active_lesson_path:
                        for idx_l, (fn_l, fp_l) in enumerate(current_lessons):
                            if fp_l == active_lesson_path or fn_l == active_lesson_path or fn_l == st.session_state.get("gs_active_lesson_fname"):
                                curr_idx = idx_l
                                break
                    active_lesson_path = current_lessons[curr_idx][1] if current_lessons else None
                    cur_filename = current_lessons[curr_idx][0] if current_lessons else "Урок"
                    cur_clean_title = cur_filename.replace(".mp4", "").replace(".mov", "").replace(".mkv", "")

                    # Automatically record viewing state for Zero Data Loss resume
                    if cur_filename:
                        save_student_progress(active_student_id, cur_course, active_mod, cur_filename, mark_as_watched=False)

                    # --- ACTIVE LESSON IN-APP VIDEO PLAYER (ZERO REDIRECTS TO GDRIVE) ---
                    cur_file_id = gdrive_file_ids.get(cur_course, {}).get(cur_filename)
                    if not cur_file_id:
                        direct_l = gdrive_direct_lessons.get(cur_course, {}).get(cur_filename, "")
                        if "/file/d/" in direct_l:
                            cur_file_id = direct_l.split("/file/d/")[1].split("/")[0]

                    st.markdown(f"""
                    <div class="gs-player-card">
                        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
                            <span style="color: #3b82f6; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px;">📍 УРОК {curr_idx + 1} з {len(current_lessons)}</span>
                            <span style="background: #10b981; color: #ffffff; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 4px;">▶ Зараз увімкнено</span>
                        </div>
                        <h3 style="margin: 0 0 6px 0; color: #ffffff; font-size: 19px; line-height: 1.3;">{cur_clean_title}</h3>
                        <div style="color: #94a3b8; font-size: 12px;">
                            Блок: <strong>{active_mod}</strong> · Відео запускається прямо на платформі NizamiScholar
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

                    if active_lesson_path and os.path.exists(active_lesson_path):
                        st.video(active_lesson_path)
                    elif cur_file_id:
                        preview_url = f"https://drive.google.com/file/d/{cur_file_id}/preview"
                        components.iframe(preview_url, height=520, scrolling=False)
                    else:
                        st.info(f"⏳ Відеофайл «{cur_clean_title}» синхронізується з хмарою. Зачекайте завершення передачі.")

                    # Manual Navigation Controls (Previous / Next)
                    ctrl_col1, ctrl_col2, ctrl_col3 = st.columns([2, 2, 2])
                    with ctrl_col1:
                        has_prev = curr_idx > 0
                        if st.button("⏮ Попередній урок", disabled=not has_prev, use_container_width=True, key="btn_prev_lesson"):
                            st.session_state["gs_active_lesson_path"] = current_lessons[curr_idx - 1][1] or current_lessons[curr_idx - 1][0]
                            st.session_state["gs_active_lesson_fname"] = current_lessons[curr_idx - 1][0]
                            st.rerun()

                    with ctrl_col2:
                        if active_lesson_path and os.path.exists(active_lesson_path):
                            if st.button("🖥 QuickTime", use_container_width=True, key="btn_open_qt"):
                                subprocess.Popen(["open", "-a", "QuickTime Player", active_lesson_path])
                                st.toast("Файл відкрито у QuickTime Player", icon="▶️")

                    with ctrl_col3:
                        has_next = curr_idx < len(current_lessons) - 1
                        if st.button("Наступний урок ⏭", disabled=not has_next, type="primary", use_container_width=True, key="btn_next_lesson"):
                            # Automatic completion: current lesson is marked as completed when advancing!
                            if cur_filename:
                                mark_lesson_completed(active_student_id, cur_course, cur_filename)
                            st.session_state["gs_active_lesson_path"] = current_lessons[curr_idx + 1][1] or current_lessons[curr_idx + 1][0]
                            st.session_state["gs_active_lesson_fname"] = current_lessons[curr_idx + 1][0]
                            st.rerun()

                    # --- LESSONS LIST UNDER PLAYER (WITH INSTANT IN-APP PLAY BUTTON & AUTOMATIC PROGRESS) ---
                    tot_comp = len(course_completed)
                    tot_lessons_cnt = sum(len(l_l) for l_l in course_modules.values())
                    st.markdown(f"""
                    <div style="display: flex; justify-content: space-between; align-items: center; margin: 24px 0 12px 0;">
                        <h4 style="color: #e2e8f0; margin: 0;">📑 Список уроків поточного блоку:</h4>
                        <span style="color: #10b981; font-size: 12px; font-weight: 700; background: rgba(16, 185, 129, 0.15); padding: 3px 10px; border-radius: 6px; border: 1px solid rgba(16, 185, 129, 0.3);">
                            🎓 Загальний прогрес: {tot_comp} з {tot_lessons_cnt} вивчено ({int(tot_comp/max(tot_lessons_cnt,1)*100)}%)
                        </span>
                    </div>
                    """, unsafe_allow_html=True)

                    for l_idx, (fname, fpath) in enumerate(current_lessons):
                        clean_title = fname.replace(".mp4", "").replace(".mov", "").replace(".mkv", "")
                        sz_m = os.path.getsize(fpath) / (1024**2) if os.path.exists(fpath) else 0
                        is_curr = (l_idx == curr_idx)
                        is_done = (fname in course_completed)
                        is_sleep_spot = (fname == last_watched_lesson)

                        with st.container():
                            c_card1, c_card2, c_card3 = st.columns([0.6, 7.2, 2.2])
                            with c_card1:
                                badge_bg = "#10b981" if is_curr else ("#1e3a8a" if is_done else "#27272a")
                                badge_color = "#ffffff" if (is_curr or is_done) else "#a1a1aa"
                                badge_icon = "✓" if is_done else str(l_idx + 1)
                                st.markdown(f"""
                                <div style="background: {badge_bg}; color: {badge_color}; font-weight: 700; font-size: 13px; text-align: center; padding: 8px 0; border-radius: 8px; margin-top: 4px;">
                                    {badge_icon}
                                </div>
                                """, unsafe_allow_html=True)

                            with c_card2:
                                status_badges = []
                                if is_done:
                                    status_badges.append("<span style='color: #10b981; font-size: 11px; font-weight: 700;'>✅ Вивчено</span>")
                                if is_sleep_spot:
                                    status_badges.append("<span style='color: #f59e0b; font-size: 11px; font-weight: 700;'>📍 Останній перегляд</span>")

                                badge_html = (" · " + " ".join(status_badges)) if status_badges else ""
                                if is_curr:
                                    st.markdown(f"<div style='color: #10b981; font-weight: 700; font-size: 15px;'>▶ {clean_title} {badge_html}</div>", unsafe_allow_html=True)
                                    st.caption(f"📺 Зараз увімкнено у відеоплеєрі вгорі")
                                else:
                                    title_color = "#94a3b8" if is_done else "#e2e8f0"
                                    st.markdown(f"<div style='color: {title_color}; font-weight: 500; font-size: 15px;'>{clean_title} {badge_html}</div>", unsafe_allow_html=True)
                                    st.caption(f"🎬 Натисніть для перегляду уроку")

                            with c_card3:
                                if is_curr:
                                    st.button("В ефірі ✓", key=f"active_btn_{l_idx}", disabled=True, use_container_width=True)
                                else:
                                    btn_play_txt = "▶ Повторити" if is_done else "▶ Запустити"
                                    btn_play_type = "secondary" if is_done else "primary"
                                    if st.button(btn_play_txt, key=f"play_lesson_btn_{l_idx}", type=btn_play_type, use_container_width=True):
                                        # Automatic completion: auto-credit previous lessons in sequence
                                        if cur_filename and l_idx > curr_idx:
                                            mark_lesson_completed(active_student_id, cur_course, cur_filename)
                                        for prev_i in range(0, l_idx):
                                            prev_fn = current_lessons[prev_i][0]
                                            mark_lesson_completed(active_student_id, cur_course, prev_fn)
                                        st.session_state["gs_active_lesson_path"] = fpath or fname
                                        st.session_state["gs_active_lesson_fname"] = fname
                                        st.rerun()

                    # --- COURSE MATERIALS & NOTES ACCORDION ---
                    if notes_dict:
                        st.markdown("---")
                        with st.expander("📄 Конспекти, Словники термінів та Матеріали курсу"):
                            for mname, mpath in notes_dict.items():
                                st.markdown(f"**📌 {mname}**")
                                try:
                                    with open(mpath, "r", encoding="utf-8", errors="ignore") as n_f:
                                        txt_preview = n_f.read()
                                    st.text_area(f"Вміст {mname}:", value=txt_preview, height=200, key=f"txt_prev_{mname}")
                                except Exception:
                                    pass

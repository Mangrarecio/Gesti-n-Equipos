import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from datetime import date
import json
import os
import re

# ─────────────────────────────────────────────
#  CONFIGURACIÓN DE PÁGINA
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Gestión Retirada De Equipos",
    page_icon="🏥",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ─────────────────────────────────────────────
#  ESTILOS GLOBALES
# ─────────────────────────────────────────────
st.markdown("""
<style>
    /* Fondo claro general */
    .stApp {
        background-color: #F0F4F8;
    }

    /* Encabezado principal */
    .main-title {
        background: linear-gradient(135deg, #1a73e8 0%, #0d47a1 100%);
        color: white;
        padding: 24px 32px;
        border-radius: 16px;
        text-align: center;
        font-size: 26px;
        font-weight: 900;
        letter-spacing: 0.5px;
        margin-bottom: 28px;
        box-shadow: 0 4px 20px rgba(26,115,232,0.3);
    }

    /* Tarjetas de formulario */
    .form-card {
        background: white;
        border-radius: 14px;
        padding: 28px 32px;
        box-shadow: 0 2px 16px rgba(0,0,0,0.08);
        margin-bottom: 20px;
    }

    /* Subtítulos de sección */
    .section-title {
        color: #1a73e8;
        font-size: 20px;
        font-weight: 800;
        margin-bottom: 16px;
        padding-bottom: 8px;
        border-bottom: 3px solid #1a73e8;
    }

    /* Labels en negrita */
    label, .stTextInput label, .stDateInput label, .stSelectbox label {
        font-weight: 700 !important;
        color: #1a1a2e !important;
        font-size: 15px !important;
    }

    /* Inputs */
    .stTextInput input, .stDateInput input {
        border: 2px solid #cdd8e3 !important;
        border-radius: 8px !important;
        font-size: 15px !important;
        font-weight: 600 !important;
        background: #FAFCFF !important;
        transition: border 0.2s;
    }
    .stTextInput input:focus, .stDateInput input:focus {
        border-color: #1a73e8 !important;
    }

    /* Botón principal */
    .stButton > button {
        width: 100%;
        background: linear-gradient(135deg, #1a73e8, #0d47a1) !important;
        color: white !important;
        font-weight: 800 !important;
        font-size: 16px !important;
        padding: 14px !important;
        border-radius: 10px !important;
        border: none !important;
        margin-top: 12px;
        box-shadow: 0 4px 14px rgba(26,115,232,0.35);
        transition: transform 0.1s;
    }
    .stButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 6px 20px rgba(26,115,232,0.45);
    }

    /* Mensajes de éxito / error */
    .stSuccess { border-radius: 10px !important; font-weight: 700 !important; }
    .stError   { border-radius: 10px !important; font-weight: 700 !important; }

    /* Login card */
    .login-card {
        background: white;
        border-radius: 20px;
        padding: 48px 40px;
        box-shadow: 0 8px 40px rgba(0,0,0,0.12);
        max-width: 420px;
        margin: 60px auto 0;
        text-align: center;
    }
    .login-icon { font-size: 60px; margin-bottom: 12px; }
    .login-title {
        font-size: 22px;
        font-weight: 900;
        color: #1a1a2e;
        margin-bottom: 6px;
    }
    .login-subtitle {
        font-size: 14px;
        color: #6b7280;
        margin-bottom: 28px;
        font-weight: 600;
    }

    /* Tabs personalizados */
    .stTabs [data-baseweb="tab"] {
        font-weight: 800 !important;
        font-size: 15px !important;
    }

    /* Ocultar menú hamburguesa, footer y barra de herramientas superior */
    #MainMenu { visibility: hidden; }
    footer { visibility: hidden; }
    header { visibility: hidden; }

    /* Ocultar botones de la barra superior: GitHub, compartir, deploy, etc. */
    [data-testid="stToolbar"] { display: none !important; }
    [data-testid="stDecoration"] { display: none !important; }
    [data-testid="stHeader"] { display: none !important; }
    .stDeployButton { display: none !important; }
    div[data-testid="stToolbarActions"] { display: none !important; }
    button[title="View app in Streamlit Community Cloud"] { display: none !important; }
    button[title="Share"] { display: none !important; }
    button[title="GitHub"] { display: none !important; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
#  CONSTANTES
# ─────────────────────────────────────────────
PASSWORD = "@1357#"
SPREADSHEET_NAME = "Gestión Equipos"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

HEADERS_RETIRADA = [
    "Fecha Registro", "Nombre Enfermero/a", "DNI Enfermero/a",
    "Equipo Retirado", "Lugar de Retirada",
    "Nombre Celador/a", "DNI Celador/a", "Fecha de Retirada",
]
HEADERS_ENTREGA = [
    "Fecha Registro", "Nombre Enfermero/a", "DNI Enfermero/a",
    "Equipo Entregado", "Lugar de Entrega",
    "Nombre Celador/a", "DNI Celador/a", "Fecha de Entrega",
]

# ─────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────
def validar_dni(dni: str) -> bool:
    """Valida formato básico de DNI español (8 dígitos + letra)."""
    return bool(re.fullmatch(r"\d{8}[A-Za-z]", dni.strip()))


@st.cache_resource(show_spinner=False)
def get_worksheet(sheet_name: str):
    """Conecta con Google Sheets y devuelve la hoja solicitada."""
    try:
        # Intentar leer credenciales desde secrets de Streamlit (producción)
        creds_dict = st.secrets["gcp_service_account"]
        creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    except Exception:
        # Fallback: leer desde archivo local credentials.json (desarrollo)
        creds_path = os.path.join(os.path.dirname(__file__), "credentials.json")
        if not os.path.exists(creds_path):
            return None, "❌ No se encontró credentials.json ni secrets de Streamlit."
        creds = Credentials.from_service_account_file(creds_path, scopes=SCOPES)

    try:
        client = gspread.authorize(creds)
        spreadsheet = client.open(SPREADSHEET_NAME)
        worksheet = spreadsheet.worksheet(sheet_name)
        return worksheet, None
    except gspread.SpreadsheetNotFound:
        return None, f"❌ Hoja de cálculo '{SPREADSHEET_NAME}' no encontrada. Asegúrate de haberla compartido con la cuenta de servicio."
    except gspread.WorksheetNotFound:
        return None, f"❌ Pestaña '{sheet_name}' no existe en la hoja de cálculo."
    except Exception as e:
        return None, f"❌ Error de conexión: {e}"


def asegurar_cabeceras(worksheet, headers: list):
    """Inserta las cabeceras si la hoja está vacía."""
    try:
        primera_fila = worksheet.row_values(1)
        if primera_fila != headers:
            worksheet.insert_row(headers, 1)
    except Exception:
        worksheet.insert_row(headers, 1)


def guardar_fila(worksheet, fila: list) -> tuple[bool, str]:
    """Añade una nueva fila al final de la hoja."""
    try:
        worksheet.append_row(fila, value_input_option="USER_ENTERED")
        return True, "✅ Registro guardado correctamente en Google Sheets."
    except Exception as e:
        return False, f"❌ Error al guardar: {e}"

# ─────────────────────────────────────────────
#  SESIÓN
# ─────────────────────────────────────────────
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

# ─────────────────────────────────────────────
#  PANTALLA DE LOGIN
# ─────────────────────────────────────────────
if not st.session_state.autenticado:
    st.markdown("""
    <div class="login-card">
        <div class="login-icon">🏥</div>
        <div class="login-title">Gestión Retirada De Equipos</div>
        <div class="login-subtitle">Introduce la contraseña para acceder</div>
    </div>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("<br>", unsafe_allow_html=True)
        pwd = st.text_input("🔑 Contraseña", type="password", placeholder="Introduce tu contraseña")
        if st.button("Entrar", use_container_width=True):
            if pwd == PASSWORD:
                st.session_state.autenticado = True
                st.rerun()
            else:
                st.error("❌ Contraseña incorrecta. Inténtalo de nuevo.")
    st.stop()

# ─────────────────────────────────────────────
#  PANTALLA PRINCIPAL (USUARIO AUTENTICADO)
# ─────────────────────────────────────────────
st.markdown('<div class="main-title">🏥 Gestión Retirada De Equipos</div>', unsafe_allow_html=True)

# Botón de cerrar sesión
col_logout = st.columns([5, 1])[1]
with col_logout:
    if st.button("🚪 Salir"):
        st.session_state.autenticado = False
        st.rerun()

tab_retirada, tab_entrega = st.tabs(["📤 Retirada de Equipo", "📥 Entrega de Equipo"])

# ══════════════════════════════════════════════
#  TAB 1 — RETIRADA
# ══════════════════════════════════════════════
with tab_retirada:
    st.markdown('<div class="section-title">📤 Formulario de Retirada de Equipo</div>', unsafe_allow_html=True)

    with st.form("form_retirada", clear_on_submit=True):
        st.markdown("**👤 Datos del Enfermero/a que retira el equipo**")
        col1, col2 = st.columns(2)
        with col1:
            r_nombre_enfermero = st.text_input("Nombre completo del Enfermero/a *", placeholder="Nombre y apellidos")
        with col2:
            r_dni_enfermero = st.text_input("DNI del Enfermero/a *", placeholder="Ej: 12345678A")

        st.markdown("---")
        st.markdown("**🔧 Datos del Equipo**")
        r_equipo = st.text_input("Equipo que se retira *", placeholder="Nombre o descripción del equipo")
        r_lugar = st.text_input("Lugar de retirada *", placeholder="Unidad, sala o servicio")

        st.markdown("---")
        st.markdown("**👷 Datos del Celador/a que facilita el equipo**")
        col3, col4 = st.columns(2)
        with col3:
            r_nombre_celador = st.text_input("Nombre completo del Celador/a *", placeholder="Nombre y apellidos")
        with col4:
            r_dni_celador = st.text_input("DNI del Celador/a *", placeholder="Ej: 12345678B")

        st.markdown("---")
        st.markdown("**📅 Fecha de Retirada**")
        r_fecha = st.date_input("Fecha de retirada del equipo *", value=date.today(), format="DD/MM/YYYY")

        submitted_r = st.form_submit_button("💾 Guardar Retirada")

    if submitted_r:
        errores = []
        if not r_nombre_enfermero.strip():
            errores.append("El nombre del enfermero/a es obligatorio.")
        if not validar_dni(r_dni_enfermero):
            errores.append("DNI del enfermero/a no válido (formato: 8 dígitos + letra, ej: 12345678A).")
        if not r_equipo.strip():
            errores.append("El nombre del equipo es obligatorio.")
        if not r_lugar.strip():
            errores.append("El lugar de retirada es obligatorio.")
        if not r_nombre_celador.strip():
            errores.append("El nombre del celador/a es obligatorio.")
        if not validar_dni(r_dni_celador):
            errores.append("DNI del celador/a no válido (formato: 8 dígitos + letra, ej: 12345678B).")

        if errores:
            for e in errores:
                st.error(e)
        else:
            ws, err = get_worksheet("Retiradas")
            if err:
                st.error(err)
            else:
                asegurar_cabeceras(ws, HEADERS_RETIRADA)
                fila = [
                    str(date.today()),
                    r_nombre_enfermero.strip(),
                    r_dni_enfermero.strip().upper(),
                    r_equipo.strip(),
                    r_lugar.strip(),
                    r_nombre_celador.strip(),
                    r_dni_celador.strip().upper(),
                    r_fecha.strftime("%d/%m/%Y"),
                ]
                ok, msg = guardar_fila(ws, fila)
                if ok:
                    st.success(msg)
                    st.balloons()
                else:
                    st.error(msg)

# ══════════════════════════════════════════════
#  TAB 2 — ENTREGA
# ══════════════════════════════════════════════
with tab_entrega:
    st.markdown('<div class="section-title">📥 Formulario de Entrega de Equipo</div>', unsafe_allow_html=True)

    with st.form("form_entrega", clear_on_submit=True):
        st.markdown("**👤 Datos del Enfermero/a que entrega el equipo**")
        col1, col2 = st.columns(2)
        with col1:
            e_nombre_enfermero = st.text_input("Nombre completo del Enfermero/a *", placeholder="Nombre y apellidos", key="e_nombre_enf")
        with col2:
            e_dni_enfermero = st.text_input("DNI del Enfermero/a *", placeholder="Ej: 12345678A", key="e_dni_enf")

        st.markdown("---")
        st.markdown("**🔧 Datos del Equipo**")
        e_equipo = st.text_input("Equipo que se entrega *", placeholder="Nombre o descripción del equipo", key="e_equipo")
        e_lugar = st.text_input("Lugar de entrega *", placeholder="Unidad, sala o servicio", key="e_lugar")

        st.markdown("---")
        st.markdown("**👷 Datos del Celador/a que recibe el equipo**")
        col3, col4 = st.columns(2)
        with col3:
            e_nombre_celador = st.text_input("Nombre completo del Celador/a *", placeholder="Nombre y apellidos", key="e_nombre_cel")
        with col4:
            e_dni_celador = st.text_input("DNI del Celador/a *", placeholder="Ej: 12345678B", key="e_dni_cel")

        st.markdown("---")
        st.markdown("**📅 Fecha de Entrega**")
        e_fecha = st.date_input("Fecha de entrega del equipo *", value=date.today(), format="DD/MM/YYYY", key="e_fecha")

        submitted_e = st.form_submit_button("💾 Guardar Entrega")

    if submitted_e:
        errores = []
        if not e_nombre_enfermero.strip():
            errores.append("El nombre del enfermero/a es obligatorio.")
        if not validar_dni(e_dni_enfermero):
            errores.append("DNI del enfermero/a no válido (formato: 8 dígitos + letra, ej: 12345678A).")
        if not e_equipo.strip():
            errores.append("El nombre del equipo es obligatorio.")
        if not e_lugar.strip():
            errores.append("El lugar de entrega es obligatorio.")
        if not e_nombre_celador.strip():
            errores.append("El nombre del celador/a es obligatorio.")
        if not validar_dni(e_dni_celador):
            errores.append("DNI del celador/a no válido (formato: 8 dígitos + letra, ej: 12345678B).")

        if errores:
            for e in errores:
                st.error(e)
        else:
            ws, err = get_worksheet("Entregas")
            if err:
                st.error(err)
            else:
                asegurar_cabeceras(ws, HEADERS_ENTREGA)
                fila = [
                    str(date.today()),
                    e_nombre_enfermero.strip(),
                    e_dni_enfermero.strip().upper(),
                    e_equipo.strip(),
                    e_lugar.strip(),
                    e_nombre_celador.strip(),
                    e_dni_celador.strip().upper(),
                    e_fecha.strftime("%d/%m/%Y"),
                ]
                ok, msg = guardar_fila(ws, fila)
                if ok:
                    st.success(msg)
                    st.balloons()
                else:
                    st.error(msg)

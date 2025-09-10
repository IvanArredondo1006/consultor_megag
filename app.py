# app.py
# -*- coding: utf-8 -*-
import io
import os
import re
from datetime import datetime
from pathlib import Path
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Grupo MEGAG | Buscador NIT / CIIU", page_icon="🔎", layout="wide")

# -------------------------------------------------------------------
# BRANDING MEGAG
# -------------------------------------------------------------------
COLORS = {
    "blue":   "#2E3192", "cyan": "#00AEEF", "teal": "#00C3B6",
    "purple": "#662D91", "magenta": "#EC008C", "orange": "#F7941D",
    "lime":   "#8CC63E", "text": "#7a7f8c", "bg": "#f7f8fc",
    "card":   "#ffffff", "border": "#eef0f4",
}
PRIMARY, ACCENT = COLORS["blue"], COLORS["teal"]
GRADIENT = f"linear-gradient(90deg, {COLORS['blue']} 0%, {COLORS['cyan']} 35%, {COLORS['teal']} 100%)"

BRAND_CSS = f"""
<style>
:root {{
  --megag-primary: {PRIMARY};
  --megag-accent:  {ACCENT};
  --megag-bg:      {COLORS['bg']};
  --megag-card:    {COLORS['card']};
  --megag-border:  {COLORS['border']};
  --megag-text:    {COLORS['text']};
}}
.block-container {{ padding-top: 1.25rem; }}
.main {{ background: var(--megag-bg); }}
#MainMenu, footer {{ visibility: hidden; }}

.megag-header {{
  background: {GRADIENT};
  border-radius: 18px;
  padding: 18px 22px;
  color: white !important;
  margin: 8px 0 18px 0;
  box-shadow: 0 10px 26px rgba(0,0,0,0.08);
}}
.megag-title  {{ font-weight: 800; font-size: 1.55rem; margin: 0; line-height: 1.2; }}
.megag-sub    {{ margin-top: 6px; opacity: 0.98; font-size: 0.96rem; }}

.megag-card {{
  background: var(--megag-card);
  border: 1px solid {COLORS['border']};
  border-radius: 14px;
  padding: 16px 18px;
  box-shadow: 0 6px 18px rgba(0,0,0,0.05);
}}

.stTextInput > div > div > input {{
  border-radius: 12px !important;
  border: 1px solid #dfe3eb !important;
}}
.stButton > button {{
  background: var(--megag-primary) !important;
  color: #fff !important;
  border-radius: 12px !important;
  border: 0 !important;
  padding: 0.6rem 1rem !important;
  font-weight: 700 !important;
}}
.stButton > button:hover {{
  background: var(--megag-accent) !important;
  transform: translateY(-1px);
}}

.stTabs [data-baseweb="tab-list"] {{ gap: 8px; }}
.stTabs [data-baseweb="tab"] {{
  background-color: #ffffff;
  border-radius: 12px 12px 0 0;
  padding: 10px 14px;
  border: 1px solid {COLORS['border']};
}}
.stTabs [aria-selected="true"] {{
  background: #ffffff;
  border-bottom: 3px solid {PRIMARY};
  color: {PRIMARY} !important;
  font-weight: 800;
}}
.dataframe th {{ background: #fbfcfe; }}
</style>
"""
st.markdown(BRAND_CSS, unsafe_allow_html=True)

# -------------------------------------------------------------------
# RUTAS RELATIVAS (dentro del repo)
# -------------------------------------------------------------------
BASE_DIR   = Path(__file__).resolve().parent
DATA_DIR   = BASE_DIR / "data"
ASSETS_DIR = BASE_DIR / "assets"

LOGO_PATH  = ASSETS_DIR / "logo Megag.png"

# Bases fijas
NIT_PATH   = DATA_DIR / "Base aplicabilidad , bancoldex , findeter , finagro.xlsx"
NIT_SHEET  = "Hoja1"
NIT_COL    = "NIT"

CIIU_PATH  = DATA_DIR / "CLASIFICACION FINAGRO CODIGO CIIU BASE LIMPIA.xlsx"
CIIU_SHEET = "BASE"
CIIU_COL   = "CODIGO"

# Encuesta (PLANTILLA y RESPUESTAS en el MISMO archivo)
SURVEY_FILE           = DATA_DIR / "ENCUENTA - AGROFUTURO (1).xlsx"   # plantilla actualizada
SURVEY_SHEET_TEMPLATE = None   # None = primera hoja de la plantilla
SURVEY_SHEET_RESP     = "Respuestas"

# -------------------------------------------------------------------
# Utilidades
# -------------------------------------------------------------------
def normalizar_nit(texto: str) -> str:
    if pd.isna(texto):
        return ""
    return re.sub(r"\D+", "", str(texto)).strip()

@st.cache_data(show_spinner=False)
def leer_excel_fijo(path: Path, sheet: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet)
    if isinstance(df, dict):  # por si sheet=None y devuelve dict
        df = list(df.values())[0]
    return df

def df_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Resultados") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet_name)
    buf.seek(0)
    return buf.read()

def load_survey_template(path: Path, sheet: str | None = None) -> tuple[list[str], dict]:
    """
    Lee la plantilla de encuesta.
    - Encabezado => pregunta.
    - Celdas no vacías debajo => opciones de lista (selectbox).
    Devuelve (columns, options_map).
    """
    xls = pd.ExcelFile(path)
    use_sheet = sheet or xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=use_sheet, header=0)

    columns = [str(c).strip() for c in df.columns]
    options_map: dict[str, list[str]] = {}

    for c in df.columns:
        col = df[c]
        # toma todas las filas no vacías como opciones
        opts_raw = [str(v).strip() for v in col.dropna().astype(str).tolist()]
        opts = [o for o in opts_raw if o and o.lower() != "nan"]
        # únicos conservando orden
        seen = set()
        opts_unique = [o for o in opts if not (o in seen or seen.add(o))]
        options_map[str(c).strip()] = opts_unique

    return columns, options_map

def append_response_same_file(path: Path, sheet_resp: str, columns: list[str], row: dict):
    """
    Agrega una fila a la hoja 'sheet_resp' dentro del MISMO Excel de la plantilla.
    Si no existe la hoja, la crea con los encabezados = columns.
    Conserva las demás hojas.
    """
    try:
        book = pd.read_excel(path, sheet_name=None)
    except FileNotFoundError:
        book = {}

    df_resp = book.get(sheet_resp, pd.DataFrame(columns=columns))
    aligned = {col: row.get(col, "") for col in columns}
    df_resp = pd.concat([df_resp, pd.DataFrame([aligned])], ignore_index=True)
    book[sheet_resp] = df_resp

    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        for name, d in book.items():
            d.to_excel(w, index=False, sheet_name=name)

def build_single_response_xlsx_bytes(columns: list[str], row: dict, sheet: str = "Respuestas") -> bytes:
    df = pd.DataFrame([{col: row.get(col, "") for col in columns}])
    return df_to_xlsx_bytes(df, sheet_name=sheet)

def save_callback(path_str: str, sheet_resp: str):
    cols = st.session_state.get("__enc_cols", [])
    row  = st.session_state.get("__enc_row", {})
    if cols and row:
        try:
            append_response_same_file(Path(path_str), sheet_resp, cols, row)
            st.session_state["__enc_saved_ok"] = True
        except Exception as e:
            st.session_state["__enc_saved_ok"] = False
            st.session_state["__enc_error"] = str(e)

# -------------------------------------------------------------------
# Header con logo + título
# -------------------------------------------------------------------
col_logo, col_title = st.columns([1, 5])
with col_logo:
    try:
        st.image(LOGO_PATH, width=120)
    except Exception:
        st.write("")
with col_title:
    st.markdown(
        """
        <div class="megag-header">
            <div class="megag-title">Grupo MEGAG — Buscador NIT / CIIU</div>
            <div class="megag-sub">Consultas consolidadas sobre NIT y códigos CIIU con bases internas fijas.</div>
        </div>
        """,
        unsafe_allow_html=True
    )

# -------------------------------------------------------------------
# Cargar bases
# -------------------------------------------------------------------
try:
    DF_NIT = leer_excel_fijo(NIT_PATH, NIT_SHEET)
except Exception as e:
    DF_NIT = None
    st.error(f"Error al cargar la BD NIT: {e}")

try:
    DF_CIIU = leer_excel_fijo(CIIU_PATH, CIIU_SHEET)
except Exception as e:
    DF_CIIU = None
    st.error(f"Error al cargar la BD CIIU: {e}")

# -------------------------------------------------------------------
# UI
# -------------------------------------------------------------------
tabs = st.tabs(["🔢 Buscar por NIT", "🏷️ Buscar por CIIU"])

# ========= ESTADO PARA NIT =========
if "nit_search_done" not in st.session_state:
    st.session_state["nit_search_done"] = False
if "nit_found" not in st.session_state:
    st.session_state["nit_found"] = False
if "nit_obj" not in st.session_state:
    st.session_state["nit_obj"] = ""
if "nit_result" not in st.session_state:
    st.session_state["nit_result"] = pd.DataFrame()
if "survey_cols_cache" not in st.session_state:
    st.session_state["survey_cols_cache"] = None
if "survey_opts_cache" not in st.session_state:
    st.session_state["survey_opts_cache"] = None

# ---------------------------
# TAB NIT
# ---------------------------
with tabs[0]:
    st.markdown('<div class="megag-card">', unsafe_allow_html=True)
    st.markdown("### 🔢 Búsqueda por NIT (exacta)")
    st.caption("Ingresa el NIT sin importar puntos/guiones. Se normaliza a solo dígitos.")

    if DF_NIT is None:
        st.warning("No fue posible cargar la base por NIT.")
    else:
        valor_nit_in = st.text_input("NIT a buscar", placeholder="Ej: 901400111", key="nit_input")

        col_b1, col_b2 = st.columns([1,1])
        with col_b1:
            buscar_clicked = st.button("Buscar en BD NIT", type="primary", key="btn_nit")
        with col_b2:
            if st.button("🔄 Nueva búsqueda", key="btn_reset_nit"):
                st.session_state["nit_search_done"] = False
                st.session_state["nit_found"] = False
                st.session_state["nit_obj"] = ""
                st.session_state["nit_result"] = pd.DataFrame()
                st.session_state["__enc_cols"] = []
                st.session_state["__enc_row"] = {}
                st.session_state["__enc_saved_ok"] = False
                st.session_state["__enc_error"] = ""
                st.rerun()

        # Si se hace clic en Buscar, calculamos y guardamos en estado
        if buscar_clicked:
            if NIT_COL not in DF_NIT.columns:
                st.error(f"La columna '{NIT_COL}' no existe en la base por NIT.")
            else:
                nit_obj = normalizar_nit(valor_nit_in)
                tmp = DF_NIT.copy()
                tmp["_NIT_NORM"] = tmp[NIT_COL].astype(str).map(normalizar_nit)
                res = tmp[tmp["_NIT_NORM"] == nit_obj].drop(columns=["_NIT_NORM"], errors="ignore")

                st.session_state["nit_search_done"] = True
                st.session_state["nit_found"] = (len(res) > 0)
                st.session_state["nit_obj"] = nit_obj
                st.session_state["nit_result"] = res

                # cachear plantilla encuesta al primer uso
                if not st.session_state["nit_found"]:
                    try:
                        cols, opts = load_survey_template(SURVEY_FILE, SURVEY_SHEET_TEMPLATE)
                    except Exception as e:
                        st.error(f"No se pudo leer la plantilla de encuesta: {e}")
                        cols, opts = [], {}
                    st.session_state["survey_cols_cache"] = cols
                    st.session_state["survey_opts_cache"] = opts

        # Render en función del estado (¡no dependemos del estado del botón!)
        if st.session_state["nit_search_done"]:
            st.markdown(f"**Coincidencias:** {len(st.session_state['nit_result'])}")
            if st.session_state["nit_found"]:
                st.dataframe(st.session_state["nit_result"], use_container_width=True)
                st.download_button(
                    "⬇️ Descargar resultados (XLSX)",
                    data=df_to_xlsx_bytes(st.session_state["nit_result"]),
                    file_name=f"resultados_NIT_{st.session_state['nit_obj'] or 'busqueda'}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_nit",
                )
            else:
                st.warning("No se encontraron resultados en la base por NIT.")
                survey_cols = st.session_state["survey_cols_cache"] or []
                survey_options = st.session_state["survey_opts_cache"] or {}

                if survey_cols:
                    st.markdown("#### 📝 Registrar datos (se guardarán en la hoja **Respuestas** del mismo Excel y se descargará el XLSX)")

                    respuestas: dict[str, str] = {}
                    for idx, q in enumerate(survey_cols):
                        q_key = f"enc_{idx}"
                        opciones = survey_options.get(q, []) or []

                        default_val = st.session_state["nit_obj"] if re.search(r"(nit|c[eé]dula)", q, re.I) else ""

                        if len(opciones) > 0:
                            sel = st.selectbox(q, [""] + opciones, index=0, key=q_key)
                            respuestas[q] = sel
                        else:
                            if len(q) > 70 or "¿" in q or "Descripción" in q or "Observaciones" in q:
                                respuestas[q] = st.text_area(q, value=default_val, key=q_key, height=80)
                            else:
                                respuestas[q] = st.text_input(q, value=default_val, key=q_key)

                    # Validación mínima (NIT/Cédula y Nombre)
                    faltantes = []
                    for pattern in [r"(nit|c[eé]dula)", r"(nombre)"]:
                        candidatos = [c for c in survey_cols if re.search(pattern, c, re.I)]
                        for c in candidatos:
                            if not str(respuestas.get(c, "")).strip():
                                faltantes.append(c)

                    # Guardar en session_state para el callback
                    st.session_state["__enc_cols"] = survey_cols
                    st.session_state["__enc_row"]  = respuestas

                    # Bytes para descargar SOLO esta respuesta
                    file_bytes = build_single_response_xlsx_bytes(survey_cols, respuestas, sheet=SURVEY_SHEET_RESP)
                    file_name  = f"encuesta_{st.session_state['nit_obj'] or 'sin_nit'}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

                    st.download_button(
                        "💾 Guardar y descargar encuesta (XLSX)",
                        data=file_bytes,
                        file_name=file_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_save_and_download",
                        disabled=bool(faltantes),
                        on_click=save_callback,
                        args=(str(SURVEY_FILE), SURVEY_SHEET_RESP),
                        help=("Se requiere completar: " + ", ".join(faltantes)) if faltantes else None,
                        use_container_width=True
                    )

                    if "__enc_saved_ok" in st.session_state:
                        if st.session_state["__enc_saved_ok"]:
                            st.success(f"✅ Respuesta guardada en: {SURVEY_FILE} (hoja '{SURVEY_SHEET_RESP}')")
                        else:
                            st.error("❌ No se pudo guardar en el Excel maestro: " + st.session_state.get("__enc_error", ""))

    st.markdown("</div>", unsafe_allow_html=True)

# ---------------------------
# TAB CIIU
# ---------------------------
with tabs[1]:
    st.markdown('<div class="megag-card">', unsafe_allow_html=True)
    st.markdown("### 🏷️ Búsqueda por CIIU (exacta)")
    st.caption("Comparación exacta contra la columna **CODIGO** de la base CIIU.")

    if DF_CIIU is None:
        st.warning("No fue posible cargar la base por CIIU.")
    else:
        valor_ciiu = st.text_input("CIIU a buscar", placeholder="Ej: 1071 o 0113", key="ciiu_input")
        if st.button("Buscar en BD CIIU", type="primary", key="btn_ciiu"):
            if CIIU_COL not in DF_CIIU.columns:
                st.error(f"La columna '{CIIU_COL}' no existe en la base por CIIU.")
            else:
                codigo = str(valor_ciiu).strip()
                res = DF_CIIU[DF_CIIU[CIIU_COL].astype(str).str.strip() == codigo]
                st.markdown(f"**Coincidencias:** {len(res)}")
                if res.empty:
                    st.warning("No se encontraron resultados.")
                else:
                    st.dataframe(res, use_container_width=True)
                    st.download_button(
                        "⬇️ Descargar resultados (XLSX)",
                        data=df_to_xlsx_bytes(res),
                        file_name=f"resultados_CIIU_{codigo or 'busqueda'}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_ciiu",
                    )
    st.markdown("</div>", unsafe_allow_html=True)

# -------------------------------------------------------------------
# Footer
# -------------------------------------------------------------------
st.markdown(
    f"""
    <div style="text-align:center; margin-top:18px; color:{COLORS['text']};">
        © Grupo MEGAG · Herramienta interna
    </div>
    """,
    unsafe_allow_html=True
)

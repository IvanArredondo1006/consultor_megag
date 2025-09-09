# app.py
# -*- coding: utf-8 -*-
import io
import os
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from pathlib import Path

st.set_page_config(page_title="Grupo MEGAG | Buscador NIT / CIIU", page_icon="🔎", layout="wide")

# -------------------------------------------------------------------
# BRANDING MEGAG (paleta desde el logo)
# -------------------------------------------------------------------

COLORS = {
    "blue":   "#2E3192",
    "cyan":   "#00AEEF",
    "teal":   "#00C3B6",
    "purple": "#662D91",
    "magenta":"#EC008C",
    "orange": "#F7941D",
    "lime":   "#8CC63E",
    "text":   "#7a7f8c",
    "bg":     "#f7f8fc",
    "card":   "#ffffff",
    "border": "#eef0f4",
}

PRIMARY   = COLORS["blue"]
ACCENT    = COLORS["teal"]
GRADIENT  = f"linear-gradient(90deg, {COLORS['blue']} 0%, {COLORS['cyan']} 35%, {COLORS['teal']} 100%)"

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
  border: 1px solid var(--megag-border);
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
  border: 1px solid var(--megag-border);
}}
.stTabs [aria-selected="true"] {{
  background: #ffffff;
  border-bottom: 3px solid var(--megag-primary);
  color: var(--megag-primary) !important;
  font-weight: 800;
}}

.dataframe th {{ background: #fbfcfe; }}
</style>
"""
st.markdown(BRAND_CSS, unsafe_allow_html=True)

# -------------------------------------------------------------------
# BASES FIJAS
# -------------------------------------------------------------------
BASE_DIR   = Path(__file__).resolve().parent
DATA_DIR   = BASE_DIR / "data"
ASSETS_DIR = BASE_DIR / "assets"

# Archivos dentro del repo
LOGO_PATH  = ASSETS_DIR / "logo Megag.png"

NIT_PATH   = DATA_DIR / "Base aplicabilidad , bancoldex , findeter , finagro.xlsx"
NIT_SHEET  = "Hoja1"
NIT_COL    = "NIT"

CIIU_PATH  = DATA_DIR / "CLASIFICACION FINAGRO CODIGO CIIU BASE LIMPIA.xlsx"
CIIU_SHEET = "BASE"
CIIU_COL   = "CODIGO"

# Donde se guardan TODAS las respuestas de la encuesta (un solo Excel)
SURVEY_PATH  = DATA_DIR / "encuesta_respuestas.xlsx"
SURVEY_SHEET = "Hoja1"  # mantiene el mismo nombre de hoja

# Columnas exactas tomadas de la plantilla (Hoja1 sin filas)
SURVEY_COLUMNS = [
    "Cédula / NIT",
    "Nombre completo",
    "Correo electrónico",
    "Teléfono",
    "CIIU - Opción 1",
    "Actividad productiva (descripción de la actividad principal) - Opción 2",
    "Origen de la materia prima (si aplica)",
    "Ciudad / Municipio donde se realiza la actividad",
    "Departamento",
    "Dirección / Vereda",
    "Número de hectáreas (si aplica)",
    "Número de animales (si aplica)",
    "Ingresos promedio anuales (solo para entrevistados no primarios)",
    "¿Ha necesitado financiación en algún momento? (Sí / No)",
    "¿Ha tenido crédito con línea Finagro? (Sí / No)",
    "Dificultades o retos enfrentados o encontrados en relación con el crédito Finagro",
    "Otros retos (si aplica)",
    "Experiencia con otros créditos o financiamientos\n(Sí / No)",
    "Cliente Bancolombia\n(Sí / No)",
    "Sucursal (si aplica)",
    "¿Requiere recursos y para qué?",
]

# -------------------------------------------------------------------
# Utilidades
# -------------------------------------------------------------------
def normalizar_nit(texto: str) -> str:
    if pd.isna(texto):
        return ""
    return re.sub(r"\D+", "", str(texto)).strip()

@st.cache_data(show_spinner=False)
def leer_excel_fijo(path: str, sheet: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet)
    if isinstance(df, dict):
        df = list(df.values())[0]
    return df

def df_to_xlsx_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Resultados")
    buf.seek(0)
    return buf.read()

def ensure_parent_dir(path: str):
    parent = os.path.dirname(path)
    if parent and not os.path.exists(parent):
        os.makedirs(parent, exist_ok=True)

def ensure_survey_file(path: str, sheet: str, columns: list):
    """Si no existe el Excel de encuestas, lo crea con encabezados; si existe, no lo toca."""
    ensure_parent_dir(path)
    if not os.path.exists(path):
        df_init = pd.DataFrame(columns=columns)
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            df_init.to_excel(w, index=False, sheet_name=sheet)

def append_survey_row(path: str, sheet: str, columns: list, row_dict: dict):
    """Agrega una fila alineando al esquema de columnas (crea el archivo si no existe)."""
    ensure_survey_file(path, sheet, columns)
    try:
        df_exist = pd.read_excel(path, sheet_name=sheet)
    except Exception:
        df_exist = pd.DataFrame(columns=columns)

    # Alinear a columnas y mantener orden
    row_series = {col: row_dict.get(col, "") for col in columns}
    df_final = pd.concat([df_exist, pd.DataFrame([row_series])], ignore_index=True)

    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df_final.to_excel(w, index=False, sheet_name=sheet)

# -------------------------------------------------------------------
# Header con logo + título (logo nítido con ancho fijo)
# -------------------------------------------------------------------
col_logo, col_title = st.columns([1, 5])
with col_logo:
    try:
        st.image(LOGO_PATH, width=120)  # ancho fijo => nítido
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

# --- Tab NIT ---
with tabs[0]:
    st.markdown('<div class="megag-card">', unsafe_allow_html=True)
    st.markdown("### 🔢 Búsqueda por NIT (exacta)")
    st.caption("Ingresa el NIT sin importar puntos/guiones. Se normaliza a solo dígitos.")

    if DF_NIT is None:
        st.warning("No fue posible cargar la base por NIT.")
    else:
        valor_nit_in = st.text_input("NIT a buscar", placeholder="Ej: 901400111", key="nit_input")
        if st.button("Buscar en BD NIT", type="primary", key="btn_nit"):
            if NIT_COL not in DF_NIT.columns:
                st.error(f"La columna '{NIT_COL}' no existe en la base por NIT.")
            else:
                nit_objetivo = normalizar_nit(valor_nit_in)
                tmp = DF_NIT.copy()
                tmp["_NIT_NORM"] = tmp[NIT_COL].astype(str).map(normalizar_nit)
                res = tmp[tmp["_NIT_NORM"] == nit_objetivo].drop(columns=["_NIT_NORM"], errors="ignore")

                st.markdown(f"**Coincidencias:** {len(res)}")
                if res.empty:
                    st.warning("No se encontraron resultados en la base por NIT.")
                    # ---------- ENCUESTA (según plantilla) ----------
                    st.markdown("#### 📝 Registrar datos (se guardarán en el Excel maestro)")
                    with st.form("form_nit_no_encontrado", clear_on_submit=True):
                        colA, colB = st.columns(2)
                        # Lado A
                        with colA:
                            cedula_nit = st.text_input("Cédula / NIT *", value=nit_objetivo)
                            nombre = st.text_input("Nombre completo *")
                            correo = st.text_input("Correo electrónico")
                            telefono = st.text_input("Teléfono")
                            ciiu1 = st.text_input("CIIU - Opción 1")
                            actividad = st.text_input("Actividad productiva (descripción de la actividad principal) - Opción 2")
                            origen_mp = st.text_input("Origen de la materia prima (si aplica)")
                            ciudad = st.text_input("Ciudad / Municipio donde se realiza la actividad")
                            dpto = st.text_input("Departamento")
                            direccion = st.text_input("Dirección / Vereda")
                        # Lado B
                        with colB:
                            hectareas = st.number_input("Número de hectáreas (si aplica)", min_value=0.0, step=1.0, format="%.2f")
                            animales  = st.number_input("Número de animales (si aplica)", min_value=0, step=1)
                            ingresos  = st.number_input("Ingresos promedio anuales (solo para entrevistados no primarios)", min_value=0.0, step=100000.0, format="%.0f")
                            neces_fin = st.radio("¿Ha necesitado financiación en algún momento? (Sí / No)", ["", "Sí", "No"], index=0, horizontal=True)
                            credito_f = st.radio("¿Ha tenido crédito con línea Finagro? (Sí / No)", ["", "Sí", "No"], index=0, horizontal=True)
                            dif_cred  = st.text_area("Dificultades o retos enfrentados o encontrados en relación con el crédito Finagro")
                            otros_ret = st.text_area("Otros retos (si aplica)")
                            exp_otros = st.radio("Experiencia con otros créditos o financiamientos\n(Sí / No)", ["", "Sí", "No"], index=0, horizontal=True)
                            cliente_bl = st.radio("Cliente Bancolombia\n(Sí / No)", ["", "Sí", "No"], index=0, horizontal=True)
                            sucursal = st.text_input("Sucursal (si aplica)")
                            requiere = st.text_area("¿Requiere recursos y para qué?")

                        enviar = st.form_submit_button("Guardar en Excel maestro")
                        if enviar:
                            if not cedula_nit.strip() or not nombre.strip():
                                st.error("Por favor diligencia al menos **Cédula / NIT** y **Nombre completo**.")
                            else:
                                # Armar fila EXACTA a la plantilla
                                row = {
                                    "Cédula / NIT": cedula_nit.strip(),
                                    "Nombre completo": nombre.strip(),
                                    "Correo electrónico": correo.strip(),
                                    "Teléfono": telefono.strip(),
                                    "CIIU - Opción 1": ciiu1.strip(),
                                    "Actividad productiva (descripción de la actividad principal) - Opción 2": actividad.strip(),
                                    "Origen de la materia prima (si aplica)": origen_mp.strip(),
                                    "Ciudad / Municipio donde se realiza la actividad": ciudad.strip(),
                                    "Departamento": dpto.strip(),
                                    "Dirección / Vereda": direccion.strip(),
                                    "Número de hectáreas (si aplica)": hectareas,
                                    "Número de animales (si aplica)": animales,
                                    "Ingresos promedio anuales (solo para entrevistados no primarios)": ingresos,
                                    "¿Ha necesitado financiación en algún momento? (Sí / No)": neces_fin,
                                    "¿Ha tenido crédito con línea Finagro? (Sí / No)": credito_f,
                                    "Dificultades o retos enfrentados o encontrados en relación con el crédito Finagro": dif_cred.strip(),
                                    "Otros retos (si aplica)": otros_ret.strip(),
                                    "Experiencia con otros créditos o financiamientos\n(Sí / No)": exp_otros,
                                    "Cliente Bancolombia\n(Sí / No)": cliente_bl,
                                    "Sucursal (si aplica)": sucursal.strip(),
                                    "¿Requiere recursos y para qué?": requiere.strip(),
                                }
                                try:
                                    append_survey_row(SURVEY_PATH, SURVEY_SHEET, SURVEY_COLUMNS, row)
                                    st.success(f"✅ Respuesta guardada en: {SURVEY_PATH}")
                                except Exception as e:
                                    st.error(f"❌ No se pudo guardar la respuesta: {e}")
                    # ------------------------------------------------
                else:
                    st.dataframe(res, use_container_width=True)
                    st.download_button(
                        "⬇️ Descargar resultados (XLSX)",
                        data=df_to_xlsx_bytes(res),
                        file_name=f"resultados_NIT_{nit_objetivo or 'busqueda'}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_nit",
                    )
    st.markdown("</div>", unsafe_allow_html=True)

# --- Tab CIIU ---
with tabs[1]:
    st.markdown('<div class="megag-card">', unsafe_allow_html=True)
    st.markdown("### 🏷️ Búsqueda por CIIU (exacta)")
    st.caption("Comparación exacta contra la columna **CODIGO** de la base CIIU.")

    try:
        DF_CIIU  # noqa: F823
    except NameError:
        DF_CIIU = None

    if DF_CIIU is None:
        st.warning("No fue posible cargar la base por CIIU.")
    else:
        valor_ciiu = st.text_input("CIIU a buscar", placeholder="Ej: 1071 o 0113", key="ciiu_input")
        if st.button("Buscar en BD CIIU", type="primary", key="btn_ciiu"):
            if CIIU_COL not in DF_CIIU.columns:
                st.error(f"La columna '{CIIU_COL}' no existe en la base por CIIU.")
            else:
                codigo_objetivo = str(valor_ciiu).strip()
                res = DF_CIIU[DF_CIIU[CIIU_COL].astype(str).str.strip() == codigo_objetivo]

                st.markdown(f"**Coincidencias:** {len(res)}")
                if res.empty:
                    st.warning("No se encontraron resultados.")
                else:
                    st.dataframe(res, use_container_width=True)
                    st.download_button(
                        "⬇️ Descargar resultados (XLSX)",
                        data=df_to_xlsx_bytes(res),
                        file_name=f"resultados_CIIU_{codigo_objetivo or 'busqueda'}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_ciiu",
                    )
    st.markdown("</div>", unsafe_allow_html=True)

# Footer
st.markdown(
    f"""
    <div style="text-align:center; margin-top:18px; color:{COLORS['text']};">
        © Grupo MEGAG · Herramienta interna
    </div>
    """,
    unsafe_allow_html=True
)

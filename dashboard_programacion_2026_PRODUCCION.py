"""
Dashboard Interactivo de Visualización de Programación 2026
Versión Streamlit - PRODUCCIÓN
Optimizado para Streamlit Cloud
Autor: IST - Equipo de Especialidades Técnicas
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import duckdb
import re
import io

# Configuración de página
st.set_page_config(
    page_title="Dashboard Programación HO IST 2026",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS personalizado
st.markdown("""
    <style>
    .main {background-color: #F8F9FA;}
    h1 {color: #2E86AB;}
    .stMetric {background-color: white; padding: 10px; border-radius: 5px;}
    .detalle-section {
        background-color: #f0f7fb;
        padding: 15px;
        border-radius: 8px;
        margin-top: 20px;
    }
    </style>
""", unsafe_allow_html=True)

# ============================================================================
# SISTEMA DE AUTENTICACIÓN
# ============================================================================

def check_password():
    """Retorna True si el usuario ingresó las credenciales correctas."""

    def password_entered():
        """Revisa si las credenciales son correctas."""
        if (
            st.session_state["username"] == st.secrets["credentials"]["username"]
            and st.session_state["password"] == st.secrets["credentials"]["password"]
        ):
            st.session_state["password_correct"] = True
            del st.session_state["password"]  # Eliminar contraseña de session_state
            del st.session_state["username"]
        else:
            st.session_state["password_correct"] = False

    if st.session_state.get("password_correct", False):
        return True

    # Página de login con estilo premium
    st.markdown("""
        <style>
        .login-container {
            max-width: 450px;
            margin: 50px auto;
            padding: 40px;
            background-color: white;
            border-radius: 20px;
            box-shadow: 0 15px 35px rgba(0,0,0,0.1);
            border: 1px solid #E0E0E0;
        }
        .login-header {
            text-align: center;
            margin-bottom: 30px;
        }
        .login-title {
            color: #2E86AB;
            font-size: 24px;
            font-weight: bold;
            margin-top: 10px;
        }
        </style>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown('<div class="login-container">', unsafe_allow_html=True)
        st.markdown('<div class="login-header">', unsafe_allow_html=True)
        st.markdown('<h1>📊</h1>', unsafe_allow_html=True)
        st.markdown('<div class="login-title">Acceso Programación HO 2026</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        
        st.text_input("Usuario", key="username", placeholder="Ingrese su RUT/ID")
        st.text_input("Contraseña", type="password", key="password", placeholder="••••••••")
        
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🚀 Ingresar al Dashboard", use_container_width=True, on_click=password_entered):
            pass # on_click maneja la lógica

        if "password_correct" in st.session_state and not st.session_state["password_correct"]:
            st.error("❌ Credenciales incorrectas. Intente nuevamente.")
        
        st.markdown('<div style="text-align: center; margin-top: 20px; color: #888; font-size: 12px;">© 2026 IST - Especialidades Técnicas</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
    
    return False

# Solo continuar si está autenticado
if not check_password():
    st.stop()

def construir_url_exportacion(url_sheet):
    """Construye la URL de exportación CSV a partir de la URL de Google Sheets"""
    # Extraer spreadsheet ID
    match_id = re.search(r'/d/([a-zA-Z0-9_-]+)', url_sheet)
    if not match_id:
        st.error("❌ No se pudo extraer el ID del spreadsheet de la URL configurada en secrets.toml")
        st.stop()
    spreadsheet_id = match_id.group(1)

    # Extraer gid (ID de pestaña)
    match_gid = re.search(r'gid=(\d+)', url_sheet)
    gid = match_gid.group(1) if match_gid else '0'

    return f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=csv&gid={gid}"

# ============================================================================
# FUNCIONES DE CARGA Y PROCESAMIENTO
# ============================================================================

def normalizar_columnas(df):
    """
    Normaliza nombres de columnas del CSV de Google Sheets para que coincidan
    con los nombres esperados por el código (con tildes y caracteres especiales).
    Google Sheets exporta CSV sin tildes en los encabezados.
    """
    mapeo_columnas = {
        'Identificador unico (ID) centro de trabajo (CT)': 'Identificador único (ID) centro de trabajo (CT)',
        'Fecha de Evaluacion Cualitativa 2026': 'Fecha de Evaluación Cualitativa 2026',
        'Fecha de Evaluacion Cuantitativa 2026': 'Fecha de Evaluación Cuantitativa 2026',
        'Fecha de ultima Evaluacion Cualitativa': 'Fecha de última Evaluación Cualitativa',
        'Fecha de ultima Evaluacion Cuantitativa': 'Fecha de última Evaluación Cuantitativa',
        'Fecha de ultima Evaluacion Vigilancia de Salud': 'Fecha de última Evaluación Vigilancia de Salud',
        'Motivo de programacion': 'Motivo de programación',
        'Origen de Inclusion': 'Origen de Inclusión',
        'N de Trabajadores(as) CT': 'N° de Trabajadores(as) CT',
        'N trabajadores que deben ingresar a Vigilancia de Salud Hombres': 'N° trabajadores que deben ingresar a Vigilancia de Salud Hombres',
        'N trabajadores que deben ingresar a Vigilancia de Salud Mujeres': 'N° trabajadores que deben ingresar a Vigilancia de Salud Mujeres',
        'N trabajadores en Vigilancia de Salud Hombres': 'N° trabajadores en Vigilancia de Salud Hombres',
        'N trabajadores en Vigilancia de Salud Mujeres': 'N° trabajadores en Vigilancia de Salud Mujeres',
    }
    df = df.rename(columns=mapeo_columnas)
    return df

# Vocabulario de "centro de trabajo vigente" en la columna 'Vigente CT'.
# El maestro de adherentes informa 'Si' / 'No'; se aceptan variantes por si la
# fuente cambia de vocabulario (Activa, S, etc.).
CT_VIGENTE_VALORES = {'SI', 'SÍ', 'S', 'ACTIVA', 'ACTIVO', 'VIGENTE'}


def es_ct_vigente(serie):
    """Máscara booleana de centros de trabajo vigentes, tolerante al vocabulario."""
    return serie.astype(str).str.strip().str.upper().isin(CT_VIGENTE_VALORES)


def parsear_fecha_flexible(serie):
    """
    Parsea una serie de fechas que puede tener formatos mixtos, priorizando convención chilena:
    - DD-MM-YYYY (formato Excel original)
    - DD/MM/YYYY (formato común nacional / Google Sheets export)
    - YYYY-MM-DD (formato ISO)
    """
    # 1. Intentar formato DD-MM-YYYY primero
    resultado = pd.to_datetime(serie, format='%d-%m-%Y', errors='coerce')

    # ISO aparte y antes de dayfirst: con dayfirst=True pandas lee '2026-10-01' como
    # 10 de enero y deja vacía '2026-06-15' (mes 15).
    mascara_iso = resultado.isna() & serie.astype(str).str.match(r'^\d{4}-\d{2}-\d{2}')
    if mascara_iso.any():
        resultado[mascara_iso] = pd.to_datetime(serie[mascara_iso].astype(str).str[:10], format='%Y-%m-%d', errors='coerce')

    # 2. Intentar formato DD/MM/YYYY o DD/MM/YY (Nacional)
    mascara_nulos = resultado.isna() & serie.notna() & (serie.astype(str).str.strip() != '')
    if mascara_nulos.any():
        resultado[mascara_nulos] = pd.to_datetime(serie[mascara_nulos], dayfirst=True, errors='coerce')

    return resultado

@st.cache_data(ttl=300)
def cargar_datos():
    """Carga datos desde Google Sheets y los procesa con DuckDB en memoria"""

    try:
        # Leer URL desde secrets
        url_sheet = st.secrets["gsheets"]["url"]
        export_url = construir_url_exportacion(url_sheet)

        # Descargar CSV desde Google Sheets
        df_2026 = pd.read_csv(export_url)

        # Normalizar nombres de columnas (CSV no tiene tildes)
        df_2026 = normalizar_columnas(df_2026)

        # Cargar en DuckDB en memoria para mayor velocidad
        con = duckdb.connect(':memory:')
        con.register('programacion_raw', df_2026)

        # Usar DuckDB para la consulta inicial (aprovecha optimización columnar)
        df_2026 = con.execute("SELECT * FROM programacion_raw").fetchdf()
        con.close()

        # Convertir fechas con parser flexible (maneja formatos mixtos del CSV)
        df_2026['Fecha de Evaluación Cualitativa 2026'] = parsear_fecha_flexible(
            df_2026['Fecha de Evaluación Cualitativa 2026']
        )
        df_2026['Fecha de Evaluación Cuantitativa 2026'] = parsear_fecha_flexible(
            df_2026['Fecha de Evaluación Cuantitativa 2026']
        )

        return df_2026

    except KeyError:
        st.error("❌ No se encontró la URL de Google Sheets en secrets.toml")
        st.info("Configura el archivo `.streamlit/secrets.toml` con la sección [gsheets] y la clave `url`.")
        st.stop()
    except Exception as e:
        st.error(f"❌ Error al cargar datos desde Google Sheets: {str(e)}")
        st.stop()


def normalizar_columnas_seguimiento(df):
    """Normaliza columnas del CSV seguimiento (Google Sheets quita las tildes)."""
    mapeo = {
        'Identificador unico (ID) centro de trabajo (CT)': 'Identificador único (ID) centro de trabajo (CT)',
        'Fecha de Evaluacion Cualitativa 2026': 'Fecha de Evaluación Cualitativa 2026',
        'Fecha de Evaluacion Cuantitativa 2026': 'Fecha de Evaluación Cuantitativa 2026',
        'Fecha de Evaluacion Vigilancia de Salud 2026': 'Fecha de Evaluación Vigilancia de Salud 2026',
        'Numero de trabajadores evaluados 2026 Hombres': 'Número de trabajadores evaluados 2026 Hombres',
        'Numero de trabajadores evaluados 2026 Mujeres': 'Número de trabajadores evaluados 2026 Mujeres',
        'N de Trabajadores CT': 'N° de Trabajadores CT',
        'Grupo Act. Economica': 'Grupo Act. Económica',
        'Fuente Evaluacion Cualitativa': 'Fuente Evaluación Cualitativa',
        'Origen Observacion': 'Origen Observación',
        'Protocolo': 'Protocolo_SUSESO_Interno', # Oculto al usuario
        'Codigo Europeo': 'CODIGO_EUROPEO_Interno', # Oculto al usuario
        'Programa': 'Protocolo', # Usar nombre legible como 'Protocolo'
    }
    return df.rename(columns=mapeo)


@st.cache_data(ttl=300)
def cargar_datos_seguimiento():
    """Carga datos de seguimiento desde la hoja SeguimientoHO del Google Sheet.
    Retorna DataFrame vacío si la hoja no existe o no tiene datos aún.
    No detiene la app (soft-fail) para no bloquear la vista de programación."""
    try:
        url_seg = st.secrets["gsheets"].get("seguimiento")
        if not url_seg:
            return pd.DataFrame()
        match_id = re.search(r'/d/([a-zA-Z0-9_-]+)', url_seg)
        if not match_id:
            return pd.DataFrame()
        sid = match_id.group(1)
        match_gid = re.search(r'gid=(\d+)', url_seg)
        gid = match_gid.group(1) if match_gid else '0'
        export_url = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=csv&gid={gid}"
        df = pd.read_csv(export_url, dtype=str)
        if df.empty or len(df.columns) < 3:
            return pd.DataFrame()
        df.columns = df.columns.str.strip()
        df = normalizar_columnas_seguimiento(df)
        for col in ['Fecha de Evaluación Cualitativa 2026',
                    'Fecha de Evaluación Cuantitativa 2026',
                    'Fecha de Evaluación Vigilancia de Salud 2026',
                    'IPHO - Fecha']:
            if col in df.columns:
                df[col] = parsear_fecha_flexible(df[col])
        return df
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=300)
def cargar_datos_ep_detalle():
    """Carga registros individuales de EP desde la hoja 'EP Detalle' del spreadsheet.
    Usa URL gviz (por nombre de hoja) para no necesitar gid en secrets.toml.
    Soft-fail: retorna DataFrame vacío si la hoja no existe aún."""
    try:
        url_sheet = st.secrets["gsheets"]["url"]
        match_id  = re.search(r'/d/([a-zA-Z0-9_-]+)', url_sheet)
        if not match_id:
            return pd.DataFrame()
        sid        = match_id.group(1)
        export_url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&sheet=EP%20Detalle"
        df = pd.read_csv(export_url, dtype=str)
        if df.empty or len(df.columns) < 3:
            return pd.DataFrame()
        df.columns = df.columns.str.strip()
        return df
    except Exception:
        return pd.DataFrame()


# Columnas EP que el procesador escribe (o debería escribir) en el seguimiento.
EP_COLS = ['EP_Hipoacusia', 'EP_Silicosis', 'EP_Metales', 'EP_Plaguicidas', 'EP_Total']


def norm_id_ct(serie):
    """Normaliza el ID de centro de trabajo para cruces entre hojas."""
    return serie.astype(str).str.strip().str.upper()


@st.cache_data
def enriquecer_ep_desde_detalle(df_maestro, df_ep_detalle):
    """Repuebla las columnas EP_* a partir de la hoja 'EP Detalle'.

    El seguimiento no siempre trae las columnas EP_* (hoy no las trae). Cuando
    faltan, preparar_df_maestro las crea vacías: el toggle de EP quedaba activo
    pero dejaba el dashboard en cero. Aquí se reconstruye el mismo pivot que
    arma el procesador (conteo de casos por ID-CT y agente).
    """
    if df_maestro.empty:
        return df_maestro

    _ya_tiene = ('EP_Total' in df_maestro.columns and
                 (pd.to_numeric(df_maestro['EP_Total'], errors='coerce').fillna(0) > 0).any())
    if _ya_tiene:
        return df_maestro
    if df_ep_detalle.empty or not {'ID-CT', 'Agente de Riesgo'}.issubset(df_ep_detalle.columns):
        return df_maestro

    det = df_ep_detalle[df_ep_detalle['Agente de Riesgo'].notna()].copy()
    if det.empty:
        return df_maestro

    det['_id']     = norm_id_ct(det['ID-CT'])
    det['_ep_col'] = 'EP_' + det['Agente de Riesgo'].astype(str).str.strip()
    pivot = det.groupby(['_id', '_ep_col']).size().unstack(fill_value=0)
    for col in EP_COLS[:-1]:
        if col not in pivot.columns:
            pivot[col] = 0
    pivot['EP_Total'] = pivot[EP_COLS[:-1]].sum(axis=1)

    id_col = 'Identificador único (ID) centro de trabajo (CT)'
    if id_col not in df_maestro.columns:
        return df_maestro

    df = df_maestro.copy()
    _ids = norm_id_ct(df[id_col])
    for col in EP_COLS:
        df[col] = _ids.map(pivot[col]).fillna(0).astype(int)
    return df


@st.cache_data
def mapa_vigencia_ct(df_seg_raw):
    """Vigencia por centro de trabajo ('Si'/'No') leída del SEGUIMIENTO.

    Fuente: la hoja de seguimiento, no la de programación. La vigencia de un CT
    cambia mes a mes; la programación la congela al armar el plan y hoy informa
    'Si' en el 100% de sus filas, así que ahí no se puede leer una baja.

    Se resuelve a nivel de CENTRO, no de fila (CT + protocolo + agente): es un
    atributo del centro y el seguimiento trae valores contradictorios para un
    mismo CT (hoy 14 casos). En esos empates manda el 'No', que es el criterio
    que ya usa el toggle "solo centros vigentes".
    """
    id_col = 'Identificador único (ID) centro de trabajo (CT)'
    if df_seg_raw.empty or 'Vigente CT' not in df_seg_raw.columns or id_col not in df_seg_raw.columns:
        return pd.Series(dtype='object')
    _val = df_seg_raw['Vigente CT'].astype(str).str.strip()
    _informado = (_val != '') & (_val.str.lower() != 'nan')
    _por_ct = pd.DataFrame({
        '_id':  norm_id_ct(df_seg_raw[id_col]),
        '_vig': es_ct_vigente(df_seg_raw['Vigente CT']),
    })[_informado.values]
    if _por_ct.empty:
        return pd.Series(dtype='object')
    # min() sobre booleanos = "basta un 'No' para marcar el centro como no vigente"
    return _por_ct.groupby('_id')['_vig'].min().map({True: 'Si', False: 'No'})


@st.cache_data
def ids_ct_no_vigentes(df_seg_raw):
    """IDs de centros de trabajo NO vigentes, según el seguimiento."""
    _mapa = mapa_vigencia_ct(df_seg_raw)
    if _mapa.empty:
        return set()
    return set(_mapa.index[_mapa == 'No'])


@st.cache_data
def preparar_datos_eventos(df):
    """Prepara datos en formato largo para visualización - VERSIÓN CORREGIDA"""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Separar cualitativas y cuantitativas
    cuali = df[df['Fecha de Evaluación Cualitativa 2026'].notna()].copy()
    cuali['tipo'] = 'Cualitativa'
    cuali['fecha'] = cuali['Fecha de Evaluación Cualitativa 2026']
    
    cuanti = df[df['Fecha de Evaluación Cuantitativa 2026'].notna()].copy()
    cuanti['tipo'] = 'Cuantitativa'
    cuanti['fecha'] = cuanti['Fecha de Evaluación Cuantitativa 2026']
    
    # Columnas base (ID y Protocolo son obligatorias para el join posterior)
    id_col = 'Identificador único (ID) centro de trabajo (CT)'
    
    # Lista extendida de columnas a preservar si existen
    cols_to_keep = ['fecha', 'tipo', 'Protocolo', 'Agente', id_col, 'Region Sucursal', 
                    'NOMBRE SUCURSAL', 'Nombre empleador', 'Gerencia Nacional', 'Gerencia', 
                    'Holding', 'AnexoSUSESO', 'Nivel de riesgo', 'Comuna CT', 
                    'Rut Empleador o Rut trabajador(a)', 'Motivo de programación', 
                    'Faena Codelco', 'Faena Marítimo - Portuaria', 'Vigente CT']
    
    columnas_finales = [c for c in cols_to_keep if c in df.columns or c in ['fecha', 'tipo']]
    
    df_eventos = pd.concat([cuali[[c for c in columnas_finales if c in cuali.columns]], 
                            cuanti[[c for c in columnas_finales if c in cuanti.columns]]], 
                           ignore_index=True)
    
    # FIX CRÍTICO: Convertir todo a string (menos la fecha) para evitar errores de tipo en filtros
    for col in df_eventos.columns:
        if col != 'fecha':
            df_eventos[col] = df_eventos[col].fillna(f'Sin {col}').astype(str)
            
    # Extraer información temporal
    df_eventos['mes'] = df_eventos['fecha'].dt.month
    df_eventos['dia'] = df_eventos['fecha'].dt.day
    nombres_meses = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    df_eventos['mes_nombre'] = df_eventos['mes'].map(nombres_meses).fillna('Sin Mes').astype(str)
    
    return df_eventos[df_eventos['fecha'].notna()].copy()

@st.cache_data
def preparar_df_maestro(df_eventos, df_seg_raw):
    """Une programación (long) con seguimiento (wide) en un único dataset pre-filtro.

    JOIN LEFT por (CT + Protocolo + Agente).  El sidebar filtrará este dataset
    una sola vez, garantizando que métricas y tabla siempre usen el mismo universo.
    """
    SEG_COLS = [
        'Estado Cualitativa',
        'Fecha de Evaluación Cualitativa 2026',
        'Estado Cuantitativa',
        'Fecha de Evaluación Cuantitativa 2026',
        'Fecha de Evaluación Vigilancia de Salud 2026',
        'Número de trabajadores evaluados 2026 Hombres',
        'Número de trabajadores evaluados 2026 Mujeres',
        'Lista de INE Evaluado 2026',
        'Causa_Ausencia',
        'Observaciones',
        'Es_Programado',
        'EP_Hipoacusia', 'EP_Silicosis', 'EP_Metales', 'EP_Plaguicidas', 'EP_Total',
        'Gerencia Nacional', 'Gerencia', 'Holding',
        'IPHO - Resultado', 'IPHO - Fecha', 'IPHO - Fuente', 'IPHO - Detalle', 'IPHO - Estado Documento',
        'Fuente Evaluación Cualitativa', 'Origen Observación',
        'Estado Documento Cualitativa', 'Estado Documento Cuantitativa',
    ]
    df_prog = df_eventos.copy()

    if df_seg_raw.empty:
        for col in SEG_COLS:
            df_prog[col] = None
        return df_prog

    id_col     = 'Identificador único (ID) centro de trabajo (CT)'
    agente_seg = 'AGENTE' if 'AGENTE' in df_seg_raw.columns else 'Agente'

    cols_needed = [id_col, 'Protocolo', agente_seg] + [c for c in SEG_COLS if c in df_seg_raw.columns]
    df_slim = (df_seg_raw[cols_needed]
               .drop_duplicates(subset=[id_col, 'Protocolo', agente_seg])
               .copy())

    # Clave de join normalizada para evitar diferencias de mayúsculas/espacios
    sep = '§'
    df_prog['_jk'] = (df_prog[id_col].str.strip().str.upper() + sep +
                      df_prog['Protocolo'].str.strip().str.upper() + sep +
                      df_prog['Agente'].str.strip().str.lower())
    df_slim['_jk'] = (df_slim[id_col].str.strip().str.upper() + sep +
                      df_slim['Protocolo'].str.strip().str.upper() + sep +
                      df_slim[agente_seg].str.strip().str.lower())
    
    # Join robusto: si las gerencias vienen en seg_raw, reemplazan a las de prog
    df_slim = df_slim.drop(columns=[id_col, 'Protocolo', agente_seg])
    df_maestro = df_prog.merge(df_slim, on='_jk', how='left', suffixes=('', '_seg')).drop(columns=['_jk'])
    
    # Coalesce para Gerencia y Holding (preferir siempre seguimiento si viene ahí)
    for col in ['Gerencia Nacional', 'Gerencia', 'Holding']:
        seg_col = f"{col}_seg"
        if seg_col in df_maestro.columns:
            df_maestro[col] = df_maestro[seg_col].fillna(df_maestro[col])
            df_maestro = df_maestro.drop(columns=[seg_col])

    # 'Vigente CT' se resuelve desde el SEGUIMIENTO y a nivel de CENTRO, no por el
    # join fila a fila: ese join tomaba el valor de una fila cualquiera del centro
    # y, en los CT con valores contradictorios, terminaba mostrando 'Si' para
    # centros que el propio seguimiento da de baja (23 filas / 13 CT). Así la
    # columna y el toggle "solo centros vigentes" comparten un único criterio.
    # El valor de la programación queda solo como respaldo, para CT que el
    # seguimiento no conozca o si esa hoja no está disponible.
    _mapa_vig = mapa_vigencia_ct(df_seg_raw)
    if not _mapa_vig.empty:
        _vig_ct = norm_id_ct(df_maestro[id_col]).map(_mapa_vig)
        if 'Vigente CT' in df_maestro.columns:
            df_maestro['Vigente CT'] = _vig_ct.fillna(df_maestro['Vigente CT'])
        else:
            df_maestro['Vigente CT'] = _vig_ct

    for col in SEG_COLS:
        if col not in df_maestro.columns:
            df_maestro[col] = None

    return df_maestro


def aplicar_filtros(df, anexo_suseso, protocolo, region, tipo, mes, faena_codelco, gerente, maritimo_portuario, holding, nombre_empleador):
    """Aplica los filtros seleccionados de forma flexible para Programación y Seguimiento"""
    if df.empty:
        return df
        
    df_filtrado = df.copy()

    # Filtro Anexo
    if anexo_suseso != 'Todos' and 'AnexoSUSESO' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['AnexoSUSESO'] == anexo_suseso].copy()

    # Filtro Gerente Nacional
    if gerente != 'Todos' and 'Gerencia Nacional' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['Gerencia Nacional'] == gerente].copy()

    # Filtro Gerencia Local
    if 'ho_gerencia_local' in st.session_state and st.session_state.ho_gerencia_local != 'Todos':
        col_ger_loc = 'Gerencia'
        if col_ger_loc in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado[col_ger_loc] == st.session_state.ho_gerencia_local].copy()

    if holding != 'Todos' and 'Holding' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['Holding'] == holding].copy()
    
    # La programación trae 'Nombre empleador' y el seguimiento 'Nombre Empleador';
    # sin este alias el filtro se ignoraba en silencio sobre df_seg.
    if nombre_empleador != 'Todos':
        _col_emp = ('Nombre empleador' if 'Nombre empleador' in df_filtrado.columns
                    else 'Nombre Empleador' if 'Nombre Empleador' in df_filtrado.columns
                    else None)
        if _col_emp:
            df_filtrado = df_filtrado[df_filtrado[_col_emp] == nombre_empleador].copy()
    
    if maritimo_portuario != 'Todos' and 'Faena Marítimo - Portuaria' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['Faena Marítimo - Portuaria'] == maritimo_portuario].copy()

    # Filtro Protocolo/Programa
    if protocolo != 'Todos':
        # Priorizar la columna de texto 'Protocolo' (antiguo 'Programa')
        if 'Protocolo' in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado['Protocolo'] == protocolo].copy()
    
    if region != 'Todas' and 'Region Sucursal' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['Region Sucursal'] == region].copy()
    
    if tipo != 'Todas' and 'tipo' in df_filtrado.columns:
        df_filtrado = df_filtrado[df_filtrado['tipo'] == tipo].copy()
    
    if mes != 'Todos':
        meses_es_a_num = {
            'Enero': 1, 'Febrero': 2, 'Marzo': 3, 'Abril': 4,
            'Mayo': 5, 'Junio': 6, 'Julio': 7, 'Agosto': 8,
            'Septiembre': 9, 'Octubre': 10, 'Noviembre': 11, 'Diciembre': 12
        }
        mes_num = meses_es_a_num[mes]
        # En df_seg no hay 'mes' directo, debemos extraerlo de las fechas si es necesario
        if 'mes' in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado['mes'] == mes_num].copy()
        else:
            # Para df_seg, filtramos si alguna de las fechas de evaluación o programación cae en ese mes
            cols_fecha = [c for c in df_filtrado.columns if 'Fecha' in c]
            if cols_fecha:
                mask = pd.Series(False, index=df_filtrado.index)
                for col_f in cols_fecha:
                    if pd.api.types.is_datetime64_any_dtype(df_filtrado[col_f]):
                        mask |= (df_filtrado[col_f].dt.month == mes_num)
                df_filtrado = df_filtrado[mask].copy()
    
    if faena_codelco != 'Todos':
        col_faena = 'Faena Codelco' if 'Faena Codelco' in df_filtrado.columns else None
        if col_faena:
            df_filtrado = df_filtrado[df_filtrado[col_faena] == faena_codelco].copy()
    
    return df_filtrado

# Documento que respalda cada evaluación (columnas 'Estado Documento …' del seguimiento): es oficial
# si está subido en ISTProd o aprobado en SIGECO; queda en trámite si aún falta visación o firma
# de la empresa, o si ISTProd registra la actividad sin documento.
DOC_EN_TRAMITE = ('Completado', 'Enviado a firma', 'Sin documento')


def doc_en_tramite(serie):
    return serie.fillna('').astype(str).str.contains('|'.join(DOC_EN_TRAMITE), regex=True)


def es_protocolo_plaguicidas(protocolo):
    """Verifica si el protocolo es de plaguicidas"""
    if pd.isna(protocolo) or protocolo == 'Sin Protocolo':
        return False
    return 'PLAGUICIDAS' in str(protocolo).upper()

def contar_evaluaciones(df, protocolo_seleccionado):
    """
    Cuenta evaluaciones según el protocolo:
    - Plaguicidas: cuenta por Centro de Trabajo único
    - Otros: cuenta cada evaluación individual
    """
    if len(df) == 0:
        return 0
    
    # Si hay un protocolo específico seleccionado y es plaguicidas
    if protocolo_seleccionado != 'Todos' and es_protocolo_plaguicidas(protocolo_seleccionado):
        # Contar centros de trabajo únicos, excluyendo 'Sin ID'
        return df[df['Identificador único (ID) centro de trabajo (CT)'] != 'Sin ID']['Identificador único (ID) centro de trabajo (CT)'].nunique()
    
    # Para otros protocolos o cuando está en "Todos"
    return len(df)

def grafico_barras_mensuales(df, protocolo_seleccionado):
    """Genera gráfico de barras mensuales con Plotly - VERSIÓN CORREGIDA"""
    if len(df) == 0:
        return None
    
    # Determinar si es protocolo de plaguicidas
    es_plaguicidas = (protocolo_seleccionado != 'Todos' and 
                      es_protocolo_plaguicidas(protocolo_seleccionado))
    
    # FIX CRÍTICO: Usar observed=False para evitar errores con categorías vacías
    if es_plaguicidas:
        conteo = df.groupby(['mes', 'tipo'], observed=False)['Identificador único (ID) centro de trabajo (CT)'].nunique().reset_index(name='cantidad')
    else:
        conteo = df.groupby(['mes', 'tipo'], observed=False).size().reset_index(name='cantidad')
    
    # Agregar nombre del mes
    nombres_meses_es = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    conteo['mes_nombre'] = conteo['mes'].map(nombres_meses_es).fillna('Sin Mes')
    conteo = conteo.sort_values('mes')
    conteo['mes_nombre'] = conteo['mes_nombre'].astype(str)
    
    # Filtrar filas con cantidad 0
    conteo = conteo[conteo['cantidad'] > 0]
    
    if len(conteo) == 0:
        return None
    
    # Título dinámico
    titulo = 'Carga Mensual de Centros de Trabajo (Plaguicidas)' if es_plaguicidas else 'Carga Mensual de Evaluaciones'
    
    # Orden correcto de meses
    orden_meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 
                   'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
    
    fig = px.bar(
        conteo,
        x='mes_nombre',
        y='cantidad',
        color='tipo',
        title=titulo,
        labels={'mes_nombre': 'Mes', 'cantidad': 'Cantidad'},
        color_discrete_map={'Cualitativa': '#2E86AB', 'Cuantitativa': '#A23B72'},
        barmode='group',
        height=500,
        category_orders={"mes_nombre": orden_meses}
    )
    
    fig.update_traces(texttemplate='%{y}', textposition='outside')
    fig.update_layout(
        xaxis_tickangle=-45,
        xaxis_title='Mes',
        yaxis_title='Cantidad de Centros de Trabajo' if es_plaguicidas else 'Cantidad de Evaluaciones'
    )
    
    return fig

def grafico_programado_vs_realizado(df_filtrado, protocolo_seleccionado):
    """Gráfico de barras agrupadas: evaluaciones programadas vs realizadas por mes.

    Usa df_filtrado como única fuente (ya contiene columnas de seguimiento tras el pre-merge).
    """
    if df_filtrado is None or len(df_filtrado) == 0:
        return None

    nombres_meses_es = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    orden_meses = list(nombres_meses_es.values())

    es_plaguicidas = (protocolo_seleccionado != 'Todos' and
                      es_protocolo_plaguicidas(protocolo_seleccionado))
    id_col = 'Identificador único (ID) centro de trabajo (CT)'

    # ── Programadas (basado en mes de fecha programada, columna 'mes') ────────
    if es_plaguicidas:
        prog = (df_filtrado.groupby(['mes', 'tipo'], observed=False)[id_col]
                .nunique().reset_index(name='cantidad'))
    else:
        prog = (df_filtrado.groupby(['mes', 'tipo'], observed=False)
                .size().reset_index(name='cantidad'))

    prog['mes_nombre'] = prog['mes'].map(nombres_meses_es).fillna('Sin Mes')
    prog['serie'] = prog['tipo'].map({
        'Cualitativa':  'Cuali. programada',
        'Cuantitativa': 'Cuanti. programada'
    })
    prog = prog[prog['cantidad'] > 0][['mes', 'mes_nombre', 'serie', 'cantidad']]

    # ── Realizadas (extraídas de las columnas de seguimiento en df_filtrado) ──
    frames_real = []
    col_fc = 'Fecha de Evaluación Cualitativa 2026'
    col_ec = 'Estado Cualitativa'
    col_fq = 'Fecha de Evaluación Cuantitativa 2026'
    col_eq = 'Estado Cuantitativa'

    if col_fc in df_filtrado.columns and col_ec in df_filtrado.columns:
        df_rc = df_filtrado[
            (df_filtrado['tipo'] == 'Cualitativa') &
            df_filtrado[col_ec].str.startswith('Realizada', na=False)
        ].copy()
        df_rc['_mes_real'] = pd.to_datetime(df_rc[col_fc], dayfirst=True, errors='coerce').dt.month
        df_rc = df_rc.dropna(subset=['_mes_real'])
        df_rc['_mes_real'] = df_rc['_mes_real'].astype(int)
        if es_plaguicidas:
            r = df_rc.groupby('_mes_real')[id_col].nunique().reset_index(name='cantidad')
        else:
            r = df_rc.groupby('_mes_real').size().reset_index(name='cantidad')
        r = r.rename(columns={'_mes_real': 'mes'})
        r['serie'] = 'Cuali. realizada'
        frames_real.append(r)

    if col_fq in df_filtrado.columns and col_eq in df_filtrado.columns:
        df_rq = df_filtrado[
            (df_filtrado['tipo'] == 'Cuantitativa') &
            df_filtrado[col_eq].str.startswith('Realizada', na=False)
        ].copy()
        df_rq['_mes_real'] = pd.to_datetime(df_rq[col_fq], dayfirst=True, errors='coerce').dt.month
        df_rq = df_rq.dropna(subset=['_mes_real'])
        df_rq['_mes_real'] = df_rq['_mes_real'].astype(int)
        if es_plaguicidas:
            r = df_rq.groupby('_mes_real')[id_col].nunique().reset_index(name='cantidad')
        else:
            r = df_rq.groupby('_mes_real').size().reset_index(name='cantidad')
        r = r.rename(columns={'_mes_real': 'mes'})
        r['serie'] = 'Cuanti. realizada'
        frames_real.append(r)

    # ── Combinar ─────────────────────────────────────────────────────────────
    if frames_real:
        real_all = pd.concat(frames_real, ignore_index=True)
        real_all['mes_nombre'] = real_all['mes'].map(nombres_meses_es).fillna('Sin Mes')
        real_all = real_all[real_all['cantidad'] > 0][['mes', 'mes_nombre', 'serie', 'cantidad']]
        df_chart = pd.concat([prog, real_all], ignore_index=True)
    else:
        df_chart = prog

    if len(df_chart) == 0:
        return None

    color_map = {
        'Cuali. programada':  '#AED6F1',
        'Cuali. realizada':   '#2E86AB',
        'Cuanti. programada': '#F1A9C9',
        'Cuanti. realizada':  '#A23B72',
    }
    titulo = ('CT Programados vs Realizados por Mes (Plaguicidas)'
              if es_plaguicidas else
              'Evaluaciones Programadas vs Realizadas por Mes')

    fig = px.bar(
        df_chart,
        x='mes_nombre',
        y='cantidad',
        color='serie',
        title=titulo,
        labels={'mes_nombre': 'Mes', 'cantidad': 'Cantidad', 'serie': ''},
        color_discrete_map=color_map,
        barmode='group',
        height=500,
        category_orders={
            'mes_nombre': orden_meses,
            'serie': ['Cuali. programada', 'Cuali. realizada',
                      'Cuanti. programada', 'Cuanti. realizada']
        }
    )
    fig.update_traces(texttemplate='%{y}', textposition='outside')
    fig.update_layout(
        xaxis_tickangle=-45,
        xaxis_title='Mes',
        yaxis_title='CT únicos' if es_plaguicidas else 'Evaluaciones',
        legend_title=''
    )
    return fig


def grafico_top_protocolos(df):
    """Genera gráfico de top protocolos - VERSIÓN CORREGIDA"""
    if len(df) == 0:
        return None
    
    # Excluir 'Sin Protocolo'
    df_filtered = df[df['Protocolo'] != 'Sin Protocolo']
    
    if len(df_filtered) == 0:
        return None
    
    top10 = df_filtered['Protocolo'].value_counts().head(10).reset_index()
    top10.columns = ['Protocolo', 'Cantidad']
    
    fig = px.bar(
        top10,
        x='Cantidad',
        y='Protocolo',
        title='Top 10 Protocolos',
        orientation='h',
        color_discrete_sequence=['#F39C12'],
        height=500
    )
    fig.update_traces(texttemplate='%{x}', textposition='outside')
    fig.update_layout(yaxis={'categoryorder': 'total ascending'})
    
    return fig

def mostrar_resumen_detallado(df_filtrado, protocolo_seleccionado, seccion='tab1'):
    """Muestra un resumen detallado de las evaluaciones filtradas - VERSIÓN CORREGIDA"""
    if len(df_filtrado) == 0:
        st.info("No hay evaluaciones para mostrar con los filtros seleccionados")
        return
    
    es_plaguicidas = (protocolo_seleccionado != 'Todos' and 
                      es_protocolo_plaguicidas(protocolo_seleccionado))
    
    if es_plaguicidas:
        st.markdown("### 📋 Detalle de Centros de Trabajo - Plaguicidas")
        st.info("ℹ️ Para plaguicidas, se muestra un informe único por Centro de Trabajo que engloba todos los agentes")
    else:
        st.markdown("### 📋 Detalle de Evaluaciones")
    
    # Resumen por dimensiones clave
    # Región ocupa 1/3 y Agente 2/3: los nombres de agente son largos y no caben al 50%
    col1, col2 = st.columns([1, 2])
    
    with col1:
        st.markdown("#### Por Región")
        if es_plaguicidas:
            region_df = df_filtrado[df_filtrado['Identificador único (ID) centro de trabajo (CT)'] != 'Sin ID']
            if len(region_df) > 0:
                region_counts = region_df.groupby('Region Sucursal')['Identificador único (ID) centro de trabajo (CT)'].nunique().reset_index()
                region_counts.columns = ['Región', 'Cantidad CT']
                st.dataframe(region_counts, use_container_width=True, hide_index=True)
            else:
                st.info("No hay datos de CT válidos")
        else:
            region_counts = df_filtrado['Region Sucursal'].value_counts().reset_index()
            region_counts.columns = ['Región', 'Cantidad']
            st.dataframe(region_counts, use_container_width=True, hide_index=True)
    
    with col2:
        if es_plaguicidas:
            st.markdown("#### Agentes por CT")
            agentes_df = df_filtrado[df_filtrado['Identificador único (ID) centro de trabajo (CT)'] != 'Sin ID']
            if len(agentes_df) > 0:
                agentes_por_ct = agentes_df.groupby('Identificador único (ID) centro de trabajo (CT)')['Agente'].count().reset_index()
                agentes_por_ct.columns = ['Centro de Trabajo', 'Cantidad Agentes']
                agentes_por_ct = agentes_por_ct.sort_values('Cantidad Agentes', ascending=False).head(10)
                st.dataframe(agentes_por_ct, use_container_width=True, hide_index=True)
            else:
                st.info("No hay datos de CT válidos")
        else:
            st.markdown("#### Por Agente")
            agente_df = df_filtrado[df_filtrado['Agente'] != 'Sin Agente']
            if len(agente_df) > 0:
                if 'tipo' in agente_df.columns:
                    agente_counts = pd.crosstab(agente_df['Agente'], agente_df['tipo'])
                    for _t in ('Cualitativa', 'Cuantitativa'):
                        if _t not in agente_counts.columns:
                            agente_counts[_t] = 0
                    agente_counts = agente_counts[['Cualitativa', 'Cuantitativa']]
                    agente_counts = (agente_counts
                                     .assign(_total=agente_counts.sum(axis=1))
                                     .sort_values('_total', ascending=False)
                                     .head(10)
                                     .drop(columns='_total')
                                     .reset_index())
                    agente_counts.columns = ['Agente', 'Cualitativas', 'Cuantitativas']
                else:
                    agente_counts = agente_df['Agente'].value_counts().head(10).reset_index()
                    agente_counts.columns = ['Agente', 'Cantidad']
                st.dataframe(
                    agente_counts,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        'Agente':        st.column_config.TextColumn('Agente', width='medium'),
                        'Cualitativas':  st.column_config.NumberColumn('Cuali.', width='small'),
                        'Cuantitativas': st.column_config.NumberColumn('Cuanti.', width='small'),
                    }
                )
            else:
                st.info("No hay datos de agentes")
    
    st.markdown("---")
    
    # Tabla detallada completa
    if es_plaguicidas:
        st.markdown("#### Listado de Centros de Trabajo (Agrupado)")
        
        df_valid = df_filtrado[df_filtrado['Identificador único (ID) centro de trabajo (CT)'] != 'Sin ID']
        
        if len(df_valid) == 0:
            st.warning("No hay centros de trabajo válidos para mostrar")
            return
        
        agregados = {
            'fecha': 'first',
            'tipo': 'first',
            'Nombre empleador': 'first',
            'NOMBRE SUCURSAL': 'first',
            'Protocolo': 'first',
            'Region Sucursal': 'first',
            'Comuna CT': 'first',
            'Agente': lambda x: ', '.join(sorted(set(str(a) for a in x if str(a) != 'Sin Agente'))),
            'AnexoSUSESO': 'first',
            'Gerencia Nacional': 'first',
            'Faena Marítimo - Portuaria': 'first'
        }
        nombres = ['ID Centro de Trabajo', 'Fecha', 'Tipo', 'Nombre empleador',
                   'Sucursal', 'Protocolo', 'Región', 'Comuna', 'Agentes Evaluados',
                   'Anexo SUSESO', 'Gerente', 'Marítimo Portuario']
        # El informe cualitativo de plaguicidas es uno por CT: su documento también
        if 'Estado Documento Cualitativa' in df_valid.columns and df_valid['Estado Documento Cualitativa'].notna().any():
            agregados['Estado Documento Cualitativa'] = lambda x: ' | '.join(sorted(set(x.dropna().astype(str))))
            nombres.append('Estado documento')
        df_agrupado = df_valid.groupby('Identificador único (ID) centro de trabajo (CT)').agg(agregados).reset_index()

        df_agrupado['fecha'] = pd.to_datetime(df_agrupado['fecha'], dayfirst=True).dt.strftime('%d-%m-%Y')
        df_agrupado['Cantidad Agentes'] = df_agrupado['Agente'].apply(lambda x: len(x.split(', ')) if x else 0)

        df_agrupado.columns = nombres + ['Cantidad Agentes']
        
        st.dataframe(df_agrupado, use_container_width=True, height=400, hide_index=True)
        
        # Preparar Excel en memoria
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df_agrupado.to_excel(writer, index=False, sheet_name='Detalle_Plaguicidas')
        
        st.download_button(
            label="📥 Descargar Detalle en Excel",
            data=buffer.getvalue(),
            file_name=f'detalle_plaguicidas_ct_{datetime.now().strftime("%Y%m%d")}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            key=f'download_btn_{seccion}'
        )
    else:
        st.markdown("#### Listado Completo de Evaluaciones")

        columnas_detalle = [
            'fecha', 'tipo', 'Gerencia Nacional', 'Gerencia', 'Region Sucursal',
            'Vigente CT','Rut Empleador o Rut trabajador(a)', 'Nombre empleador',
            'Identificador único (ID) centro de trabajo (CT)', 'NOMBRE SUCURSAL', 'Agente',
            'Protocolo', 'Comuna CT', 'Nivel de riesgo', 'AnexoSUSESO', 'Faena Marítimo - Portuaria'
        ]
        nombres_columnas = [
            'Fecha', 'Tipo', 'Gerente Nacional', 'Gerencia Local', 'Región',
            'Vigente CT','Rut Empleador o Rut trabajador(a)', 'Nombre empleador',
            'Identificador único (ID) centro de trabajo (CT)', 'Sucursal', 'Agente',
            'Protocolo', 'Comuna', 'Nivel de Riesgo', 'Anexo SUSESO', 'Marítimo Portuario'
        ]

        if 'Motivo de programación' in df_filtrado.columns:
            columnas_detalle.append('Motivo de programación')
            nombres_columnas.append('Motivo de programación')

        if 'Faena Codelco' in df_filtrado.columns:
            columnas_detalle.append('Faena Codelco')
            nombres_columnas.append('Faena Codelco')

        # Columnas de seguimiento ya presentes en df_filtrado (pre-merge al cargar)
        SEG_MAP = {
            'Estado Cualitativa':                    'Estado Cuali.',
            'Fecha de Evaluación Cualitativa 2026':  'Fecha real Cuali.',
            'Estado Cuantitativa':                   'Estado Cuanti.',
            'Fecha de Evaluación Cuantitativa 2026': 'Fecha real Cuanti.',
        }
        for src, dst in SEG_MAP.items():
            if src in df_filtrado.columns:
                columnas_detalle.append(src)
                nombres_columnas.append(dst)

        # Estado del documento de ESTA evaluación: el de la cualitativa o el de la cuantitativa según su tipo
        if {'Estado Documento Cualitativa', 'Estado Documento Cuantitativa'} <= set(df_filtrado.columns):
            df_filtrado = df_filtrado.assign(_doc=df_filtrado['Estado Documento Cualitativa'].where(
                df_filtrado['tipo'] == 'Cualitativa', df_filtrado['Estado Documento Cuantitativa']))

        # SIGECO / IPHO: sólo si el seguimiento ya las trae con datos
        for src, dst in {'_doc':                          'Estado documento',
                         'Fuente Evaluación Cualitativa': 'Fuente Cuali.',
                         'IPHO - Resultado':              'Resultado IPHO',
                         'IPHO - Fecha':                  'Fecha IPHO',
                         'IPHO - Estado Documento':       'Estado doc. IPHO',
                         'Origen Observación':            'Origen Observación'}.items():
            if src in df_filtrado.columns and df_filtrado[src].notna().any():
                columnas_detalle.append(src)
                nombres_columnas.append(dst)

        # Alineación robusta de encabezados
        map_final = {c: n for c, n in zip(columnas_detalle, nombres_columnas)}
        columnas_disponibles = [c for c in columnas_detalle if c in df_filtrado.columns]
        nombres_disponibles = [map_final[c] for c in columnas_disponibles]

        df_tabla = df_filtrado[columnas_disponibles].copy()
        df_tabla['fecha'] = df_tabla['fecha'].dt.strftime('%d-%m-%Y')
        df_tabla.columns = nombres_disponibles
        if 'Fecha IPHO' in df_tabla.columns:
            df_tabla['Fecha IPHO'] = pd.to_datetime(df_tabla['Fecha IPHO'], errors='coerce').dt.strftime('%d-%m-%Y')
        df_tabla = df_tabla.sort_values('Fecha')
        
        st.dataframe(df_tabla, use_container_width=True, height=400, hide_index=True)
        
        # Preparar Excel en memoria
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df_tabla.to_excel(writer, index=False, sheet_name='Detalle_Evaluaciones')
            
        st.download_button(
            label="📥 Descargar Detalle en Excel",
            data=buffer.getvalue(),
            file_name=f'detalle_evaluaciones_{datetime.now().strftime("%Y%m%d")}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            key=f'download_btn_{seccion}'
        )

def solo_por_ejecutar(df, protocolo_seleccionado, estados_fuera):
    """Evaluaciones que componen 'Quedan por ejecutar': saca las realizadas del programa y las
    justificadas por el Anexo 14, con el mismo criterio de esos indicadores para que siempre calcen."""
    if 'Estado Cualitativa' not in df.columns:
        return df
    estado = (df['Estado Cualitativa'].where(df['tipo'] == 'Cualitativa', df['Estado Cuantitativa'])
              .fillna('').astype(str))
    cerrada = (estado.str.startswith('Realizada') & ~estado.isin(estados_fuera)) | estado.str.startswith('No aplica - ')
    if protocolo_seleccionado != 'Todos' and es_protocolo_plaguicidas(protocolo_seleccionado):
        # Plaguicidas es un informe único por CT: con algo cerrado, el CT sale completo
        id_col = 'Identificador único (ID) centro de trabajo (CT)'
        return df[~df[id_col].isin(df.loc[cerrada & (df['tipo'] == 'Cualitativa'), id_col])]
    return df[~cerrada]


def mostrar_sigeco_ipho(df_seg):
    """Pestaña SIGECO e IPHO: qué aportó SIGECO y qué desviaciones justificó una IPHO.
    Usa el seguimiento (una fila por CT + agente), ya filtrado por el sidebar."""
    st.markdown("#### SIGECO e IPHO")
    if df_seg.empty or 'IPHO - Resultado' not in df_seg.columns:
        st.info("El seguimiento aún no trae las columnas de SIGECO e IPHO. Aparecerán con la próxima carga mensual.")
        return

    id_col, c_fuente, c_origen = ('Identificador único (ID) centro de trabajo (CT)',
                                  'Fuente Evaluación Cualitativa', 'Origen Observación')
    agente_col = 'AGENTE' if 'AGENTE' in df_seg.columns else 'Agente'
    df = df_seg.copy()
    for c in ('IPHO - Fuente', 'IPHO - Detalle', c_fuente, c_origen):
        if c not in df.columns:
            df[c] = None

    # Una IPHO o cualitativa de plaguicidas se abre en 8 agentes: se cuenta una vez por CT.
    es_plag = df['Protocolo'].map(es_protocolo_plaguicidas)
    df_u = pd.concat([df[~es_plag], df[es_plag].drop_duplicates(
        subset=[id_col, 'IPHO - Resultado', 'IPHO - Fuente', c_fuente, c_origen])])

    con_sigeco = df_u[c_fuente].isin(['SIGECO', 'ambas'])
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Cualitativas con SIGECO", f"{int(con_sigeco.sum()):,}")
    m2.metric("De ellas, fuera de programa", f"{int((con_sigeco & (df_u['Es_Programado'] == 'No')).sum()):,}")
    m3.metric("Filas con IPHO", f"{int(df_u['IPHO - Resultado'].notna().sum()):,}")
    m4.metric("Con código por IPHO (3, 4, 5, 12)", f"{int(df_u[c_origen].notna().sum()):,}")
    st.caption("Plaguicidas se cuenta una vez por centro de trabajo.")

    col_izq, col_der = st.columns([1, 2])
    with col_izq:
        st.markdown("##### Resultado de la IPHO, por fuente")
        cruce = pd.crosstab(df_u['IPHO - Resultado'], df_u['IPHO - Fuente'])
        if cruce.empty:
            st.info("Sin IPHO para los filtros actuales.")
        else:
            cruce = cruce.reindex([r for r in ['Ausencia', 'CT caduco', 'Indefinido', 'Presencia'] if r in cruce.index])
            cruce['Total'] = cruce.sum(axis=1)
            st.dataframe(cruce.reset_index().rename(columns={'IPHO - Resultado': 'Resultado'}),
                         use_container_width=True, hide_index=True)

    with col_der:
        st.markdown("##### Desviaciones justificadas por IPHO, por protocolo")
        just = df_u[df_u[c_origen].notna()].copy()
        if just.empty:
            st.info("Ninguna IPHO justifica desviaciones con los filtros actuales.")
        else:
            etiquetas = {'4': '4 · Se descarta exposición', '5': '5 · CT cerrado',
                         '3': '3 · CT no vigente', '12': '12 · Empresa no responde'}
            colores = dict(zip(etiquetas.values(), ['#1A85C8', '#A23B72', '#C97F00', '#2C9A5F']))
            just['Código'] = just['Observaciones'].astype(str).map(etiquetas)
            just['Programa'] = just['Protocolo'].astype(str).str.replace(
                'PROGRAMA DE VIGILANCIA POR EXPOSICION A ', '', regex=False).str.replace('*', '', regex=False)
            datos = just.groupby(['Programa', 'Código']).size().reset_index(name='Filas')
            fig = px.bar(datos, x='Filas', y='Programa', color='Código', orientation='h',
                         color_discrete_map=colores, category_orders={'Código': list(etiquetas.values())},
                         labels={'Programa': '', 'Código': 'Código Anexo 14'},
                         height=max(260, 34 * datos['Programa'].nunique() + 120))
            fig.update_traces(marker_line_color='white', marker_line_width=2)
            fig.update_layout(yaxis={'categoryorder': 'total ascending'}, margin=dict(l=0, r=10, t=10, b=0))
            st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")
    vistas = {'Todas': df['IPHO - Resultado'].notna() | df[c_fuente].isin(['SIGECO', 'ambas']),
              'Justificadas por IPHO': df[c_origen].notna(),
              'Metal descartado por no estar listado en la IPHO':
                  df['IPHO - Detalle'].astype(str).str.startswith('Metal no listado'),
              'Cualitativas con SIGECO': df[c_fuente].isin(['SIGECO', 'ambas'])}
    vista = st.selectbox("Mostrar", list(vistas), key='sigeco_vista')
    columnas = {'Region Sucursal': 'Región', 'Nombre Empleador': 'Nombre empleador', id_col: 'ID CT',
                'Protocolo': 'Protocolo', agente_col: 'Agente', 'Es_Programado': 'Programado',
                'Estado Cualitativa': 'Estado Cuali.', 'Estado Cuantitativa': 'Estado Cuanti.',
                'Observaciones': 'Código Anexo 14', 'IPHO - Resultado': 'Resultado IPHO',
                'IPHO - Fecha': 'Fecha IPHO', 'IPHO - Fuente': 'Fuente IPHO', 'IPHO - Detalle': 'Detalle IPHO',
                'IPHO - Estado Documento': 'Estado doc. IPHO',
                c_fuente: 'Fuente Cuali.', 'Fecha de Evaluación Cualitativa 2026': 'Fecha real Cuali.',
                'Estado Documento Cualitativa': 'Estado doc. cuali.',
                c_origen: 'Origen Observación'}
    tabla = (df.loc[vistas[vista], [c for c in columnas if c in df.columns]]
               .sort_values('IPHO - Fecha', ascending=False, na_position='last')
               .rename(columns=columnas))
    for c in ('Fecha IPHO', 'Fecha real Cuali.'):
        if c in tabla.columns:
            tabla[c] = pd.to_datetime(tabla[c], errors='coerce').dt.strftime('%d-%m-%Y')
    st.caption(f"{len(tabla):,} filas")
    st.dataframe(tabla, use_container_width=True, height=420, hide_index=True)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        tabla.to_excel(writer, index=False, sheet_name='SIGECO_IPHO')
    st.download_button(
        label="📥 Descargar en Excel",
        data=buffer.getvalue(),
        file_name=f'sigeco_ipho_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        key='download_sigeco_ipho'
    )


# ============================================================================
# INTERFAZ PRINCIPAL
# ============================================================================

st.title("📊 Dashboard HO 2026 — Programación y Seguimiento")
st.markdown("### IST Organismo de Seguridad y Salud del Trabajo - Higiene Ocupacional")
st.markdown("---")

# Cargar datos con manejo de errores
try:
    with st.spinner('Cargando datos... ⏳'):
        df             = cargar_datos()
        df_eventos     = preparar_datos_eventos(df)
        df_seg_raw     = cargar_datos_seguimiento()
        df_maestro     = preparar_df_maestro(df_eventos, df_seg_raw)
        df_ep_detalle  = cargar_datos_ep_detalle()
        # Si el seguimiento no trae las columnas EP_*, se reconstruyen desde
        # 'EP Detalle' para que el toggle y el Tab de EP tengan de dónde leer.
        df_maestro     = enriquecer_ep_desde_detalle(df_maestro, df_ep_detalle)

    # Validar que hay datos
    if len(df_maestro) == 0:
        st.error("❌ No hay datos válidos para mostrar. Verifica el archivo de entrada.")
        st.stop()

    # Fecha de corte del seguimiento
    _fc = df_seg_raw['_FechaCorte'].iloc[0] if '_FechaCorte' in df_seg_raw.columns and not df_seg_raw.empty else None
    if _fc:
        try:
            _fecha_corte = pd.to_datetime(str(_fc), dayfirst=True, errors='coerce').strftime("%d/%m/%Y")
        except Exception:
            _fecha_corte = str(_fc)
        st.caption(f"IST · Especialidades Técnicas | Datos al: {_fecha_corte}")
    
    # ── Sidebar — Filtros Bidireccionales (Cross-filtering) ──────────────────
    # Cada filtro muestra sólo las opciones compatibles con TODOS los demás
    # filtros activos. La actualización es inmediata en un solo click.
    st.sidebar.header("🔍 Filtros")

    # Ambos toggles trabajan con conjuntos de ID-CT, no con máscaras por fila:
    # tanto la vigencia como las denuncias de EP son atributos del CENTRO, y una
    # misma empresa aparece en varias filas (una por protocolo/agente). Filtrar
    # por fila dejaba pasar centros no vigentes y descuadraba el avance.
    _id_col_ct       = 'Identificador único (ID) centro de trabajo (CT)'
    _ids_no_vigentes = ids_ct_no_vigentes(df_seg_raw)
    _ids_con_ep      = (
        set(norm_id_ct(df_maestro.loc[
            pd.to_numeric(df_maestro['EP_Total'], errors='coerce').fillna(0) > 0, _id_col_ct
        ]))
        if 'EP_Total' in df_maestro.columns and _id_col_ct in df_maestro.columns else set()
    )

    _ep_disponible_sidebar = bool(_ids_con_ep)
    solo_ep = st.sidebar.toggle(
        "🚨 Ver solo centros con denuncias de EP",
        value=False,
        disabled=not _ep_disponible_sidebar,
        help=("Filtra el programa mostrando solo centros con historial de EP (2019-2025)"
              if _ep_disponible_sidebar else
              "Sin datos de EP disponibles: ejecuta el procesador HO para poblar la hoja 'EP Detalle'")
    )

    # Toggle "solo centros de trabajo vigentes" — lee la columna 'Vigente CT'
    _vig_disponible = bool(_ids_no_vigentes)
    solo_vigentes = st.sidebar.toggle(
        "🟢 Ver solo centros de trabajo vigentes",
        value=True,
        disabled=not _vig_disponible,
        help=("Deja fuera los centros marcados como no vigentes en 'Vigente CT'"
              if _vig_disponible else
              "El seguimiento no reporta centros no vigentes")
    )
    solo_pendiente = st.sidebar.toggle(
        "📌 Ver solo trabajo pendiente",
        value=False,
        help="El detalle de evaluaciones y su descarga muestran solo lo que queda por ejecutar. "
             "Los indicadores de avance y el gráfico mensual no cambian."
    )
    st.sidebar.markdown("---")

    # Base: dataset unificado (programación + seguimiento). Los toggles EP y
    # "vigentes" actúan como PRE-filtros: se aplican antes del cross-filtering
    # para que las opciones de los selectbox, el contador del sidebar y TODAS las
    # métricas/gráficos compartan exactamente el mismo universo.
    _base = df_maestro
    if solo_ep and _ep_disponible_sidebar:
        _base = _base[norm_id_ct(_base[_id_col_ct]).isin(_ids_con_ep)]
    if solo_vigentes and _vig_disponible:
        _base = _base[~norm_id_ct(_base[_id_col_ct]).isin(_ids_no_vigentes)]
    _base = _base.copy()

    # ── 1. Defaults e inicialización de session_state ─────────────────────────
    _defaults = {
        'ho_gerente':   'Todos',
        'ho_gerencia_local': 'Todos',
        'ho_holding':   'Todos',
        'ho_empleador': 'Todos',
        'ho_protocolo': 'Todos',
        'ho_region':    'Todas',
        'ho_anexo':     'Todos',
        'ho_tipo':      'Todas',
        'ho_mes':       'Todos',
        'ho_faena_cod': 'Todos',
        'ho_maritimo':  'Todos',
    }
    for k, v in _defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

    # Reset pendiente (del botón) — ejecutar ANTES de cualquier widget
    if st.session_state.get('_ho_reset', False):
        for k, v in _defaults.items():
            st.session_state[k] = v
        st.session_state['_ho_reset'] = False

    # ── 2. Definición de filtros ──────────────────────────────────────────────
    # (key_session, columna_df, valor_excluido, valor_todos)
    _defs = [
        ('ho_gerente',   'Gerencia Nacional', 'Sin Gerente',        'Todos'),
        ('ho_gerencia_local', 'Gerencia',             'Sin Gerencia Local', 'Todos'),
        ('ho_holding',   'Holding',                        'Sin Holding',        'Todos'),
        ('ho_empleador', 'Nombre empleador',               'Sin Empleador',   'Todos'),
        ('ho_protocolo', 'Protocolo',                      'Sin Protocolo',   'Todos'),
        ('ho_region',    'Region Sucursal',                'Sin Región',      'Todas'),
        ('ho_anexo',     'AnexoSUSESO',                    'Sin Información', 'Todos'),
        ('ho_tipo',      'tipo',                           None,              'Todas'),
        ('ho_mes',       'mes_nombre',                     None,              'Todos'),
    ]
    if 'Faena Codelco' in _base.columns:
        _defs.append(('ho_faena_cod', 'Faena Codelco', 'Sin Faena', 'Todos'))
    if 'Faena Marítimo - Portuaria' in _base.columns:
        _defs.append(('ho_maritimo', 'Faena Marítimo - Portuaria', 'Sin Información', 'Todos'))

    # ── 3. Funciones auxiliares ───────────────────────────────────────────────
    def _sin_uno(excluir_key):
        """Retorna _base filtrado por TODOS los filtros excepto el indicado."""
        dff = _base
        for key, col, _, all_val in _defs:
            if key == excluir_key:
                continue
            val = st.session_state.get(key, all_val)
            if val != all_val and col in dff.columns:
                dff = dff[dff[col] == val]
        return dff

    def _opciones(key, col, excl_val):
        dff = _sin_uno(key)
        if col not in dff.columns:
            return []
        vals = dff[col].dropna().unique()
        if excl_val:
            vals = [x for x in vals if x != excl_val]
        return sorted(vals)

    # ── 4. Pase de validación ANTES de renderizar widgets ─────────────────────
    # Si un valor activo ya no aparece en las opciones disponibles (porque
    # otro filtro lo excluyó), se resetea a "Todos" automáticamente.
    # Se itera hasta estabilidad (máx. N veces).
    for _ in range(len(_defs)):
        changed = False
        for key, col, excl_val, all_val in _defs:
            val = st.session_state.get(key, all_val)
            if val == all_val:
                continue
            available = _opciones(key, col, excl_val)
            if val not in available:
                st.session_state[key] = all_val
                changed = True
        if not changed:
            break

    # ── 5. Widgets con key= (session_state ya está limpio y consistente) ──────
    meses_espanol = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                     'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']

    gerente = st.sidebar.selectbox(
        "Gerencia Nacional",
        ['Todos'] + _opciones('ho_gerente', 'Gerencia Nacional', 'Sin Gerente'),
        key='ho_gerente'
    )
    gerencia_local = st.sidebar.selectbox(
        "Gerencia Local",
        ['Todos'] + _opciones('ho_gerencia_local', 'Gerencia', 'Sin Gerencia Local'),
        key='ho_gerencia_local'
    )
    holding = st.sidebar.selectbox(
        "Holding",
        ['Todos'] + _opciones('ho_holding', 'Holding', 'Sin Holding'),
        key='ho_holding'
    )
    nombre_empleador = st.sidebar.selectbox(
        "Nombre empleador",
        ['Todos'] + _opciones('ho_empleador', 'Nombre empleador', 'Sin Empleador'),
        key='ho_empleador'
    )
    protocolo = st.sidebar.selectbox(
        "Protocolo o Programa",
        ['Todos'] + _opciones('ho_protocolo', 'Protocolo', 'Sin Protocolo'),
        key='ho_protocolo'
    )
    region = st.sidebar.selectbox(
        "Región",
        ['Todas'] + _opciones('ho_region', 'Region Sucursal', 'Sin Región'),
        key='ho_region'
    )
    anexo_suseso = st.sidebar.selectbox(
        "Anexo 4 - Protocolos Ministeriales o Anexo 5 No Ministerial",
        ['Todos'] + _opciones('ho_anexo', 'AnexoSUSESO', 'Sin Información'),
        key='ho_anexo'
    )
    tipo = st.sidebar.selectbox(
        "Tipo de Evaluación",
        ['Todas'] + _opciones('ho_tipo', 'tipo', None),
        key='ho_tipo'
    )
    # Mes: orden natural de meses
    meses_disp = [m for m in meses_espanol if m in _opciones('ho_mes', 'mes_nombre', None)]
    mes = st.sidebar.selectbox(
        "Mes",
        ['Todos'] + meses_disp,
        key='ho_mes'
    )

    # Faenas condicionales
    if 'Faena Codelco' in _base.columns:
        faena_codelco = st.sidebar.selectbox(
            "Faena Codelco",
            ['Todos'] + _opciones('ho_faena_cod', 'Faena Codelco', 'Sin Faena'),
            key='ho_faena_cod'
        )
    else:
        faena_codelco = 'Todos'

    if 'Faena Marítimo - Portuaria' in _base.columns:
        maritimo_portuario = st.sidebar.selectbox(
            "Faena Marítimo - Portuaria",
            ['Todos'] + _opciones('ho_maritimo', 'Faena Marítimo - Portuaria', 'Sin Información'),
            key='ho_maritimo'
        )
    else:
        maritimo_portuario = 'Todos'

    # ── 6. Resultado final ────────────────────────────────────────────────────
    df_filtrado = _base.copy()
    for key, col, _, all_val in _defs:
        val = st.session_state.get(key, all_val)
        if val != all_val and col in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado[col] == val]

    # Contador y reseteo
    st.sidebar.markdown("---")
    _pref = []
    if solo_ep and _ep_disponible_sidebar:
        _pref.append("solo CT con EP")
    if solo_vigentes and _vig_disponible:
        _pref.append("solo CT vigentes")
    if solo_pendiente:
        _pref.append("detalle solo pendiente")
    st.sidebar.caption(
        f"🔎 **{len(df_filtrado):,}** registros con los filtros actuales"
        + (f" · {' · '.join(_pref)}" if _pref else "")
    )

    if st.sidebar.button("🔄 Resetear Filtros"):
        st.session_state['_ho_reset'] = True
        st.rerun()

    # df_seg: seguimiento filtrado — alimenta "Fuera de Programa", Vigilancia de
    # Salud y las realizadas fuera de programa que suman al avance del Tab 1.
    df_seg = (aplicar_filtros(df_seg_raw, anexo_suseso, protocolo, region, tipo, mes,
                              faena_codelco, gerente, maritimo_portuario, holding, nombre_empleador)
              if not df_seg_raw.empty else pd.DataFrame())

    # Los mismos pre-filtros del sidebar deben regir el seguimiento, y con el
    # MISMO criterio por ID-CT: si no, el avance mezcla universos (realizadas de
    # centros que el toggle ya excluyó de la programación).
    if not df_seg.empty and _id_col_ct in df_seg.columns:
        _ids_seg = norm_id_ct(df_seg[_id_col_ct])
        if solo_ep and _ep_disponible_sidebar:
            df_seg = df_seg[_ids_seg.isin(_ids_con_ep)]
            _ids_seg = norm_id_ct(df_seg[_id_col_ct])
        if solo_vigentes and _vig_disponible:
            df_seg = df_seg[~_ids_seg.isin(_ids_no_vigentes)]

    # Métricas
    col1, col2, col3, col4 = st.columns(4)
    
    total_evaluaciones = contar_evaluaciones(df_filtrado, protocolo)
    df_cuali = df_filtrado[df_filtrado['tipo'] == 'Cualitativa']
    df_cuanti = df_filtrado[df_filtrado['tipo'] == 'Cuantitativa']
    cuali_count = contar_evaluaciones(df_cuali, protocolo)
    cuanti_count = contar_evaluaciones(df_cuanti, protocolo)
    
    with col1:
        label = "Total Centros de Trabajo" if (protocolo != 'Todos' and es_protocolo_plaguicidas(protocolo)) else "Total Evaluaciones"
        st.metric(label, f"{total_evaluaciones:,}")
    
    with col2:
        st.metric("Cualitativas", f"{cuali_count:,}")
    
    with col3:
        st.metric("Cuantitativas", f"{cuanti_count:,}")
    
    with col4:
        if len(df_filtrado) > 0:
            mes_counts = df_filtrado['mes_nombre'].value_counts()
            if len(mes_counts) > 0:
                mes_max = mes_counts.idxmax()
                cantidad_max = mes_counts.max()
                st.metric("Mes con Mayor Carga", f"{mes_max}", f"{cantidad_max:,} eval.")
            else:
                st.metric("Mes con Mayor Carga", "N/A")
        else:
            st.metric("Mes con Mayor Carga", "N/A")
    
    st.markdown("---")

    # ── Preparación de datos compartidos entre tabs ──────────────────────────
    # 'Realizada - no programada': la fila está programada, pero para otra evaluación (p. ej. sólo la
    # cuantitativa o sólo vigilancia de salud). Para el avance cuenta igual que fuera de programa.
    ESTADOS_FUERA = {'Realizada - fuera de programa', 'Realizada - no programada'}
    _id_col_tab   = 'Identificador único (ID) centro de trabajo (CT)'

    # Evaluaciones fuera del programa: usa df_seg (ya filtrado por sidebar)
    # Incluye las etiquetas de ESTADOS_FUERA y las filas con Es_Programado='No'
    if not df_seg.empty:
        _mask_fuera = (
            df_seg.get('Estado Cualitativa', pd.Series(dtype=str)).isin(ESTADOS_FUERA) |
            df_seg.get('Estado Cuantitativa', pd.Series(dtype=str)).isin(ESTADOS_FUERA) |
            (df_seg.get('Es_Programado', pd.Series(dtype=str)) == 'No')
        )
        df_fuera_prog = df_seg[_mask_fuera].copy()
    else:
        df_fuera_prog = pd.DataFrame()

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📊 Programación y Avance", "📋 Fuera de Programa", "🏥 Vigilancia de Salud", "🔬 Denuncias EP",
        "🧾 SIGECO e IPHO"
    ])

    with tab1:
        # ── Avance de seguimiento ───────────────────────────────────────────
        # Fuente única: df_filtrado (= df_maestro ya filtrado por el sidebar).
        # Métricas y tabla comparten exactamente el mismo universo de datos.
        if 'Estado Cualitativa' in df_filtrado.columns:
            df_cuali  = df_filtrado[df_filtrado['tipo'] == 'Cualitativa']
            df_cuanti = df_filtrado[df_filtrado['tipo'] == 'Cuantitativa']

            # ── Realizadas del programa (excluye ESTADOS_FUERA) ──────────────
            mask_real_c = (df_cuali['Estado Cualitativa'].str.startswith('Realizada', na=False) &
                           ~df_cuali['Estado Cualitativa'].isin(ESTADOS_FUERA))
            mask_real_q = (df_cuanti['Estado Cuantitativa'].str.startswith('Realizada', na=False) &
                           ~df_cuanti['Estado Cuantitativa'].isin(ESTADOS_FUERA))
            rc_prog_t1 = int(mask_real_c.sum())
            rq_prog_t1 = int(mask_real_q.sum())

            # ── Justificadas (Anexo 14, Tabla N°1): la evaluación programada ya no se ejecuta y la
            # desviación queda justificada, así que no es trabajo pendiente. Son todos los
            # 'No aplica - …': empresa / CT no vigente (códigos 3 y 5, maestro), IPHO de ausencia
            # o CT caduco ('… (IPHO)') y cualitativa de sílice con ausencia ('… (cualitativa)', código 4).
            mask_just_c = df_cuali['Estado Cualitativa'].str.startswith('No aplica - ', na=False)
            mask_just_q = df_cuanti['Estado Cuantitativa'].str.startswith('No aplica - ', na=False)
            just_c, just_q = int(mask_just_c.sum()), int(mask_just_q.sum())
            _est_just = pd.concat([df_cuali.loc[mask_just_c, 'Estado Cualitativa'],
                                   df_cuanti.loc[mask_just_q, 'Estado Cuantitativa']])
            just_ipho  = int(_est_just.str.endswith('(IPHO)').sum())
            just_cuali = int(_est_just.str.endswith('(cualitativa)').sum())
            just_vig   = len(_est_just) - just_ipho - just_cuali

            # ── Documento en trámite: lo realizado o justificado que aún no es oficial
            # (SIGECO sin visar o enviado a firma; ISTProd sin documento).
            _hay_doc = {'Estado Documento Cualitativa', 'Estado Documento Cuantitativa',
                        'IPHO - Estado Documento'} <= set(df_filtrado.columns)
            if _hay_doc:
                tram_real = int(doc_en_tramite(df_cuali.loc[mask_real_c, 'Estado Documento Cualitativa']).sum()
                                + doc_en_tramite(df_cuanti.loc[mask_real_q, 'Estado Documento Cuantitativa']).sum())
                tram_just = int(doc_en_tramite(pd.concat([
                    df_cuali.loc[df_cuali['Estado Cualitativa'].str.endswith('(IPHO)', na=False), 'IPHO - Estado Documento'],
                    df_cuanti.loc[df_cuanti['Estado Cuantitativa'].str.endswith('(IPHO)', na=False), 'IPHO - Estado Documento']])).sum())

            # (rc_fuera_t1 / rq_fuera_t1 / rt_total_t1 se calculan más abajo,
            #  tras pend_t1, con scope exacto de IDs de df_filtrado)

            # ── Atrasadas ────────────────────────────────────────────────────
            pa_c  = int((df_cuali['Estado Cualitativa'] == 'Pendiente atrasada').sum())
            pa_q  = int((df_cuanti['Estado Cuantitativa'] == 'Pendiente atrasada').sum())
            pa_t1 = pa_c + pa_q

            es_plag_t1 = protocolo != 'Todos' and es_protocolo_plaguicidas(protocolo)
            if es_plag_t1:
                id_col_p  = 'Identificador único (ID) centro de trabajo (CT)'
                pt_t1     = int(df_filtrado[id_col_p].nunique())
                rt_t1     = int(df_filtrado[mask_real_c.reindex(df_filtrado.index, fill_value=False)][id_col_p].nunique())
                pend_cuali_t1 = pend_cuanti_t1 = None
                # Plaguicidas se cuenta por CT: un CT con algo realizado ya no resta como justificado
                just_t1 = len(set(df_cuali.loc[mask_just_c, id_col_p]) - set(df_cuali.loc[mask_real_c, id_col_p]))
            else:
                # Denominadores = filas de df_filtrado por tipo (misma fuente que la tabla)
                pt_t1          = cuali_count + cuanti_count
                rt_t1          = rc_prog_t1 + rq_prog_t1
                pend_cuali_t1  = cuali_count - rc_prog_t1 - just_c
                pend_cuanti_t1 = cuanti_count - rq_prog_t1 - just_q
                just_t1        = just_c + just_q

            pend_t1 = pt_t1 - rt_t1 - just_t1

            # 'No programada' (antes 'No aplica'): se aceptan ambas mientras la hoja trae la etiqueta antigua
            no_aplica_c  = int(df_cuali['Estado Cualitativa'].isin(['No aplica', 'No programada']).sum())
            no_aplica_q  = int(df_cuanti['Estado Cuantitativa'].isin(['No aplica', 'No programada']).sum())
            no_aplica_t1 = no_aplica_c + no_aplica_q
            solo_vs_c    = int((df_cuali['Estado Cualitativa']  == 'Sólo VS - sin eval ambiental').sum())
            solo_vs_q    = int((df_cuanti['Estado Cuantitativa'] == 'Sólo VS - sin eval ambiental').sum())
            solo_vs_t1   = solo_vs_c + solo_vs_q
            # % Avance sobre lo exigible: lo justificado por Anexo 14 sale del denominador. Así el
            # avance no depende de si se miran o no los CT no vigentes (todos sus pendientes son
            # código 3 / 5). Sobre todo lo programado queda como referencia.
            pt_exig_t1   = pt_t1 - no_aplica_t1 - just_t1
            pct_t1       = round(rt_t1 / pt_exig_t1 * 100, 1) if pt_exig_t1 > 0 else 0
            pct_bruto_t1 = round(rt_t1 / pt_t1 * 100, 1) if pt_t1 > 0 else 0

                # Fuera del programa: usa df_fuera_prog pre-calculado antes de los tabs
            rc_fuera_t1 = int(df_fuera_prog['Estado Cualitativa'].isin(ESTADOS_FUERA).sum()) if not df_fuera_prog.empty and 'Estado Cualitativa' in df_fuera_prog.columns else 0
            rq_fuera_t1 = int(df_fuera_prog['Estado Cuantitativa'].isin(ESTADOS_FUERA).sum()) if not df_fuera_prog.empty and 'Estado Cuantitativa' in df_fuera_prog.columns else 0
            rt_total_t1 = rt_t1 + rc_fuera_t1 + rq_fuera_t1

            st.markdown("##### ✅ Avance del seguimiento")
            a1, a2, a3, a4 = st.columns(4)
            a1.metric("Realizadas", f"{rt_total_t1:,}")
            with a2:
                st.metric("Cuali. del programa",       f"{rc_prog_t1:,}", f"de {cuali_count:,} programadas")
                if rc_fuera_t1 > 0:
                    st.metric("Cuali. fuera del programa", f"{rc_fuera_t1:,}")
            with a3:
                st.metric("Cuanti. del programa",      f"{rq_prog_t1:,}", f"de {cuanti_count:,} programadas")
                if rq_fuera_t1 > 0:
                    st.metric("Cuanti. fuera del programa", f"{rq_fuera_t1:,}")
            a4.metric("% Avance", f"{pct_t1}%",
                      help="Realizadas del programa ÷ (programadas − justificadas por Anexo 14: códigos 3, 4 y 5).")

            # El seguimiento trae una fila por CT y agente, y una misma IPHO se abre en varios
            # agentes (metales, plaguicidas): se cuenta una vez por CT, fecha y fuente.
            if not df_seg.empty and 'IPHO - Resultado' in df_seg.columns:
                _doc_ipho = [_id_col_tab, 'IPHO - Fecha', 'IPHO - Fuente']
                _con_ipho = df_seg[df_seg['IPHO - Resultado'].notna()]
                _justifica = (_con_ipho['Es_Programado'].eq('Sí')
                              & (_con_ipho['Estado Cualitativa'].str.endswith('(IPHO)', na=False)
                                 | _con_ipho['Estado Cuantitativa'].str.endswith('(IPHO)', na=False)))
                i1, i2, _, _ = st.columns(4)
                i1.metric("IPHO realizadas", f"{len(_con_ipho.drop_duplicates(_doc_ipho)):,}",
                          help="Última IPHO desde el 01-01-2025 de los centros y agentes presentes en el "
                               "seguimiento. Cada IPHO cuenta una vez, aunque abarque varios agentes.")
                i2.metric("IPHO que justifican programadas",
                          f"{len(_con_ipho[_justifica].drop_duplicates(_doc_ipho)):,}",
                          f"{just_ipho:,} evaluaciones",
                          help="IPHO de ausencia o CT caduco que descartan evaluaciones programadas. "
                               "No incluye el código 12, que sigue pendiente.")

            st.progress(pct_t1 / 100)
            _extras = []
            if just_t1 + no_aplica_t1 > 0:
                _extras.append(f"Sobre todo lo programado, sin descontar justificadas: **{pct_bruto_t1}%**")
            if solo_vs_t1 > 0:
                _extras.append(f"Sólo VS sin eval ambiental: **{solo_vs_t1:,}**")
            if _extras:
                st.caption("  |  ".join(_extras))
            if _hay_doc and (df_filtrado['Estado Documento Cualitativa'].notna().any()
                             or df_filtrado['Estado Documento Cuantitativa'].notna().any()):
                st.caption(f"📄 Con documento en trámite (SIGECO sin visar o enviado a firma, o ISTProd sin documento): "
                           f"**{tram_real:,}** realizadas del programa · **{tram_just:,}** justificadas por IPHO")

            # Cálculo a la vista: programadas − realizadas = sin realizar;
            # sin realizar − justificadas (Anexo 14) = lo que de verdad queda por ejecutar.
            st.markdown("##### 📌 Trabajo pendiente")
            b1, b2, b3, b4, b5 = st.columns(5)
            _ayuda_just = ("Desviación justificada según el Anexo 14 (Tabla N°1): empresa o CT no vigente "
                           "(códigos 3 y 5), IPHO de ausencia o CT caduco, o cualitativa de sílice con "
                           "ausencia (código 4). Ya no hay que ejecutarlas.")
            if pend_cuali_t1 is None:   # Plaguicidas se cuenta por CT, sin separar por tipo
                b1.metric("Cuali. sin realizar", "—")
                b2.metric("Cuanti. sin realizar", "—")
                b3.metric("Justificadas (Anexo 14)", f"{just_t1:,}", help=_ayuda_just)
                b4.metric("Quedan por ejecutar", f"{pend_t1:,}")
            else:
                b1.metric("Cuali. sin realizar", f"{cuali_count - rc_prog_t1:,}",
                          f"{cuali_count:,} − {rc_prog_t1:,} realizadas", delta_color="off")
                b2.metric("Cuanti. sin realizar", f"{cuanti_count - rq_prog_t1:,}",
                          f"{cuanti_count:,} − {rq_prog_t1:,} realizadas", delta_color="off")
                _por = [f"{n:,} {t}" for n, t in ((just_ipho, 'IPHO'), (just_vig, 'no vigentes'),
                                                   (just_cuali, 'cualitativa')) if n]
                b3.metric("Justificadas (Anexo 14)", f"{just_t1:,}",
                          " · ".join(_por) or None, delta_color="off", help=_ayuda_just)
                b4.metric("Quedan por ejecutar", f"{pend_t1:,}",
                          f"{pend_cuali_t1:,} cuali. · {pend_cuanti_t1:,} cuanti.", delta_color="off",
                          help="Sin realizar menos las justificadas (Anexo 14).")
            b5.metric("Atrasadas", f"{pa_t1:,}", f"{pa_c:,} cuali. · {pa_q:,} cuanti.", delta_color="off",
                      help="Parte de lo que queda por ejecutar con la fecha programada ya vencida.")
            st.markdown("---")

        # ── Programación mensual vs realizado ───────────────────────────────
        fig_barras = grafico_programado_vs_realizado(df_filtrado, protocolo)
        if fig_barras:
            st.plotly_chart(fig_barras, use_container_width=True)
            with st.expander("📋 Ver Detalle de Evaluaciones", expanded=True):
                mostrar_resumen_detallado(
                    solo_por_ejecutar(df_filtrado, protocolo, ESTADOS_FUERA) if solo_pendiente else df_filtrado,
                    protocolo, seccion='tab1')
        else:
            st.warning("No hay datos para mostrar con los filtros seleccionados")

    with tab2:
        st.markdown("#### Evaluaciones Fuera de Programa")
        if df_fuera_prog.empty:
            st.info("No hay evaluaciones fuera de programa para los filtros actuales.")
        else:
            fp_cuali  = int(df_fuera_prog['Estado Cualitativa'].isin(ESTADOS_FUERA).sum()) if 'Estado Cualitativa' in df_fuera_prog.columns else 0
            fp_cuanti = int(df_fuera_prog['Estado Cuantitativa'].isin(ESTADOS_FUERA).sum()) if 'Estado Cuantitativa' in df_fuera_prog.columns else 0
            f1, f2, f3, f4 = st.columns(4)
            f1.metric("Total fuera de programa", f"{fp_cuali + fp_cuanti:,}")
            f2.metric("Cualitativas", f"{fp_cuali:,}")
            f3.metric("Cuantitativas", f"{fp_cuanti:,}")
            if 'Fuente Evaluación Cualitativa' in df_fuera_prog.columns:
                fp_sigeco = int((df_fuera_prog['Estado Cualitativa'].isin(ESTADOS_FUERA)
                                 & df_fuera_prog['Fuente Evaluación Cualitativa'].isin(['SIGECO', 'ambas'])).sum())
                f4.metric("Cualitativas: filas con SIGECO", f"{fp_sigeco:,}")
            st.markdown("---")

            # Columnas equivalentes a "Listado Completo de Evaluaciones"
            # df_fuera_prog viene de df_seg_raw → nombres distintos en algunos campos
            df_fp = df_fuera_prog.copy()

            # Fecha real: coalesce cuali → cuanti (sustituto de fecha programada)
            col_fc_fp = 'Fecha de Evaluación Cualitativa 2026'
            col_fq_fp = 'Fecha de Evaluación Cuantitativa 2026'
            if col_fc_fp in df_fp.columns and col_fq_fp in df_fp.columns:
                df_fp['_fecha_real'] = df_fp[col_fc_fp].fillna(df_fp[col_fq_fp])
            elif col_fc_fp in df_fp.columns:
                df_fp['_fecha_real'] = df_fp[col_fc_fp]
            elif col_fq_fp in df_fp.columns:
                df_fp['_fecha_real'] = df_fp[col_fq_fp]
            else:
                df_fp['_fecha_real'] = pd.NaT

            # Tipo derivado del estado
            def _tipo_fuera(row):
                ec = str(row.get('Estado Cualitativa', '') or '')
                eq = str(row.get('Estado Cuantitativa', '') or '')
                if ec in ESTADOS_FUERA and eq in ESTADOS_FUERA:
                    return 'Cualitativa / Cuantitativa'
                elif ec in ESTADOS_FUERA:
                    return 'Cualitativa'
                elif eq in ESTADOS_FUERA:
                    return 'Cuantitativa'
                return 'Desconocido'
            df_fp['_tipo'] = df_fp.apply(_tipo_fuera, axis=1)

            # Mapeo de columnas: (col_en_df_seg_raw, nombre_display)
            # Mismo orden que Listado Completo de Evaluaciones
            _agente_col = 'AGENTE' if 'AGENTE' in df_fp.columns else 'Agente'
            _ger_col    = 'Gerencia Nacional' if 'Gerencia Nacional' in df_fp.columns else 'Gerencia'
            _nom_col    = 'Nombre Empleador' if 'Nombre Empleador' in df_fp.columns else 'Nombre empleador'
            _rut_col    = 'RUT Empleador o Rut trabajador(a)' if 'RUT Empleador o Rut trabajador(a)' in df_fp.columns else 'Rut Empleador o Rut trabajador(a)'

            _col_map = [
                ('_fecha_real',   'Fecha real'),
                ('_tipo',         'Tipo'),
                (_ger_col,        'Gerente Nacional'),
                ('Gerencia',      'Gerencia Local'),
                ('Region Sucursal','Región'),
                (_rut_col,        'Rut Empleador o Rut trabajador(a)'),
                (_nom_col,        'Nombre empleador'),
                (_id_col_tab,     'Identificador único (ID) centro de trabajo (CT)'),
                (_agente_col,     'Agente'),
                ('Protocolo',     'Protocolo'),
                ('Comuna CT',     'Comuna'),
                ('Nivel de Riesgo','Nivel de Riesgo'),
                ('AnexoSUSESO',   'Anexo SUSESO'),
                ('Estado Cualitativa',               'Estado Cuali.'),
                (col_fc_fp,                          'Fecha real Cuali.'),
                ('Estado Cuantitativa',              'Estado Cuanti.'),
                (col_fq_fp,                          'Fecha real Cuanti.'),
                ('Fuente Evaluación Cualitativa',    'Fuente Cuali.'),
                ('Estado Documento Cualitativa',     'Estado doc. cuali.'),
                ('Estado Documento Cuantitativa',    'Estado doc. cuanti.'),
            ]
            _src_cols  = [s for s, _ in _col_map if s in df_fp.columns]
            _disp_cols = [d for s, d in _col_map if s in df_fp.columns]

            df_fp_show = df_fp[_src_cols].copy()
            df_fp_show.columns = _disp_cols

            for col in ['Fecha real', 'Fecha real Cuali.', 'Fecha real Cuanti.']:
                if col in df_fp_show.columns and pd.api.types.is_datetime64_any_dtype(df_fp_show[col]):
                    df_fp_show[col] = df_fp_show[col].dt.strftime('%d-%m-%Y')

            df_fp_show = df_fp_show.sort_values('Fecha real', na_position='last')
            st.dataframe(df_fp_show, use_container_width=True, height=450, hide_index=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine='openpyxl') as writer:
                df_fp_show.to_excel(writer, index=False, sheet_name='Fuera_de_Programa')
            st.download_button(
                label="📥 Descargar en Excel",
                data=buf.getvalue(),
                file_name=f'fuera_de_programa_{datetime.now().strftime("%Y%m%d")}.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                key='download_fuera_prog'
            )

    with tab3:
        if df_seg.empty:
            st.info("Sin datos de seguimiento disponibles.")
        else:
            st.markdown("#### Vigilancia de Salud — Evaluados 2026")
            COL_VS = 'Fecha de Evaluación Vigilancia de Salud 2026'
            COL_H  = 'Número de trabajadores evaluados 2026 Hombres'
            COL_M  = 'Número de trabajadores evaluados 2026 Mujeres'
            df_vs = df_seg[df_seg[COL_VS].notna()].copy() if COL_VS in df_seg.columns else pd.DataFrame()
            v1, v2, v3 = st.columns(3)
            v1.metric("Registros con VS", f"{len(df_vs):,}")
            if COL_H in df_vs.columns and not df_vs.empty:
                total_h = pd.to_numeric(df_vs[COL_H], errors='coerce').sum()
                total_m = pd.to_numeric(df_vs[COL_M], errors='coerce').sum() if COL_M in df_vs.columns else 0
                v2.metric("Trabajadores evaluados H", f"{int(total_h):,}")
                v3.metric("Trabajadoras evaluadas M", f"{int(total_m):,}")
            if not df_vs.empty:
                cols_show = [c for c in ['Region Sucursal', 'Nombre Empleador',
                                          'Identificador único (ID) centro de trabajo (CT)',
                                          'Protocolo', 'Agente', # Solo nombres legibles
                                          COL_VS, COL_H, COL_M, 'Observaciones']
                             if c in df_vs.columns]
                df_vs_show = df_vs[cols_show].copy()
                if COL_VS in df_vs_show.columns:
                    df_vs_show[COL_VS] = df_vs_show[COL_VS].dt.strftime('%d-%m-%Y')
                st.dataframe(df_vs_show, use_container_width=True, height=400, hide_index=True)
            else:
                st.info("No hay registros de Vigilancia de Salud en el seguimiento.")

    with tab5:
        mostrar_sigeco_ipho(df_seg)

    with tab4:
        _EP_COLS =['EP_Hipoacusia', 'EP_Silicosis', 'EP_Metales', 'EP_Plaguicidas', 'EP_Total']
        _id_col  = 'Identificador único (ID) centro de trabajo (CT)'
        _ep_pivot_ok   = all(c in df_filtrado.columns for c in _EP_COLS) and not df_filtrado.empty
        _ep_detalle_ok = not df_ep_detalle.empty and 'Agente de Riesgo' in df_ep_detalle.columns and 'ID-CT' in df_ep_detalle.columns

        if not _ep_pivot_ok:
            st.info("Los datos de EP no están disponibles aún. Ejecuta el procesador HO para enriquecer el seguimiento con historial de EP.")
        else:
            # IDs presentes en el programa con los filtros actuales del sidebar
            _ids_programa = set(
                df_filtrado[_id_col].str.strip().str.upper().dropna()
            ) if _id_col in df_filtrado.columns else set()

            # Convertir columnas EP a numérico
            for col in _EP_COLS:
                df_filtrado[col] = pd.to_numeric(df_filtrado[col], errors='coerce').fillna(0).astype(int)

            # Pivot basado en df_filtrado (respeta filtros del sidebar)
            _emp_col = 'Nombre empleador'
            _suc_col = 'NOMBRE SUCURSAL'
            _reg_col = 'Region Sucursal'
            _id_cols = [c for c in [_id_col, _emp_col, _suc_col, _reg_col] if c in df_filtrado.columns]

            df_ep_pivot_tab = (
                df_filtrado[_id_cols + _EP_COLS]
                .drop_duplicates(subset=[_id_col] if _id_col in _id_cols else _id_cols[:1])
                .query('EP_Total > 0')
                .sort_values('EP_Total', ascending=False)
                .reset_index(drop=True)
            )

            # ── Métricas ───────────────────────────────────────────────────
            _total_empresas = len(df_ep_pivot_tab)
            _total_casos    = int(df_ep_pivot_tab['EP_Total'].sum())
            _agente_max     = max(
                ['EP_Hipoacusia', 'EP_Silicosis', 'EP_Metales', 'EP_Plaguicidas'],
                key=lambda c: df_ep_pivot_tab[c].sum()
            ).replace('EP_', '') if _total_casos > 0 else '—'

            mc1, mc2, mc3 = st.columns(3)
            mc1.metric("Empresas con EP en programa", _total_empresas)
            mc2.metric("Total casos EP (2019-2025)", f"{_total_casos:,}")
            mc3.metric("Agente más frecuente", _agente_max)

            # ── Explorador interactivo de casos ────────────────────────────
            st.subheader("🔍 Explorador de casos EP")

            if not _ep_detalle_ok:
                st.info("El detalle de casos no está disponible aún. Se generará en la próxima ejecución del procesador.")
            else:
                # Restringir detalle a ID-CTs del programa actual (con filtros del sidebar)
                _det = df_ep_detalle[
                    df_ep_detalle['ID-CT'].str.strip().str.upper().isin(_ids_programa)
                ].copy() if _ids_programa else df_ep_detalle.copy()

                _empresas_det = ['Todos'] + sorted(_det['RAZON SOCIAL'].dropna().unique().tolist())
                _agentes_det  = ['Todos'] + sorted(_det['Agente de Riesgo'].dropna().unique().tolist())

                ecol1, ecol2, ecol3 = st.columns([2, 2, 1])
                with ecol1:
                    _buscar = st.text_input("🔎 Buscar empresa", placeholder="Escribe para filtrar...", key="ep_buscar")
                    _emp_opciones = [e for e in _empresas_det if _buscar.lower() in e.lower()] if _buscar else _empresas_det
                    _emp_sel = st.selectbox("Empresa", _emp_opciones if _emp_opciones else _empresas_det, key="ep_empresa")

                with ecol2:
                    if _emp_sel == 'Todos':
                        _suc_opciones = ['Todas']
                    else:
                        _suc_opciones = ['Todas'] + sorted(
                            _det[_det['RAZON SOCIAL'] == _emp_sel]['F.GLS_NOM_SUC'].dropna().unique().tolist()
                        )
                    _suc_sel = st.selectbox("Sucursal", _suc_opciones, key="ep_sucursal")

                with ecol3:
                    _agente_det_sel = st.selectbox("Agente de Riesgo", _agentes_det, key="ep_agente_det")

                # Aplicar filtros al detalle restringido
                _filtro_det = _det.copy() if _emp_sel == 'Todos' else _det[_det['RAZON SOCIAL'] == _emp_sel].copy()
                if _suc_sel != 'Todas':
                    _filtro_det = _filtro_det[_filtro_det['F.GLS_NOM_SUC'] == _suc_sel]
                if _agente_det_sel != 'Todos':
                    _filtro_det = _filtro_det[_filtro_det['Agente de Riesgo'] == _agente_det_sel]

                st.caption(f"Empresa: {_emp_sel} | Sucursal: {_suc_sel} | **{len(_filtro_det):,} casos encontrados**")

                _cols_show = [c for c in [
                    'RAZON SOCIAL', 'F.GLS_NOM_SUC', 'PERIODO', 'Agente de Riesgo',
                    'Descripcion CAUSAL CONSULTA', 'Circunstancia',
                    'Descripcion NATURALEZA LESION', 'DIAGNOSTICO ALTA'
                ] if c in _filtro_det.columns]
                st.dataframe(_filtro_det[_cols_show].reset_index(drop=True), use_container_width=True, height=400, hide_index=True)

            # ── Tabla resumen por empresa ──────────────────────────────────
            st.markdown("---")
            with st.expander("📊 Resumen por empresa (conteos)", expanded=False):
                _agente_sel_pivot = st.selectbox(
                    "Filtrar por agente",
                    ["Todos", "Hipoacusia", "Silicosis", "Metales", "Plaguicidas"],
                    key="ep_agente_pivot"
                )
                if _agente_sel_pivot != "Todos":
                    _col_filtro = f'EP_{_agente_sel_pivot}'
                    df_ep_show  = df_ep_pivot_tab[df_ep_pivot_tab[_col_filtro] > 0].sort_values(_col_filtro, ascending=False).reset_index(drop=True)
                else:
                    df_ep_show = df_ep_pivot_tab.copy()
                st.dataframe(df_ep_show, use_container_width=True, height=400, hide_index=True)

            st.caption(
                "Fuente: Reporte EP 2019-2025. "
                "Los casos corresponden al período histórico completo, no solo 2026. "
                "Solo se muestran empresas del programa HO actual con EP_Total > 0."
            )

    st.markdown("---")
    st.caption("Versión Producción - Preparado por Diego Vicente Contreras")

except Exception as e:
    st.error(f"❌ Error al cargar o procesar los datos: {str(e)}")
    st.exception(e)
    
    # Información de debug
    with st.expander("🔍 Información de Debug"):
        try:
            url_sheet = st.secrets["gsheets"]["url"]
            st.write("**Fuente de datos:** Google Sheets")
            st.write("**URL configurada:**", url_sheet)
            st.write("**URL de exportación:**", construir_url_exportacion(url_sheet))
        except Exception:
            st.write("No se pudo leer la configuración de secrets.toml")

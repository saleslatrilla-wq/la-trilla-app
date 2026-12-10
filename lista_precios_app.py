import streamlit as st
import pandas as pd
import json
from datetime import datetime
import xml.etree.ElementTree as ET
from io import BytesIO
import re
import hmac
import unicodedata
import base64
import streamlit.components.v1 as components
import time
from gspread.exceptions import APIError, WorksheetNotFound
from gspread.utils import rowcol_to_a1

st.set_page_config(page_title="La Trilla - Lista de Precios", layout="wide", page_icon="📋")

# ===================== CONEXIÓN A GOOGLE SHEETS =====================
spreadsheet = st.session_state.google_spreadsheet

def _retry(fn, *args, **kwargs):
    """Reintenta ante límites de cuota (429) o errores temporales de Google."""
    for intento in range(4):
        try:
            return fn(*args, **kwargs)
        except APIError as e:
            status = getattr(getattr(e, "response", None), "status_code", None)
            if status in (429, 500, 502, 503) and intento < 3:
                time.sleep(2 ** (intento + 1))
                continue
            raise

def _get_ws(sheet_name, create=True):
    try:
        return _retry(spreadsheet.worksheet, sheet_name)
    except WorksheetNotFound:
        if not create:
            return None
        return _retry(spreadsheet.add_worksheet, title=sheet_name, rows=1000, cols=20)

def _ensure_size(ws, rows, cols):
    if ws.row_count < rows or ws.col_count < cols:
        _retry(ws.resize, rows=max(ws.row_count, rows + 50), cols=max(ws.col_count, cols))

def load_sheet(sheet_name):
    # Si la lectura falla NO se devuelve una tabla vacía (eso terminaba sobreescribiendo la hoja al guardar).
    try:
        ws = _get_ws(sheet_name)
        data = _retry(ws.get_all_records)
    except Exception as e:
        st.error(f"❌ No se pudo leer la hoja '{sheet_name}' de Google Sheets ({e}). "
                 "Espera unos segundos y recarga la página. No se modificó ningún dato.")
        st.stop()
    return pd.DataFrame(data)

def load_sheet_str(sheet_name):
    """Lee una hoja como texto (sin convertir números). None si la hoja no existe o no tiene filas."""
    try:
        ws = _get_ws(sheet_name, create=False)
        if ws is None:
            return None
        vals = _retry(ws.get_all_values)
    except Exception as e:
        st.error(f"❌ No se pudo leer la hoja '{sheet_name}' ({e}). Recarga la página en unos segundos.")
        st.stop()
    if len(vals) < 2:
        return None
    return pd.DataFrame(vals[1:], columns=vals[0])

def _to_native(val):
    import numpy as np
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(val, (bool, np.bool_)):
        return bool(val)
    if isinstance(val, (int, np.integer)):
        return int(val)
    if isinstance(val, (float, np.floating)):
        f = float(val)
        if f != f or f in (float("inf"), float("-inf")):
            return ""
        return int(f) if f == int(f) else f
    return str(val)

def save_sheet(sheet_name, df, allow_empty=False):
    """Guardado SEGURO: respaldo en '_backup_<hoja>', escribe primero los datos nuevos y recién después limpia lo que sobra.
    Se niega a guardar una tabla vacía sobre una hoja con datos (salvo allow_empty=True)."""
    if df is None or len(df.columns) == 0:
        raise ValueError("la tabla no tiene columnas; se canceló el guardado para no borrar la hoja")
    ws = _get_ws(sheet_name)
    old = _retry(ws.get_all_values, value_render_option="UNFORMATTED_VALUE")
    old_rows = len(old)
    old_cols = max((len(r) for r in old), default=0)
    if df.empty and old_rows > 1 and not allow_empty:
        raise ValueError("la tabla en memoria está vacía pero la hoja tiene datos; se canceló el guardado para no borrarlos")
    rows = [[_to_native(c) for c in df.columns.tolist()]]
    for _, r in df.astype(object).iterrows():
        rows.append([_to_native(v) for v in r])
    n_rows, n_cols = len(rows), len(rows[0])
    if old_rows > 1:
        bk = _get_ws(f"_backup_{sheet_name}")
        _ensure_size(bk, old_rows, old_cols)
        _retry(bk.clear)
        _retry(bk.update, values=old, range_name="A1", value_input_option="RAW")
    _ensure_size(ws, n_rows, n_cols)
    _retry(ws.update, values=rows, range_name="A1", value_input_option="RAW")
    if old_rows > n_rows:
        _retry(ws.batch_clear, [f"A{n_rows + 1}:{rowcol_to_a1(old_rows, max(old_cols, n_cols))}"])
    if old_cols > n_cols:
        _retry(ws.batch_clear, [f"{rowcol_to_a1(1, n_cols + 1)}:{rowcol_to_a1(old_rows, old_cols)}"])

# ==================== ETIQUETAS DESDE GOOGLE DRIVE ====================
ETIQUETAS_FOLDER_ID = "1T8T3Lt3VyckBwPWkZISpjR_KgYo1aJR7"

def _get_drive_service():
    from googleapiclient.discovery import build
    gc = st.session_state.google_spreadsheet.client
    credentials = gc.auth
    return build('drive', 'v3', credentials=credentials)

def buscar_etiqueta_base(nombre_producto):
    try:
        service = _get_drive_service()
        query = f"'{ETIQUETAS_FOLDER_ID}' in parents and name contains '{nombre_producto}' and trashed=false"
        resultados = service.files().list(q=query, fields="files(id, name)").execute()
        archivos = resultados.get("files", [])
        return archivos[0] if archivos else None
    except Exception as e:
        st.error(f"Error buscando etiqueta en Drive: {e}")
        return None

def descargar_etiqueta_drive(file_id):
    try:
        from googleapiclient.http import MediaIoBaseDownload
        service = _get_drive_service()
        request = service.files().get_media(fileId=file_id)
        buf = BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        buf.seek(0)
        return buf
    except Exception as e:
        st.error(f"Error descargando etiqueta: {e}")
        return None

# ==================== FORMATO FECHA CHILENA ====================
def format_fecha_chilena(fecha):
    if isinstance(fecha, str):
        try:
            fecha = datetime.strptime(fecha, "%Y-%m-%d").date()
        except:
            return fecha
    return fecha.strftime("%d/%m/%Y")

# ==================== FORMATO CLP ====================
def format_clp(valor):
    if pd.isna(valor) or valor is None:
        return ""
    if isinstance(valor, (int, float)):
        try:
            return f"${int(valor):,}".replace(",", ".")
        except (ValueError, TypeError):
            return ""
    return valor

# ==================== ESTILO TABLA ====================
def style_by_numero(df):
    df = df.copy()
    if "N°" not in df.columns:
        df["N°"] = range(1, len(df) + 1)
    df["N°"] = pd.to_numeric(df["N°"], errors="coerce").fillna(0).astype(int)
    unique_n = sorted(df["N°"].unique())
    colors = ["#f8f9fa", "#e6f3ff"]
    color_map = {n: colors[i % len(colors)] for i, n in enumerate(unique_n)}
    color_series = df["N°"].map(color_map).reset_index(drop=True)
    df = df.drop(columns=["N°"]).reset_index(drop=True)
    def apply_color(row):
        color = color_series.iloc[row.name]
        return [f'background-color: {color}' for _ in row]
    return df.style.apply(apply_color, axis=1).set_properties(**{'text-align': 'left', 'font-size': '14px'})

# ==================== CARGAR PRECIOS ====================
# Columnas de detalle (costos, insumos, márgenes…) que exporta la Calculadora y que ahora se conservan en el historial
DETALLE_COLS = ["Producto", "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", "Margen Configurado", "Margen Real",
                "Utilidad Neta", "IVA", "Costos de Venta", "Precio Venta Neto", "Bruto sin redondeo"]

def preparar_precios(df):
    """Normaliza el DataFrame de la Calculadora (leído de Excel o enviado por hoja) y conserva el detalle."""
    if df is None or df.empty:
        st.error("El archivo no tiene filas.")
        return None
    df = df.copy()
    if "Precio Venta Bruto" in df.columns and "Redondeo" in df.columns:
        df = df.rename(columns={"Precio Venta Bruto": "Bruto sin redondeo"})   # el bruto previo al redondeo ya no se descarta
    df = df.rename(columns={"Subproducto": "Productos", "Redondeo": "Precio Venta Bruto"})
    columnas = ["N°", "Lote", "Productos", "Precio Venta Bruto", "Precio KG"]
    for col in columnas:
        if col not in df.columns:
            st.error(f"Falta columna: {col}")
            return None
    for c in ("Precio Venta Bruto", "Precio KG"):
        df[c] = df[c].replace(r"^\s*$", pd.NA, regex=True)

    # Filtrar filas sin precios válidos (ej: productos a granel/Saco sin margen configurado -> Redondeo/Precio KG vacíos)
    df = df.dropna(subset=["Precio Venta Bruto", "Precio KG"])
    if df.empty:
        st.error("❌ No hay productos con precios de venta calculados en este archivo.\n"
                 "Las filas de productos a granel (Saco/Bolsa) sin margen configurado se omiten automáticamente.\n"
                 "Asegúrate de configurar márgenes > 0% en la Calculadora de Precios para los productos que quieres recepcionar.")
        return None

    df["N°"] = pd.to_numeric(df["N°"], errors="coerce").fillna(0).astype(int)
    df["Precio Venta Bruto"] = df["Precio Venta Bruto"].apply(format_clp)
    df["Precio KG"] = df["Precio KG"].apply(format_clp)
    for c in DETALLE_COLS:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str)
    return df.reset_index(drop=True)

def cargar_precios(uploaded_file):
    if uploaded_file is None:
        return None
    df = pd.read_excel(uploaded_file, engine="xlrd" if uploaded_file.name.endswith(".xls") else "openpyxl")
    return preparar_precios(df)

# ---- envío directo desde la Calculadora (hoja 'precios_pendientes') ----
PENDIENTES_SHEET = "precios_pendientes"

def leer_pendientes():
    d = load_sheet_str(PENDIENTES_SHEET)
    if d is None:
        return None
    d = d[(d.astype(str).apply(lambda c: c.str.strip()) != "").any(axis=1)].reset_index(drop=True)   # ignora filas vacías
    return None if d.empty else d

def limpiar_pendientes():
    d = leer_pendientes()
    if d is not None:
        save_sheet(PENDIENTES_SHEET, d.iloc[0:0], allow_empty=True)

# ==================== HISTORIAL EN GOOGLE SHEETS ====================
HISTORIAL_SHEET = "historial_precios"

DETALLE_SHEET = "historial_detalle"   # una fila por (lote, producto) con costos, insumos, márgenes y precios
COLS_DETALLE = ["lote", "fecha_llegada", "fecha_recepcion", "N°", "Productos", "Precio Venta Bruto", "Precio KG"] + DETALLE_COLS

def cargar_detalle():
    d = load_sheet_str(DETALLE_SHEET)
    if d is None:
        return pd.DataFrame(columns=COLS_DETALLE)
    for c in COLS_DETALLE:
        if c not in d.columns:
            d[c] = ""
    return d[COLS_DETALLE].astype(str)

def _guardar_detalle_df(d, allow_empty=False):
    d = d[COLS_DETALLE].copy()
    d["N°"] = pd.to_numeric(d["N°"], errors="coerce").fillna(0).astype(int)
    save_sheet(DETALLE_SHEET, d.reset_index(drop=True), allow_empty=allow_empty)

def guardar_detalle_lote(df, lote, fecha_llegada, fecha_recepcion):
    """Guarda (reemplazando lo anterior de ese lote) el detalle completo de cada producto."""
    nuevo = pd.DataFrame({"lote": str(lote), "fecha_llegada": fecha_llegada, "fecha_recepcion": fecha_recepcion}, index=df.index)
    for c in ["N°", "Productos", "Precio Venta Bruto", "Precio KG"]:
        nuevo[c] = df[c].values
    for c in DETALLE_COLS:
        nuevo[c] = df[c].values if c in df.columns else ""
    actual = cargar_detalle()
    actual = actual[actual["lote"].str.strip() != str(lote).strip()]
    _guardar_detalle_df(pd.concat([actual, nuevo[COLS_DETALLE]], ignore_index=True))

def sincronizar_detalle_lote(lote_old, lote_new, fecha_ll, registros):
    """Tras editar un lote en Administración: el detalle sigue al lote (nombre, fecha, productos y precios)."""
    try:
        det = cargar_detalle()
        m = det["lote"].str.strip() == str(lote_old).strip()
        if not m.any():
            return
        previo = {_norm(r["Productos"]): r for _, r in det[m].iterrows()}
        fr = det[m]["fecha_recepcion"].iloc[0]
        filas = []
        for r in registros:
            base = previo.get(_norm(r["Productos"]))
            fila = {c: (base[c] if base is not None else "") for c in COLS_DETALLE}
            fila.update({"lote": lote_new, "fecha_llegada": fecha_ll, "fecha_recepcion": fr, "N°": r["N°"],
                         "Productos": r["Productos"], "Precio Venta Bruto": r["Precio Venta Bruto"], "Precio KG": r["Precio KG"]})
            filas.append(fila)
        _guardar_detalle_df(pd.concat([det[~m], pd.DataFrame(filas, columns=COLS_DETALLE)], ignore_index=True))
    except Exception as e:
        st.warning(f"El lote se guardó, pero no se pudo actualizar su detalle de costos: {e}")

def eliminar_detalle_lote(lote):
    try:
        det = cargar_detalle()
        m = det["lote"].str.strip() == str(lote).strip()
        if m.any():
            _guardar_detalle_df(det[~m], allow_empty=True)
    except Exception as e:
        st.warning(f"No se pudo eliminar el detalle de costos del lote: {e}")

def guardar_lote_historial(df, fecha_llegada):
    fecha = fecha_llegada.strftime("%Y-%m-%d")
    fecha_recepcion = datetime.now().strftime("%Y-%m-%d")
    productos_json = json.dumps(df[["N°", "Productos", "Precio Venta Bruto", "Precio KG"]].to_dict(orient="records"), ensure_ascii=False)
    nuevo_registro = pd.DataFrame([{
        "lote": df["Lote"].iloc[0],
        "fecha_llegada": fecha,
        "fecha_recepcion": fecha_recepcion,
        "productos_json": productos_json
    }])
    df_actual = load_sheet(HISTORIAL_SHEET)
    df_actual = pd.concat([df_actual, nuevo_registro], ignore_index=True)
    save_sheet(HISTORIAL_SHEET, df_actual)
    try:
        guardar_detalle_lote(df, df["Lote"].iloc[0], fecha, fecha_recepcion)
        st.success(f"✅ Lote {df['Lote'].iloc[0]} guardado en Google Sheets (con detalle de costos y márgenes)")
    except Exception as e:
        st.warning(f"✅ Lote {df['Lote'].iloc[0]} guardado, pero NO se pudo guardar el detalle de costos: {e}")

def listar_lotes_con_fecha():
    """[(lote, 'dd/mm/aaaa')] ordenado por fecha de llegada a bodega, la más reciente primero."""
    df = load_sheet(HISTORIAL_SHEET)
    if df.empty:
        return []
    df["_llegada"] = pd.to_datetime(df["fecha_llegada"], errors="coerce")
    df["_recep"] = pd.to_datetime(df["fecha_recepcion"], errors="coerce")
    df = df.sort_values(["_llegada", "_recep"], ascending=False, na_position="last").drop_duplicates("lote")
    return [(r["lote"], r["_llegada"].strftime("%d/%m/%Y") if pd.notna(r["_llegada"]) else "s/f")
            for _, r in df.iterrows()]

def listar_lotes_recibidos():
    return [lote for lote, _ in listar_lotes_con_fecha()]

def cargar_historial_lote(lote):
    df = load_sheet(HISTORIAL_SHEET)
    if df.empty:
        return None
    fila = df[df["lote"] == lote]
    if fila.empty:
        return None
    data = fila.iloc[0].to_dict()
    data["productos"] = json.loads(data["productos_json"])
    return data

# ==================== MODIFICAR ETIQUETA ====================
def modificar_etiqueta_ezpx(archivo_buf, lote_nuevo, precio_bruto, precio_kg, fecha_prod, fecha_venc, origen):
    import re
    try:
        tree = ET.parse(archivo_buf)
        root = tree.getroot()

        patron_precio = re.compile(r"^\$[\d\.]+$")            # $1.200 / $37.500
        patron_fecha  = re.compile(r"^\d{2}/\d{4}$")           # 05/2025 / 06/2026
        patron_lote   = re.compile(r"^\d{2}[A-Z]{3,6}\d{3}$")  # 22CPL606 / 06CRLQF611
        paises = {"CANADA", "ANDORRA", "ARGENTINA", "BRASIL", "CHILE", "CHINA", "COLOMBIA",
                  "ESPANA", "ESTADOS UNIDOS", "FRANCIA", "ITALIA", "MEXICO", "PERU",
                  "PORTUGAL", "URUGUAY", "INDIA", "TURQUIA", "IRAN", "ECUADOR", "BOLIVIA"}

        def norm(t):
            t = unicodedata.normalize("NFD", t or "")
            return "".join(c for c in t if unicodedata.category(c) != "Mn").upper().strip()
        paises.add(norm(origen))

        def pos(g):
            br = g.find("BoundRect")
            try:
                return float(br.findtext("X")), float(br.findtext("Y")), float(br.findtext("Width")), float(br.findtext("Height"))
            except Exception:
                return None

        items = []  # (shape, data_elem, texto)
        for g in root.iter("GraphicShape"):
            d = g.find("Data")
            if d is not None and d.text is not None:
                items.append((g, d, d.text.strip()))

        def etiqueta(nombre):
            for g, d, t in items:
                if norm(t).rstrip(":") == nombre:
                    return g
            return None

        def junto_a(lbl):
            """Textos en la misma fila (mismo Y) que la etiqueta, a su derecha o izquierda."""
            pl = pos(lbl) if lbl is not None else None
            if not pl:
                return []
            out = []
            for g, d, t in items:
                if g is lbl:
                    continue
                pg = pos(g)
                if pg and abs(pg[1] - pl[1]) < 6 and abs(pg[0] - pl[0]) > 5:
                    out.append((g, d, t))
            return out

        precios, fechas = [], []
        for g, d, t in items:
            if patron_precio.match(t):
                precios.append((g, d, t))
            elif patron_fecha.match(t):
                fechas.append((g, d, t))

        # Lote: por patron o, si no coincide, el texto que acompana a "LOTE:"
        lote_hecho = False
        for g, d, t in items:
            if patron_lote.match(t):
                d.text = lote_nuevo
                lote_hecho = True
        if not lote_hecho:
            for g, d, t in junto_a(etiqueta("LOTE")):
                if not patron_fecha.match(t) and not patron_precio.match(t):
                    d.text = lote_nuevo
                    break

        # Origen: por lista de paises (sin tildes) o el texto que acompana a "ORIGEN:"
        origen_hecho = False
        for g, d, t in items:
            if norm(t) in paises:
                d.text = origen.upper()
                origen_hecho = True
        if not origen_hecho:
            for g, d, t in junto_a(etiqueta("ORIGEN")):
                d.text = origen.upper()
                break

        # Precios: el menor = precio bruto unitario; el mayor = precio por KG
        def valor(t):
            return float(t.replace("$", "").replace(".", "").replace(",", "."))
        if len(precios) >= 2:
            precios.sort(key=lambda x: valor(x[2]))
            precios[0][1].text = precio_bruto
            precios[1][1].text = precio_kg
        elif len(precios) == 1:
            precios[0][1].text = precio_bruto

        # Fechas: por la etiqueta ELAB / VENC mas cercana (no por el valor viejo,
        # que puede estar invertido en la plantilla)
        if len(fechas) >= 2:
            def cercana(nombre):
                lbl = etiqueta(nombre)
                pl = pos(lbl) if lbl is not None else None
                if not pl:
                    return None
                mejor, dm = None, 1e9
                for f in fechas:
                    pf = pos(f[0])
                    if not pf:
                        continue
                    dist = abs(pf[0] - pl[0]) * 0.2 + abs((pf[1] + pf[3] / 2) - (pl[1] + pl[3] / 2))
                    if dist < dm:
                        mejor, dm = f, dist
                return mejor
            fe, fv = cercana("ELAB"), cercana("VENC")
            if fe is None or fv is None or fe is fv:
                def clave(f):
                    a, b = f[2].split("/")
                    return (int(b), int(a))
                ordenadas = sorted(fechas, key=clave)
                fe, fv = ordenadas[0], ordenadas[-1]
            fe[1].text = fecha_prod
            fv[1].text = fecha_venc
        elif len(fechas) == 1:
            fechas[0][1].text = fecha_prod

        buf = BytesIO()
        tree.write(buf, encoding="utf-8", xml_declaration=True)
        buf.seek(0)
        return buf.getvalue()
    except Exception as e:
        st.error(f"Error al modificar etiqueta: {e}")
        return None

# ==================== DATOS DE PRODUCTOS (ORIGEN Y FECHAS) ====================
DATOS_SHEET = "datos_lote"   # una fila por (lote, producto)
COLS_DATOS = ["lote", "producto", "origen", "fecha_produccion", "fecha_vencimiento"]
REGEX_FECHA = r"^(0[1-9]|1[0-2])/\d{4}$"   # MM/AAAA
PAISES = ["Afganistán", "Albania", "Alemania", "Andorra", "Angola", "Antigua y Barbuda", "Arabia Saudita", "Argelia", "Argentina", "Armenia", "Australia", "Austria", "Azerbaiyán", "Bahamas", "Bangladés", "Barbados", "Baréin", "Bélgica", "Belice", "Benín", "Bielorrusia", "Birmania", "Bolivia", "Bosnia y Herzegovina", "Botsuana", "Brasil", "Brunéi", "Bulgaria", "Burkina Faso", "Burundi", "Bután", "Cabo Verde", "Camboya", "Camerún", "Canadá", "Catar", "Chad", "Chile", "China", "Chipre", "Ciudad del Vaticano", "Colombia", "Comoras", "Corea del Norte", "Corea del Sur", "Costa de Marfil", "Costa Rica", "Croacia", "Cuba", "Dinamarca", "Dominica", "Ecuador", "Egipto", "El Salvador", "Emiratos Árabes Unidos", "Eritrea", "Eslovaquia", "Eslovenia", "España", "Estados Unidos", "Estonia", "Etiopía", "Filipinas", "Finlandia", "Fiyi", "Francia", "Gabón", "Gambia", "Georgia", "Ghana", "Granada", "Grecia", "Guatemala", "Guinea", "Guinea-Bisáu", "Guinea Ecuatorial", "Guyana", "Haití", "Honduras", "Hungría", "India", "Indonesia", "Irak", "Irán", "Irlanda", "Islandia", "Islas Marshall", "Islas Salomón", "Israel", "Italia", "Jamaica", "Japón", "Jordania", "Kazajistán", "Kenia", "Kirguistán", "Kiribati", "Kuwait", "Laos", "Lesoto", "Letonia", "Líbano", "Liberia", "Libia", "Liechtenstein", "Lituania", "Luxemburgo", "Macedonia del Norte", "Madagascar", "Malasia", "Malaui", "Maldivas", "Malí", "Malta", "Marruecos", "Mauricio", "Mauritania", "México", "Micronesia", "Moldavia", "Mónaco", "Mongolia", "Montenegro", "Mozambique", "Namibia", "Nauru", "Nepal", "Nicaragua", "Níger", "Nigeria", "Noruega", "Nueva Zelanda", "Omán", "Países Bajos", "Pakistán", "Palaos", "Panamá", "Papúa Nueva Guinea", "Paraguay", "Perú", "Polonia", "Portugal", "Reino Unido", "República Centroafricana", "República Checa", "República Democrática del Congo", "República Dominicana", "República del Congo", "Ruanda", "Rumania", "Rusia", "Samoa", "San Cristóbal y Nieves", "San Marino", "San Vicente y las Granadinas", "Santa Lucía", "Santo Tomé y Príncipe", "Senegal", "Serbia", "Seychelles", "Sierra Leona", "Singapur", "Siria", "Somalia", "Sri Lanka", "Suazilandia", "Sudáfrica", "Sudán", "Sudán del Sur", "Suecia", "Suiza", "Surinam", "Tailandia", "Tanzania", "Tayikistán", "Timor Oriental", "Togo", "Tonga", "Trinidad y Tobago", "Túnez", "Turkmenistán", "Turquía", "Tuvalu", "Ucrania", "Uganda", "Uruguay", "Uzbekistán", "Vanuatu", "Venezuela", "Vietnam", "Yemen", "Yibuti", "Zambia", "Zimbabue"]

def cargar_datos_productos():
    df = load_sheet(DATOS_SHEET)
    for c in COLS_DATOS:
        if c not in df.columns:
            df[c] = ""
    return df[COLS_DATOS].fillna("").astype(str).reset_index(drop=True)

@st.cache_data(ttl=120, show_spinner=False)
def _datos_productos_cache():
    return cargar_datos_productos()

def obtener_datos_producto(lote, producto, df=None):
    """Datos de origen y fechas guardados para ese producto (madre) EN ESE LOTE, o None."""
    if df is None:
        df = _datos_productos_cache()
    dl = df[df["lote"].str.strip() == str(lote).strip()]
    if dl.empty:
        return None
    mask = dl["producto"].map(_norm) == _norm(producto)
    return dl[mask].iloc[-1].to_dict() if mask.any() else None

def datos_completos(d):
    """Devuelve d solo si tiene origen y ambas fechas válidas (MM/AAAA)."""
    if not d:
        return None
    if (d.get("origen", "").strip()
            and re.match(REGEX_FECHA, d.get("fecha_produccion", "").strip())
            and re.match(REGEX_FECHA, d.get("fecha_vencimiento", "").strip())):
        return d
    return None

def guardar_datos_productos(lote, items):
    """items: [{'producto','origen','fecha_prod','fecha_venc'}]. Guarda/actualiza solo para ese lote."""
    df = cargar_datos_productos()
    for it in items:
        reg = {"lote": str(lote), "producto": it["producto"], "origen": it["origen"],
               "fecha_produccion": it["fecha_prod"], "fecha_vencimiento": it["fecha_venc"]}
        mask = ((df["lote"].str.strip() == str(lote).strip())
                & (df["producto"].map(_norm) == _norm(it["producto"])))
        if mask.any():
            for k, v in reg.items():
                df.loc[mask, k] = v
        else:
            df = pd.concat([df, pd.DataFrame([reg])], ignore_index=True)
    save_sheet(DATOS_SHEET, df)
    _datos_productos_cache.clear()

def reemplazar_datos_lote(lote, df_nuevo, claves):
    """Reemplaza las filas de ese lote cuyo producto (normalizado) esté en `claves` por df_nuevo."""
    df = cargar_datos_productos()
    mask = (df["lote"].str.strip() == str(lote).strip()) & df["producto"].map(_norm).isin(claves)
    df = pd.concat([df[~mask], df_nuevo[COLS_DATOS]], ignore_index=True)
    save_sheet(DATOS_SHEET, df.reset_index(drop=True))
    _datos_productos_cache.clear()

def mover_o_borrar_datos_lote(lote, nuevo_nombre=None):
    """Si se renombra un lote, sus datos lo siguen; sin nuevo_nombre, se eliminan."""
    df = cargar_datos_productos()
    mask = df["lote"].str.strip() == str(lote).strip()
    if not mask.any():
        return
    if nuevo_nombre:
        df.loc[mask, "lote"] = nuevo_nombre
    else:
        df = df[~mask]
    save_sheet(DATOS_SHEET, df.reset_index(drop=True))
    _datos_productos_cache.clear()

def generar_etiqueta_producto(producto, lote, precio_bruto, precio_kg, fecha_prod, fecha_venc, origen):
    """Busca la etiqueta base en Drive, la modifica y devuelve (bytes, error)."""
    archivo = buscar_etiqueta_base(producto)
    if not archivo:
        return None, "no se encontró etiqueta base en Google Drive"
    buf = descargar_etiqueta_drive(archivo["id"])
    if not buf:
        return None, "no se pudo descargar la etiqueta base"
    data = modificar_etiqueta_ezpx(buf, lote, precio_bruto, precio_kg, fecha_prod, fecha_venc, origen)
    if not data:
        return None, "no se pudo modificar la etiqueta"
    return data, None

def normalizar_precio(v):
    """Acepta '1500', '$1.500', 1500 -> '$1.500'. Devuelve None si no es válido."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return format_clp(int(v))
    digitos = re.sub(r"\D", "", str(v))
    return format_clp(int(digitos)) if digitos else None

# ==================== PRODUCTO MADRE (hoja 'productos') ====================
def _norm(s):
    """Minúsculas, sin tildes y sin espacios repetidos (para comparar nombres)."""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()

@st.cache_data(ttl=300, show_spinner=False)
def _mapa_productos():
    """Lee la hoja 'productos'. Devuelve (madres, subs):
    madres: {nombre_normalizado: nombre_madre}
    subs:   {sub_normalizado: [madres a las que pertenece]}"""
    df = load_sheet("productos")
    madres, subs = {}, {}
    if df.empty or "PRODUCTO" not in df.columns:
        return madres, subs
    cols_sub = [c for c in df.columns if re.fullmatch(r"SUB\d+", str(c))]
    for _, r in df.iterrows():
        m = str(r["PRODUCTO"]).strip()
        if not m:
            continue
        madres.setdefault(_norm(m), m)
        for c in cols_sub:
            s = str(r[c]).strip()
            if s and _norm(s) != _norm(m):
                lst = subs.setdefault(_norm(s), [])
                if m not in lst:
                    lst.append(m)
    return madres, subs

def _resolver_madre(prod, grupo, lote, madres, subs):
    """Devuelve (madre, alternativas). Prioriza una madre presente en el mismo N° del lote,
    luego una presente en el lote; si no hay, la madre única de la hoja; si no, el producto mismo."""
    n = _norm(prod)
    cands = subs.get(n, [])
    g = {_norm(a) for a in grupo}
    l = {_norm(a) for a in lote}
    for pool in (g, l):
        pres = [m for m in cands if _norm(m) in pool and _norm(m) != n]
        if pres:
            return pres[0], pres[1:]
    if n in madres:
        return madres[n], []
    if len(cands) == 1:
        return cands[0], []
    return prod, []

def resolver_familias(productos):
    """productos: lista de dicts del lote. Devuelve (asign, familias):
    asign:    {producto: (madre, alternativas)}
    familias: {madre: [productos del lote que la usan]}"""
    madres, subs = _mapa_productos()
    nombres = [str(p.get("Productos", "")).strip() for p in productos]
    por_n = {}
    for p in productos:
        por_n.setdefault(p.get("N°"), []).append(str(p.get("Productos", "")).strip())
    asign, familias = {}, {}
    for p in productos:
        prod = str(p.get("Productos", "")).strip()
        if not prod:
            continue
        asign[prod] = _resolver_madre(prod, por_n.get(p.get("N°"), []), nombres, madres, subs)
    # Mismo N° en el lote = misma materia prima: un producto sin madre propia se une
    # a la madre principal de su N° (dos madres reales distintas no se mezclan).
    for n, miembros in por_n.items():
        if n in (None, "", 0):
            continue
        miembros = [m for m in dict.fromkeys(miembros) if m in asign]
        fams = {}
        for m in miembros:
            fams.setdefault(asign[m][0], []).append(m)
        if len(fams) < 2:
            continue
        principal = max(fams, key=lambda k: len(fams[k]))
        for madre, lst in fams.items():
            if madre != principal and len(lst) == 1 and lst[0] == madre:
                asign[lst[0]] = (principal, [])
    for prod, (m, _) in asign.items():
        familias.setdefault(m, []).append(prod)
    return asign, familias

def editor_datos_lote(lote, productos, prefijo):
    """Tabla editable con UNA fila por producto madre del lote (origen y fechas MM/AAAA).
    Los envasados y demás presentaciones usan los datos de su madre."""
    asign, familias = resolver_familias(productos)
    if not familias:
        st.info("Este lote no tiene productos")
        return
    msg = st.session_state.pop(f"msg_{prefijo}", None)
    if msg:
        st.success(msg)
    st.caption("Ingresa origen y fechas (MM/AAAA) una sola vez por producto madre: "
               "los envasados (Env.) y demás presentaciones del lote usan esos datos.")

    dp = _datos_productos_cache()
    dl = dp[dp["lote"].str.strip() == str(lote).strip()]
    guardados = {_norm(r["producto"]): r for _, r in dl.iterrows()}
    filas = []
    for madre, prods in familias.items():
        g = guardados.get(_norm(madre))
        filas.append({
            "producto_madre": madre,
            "origen": (g["origen"] or None) if g is not None else None,
            "fecha_produccion": g["fecha_produccion"] if g is not None else "",
            "fecha_vencimiento": g["fecha_vencimiento"] if g is not None else "",
            "cubre": len(prods),
            "incluye": ", ".join(prods),
        })
    with st.form(f"form_dp_{prefijo}_{lote}"):
        ed = st.data_editor(
            pd.DataFrame(filas), hide_index=True, use_container_width=True, num_rows="fixed",
            key=f"dp_{prefijo}_{lote}_{st.session_state.get('dp_ver', 0)}",
            column_config={
                "producto_madre": st.column_config.TextColumn("Producto madre", disabled=True),
                "origen": st.column_config.SelectboxColumn("País de origen", options=PAISES),
                "fecha_produccion": st.column_config.TextColumn("Producción (MM/AAAA)", validate=REGEX_FECHA),
                "fecha_vencimiento": st.column_config.TextColumn("Vencimiento (MM/AAAA)", validate=REGEX_FECHA),
                "cubre": st.column_config.NumberColumn("Productos", disabled=True),
                "incluye": st.column_config.TextColumn("Incluye", disabled=True, width="large"),
            },
        )
        guardar_dp = st.form_submit_button("💾 Guardar origen y fechas del lote", type="primary")

    if guardar_dp:
        ed2 = ed.fillna("").astype(str)

        def _fecha_ok(x):
            x = x.strip()
            return x == "" or re.match(REGEX_FECHA, x) is not None

        malas = ed2[~(ed2["fecha_produccion"].map(_fecha_ok) & ed2["fecha_vencimiento"].map(_fecha_ok))]["producto_madre"].tolist()
        if malas:
            st.error("Fechas inválidas (usa MM/AAAA) en: " + ", ".join(malas))
            return
        algo = ((ed2["origen"].str.strip() != "") | (ed2["fecha_produccion"].str.strip() != "")
                | (ed2["fecha_vencimiento"].str.strip() != ""))
        con_datos = ed2[algo][["producto_madre", "origen", "fecha_produccion", "fecha_vencimiento"]].rename(
            columns={"producto_madre": "producto"})
        con_datos.insert(0, "lote", str(lote))
        reemplazar_datos_lote(lote, con_datos, {_norm(m) for m in familias})
        incompletos = [r["producto"] for _, r in con_datos.iterrows() if not datos_completos(r.to_dict())]
        texto = f"✅ Datos del lote '{lote}' guardados ({len(con_datos)} productos madre)"
        if incompletos:
            texto += " · ⚠️ incompletos (no se usarán hasta completarlos): " + ", ".join(incompletos)
        st.session_state[f"msg_{prefijo}"] = texto
        st.session_state.dp_ver = st.session_state.get("dp_ver", 0) + 1
        st.rerun()

# ==================== IMPRESIÓN DIRECTA (Godex G300 vía QZ Tray) ====================
# El panel corre en el NAVEGADOR del computador donde está la impresora: dibuja la etiqueta con las
# fuentes de ese equipo (Bebas Neue, Bahnschrift, Arial), la pasa a blanco y negro y la envía por
# QZ Tray como imagen EZPL. Requiere QZ Tray abierto en ese computador.
PANEL_IMPRESION_HTML = r"""<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<style>
*{box-sizing:border-box}
body{font:14px/1.35 "Source Sans Pro",system-ui,-apple-system,"Segoe UI",sans-serif;margin:0;padding:2px 4px;color:#31333f;background:transparent}
.wrap{display:flex;gap:18px;flex-wrap:wrap;align-items:flex-start}
.ctl{flex:1 1 300px;min-width:280px}
.bar{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
label{white-space:nowrap}
input[type=number],select{padding:4px 6px;border:1px solid #c5c8d0;border-radius:6px;background:#fff;font:inherit}
input[type=number]{width:64px}
button{padding:7px 16px;border:1px solid #c5c8d0;border-radius:8px;background:#fff;font:inherit;cursor:pointer}
button.primary{background:#ff4b4b;border-color:#ff4b4b;color:#fff;font-weight:600}
button:disabled{opacity:.55;cursor:default}
#status{margin-top:8px;min-height:20px;font-weight:600}
.ok{color:#1a7f37}.bad{color:#c62828}.warn{color:#9a6700}.small{font-size:12px;color:#6b7280}
details{margin-top:10px}summary{cursor:pointer;color:#555}
.grid{display:grid;grid-template-columns:repeat(2,minmax(130px,1fr));gap:6px 14px;margin:8px 0}
.grid label{display:flex;justify-content:space-between;gap:8px;align-items:center}
.prev{flex:0 0 auto;order:-1}
canvas#prev{height:470px;width:auto;max-width:100%;border:1px solid #bbb;background:#fff;display:block}
#log{font:12px monospace;color:#6b7280;white-space:pre-wrap}
</style></head><body>
<div class="wrap">
 <div class="ctl">
  <div class="small" id="titulo"></div>
  <div class="bar">
   <label>Cantidad <input type="number" id="qty" min="1" max="999" value="1"></label>
   <button class="primary" id="print">🖨️ Imprimir</button>
  </div>
  <div id="status"></div>
  <div id="fonts" class="small"></div>
  <details><summary>⚙️ Ajustes de impresión</summary>
   <div class="grid">
    <label>Giro <select id="giro"><option value="ccw">90° antihorario</option><option value="cw">90° horario</option></select></label>
    <label>Girar 180° <input type="checkbox" id="r180"></label>
    <label title="Desmarcado: la app dibuja el logo como imagen, derecho como se ve en el diseño. Marcado: usa el gráfico guardado en la impresora tal cual (debe estar guardado ya girado)">Logo guardado nativo <input type="checkbox" id="lognat"></label>
    <label>Umbral negro <input type="number" id="umbral" value="145" min="40" max="220"></label>
    <label>Alto barras <input type="number" id="bch" value="46" min="30" max="56"></label>
    <label>Dígitos px <input type="number" id="dpx" value="20" min="12" max="24"></label>
    <label>Ancho mm <input type="number" id="ancho" value="100"></label>
    <label>Alto mm <input type="number" id="alto" value="50"></label>
    <label>Gap mm <input type="number" id="gap" value="3"></label>
    <label>Oscuridad <input type="number" id="osc" value="8"></label>
    <label>Velocidad <input type="number" id="vel" value="3"></label>
    <label>Parada mm <input type="number" id="parada" value="12"></label>
    <label>Copias <select id="modo"><option value="bloques">Bloques (arranca rápido)</option><option value="p">Comando ^P</option></select></label>
   </div>
   <div class="bar">
    <label>Impresora <select id="prn"><option value="">(automática: Godex)</option></select></label>
    <button id="buscar">Buscar</button>
    <button id="head" title="Imprime el patrón de prueba del cabezal">Prueba de cabezal</button>
   </div>
   <div class="small">Los ajustes se guardan en este navegador.</div>
  </details>
  <div id="log"></div>
 </div>
 <div class="prev"><div class="small">Vista previa de lo que se envía</div><canvas id="prev"></canvas></div>
</div>
<canvas id="design" width="400" height="800" style="display:none"></canvas>

<script src="https://cdn.jsdelivr.net/npm/qz-tray@2.2.4/qz-tray.js"></script>
<script>
(()=>{
const EZPX_B64="__EZPX_B64__", TITULO=__TITULO__;
const $=id=>document.getElementById(id), PX=pt=>pt*203/72, R=Math.round;
const logEl=$('log'),log=m=>{logEl.textContent+=m+'\n'};
const ch=(e,n)=>[...e.children].find(c=>c.localName===n);
const tx=(e,n)=>{const c=ch(e,n);return c?c.textContent:''};
const num=(v,d=0)=>{const n=parseFloat(v);return isNaN(n)?d:n};
const b64=u=>{let s='';for(let i=0;i<u.length;i+=8192)s+=String.fromCharCode.apply(null,u.subarray(i,i+8192));return btoa(s)};
const setStatus=(m,c)=>{const s=$('status');s.className=c||'';s.textContent=m};
let shapes=[], stacks=new Map(), cal=new Map(), ready=null, missing=new Set();
$('titulo').textContent=TITULO;

function parse(xml){
  const ql=new DOMParser().parseFromString(xml,'application/xml').getElementsByTagName('qlabel')[0];
  if(!ql)throw new Error('El archivo de etiqueta no tiene diseño (qlabel)');
  return [...ql.children].map(g=>{const br=ch(g,'BoundRect');return{
    t:tx(g,'Name'),x:num(g.getAttribute('X')),y:num(g.getAttribute('Y')),rot:g.getAttribute('Direction')==='Angle90',
    font:(g.getAttribute('FontCmd')||'').trim(),fw:num(g.getAttribute('FontWidth'),1000)/1000,
    data:tx(g,'Data'),w:num(tx(g,'Width')),h:num(tx(g,'Height')),hs:num(tx(g,'HStroke'),4),vs:num(tx(g,'VStroke'),4),
    bmp:tx(g,'BitmapCmd'),narrow:num(g.getAttribute('Narrow'),2),
    ang:num(tx(g,'Angle'),0),fid:g.getAttribute('FontId')||'',ident:tx(g,'Identifier'),st0:tx(g,'LoadToDevice')==='true'&&!!tx(g,'Identifier'),get stored(){return this.st0&&$('lognat').checked},
    bch:num(g.getAttribute('Height')),bwd:num(g.getAttribute('Width'),6),sym:g.getAttribute('Symbology')||'',cap:g.getAttribute('CaptionAlignment')||'',
    fmx:num(g.getAttribute('FontWidth'),1),fmy:num(g.getAttribute('FontHeight'),1),gap:num(g.getAttribute('TextSpace'),0),
    b:br?{x:num(tx(br,'X')),y:num(tx(br,'Y')),w:num(tx(br,'Width')),h:num(tx(br,'Height'))}:null}});
}
const pf=s=>{const p=s.split(',');return{name:p[0].trim(),pt:num(p[1],7),bold:(p[2]||'').trim()==='B'}};
const fontCss=f=>`${f.bold?'bold ':''}${PX(f.pt)}px ${stacks.get(f.name)||'"'+f.name+'",Impact,Arial,sans-serif'}`;
const HYB=()=>shapes.some(s=>(s.t==='A'&&s.fid)||(s.t==='Y'&&s.stored));

async function loadFonts(){
  const names=[...new Set(shapes.filter(s=>s.font&&s.t!=='A').map(s=>pf(s.font).name))];
  const css=names.map((n,i)=>`@font-face{font-family:"lt${i}";src:local("${n}"),local("${n.replace(/ /g,'-')}"),local("${n.replace(/ /g,'')}")}`).join('');
  const st=document.createElement('style');st.textContent=css;document.head.appendChild(st);
  await Promise.all(names.map((n,i)=>document.fonts.load(`20px "lt${i}"`).catch(()=>0)));
  const c=document.createElement('canvas').getContext('2d');
  const w=f=>{c.font=f;return c.measureText('WWiiMMll123').width}, base=w('40px monospace'), falta=[];
  names.forEach((n,i)=>{
    const ok=w(`40px "lt${i}",monospace`)!==base||w(`40px "${n}",monospace`)!==base;
    stacks.set(n,`"lt${i}","${n}","Bahnschrift",Arial,sans-serif`);
    if(!ok)falta.push(n);
  });
  missing=new Set(falta);calibrate();
  if(falta.length){$('fonts').className='small warn';$('fonts').textContent='⚠️ Fuentes no encontradas en este equipo: '+falta.join(', ')}
}
// Las variantes condensadas de Bahnschrift pueden no resolverse en el navegador y salir más anchas.
// GoLabel guarda el ancho real de cada texto (BoundRect): se usa para ajustar el ancho por familia.
function calibrate(){
  cal.clear();
  const c=document.createElement('canvas').getContext('2d'), groups={};
  for(const s of shapes){
    if(s.t!=='W'||!s.b||!s.font)continue;
    const f=pf(s.font),L=s.rot?s.b.h:s.b.w;if(L<8)continue;
    c.font=fontCss(f);
    const w=Math.max(...s.data.split(/\r?\n/).map(l=>c.measureText(l).width))*s.fw;
    // Los textos con cifras cambian en cada etiqueta (precio, lote, fechas) y su medida guardada ya no vale:
    // se prefieren los textos fijos («PRECIO POR KG») para medir el ancho real de la fuente.
    if(w>0)(groups[f.name]=groups[f.name]||[]).push({r:L/w,fijo:!/\d/.test(s.data)});
  }
  for(const [n,a0] of Object.entries(groups)){
    const fijos=a0.filter(o=>o.fijo),a=(fijos.length?fijos:a0).map(o=>o.r).sort((x,y)=>x-y),med=a[a.length>>1];
    // Si el navegador no encuentra la variante exacta (p. ej. Bahnschrift Light SemiCondensed) basta 1 texto para ajustar.
    if((a.length>=3||missing.has(n))&&Math.abs(med-1)>0.06)cal.set(n,Math.min(1.25,Math.max(0.6,med)));
  }
}

function ean(d){
  const L=['0001101','0011001','0010011','0111101','0100011','0110001','0101111','0111011','0110111','0001011'];
  const G=['0100111','0110011','0011011','0100001','0011101','0111001','0000101','0010001','0001001','0010111'];
  const Rr=['1110010','1100110','1101100','1000010','1011100','1001110','1010000','1000100','1001000','1110100'];
  const P=['LLLLLL','LLGLGG','LLGGLG','LLGGGL','LGLLGG','LGGLLG','LGGGLL','LGLGLG','LGLGGL','LGGLGL'];
  const chk=s=>{let t=0;for(let i=0;i<12;i++)t+=(+s[i])*(i%2?3:1);return(10-t%10)%10};
  if(d.length===12)d+=chk(d);
  if(d.length!==13)return null;
  if(+d[12]!==chk(d))log(`Aviso: el dígito verificador de ${d} no es válido (debería ser ${chk(d)})`);
  let b='101';for(let i=1;i<=6;i++)b+=(P[+d[0]][i-1]==='L'?L:G)[+d[i]];
  b+='01010';for(let i=7;i<=12;i++)b+=Rr[+d[i]];
  return{bits:b+'101',dg:d};
}

function drawBmp(x,s){
  const b=Uint8Array.from(atob(s.bmp),c=>c.charCodeAt(0)),dv=new DataView(b.buffer);
  const off=dv.getUint32(10,true),w=dv.getInt32(18,true),h=dv.getInt32(22,true),bpp=dv.getUint16(28,true);
  if(bpp!==32&&bpp!==24){log('Logo: BMP de '+bpp+' bits no soportado');return}
  const by=bpp/8,rb=Math.ceil(w*by/4)*4,ah=Math.abs(h),im=x.createImageData(w,ah);
  for(let j=0;j<ah;j++){const sr=h>0?ah-1-j:j;for(let i=0;i<w;i++){const p=off+sr*rb+i*by,q=(j*w+i)*4;
    im.data[q]=b[p+2];im.data[q+1]=b[p+1];im.data[q+2]=b[p];im.data[q+3]=255}}
  const t=document.createElement('canvas');t.width=w;t.height=ah;t.getContext('2d').putImageData(im,0,0);
  const ox=R(s.b?s.b.x:s.x),oy=R(s.b?s.b.y:s.y),a=((R(s.ang||0)%360)+360)%360;
  if(!a||!s.b){x.drawImage(t,ox,oy);return}
  // GoLabel guarda la imagen ya girada y la rota (Angle, en sentido horario) para llevarla a su recuadro (BoundRect).
  const bw=s.b.w,bh=s.b.h;x.save();
  if(a===90){x.translate(ox+bw,oy);x.rotate(Math.PI/2);x.drawImage(t,0,0,bh,bw)}
  else if(a===270){x.translate(ox,oy+bh);x.rotate(-Math.PI/2);x.drawImage(t,0,0,bh,bw)}
  else if(a===180){x.translate(ox+bw,oy+bh);x.rotate(Math.PI);x.drawImage(t,0,0,bw,bh)}
  else x.drawImage(t,ox,oy,bw,bh);
  x.restore();
}
function drawText(x,s){
  const f=pf(s.font),lines=s.data.split(/\r?\n/);
  x.save();x.font=fontCss(f);x.textBaseline='alphabetic';
  const m=x.measureText('Hg'),asc=m.fontBoundingBoxAscent,desc=m.fontBoundingBoxDescent;
  const lh=s.b?(s.rot?s.b.w:s.b.h)/lines.length:asc+desc, k=s.fw*(cal.get(f.name)||1);
  lines.forEach((l,i)=>{
    const v=i*lh+(lh-asc-desc)/2+asc;
    x.save();
    if(s.rot){x.translate(R(s.x-v),R(s.y));x.rotate(Math.PI/2)}
    else x.translate(R(s.x),R(s.y+v));
    x.scale(k,1);x.fillText(l,0,0);x.restore();
  });
  x.restore();
}
// EAN-13 con las medidas de GoLabel (203 dpi): módulo 2 pt, guardas +8. Coordenadas ENTERAS:
// un borde en posición decimal ensancha las barras y el lector no puede leerlo.
function drawEan(x,s){
  const e=ean(s.data.replace(/\D/g,''));if(!e){log('Código de barras inválido: '+s.data);return}
  const n=Math.max(1,R(s.narrow)),xr=R(s.x),y0=R(s.y)+19;
  const bh=Math.max(30,R(num($('bch').value,46))),gh=bh+8,dp=Math.max(12,R(num($('dpx').value,20)));
  const guard=i=>i<3||(i>=45&&i<50)||i>=92;
  x.fillStyle='#000';
  for(let i=0;i<95;i++)if(e.bits[i]==='1'){const h=guard(i)?gh:bh;x.fillRect(xr-h,y0+i*n,h,n)}
  x.save();x.translate(xr,y0);x.rotate(Math.PI/2);
  x.font=`${dp}px "Microsoft Sans Serif",Arial,sans-serif`;x.textAlign='center';x.textBaseline='alphabetic';
  const vb=R(bh+3+dp*0.716);
  x.fillText(e.dg[0],-4.5*n,vb);
  for(let i=1;i<=6;i++)x.fillText(e.dg[i],(3+3.5+7*(i-1))*n,vb);
  for(let i=7;i<=12;i++)x.fillText(e.dg[i],(50+3.5+7*(i-7))*n,vb);
  x.restore();
}
function draw(){
  const c=$('design');c.width=400;c.height=800;const x=c.getContext('2d');
  x.fillStyle='#fff';x.fillRect(0,0,400,800);x.fillStyle='#000';
  for(const s of shapes){
    if(s.t==='L')x.fillRect(R(s.x),R(s.y),R(s.w),R(s.h));
    else if(s.t==='R'){const X=R(s.x),Y=R(s.y),Wd=R(s.w),Ht=R(s.h);
      x.fillRect(X,Y,Wd,s.vs);x.fillRect(X,Y+Ht-s.vs,Wd,s.vs);
      x.fillRect(X,Y,s.hs,Ht);x.fillRect(X+Wd-s.hs,Y,s.hs,Ht)}
    else if(s.t==='Y'&&s.stored){ // el logo vive en la impresora: la vista previa solo marca su lugar
      const bw=s.b?s.b.w:112,bh=s.b?s.b.h:390;x.fillStyle='#000';const X0=R(s.x),Y0=R(s.y),W0=R(bw),H0=R(bh);
      for(let k=0;k<H0;k+=8){x.fillRect(X0,Y0+k,W0,1)}x.fillRect(X0,Y0,2,H0);x.fillRect(X0+W0-2,Y0,2,H0);x.fillRect(X0,Y0,W0,2);x.fillRect(X0,Y0+H0-2,W0,2);
      x.fillStyle='#fff';x.fillRect(X0+W0/2-12,Y0+8,20,300);x.fillStyle='#000';x.save();x.font='16px Arial,sans-serif';x.translate(R(s.x+bw/2-5),R(s.y+16));x.rotate(Math.PI/2);
      x.fillText('LOGO (guardado en la impresora)',0,0);x.restore();x.fillStyle='#000'}
    else if(s.t==='Y')drawBmp(x,s);
    else if(s.t==='A'){const f=pf(s.font);drawText(x,{...s,font:f.name+','+(f.pt/2),b:null,fw:1})}
    else if(s.t==='W')drawText(x,s);
    else if(s.t==='B')drawEan(x,s);
    else log('Objeto no soportado: '+s.t);
  }
}

// Giro exacto píxel a píxel (sin remuestreo) y paso a blanco/negro.
function toBmp(){
  const W=800,H=400,src=$('design').getContext('2d').getImageData(0,0,400,800).data;
  const thr=num($('umbral').value,145),cw=$('giro').value==='cw',r180=$('r180').checked;
  const rb=W/8,size=62+rb*H,o=new Uint8Array(size),dv=new DataView(o.buffer);
  o[0]=66;o[1]=77;dv.setUint32(2,size,true);dv.setUint32(10,62,true);dv.setUint32(14,40,true);
  dv.setInt32(18,W,true);dv.setInt32(22,H,true);dv.setUint16(26,1,true);dv.setUint16(28,1,true);
  dv.setUint32(34,rb*H,true);dv.setUint32(46,2,true);dv.setUint32(50,2,true);o.set([0,0,0,0,255,255,255,0],54);
  const pv=new ImageData(400,800);
  for(let by=0;by<H;by++)for(let bx=0;bx<W;bx++){
    let px=bx,py=by;if(r180){px=W-1-px;py=H-1-py}
    const xd=cw?py:H-1-py,yd=cw?W-1-px:px,q=(yd*400+xd)*4;
    const white=(0.3*src[q]+0.59*src[q+1]+0.11*src[q+2])>=thr,p=(by*W+bx)*4;
    if(white)o[62+(H-1-by)*rb+(bx>>3)]|=0x80>>(bx&7);
  }
  for(let q=0;q<400*800*4;q+=4){const w=(0.3*src[q]+0.59*src[q+1]+0.11*src[q+2])>=thr;pv.data[q]=pv.data[q+1]=pv.data[q+2]=w?255:0;pv.data[q+3]=255}
  const c=$('prev');c.width=400;c.height=800;c.getContext('2d').putImageData(pv,0,0);
  return o;
}
// ---------- Modo nativo (como GoLabel): logo, Bebas Neue, código de barras, líneas y cuadros salen de la impresora;
// el texto en fuentes de Windows va como pequeñas imágenes (comando Q) en su posición.
// Página 800x400 puntos, giro fijo 90° antihorario: X'=Y del diseño, Y'=400-X del diseño.
function textLayer(){
  const c=document.createElement('canvas');c.width=400;c.height=800;const x=c.getContext('2d');
  x.fillStyle='#fff';x.fillRect(0,0,400,800);x.fillStyle='#000';
  for(const s of shapes){if(s.t==='W')drawText(x,s);else if(s.t==='Y'&&!s.stored)drawBmp(x,s)}
  const src=x.getImageData(0,0,400,800).data,thr=num($('umbral').value,145),W=800,H=400,L=new Uint8Array(W*H);
  for(let by=0;by<H;by++)for(let bx=0;bx<W;bx++){const q=(bx*400+(H-1-by))*4;
    if((0.3*src[q]+0.59*src[q+1]+0.11*src[q+2])<thr)L[by*W+bx]=1}
  return L;
}
// Los precios («$20.000») quedan alineados a la derecha, como el texto fijo de abajo («PRECIO POR KG»): el borde
// derecho es el de la plantilla (X + ancho guardado). Así un precio más corto o más largo no se descuadra.
function alinearPrecios(){
  for(const s of shapes){
    if(s.t!=='W'||s.rot||!s.b||!/^\$[\d.]+$/.test(s.data.trim())||!s.font)continue;
    const w=medir(s)-2,dx=s.b.w-w;
    if(Math.abs(dx)>3){s.x+=dx;s.b.w=w}
  }
}
function medir(s){
  const f=pf(s.font),k=s.fw*(cal.get(f.name)||1),c=document.createElement('canvas').getContext('2d');c.font=fontCss(f);
  return Math.ceil(Math.max(...s.data.split(/\r?\n/).map(l=>c.measureText(l).width))*k)+2;
}
function buildHybrid(qty){
  const e=new TextEncoder(),nl='\r\n',v=id=>$(id).value,PH=400,body=[],cmds=[];
  const T=t=>{cmds.push(t);body.push(e.encode(t))},L=textLayer();
  const q=(x,y,wb,h)=>{
    if(y<0){h+=y;y=0}if(x<0)x=0;if(x+wb*8>800)wb=Math.max(1,Math.floor((800-x)/8));if(y+h>PH)h=PH-y;if(h<=0)return;
    const o=new Uint8Array(wb*h);
    for(let j=0;j<h;j++)for(let i=0;i<wb*8;i++){const px=x+i,py=y+j;
      if(px>=0&&px<800&&py>=0&&py<PH&&L[py*800+px])o[j*wb+(i>>3)]|=0x80>>(i&7)}
    T(`Q${x},${y},${wb},${h}\n`);body.push(o);
  };
  for(const s of shapes){
    if(s.t==='R'){const x1=R(s.y);T(`R${x1},${R(PH-s.x-s.w)},${x1+R(s.h)-1},${R(PH-s.x)-1},${s.hs},${s.vs}${nl}`)}
    else if(s.t==='L'){const x1=R(s.y);T(`Lo,${x1},${R(PH-s.x-s.w)},${x1+R(s.h)-1},${R(PH-s.x)-1}${nl}`)}
    else if(s.t==='B'){
      if(s.sym&&s.sym!=='EAN13')throw new Error('Código de barras '+s.sym+' no soportado en modo nativo');
      const g=ean(s.data.replace(/\D/g,''));if(!g)throw new Error('Código de barras inválido: '+s.data);
      T(`BE,${R(s.y)},${R(PH-s.x)},${R(s.narrow)},${s.bwd},${s.bch},0,${s.cap==='None'?0:1},${g.dg}${nl}`);
    }
    else if(s.t==='A'){
      if(s.rot)throw new Error('Texto nativo girado no soportado');
      T(`V${s.fid},${R(s.y)},${R(PH-s.x)},${s.fmx},${s.fmy},${s.gap},3E,${s.data.replace(/\r?\n/g,' ')}${nl}`);
    }
    else if(s.t==='Y'&&s.stored)T(`Y${R(s.y)},${R(PH-s.x-(s.b?s.b.w:0))},${s.ident}${nl}`);
    else if(s.t==='Y'&&s.b){q(R(s.y),R(PH-s.x-R(s.b.w)),Math.ceil(s.b.h/8),R(s.b.w))}
    else if(s.t==='W'){
      if(!s.b)throw new Error('Texto sin medidas en la etiqueta');
      const m=medir(s),bw=s.rot?s.b.w:Math.max(s.b.w,m),bh=s.rot?Math.max(s.b.h,m):s.b.h;
      q(R(s.y),s.rot?R(PH-s.x):R(PH-s.x-Math.ceil(bw)),Math.ceil(bh/8),Math.ceil(bw));
    }
    else log('Objeto no soportado: '+s.t);
  }
  const cat=a=>{const n=a.reduce((t,u)=>t+u.length,0),o=new Uint8Array(n);let p=0;for(const u of a){o.set(u,p);p+=u.length}return o};
  const bodyBytes=cat(body),por_p=v('modo')==='p'||qty>20;
  const head=`^Q${v('alto')},${v('gap')}${nl}^W${v('ancho')}${nl}^H${v('osc')}${nl}^S${v('vel')}${nl}^AD${nl}^C1${nl}^R0${nl}~Q+0${nl}^O0${nl}^D0${nl}^E${v('parada')}${nl}~R255${nl}^XSET,ROTATION,0${nl}`;
  const parts=[e.encode(head)];
  if(por_p)parts.push(e.encode(`^P${qty}${nl}^L${nl}`),bodyBytes,e.encode(`E${nl}`));
  else for(let i=0;i<qty;i++)parts.push(e.encode(`^P1${nl}^L${nl}`),bodyBytes,e.encode(`E${nl}`));
  window.__trillaCmds=cmds;
  return cat(parts);
}
function buildJob(qty){
  const bmp=toBmp();
  if(HYB())return buildHybrid(qty);
  const e=new TextEncoder(),nl='\r\n',v=id=>$(id).value;
  const head=`~MDELG,LBL${nl}~EB,LBL,${bmp.length}${nl}`;
  const tail=`^Q${v('alto')},${v('gap')}${nl}^W${v('ancho')}${nl}^H${v('osc')}${nl}^S${v('vel')}${nl}^AD${nl}^E${v('parada')}${nl}^C1${nl}`;
  const blq=`^P1${nl}^L${nl}Y0,0,LBL${nl}E${nl}`,por_p=v('modo')==='p';
  const body=por_p?`^P${qty}${nl}^L${nl}Y0,0,LBL${nl}E${nl}`:blq.repeat(qty);
  const a=e.encode(head),b=e.encode(tail+body),out=new Uint8Array(a.length+bmp.length+b.length);
  out.set(a,0);out.set(bmp,a.length);out.set(b,a.length+bmp.length);
  return out;
}

// ---------- Ajustes guardados en este navegador ----------
const SAVED=['giro','r180','umbral','bch','dpx','ancho','alto','gap','osc','vel','parada','modo'];
try{const st=JSON.parse(localStorage.getItem('trilla_g300_cfg')||'{}');
  SAVED.forEach(id=>{if(id in st){const el=$(id);el.type==='checkbox'?el.checked=!!st[id]:el.value=st[id]}})}catch(e){}
const saveCfg=()=>{try{const st={};SAVED.forEach(id=>{const el=$(id);st[id]=el.type==='checkbox'?el.checked:el.value});
  st.prn=$('prn').value;localStorage.setItem('trilla_g300_cfg',JSON.stringify(st))}catch(e){}};
SAVED.concat(['prn']).forEach(id=>$(id).addEventListener('change',saveCfg));
const rebuild=async(redraw)=>{try{await ready;if(redraw)draw();buildJob(1)}catch(e){setStatus('❌ '+e.message,'bad')}};
['giro','r180','umbral'].forEach(id=>$(id).addEventListener('change',()=>rebuild(false)));
$('lognat').addEventListener('change',()=>{lockGiro();rebuild(true)});
['bch','dpx'].forEach(id=>$(id).addEventListener('change',()=>rebuild(true)));

// ---------- QZ Tray ----------
let printers=[], savedPrn='';
try{savedPrn=(JSON.parse(localStorage.getItem('trilla_g300_cfg')||'{}').prn)||''}catch(e){}
async function conectar(){
  if(typeof qz==='undefined')throw new Error('No se pudo cargar QZ Tray (revisa la conexión a internet)');
  if(!qz.websocket.isActive()){
    try{await qz.websocket.connect()}
    catch(e){throw new Error('No se pudo conectar con QZ Tray. Confirma que esté abierto en este computador y acepta el permiso del navegador y de QZ. ('+(e&&e.message||e)+')')}
  }
}
async function cargarImpresoras(){
  const list=await qz.printers.find();
  printers=Array.isArray(list)?list:[list];
  const sel=$('prn'),cur=sel.value||savedPrn;
  sel.innerHTML='<option value="">(automática: Godex)</option>'+printers.map(n=>`<option>${n}</option>`).join('');
  if(cur&&printers.includes(cur))sel.value=cur;
  return printers;
}
async function elegirImpresora(){
  if(!printers.length)await cargarImpresoras();
  const manual=$('prn').value; if(manual&&printers.includes(manual))return manual;
  const g=printers.find(n=>/g300|godex/i.test(n));
  if(!g)throw new Error('No encuentro la impresora Godex G300 en este computador. Ábrelo en ⚙️ Ajustes → Buscar y elige la impresora.');
  return g;
}
async function enviar(bytes,prn){
  await qz.print(qz.configs.create(prn),[{type:'raw',format:'command',flavor:'base64',data:b64(bytes)}]);
}
$('buscar').onclick=async()=>{
  try{setStatus('Buscando impresoras…');await conectar();await cargarImpresoras();setStatus('Impresoras encontradas: '+printers.length,'ok')}
  catch(e){setStatus('❌ '+(e.message||e),'bad')}
};
$('print').onclick=async()=>{
  const btn=$('print');
  try{
    await ready;
    const qty=Math.min(999,Math.max(1,parseInt($('qty').value)||1));$('qty').value=qty;
    if(qty>100&&!confirm(`¿Imprimir ${qty} etiquetas?`))return;
    btn.disabled=true;setStatus('Conectando con QZ Tray…');
    const T=[performance.now()];
    await conectar();T.push(performance.now());
    let prn=null,cache='';try{cache=localStorage.getItem('trilla_g300_prn_auto')||''}catch(e){}
    const man=$('prn').value;
    if(man)prn=man;else if(cache)prn=cache;else prn=await elegirImpresora();
    T.push(performance.now());
    setStatus('Enviando a '+prn+'…');
    const job=buildJob(qty);T.push(performance.now());
    try{await enviar(job,prn)}
    catch(e){ if(!man&&cache){try{localStorage.removeItem('trilla_g300_prn_auto')}catch(_){}prn=await elegirImpresora();await enviar(job,prn)} else throw e }
    T.push(performance.now());
    if(!man){try{localStorage.setItem('trilla_g300_prn_auto',prn)}catch(e){}}
    const d=i=>((T[i]-T[i-1])/1000).toFixed(1);
    setStatus(`✅ Enviado a ${prn}: ${qty} etiqueta${qty>1?'s':''} en ${((T[4]-T[0])/1000).toFixed(1)} s (conexión ${d(1)} · impresora ${d(2)} · imagen ${d(3)} · envío ${d(4)})`,'ok');
  }catch(e){setStatus('❌ '+(e&&e.message||e),'bad')}
  finally{setTimeout(()=>{btn.disabled=false},1500)}
};
$('head').onclick=async()=>{
  try{await conectar();const prn=await elegirImpresora();
    await qz.print(qz.configs.create(prn),[{type:'raw',format:'command',flavor:'plain',data:'~T\r\n'}]);
    setStatus('Patrón de prueba enviado: busca líneas blancas en lo que imprime','ok')}
  catch(e){setStatus('❌ '+(e&&e.message||e),'bad')}
};

function lockGiro(){const h=HYB();if(h){$('giro').value='ccw';$('r180').checked=false}$('giro').disabled=h;$('r180').disabled=h}
// ---------- Arranque: dibuja la vista previa ----------
ready=(async()=>{
  shapes=parse(new TextDecoder('utf-8').decode(Uint8Array.from(atob(EZPX_B64),c=>c.charCodeAt(0))));
  await loadFonts();
  lockGiro();
  if(HYB()){const fo=$('fonts');if(!fo.textContent){fo.className='small';fo.textContent='⚡ Modo nativo: logo, Bebas Neue, código de barras y líneas se imprimen desde la impresora (giro fijo 90° antihorario).'}}
  alinearPrecios();draw();buildJob(1);
})();
ready.catch(e=>setStatus('❌ No se pudo preparar la etiqueta: '+(e&&e.message||e),'bad'));
window.__trillaPanelReady=ready;
})();
</script></body></html>
"""

def panel_impresion(ezpx_bytes, titulo, altura=520):
    """Muestra el botón Imprimir (y la vista previa) para la etiqueta .ezpx ya generada."""
    html = (PANEL_IMPRESION_HTML
            .replace("__TITULO__", json.dumps(titulo, ensure_ascii=False).replace("<", "\\u003c"))
            .replace("__EZPX_B64__", base64.b64encode(ezpx_bytes).decode()))
    components.html(html, height=altura, scrolling=True)

# ==================== APP ====================
st.title("📋 Lista de Precios")

tab2, tab1, tab3 = st.tabs(["🔎 Consultar Lotes", "🆕 Nueva Recepción", "🔐 Administración"])

# ====================== TAB 1 - NUEVA RECEPCIÓN ======================
with tab1:
    st.subheader("📤 Nueva Recepción de Precios")

    if "uploader_counter" not in st.session_state:
        st.session_state.uploader_counter = 0

    if st.session_state.get("recepcion_exitosa", False):
        st.success("✅ Recepción exitosa")
        st.session_state.recepcion_exitosa = False

    pend_df = leer_pendientes()
    _ops = (["📤 Enviada desde la Calculadora"] if pend_df is not None else []) + ["📁 Subir archivo Excel"]
    if len(_ops) > 1:
        fuente = st.radio("Origen de los precios", _ops, horizontal=True, key=f"fuente_{st.session_state.uploader_counter}")
    else:
        fuente = _ops[0]
    desde_calc = fuente.startswith("📤")
    df = None
    if desde_calc:
        _env = str(pend_df["Enviado"].iloc[0]) if "Enviado" in pend_df.columns else ""
        st.caption(f"Precios enviados desde la Calculadora{' el ' + _env if _env else ''} · {len(pend_df)} fila(s), con todo el detalle de costos y márgenes.")
        df = preparar_precios(pend_df)
    else:
        uploaded_file = st.file_uploader(
            "Subir archivo Excel de precios (Modulo/ 3. 📊Calculadora de Precios -> 💰 Precios de Venta -> 📤Descargar Excel de Precios de Venta)",
            type=["xlsx", "xls"],
            key=f"uploader_key_{st.session_state.uploader_counter}"
        )
        if uploaded_file:
            df = cargar_precios(uploaded_file)

    if df is not None:
        fecha_llegada = st.date_input("Fecha de llegada a Bodega", value=None)
        st.subheader("Vista previa del lote")
        columnas_mostrar = ["Lote", "Productos", "Precio Venta Bruto", "Precio KG"]
        df_preview = df[columnas_mostrar + ["N°"]].copy()
        styled_df = style_by_numero(df_preview)
        st.dataframe(styled_df, use_container_width=True, hide_index=True)
        _cols_det = ["N°", "Productos"] + [c for c in DETALLE_COLS if c in df.columns]
        with st.expander("📊 Detalle de costos, insumos y márgenes que se guardará con el lote"):
            if len(_cols_det) <= 2:
                st.caption("Este archivo no trae detalle de costos (solo precios).")
            else:
                st.dataframe(df[_cols_det + ["Precio Venta Bruto", "Precio KG"]], use_container_width=True, hide_index=True)
        if st.button("📦 Recepcionar Lotes", type="primary", disabled=fecha_llegada is None):
            guardar_lote_historial(df, fecha_llegada)
            if desde_calc:
                try:
                    limpiar_pendientes()
                except Exception as e:
                    st.warning(f"No se pudo limpiar el envío pendiente: {e}")
            st.session_state.recepcion_exitosa = True
            st.session_state.uploader_counter += 1
            st.rerun()

# ====================== TAB 2 - CONSULTAR LOTES ======================
with tab2:
    st.subheader("🔎 Consultar Lotes Recibidos")
    lotes_fechas = listar_lotes_con_fecha()
    if lotes_fechas:
        fechas_map = dict(lotes_fechas)
        lote_seleccionado = st.selectbox(
            "Seleccionar Lote (por fecha de llegada a bodega)",
            [""] + [l for l, _ in lotes_fechas],
            index=0,
            format_func=lambda l: "" if not l else f"{fechas_map.get(l, 's/f')} · {l}",
            placeholder="Escribe para buscar o selecciona un lote..."
        )
        if st.button("Cargar Información del Lote", type="primary", disabled=not lote_seleccionado):
            data = cargar_historial_lote(lote_seleccionado)
            if data:
                st.session_state.data_lote = data
                st.success(f"✅ Lote cargado: **{data['lote']}**")
            else:
                st.error(f"No se encontró información para el lote '{lote_seleccionado}'")

        if st.session_state.get("data_lote"):
            data = st.session_state.data_lote
            st.success(f"**Lote:** {data['lote']} | **Fecha llegada:** {format_fecha_chilena(data['fecha_llegada'])}")
            df_lote_completo = pd.DataFrame(data["productos"])
            asign, familias = resolver_familias(data["productos"])

            # ---------- TABLA Y ETIQUETA INDIVIDUAL ----------
            df_lote = df_lote_completo.copy()
            busqueda = st.text_input(
                "🔎 Buscar producto",
                placeholder="Escribe una o más palabras (ej: pasas 1kg, clavo, env 250)...",
                key=f"busqueda_{data['lote']}",
            )
            if busqueda.strip():
                palabras = _norm(busqueda).split()
                coincide = df_lote["Productos"].map(lambda p: all(w in _norm(p) for w in palabras))
                df_lote = df_lote[coincide].reset_index(drop=True)
                st.caption(f"{len(df_lote)} coincidencia(s)")

            if df_lote.empty:
                st.info("No hay productos que coincidan con la búsqueda.")
                selection = {"selection": {"rows": []}}
            else:
                styled_lote = style_by_numero(df_lote)
                selection = st.dataframe(
                    styled_lote,
                    use_container_width=True,
                    hide_index=True,
                    on_select="rerun",
                    selection_mode="single-row",
                    key=f"tabla_lote_{data['lote']}_{_norm(busqueda)}"
                )

            if len(selection["selection"]["rows"]) > 0:
                fila = df_lote.iloc[selection["selection"]["rows"][0]]
                producto = str(fila["Productos"])
                precio_bruto = fila["Precio Venta Bruto"]
                precio_kg = fila["Precio KG"]

                if st.session_state.get("current_producto") != producto:
                    st.session_state.current_producto = producto
                    for k in ("etiqueta_bytes", "etiqueta_info", "etiqueta_firma", "etiqueta_error"):
                        st.session_state.pop(k, None)

                st.info(f"**Producto seleccionado:** {producto}")

                madre, alternativas = asign.get(producto, (producto, []))
                if alternativas:
                    st.warning("⚠️ Este producto podría pertenecer a más de un producto madre de este lote. "
                               "Elige de cuál tomar los datos.")
                    madre = st.selectbox("Producto madre", [madre] + alternativas, key=f"madre_{producto}")
                if _norm(madre) != _norm(producto):
                    st.caption(f"🔗 Datos tomados del producto madre: **{madre}**")
                guardado = datos_completos(obtener_datos_producto(data["lote"], madre))
                usar_guardados = False
                if guardado:
                    st.success(
                        f"📌 **Datos guardados para el lote {data['lote']}** · Origen: **{guardado['origen']}** · "
                        f"Producción: **{guardado['fecha_produccion']}** · Vencimiento: **{guardado['fecha_vencimiento']}**"
                    )
                    modo = st.radio(
                        "¿Qué datos usar para la etiqueta?",
                        ["♻️ Usar datos guardados", "✏️ Corregir datos"],
                        horizontal=True, key=f"modo_{producto}"
                    )
                    usar_guardados = modo.startswith("♻️")
                else:
                    st.caption("Este producto (o su producto madre) aún no tiene origen ni fechas en este lote: ingrésalos y quedarán guardados para todo su grupo.")
                modo_actual = "guardados" if usar_guardados else "nuevos"

                if usar_guardados:
                    # Generación automática: sin pasos intermedios
                    firma = (producto, data["lote"], precio_bruto, precio_kg,
                             guardado["origen"], guardado["fecha_produccion"], guardado["fecha_vencimiento"])
                    if st.session_state.get("etiqueta_firma") != firma:
                        with st.spinner("Generando etiqueta con los datos guardados..."):
                            bytes_et, err = generar_etiqueta_producto(
                                producto, data["lote"], precio_bruto, precio_kg,
                                guardado["fecha_produccion"], guardado["fecha_vencimiento"], guardado["origen"])
                        st.session_state.etiqueta_firma = firma
                        st.session_state.etiqueta_bytes = bytes_et
                        st.session_state.etiqueta_error = err
                        st.session_state.etiqueta_info = {
                            "producto": producto, "modo": "guardados",
                            "item": {"producto": producto, "origen": guardado["origen"],
                                     "fecha_prod": guardado["fecha_produccion"],
                                     "fecha_venc": guardado["fecha_vencimiento"]},
                        } if bytes_et else None
                    if st.session_state.get("etiqueta_error"):
                        st.error(f"❌ {st.session_state.etiqueta_error} ('{producto}')")
                else:
                    st.subheader("📋 Datos para la etiqueta")
                    st.caption(f"Se guardan para **{madre}** y se aplican a sus {max(1, len(familias.get(madre, [])))} "
                               "producto(s) de este lote.")
                    origen = st.selectbox("País de Origen", options=["Seleccione un país..."] + PAISES, index=0, key=f"origen_{producto}")
                    fecha_prod = st.date_input("Fecha de Producción", value=None, key=f"prod_{producto}", format="DD/MM/YYYY")
                    fecha_venc = st.date_input("Fecha de Vencimiento", value=None, key=f"venc_{producto}", format="DD/MM/YYYY")
                    disabled = (origen == "Seleccione un país..." or fecha_prod is None or fecha_venc is None)

                    if st.button("🚀 Confirmar y generar etiqueta", type="primary", disabled=disabled):
                        fp, fv = fecha_prod.strftime("%m/%Y"), fecha_venc.strftime("%m/%Y")
                        with st.spinner("Generando etiqueta..."):
                            bytes_et, err = generar_etiqueta_producto(
                                producto, data["lote"], precio_bruto, precio_kg, fp, fv, origen)
                        st.session_state.etiqueta_firma = None  # invalida la generación automática
                        st.session_state.etiqueta_bytes = bytes_et
                        st.session_state.etiqueta_error = None
                        if bytes_et:
                            st.session_state.etiqueta_info = {
                                "producto": producto, "modo": "nuevos",
                                "item": {"producto": madre, "origen": origen, "fecha_prod": fp, "fecha_venc": fv},
                            }
                            guardar_datos_productos(data["lote"], [st.session_state.etiqueta_info["item"]])
                        else:
                            st.session_state.etiqueta_info = None
                            st.error(f"❌ {err} ('{producto}')")

                info = st.session_state.get("etiqueta_info")
                if (info and info["producto"] == producto and info["modo"] == modo_actual
                        and st.session_state.get("etiqueta_bytes")):
                    st.success("✅ Etiqueta lista")
                    st.download_button(
                        label="⬇️ Descargar etiqueta",
                        data=st.session_state.etiqueta_bytes,
                        file_name=f"{producto} - {data['lote']}.ezpx".replace("/", "-"),
                        mime="application/xml",
                        type="primary",
                        key=f"dl_{producto}",
                    )
                    st.markdown("##### 🖨️ Imprimir directamente (Godex G300)")
                    st.caption("Requiere QZ Tray abierto en el computador de la impresora. "
                               "Si no imprime, usa «Descargar etiqueta» y ábrela en GoLabel.")
                    panel_impresion(st.session_state.etiqueta_bytes,
                                    f"Etiqueta: {producto} · Lote {data['lote']}")
    else:
        st.info("Aún no hay lotes recepcionados")

# ====================== TAB 3 - ADMINISTRACIÓN ======================
with tab3:
    st.subheader("🔐 Administración")

    if not st.session_state.get("admin_mode", False):
        st.info("🔒 Activa el **Modo Administrador** al final de la barra lateral para ver esta sección.")
    else:
        if st.session_state.get("adm_msg"):
            st.success(st.session_state.pop("adm_msg"))

        sub_a, sub_b, sub_c = st.tabs(["✏️ Editar registros de lotes", "🏷️ Origen y fechas por lote", "📊 Detalle de costos y márgenes"])

        # ---------- EDITAR LOTES ----------
        with sub_a:
            df_hist = load_sheet(HISTORIAL_SHEET)
            if df_hist.empty:
                st.info("No hay registros para editar")
            else:
                lote_edit = st.selectbox("Lote a editar", [""] + listar_lotes_recibidos(), key="adm_lote",
                                         placeholder="Selecciona un lote...")
                if lote_edit:
                    idx = df_hist.index[df_hist["lote"].astype(str) == str(lote_edit)][0]
                    fila_h = df_hist.loc[idx]
                    try:
                        prods = json.loads(fila_h["productos_json"])
                    except Exception:
                        prods = []
                    fecha_dt = pd.to_datetime(fila_h["fecha_llegada"], errors="coerce")
                    fecha_actual = fecha_dt.date() if pd.notna(fecha_dt) else datetime.now().date()

                    with st.form(f"adm_form_{lote_edit}"):
                        c1, c2 = st.columns(2)
                        nuevo_nombre = c1.text_input("Lote", value=str(fila_h["lote"]), key=f"adm_nom_{lote_edit}")
                        fecha_ll = c2.date_input("Fecha de llegada a Bodega", value=fecha_actual,
                                                 format="DD/MM/YYYY", key=f"adm_fecha_{lote_edit}")
                        st.caption("Edita, agrega o elimina filas. Los precios pueden escribirse como 1500 o $1.500. "
                                   "Las filas sin producto se ignoran. Nada se guarda ni se recarga hasta presionar **Guardar cambios**.")
                        df_prod = pd.DataFrame(prods, columns=["N°", "Productos", "Precio Venta Bruto", "Precio KG"])
                        editado = st.data_editor(
                            df_prod, num_rows="dynamic", hide_index=True, use_container_width=True,
                            key=f"adm_ed_{lote_edit}",
                            column_config={
                                "N°": st.column_config.NumberColumn("N°", step=1),
                                "Productos": st.column_config.TextColumn("Productos"),
                                "Precio Venta Bruto": st.column_config.TextColumn("Precio Venta Bruto"),
                                "Precio KG": st.column_config.TextColumn("Precio KG"),
                            },
                        )
                        guardar_adm = st.form_submit_button("💾 Guardar cambios", type="primary")

                    if guardar_adm:
                        nombre = nuevo_nombre.strip()
                        errores, registros = [], []
                        if not nombre:
                            errores.append("El nombre del lote no puede estar vacío.")
                        elif nombre != str(lote_edit) and nombre in df_hist["lote"].astype(str).tolist():
                            errores.append(f"Ya existe un lote llamado '{nombre}'.")
                        for _, row in editado.iterrows():
                            prod = "" if pd.isna(row["Productos"]) else str(row["Productos"]).strip()
                            if not prod:
                                continue
                            pb, pk = normalizar_precio(row["Precio Venta Bruto"]), normalizar_precio(row["Precio KG"])
                            if pb is None or pk is None:
                                errores.append(f"Precio inválido o vacío en '{prod}'.")
                                continue
                            n = pd.to_numeric(row["N°"], errors="coerce")
                            registros.append({"N°": 0 if pd.isna(n) else int(n), "Productos": prod,
                                              "Precio Venta Bruto": pb, "Precio KG": pk})
                        if not registros and not errores:
                            errores.append("El lote debe tener al menos un producto.")
                        if errores:
                            for e in errores:
                                st.error(e)
                        else:
                            df_hist.loc[idx, "lote"] = nombre
                            df_hist.loc[idx, "fecha_llegada"] = fecha_ll.strftime("%Y-%m-%d")
                            df_hist.loc[idx, "productos_json"] = json.dumps(registros, ensure_ascii=False)
                            save_sheet(HISTORIAL_SHEET, df_hist)
                            sincronizar_detalle_lote(lote_edit, nombre, fecha_ll.strftime("%Y-%m-%d"), registros)
                            if nombre != str(lote_edit):
                                mover_o_borrar_datos_lote(lote_edit, nombre)
                            st.session_state.pop("data_lote", None)
                            st.session_state.adm_msg = f"✅ Lote '{nombre}' actualizado"
                            st.rerun()

                    with st.expander("🗑️ Eliminar este lote"):
                        st.warning("Se elimina el registro del historial y sus datos de origen/fechas. Esta acción no se puede deshacer.")
                        confirmar = st.checkbox("Confirmo que quiero eliminar este lote", key=f"adm_conf_{lote_edit}")
                        if st.button("Eliminar lote", disabled=not confirmar, key="adm_del"):
                            save_sheet(HISTORIAL_SHEET, df_hist.drop(index=idx).reset_index(drop=True), allow_empty=True)
                            eliminar_detalle_lote(lote_edit)
                            mover_o_borrar_datos_lote(lote_edit)
                            st.session_state.pop("data_lote", None)
                            st.session_state.adm_msg = f"🗑️ Lote '{lote_edit}' eliminado"
                            st.rerun()

        # ---------- ORIGEN Y FECHAS POR LOTE (POR PRODUCTO MADRE) ----------
        with sub_b:
            lote_dp = st.selectbox("Lote", [""] + listar_lotes_recibidos(), key="adm_lote_dp",
                                   placeholder="Selecciona un lote...")
            if lote_dp:
                data_l = cargar_historial_lote(lote_dp)
                if data_l:
                    editor_datos_lote(lote_dp, data_l["productos"], "adm")

        # ---------- DETALLE DE COSTOS Y MÁRGENES (historial completo) ----------
        with sub_c:
            st.caption("Historial completo de cada lote con costos, insumos, MOD/MOI, márgenes y precios, tal como los calculó la "
                       "Calculadora (se guarda al recepcionar). «Precio Venta Bruto» es el precio ya redondeado.")
            det = cargar_detalle()
            lotes_rec = listar_lotes_recibidos()
            sin_det = [l for l in lotes_rec if str(l).strip() not in set(det["lote"].str.strip())]
            f1, f2 = st.columns(2)
            lote_f = f1.selectbox("Lote", ["(todos)"] + lotes_rec, key="det_lote")
            busca_d = f2.text_input("🔎 Buscar producto", key="det_busca", placeholder="Escribe una o más palabras...")
            v = det
            if lote_f != "(todos)":
                v = v[v["lote"].str.strip() == str(lote_f).strip()]
            if busca_d.strip():
                _pal = _norm(busca_d).split()
                v = v[v["Productos"].map(lambda p: all(w in _norm(p) for w in _pal))]
            if v.empty:
                st.info("No hay detalle guardado para esta selección." if not det.empty else
                        "Aún no hay detalle guardado: se guarda automáticamente al recepcionar un lote nuevo.")
            else:
                v = v.assign(_f=pd.to_datetime(v["fecha_llegada"], errors="coerce"), _n=pd.to_numeric(v["N°"], errors="coerce"))
                v = v.sort_values(["_f", "lote", "_n"], ascending=[False, True, True], na_position="last")
                vista = v.drop(columns=["_f", "_n", "fecha_recepcion"]).copy()
                vista["fecha_llegada"] = vista["fecha_llegada"].map(format_fecha_chilena)
                vista = vista.rename(columns={"lote": "Lote", "fecha_llegada": "Llegada"})
                st.caption(f"{len(vista)} fila(s) · {vista['Lote'].nunique()} lote(s)")
                st.dataframe(vista, use_container_width=True, hide_index=True, height=480)
                _buf = BytesIO()
                with pd.ExcelWriter(_buf, engine="openpyxl") as _xw:
                    vista.to_excel(_xw, index=False, sheet_name="Detalle")
                st.download_button("📥 Descargar detalle (Excel)", _buf.getvalue(), file_name="Detalle_lotes_precios.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            if sin_det:
                st.info(f"{len(sin_det)} lote(s) recepcionados antes de que se guardara el detalle: " + ", ".join(map(str, sin_det[:8]))
                        + ("…" if len(sin_det) > 8 else ""))
            with st.expander("➕ Completar el detalle de un lote anterior desde su Excel"):
                st.caption("Sube el Excel de Precios de Venta de la Calculadora de ese lote: se guarda el detalle de los productos que "
                           "coinciden por nombre con el lote ya registrado (los precios del lote no se modifican).")
                l_b = st.selectbox("Lote", [""] + lotes_rec, key="det_bf_lote", placeholder="Selecciona un lote...")
                up_b = st.file_uploader("Excel de Precios de Venta", type=["xlsx", "xls"], key="det_bf_up")
                if l_b and up_b:
                    dfb = cargar_precios(up_b)
                    data_b = cargar_historial_lote(l_b)
                    if dfb is not None and data_b:
                        guardados = {_norm(p["Productos"]): p for p in data_b["productos"]}
                        dfb = dfb[dfb["Productos"].map(lambda x: _norm(x) in guardados)].reset_index(drop=True)
                        st.caption(f"{len(dfb)} producto(s) del Excel coinciden con el lote «{l_b}» ({len(guardados)} registrados).")
                        if not dfb.empty and st.button("💾 Guardar detalle en este lote", type="primary", key="det_bf_ok"):
                            for c_ in ("Precio Venta Bruto", "Precio KG"):     # se respetan los precios ya registrados en el lote
                                dfb[c_] = [guardados[_norm(x)].get(c_, y) for x, y in zip(dfb["Productos"], dfb[c_])]
                            dfb["N°"] = [guardados[_norm(x)].get("N°", y) for x, y in zip(dfb["Productos"], dfb["N°"])]
                            try:
                                guardar_detalle_lote(dfb, l_b, data_b["fecha_llegada"], data_b["fecha_recepcion"])
                                st.session_state.adm_msg = f"✅ Detalle del lote '{l_b}' guardado ({len(dfb)} productos)"
                                st.rerun()
                            except Exception as e:
                                st.error(f"No se pudo guardar el detalle: {e}")

st.caption("Desarrollado para La Trilla con ❤️ • Datos en Google Sheets v1.7 (detalle de costos y márgenes en el historial)")

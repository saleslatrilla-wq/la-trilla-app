import streamlit as st
import pandas as pd
from io import BytesIO
import re
import math
import time
from datetime import datetime
from gspread.exceptions import APIError, WorksheetNotFound
from gspread.utils import rowcol_to_a1

st.set_page_config(page_title="Precios App", layout="wide", initial_sidebar_state="collapsed")
st.title("📊 Automatizador de Precios")

spreadsheet = st.session_state.google_spreadsheet

def normalize_numeric_string(val):
    if isinstance(val, str):
        stripped = val.strip()
        if stripped == "":
            return ""
        if ',' in stripped and '.' not in stripped:
            try:
                return float(stripped.replace(',', '.'))
            except ValueError:
                return val
        try:
            f = float(stripped)
            return int(f) if f == int(f) else f
        except ValueError:
            return val
    return val

# ---------------------------------------------------------------------------
# Acceso a Google Sheets (con reintentos y escritura segura)
# ---------------------------------------------------------------------------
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

def _get_ws(sheet_name):
    try:
        return _retry(spreadsheet.worksheet, sheet_name)
    except WorksheetNotFound:
        return _retry(spreadsheet.add_worksheet, title=sheet_name, rows=1000, cols=20)

def _ensure_size(ws, rows, cols):
    if ws.row_count < rows or ws.col_count < cols:
        _retry(ws.resize, rows=max(ws.row_count, rows + 50), cols=max(ws.col_count, cols))

def load_sheet(sheet_name):
    # IMPORTANTE: si la lectura falla NO devolvemos una tabla vacía (eso era lo que
    # luego terminaba sobreescribiendo la planilla). Mostramos el error y detenemos.
    try:
        worksheet = _get_ws(sheet_name)
        all_values = _retry(worksheet.get_all_values)
    except Exception as e:
        st.error(f"❌ No se pudo leer la hoja '{sheet_name}' de Google Sheets ({e}). "
                 "Espera unos segundos y recarga la página. No se modificó ningún dato.")
        st.stop()
    if not all_values or len(all_values) < 2:
        return pd.DataFrame()
    headers = all_values[0]
    rows = all_values[1:]
    df = pd.DataFrame(rows, columns=headers)
    for col in df.columns:
        df[col] = df[col].apply(normalize_numeric_string)
    return df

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

def save_df(df, sheet_name, allow_empty=False):
    """
    Guardado SEGURO:
      1) Se niega a guardar si la tabla viene vacía y la hoja tiene datos.
      2) Guarda un respaldo de la versión anterior en la hoja '_backup_<nombre>'.
      3) Primero ESCRIBE los datos nuevos y recién después limpia lo que sobra
         (antes se hacía clear() primero: si algo fallaba en medio, quedaba todo vacío).
    """
    if df is None or len(df.columns) == 0:
        raise ValueError("la tabla no tiene columnas; se canceló el guardado para no borrar la hoja")

    worksheet = _get_ws(sheet_name)
    old = _retry(worksheet.get_all_values, value_render_option="UNFORMATTED_VALUE")
    old_rows = len(old)
    old_cols = max((len(r) for r in old), default=0)

    if df.empty and old_rows > 1 and not allow_empty:
        raise ValueError("la tabla en memoria está vacía pero la hoja tiene datos; se canceló el guardado para no borrarlos")

    rows = [[_to_native(c) for c in df.columns.tolist()]]
    for _, r in df.astype(object).iterrows():
        rows.append([_to_native(v) for v in r])
    n_rows, n_cols = len(rows), len(rows[0])

    # Respaldo de la versión anterior (solo si realmente había datos)
    if old_rows > 1:
        bk = _get_ws(f"_backup_{sheet_name}")
        _ensure_size(bk, old_rows, old_cols)
        _retry(bk.clear)
        _retry(bk.update, values=old, range_name="A1", value_input_option="RAW")

    _ensure_size(worksheet, n_rows, n_cols)
    _retry(worksheet.update, values=rows, range_name="A1", value_input_option="RAW")

    # Limpiar sobrantes (filas/columnas que ya no existen)
    if old_rows > n_rows:
        _retry(worksheet.batch_clear, [f"A{n_rows + 1}:{rowcol_to_a1(old_rows, max(old_cols, n_cols))}"])
    if old_cols > n_cols:
        _retry(worksheet.batch_clear, [f"{rowcol_to_a1(1, n_cols + 1)}:{rowcol_to_a1(old_rows, old_cols)}"])

def save_sheet(sheet_name, df):
    if df is None or len(df.columns) == 0:
        return
    save_df(df, sheet_name, allow_empty=True)


# ---------------------------------------------------------------------------
# Tabla editable en formulario: NO recarga la app en cada celda editada.
# Los cambios se envían todos juntos al presionar "Guardar".
# ---------------------------------------------------------------------------
def _celdas_iguales(a, b):
    try:
        if pd.isna(a) and pd.isna(b):
            return True
    except (TypeError, ValueError):
        pass
    return a == b

def tabla_editable(name, state_key, sheet_name, label, df_to_show, original_indices,
                   unlocked, column_config, editable_cols):
    ver = st.session_state.get(f"_ver_{name}", 0)
    msg = st.session_state.pop(f"_toast_{name}", None)
    if msg:
        st.toast(msg)

    with st.form(f"form_edit_{name}"):
        edited = st.data_editor(
            df_to_show,
            use_container_width=True,
            num_rows="fixed",
            disabled=not unlocked,
            column_config=column_config,
            hide_index=True,
            key=f"{name}_editor_v{ver}",
        )
        st.caption("Puedes editar varias celdas con calma: nada se guarda ni se recarga hasta que presiones **Guardar**.")
        col_a, col_b, _ = st.columns([1, 1, 2])
        guardar = col_a.form_submit_button(f"💾 Guardar cambios {label}", type="primary", disabled=not unlocked)
        eliminar = col_b.form_submit_button("🗑️ Eliminar seleccionados")

    if guardar:
        edited_r = edited.reset_index(drop=True)
        base = df_to_show.reset_index(drop=True)
        nuevo = st.session_state[state_key].copy()
        cambios = 0
        for pos, orig_idx in enumerate(original_indices):
            for col in editable_cols:
                nv = edited_r.at[pos, col]
                ov = base.at[pos, col]
                if not _celdas_iguales(nv, ov):
                    nuevo.at[orig_idx, col] = nv
                    cambios += 1
        if cambios == 0:
            st.info("No hay cambios para guardar.")
        else:
            try:
                save_df(nuevo, sheet_name)
            except Exception as e:
                st.error(f"❌ No se guardó nada en '{sheet_name}' (la hoja quedó intacta): {e}")
            else:
                st.session_state[state_key] = nuevo
                st.session_state[f"_ver_{name}"] = ver + 1
                st.session_state[f"_toast_{name}"] = f"✅ {label} guardado correctamente ({cambios} celda(s))"
                st.rerun()

    if eliminar:
        sel = edited["Seleccionar"].fillna(False).astype(bool).tolist()
        idxs = [original_indices[i] for i, v in enumerate(sel) if v]
        if idxs:
            st.session_state[f"confirm_del_{name}"] = idxs
        else:
            st.warning("No hay filas seleccionadas")

    pend = st.session_state.get(f"confirm_del_{name}")
    if pend:
        st.warning(f"¿Estás seguro de eliminar permanentemente **{len(pend)} fila(s)** de la base de datos? "
                   f"(Se guarda un respaldo de la versión anterior en la hoja '_backup_{sheet_name}')")
        c1, c2 = st.columns(2)
        if c1.button("Sí, eliminar", key=f"yes_del_{name}"):
            nuevo = st.session_state[state_key].drop(pend).reset_index(drop=True)
            try:
                save_df(nuevo, sheet_name, allow_empty=True)
            except Exception as e:
                st.error(f"❌ No se eliminó nada (la hoja quedó intacta): {e}")
            else:
                st.session_state[state_key] = nuevo
                st.session_state.pop(f"confirm_del_{name}", None)
                st.session_state[f"_ver_{name}"] = ver + 1
                st.session_state[f"_toast_{name}"] = "🗑️ Registro eliminado correctamente"
                st.rerun()
        if c2.button("Cancelar", key=f"cancel_del_{name}"):
            st.session_state.pop(f"confirm_del_{name}", None)
            st.rerun()

def load_df(sheet_name, columns=None):
    df = load_sheet(sheet_name)
    if df.empty and columns is not None:
        df = pd.DataFrame(columns=columns)
    return df

def save_reception(df, metadata):
    save_sheet("last_reception_df", df)
    meta_df = pd.DataFrame([metadata])
    save_sheet("last_reception_metadata", meta_df)

def load_reception():
    df = load_sheet("last_reception_df")
    meta_df = load_sheet("last_reception_metadata")
    if not meta_df.empty:
        metadata = meta_df.iloc[0].to_dict()
        return df, metadata
    return None, None

def calcular_redondeo(precio_bruto, costo_total, comision_pct, margen_objetivo=40.0):
    """
    Redondea el precio al múltiplo de 50 más cercano siguiendo la política:
    - Si termina en 0-25 → bajar al múltiplo de 50 inferior
    - Si al bajar el margen cae bajo el objetivo → subir en su lugar
    - Si termina en 26-49 → subir al múltiplo de 50 superior
    """
    if precio_bruto <= 0:
        return 0

    resto = precio_bruto % 50

    if resto <= 25:
        candidato = precio_bruto - resto
    else:
        candidato = precio_bruto + (50 - resto)

    # Si bajamos, verificar que no caiga el margen bajo el objetivo
    if resto <= 25 and candidato < precio_bruto:
        precio_neto_cand = candidato / 1.19
        if precio_neto_cand > 0:
            costos_venta_cand = precio_neto_cand * comision_pct / 100
            utilidad_cand = precio_neto_cand - costo_total - costos_venta_cand
            margen_cand = (utilidad_cand / precio_neto_cand * 100)
            
            if margen_cand < margen_objetivo:
                candidato = precio_bruto + (50 - resto)

    return int(candidato)

# ==================== ENVÍO DIRECTO A LISTA DE PRECIOS ====================
HIST_COLS = ["lote", "fecha_llegada", "fecha_recepcion", "productos_json"]
DET_COLS_LP = ["Producto", "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", "Margen Configurado", "Margen Real",
               "Utilidad Neta", "IVA", "Costos de Venta", "Precio Venta Neto", "Bruto sin redondeo"]
DET_ALL = ["lote", "fecha_llegada", "fecha_recepcion", "N°", "Productos", "Precio Venta Bruto", "Precio KG"] + DET_COLS_LP

def _leer_texto(sheet_name, cols):
    """Lee una hoja como texto. Si no existe, devuelve una tabla vacía (sin crearla)."""
    try:
        ws = _retry(spreadsheet.worksheet, sheet_name)
    except WorksheetNotFound:
        return pd.DataFrame(columns=cols)
    vals = _retry(ws.get_all_values)
    d = pd.DataFrame(vals[1:], columns=vals[0]) if len(vals) >= 2 else pd.DataFrame(columns=cols)
    for c in cols:
        if c not in d.columns:
            d[c] = ""
    return d

def enviar_a_lista_precios(df_precios, fecha_llegada):
    """Registra el lote en 'historial_precios' (lo que ve Lista de Precios) y su detalle completo en 'historial_detalle'."""
    import json
    d = df_precios.rename(columns={"Precio Venta Bruto": "Bruto sin redondeo"}).rename(
        columns={"Subproducto": "Productos", "Redondeo": "Precio Venta Bruto"})
    ok = (d["Precio Venta Bruto"].astype(str).str.strip() != "") & (d["Precio KG"].astype(str).str.strip() != "")
    d = d[ok].reset_index(drop=True)
    if d.empty:
        raise ValueError("no hay productos con precio de venta calculado (revisa que tengan margen configurado).")
    d["N°"] = pd.to_numeric(d["N°"], errors="coerce").fillna(0).astype(int)
    lote = str(d["Lote"].iloc[0]).strip()
    fl = fecha_llegada.strftime("%Y-%m-%d")
    fr = datetime.now().strftime("%Y-%m-%d")

    # Primero se lee todo (si algo falla aquí, no se ha modificado nada)
    hist = _leer_texto("historial_precios", HIST_COLS)[HIST_COLS]
    det = _leer_texto("historial_detalle", DET_ALL)[DET_ALL]
    existia = bool((hist["lote"].astype(str).str.strip() == lote).any())

    prods = [{"N°": int(r["N°"]), "Productos": str(r["Productos"]), "Precio Venta Bruto": str(r["Precio Venta Bruto"]),
              "Precio KG": str(r["Precio KG"])} for _, r in d.iterrows()]
    nuevo_h = pd.DataFrame([{"lote": lote, "fecha_llegada": fl, "fecha_recepcion": fr,
                             "productos_json": json.dumps(prods, ensure_ascii=False)}])
    hist = pd.concat([hist[hist["lote"].astype(str).str.strip() != lote], nuevo_h], ignore_index=True)
    save_df(hist, "historial_precios")

    nuevo_d = pd.DataFrame({"lote": lote, "fecha_llegada": fl, "fecha_recepcion": fr}, index=d.index)
    for c in ["N°", "Productos", "Precio Venta Bruto", "Precio KG"]:
        nuevo_d[c] = d[c].values
    for c in DET_COLS_LP:
        nuevo_d[c] = d[c].astype(str).values if c in d.columns else ""
    det = pd.concat([det[det["lote"].astype(str).str.strip() != lote], nuevo_d[DET_ALL]], ignore_index=True)
    det["N°"] = pd.to_numeric(det["N°"], errors="coerce").fillna(0).astype(int)
    try:
        save_df(det, "historial_detalle")
    except Exception as e:
        raise RuntimeError(f"el lote se registró en el historial, pero no se pudo guardar el detalle de costos: {e}")
    return (f"✅ Lote {lote} {'actualizado' if existia else 'enviado'} a Lista de Precios: {len(d)} producto(s) con todo el detalle · "
            f"llegada {fecha_llegada:%d/%m/%Y}. La fecha se puede corregir en Lista de Precios → Administración.")


tab1, tab2, tab3 = st.tabs(["📥 Recepción", "⚙️ Configuración", "💰 Precios de Venta"])

with tab1:
    st.subheader("Datos de Recepción")
    if "reception_df" not in st.session_state:
        df_saved, meta_saved = load_reception()
        if df_saved is not None:
            st.session_state.reception_df = df_saved
            st.session_state.reception_metadata = meta_saved

    uploaded_file = st.file_uploader("Subir reporte de factura (xls / html)", type=["xls", "xlsx", "html"])

    def clean_cost(x):
        if pd.isna(x):
            return 0.0
        if isinstance(x, (int, float)):
            return float(x)
        x = str(x).strip()
        x = x.replace(".", "").replace(",", ".")
        try:
            return float(x)
        except:
            return 0.0

    @st.cache_data
    def parse_reporte(file):
        content = file.getvalue()
        filename = file.name.lower()
        full_df = None
        if filename.endswith(('.xlsx', '.xls')):
            try:
                full_df = pd.read_excel(BytesIO(content), sheet_name=0, header=6)
            except:
                tables = pd.read_html(BytesIO(content), encoding="utf-8")
                full_df = tables[0]
        else:
            tables = pd.read_html(BytesIO(content), encoding="utf-8")
            full_df = tables[0]

        full_df.columns = [str(col).strip().replace("\n", " ").replace(" ", " ") for col in full_df.columns]

        metadata = {"Tipo Documento": "No encontrado", "Fecha": "No encontrada", "Proveedor": "No encontrado", "Usuario": "No encontrado"}
        try:
            if filename.endswith('.xlsx'):
                if len(full_df) > 0:
                    first = full_df.iloc[0]
                    metadata["Fecha"] = str(first.get("Fecha", "")).strip()
                    metadata["Usuario"] = str(first.get("Usuario", "")).strip()
                    doc = str(first.get("Documento de Recepción", "")).strip()
                    metadata["Tipo Documento"] = doc if "Factura" in doc else f"Factura Nº {doc}"
                    prov = str(first.get("Nota", "")).strip()
                    metadata["Proveedor"] = prov
            else:
                text = content.decode('utf-8', errors='replace')
                doc_match = re.search(r'Factura\s*Nº?\s*(\d+)', text, re.I)
                if doc_match: metadata["Tipo Documento"] = f"Factura Nº {doc_match.group(1)}"
                fecha_match = re.search(r'(\d{1,2}/\d{1,2}/\d{4})', text)
                if fecha_match: metadata["Fecha"] = fecha_match.group(1)
                user_match = re.search(r'="?\d{1,2}/\d{1,2}/\d{4}"?[^<]*</td>\s*<td>([^<]+?)</td>', text, re.I)
                if user_match: metadata["Usuario"] = user_match.group(1).strip()
                prov_match = re.search(r'(NAMA INTERNACIONAL SA / \w+|INNOVACIONES, PRODUCTOS Y SERVICIOS SPA / \w+)', text)
                if prov_match: metadata["Proveedor"] = prov_match.group(0)
        except:
            pass

        producto_col = next((col for col in full_df.columns if "Producto" in col), None)
        serie_col = next((col for col in full_df.columns if "Serie" in col), None)
        costo_col = next((col for col in full_df.columns if "Costo Neto Unitario" in col), None)
        cantidad_col = next((col for col in full_df.columns if "Cantidad" in col), None)

        df = full_df[[producto_col, serie_col or "Serie", costo_col, cantidad_col]].copy()
        df.columns = ["Producto", "Serie/Lote", "Costo Neto Unitario", "Cantidad"]
        df = df.dropna(subset=["Producto"]).reset_index(drop=True)
        df["Costo Neto Unitario"] = df["Costo Neto Unitario"].apply(clean_cost)
        df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0)
        df["Costo Neto Total"] = df["Costo Neto Unitario"] * df["Cantidad"]
        df.insert(0, "N°", range(1, len(df) + 1))
        return df, metadata

    if uploaded_file is not None:
        df_import, metadata = parse_reporte(uploaded_file)
        st.session_state.reception_df = df_import
        st.session_state.reception_metadata = metadata
        # Guardar en Google Sheets SOLO una vez por archivo (antes se regrababa en cada recarga)
        file_sig = (uploaded_file.name, uploaded_file.size)
        if st.session_state.get("_reception_saved_sig") != file_sig:
            try:
                save_reception(df_import, metadata)
                st.session_state["_reception_saved_sig"] = file_sig
                st.success("✅ Archivo cargado y procesado correctamente")
            except Exception as e:
                st.error(f"❌ El archivo se leyó bien pero no se pudo guardar en Google Sheets: {e}")
        else:
            st.success("✅ Archivo cargado y procesado correctamente")
    elif "reception_df" in st.session_state:
        df_import = st.session_state.reception_df
        metadata = st.session_state.reception_metadata
        st.info("📂 Mostrando datos de la última recepción guardada")
    else:
        st.info("Sube un archivo para comenzar")
        st.stop()

    st.markdown(f"## {metadata['Tipo Documento']}")
    col1, col2 = st.columns([1, 1])
    with col1:
        st.markdown(f"**🏬 Proveedor:** {metadata['Proveedor']}")
        total_factura = df_import["Costo Neto Total"].sum()
        def format_clp(v):
            txt = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            return f"${txt}"
        st.markdown(f"**💰 Total Neto Factura:** {format_clp(total_factura)}")
    with col2:
        st.markdown(f"**📅 Fecha de Recepción:** {metadata['Fecha']}")
        st.markdown(f"**👤 Usuario:** {metadata['Usuario']}")

    df_show = df_import.copy()
    df_show["Costo Neto Unitario"] = df_show["Costo Neto Unitario"].apply(format_clp)
    df_show["Costo Neto Total"] = df_show["Costo Neto Total"].apply(format_clp)
    st.dataframe(df_show[["N°", "Producto", "Serie/Lote", "Cantidad", "Costo Neto Unitario", "Costo Neto Total"]],
                 use_container_width=True, hide_index=True,
                 column_config={col: st.column_config.TextColumn(width="auto") for col in df_show.columns})

with tab2:
    st.subheader("⚙️ Configuración")
    subtab1, subtab2, subtab3, subtab4 = st.tabs(["📋 Identificador", "🔧 Backend Precios", "📦 Costos", "📏 Márgenes"])

    with subtab1:
        st.subheader("📋 Identificador")
        st.caption("Base completa de productos y sus subproductos")
        if "bdb_full_df" not in st.session_state:
            st.session_state.bdb_full_df = load_df("productos")
        if st.session_state.bdb_full_df.empty:
            st.warning("⚠️ La pestaña 'productos' está vacía.")

        if not st.session_state.bdb_full_df.empty:
            search_term = st.text_input("🔎 Buscar producto", "", placeholder="Escribe nombre del producto...", key="search_identificador")
            df_full = st.session_state.bdb_full_df.copy().fillna("")
            df_to_show = df_full
            if search_term and search_term.strip():
                search = search_term.strip()
                df_to_show = df_full[df_full["PRODUCTO"].astype(str).str.contains(search, case=False, na=False)]
            original_indices_bdb = df_to_show.index.tolist()
            df_to_show = df_to_show.reset_index(drop=True)
            for col in df_to_show.columns:
                if col != "Seleccionar":
                    df_to_show[col] = df_to_show[col].astype(str)
            df_to_show["Seleccionar"] = False

            edit_bdb = st.toggle("Desbloquear edición de Identificador", value=False, key="toggle_bdb")

            if st.button("➕ Agregar nuevo producto", key="add_bdb"):
                st.session_state.show_add_bdb = True
            if st.session_state.get("show_add_bdb", False):
                with st.form("form_add_bdb"):
                    st.write("**Nuevo producto**")
                    new_data = {}
                    cols = st.session_state.bdb_full_df.columns.tolist()
                    for col in cols:
                        new_data[col] = st.text_input(col, "")
                    if st.form_submit_button("Guardar nuevo"):
                        new_row = pd.DataFrame([new_data])
                        st.session_state.bdb_full_df = pd.concat([st.session_state.bdb_full_df, new_row], ignore_index=True)
                        save_df(st.session_state.bdb_full_df, "productos")
                        st.success("Producto agregado")
                        st.session_state.show_add_bdb = False
                        st.rerun()

            tabla_editable(
                name="bdb", state_key="bdb_full_df", sheet_name="productos", label="Identificador",
                df_to_show=df_to_show, original_indices=original_indices_bdb, unlocked=edit_bdb,
                column_config={
                **{col: st.column_config.TextColumn(width="auto") for col in df_to_show.columns if col != "Seleccionar"},
                "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
                },
                editable_cols=[c for c in df_to_show.columns if c != "Seleccionar"],
            )

    with subtab2:
        st.subheader("🔧 Backend Precios")
        st.caption("Utilidad se calcula automáticamente si existe COD en Márgenes.")
        if "backend_df" not in st.session_state:
            st.session_state.backend_df = load_df("backend_precios", columns=["COD", "Producto", "Insumos", "MOD y MOI", "Gastos Venta Variable"])
        if "margenes_df" not in st.session_state:
            st.session_state.margenes_df = load_df("margenes", columns=["Código", "Margen (%)", "Nota"])
        if "gastos_venta_df" not in st.session_state:
            df_gv_init = load_df("gastos_venta", columns=["Código", "Costo %", "Descripción"])
            df_gv_init["Código"] = df_gv_init["Código"].astype(str)
            st.session_state.gastos_venta_df = df_gv_init

        def calcular_utilidad(cod, margenes_df):
            if pd.isna(cod) or str(cod).strip() == "":
                return 0.0
            match = margenes_df[margenes_df["Código"].astype(str).str.strip() == str(cod).strip()]
            return float(match.iloc[0]["Margen (%)"]) if len(match) > 0 else 0.0

        df_full = st.session_state.backend_df.copy()
        df_full["COD"] = df_full["COD"].astype(str)
        if "Utilidad" not in df_full.columns:
            df_full["Utilidad"] = 0.0
        df_display = df_full.copy()
        df_display["Utilidad"] = df_display["COD"].apply(lambda x: calcular_utilidad(x, st.session_state.margenes_df))
        cols_order = ["COD", "Utilidad", "Producto", "Insumos", "MOD y MOI", "Gastos Venta Variable"]
        df_display = df_display[cols_order]

        search_term = st.text_input("🔎 Buscar producto", "", placeholder="Escribe nombre del producto...", key="search_backend")
        df_to_show = df_display
        if search_term and search_term.strip():
            search = search_term.strip()
            df_to_show = df_display[df_display["Producto"].astype(str).str.contains(search, case=False, na=False)]
        original_indices_backend = df_to_show.index.tolist()
        df_to_show = df_to_show.reset_index(drop=True)
        for col in df_to_show.columns:
            if col != "Seleccionar" and col != "Utilidad":
                df_to_show[col] = df_to_show[col].fillna("").astype(str).replace({"None": "", "nan": ""})
        df_to_show["Seleccionar"] = False

        with st.expander("📋 Ver tabla de códigos disponibles (Márgenes)"):
            ref_df = st.session_state.margenes_df[["Código", "Margen (%)", "Nota"]].copy()
            ref_df["Margen (%)"] = pd.to_numeric(ref_df["Margen (%)"], errors="coerce")
            ref_df = ref_df.sort_values("Código").reset_index(drop=True)
            st.dataframe(ref_df, use_container_width=True, hide_index=True,
                column_config={
                    "Código": st.column_config.TextColumn("COD", width="small"),
                    "Margen (%)": st.column_config.NumberColumn("Margen (%)", format="%.1f", width="small"),
                    "Nota": st.column_config.TextColumn("Descripción del margen", width="large"),
                })

        with st.expander("📋 Ver tabla de códigos disponibles (Costos de Venta)"):
            ref_gv_df = st.session_state.gastos_venta_df[["Código", "Costo %", "Descripción"]].copy()
            ref_gv_df["Costo %"] = pd.to_numeric(ref_gv_df["Costo %"], errors="coerce")
            ref_gv_df = ref_gv_df.sort_values("Código").reset_index(drop=True)
            st.dataframe(ref_gv_df, use_container_width=True, hide_index=True,
                column_config={
                    "Código": st.column_config.TextColumn("COD", width="small"),
                    "Costo %": st.column_config.NumberColumn("Costo %", format="%.2f", width="small"),
                    "Descripción": st.column_config.TextColumn(width="large"),
                })

        edit_backend = st.toggle("Desbloquear edición de Backend Precios", value=False, key="toggle_backend")

        if st.button("➕ Agregar nuevo backend", key="add_backend"):
            st.session_state.show_add_backend = True
        if st.session_state.get("show_add_backend", False):
            with st.form("form_add_backend"):
                st.write("**Nuevo registro Backend**")
                new_data = {}
                for col in cols_order:
                    new_data[col] = st.text_input(col, "")
                if st.form_submit_button("Guardar nuevo"):
                    new_row = pd.DataFrame([new_data])
                    st.session_state.backend_df = pd.concat([st.session_state.backend_df, new_row], ignore_index=True)
                    save_df(st.session_state.backend_df, "backend_precios")
                    st.success("Registro agregado")
                    st.session_state.show_add_backend = False
                    st.rerun()

        tabla_editable(
            name="backend", state_key="backend_df", sheet_name="backend_precios", label="Backend",
            df_to_show=df_to_show, original_indices=original_indices_backend, unlocked=edit_backend,
            column_config={
            "COD": st.column_config.TextColumn(width="small"),
            "Utilidad": st.column_config.NumberColumn("Utilidad (%)", width="small", format="%.1f", disabled=True, help="Calculado automáticamente desde Márgenes"),
            "Producto": st.column_config.TextColumn(width="large"),
            "Insumos": st.column_config.TextColumn(width="auto"),
            "MOD y MOI": st.column_config.TextColumn(width="auto"),
            "Gastos Venta Variable": st.column_config.TextColumn(width="auto", help="Código(s) de la tabla Costos de Venta, separados por espacio"),
            "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
            },
            editable_cols=["COD", "Producto", "Insumos", "MOD y MOI", "Gastos Venta Variable"],
        )

    with subtab3:
        st.subheader("📦 Costos")
        cost_sub1, cost_sub2, cost_sub3 = st.tabs(["Insumos", "MOD y MOI", "Costos de Venta"])
        with cost_sub1:
            st.subheader("Insumos")
            if "insumos_df" not in st.session_state:
                df = load_df("insumos", columns=["Código", "Insumo", "Costo Neto Unitario"])
                df["Código"] = df["Código"].astype(str)
                df["Costo Neto Unitario"] = pd.to_numeric(df["Costo Neto Unitario"], errors="coerce").fillna(0)
                st.session_state.insumos_df = df
            search_term = st.text_input("🔎 Buscar insumo", "", placeholder="Escribe nombre del insumo...", key="search_insumos")
            df_full = st.session_state.insumos_df.copy().fillna("")
            df_to_show = df_full
            if search_term and search_term.strip():
                search = search_term.strip()
                df_to_show = df_full[df_full["Insumo"].astype(str).str.contains(search, case=False, na=False)]
            original_indices_insumos = df_to_show.index.tolist()
            df_to_show = df_to_show.reset_index(drop=True)
            df_to_show["Código"] = df_to_show["Código"].astype(str)
            df_to_show["Insumo"] = df_to_show["Insumo"].astype(str)
            df_to_show["Seleccionar"] = False
            edit_insumos = st.toggle("Desbloquear edición de Insumos", value=False, key="toggle_insumos")
            if st.button("➕ Agregar nuevo insumo", key="add_insumos"):
                st.session_state.show_add_insumos = True
            if st.session_state.get("show_add_insumos", False):
                with st.form("form_add_insumos"):
                    st.write("**Nuevo insumo**")
                    new_data = {}
                    for col in ["Código", "Insumo", "Costo Neto Unitario"]:
                        new_data[col] = st.text_input(col, "")
                    if st.form_submit_button("Guardar nuevo"):
                        new_row = pd.DataFrame([new_data])
                        st.session_state.insumos_df = pd.concat([st.session_state.insumos_df, new_row], ignore_index=True)
                        save_df(st.session_state.insumos_df, "insumos")
                        st.success("Insumo agregado")
                        st.session_state.show_add_insumos = False
                        st.rerun()
            tabla_editable(
                name="insumos", state_key="insumos_df", sheet_name="insumos", label="Insumos",
                df_to_show=df_to_show, original_indices=original_indices_insumos, unlocked=edit_insumos,
                column_config={
                "Código": st.column_config.TextColumn(width="auto"),
                "Insumo": st.column_config.TextColumn(width="auto"),
                "Costo Neto Unitario": st.column_config.NumberColumn(width="auto", format="$%.2f"),
                "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
                },
                editable_cols=[c for c in df_to_show.columns if c != "Seleccionar"],
            )

        with cost_sub2:
            st.subheader("MOD y MOI")
            if "modmoi_df" not in st.session_state:
                df = load_df("modmoi", columns=["Código", "Tipo", "Costo Neto", "Descripción"])
                df["Código"] = df["Código"].astype(str)
                st.session_state.modmoi_df = df
            search_term = st.text_input("🔎 Buscar MOD/MOI", "", placeholder="Escribe descripción...", key="search_modmoi")
            df_full = st.session_state.modmoi_df.copy().fillna("")
            df_to_show = df_full
            if search_term and search_term.strip():
                search = search_term.strip()
                df_to_show = df_full[df_full["Descripción"].astype(str).str.contains(search, case=False, na=False)]
            original_indices_modmoi = df_to_show.index.tolist()
            df_to_show = df_to_show.reset_index(drop=True)
            df_to_show["Código"] = df_to_show["Código"].astype(str)
            df_to_show["Tipo"] = df_to_show["Tipo"].astype(str)
            df_to_show["Descripción"] = df_to_show["Descripción"].astype(str)
            df_to_show["Seleccionar"] = False
            edit_modmoi = st.toggle("Desbloquear edición de MOD y MOI", value=False, key="toggle_modmoi")
            if st.button("➕ Agregar nuevo MOD/MOI", key="add_modmoi"):
                st.session_state.show_add_modmoi = True
            if st.session_state.get("show_add_modmoi", False):
                with st.form("form_add_modmoi"):
                    st.write("**Nuevo MOD/MOI**")
                    new_data = {}
                    for col in ["Código", "Tipo", "Costo Neto", "Descripción"]:
                        new_data[col] = st.text_input(col, "")
                    if st.form_submit_button("Guardar nuevo"):
                        new_row = pd.DataFrame([new_data])
                        st.session_state.modmoi_df = pd.concat([st.session_state.modmoi_df, new_row], ignore_index=True)
                        save_df(st.session_state.modmoi_df, "modmoi")
                        st.success("Registro agregado")
                        st.session_state.show_add_modmoi = False
                        st.rerun()
            tabla_editable(
                name="modmoi", state_key="modmoi_df", sheet_name="modmoi", label="MOD y MOI",
                df_to_show=df_to_show, original_indices=original_indices_modmoi, unlocked=edit_modmoi,
                column_config={
                "Código": st.column_config.TextColumn(width="auto"),
                "Tipo": st.column_config.TextColumn(width="auto"),
                "Costo Neto": st.column_config.NumberColumn(width="auto", format="$%.2f"),
                "Descripción": st.column_config.TextColumn(width="auto"),
                "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
                },
                editable_cols=[c for c in df_to_show.columns if c != "Seleccionar"],
            )

        with cost_sub3:
            st.subheader("Costos de Venta")
            st.caption("Porcentajes que se aplican sobre el precio final con IVA (ej: comisión Transbank). Se referencian por código desde Backend Precios.")
            if "gastos_venta_df" not in st.session_state:
                df = load_df("gastos_venta", columns=["Código", "Costo %", "Descripción"])
                df["Código"] = df["Código"].astype(str)
                st.session_state.gastos_venta_df = df
            search_term = st.text_input("🔎 Buscar costo de venta", "", placeholder="Escribe descripción o código...", key="search_gastos_venta")
            df_full = st.session_state.gastos_venta_df.copy().fillna("")
            df_to_show = df_full
            if search_term and search_term.strip():
                search = search_term.strip()
                df_to_show = df_full[df_full["Descripción"].astype(str).str.contains(search, case=False, na=False) |
                                    df_full["Código"].astype(str).str.contains(search, case=False, na=False)]
            original_indices_gastos_venta = df_to_show.index.tolist()
            df_to_show = df_to_show.reset_index(drop=True)
            df_to_show["Código"] = df_to_show["Código"].astype(str)
            df_to_show["Descripción"] = df_to_show["Descripción"].astype(str)
            df_to_show["Costo %"] = pd.to_numeric(df_to_show["Costo %"], errors="coerce").fillna(0.0)
            df_to_show["Seleccionar"] = False
            edit_gastos_venta = st.toggle("Desbloquear edición de Costos de Venta", value=False, key="toggle_gastos_venta")
            if st.button("➕ Agregar nuevo costo de venta", key="add_gastos_venta"):
                st.session_state.show_add_gastos_venta = True
            if st.session_state.get("show_add_gastos_venta", False):
                with st.form("form_add_gastos_venta"):
                    st.write("**Nuevo Costo de Venta**")
                    new_data = {}
                    new_data["Código"] = st.text_input("Código", "")
                    new_data["Costo %"] = st.text_input("Costo % (ej: 1.3 = 1.3%)", "")
                    new_data["Descripción"] = st.text_input("Descripción", "")
                    if st.form_submit_button("Guardar nuevo"):
                        new_row = pd.DataFrame([new_data])
                        st.session_state.gastos_venta_df = pd.concat([st.session_state.gastos_venta_df, new_row], ignore_index=True)
                        save_df(st.session_state.gastos_venta_df, "gastos_venta")
                        st.success("Costo de Venta agregado")
                        st.session_state.show_add_gastos_venta = False
                        st.rerun()
            tabla_editable(
                name="gastos_venta", state_key="gastos_venta_df", sheet_name="gastos_venta", label="Costos de Venta",
                df_to_show=df_to_show, original_indices=original_indices_gastos_venta, unlocked=edit_gastos_venta,
                column_config={
                "Código": st.column_config.TextColumn(width="auto"),
                "Costo %": st.column_config.NumberColumn("Costo %", width="auto", format="%.2f", help="Ingresa el valor como número (ej: 1.3 = 1.3%)"),
                "Descripción": st.column_config.TextColumn(width="auto"),
                "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
                },
                editable_cols=[c for c in df_to_show.columns if c != "Seleccionar"],
            )

    with subtab4:
        st.subheader("📏 Márgenes")
        if "margenes_df" not in st.session_state:
            st.session_state.margenes_df = load_df("margenes", columns=["Código", "Margen (%)", "Nota"])
        st.session_state.margenes_df["Código"] = st.session_state.margenes_df["Código"].astype(str)
        search_term = st.text_input("🔎 Buscar margen", "", placeholder="Escribe nota o código...", key="search_margenes")
        df_full = st.session_state.margenes_df.copy().fillna("")
        df_to_show = df_full
        if search_term and search_term.strip():
            search = search_term.strip()
            df_to_show = df_full[df_full["Nota"].astype(str).str.contains(search, case=False, na=False) |
                                df_full["Código"].astype(str).str.contains(search, case=False, na=False)]
        original_indices_margenes = df_to_show.index.tolist()
        df_to_show = df_to_show.reset_index(drop=True)
        df_to_show["Código"] = df_to_show["Código"].astype(str)
        df_to_show["Nota"] = df_to_show["Nota"].astype(str)
        df_to_show["Seleccionar"] = False
        edit_margenes = st.toggle("Desbloquear edición de Márgenes", value=False, key="toggle_margenes")
        if st.button("➕ Agregar nuevo margen", key="add_margenes"):
            st.session_state.show_add_margenes = True
        if st.session_state.get("show_add_margenes", False):
            with st.form("form_add_margenes"):
                st.write("**Nuevo margen**")
                new_data = {}
                for col in ["Código", "Margen (%)", "Nota"]:
                    new_data[col] = st.text_input(col, "")
                if st.form_submit_button("Guardar nuevo"):
                    new_row = pd.DataFrame([new_data])
                    st.session_state.margenes_df = pd.concat([st.session_state.margenes_df, new_row], ignore_index=True)
                    save_df(st.session_state.margenes_df, "margenes")
                    st.success("Margen agregado")
                    st.session_state.show_add_margenes = False
                    st.rerun()
        df_to_show["Margen (%)"] = pd.to_numeric(df_to_show["Margen (%)"], errors="coerce").fillna(0.0)
        tabla_editable(
            name="margenes", state_key="margenes_df", sheet_name="margenes", label="Márgenes",
            df_to_show=df_to_show, original_indices=original_indices_margenes, unlocked=edit_margenes,
            column_config={
            "Código": st.column_config.TextColumn(width="small"),
            "Margen (%)": st.column_config.NumberColumn("Margen (%)", width="small", format="%.1f", help="Ingresa el valor como número (ej: 42.5 = 42.5%)"),
            "Nota": st.column_config.TextColumn(width="large"),
            "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", default=False, width="small"),
            },
            editable_cols=[c for c in df_to_show.columns if c != "Seleccionar"],
        )

with tab3:
    st.subheader("💰 Precios de Venta")
    if "reception_df" not in st.session_state:
        st.warning("Primero sube un archivo en la pestaña Recepción")
        st.stop()
    reception_df = st.session_state.reception_df.copy()
    bdb_df = st.session_state.get("bdb_full_df", pd.DataFrame())
    backend_df = st.session_state.get("backend_df", pd.DataFrame())
    insumos_df = st.session_state.get("insumos_df", pd.DataFrame())
    modmoi_df = st.session_state.get("modmoi_df", pd.DataFrame())
    margenes_df = st.session_state.get("margenes_df", pd.DataFrame())
    gastos_venta_df = st.session_state.get("gastos_venta_df", pd.DataFrame())

    def safe_float(val):
        if pd.isna(val) or str(val).strip() in ["", "nan", "None", "No Encontrado"]:
            return 0.0
        try:
            return float(val)
        except:
            return 0.0

    def get_additional_costs(codigos_str, df_costos, col_costo):
        if not codigos_str or pd.isna(codigos_str) or str(codigos_str).strip() == "":
            return 0.0
        codigos = [c.strip() for c in str(codigos_str).split() if c.strip()]
        total = 0.0
        for codigo in codigos:
            match = df_costos[df_costos["Código"].astype(str).str.strip() == codigo]
            if len(match) > 0:
                total += safe_float(match.iloc[0][col_costo])
        return total

    def calcular_precios_venta(reception_df, bdb_df, backend_df, insumos_df, modmoi_df, margenes_df, gastos_venta_df):
        resultados = []
        for _, row in reception_df.iterrows():
            producto = str(row["Producto"]).strip()
            costo_unitario = safe_float(row["Costo Neto Unitario"])
            cantidad = safe_float(row["Cantidad"])
            lote = str(row.get("Serie/Lote", "")).strip()

            match_bdb = bdb_df[bdb_df["PRODUCTO"].astype(str).str.strip() == producto]
            if len(match_bdb) == 0:
                match_bdb = bdb_df[bdb_df["PRODUCTO"].astype(str).str.contains(producto, case=False, na=False)]
            if len(match_bdb) == 0:
                resultados.append({
                    "N°": int(row["N°"]),
                    "Lote": lote,
                    "Producto": producto,
                    "Subproducto": "No encontrado",
                    "Costo Factor": 0,
                    "Insumos + MOD y MOI": 0,
                    "Costo Neto Total": round(costo_unitario * cantidad, 2),
                    "Margen Configurado": 0.0,
                    "Margen Real": 0.0,
                    "Utilidad Neta": "",
                    "IVA": 0,
                    "Costos de Venta": 0,
                    "Precio Venta Neto": 0,
                    "Precio Venta Bruto": "",
                    "Redondeo": "",
                    "Precio KG": ""
                })
                continue

            main_factor = safe_float(match_bdb.iloc[0].get("SUB1_Factor", 1.0))
            if main_factor <= 0:
                main_factor = 1.0

            sub_cols = [col for col in match_bdb.columns if col.startswith("SUB") and not col.endswith("_Factor")]

            for sub_col in sub_cols:
                sub_name = str(match_bdb.iloc[0][sub_col]).strip()
                if not sub_name or sub_name == "":
                    continue
                factor_col = sub_col + "_Factor"
                sub_factor = safe_float(match_bdb.iloc[0].get(factor_col, 1.0))
                if sub_factor <= 0:
                    sub_factor = 1.0

                costo_por_kg = costo_unitario / main_factor
                costo_sub_neto = costo_por_kg * sub_factor

                backend_match = backend_df[backend_df["Producto"].astype(str).str.strip() == sub_name]
                if len(backend_match) == 0:
                    backend_match = backend_df[backend_df["Producto"].astype(str).str.contains(sub_name, case=False, na=False)]

                if len(backend_match) > 0:
                    cod = backend_match.iloc[0]["COD"]
                    utilidad = safe_float(calcular_utilidad(cod, margenes_df))
                    insumos_cod = backend_match.iloc[0].get("Insumos", "")
                    modmoi_cod = backend_match.iloc[0].get("MOD y MOI", "")
                    gastos_venta_cod = backend_match.iloc[0].get("Gastos Venta Variable", "")
                else:
                    utilidad = 0.0
                    insumos_cod = ""
                    modmoi_cod = ""
                    gastos_venta_cod = ""

                costo_insumos = get_additional_costs(insumos_cod, insumos_df, "Costo Neto Unitario")
                costo_modmoi = get_additional_costs(modmoi_cod, modmoi_df, "Costo Neto")
                gastos_venta_pct = get_additional_costs(gastos_venta_cod, gastos_venta_df, "Costo %")
                gastos_venta_pct = max(0.0, min(gastos_venta_pct, 95.0))

                costo_total = costo_sub_neto + costo_insumos + costo_modmoi

                if utilidad > 0:
                    if gastos_venta_pct > 0:
                        comision_efectiva = gastos_venta_pct * 1.19 / 100
                        denominador = 1 - (utilidad / 100) - comision_efectiva
                        precio_neto_final = costo_total / denominador
                    else:
                        precio_neto_final = costo_total / (1 - (utilidad / 100))

                    precio_bruto_temp = precio_neto_final * 1.19
                    precio_bruto = math.ceil(precio_bruto_temp)
                else:
                    if gastos_venta_pct > 0:
                        precio_neto_final = costo_total / (1 - gastos_venta_pct / 100)
                    else:
                        precio_neto_final = costo_total
                    precio_bruto_temp = precio_neto_final * 1.19
                    precio_bruto = math.ceil(precio_bruto_temp)

                # === NUEVA LÓGICA DE REDONDEO ===
                redondeo = calcular_redondeo(precio_bruto, costo_total, gastos_venta_pct, margen_objetivo=utilidad)

                # === CORRECCIÓN: Costos de Venta ahora sobre el Redondeo (precio con IVA) ===
                costos_venta_red = round(redondeo * gastos_venta_pct / 100, 2) if gastos_venta_pct > 0 else 0.0

                precio_neto_red = redondeo / 1.19
                utilidad_neta_red = round(precio_neto_red - costo_total - costos_venta_red, 2)
                margen_real_red = round((utilidad_neta_red / precio_neto_red * 100), 2) if precio_neto_red > 0 else 0.0
                iva_red = round(redondeo * 0.19, 2)

                # Precio KG ahora se calcula sobre el precio redondeado
                precio_kg_red = round(redondeo / sub_factor, 2) if sub_factor > 0 and redondeo > 0 else 0

                resultados.append({
                    "N°": int(row["N°"]),
                    "Lote": lote,
                    "Producto": producto,
                    "Subproducto": sub_name,
                    "Costo Factor": round(costo_sub_neto, 2),
                    "Insumos + MOD y MOI": round(costo_insumos + costo_modmoi, 2),
                    "Costo Neto Total": round(costo_total, 2),
                    "Margen Configurado": round(utilidad, 2),
                    "Margen Real": margen_real_red,
                    "Utilidad Neta": utilidad_neta_red,
                    "IVA": iva_red,
                    "Costos de Venta": costos_venta_red,
                    "Precio Venta Neto": round(precio_neto_final, 2),
                    "Precio Venta Bruto": precio_bruto if utilidad > 0 else "",
                    "Redondeo": redondeo if utilidad > 0 else "",
                    "Precio KG": precio_kg_red if utilidad > 0 else ""
                })

        df_final = pd.DataFrame(resultados)
        
        def format_currency(x):
            if pd.isna(x) or x == "" or x == 0:
                return ""
            try:
                return f"${float(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            except:
                return str(x)
        
        for col in ["Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", "Precio Venta Neto", "Costos de Venta", "IVA", "Utilidad Neta"]:
            if col in df_final.columns:
                df_final[col] = df_final[col].apply(format_currency)
        
        for col in ["Precio Venta Bruto", "Redondeo", "Precio KG"]:
            if col in df_final.columns:
                df_final[col] = df_final[col].apply(lambda x: f"${int(round(float(x))):,}".replace(",", ".") if pd.notna(x) and x != "" and x != 0 else "")
        
        # Formatear columnas de porcentaje con exactamente 2 decimales + %
        for col in ["Margen Configurado", "Margen Real"]:
            if col in df_final.columns:
                df_final[col] = df_final[col].apply(lambda x: f"{float(x):.2f}%" if pd.notna(x) and x != "" else "")
        
        return df_final

    if st.button("🔄 Calcular Precios de Venta", type="primary"):
        with st.spinner("Aplicando lógica completa + redondeo a múltiplos de 50..."):
            df_final = calcular_precios_venta(reception_df, bdb_df, backend_df, insumos_df, modmoi_df, margenes_df, gastos_venta_df)
            st.session_state.df_precios = df_final
            st.success("✅ Precios calculados con redondeo aplicado")

    if "df_precios" in st.session_state:
        df_display = st.session_state.df_precios[[
            "N°", "Lote", "Subproducto", 
            "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", 
            "Margen Configurado", "Margen Real", "Utilidad Neta", "IVA", "Costos de Venta", 
            "Precio Venta Bruto", "Redondeo", "Precio KG"
        ]].copy()

        def style_row(row):
            n = int(row["N°"])
            bg_color = "#e5e5e5" if n % 2 == 0 else "white"
            try:
                margen_real_str = str(row["Margen Real"]).replace("%", "")
                margen_config_str = str(row["Margen Configurado"]).replace("%", "")
                
                margen_real = float(margen_real_str) if margen_real_str != "" else 0
                margen_config = float(margen_config_str) if margen_config_str != "" else 0
                
                color_margen = '#00aa00' if margen_real >= margen_config else '#cc0000'
                
                return [
                    f'background-color: {bg_color}',                                    # 0 N°
                    f'background-color: {bg_color}',                                    # 1 Lote
                    f'background-color: {bg_color}',                                    # 2 Subproducto
                    f'background-color: {bg_color}',                                    # 3 Costo Factor
                    f'background-color: {bg_color}',                                    # 4 Insumos + MOD y MOI
                    f'background-color: {bg_color}',                                    # 5 Costo Neto Total
                    f'background-color: {bg_color}',                                    # 6 Margen Configurado
                    f'color: {color_margen}; background-color: {bg_color}',             # 7 Margen Real
                    f'color: #1a86c7; background-color: {bg_color}',                    # 8 Utilidad Neta - Azul
                    f'color: #ff8c00; background-color: {bg_color}',                    # 9 IVA - Naranja
                    f'color: #cc0000; background-color: {bg_color}',                    # 10 Costos de Venta - Rojo
                    f'background-color: {bg_color}',                                    # 11 Precio Venta Bruto
                    f'background-color: {bg_color}',                                    # 12 Redondeo
                    f'background-color: {bg_color}'                                     # 13 Precio KG
                ]
            except:
                return [f'background-color: {bg_color}'] * 14

        styled_df = df_display.style.apply(style_row, axis=1)
        st.dataframe(styled_df, use_container_width=True, hide_index=True)

        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            st.session_state.df_precios.to_excel(writer, index=False)
        st.download_button("📥 Descargar Excel de Precios de Venta", data=output.getvalue(),
                           file_name="Precios_de_Venta.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.markdown("##### 📤 Enviar a Lista de Precios")
        _bc1, _bc2 = st.columns([1, 3], vertical_alignment="bottom")
        try:
            from zoneinfo import ZoneInfo
            _hoy_lp = datetime.now(ZoneInfo("America/Santiago")).date()
        except Exception:
            _hoy_lp = datetime.now().date()
        _fll = _bc1.date_input("Fecha de llegada a bodega", value=_hoy_lp, format="DD/MM/YYYY", key="fecha_llegada_lp")
        if _bc2.button("📤 Enviar a Lista de Precios (queda recepcionado con todo el detalle)", type="primary",
                       help="Registra el lote directamente en el historial de Lista de Precios, con costos, insumos, márgenes y precios. "
                            "No necesitas descargar ni subir el Excel."):
            try:
                _msg = enviar_a_lista_precios(st.session_state.df_precios, _fll)
                st.success(_msg)
            except Exception as e:
                st.error(f"❌ No se pudo enviar a Lista de Precios: {e}")

st.caption("Desarrollado para La Trilla con ❤️ • Datos en Google Sheets v1.0")

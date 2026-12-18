import streamlit as st
from precios_core import (calcular_precios_venta, calcular_redondeo, calcular_utilidad, safe_float,
                          get_additional_costs, armar_historial, HIST_COLS, DET_COLS_LP, DET_ALL,
                          ultimos_desde_historial, texto_cambio, precio_num, norm_nombre)
import pandas as pd
import compras_core as cc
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

# ==================== ENVÍO DIRECTO A LISTA DE PRECIOS ====================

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
    # Primero se lee todo (si algo falla aquí, no se ha modificado nada)
    hist = _leer_texto("historial_precios", HIST_COLS)[HIST_COLS]
    det = _leer_texto("historial_detalle", DET_ALL)[DET_ALL]
    hist, det, lote, n_prod, existia = armar_historial(df_precios, fecha_llegada, datetime.now(), hist, det)
    save_df(hist, "historial_precios")
    try:
        save_df(det, "historial_detalle")
    except Exception as e:
        raise RuntimeError(f"el lote se registró en el historial, pero no se pudo guardar el detalle de costos: {e}")
    return (f"✅ Lote {lote} {'actualizado' if existia else 'enviado'} a Lista de Precios: {n_prod} producto(s) con todo el detalle · "
            f"llegada {fecha_llegada:%d/%m/%Y}. La fecha se puede corregir en Lista de Precios → Administración.")


tab1, tab3 = st.tabs(["📥 Recepción", "💰 Precios de Venta"])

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

with tab3:
    st.subheader("💰 Precios de Venta")
    if "reception_df" not in st.session_state:
        st.warning("Primero sube un archivo en la pestaña Recepción")
        st.stop()
    reception_df = st.session_state.reception_df.copy()
    # Las tablas de configuración se editan en el módulo ⚙️ Configuración; aquí solo se leen
    # (si aún no están en memoria en esta sesión, se cargan de Google Sheets).
    _CFG_TABLAS = {
        "bdb_full_df": ("productos", None),
        "backend_df": ("backend_precios", ["COD", "Producto", "Insumos", "MOD y MOI", "Gastos Venta Variable"]),
        "insumos_df": ("insumos", ["Código", "Insumo", "Costo Neto Unitario"]),
        "modmoi_df": ("modmoi", ["Código", "Tipo", "Costo Neto", "Descripción"]),
        "margenes_df": ("margenes", ["Código", "Margen (%)", "Nota"]),
        "gastos_venta_df": ("gastos_venta", ["Código", "Costo %", "Descripción"]),
    }
    for _k, (_hoja, _cols) in _CFG_TABLAS.items():
        if _k not in st.session_state:
            _d = load_df(_hoja, columns=_cols)
            if "Código" in _d.columns:
                _d["Código"] = _d["Código"].astype(str)
            if _k == "insumos_df":
                _d["Costo Neto Unitario"] = pd.to_numeric(_d["Costo Neto Unitario"], errors="coerce").fillna(0)
            st.session_state[_k] = _d
    bdb_df = st.session_state["bdb_full_df"]
    backend_df = st.session_state["backend_df"]
    insumos_df = st.session_state["insumos_df"]
    modmoi_df = st.session_state["modmoi_df"]
    margenes_df = st.session_state["margenes_df"]
    gastos_venta_df = st.session_state["gastos_venta_df"]


    if st.button("🔄 Calcular Precios de Venta", type="primary"):
        with st.spinner("Aplicando lógica completa + redondeo a múltiplos de 50..."):
            df_final = calcular_precios_venta(reception_df, bdb_df, backend_df, insumos_df, modmoi_df, margenes_df, gastos_venta_df)
            st.session_state.df_precios = df_final
            st.success("✅ Precios calculados con redondeo aplicado")
            _sin = df_final[(df_final["Precio Venta Bruto"].astype(str).str.strip() == "") & (df_final["Subproducto"] != "No encontrado")]
            if len(_sin):
                st.warning("⚠️ Sin precio de venta (el código del Backend no tiene margen en Márgenes): "
                           + ", ".join(sorted(_sin["Subproducto"].astype(str).unique())))

    if "df_precios" in st.session_state:
        df_display = st.session_state.df_precios[[
            "N°", "Lote", "Subproducto", 
            "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", 
            "Margen Configurado", "Margen Real", "Utilidad Neta", "IVA", "Costos de Venta", 
            "Precio Venta Bruto", "Redondeo", "Precio KG"
        ]].copy()

        # Alerta de cambio: compara el Redondeo con el de la recepción anterior (Lista de Precios) de cada producto
        try:
            _lote_c = str(df_display["Lote"].iloc[0]).strip() if len(df_display) else None
            _f_c = st.session_state.get("fecha_llegada_lp")
            _hist_c = _leer_texto("historial_precios", HIST_COLS)
            _ult_c = ultimos_desde_historial(_hist_c, excluir_lote=_lote_c, hasta=_f_c)
            _txt_c = [texto_cambio(precio_num(r_), (_ult_c.get(norm_nombre(s_)) or (None,))[0]) if str(r_).strip() else ""
                      for s_, r_ in zip(df_display["Subproducto"], df_display["Redondeo"])]
            df_display.insert(list(df_display.columns).index("Redondeo") + 1, "Cambio", _txt_c)
            _n_c = sum(1 for x in _txt_c if x.startswith(("▲", "▼")))
            if _n_c:
                st.warning(f"⚠️ {_n_c} producto(s) con cambio de precio de venta (Redondeo) respecto a la recepción anterior (▲ sube · ▼ baja).")
        except Exception as e:
            st.caption(f"(No se pudo calcular el cambio de precios respecto a la recepción anterior: {e})")

        def style_row(row):
            n = int(row["N°"])
            bg_color = "#e5e5e5" if n % 2 == 0 else "white"
            fijos = {"Utilidad Neta": "#1a86c7", "IVA": "#ff8c00", "Costos de Venta": "#cc0000"}   # azul · naranja · rojo
            estilos = []
            for col in row.index:
                css = f"background-color: {bg_color}"
                if col in fijos:
                    css = f"color: {fijos[col]}; " + css
                elif col == "Margen Real":
                    try:
                        real = float(str(row["Margen Real"]).replace("%", "") or 0)
                        conf = float(str(row["Margen Configurado"]).replace("%", "") or 0)
                        css = f"color: {'#00aa00' if real >= conf else '#cc0000'}; " + css
                    except ValueError:
                        pass
                elif col == "Cambio":
                    v = str(row["Cambio"])
                    if v.startswith("▲"):
                        css = "color: #cc0000; font-weight: 600; " + css
                    elif v.startswith("▼"):
                        css = "color: #00aa00; font-weight: 600; " + css
                estilos.append(css)
            return estilos

        styled_df = df_display.style.apply(style_row, axis=1)
        st.dataframe(styled_df, use_container_width=True, hide_index=True)

        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            st.session_state.df_precios.to_excel(writer, index=False)
        st.download_button("📥 Descargar Excel de Precios de Venta", data=output.getvalue(),
                           file_name="Precios_de_Venta.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.markdown("##### 📤 Enviar a Lista de Precios")
        try:
            from zoneinfo import ZoneInfo
            _hoy_lp = datetime.now(ZoneInfo("America/Santiago")).date()
        except Exception:
            _hoy_lp = datetime.now().date()
        _NO_ACT = "— No actualizar precios de compra —"

        # bases de Compras (se leen una vez por sesión; se vuelven a leer justo antes de guardar)
        if "calc_cmp_base" not in st.session_state:
            try:
                _pr = _leer_texto(cc.SH_PRECIOS, cc.COLS_PRECIOS)[cc.COLS_PRECIOS]
                _pv = _leer_texto(cc.SH_PROVEEDORES, cc.COLS_PROVEEDORES)
                _fm = _leer_texto(cc.SH_FORMATOS, cc.COLS_FORMATOS)
                st.session_state["calc_cmp_base"] = {"precios": _pr, "fmap": cc.build_formato_map(_fm),
                                                     "provs": sorted({str(x).strip() for x in list(_pv["Proveedor"]) + list(_pr["Proveedor"]) if str(x).strip()},
                                                                     key=cc.norm)}
            except Exception as e:
                st.session_state["calc_cmp_base"] = {"precios": pd.DataFrame(columns=cc.COLS_PRECIOS), "fmap": {}, "provs": [], "error": str(e)}
        _cb = st.session_state["calc_cmp_base"]
        if _cb.get("error"):
            st.warning(f"No se pudo leer la base de precios de Compras ({_cb['error']}). Igual puedes enviar a Lista de Precios.")

        def _adivinar_prov(texto, provs):
            t = cc.norm(texto)
            if not t or t.startswith("no encontrado"):
                return None
            mejor, pts = None, 0
            for p_ in provs:
                n_ = cc.norm(p_)
                if n_ and (n_ in t or t.split(" / ")[0] in n_):
                    sc = len(n_)
                else:
                    pal = [w for w in n_.split() if len(w) > 3]
                    sc = sum(1 for w in pal if w in t)
                if sc > pts:
                    mejor, pts = p_, sc
            return mejor

        _meta = st.session_state.get("reception_metadata") or {}
        _opts = _cb["provs"] + [_NO_ACT]
        _sug = _adivinar_prov(_meta.get("Proveedor", ""), _cb["provs"])
        _bc1, _bc2 = st.columns([1, 2])
        _fll = _bc1.date_input("Fecha de llegada a bodega", value=_hoy_lp, format="DD/MM/YYYY", key="fecha_llegada_lp")
        _prov = _bc2.selectbox("Proveedor de la factura (para actualizar sus precios en 🛒 Compras)", _opts,
                               index=_opts.index(_sug) if _sug in _opts else None, placeholder="Elige el proveedor…",
                               key=f"prov_lp_{_meta.get('Tipo Documento', '')}",
                               help=f"En la factura dice: {_meta.get('Proveedor', '—')}. Si no está en la lista, agrégalo en 🛒 Compras → Condiciones de Proveedor.")

        _nuevos, _sin_kg = cc.precios_desde_recepcion(reception_df, bdb_df, _cb["fmap"])
        _nota = f"{_meta.get('Tipo Documento', 'Recepción')} · Calculadora"
        if _prov and _prov != _NO_ACT and len(_nuevos):
            _, _camb = cc.actualizar_precios_proveedor(_cb["precios"], _nuevos, _prov, _fll, _nota)
            _n_var = int(_camb["Estado"].str.startswith(("▲", "▼")).sum())
            _n_new = int(_camb["Estado"].str.startswith("🆕").sum())
            with st.expander(f"🛒 Precios de compra de {_prov} que se actualizarán: {len(_camb)} producto(s)"
                             + (f" · {_n_var} con variación" if _n_var else "") + (f" · {_n_new} nuevo(s)" if _n_new else ""),
                             expanded=_n_var > 0 or _n_new > 0):
                _f = lambda v: "" if v is None or pd.isna(v) else "$" + f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".").rstrip("0").rstrip(",")
                def _col_est(v):
                    return "color: #cc0000; font-weight: 600" if str(v).startswith("▲") else ("color: #00aa00; font-weight: 600" if str(v).startswith("▼") else "")
                st.dataframe(_camb.rename(columns={"Antes": "Precio neto kg anterior", "Ahora": "Precio neto kg nuevo"})
                             .style.format({"Precio neto kg anterior": _f, "Precio neto kg nuevo": _f}).map(_col_est, subset=["Estado"]),
                             hide_index=True, use_container_width=True)
                st.caption("Precio neto por kg (o por unidad) = costo neto unitario de la factura ÷ kg del formato. "
                           "Se guarda con la fecha de llegada; si en Compras ya hay un precio de una compra más reciente, ese no se pisa.")
        if _sin_kg:
            st.caption("⚠️ Sin kg por formato conocido (no se actualizan en Compras): " + ", ".join(_sin_kg[:8]) + ("…" if len(_sin_kg) > 8 else ""))

        _lbl = ("📤 Enviar a Lista de Precios" + ("" if _prov == _NO_ACT else " y actualizar precios de compra")) if _prov else "📤 Enviar a Lista de Precios"
        if st.button(_lbl, type="primary", disabled=not _prov,
                     help="Registra el lote en Lista de Precios con todo el detalle y, si elegiste proveedor, deja su último precio de compra en 🛒 Compras."):
            try:
                _msg = enviar_a_lista_precios(st.session_state.df_precios, _fll)
                st.success(_msg)
            except Exception as e:
                st.error(f"❌ No se pudo enviar a Lista de Precios: {e}")
            else:
                if _prov != _NO_ACT and len(_nuevos):
                    try:
                        _db_now = _leer_texto(cc.SH_PRECIOS, cc.COLS_PRECIOS)[cc.COLS_PRECIOS]      # base al día (por si alguien la editó)
                        _out, _camb2 = cc.actualizar_precios_proveedor(_db_now, _nuevos, _prov, _fll, _nota)
                        save_df(_out[cc.COLS_PRECIOS], cc.SH_PRECIOS)          # respaldo en _backup_compras_precios
                    except Exception as e:
                        st.warning(f"⚠️ El lote quedó en Lista de Precios, pero no se pudieron actualizar los precios de Compras: {e}")
                    else:
                        _cb["precios"] = _out[cc.COLS_PRECIOS]
                        st.session_state["cmp_precios"] = _out[cc.COLS_PRECIOS].reset_index(drop=True)   # Compras ve el precio nuevo
                        st.session_state.pop("cmp_plan_cache_key", None)
                        _act = int((~_camb2["Estado"].str.startswith("Se mantiene")).sum())
                        st.success(f"🛒 Precios de compra de {_prov} actualizados: {_act} producto(s).")
        if not _prov:
            st.caption("Elige el proveedor para habilitar el envío.")

st.caption("Desarrollado para La Trilla con ❤️ • Datos en Google Sheets v1.0")

import streamlit as st
import compras_core as cc
import pandas as pd
from io import BytesIO
import re
import math
import time
from datetime import datetime
from gspread.exceptions import APIError, WorksheetNotFound
from gspread.utils import rowcol_to_a1

st.set_page_config(page_title="Configuración", layout="wide", initial_sidebar_state="collapsed")
st.title("⚙️ Configuración")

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

# ===================== MÓDULO CONFIGURACIÓN (solo Modo Administrador) =====================
# Edita las hojas: productos, backend_precios, insumos, modmoi, gastos_venta, margenes compras_recetas (Procesados) y compras_formatos (Formatos).
# Usa las mismas claves de session_state que la Calculadora, así ambos módulos ven los datos al día.
subtab1, subtab2, subtab3, subtab4, subtab5, subtab6, subtab7 = st.tabs(["📋 Identificador", "🔧 Backend Precios", "📦 Costos", "📏 Márgenes", "🧪 Procesados", "📐 Formatos", "💵 Presupuesto"])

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

with subtab5:
    st.subheader("🧪 Procesados: de qué están hechos")
    st.caption("Para los productos que tú preparas (Mix Frutos Secos, Granola Mix…): define qué ingredientes lleva y qué % de cada uno. "
               "El procesado ya no se compra: lo que haya que fabricar se suma a la compra de sus ingredientes en el Plan de compra. "
               "Los porcentajes son sobre el peso del producto terminado (10 kg de mix con 10 % de almendras = 1 kg de almendras).")

    def _rec_leer(nombre, columnas):
        try:
            vals = _retry(spreadsheet.worksheet, nombre).get_all_values()
        except WorksheetNotFound:
            return pd.DataFrame(columns=columnas)
        except Exception as e:
            st.error(f"❌ No se pudo leer la hoja '{nombre}' ({e}). Recarga la página; no se modificó nada.")
            st.stop()
        if len(vals) < 2:
            return pd.DataFrame(columns=columnas)
        d = pd.DataFrame(vals[1:], columns=vals[0])
        for c in columnas:
            if c not in d.columns:
                d[c] = ""
        return d

    # Misma clave de sesión que usa Compras: ambos módulos ven las recetas al día.
    if "cmp_recetas" not in st.session_state:
        st.session_state["cmp_recetas"] = _rec_leer(cc.SH_RECETAS, cc.COLS_RECETAS)
    _rec = st.session_state["cmp_recetas"]

    # Lista de productos base: hoja 'productos' (Identificador) + productos que ya tienen proveedor en Compras.
    if "_cfg_prov_prods" not in st.session_state:
        _pp = _rec_leer(cc.SH_PRECIOS, ["Producto"])
        st.session_state["_cfg_prov_prods"] = _pp["Producto"].astype(str).tolist() if "Producto" in _pp.columns else []
    _nombres = list(st.session_state["_cfg_prov_prods"])
    _idf = st.session_state.get("bdb_full_df", pd.DataFrame())
    for _c in ["PRODUCTO"] + [f"SUB{i}" for i in range(1, 7)]:
        if _c in _idf.columns:
            _nombres += _idf[_c].astype(str).tolist()
    _b2c = {}
    for _n in _nombres:
        _n = str(_n).strip()
        if not _n or _n.lower() in ("nan", "none"):
            continue
        _base = cc.split_producto(_n)[0]
        if _base:
            _b2c.setdefault(_base, cc.norm(_base))
    for _r in _rec.to_dict("records"):                   # que nunca falten los que ya tienen receta
        _b2c.setdefault(str(_r["Producto"]), str(_r["Clave"]) or cc.norm(_r["Producto"]))
        _b2c.setdefault(str(_r["Ingrediente"]), str(_r["Clave ing"]) or cc.norm(_r["Ingrediente"]))
    _bases = sorted(_b2c, key=lambda s: cc.norm(s))

    _msg = st.session_state.pop("cfg_msg_rec", None)
    if _msg:
        (st.success if _msg.startswith("✅") else st.error)(_msg)

    _con_rec = sorted(_rec["Producto"].unique())
    pr_sel = st.selectbox("Producto procesado (el que preparas)", _bases, index=None,
                          placeholder="Escribe para buscar… (los que ya tienen receta: " +
                          (", ".join(_con_rec[:4]) + ("…" if len(_con_rec) > 4 else "") if _con_rec else "ninguno todavía") + ")",
                          key="rec_prod")
    if pr_sel:
        _ex = _rec[_rec["Producto"] == pr_sel]
        _ini = pd.DataFrame({"Ingrediente": _ex["Ingrediente"].tolist(),
                             "Porcentaje": pd.to_numeric(_ex["Porcentaje"], errors="coerce").fillna(0.0).tolist()})
        if _ini.empty:
            _ini = pd.DataFrame({"Ingrediente": pd.Series(dtype=str), "Porcentaje": pd.Series(dtype=float)})
        with st.form(f"form_rec_{_b2c[pr_sel]}"):
            st.markdown(f"**Ingredientes de {pr_sel}** (agrega filas con el + de la tabla)")
            ed_r = st.data_editor(
                _ini, num_rows="dynamic", hide_index=True, use_container_width=True, key=f"ed_rec_{_b2c[pr_sel]}",
                column_config={
                    "Ingrediente": st.column_config.SelectboxColumn(
                        "Ingrediente", options=[b for b in _bases if b != pr_sel], required=True,
                        help="Producto base (sin formato) que se usa como materia prima."),
                    "Porcentaje": st.column_config.NumberColumn(
                        "% del producto terminado", min_value=0.0, max_value=100.0, step=1.0, format="%.1f", required=True)})
            g1, g2 = st.columns(2)
            ok_r = g1.form_submit_button("💾 Guardar receta", type="primary", use_container_width=True)
            del_r = g2.form_submit_button("🗑️ Eliminar receta", use_container_width=True)
        _tot = float(pd.to_numeric(ed_r["Porcentaje"], errors="coerce").fillna(0).sum()) if len(ed_r) else 0.0
        if _tot > 100.0001:
            st.warning(f"Los porcentajes suman {_tot:.1f} %: es más de 100 %.")
        else:
            st.caption(f"Suma actual: {_tot:.1f} % (lo que falte hasta 100 % no se compra, por ejemplo envase o merma).")
        if ok_r or del_r:
            _resto = _rec[_rec["Producto"] != pr_sel]
            _nuevas = []
            if ok_r:
                for r_ in ed_r.itertuples():
                    if r_.Ingrediente and pd.notna(r_.Porcentaje) and r_.Porcentaje > 0 and r_.Ingrediente in _b2c:
                        _nuevas.append({"Producto": pr_sel, "Clave": _b2c[pr_sel], "Ingrediente": r_.Ingrediente,
                                        "Clave ing": _b2c[r_.Ingrediente], "Porcentaje": float(r_.Porcentaje), "Nota": ""})
            _all = pd.concat([_resto, pd.DataFrame(_nuevas, columns=cc.COLS_RECETAS)], ignore_index=True)[cc.COLS_RECETAS]
            try:
                save_df(_all, cc.SH_RECETAS, allow_empty=True)     # guardado seguro: deja respaldo en _backup_compras_recetas
                st.session_state["cmp_recetas"] = _all
                st.session_state["cmp_recetas_dirty"] = True       # Compras recalcula su análisis con las recetas nuevas
                st.session_state["cfg_msg_rec"] = (f"✅ Receta de {pr_sel} guardada ({len(_nuevas)} ingredientes)." if ok_r and _nuevas
                                                   else f"✅ Receta de {pr_sel} eliminada.")
            except Exception as e:
                st.session_state["cfg_msg_rec"] = f"❌ No pude guardar en Google Sheets (la hoja quedó intacta): {e}"
            st.rerun()

    if len(_rec):
        st.markdown("#### Recetas guardadas")
        _res = _rec.assign(P=pd.to_numeric(_rec["Porcentaje"], errors="coerce")).groupby("Producto").agg(
            Ingredientes=("Ingrediente", "count"), Suma=("P", "sum")).reset_index()
        _res["Detalle"] = _res["Producto"].map(lambda p: " · ".join(
            f"{i} {float(q):g}%" for i, q in zip(_rec.loc[_rec["Producto"] == p, "Ingrediente"],
                                                  _rec.loc[_rec["Producto"] == p, "Porcentaje"])))
        st.dataframe(_res.rename(columns={"Suma": "Suma %"}), hide_index=True, use_container_width=True,
                     column_config={"Suma %": st.column_config.NumberColumn(format="%.1f")})
        st.caption("El efecto en la compra de ingredientes se ve en Compras → Plan de compra.")
    else:
        st.info("Aún no hay recetas. Elige un producto procesado arriba y agrega sus ingredientes.")

with subtab6:
    st.subheader("📐 Formatos (kg por bulto)")
    st.caption("Cuántos kg (o unidades) trae cada formato. Se usa para pasar ventas y compras a kg.")
    # Misma clave de sesión que usa Compras: ambos módulos ven los formatos al día.
    if "cmp_formatos" not in st.session_state:
        st.session_state["cmp_formatos"] = _rec_leer(cc.SH_FORMATOS, cc.COLS_FORMATOS)
    fd = st.session_state["cmp_formatos"].copy()
    fd["Kg por bulto"] = fd["Kg por bulto"].map(lambda x: cc.to_float(x, float("nan")))
    edf = st.data_editor(fd[cc.COLS_FORMATOS], num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_formatos")
    if st.button("💾 Guardar formatos", type="primary", key="save_formatos"):
        edf = edf.dropna(subset=["Formato"])
        try:
            save_df(edf[cc.COLS_FORMATOS].reset_index(drop=True), cc.SH_FORMATOS, allow_empty=True)   # respaldo en _backup_compras_formatos
        except Exception as e:
            st.error(f"❌ No se guardó nada (la hoja quedó intacta): {e}")
        else:
            st.session_state["cmp_formatos"] = edf[cc.COLS_FORMATOS].reset_index(drop=True)
            st.toast("✅ Formatos guardados", icon="✅")
            st.rerun()

with subtab7:
    import calendar as _cal
    from datetime import date as _date
    if not hasattr(cc, "repartir_pagos") or "Tipo" not in cc.COLS_PRESUP:
        st.error("Falta subir la última versión de **compras_core.py** a GitHub (va junto con este archivo) y reiniciar la app (Manage app → Reboot).")
        st.stop()
    _ss = st.session_state
    _MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    _DIAS = ["Lu", "Ma", "Mi", "Ju", "Vi", "Sá", "Do"]
    _TIPOS = {"Crédito": "🧾 Crédito", "Al día": "💵 Al día"}
    _pesos = lambda v: "$" + f"{float(v or 0):,.0f}".replace(",", ".")
    _miles = lambda v: f"{int(round(float(v or 0))):,}".replace(",", ".")

    def _corto(v):
        v = float(v or 0)
        if v >= 1e6:
            return f"${v / 1e6:.2f}".rstrip("0").rstrip(".").replace(".", ",") + "M"
        if v >= 1e3:
            return f"${v / 1e3:.0f}mil"
        return "$0" if v <= 0 else f"${v:.0f}"

    st.subheader("💵 Presupuesto de compras")
    st.caption("Plata disponible para pagar compras en cada fecha (monto **con IVA**, lo que define Contabilidad). "
               "🧾 **Crédito**: paga cheques y compras a plazo dentro de su condición de pago. "
               "💵 **Al día**: sólo compras al contado (transferencia, efectivo, cheque al día).")

    # ---- datos guardados -> copia de trabajo {fecha: [monto, nota, tipo]} ----
    if "cmp_presup" not in _ss:
        _ss["cmp_presup"] = _rec_leer(cc.SH_PRESUP, cc.COLS_PRESUP)

    def _desde_hoja(df):
        out = {}
        for r in df.to_dict("records"):
            t = cc.parse_fecha_cl(r.get("Fecha"))
            if pd.isna(t):
                continue
            nota = r.get("Nota")
            nota = "" if nota is None or str(nota) in ("None", "nan") else str(nota)
            d, m = t.date(), cc.monto_cl(r.get("Monto"))
            if d in out:
                out[d][0] += m
            else:
                out[d] = [m, nota, cc.tipo_presup(r.get("Tipo"))]
        return out

    _copia = lambda w: {k: list(v) for k, v in w.items()}
    if "pres_work" not in _ss or any(len(v) < 3 for v in _ss["pres_work"].values()):
        _ss["pres_work"] = _desde_hoja(_ss["cmp_presup"])
        _ss["pres_saved"] = _copia(_ss["pres_work"])
    _ss.setdefault("pres_ver", 0)
    W = _ss["pres_work"]
    for _v in W.values():                      # sesiones abiertas con el nombre antiguo ("Efectivo")
        _v[2] = cc.tipo_presup(_v[2])
    if _ss.get("pres_tipo_def") not in (None, "Crédito", "Al día"):
        _ss["pres_tipo_def"] = cc.tipo_presup(_ss["pres_tipo_def"])
    V = _ss["pres_ver"]
    hoy_p = datetime.now().date()
    fer = _ss.get("cmp_feriados") or cc.FERIADOS_DEFAULT

    # ---- mes ----
    y_, m_ = hoy_p.year, hoy_p.month
    _meses_opc = [(y_ + (m_ - 1 + k) // 12, (m_ - 1 + k) % 12 + 1) for k in range(-1, 13)]
    _ss.setdefault("pres_mes", _meses_opc[2])          # por defecto, el mes siguiente
    if _ss["pres_mes"] not in _meses_opc:
        _ss["pres_mes"] = _meses_opc[2]
    Y, M = _ss["pres_mes"]
    _im = _meses_opc.index((Y, M))
    dias_mes = sorted(d for d in W if d.year == Y and d.month == M)
    _ss.setdefault("pres_monto_def", 1500000)
    _ss.setdefault("pres_monto_txt", _miles(_ss["pres_monto_def"]))
    _ss.setdefault("pres_tipo_def", "Crédito")

    # ---- callbacks ----
    def _nuevo():
        return [float(_ss.get("pres_monto_def", 0) or 0), "", _ss.get("pres_tipo_def") or "Crédito"]

    def _cb_mes(paso):
        _ss["pres_mes"] = _meses_opc[_meses_opc.index(_ss["pres_mes"]) + paso]

    def _cb_dia(d):
        if d in W:
            W.pop(d)
        else:
            W[d] = _nuevo()

    def _cb_masivo(modo, Y=Y, M=M):
        for dd in range(1, _cal.monthrange(Y, M)[1] + 1):
            d = _date(Y, M, dd)
            if modo == "limpiar":
                W.pop(d, None)
            elif d >= hoy_p and d.weekday() < 5 and d.isoformat() not in fer and d not in W:
                W[d] = _nuevo()
        _ss["pres_ver"] += 1

    def _cb_igualar(Y=Y, M=M):
        for d in W:
            if d.year == Y and d.month == M:
                W[d][0] = float(_ss.get("pres_monto_def", 0) or 0)
                W[d][2] = _ss.get("pres_tipo_def") or "Crédito"
        _ss["pres_ver"] += 1

    def _cb_monto_def():
        v = cc.monto_cl(_ss["pres_monto_txt"])
        _ss["pres_monto_def"] = v
        _ss["pres_monto_txt"] = _miles(v)

    def _cb_monto(d, k):
        v = cc.monto_cl(_ss[k])
        if d in W:
            W[d][0] = v
        _ss[k] = _miles(v)

    def _cb_tipo(d, k):
        if _ss.get(k) is None:                 # no se permite dejarlo sin tipo
            _ss[k] = W[d][2] if d in W else "Crédito"
        elif d in W:
            W[d][2] = _ss[k]

    def _cb_nota(d, k):
        if d in W:
            W[d][1] = str(_ss.get(k) or "")

    # ---- resumen (tarjetas) ----
    tot = sum(W[d][0] for d in dias_mes)
    tot_c = sum(W[d][0] for d in dias_mes if W[d][2] != "Al día")
    tot_e = tot - tot_c
    _fut = sorted(d for d, v in W.items() if d >= hoy_p and v[0] > 0)
    sin_monto = [d for d in dias_mes if W[d][0] <= 0]
    tarj = [(f"Presupuesto {_MESES[M - 1].lower()}", _pesos(tot), f"{len(dias_mes)} día(s) habilitado(s)", "#1f2937"),
            ("🧾 Crédito", _pesos(tot_c), f"{sum(1 for d in dias_mes if W[d][2] != 'Al día')} día(s)", "#2e7d32"),
            ("💵 Al día", _pesos(tot_e), f"{sum(1 for d in dias_mes if W[d][2] == 'Al día')} día(s)", "#b45309"),
            ("Promedio por día", _pesos(tot / len(dias_mes)) if dias_mes else "—", "días con presupuesto", "#1f2937"),
            ("Próxima fecha", _fut[0].strftime("%d/%m/%Y") if _fut else "—",
             (_pesos(W[_fut[0]][0]) + " · " + W[_fut[0]][2]) if _fut else "sin fechas futuras", "#1565c0")]
    st.markdown("<div class='pres-kpis'>" + "".join(
        f"<div class='pres-kpi'><div class='t'>{a}</div><div class='v' style='color:{c}'>{b}</div><div class='s'>{x}</div></div>"
        for a, b, x, c in tarj) + "</div>", unsafe_allow_html=True)

    # ---- estilos ----
    css = """<style>
    .pres-kpis {display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin: 6px 0 14px 0;}
    .pres-kpi {border: 1px solid rgba(49,51,63,.12); border-radius: 12px; padding: 10px 14px; background: #fff;}
    .pres-kpi .t {font-size: 12px; color: rgba(49,51,63,.65); font-weight: 600;}
    .pres-kpi .v {font-size: 1.45rem; font-weight: 700; line-height: 1.3; font-variant-numeric: tabular-nums;}
    .pres-kpi .s {font-size: 12px; color: rgba(49,51,63,.55);}
    .st-key-pres_cal, .st-key-pres_panel {background: #f6f7f9; border-radius: 16px; padding: 14px;}
    .st-key-pres_cal [data-testid="stHorizontalBlock"], .st-key-pres_cal [data-testid="stVerticalBlock"] {gap: 6px !important;}
    .st-key-pres_cal [data-testid="stColumn"] {min-width: 0 !important;}
    .st-key-pres_cal .stButton button {width: 100%; height: 54px; min-height: 54px; padding: 4px 2px; border-radius: 10px;
        border: 1px solid rgba(49,51,63,.12); background: #fff; box-shadow: none; transition: transform .12s ease, border-color .12s ease;}
    .st-key-pres_cal .stButton button:hover {border-color: #2e7d32; transform: translateY(-1px);}
    .st-key-pres_cal .stButton button p {white-space: pre-line; line-height: 1.15; font-size: 15px; font-weight: 600; margin: 0;}
    .st-key-pres_cal .stButton button[kind="primary"] {background: #2e7d32; border-color: #2e7d32;}
    .st-key-pres_cal .stButton button[kind="primary"] p {color: #fff;}
    .st-key-pres_cal .stButton button:disabled {background: transparent; border-color: transparent; opacity: .35;}
    .pres-vacio {height: 54px;}
    .st-key-pres_prev button, .st-key-pres_next button {height: 36px !important; min-height: 36px !important; border: none !important;
        background: transparent !important;}
    .st-key-pres_prev button p, .st-key-pres_next button p {font-size: 24px !important; font-weight: 400 !important;}
    .st-key-pres_prev button:hover, .st-key-pres_next button:hover {background: rgba(46,125,50,.1) !important; transform: none !important;}
    .pres-dow {text-align: center; font-size: 12px; font-weight: 700; letter-spacing: .04em; color: rgba(49,51,63,.6);}
    .pres-dow.dom {color: #c62828;}
    .pres-mes {text-align: center; font-size: 1.3rem; font-weight: 700; margin: 0;}
    .pres-ley {font-size: 12px; color: rgba(49,51,63,.6); margin: 4px 0 0 0;}
    .pres-ley span {display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin: 0 4px 0 10px; vertical-align: -1px;}
    .pres-h {font-size: 13px; font-weight: 700; color: rgba(49,51,63,.75); margin: 2px 0 4px 0; text-transform: uppercase; letter-spacing: .04em;}
    .pres-dia {font-weight: 700; font-size: 14px; white-space: nowrap; line-height: 38px; position: relative; top: -8px;}
    .st-key-pres_lista .stMarkdown {margin-bottom: 0 !important;}
    .st-key-pres_lista [data-testid="stElementContainer"]:has(.pres-dia) {margin: 0;}
    .pres-dia small {font-weight: 500; color: rgba(49,51,63,.55);}
    .st-key-pres_lista [data-testid="stHorizontalBlock"] {gap: 8px !important; align-items: center;}
    .st-key-pres_lista [data-testid="stVerticalBlock"] {gap: 4px !important;}
    .st-key-pres_panel [data-testid="stButtonGroup"] button[data-selected="true"] {color: #fff !important;}
    .st-key-pres_panel [data-testid="stButtonGroup"] button:nth-of-type(1)[data-selected="true"] {background: #2e7d32 !important; border-color: #2e7d32 !important;}
    .st-key-pres_panel [data-testid="stButtonGroup"] button:nth-of-type(2)[data-selected="true"] {background: #b45309 !important; border-color: #b45309 !important;}
    .st-key-pres_panel [data-testid="stButtonGroup"] button[data-selected="true"] p, .st-key-pres_panel [data-testid="stButtonGroup"] button[data-selected="true"] div {color: #fff !important;}
    .st-key-pres_lista [data-testid="stButtonGroup"] button {padding: 0 10px; min-height: 38px;}
    .st-key-pres_lista [data-testid="stHorizontalBlock"] {border-bottom: 1px solid rgba(49,51,63,.08); padding-bottom: 4px;}
    """
    for dd in range(1, _cal.monthrange(Y, M)[1] + 1):
        d_ = _date(Y, M, dd)
        kk = f".st-key-pd_{d_.isoformat()} button"
        if d_ in W and W[d_][0] <= 0:
            css += f"{kk} {{background: #fff !important; border: 2px dashed #2e7d32 !important;}} {kk} p {{color: #2e7d32 !important;}}\n"
        elif d_ in W and W[d_][2] == "Al día":
            css += f"{kk} {{background: #b45309 !important; border-color: #b45309 !important;}}\n"
        if d_.isoformat() in fer and d_ not in W:
            css += f"{kk} p {{color: #c62828 !important;}}\n"
        if d_ == hoy_p:
            css += f"{kk} {{outline: 2px solid #1565c0; outline-offset: 1px;}}\n"
    st.markdown(css + "</style>", unsafe_allow_html=True)

    izq, der = st.columns([1.1, 1], gap="large")

    # ---------- calendario (siempre 6 semanas: no cambia de alto) ----------
    with izq:
        with st.container(key="pres_cal"):
            n1, n2, n3 = st.columns([1, 5, 1], vertical_alignment="center")
            n1.button("‹", key="pres_prev", on_click=_cb_mes, args=(-1,), disabled=_im == 0, use_container_width=True)
            n2.markdown(f"<p class='pres-mes'>{_MESES[M - 1]} {Y}</p>", unsafe_allow_html=True)
            n3.button("›", key="pres_next", on_click=_cb_mes, args=(1,), disabled=_im == len(_meses_opc) - 1, use_container_width=True)
            hdr = st.columns(7)
            for i_, n_ in enumerate(_DIAS):
                hdr[i_].markdown(f"<div class='pres-dow{' dom' if i_ == 6 else ''}'>{n_}</div>", unsafe_allow_html=True)
            semanas = _cal.Calendar(firstweekday=0).monthdatescalendar(Y, M)
            while len(semanas) < 6:
                semanas.append([None] * 7)
            for semana in semanas:
                cols = st.columns(7)
                for i_, d in enumerate(semana):
                    if d is None or d.month != M:
                        cols[i_].markdown("<div class='pres-vacio'></div>", unsafe_allow_html=True)
                        continue
                    on = d in W
                    lab = f"{d.day}\n{_corto(W[d][0])}" if on else f"{d.day}\n "
                    cols[i_].button(lab, key=f"pd_{d.isoformat()}", type="primary" if on else "secondary",
                                    on_click=_cb_dia, args=(d,), disabled=d < hoy_p and not on,
                                    help=fer.get(d.isoformat()), use_container_width=True)
            st.markdown("<div class='pres-ley'><span style='background:#2e7d32'></span>crédito"
                        "<span style='background:#b45309'></span>al día"
                        "<span style='background:#fff;border:2px dashed #2e7d32'></span>sin monto"
                        "<span style='background:#fff;outline:2px solid #1565c0'></span>hoy"
                        "<span style='background:#c62828'></span>feriado</div>", unsafe_allow_html=True)

    # ---------- panel: valores para nuevos días + lista de días (alto fijo, con scroll) ----------
    with der:
        with st.container(key="pres_panel"):
            st.markdown("<div class='pres-h'>Al marcar un día</div>", unsafe_allow_html=True)
            c1, c2 = st.columns([1.2, 1])
            c1.text_input("Monto (con IVA)", key="pres_monto_txt", on_change=_cb_monto_def,
                          help="Escríbelo como quieras: 1500000, 1.500.000 o $1.500.000.")
            c2.segmented_control("Tipo", list(_TIPOS), format_func=lambda t: _TIPOS[t], key="pres_tipo_def",
                                 selection_mode="single", help="Crédito: paga cheques a plazo. Al día: sólo compras al contado.")
            a1, a2, a3 = st.columns(3)
            a1.button("Marcar Lu–Vi", on_click=_cb_masivo, args=("habiles",), use_container_width=True, key="pres_hab",
                      help="Marca los días hábiles del mes desde hoy (sin feriados) con el monto y tipo de arriba.")
            a2.button("Igualar mes", on_click=_cb_igualar, use_container_width=True, key="pres_mdef", disabled=not dias_mes,
                      help="Pone el monto y tipo de arriba a todos los días marcados del mes.")
            a3.button("Limpiar mes", on_click=_cb_masivo, args=("limpiar",), use_container_width=True, key="pres_limp", disabled=not dias_mes)

            st.markdown(f"<div class='pres-h' style='margin-top:10px'>Días de {_MESES[M - 1].lower()} ({len(dias_mes)})</div>", unsafe_allow_html=True)
            with st.container(height=255, border=False, key="pres_lista"):
                if not dias_mes:
                    st.caption("Pincha días en el calendario: aparecerán aquí para ajustar su monto y tipo.")
                for d in dias_mes:
                    km, kt, kn = f"pm_{d.isoformat()}_{V}", f"pt_{d.isoformat()}_{V}", f"pn_{d.isoformat()}_{V}"
                    if km not in _ss:
                        _ss[km] = _miles(W[d][0])
                    if kt not in _ss:
                        _ss[kt] = W[d][2]
                    if kn not in _ss:
                        _ss[kn] = W[d][1]
                    r1, r2, r3, r4, r5 = st.columns([0.85, 1.2, 1.6, 0.34, 0.34], vertical_alignment="center")
                    r1.markdown(f"<div class='pres-dia'>{_DIAS[d.weekday()]} {d.day:02d}<small>/{d.month:02d}</small></div>", unsafe_allow_html=True)
                    r2.text_input("Monto", key=km, on_change=_cb_monto, args=(d, km), label_visibility="collapsed")
                    r3.segmented_control("Tipo", list(_TIPOS), key=kt, on_change=_cb_tipo, args=(d, kt),
                                         selection_mode="single", label_visibility="collapsed")
                    with r4.popover("📝" if not W[d][1] else "🗒️", use_container_width=True, help=W[d][1] or "Agregar nota"):
                        st.text_input("Nota", key=kn, on_change=_cb_nota, args=(d, kn))
                    r5.button("✕", key=f"px_{d.isoformat()}_{V}", on_click=_cb_dia, args=(d,), use_container_width=True, help="Quitar este día")
            if sin_monto:
                st.caption(f"⚠️ {len(sin_monto)} día(s) con $0 (borde punteado): no se consideran hasta que les pongas monto.")

    # ---- guardar ----
    cambios_p = _copia(W) != _ss.get("pres_saved", {})
    g1, g2, g3 = st.columns([1, 1, 2.2], vertical_alignment="center")
    if g1.button("💾 Guardar presupuesto", type="primary", key="save_presup", disabled=not cambios_p, use_container_width=True):
        out_ = pd.DataFrame([{"Fecha": d.isoformat(), "Monto": int(round(v[0])), "Tipo": v[2], "Nota": v[1]} for d, v in sorted(W.items())],
                            columns=cc.COLS_PRESUP)
        try:
            save_df(out_, cc.SH_PRESUP, allow_empty=True)       # respaldo en _backup_compras_presupuesto
        except Exception as e:
            st.error(f"❌ No se guardó nada (la hoja quedó intacta): {e}")
        else:
            _ss["cmp_presup"] = out_
            _ss["pres_saved"] = _copia(W)
            st.toast("✅ Presupuesto guardado", icon="✅")
            st.rerun()
    if g2.button("↩ Descartar cambios", key="pres_desc", use_container_width=True, disabled=not cambios_p):
        _ss["pres_work"] = _copia(_ss["pres_saved"])
        _ss["pres_ver"] += 1
        st.rerun()
    g3.markdown("<span style='color:#b45309;font-weight:600'>● Hay cambios sin guardar</span>" if cambios_p
                else "<span style='color:rgba(49,51,63,.5)'>✓ Todo guardado</span>", unsafe_allow_html=True)

    with st.expander("📊 Resumen por mes", expanded=False):
        res_m = {}
        for d, v in W.items():
            if d < hoy_p.replace(day=1):
                continue
            a = res_m.setdefault((d.year, d.month), [0, 0.0, 0.0])
            a[0] += 1
            a[1 if v[2] != "Al día" else 2] += v[0]
        if res_m:
            st.dataframe(pd.DataFrame([{"Mes": f"{_MESES[m - 1]} {y}", "Días": n, "🧾 Crédito": _pesos(c), "💵 Al día": _pesos(e), "Total": _pesos(c + e)}
                                       for (y, m), (n, c, e) in sorted(res_m.items())]), hide_index=True, use_container_width=True)
        else:
            st.caption("Sin presupuesto cargado.")

import streamlit as st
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
# Edita las hojas: productos, backend_precios, insumos, modmoi, gastos_venta, margenes.
# Usa las mismas claves de session_state que la Calculadora, así ambos módulos ven los datos al día.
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


"""precios_core.py - Lógica pura (sin Streamlit) del cálculo de precios de venta.
La usan la Calculadora de Precios y el módulo Producción (Mix): así ambos calculan EXACTAMENTE igual.
Cambiar una regla aquí cambia el precio en los dos lugares."""
import json
import math
import re
import unicodedata
import pandas as pd

# Hojas de configuración que alimentan el cálculo (se editan en el módulo ⚙️ Configuración)
CFG_HOJAS = {
    "bdb_full_df": ("productos", None),
    "backend_df": ("backend_precios", ["COD", "Producto", "Insumos", "MOD y MOI", "Gastos Venta Variable"]),
    "insumos_df": ("insumos", ["Código", "Insumo", "Costo Neto Unitario"]),
    "modmoi_df": ("modmoi", ["Código", "Tipo", "Costo Neto", "Descripción"]),
    "margenes_df": ("margenes", ["Código", "Margen (%)", "Nota"]),
    "gastos_venta_df": ("gastos_venta", ["Código", "Costo %", "Descripción"]),
}

HIST_COLS = ["lote", "fecha_llegada", "fecha_recepcion", "productos_json"]
DET_COLS_LP = ["Producto", "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", "Margen Configurado", "Margen Real",
               "Utilidad Neta", "IVA", "Costos de Venta", "Precio Venta Neto", "Bruto sin redondeo"]
DET_ALL = ["lote", "fecha_llegada", "fecha_recepcion", "N°", "Productos", "Precio Venta Bruto", "Precio KG"] + DET_COLS_LP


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


def _cod(x):
    """Código en forma canónica para comparar: 1, 1.0, '1' y '1.0' son el mismo código; '1.3' y '1,3' también."""
    s = str(x).strip()
    if s.lower() in ("", "nan", "none"):
        return ""
    try:
        f = float(s.replace(",", "."))
        return str(int(f)) if f == int(f) else repr(f)
    except (ValueError, OverflowError):
        return s


def calcular_utilidad(cod, margenes_df):
    if pd.isna(cod) or str(cod).strip() == "":
        return 0.0
    match = margenes_df[margenes_df["Código"].map(_cod) == _cod(cod)]
    return float(match.iloc[0]["Margen (%)"]) if len(match) > 0 else 0.0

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
        match = df_costos[df_costos["Código"].map(_cod) == _cod(codigo)]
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


def tabla_config(valores, columnas):
    """Convierte lo leído de una hoja (lista de filas) en la tabla que espera calcular_precios_venta."""
    if not valores or len(valores) < 2:
        return pd.DataFrame(columns=columnas or [])
    df = pd.DataFrame(valores[1:], columns=valores[0])
    for col in df.columns:
        df[col] = df[col].apply(normalize_numeric_string)
    if columnas:
        for c in columnas:
            if c not in df.columns:
                df[c] = ""
    if "Código" in df.columns:
        df["Código"] = df["Código"].astype(str)
    if "Costo Neto Unitario" in df.columns and "Insumo" in df.columns:      # tabla insumos
        df["Costo Neto Unitario"] = pd.to_numeric(df["Costo Neto Unitario"], errors="coerce").fillna(0)
    return df


def armar_historial(df_precios, fecha_llegada, fecha_recepcion, hist, det, fusionar=False):
    """Pura. Devuelve (hist_nuevo, det_nuevo, lote, n_productos, existia) para registrar un lote en
    'historial_precios' + 'historial_detalle' (lo que lee Lista de Precios).
    fusionar=True: si el lote ya existe (p. ej. dos mix el mismo día), agrega estos productos al lote en vez de reemplazarlo."""
    d = df_precios.rename(columns={"Precio Venta Bruto": "Bruto sin redondeo"}).rename(
        columns={"Subproducto": "Productos", "Redondeo": "Precio Venta Bruto"})
    ok = (d["Precio Venta Bruto"].astype(str).str.strip() != "") & (d["Precio KG"].astype(str).str.strip() != "")
    d = d[ok].reset_index(drop=True)
    if d.empty:
        raise ValueError("no hay productos con precio de venta calculado (revisa que tengan margen configurado).")
    d["N°"] = pd.to_numeric(d["N°"], errors="coerce").fillna(0).astype(int)
    lote = str(d["Lote"].iloc[0]).strip()
    fl = fecha_llegada.strftime("%Y-%m-%d")
    fr = fecha_recepcion.strftime("%Y-%m-%d")
    mask_h = hist["lote"].astype(str).str.strip() == lote
    existia = bool(mask_h.any())
    prods = [{"N°": int(r["N°"]), "Productos": str(r["Productos"]), "Precio Venta Bruto": str(r["Precio Venta Bruto"]),
              "Precio KG": str(r["Precio KG"])} for _, r in d.iterrows()]
    off = 0
    nombres = {p["Productos"] for p in prods}
    if fusionar and existia:
        try:
            prev = json.loads(hist.loc[mask_h, "productos_json"].iloc[0] or "[]")
        except Exception:
            prev = []
        prev = [p for p in prev if str(p.get("Productos")) not in nombres]
        off = max([int(p.get("N°", 0)) for p in prev], default=0)
        for p in prods:
            p["N°"] += off
        prods = prev + prods
    nuevo_h = pd.DataFrame([{"lote": lote, "fecha_llegada": fl, "fecha_recepcion": fr,
                             "productos_json": json.dumps(prods, ensure_ascii=False)}])
    hist = pd.concat([hist[~mask_h], nuevo_h], ignore_index=True)
    nuevo_d = pd.DataFrame({"lote": lote, "fecha_llegada": fl, "fecha_recepcion": fr}, index=d.index)
    for c in ["N°", "Productos", "Precio Venta Bruto", "Precio KG"]:
        nuevo_d[c] = d[c].values
    nuevo_d["N°"] = nuevo_d["N°"].astype(int) + off
    for c in DET_COLS_LP:
        nuevo_d[c] = d[c].astype(str).values if c in d.columns else ""
    mask_d = det["lote"].astype(str).str.strip() == lote
    if fusionar and existia:
        mask_d = mask_d & det["Productos"].astype(str).isin(nombres)       # se conservan los demás productos del lote
    det = pd.concat([det[~mask_d], nuevo_d[DET_ALL]], ignore_index=True)
    det["N°"] = pd.to_numeric(det["N°"], errors="coerce").fillna(0).astype(int)
    return hist, det, lote, len(d), existia


# ==================== ALERTA DE CAMBIO DE PRECIO (solo visual, no se guarda en ninguna hoja) ====================
def norm_nombre(s):
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def precio_num(v):
    d = re.sub(r"\D", "", str(v))
    return int(d) if d else None


def ultimos_desde_historial(hist, excluir_lote=None, hasta=None):
    """{producto_norm: (último_precio, lote)} según 'historial_precios' (columnas lote, fecha_llegada, fecha_recepcion,
    productos_json). Se recorre por fecha de llegada a bodega; si se da `hasta`, solo cuentan los lotes con llegada
    igual o anterior a esa fecha (la recepción ANTERIOR al lote nuevo)."""
    if hist is None or len(hist) == 0:
        return {}
    h = hist.assign(_ll=pd.to_datetime(hist["fecha_llegada"], errors="coerce"),
                    _rc=pd.to_datetime(hist["fecha_recepcion"], errors="coerce"), _i=range(len(hist)))
    h = h.sort_values(["_ll", "_rc", "_i"], na_position="first")
    ultimo = {}
    for _, r in h.iterrows():
        lote = str(r["lote"]).strip()
        if excluir_lote and lote == str(excluir_lote).strip():
            continue
        if hasta is not None and pd.notna(r["_ll"]) and r["_ll"] > pd.Timestamp(hasta):
            continue
        try:
            prods = json.loads(r["productos_json"])
        except Exception:
            continue
        for x in prods:
            n, p = norm_nombre(x.get("Productos", "")), precio_num(x.get("Precio Venta Bruto"))
            if n and p is not None:
                ultimo[n] = (p, lote)
    return ultimo


def texto_cambio(precio, prev):
    """▲ sube · ▼ baja · 🆕 sin recepción anterior · vacío si no cambió o no hay precio."""
    if precio is None:
        return ""
    if prev is None:
        return "🆕 nuevo"
    d = precio - prev
    if d == 0:
        return ""
    return f"{'▲ +' if d > 0 else '▼ -'}${abs(d):,}".replace(",", ".")

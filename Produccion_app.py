# Módulo 2 · Producción / Envasado (plan diario)
# Se ejecuta con exec() desde La_Trilla_app.py. Requiere produccion_core.py en la misma carpeta.
import json
from datetime import datetime
from zoneinfo import ZoneInfo
import pandas as pd
import streamlit as st
import produccion_core as pc
import compras_core as cc
import precios_core as pcore

spreadsheet = st.session_state.google_spreadsheet
ES_ADMIN = bool(st.session_state.get("admin_mode", False))
TZ = ZoneInfo("America/Santiago")
HOY = datetime.now(TZ).date()
S_PLAN, S_PARC, S_CFG, S_STK, S_SINMP = "produccion_plan", "produccion_parciales", "produccion_config", "produccion_stock_mp", "produccion_sin_mp"
S_MIX = "produccion_mix"
COLS_MIX = ["ID", "Fecha", "Hora", "Mix", "Producto_precio", "Lote", "Kg", "Costo_kg", "Detalle", "Descuentos", "Estado", "Enviado"]


# ===================== Google Sheets =====================
import time
import gspread
from gspread.exceptions import APIError, WorksheetNotFound
from gspread.utils import rowcol_to_a1


def _retry(fn):
    """Reintenta si Google responde ocupado (límite de uso). Si sigue fallando, lanza el error: NUNCA devuelve 'vacío'."""
    for i in range(4):
        try:
            return fn()
        except WorksheetNotFound:
            raise
        except (APIError, ConnectionError, TimeoutError):
            if i == 3:
                raise
            time.sleep(1.5 * 2 ** i)


@st.cache_resource
def _wsmap():
    return {}


def _hoja(nombre):
    """Hoja ya abierta (se guarda para no volver a consultar los metadatos en cada lectura)."""
    m = _wsmap()
    if nombre not in m:
        m[nombre] = _retry(lambda: spreadsheet.worksheet(nombre))
    return m[nombre]


def _ws(nombre, ncols=14):
    try:
        return _hoja(nombre)
    except WorksheetNotFound:
        ws = _retry(lambda: spreadsheet.add_worksheet(title=nombre, rows="2000", cols=str(max(10, ncols))))
        _wsmap()[nombre] = ws
        return ws


def _leer_valores(nombre):
    try:
        return _retry(_hoja(nombre).get_all_values)
    except WorksheetNotFound:
        _wsmap().pop(nombre, None)
        return []


@st.cache_data(ttl=20, show_spinner=False)
def _leer_cache(nombre):
    return _leer_valores(nombre)


def leer(nombre, cols=None, fresco=True):
    """fresco=True: lee directo (para guardar cambios). fresco=False: puede usar la lectura de hace <20 s (para mostrar)."""
    v = _leer_valores(nombre) if fresco else _leer_cache(nombre)
    if not v:
        return pd.DataFrame(columns=cols or [])
    df = pd.DataFrame(v[1:], columns=v[0]).astype(object)
    if cols:
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        df = df[cols]
    return df


def _vals(df, cols):
    return [["" if (x is None or (isinstance(x, float) and pd.isna(x))) else str(x) for x in row]
            for row in df.reindex(columns=cols).values.tolist()]


def guardar(nombre, df, cols=None):
    """Escribe la tabla completa sin vaciar la hoja antes (así una lectura simultánea nunca la ve vacía)."""
    cols = cols or list(df.columns)
    ws = _ws(nombre, len(cols))
    prev = len(_retry(lambda: ws.col_values(1)))
    vals = [cols] + _vals(df, cols)
    _retry(lambda: ws.update(vals))
    if prev > len(vals):
        _retry(lambda: ws.batch_clear([f"A{len(vals) + 1}:{rowcol_to_a1(prev, len(cols))}"]))
    _leer_cache.clear()


@st.cache_data(ttl=600, show_spinner=False)
def cargar_productos():
    return leer("productos")


def mapa():
    return pc.mapa_productos(cargar_productos())


def parciales_dict(fresco=True):
    d = leer(S_PARC, pc.COLS_PARC, fresco)
    return {r["Madre"]: pc._num(r["Kg"]) for _, r in d.iterrows() if r["Madre"] and pc._num(r["Kg"]) > 0}


def guardar_parciales(dic, nota=""):
    ahora = datetime.now(TZ).strftime("%Y-%m-%d %H:%M")
    prev = leer(S_PARC, pc.COLS_PARC).set_index("Madre")["Nota"].to_dict() if True else {}
    df = pd.DataFrame([{"Madre": m, "Kg": round(k, 3), "Nota": nota or prev.get(m, ""), "Actualizado": ahora}
                       for m, k in dic.items() if k > 1e-6], columns=pc.COLS_PARC)
    guardar(S_PARC, df, pc.COLS_PARC)


def set_parcial(madre, kg):
    """Actualiza solo la fila de ese producto en la hoja de parciales."""
    ws = _ws(S_PARC, 4)
    v = _leer_valores(S_PARC)
    if not v:
        _retry(lambda: ws.update([pc.COLS_PARC]))
        v = [pc.COLS_PARC]
    ahora = datetime.now(TZ).strftime("%Y-%m-%d %H:%M")
    hit = [k for k, r in enumerate(v[1:], start=2) if r and r[0] == madre]
    if hit:
        fila = hit[0]
        if kg > 1e-6:
            nota = v[fila - 1][2] if len(v[fila - 1]) > 2 else ""
            _retry(lambda: ws.update(range_name=f"A{fila}:D{fila}", values=[[madre, str(round(kg, 3)), nota, ahora]]))
        else:
            _retry(lambda: ws.delete_rows(fila))
    elif kg > 1e-6:
        _retry(lambda: ws.append_row([madre, str(round(kg, 3)), "", ahora]))
    _leer_cache.clear()


def leer_plan(fresco=True):
    return leer(S_PLAN, pc.COLS_PLAN, fresco)


def stock_mp_dict():
    d = leer(S_STK, ["Producto", "Disponible", "Fecha"])
    return {r["Producto"]: pc._num(r["Disponible"]) for _, r in d.iterrows()}


# ===================== Registro de un ✔ Listo / deshacer =====================
def _buscar(plan, fecha, madre, estado):
    m = (plan["Fecha"] == fecha) & (plan["Madre"] == madre) & (plan["Estado"] == estado)
    return plan[m].index[0] if m.any() else None


def _guardar_fila(plan, i):
    fila = i + 2          # +1 encabezado, +1 porque Sheets parte en 1
    ws = _ws(S_PLAN, len(pc.COLS_PLAN))
    _retry(lambda: ws.update(range_name=f"A{fila}:N{fila}", values=_vals(plan.loc[[i]], pc.COLS_PLAN)))
    _leer_cache.clear()


def marcar_listo(fecha, madre):
    plan = leer_plan()
    i = _buscar(plan, fecha, madre, "pendiente")
    if i is None:
        st.toast("Ese producto ya estaba marcado (o el plan cambió). Se actualizó la vista.")
        return
    parc = parciales_dict()
    r = plan.loc[i]
    items = json.loads(r["Items"])
    env2madre, _ = mapa()
    p = parc.get(madre, 0.0)
    texto, n, pa, falta = pc.material(madre, pc._num(r["Kg_envase"]), pc.kg_items(items, env2madre), p, pc._num(r["Stock_kg"]))
    plan.loc[i, ["Estado", "Hora", "Parcial_antes", "Parcial_despues", "Resumen"]] = \
        ["hecho", datetime.now(TZ).strftime("%H:%M"), str(round(p, 3)), str(round(pa, 3)), texto]
    _guardar_fila(plan, i)             # se guarda en el mismo momento, solo esa fila
    set_parcial(madre, pa)


def deshacer(fecha, madre):
    plan = leer_plan()
    i = _buscar(plan, fecha, madre, "hecho")
    if i is None:
        st.toast("Ese producto ya no estaba marcado como hecho.")
        return
    antes = pc._num(plan.loc[i, "Parcial_antes"])
    plan.loc[i, ["Estado", "Hora", "Parcial_antes", "Parcial_despues", "Resumen"]] = ["pendiente", "", "", "", ""]
    _guardar_fila(plan, i)
    set_parcial(madre, antes)


COLOR = {"URGENTE": "🟣", "QUIEBRE": "🔴", "BAJO": "🟠", "MANTENER": "🟡"}
ETIQ = {"URGENTE": "Urgente", "QUIEBRE": "Quiebre", "BAJO": "Stock bajo", "MANTENER": "Mantener"}

# ===================== Vista del plan (todos) =====================
def vista_plan():
    st.markdown("<style>[data-testid='stVerticalBlockBorderWrapper']{padding:0.3rem 0.6rem}"
                "[data-testid='stVerticalBlockBorderWrapper'] p{margin-bottom:0.1rem}"
                "button[kind='primary'],[data-testid='stBaseButton-primary']{background-color:#2e9e5b;border-color:#2e9e5b;color:#fff}"
                "button[kind='primary']:hover,[data-testid='stBaseButton-primary']:hover{background-color:#237a46;border-color:#237a46;color:#fff}"
                "button[kind='primary']:active,[data-testid='stBaseButton-primary']:active{background-color:#1c6339;border-color:#1c6339;color:#fff}"
                "</style>", unsafe_allow_html=True)
    plan = leer_plan(fresco=False)
    if plan.empty:
        st.info("Aún no hay plan. El administrador debe subir los reportes y generar el plan del día.")
        return
    fecha_plan = max(plan["Fecha"])
    if fecha_plan != HOY.isoformat():
        st.warning(f"⚠️ Este plan es del {fecha_plan}. Aún no se genera el de hoy.")
    plan = plan[plan["Fecha"] == fecha_plan].copy()
    plan["Orden"] = pd.to_numeric(plan["Orden"], errors="coerce")
    plan = plan.sort_values("Orden")
    plan = plan[plan["Estado"].isin(["pendiente", "hecho"])]
    pend, hechos = plan[plan["Estado"] == "pendiente"], plan[plan["Estado"] == "hecho"]
    env2madre, _ = mapa()
    parc = parciales_dict(fresco=False)

    un = lambda df: sum(sum(int(pc._num(u)) for u in json.loads(x).values()) for x in df["Items"])
    tot_p, tot_u = len(plan), un(plan)
    frac = (un(hechos) / tot_u) if tot_u else 0.0
    pct = round(min(1.0, frac) * 100)
    hue = int(120 * min(1.0, frac))                      # 0 = rojo ... 120 = verde
    color = f"hsl({hue}, 70%, 42%)"
    st.markdown(
        f"<div style='font-size:0.9rem;margin-bottom:4px'>{'🎉' if pct >= 100 else '✅'} "
        f"<b>{len(hechos)} de {tot_p}</b> productos · {un(hechos)} de {tot_u} unidades "
        f"<b style='color:{color}'>({pct}%)</b></div>"
        f"<div style='background:#e9ecef;border-radius:8px;height:14px;overflow:hidden;margin-bottom:12px'>"
        f"<div style='width:{pct}%;height:100%;background:{color};border-radius:8px;transition:width .4s,background .4s'></div></div>",
        unsafe_allow_html=True)

    if pend.empty:
        st.success("🎉 Todo el plan está hecho.")
    for idx, r in pend.iterrows():
        items = json.loads(r["Items"])
        texto, n, pa, falta = pc.material(r["Madre"], pc._num(r["Kg_envase"]),
                                          pc.kg_items(items, env2madre), parc.get(r["Madre"], 0.0), pc._num(r["Stock_kg"]))
        with st.container(border=True):
            a, b, c, d = st.columns([4, 2.6, 3.6, 1.3], vertical_alignment="center")
            a.markdown(f"{COLOR.get(r['Prioridad'], '⚪')} **{r['Madre']}**  \n"
                       f"<span style='font-size:0.8rem;opacity:.7'>{ETIQ.get(r['Prioridad'], r['Prioridad'])}"
                       f"{' · ' + r['Nota'] if r['Nota'] else ''}</span>", unsafe_allow_html=True)
            b.markdown("  \n".join(f"**{int(u)}** × {pc.formato_corto(e)}" for e, u in items.items()))
            c.markdown(f"📦 {texto}" + (f"  \n⚠️ faltan {pc.fmt(falta)} kg de materia prima" if falta > 0 else ""))
            if d.button("✔ Listo", key=f"ok_{r['Fecha']}_{r['Madre']}", use_container_width=True, type="primary"):
                marcar_listo(r["Fecha"], r["Madre"])
                st.rerun()

    if not hechos.empty:
        st.markdown("##### ✅ Hechos")
        for idx, r in hechos.iterrows():
            items = json.loads(r["Items"])
            a, b, c = st.columns([0.8, 7, 1.3], vertical_alignment="center")
            a.caption(r["Hora"])
            b.markdown(f"~~{r['Madre']} — {pc.texto_items(items)}~~  <span style='font-size:0.8rem;opacity:.6'>{r['Resumen']}</span>",
                       unsafe_allow_html=True)
            if c.button("↩ Deshacer", key=f"un_{r['Fecha']}_{r['Madre']}", use_container_width=True):
                deshacer(r["Fecha"], r["Madre"])
                st.rerun()


# ===================== Parciales (solo lectura para todos) =====================
def vista_parciales():
    st.markdown("##### 📦 Cajas, sacos y bolsas abiertos")
    st.caption("Lo que ya está abierto y sobró. Úsenlo primero antes de abrir uno nuevo.")
    d = leer(S_PARC, pc.COLS_PARC, fresco=False)
    d["Kg"] = pd.to_numeric(d["Kg"], errors="coerce")
    d = d[d["Kg"] > 0].sort_values("Madre")
    if d.empty:
        st.info("No hay envases abiertos en este momento.")
        return
    for _, r in d.iterrows():
        with st.container(border=True):
            a, b, c = st.columns([5, 2, 2.4], vertical_alignment="center")
            a.markdown(f"**{r['Madre']}**")
            b.markdown(f"**{pc.fmt(r['Kg'])} kg** restantes")
            c.caption(f"desde {str(r['Actualizado'])[:16]}")


# ===================== Administración =====================
def generar(stock_file, ventas_file):
    prd = cargar_productos()
    env2madre, madre_kg = pc.mapa_productos(prd)
    stock_df, ventas_df = pc.leer_stock(stock_file), pc.leer_ventas(ventas_file)
    cfg, _ = pc.sincronizar_config(leer(S_CFG, pc.COLS_CFG), env2madre, madre_kg)
    guardar(S_CFG, cfg, pc.COLS_CFG)
    filas, sin_mp, resumen = pc.generar_plan(stock_df, ventas_df, prd, cfg, parciales_dict(), HOY)

    # snapshot de stock de materia prima (para órdenes manuales posteriores)
    # + todos los productos a granel (p. ej. "Nuez de Primera Cuarto Granel", "Maní Blanche Granel"): el 🥣 Mix también puede
    #   usarlos aunque no tengan materia prima en saco/bolsa en la hoja productos
    _tipo = stock_df["Tipo de Producto"].astype(str).str.lower() if "Tipo de Producto" in stock_df.columns else pd.Series("", index=stock_df.index)
    _granel = set(stock_df.loc[stock_df["Producto"].astype(str).str.lower().str.contains("granel") | _tipo.str.startswith("granel"), "Producto"])
    snap = stock_df[stock_df["Producto"].isin(madre_kg) | stock_df["Producto"].isin(_granel)][["Producto", "Cantidad Disponible"]].copy()
    snap.columns = ["Producto", "Disponible"]; snap["Fecha"] = HOY.isoformat()
    guardar(S_STK, snap, ["Producto", "Disponible", "Fecha"])
    guardar(S_SINMP, pd.DataFrame(sin_mp, columns=["Madre", "Formatos", "Motivo", "Prioridad"]), ["Madre", "Formatos", "Motivo", "Prioridad"])

    plan = leer_plan()
    hoy_s = HOY.isoformat()
    previo = plan[plan["Fecha"] == hoy_s]
    resto = plan[plan["Fecha"] != hoy_s]
    mantener = previo[(previo["Estado"] == "hecho") | (previo["Origen"].str.contains("manual"))].copy()
    hechos_m = set(previo[previo["Estado"] == "hecho"]["Madre"])
    man_m = set(mantener[mantener["Estado"] == "pendiente"]["Madre"])
    nuevas = [f for f in filas if f["Madre"] not in hechos_m and f["Madre"] not in man_m]
    df_n = pd.DataFrame(nuevas, columns=pc.COLS_PLAN)
    df_n["Fecha"], df_n["Estado"] = hoy_s, "pendiente"
    hoy_df = pd.concat([mantener, df_n], ignore_index=True)
    hoy_df["_o"] = hoy_df["Estado"].map({"hecho": 2, "pendiente": 1}).fillna(1)
    hoy_df["_p"] = hoy_df["Prioridad"].map({"URGENTE": 0, "QUIEBRE": 1, "BAJO": 2, "MANTENER": 3}).fillna(4)
    hoy_df = hoy_df.sort_values(["_o", "_p"], kind="stable").drop(columns=["_o", "_p"]).reset_index(drop=True)
    hoy_df["Orden"] = range(1, len(hoy_df) + 1)
    # se guardan los últimos 30 días
    resto = resto[resto["Fecha"] >= (pd.Timestamp(HOY) - pd.Timedelta(days=30)).date().isoformat()]
    guardar(S_PLAN, pd.concat([resto, hoy_df], ignore_index=True)[pc.COLS_PLAN], pc.COLS_PLAN)
    return resumen, sin_mp


def agregar_orden(env, unidades, nota):
    prd = cargar_productos()
    env2madre, madre_kg = pc.mapa_productos(prd)
    madre = env2madre[env][0]
    plan = leer_plan()
    hoy_s = HOY.isoformat()
    m = (plan["Fecha"] == hoy_s) & (plan["Madre"] == madre) & (plan["Estado"] == "pendiente")
    if m.any():
        i = plan[m].index[0]
        it = json.loads(plan.loc[i, "Items"]); it[env] = it.get(env, 0) + int(unidades)
        plan.loc[i, ["Items", "Prioridad", "Origen"]] = [json.dumps(it, ensure_ascii=False), "URGENTE", "auto+manual"]
        if nota:
            plan.loc[i, "Nota"] = nota
    else:
        kgm = madre_kg.get(madre) or 0
        fila = dict(Fecha=hoy_s, Prioridad="URGENTE", Madre=madre, Items=json.dumps({env: int(unidades)}, ensure_ascii=False),
                    Kg_envase=kgm, Stock_kg=stock_mp_dict().get(madre, 0) * kgm, Origen="manual", Nota=nota, Estado="pendiente")
        plan = pd.concat([plan, pd.DataFrame([fila])], ignore_index=True)[pc.COLS_PLAN]
    # URGENTE al principio de los pendientes
    plan["_h"] = (plan["Fecha"] == hoy_s)
    plan["_u"] = plan["Prioridad"].map({"URGENTE": 0}).fillna(1)
    plan["Orden"] = pd.to_numeric(plan["Orden"], errors="coerce").fillna(999)
    plan = plan.sort_values(["Fecha", "_u", "Orden"], kind="stable").drop(columns=["_h", "_u"]).reset_index(drop=True)
    for f, g in plan.groupby("Fecha"):
        plan.loc[g.index, "Orden"] = range(1, len(g) + 1)
    guardar(S_PLAN, plan, pc.COLS_PLAN)


def vista_admin():
    st.markdown("#### 1️⃣ Subir reportes y generar el plan de hoy")
    c1, c2 = st.columns(2)
    f_stock = c1.file_uploader("Reporte de **stock actual** (Bsale, .xlsx)", type=["xlsx"], key="up_stock")
    f_vta = c2.file_uploader("Reporte de **detalle de ventas** (últimos ~30 días, .xlsx)", type=["xlsx"], key="up_vta")
    if st.button("⚙️ Generar plan de hoy", type="primary", disabled=not (f_stock and f_vta)):
        with st.spinner("Calculando plan..."):
            resumen, sin_mp = generar(f_stock, f_vta)
        st.success(f"Plan generado: {resumen['en_plan']} productos madre · {resumen['lineas']} formatos · "
                   f"{resumen['unidades']} unidades (capacidad {resumen['cap_prod']} formatos / {resumen['cap_unid']} unidades).")
        if resumen["omitidos_por_capacidad"]:
            st.info(f"{resumen['omitidos_por_capacidad']} productos quedaron para mañana por capacidad.")
        st.rerun() if False else None
    st.caption("Si ya hay cosas marcadas como hechas hoy, se conservan. Las órdenes manuales también.")

    st.markdown("#### 2️⃣ Agregar una orden / dar prioridad")
    env2madre, _ = mapa()
    with st.form("form_orden", clear_on_submit=True):
        a, b, c = st.columns([4, 1.2, 3])
        env = a.selectbox("Formato a envasar", [""] + sorted(env2madre), index=0)
        un = b.number_input("Unidades", min_value=1, value=10, step=1)
        nota = c.text_input("Nota (opcional)")
        if st.form_submit_button("➕ Agregar al plan de hoy (queda como URGENTE)") and env:
            agregar_orden(env, un, nota)
            st.success(f"Agregado: {un} × {env}")

    st.markdown("#### 3️⃣ Cajas / sacos / bolsas abiertos (parciales)")
    st.caption("Lo que sobra de un envase abierto. Se actualiza solo con cada ✔ Listo; aquí puedes corregirlo a mano.")
    parc = leer(S_PARC, pc.COLS_PARC)
    parc["Kg"] = pd.to_numeric(parc["Kg"], errors="coerce")
    _, madre_kg = mapa()
    ed = st.data_editor(parc[["Madre", "Kg", "Nota"]], num_rows="dynamic", use_container_width=True, key="ed_parc",
                        column_config={"Madre": st.column_config.SelectboxColumn("Producto madre", options=sorted(madre_kg), required=True),
                                       "Kg": st.column_config.NumberColumn("Kg restantes", min_value=0.0, format="%.2f")})
    if st.button("💾 Guardar parciales"):
        dic = {r["Madre"]: float(r["Kg"]) for _, r in ed.iterrows() if r["Madre"] and pd.notna(r["Kg"])}
        guardar_parciales(dic)
        st.success("Parciales guardados.")

    st.markdown("#### 4️⃣ Sin materia prima en bodega (para Compras)")
    s = leer(S_SINMP, ["Madre", "Formatos", "Motivo", "Prioridad"], fresco=False)
    if s.empty:
        st.caption("Sin datos aún.")
    else:
        st.dataframe(s.sort_values("Prioridad"), use_container_width=True, hide_index=True)

    st.markdown("#### 5️⃣ Quitar órdenes pendientes de hoy")
    plan = leer_plan()
    pend = plan[(plan["Fecha"] == HOY.isoformat()) & (plan["Estado"] == "pendiente")]
    quitar = st.multiselect("Selecciona", list(pend["Madre"]))
    if st.button("🗑 Quitar seleccionadas") and quitar:
        guardar(S_PLAN, plan.drop(pend[pend["Madre"].isin(quitar)].index), pc.COLS_PLAN)
        st.success("Quitadas."); st.rerun()


# ===================== Configuración =====================
def vista_config():
    prd = cargar_productos()
    env2madre, madre_kg = pc.mapa_productos(prd)
    cfg = leer(S_CFG, pc.COLS_CFG)
    cfg, nuevos = pc.sincronizar_config(cfg, env2madre, madre_kg)
    if nuevos:
        guardar(S_CFG, cfg, pc.COLS_CFG)
        st.info(f"Se agregaron {nuevos} filas nuevas desde la hoja 'productos'. Lo ya configurado se mantiene.")
    if st.button("🔄 Volver a leer la hoja 'productos'"):
        cargar_productos.clear(); st.rerun()

    with st.expander("⚙️ Parámetros generales", expanded=False):
        pr = cfg[cfg["Tipo"] == "param"][["Producto", "Valor"]].copy()
        pr["Valor"] = pd.to_numeric(pr["Valor"], errors="coerce")
        ed = st.data_editor(pr, hide_index=True, use_container_width=True, disabled=["Producto"], key="ed_params")
        if st.button("💾 Guardar parámetros"):
            for _, r in ed.iterrows():
                cfg.loc[(cfg["Tipo"] == "param") & (cfg["Producto"] == r["Producto"]), "Valor"] = r["Valor"]
            guardar(S_CFG, cfg, pc.COLS_CFG); st.success("Guardado.")

    modo = st.radio("Configurar por", ["Producto madre (días de cobertura, día de la semana)",
                                        "Formato envasado (mantener cantidad / nunca envasar)"], horizontal=True)
    buscar = st.text_input("Buscar producto", placeholder="ej: harina tostada")
    tipo = "madre" if modo.startswith("Producto") else "formato"
    sub = cfg[cfg["Tipo"] == tipo].copy()
    if buscar.strip():
        sub = sub[sub["Producto"].str.contains(buscar.strip(), case=False, na=False)].head(150)
    else:
        sub = sub[(sub[["Dias_cobertura", "Dia_semana", "Min_unidades"]].astype(str).apply(lambda s: s.str.strip() != "").any(axis=1)) if tipo == "madre"
                  else (sub[["Mantener_cant", "Nunca_envasar"]].astype(str).apply(lambda s: s.str.strip() != "").any(axis=1))]
        st.caption("Mostrando solo los ya configurados. Escribe arriba para buscar y configurar otros.")
    if tipo == "madre":
        v = sub[["Producto", "Dias_cobertura", "Dia_semana", "Min_unidades"]].copy()
        v["Dias_cobertura"] = pd.to_numeric(v["Dias_cobertura"], errors="coerce")
        v["Min_unidades"] = pd.to_numeric(v["Min_unidades"], errors="coerce")
        cc = {"Dias_cobertura": st.column_config.NumberColumn("Envasar para (días)", min_value=0, help="Vacío = automático según rotación"),
              "Dia_semana": st.column_config.SelectboxColumn("Solo este día", options=[""] + pc.DIAS, help="Vacío = cualquier día"),
              "Min_unidades": st.column_config.NumberColumn("Mínimo por tanda (unid.)", min_value=0)}
    else:
        v = sub[["Producto", "Mantener_cant", "Nunca_envasar"]].copy()
        v["Mantener_cant"] = pd.to_numeric(v["Mantener_cant"], errors="coerce")
        v["Nunca_envasar"] = v["Nunca_envasar"].map(pc._bool)
        cc = {"Mantener_cant": st.column_config.NumberColumn("Siempre mantener (unid.)", min_value=0, help="Cantidad manual 'por si acaso'"),
              "Nunca_envasar": st.column_config.CheckboxColumn("Nunca envasar")}
    ed = st.data_editor(v, hide_index=True, use_container_width=True, disabled=["Producto"], column_config=cc, key=f"ed_cfg_{tipo}")
    if st.button("💾 Guardar cambios", type="primary", key=f"sv_{tipo}"):
        for _, r in ed.iterrows():
            m = (cfg["Tipo"] == tipo) & (cfg["Producto"] == r["Producto"])
            for col in ed.columns[1:]:
                val = r[col]
                cfg.loc[m, col] = "TRUE" if (col == "Nunca_envasar" and bool(val)) else ("" if (pd.isna(val) or val is False) else val)
        guardar(S_CFG, cfg, pc.COLS_CFG)
        st.success("Configuración guardada.")


# ===================== 🥣 Mix (armar un mix con lotes, descontar stock/abiertos y enviar a Lista de Precios) =====================
def _norm_base(nombre):
    return cc.norm(cc.split_producto(nombre)[0])


def _plata_a_num(x):
    """'$20.000,00' -> 20000.0 (también acepta números y '2000,5')."""
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace("$", "").replace(" ", "").strip()
    if s == "":
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


@st.cache_data(ttl=120, show_spinner=False)
def _cfg_precios():
    """Las 6 tablas de ⚙️ Configuración que usa el cálculo de precios (las mismas que la Calculadora)."""
    return {k: pcore.tabla_config(_leer_valores(h), cols) for k, (h, cols) in pcore.CFG_HOJAS.items()}


def _factores_sub():
    """nombre de cualquier subproducto (incluye Granel) -> kg por unidad, desde la hoja productos."""
    prd = cargar_productos()
    out = {}
    for _, r in prd.iterrows():
        for i in range(1, 7):
            n, f = r.get(f"SUB{i}"), r.get(f"SUB{i}_Factor")
            if pd.notna(n) and str(n).strip():
                out.setdefault(str(n).strip(), pc._num(f, 1.0) or 1.0)
    return out


def _lotes_de(base_norm, detalle, fsub):
    """Lotes recibidos que traen ese ingrediente, con su costo neto por kg. [(etiqueta, lote, costo_kg)]"""
    out, vistos = [], set()
    for _, r in detalle.sort_values("fecha_llegada", ascending=False, kind="stable").iterrows():
        if _norm_base(r["Productos"]) != base_norm:
            continue
        lote = str(r["lote"]).strip()
        if not lote or lote in vistos:
            continue
        f = fsub.get(str(r["Productos"]).strip(), 1.0) or 1.0
        ckg = _plata_a_num(r["Costo Factor"]) / f
        if ckg <= 0:
            continue
        vistos.add(lote)
        etiqueta = lote
        out.append((etiqueta, lote, ckg))
    return out


def _disponibles(madres, parc, stock, madre_kg):
    """{(origen, madre): kg disponibles}"""
    d = {}
    for m in madres:
        d[("Abierto", m)] = parc.get(m, 0.0)
        d[("Stock", m)] = stock.get(m, 0.0) * (madre_kg.get(m) or 1.0)
    return d


def _historial_mix(fresco=True):
    return leer(S_MIX, COLS_MIX, fresco)


def _respaldo_y_guardar(nombre, df, cols):
    ant = leer(nombre)
    if len(ant) > 0:
        guardar(f"_backup_{nombre}", ant)
    guardar(nombre, df, cols)


def _aplicar_descuentos(desc, signo=-1):
    """signo -1 descuenta, +1 devuelve. desc = {'parciales': {madre: kg}, 'stock': {madre: kg}}"""
    _, madre_kg = mapa()
    parc = parciales_dict()
    for m, kg in desc.get("parciales", {}).items():
        set_parcial(m, max(0.0, parc.get(m, 0.0) + signo * kg))
    if desc.get("stock"):
        stk = leer(S_STK, ["Producto", "Disponible", "Fecha"])
        for m, kg in desc["stock"].items():
            f = madre_kg.get(m) or 1.0
            hit = stk["Producto"] == m
            if hit.any():
                i = stk[hit].index[0]
                stk.loc[i, "Disponible"] = round(max(0.0, pc._num(stk.loc[i, "Disponible"]) + signo * kg / f), 4)
        guardar(S_STK, stk, ["Producto", "Disponible", "Fecha"])


def _precio_mix(fila_prd_nombre, lote, kg, costo_kg):
    """Mismo cálculo que la Calculadora de Precios (precios_core). Devuelve la tabla de precios por subproducto."""
    cfg = _cfg_precios()
    bdb = cfg["bdb_full_df"]
    hit = bdb[bdb["PRODUCTO"].astype(str).str.strip() == fila_prd_nombre]
    mf = pcore.safe_float(hit.iloc[0].get("SUB1_Factor", 1.0)) if len(hit) else 1.0
    mf = mf if mf > 0 else 1.0
    rec = pd.DataFrame([{"N°": 1, "Producto": fila_prd_nombre, "Serie/Lote": lote,
                         "Costo Neto Unitario": costo_kg * mf, "Cantidad": kg / mf}])
    return pcore.calcular_precios_venta(rec, bdb, cfg["backend_df"], cfg["insumos_df"], cfg["modmoi_df"],
                                        cfg["margenes_df"], cfg["gastos_venta_df"])


def _enviar_mix(r):
    """Calcula el precio y registra el lote en historial_precios / historial_detalle (lo que lee Lista de Precios)."""
    df = _precio_mix(r["Producto_precio"], r["Lote"], pc._num(r["Kg"]), pc._num(r["Costo_kg"]))
    hist = leer("historial_precios", pcore.HIST_COLS)
    det = leer("historial_detalle", pcore.DET_ALL)
    f = datetime.strptime(r["Fecha"], "%Y-%m-%d").date()
    hist, det, lote, n, existia = pcore.armar_historial(df, f, HOY, hist, det, fusionar=True)
    _respaldo_y_guardar("historial_precios", hist, pcore.HIST_COLS)
    _respaldo_y_guardar("historial_detalle", det, pcore.DET_ALL)
    return lote, n


def _set_estado_mix(id_, **campos):
    h = _historial_mix()
    i = h[h["ID"] == id_].index
    if len(i) == 0:
        raise RuntimeError("no encontré el mix en el historial")
    for k, v in campos.items():
        h.loc[i[0], k] = v
    guardar(S_MIX, h, COLS_MIX)


def vista_mix():
    st.markdown("<style>[data-testid='stVerticalBlockBorderWrapper']{padding:0.35rem 0.7rem} "
                "div[data-testid='stVerticalBlock']{gap:0.35rem}</style>", unsafe_allow_html=True)
    st.markdown("##### 🥣 Armar un mix")
    st.caption("Elige el mix y los kg, asigna de qué lote y de dónde sale cada ingrediente (abiertos o stock). "
               "Escribe los kg a producir: la app calcula cuánto lleva de cada ingrediente y de dónde sale. Al registrar se descuenta del stock y de los abiertos; luego lo envías a Lista de Precios para sacar la etiqueta.")
    msg = st.session_state.pop("mix_msg", None)
    if msg:
        (st.success if msg.startswith("✅") else st.error)(msg)

    rec = leer(cc.SH_RECETAS, cc.COLS_RECETAS, fresco=False)
    rec["Porcentaje"] = pd.to_numeric(rec["Porcentaje"].astype(str).str.replace(",", "."), errors="coerce").fillna(0.0)
    rec = rec[rec["Porcentaje"] > 0]
    if rec.empty:
        st.info("Aún no hay recetas. Defínelas en el módulo ⚙️ Configuración → Procesados.")
    else:
        mixes = sorted(rec["Producto"].unique())
        c1, c2, _ = st.columns([3, 1.6, 3.4])
        mix = c1.selectbox("Mix", mixes, index=None, placeholder="Elige el mix a preparar…", key="mix_sel")
        kg_tot = c2.number_input("Kg a producir", min_value=0.0, value=0.0, step=1.0, key="mix_kg")
        fecha = HOY                      # el mix siempre se registra con la fecha de hoy
        if mix and kg_tot > 0:
            _armar_mix(mix, kg_tot, fecha, rec[rec["Producto"] == mix])

    st.markdown("##### 📜 Mix registrados")
    h = _historial_mix(fresco=False)
    h = h[h["Estado"].isin(["armado", "enviado", "anulado"])].tail(15).iloc[::-1]
    if h.empty:
        st.caption("Aún no hay mix registrados.")
    for _, r in h.iterrows():
        icono = {"armado": "🟡", "enviado": "✅", "anulado": "⚪"}[r["Estado"]]
        with st.container(border=True):
            a, b, c = st.columns([5, 2.2, 2.2], vertical_alignment="center")
            a.markdown(f"{icono} **{r['Mix']}** · lote **{r['Lote']}** · {pc.fmt(pc._num(r['Kg']))} kg"
                       + (f" · ${pc._num(r['Costo_kg']):,.0f}/kg".replace(",", ".") if ES_ADMIN else "")
                       + f"  \n<span style='font-size:0.8rem;opacity:.7'>"
                       f"{r['Fecha']} {r['Hora']} · {r['Estado']}{(' ' + r['Enviado']) if r['Enviado'] else ''}</span>", unsafe_allow_html=True)
            if r["Estado"] == "armado":
                if b.button("📤 Enviar a Lista de Precios", key=f"mix_env_{r['ID']}", use_container_width=True, type="primary"):
                    try:
                        lote, n = _enviar_mix(r)
                        _set_estado_mix(r["ID"], Estado="enviado", Enviado=datetime.now(TZ).strftime("%Y-%m-%d %H:%M"))
                        st.session_state["mix_msg"] = f"✅ Lote {lote} enviado a Lista de Precios ({n} producto(s) con precio)."
                    except Exception as e:
                        st.session_state["mix_msg"] = f"❌ No se pudo enviar: {e}"
                    st.rerun()
                if c.button("↩ Anular y devolver", key=f"mix_un_{r['ID']}", use_container_width=True,
                            help="Devuelve los kg al stock y a los abiertos."):
                    try:
                        _aplicar_descuentos(json.loads(r["Descuentos"] or "{}"), +1)
                        _set_estado_mix(r["ID"], Estado="anulado")
                        st.session_state["mix_msg"] = f"✅ Mix {r['Lote']} anulado: se devolvieron los kg al stock y a los abiertos."
                    except Exception as e:
                        st.session_state["mix_msg"] = f"❌ No se pudo anular: {e}"
                    st.rerun()


def _circulo(pct):
    """Círculo de progreso pequeño: rojo (0 %) -> verde (100 %)."""
    hue = int(120 * min(1.0, pct))
    p = round(pct * 100)
    return (f"<div style='width:52px;height:52px;border-radius:50%;background:conic-gradient(hsl({hue},70%,45%) {p * 3.6}deg,#e9ecef 0);"
            f"display:flex;align-items:center;justify-content:center'><div style='width:38px;height:38px;border-radius:50%;background:#fff;"
            f"display:flex;align-items:center;justify-content:center;font-size:0.8rem;font-weight:700;color:hsl({hue},70%,35%)'>{p}%</div></div>")


def _lote_mix(fecha):
    """Lote de La Trilla: DD + LT + último dígito del año + MM  ->  11/12/2026 = 11LT612."""
    return f"{fecha:%d}LT{fecha.year % 10}{fecha:%m}"


def _armar_mix(mix, kg_tot, fecha, rec_mix):
    env2madre, madre_kg = mapa()
    parc = parciales_dict(fresco=False)
    stock = stock_mp_dict()
    fsub = _factores_sub()
    detalle = leer("historial_detalle", ["lote", "fecha_llegada", "Productos", "Costo Factor"], fresco=False)
    todas = sorted(set(madre_kg) | set(stock) | set(parc))
    consumo, lotes_uso, problemas, n_ok, req_total, ok_total = [], [], [], 0, 0.0, 0.0
    ings = list(rec_mix.itertuples())
    rest = {}                      # kg aún disponibles por (origen, producto), compartido entre ingredientes

    st.markdown(f"**{mix}** · {pc.fmt(kg_tot)} kg")

    W = [0.55, 0.9, 3.3, 1.45, 5.3]            # Varios | Kg | Ingrediente | Lote | Sale de
    with st.container(border=True):
        h = st.columns(W)
        for c, txt in zip(h, ["Varios", "Kg", "Ingrediente", "Lote", "Sale de (automático)"]):
            c.caption(f"**{txt}**")
        for ri in ings:
            ing, pct = ri.Ingrediente, float(ri.Porcentaje)
            req = round(kg_tot * pct / 100, 3)
            req_total += req
            bn = cc.norm(ing)
            madres = [m for m in todas if _norm_base(m) == bn]
            lotes = _lotes_de(bn, detalle, fsub)
            lote_lbl = {e: (l, c) for e, l, c in lotes}
            etiquetas = [e for e, _, _ in lotes]
            f = st.columns(W, vertical_alignment="center")
            if not madres or not lotes:
                f[2].markdown(f"🔴 **{ing}**")
                f[1].markdown(f"**{pc.fmt(req)}**")
                msg = "no existe en productos/stock" if not madres else "sin lote recepcionado"
                f[4].markdown(f"<span style='color:#c0392b;font-size:0.85rem'>⚠️ {msg} — avisa al administrador</span>", unsafe_allow_html=True)
                problemas.append(f"{ing}: {msg}")
                continue

            # ---- de dónde sale (automático): primero abiertos, después stock ----
            for k, v in _disponibles(madres, parc, stock, madre_kg).items():
                rest.setdefault(k, v)
            # orden: abiertos → stock de materia prima → stock a granel
            origenes = sorted((k for k in rest if k[1] in madres), key=lambda k: (k[0] != "Abierto", "granel" in k[1].lower(), k[1]))
            falta, partes = req, []
            for k in origenes:
                q = round(min(falta, max(0.0, rest[k])), 3)
                if q > 1e-6:
                    rest[k] -= q
                    falta -= q
                    consumo.append({"ingrediente": ing, "origen": k[0], "madre": k[1], "kg": q})
                    partes.append(f"{'📦' if k[0] == 'Abierto' else '🏬'} {pc.fmt(q)} kg "
                                  + ("abierto" if k[0] == "Abierto" else ("stock granel" if "granel" in k[1].lower() else "stock")))
            falta = round(falta, 3)

            # ---- lote (para costos): uno solo, o varios con kg manual ----
            base = f"mix_{mix}_{ing}_{kg_tot}"
            multi = f[0].checkbox("Varios", key=f"{base}_multi", label_visibility="collapsed", help="Marca si usas más de un lote de este ingrediente")
            asignado = req
            if not multi:
                l_sel = f[3].selectbox("Lote", etiquetas, key=f"{base}_l0", label_visibility="collapsed")
                lotes_uso.append({"ingrediente": ing, "lote": lote_lbl[l_sel][0], "kg": req, "costo_kg": float(lote_lbl[l_sel][1])})
            else:
                f[3].caption("↓ por lote")
                nl = st.session_state.setdefault(f"{base}_n", 2)
                asignado = 0.0
                for j in range(nl):
                    g = st.columns(W, vertical_alignment="center")
                    g[2].caption(f"↳ lote {j + 1}")
                    kg = g[1].number_input(f"Kg lote {j + 1}", min_value=0.0, value=float(req) if j == 0 else 0.0, step=0.5,
                                           format="%.2f", key=f"{base}_k{j}", label_visibility="collapsed")
                    l_sel = g[3].selectbox(f"Lote {j + 1}", etiquetas, index=min(j, len(etiquetas) - 1), key=f"{base}_l{j}",
                                           label_visibility="collapsed")
                    asignado += kg
                    if kg > 0:
                        lotes_uso.append({"ingrediente": ing, "lote": lote_lbl[l_sel][0], "kg": float(kg), "costo_kg": float(lote_lbl[l_sel][1])})
                    if j == nl - 1:
                        if g[4].button("➕ lote", key=f"{base}_add"):
                            st.session_state[f"{base}_n"] = nl + 1
                            st.rerun()
                        if nl > 2 and g[0].button("➖", key=f"{base}_del"):
                            st.session_state[f"{base}_n"] = nl - 1
                            st.rerun()
                asignado = round(asignado, 3)

            # ---- estado de la fila ----
            lote_ok = abs(asignado - req) <= 0.01
            if falta > 0.01:
                icono = "🔴"
                partes.append(f"<b style='color:#c0392b'>faltan {pc.fmt(falta)} kg</b>")
                problemas.append(f"{ing}: no alcanza el stock (faltan {pc.fmt(falta)} kg)")
            elif not lote_ok:
                icono = "🔴" if asignado < req else "🟠"
                partes.append(f"<b style='color:#c0392b'>lotes {'faltan' if asignado < req else 'sobran'} {pc.fmt(abs(req - asignado))} kg</b>")
                problemas.append(f"{ing}: los kg por lote no suman {pc.fmt(req)} kg")
            else:
                icono = "✅"
                n_ok += 1
            f[2].markdown(f"{icono} **{ing}**")
            f[1].markdown(f"**{pc.fmt(req)}**")
            f[4].markdown(f"<span style='font-size:0.85rem'>{'  ·  '.join(partes) if partes else '—'}</span>", unsafe_allow_html=True)
            ok_total += max(0.0, min(req - falta, asignado))

    pct = (ok_total / req_total) if req_total > 0 else 0.0
    completo = (n_ok == len(ings)) and not problemas
    pct = 1.0 if completo else min(pct, 0.95)
    lote_mix = _lote_mix(fecha)
    prod_precio, costo_kg = None, 0.0

    if completo:
        bdb = _cfg_precios()["bdb_full_df"]
        opciones = [str(x).strip() for x in bdb["PRODUCTO"].dropna()] if "PRODUCTO" in bdb.columns else []
        sug = [o for o in opciones if _norm_base(o) == cc.norm(mix)] or [o for o in opciones if cc.norm(mix) in cc.norm(o)]
        if ES_ADMIN:
            prod_precio = st.selectbox("Producto en la hoja «productos» (para calcular el precio)", sug + [o for o in opciones if o not in sug],
                                       key=f"mix_prd_{mix}")
        else:
            prod_precio = sug[0] if sug else None
        costo_total = sum(l["kg"] * l["costo_kg"] for l in lotes_uso)
        costo_kg = costo_total / kg_tot
        if ES_ADMIN and prod_precio:                              # costos y precios: solo administrador
            st.markdown(f"##### 💰 Costo del mix: **${costo_kg:,.0f}/kg**  ·  ${costo_total:,.0f} en materias primas".replace(",", "."))
            try:
                df = _precio_mix(prod_precio, lote_mix, kg_tot, costo_kg)
                st.dataframe(df[["Subproducto", "Costo Factor", "Insumos + MOD y MOI", "Costo Neto Total", "Margen Configurado",
                                 "Margen Real", "Redondeo", "Precio KG"]], hide_index=True, use_container_width=True)
                if (df["Subproducto"] == "No encontrado").any():
                    st.warning("Ese producto no está en la hoja productos con ese nombre exacto.")
            except Exception as e:
                st.error(f"No pude calcular el precio: {e}")
                return
        if not prod_precio:
            st.error("Este mix no está en la hoja de productos. Avisa al administrador para poder registrarlo.")

    # ---- círculo de progreso + mix y lote + botón ----
    cc1, cc2, cc3 = st.columns([0.9, 3.4, 4.4], vertical_alignment="center")
    cc1.markdown(_circulo(pct), unsafe_allow_html=True)
    cc2.markdown(f"**{mix}**  \n<span style='font-size:0.85rem'>Lote: <b>{lote_mix}</b> · {pc.fmt(kg_tot)} kg</span>", unsafe_allow_html=True)
    registrar = cc3.button(f"✅ Registrar y Enviar a Lista de Precios ({lote_mix})", type="primary",
                           disabled=not (completo and prod_precio), key="mix_registrar", use_container_width=True,
                           help="Descuenta del stock y de los abiertos y envía el lote a Lista de Precios. Se activa al llegar al 100 %.")
    if not completo and problemas:
        st.caption("Falta resolver: " + " · ".join(problemas))
    if not registrar:
        return

    ya = _historial_mix()
    desc = {"parciales": {}, "stock": {}}
    for l in consumo:
        k = "parciales" if l["origen"] == "Abierto" else "stock"
        desc[k][l["madre"]] = round(desc[k].get(l["madre"], 0.0) + l["kg"], 4)
    reg = {"ID": datetime.now(TZ).strftime("%Y%m%d%H%M%S"), "Fecha": fecha.isoformat(), "Hora": datetime.now(TZ).strftime("%H:%M"),
           "Mix": mix, "Producto_precio": prod_precio, "Lote": lote_mix, "Kg": round(kg_tot, 3), "Costo_kg": round(costo_kg, 2),
           "Detalle": json.dumps({"consumo": consumo, "lotes": lotes_uso}, ensure_ascii=False),
           "Descuentos": json.dumps(desc), "Estado": "armado", "Enviado": ""}
    try:
        guardar(S_MIX, pd.concat([ya, pd.DataFrame([reg])], ignore_index=True)[COLS_MIX], COLS_MIX)
    except Exception as e:
        st.error(f"❌ No se pudo registrar el mix (no se descontó nada): {e}")
        return
    try:
        _aplicar_descuentos(desc, -1)
    except Exception as e:
        st.session_state["mix_msg"] = (f"❌ El mix {mix} quedó registrado pero falló el descuento de stock/abiertos ({e}). "
                                      "Usa «Anular y devolver» en la lista de abajo y vuelve a registrarlo.")
        st.rerun()
    try:
        lote_env, n_env = _enviar_mix(reg)
        _set_estado_mix(reg["ID"], Estado="enviado", Enviado=datetime.now(TZ).strftime("%Y-%m-%d %H:%M"))
        st.session_state["mix_msg"] = f"✅ Mix {mix} registrado y enviado a Lista de Precios (lote {lote_env}). Ya puedes sacar la etiqueta."
    except Exception as e:
        st.session_state["mix_msg"] = (f"⚠️ Mix {mix} registrado y descontado, pero NO se pudo enviar a Lista de Precios ({e}). "
                                      "Usa «Enviar a Lista de Precios» en la lista de abajo para reintentar.")
    st.rerun()


# ===================== Pantalla =====================
st.title("🏭 Producción / Envasado")
VISTAS = {"📋 Plan del día": vista_plan, "📦 Abiertos": vista_parciales, "🥣 Mix": vista_mix}
if ES_ADMIN:
    VISTAS.update({"🔐 Administración": vista_admin, "⚙️ Configuración": vista_config})
# Solo se ejecuta la vista elegida (con pestañas se ejecutaban todas en cada clic y se agotaba el límite de Google).
elegida = st.segmented_control("Sección", list(VISTAS), default="📋 Plan del día", key="prod_vista", label_visibility="collapsed")
if elegida not in VISTAS:
    elegida = "📋 Plan del día"
try:
    VISTAS[elegida]()
except APIError:
    st.error("⏳ Google Sheets está ocupado en este momento (límite de uso). Espera 1 minuto y vuelve a intentar. "
             "No se perdió ni se modificó nada.")
if not ES_ADMIN:
    st.caption("Administración y configuración: activa el Modo Administrador en la barra lateral.")

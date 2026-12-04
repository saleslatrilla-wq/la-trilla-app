# Módulo 2 · Producción / Envasado (plan diario)
# Se ejecuta con exec() desde La_Trilla_app.py. Requiere produccion_core.py en la misma carpeta.
import json
from datetime import datetime
from zoneinfo import ZoneInfo
import pandas as pd
import streamlit as st
import produccion_core as pc

spreadsheet = st.session_state.google_spreadsheet
ES_ADMIN = bool(st.session_state.get("admin_mode", False))
TZ = ZoneInfo("America/Santiago")
HOY = datetime.now(TZ).date()
S_PLAN, S_PARC, S_CFG, S_STK, S_SINMP = "produccion_plan", "produccion_parciales", "produccion_config", "produccion_stock_mp", "produccion_sin_mp"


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
    snap = stock_df[stock_df["Producto"].isin(madre_kg)][["Producto", "Cantidad Disponible"]].copy()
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


# ===================== Pantalla =====================
st.title("🏭 Producción / Envasado")
VISTAS = {"📋 Plan del día": vista_plan, "📦 Abiertos": vista_parciales}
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

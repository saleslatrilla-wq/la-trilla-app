"""Lógica pura (sin Streamlit) del plan diario de envasado.
Se importa desde Produccion_app.py, igual que compras_core.py."""
import json, math, re
import pandas as pd

DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
COLS_CFG = ["Tipo", "Producto", "Valor", "Dias_cobertura", "Dia_semana", "Min_unidades", "Mantener_cant", "Nunca_envasar"]
COLS_PLAN = ["Fecha", "Orden", "Prioridad", "Madre", "Items", "Kg_envase", "Stock_kg", "Origen", "Nota",
             "Estado", "Hora", "Parcial_antes", "Parcial_despues", "Resumen"]
COLS_PARC = ["Madre", "Kg", "Nota", "Actualizado"]

MERMA_KG = 0.25   # restos menores a esto no se registran como parcial

PARAMS = {  # valor por defecto de los parámetros editables
    "umbral_dias": 3,            # bajo estos días de cobertura entra al plan
    "dias_alta": 14, "dias_media": 10, "dias_baja": 5,   # cobertura objetivo según rotación
    "cap_prod_semana": 14, "cap_unid_semana": 420,        # capacidad Lun-Vie
    "cap_prod_sabado": 8, "cap_unid_sabado": 190,         # capacidad sábado
    "min_unidades": 5, "min_kg": 1,                       # mínimo por tanda
    "esporadico_unid": 3,        # formato con menos de N unidades vendidas en la ventana = esporádico
    "medio_envase": 0.5,         # si falta >= 50% del envase se propone completo
}


def _num(x, d=0.0):
    try:
        if x is None or (isinstance(x, str) and x.strip() == ""):
            return d
        v = float(str(x).replace(",", ".")) if isinstance(x, str) else float(x)
        return d if math.isnan(v) else v
    except Exception:
        return d


def _bool(x):
    return str(x).strip().lower() in ("true", "1", "sí", "si", "x", "yes")


def fmt(x):
    x = round(float(x), 2)
    return str(int(x)) if x == int(x) else f"{x:g}".replace(".", ",")


def envase_nombre(madre):
    m = str(madre).lower()
    for k in ("caja", "saco", "bolsa", "bidon", "bidón", "balde", "tambor"):
        if k in m:
            return "bidón" if k.startswith("bid") else k
    return "envase"


# ---------------------------------------------------------------- lectura de reportes
def leer_stock(f):
    d = pd.read_excel(f, header=5)
    d["Producto"] = d["Producto"].astype(str).str.strip()
    return d


def leer_ventas(f):
    d = pd.read_excel(f)
    d = d[d["Tipo Movimiento"] == "venta"].copy()
    d["Cantidad"] = pd.to_numeric(d["Cantidad"], errors="coerce").fillna(0)
    return d


# ---------------------------------------------------------------- hoja productos
def mapa_productos(prd):
    """env -> (madre, kg por unidad) ; madre -> kg del envase."""
    env2madre, madre_kg = {}, {}
    for _, r in prd.iterrows():
        if pd.isna(r.get("SUB1")):
            continue
        madre = str(r["SUB1"]).strip()
        madre_kg[madre] = _num(r.get("SUB1_Factor"), 0) or None
        for i in range(2, 7):
            n, f = r.get(f"SUB{i}"), r.get(f"SUB{i}_Factor")
            if pd.notna(n) and pd.notna(f) and _num(f) > 0:
                n = str(n).strip()
                if "granel" in n.lower():
                    continue
                env2madre.setdefault(n, (madre, _num(f)))
    return env2madre, madre_kg


# ---------------------------------------------------------------- configuración
def leer_config(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=COLS_CFG)
    for c in COLS_CFG:
        if c not in df.columns:
            df[c] = ""
    return df[COLS_CFG].copy()


def sincronizar_config(cfg, env2madre, madre_kg):
    """Agrega filas para productos nuevos y parámetros faltantes. Conserva lo ya configurado."""
    cfg = leer_config(cfg)
    have = set(zip(cfg["Tipo"], cfg["Producto"]))
    nuevos = []
    for k, v in PARAMS.items():
        if ("param", k) not in have:
            nuevos.append({"Tipo": "param", "Producto": k, "Valor": v})
    for m in sorted(madre_kg):
        if ("madre", m) not in have:
            nuevos.append({"Tipo": "madre", "Producto": m})
    for e in sorted(env2madre):
        if ("formato", e) not in have:
            nuevos.append({"Tipo": "formato", "Producto": e})
    if nuevos:
        cfg = pd.concat([cfg, pd.DataFrame(nuevos)], ignore_index=True)[COLS_CFG].fillna("")
    return cfg, len(nuevos)


def params_de(cfg):
    p = dict(PARAMS)
    if cfg is not None and not cfg.empty:
        for _, r in cfg[cfg["Tipo"] == "param"].iterrows():
            if str(r["Producto"]) in p and str(r["Valor"]).strip() != "":
                p[str(r["Producto"])] = _num(r["Valor"], p[str(r["Producto"])])
    return p


# ---------------------------------------------------------------- material (cajas / sacos / parciales)
def material(madre, kgm, kg_uso, p, stock_kg):
    """Cuánto se usa de un envase abierto (p kg) y cuántos nuevos se abren.
    Devuelve (texto, n_nuevos, parcial_despues, falta_kg)."""
    e = envase_nombre(madre)
    eps = 1e-6
    if kg_uso <= p + eps:
        pa = max(0.0, p - kg_uso)
        pa = 0.0 if pa < MERMA_KG else pa
        ab = "abierta" if e in ("caja", "bolsa") else "abierto"
        return f"Usar {e} {ab} ({fmt(kg_uso)} kg de los {fmt(p)} kg)", 0, pa, 0.0
    rem = kg_uso - p
    n = math.ceil(rem / kgm - eps)
    pa = max(0.0, p + n * kgm - kg_uso)
    if pa < MERMA_KG:
        pa = 0.0                      # un resto tan pequeño no se guarda como parcial
    falta = max(0.0, n * kgm - stock_kg)
    partes = []
    if p > eps:
        partes.append(f"{e} {'abierta' if e in ('caja', 'bolsa') else 'abierto'} ({fmt(p)} kg)")
    partes.append(f"abrir {n} {e}{'s' if n > 1 else ''} nuev{'a' if e in ('caja','bolsa') else 'o'}{'s' if n > 1 else ''}")
    t = " + ".join(partes)
    t += " · completa" if pa < eps and n >= 1 and p <= eps else (f" · queda {'abierta' if e in ('caja', 'bolsa') else 'abierto'} con {fmt(pa)} kg" if pa > eps else "")
    return t[0].upper() + t[1:], n, pa, falta


def _rellenar(esc, f, meta):
    """Suma unidades del formato más grande que quepa hasta acercarse a 'meta' kg."""
    while True:
        resto = meta - sum(esc[e] * f[e] for e in esc)
        cab = [e for e in esc if f[e] <= resto + 1e-6]
        if not cab:
            return esc
        esc[max(cab, key=lambda e: f[e])] += 1


def _equilibrar(K, sib, minimos):
    """Reparte K kg entre los formatos del mismo producto madre para que todos terminen con los mismos días de cobertura.
    sib: [{env,f,v,s}] (v = venta diaria en unidades, s = stock en unidades)."""
    def kg(T):
        return sum(x["f"] * max(0.0, T * x["v"] - x["s"]) for x in sib)
    lo, hi = 0.0, 1000.0
    for _ in range(60):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if kg(mid) <= K else (lo, mid)
    T = lo
    esc = {x["env"]: int(max(0.0, T * x["v"] - x["s"])) for x in sib}
    for x in sib:                                   # quita tandas demasiado chicas
        if 0 < esc[x["env"]] < minimos.get(x["env"], 1):
            esc[x["env"]] = 0
    esc = {e: u for e, u in esc.items() if u > 0}
    if not esc:
        return None
    info = {x["env"]: x for x in sib}
    while True:                                     # rellena el resto con el formato que quede con menos cobertura
        resto = K - sum(esc[e] * info[e]["f"] for e in esc)
        cab = [e for e in esc if info[e]["f"] <= resto + 1e-6]
        if not cab:
            return esc
        e = min(cab, key=lambda e: (info[e]["s"] + esc[e]) / info[e]["v"])
        esc[e] += 1


def _ajustar_a_envase(units, f, kgm, p, stock_kg, medio):
    """units: {env: unidades}; f: {env: kg/unidad}. Escala para no sobrepasar la materia prima
    y propone envase completo cuando falta >= medio envase."""
    kg = sum(units[e] * f[e] for e in units)
    disp = stock_kg + p
    if kg <= 0:
        return units
    if kg > disp:
        k = disp / kg
        units = {e: math.floor(u * k) for e, u in units.items()}
        units = {e: u for e, u in units.items() if u > 0}
        return _rellenar(units, f, disp) if units else units
    rem = kg - p
    if rem > 0:
        full = math.floor(rem / kgm)
        r = rem - full * kgm
        if r > 1e-6 and r >= medio * kgm and stock_kg >= (full + 1) * kgm:
            k = (p + (full + 1) * kgm) / kg
            esc = {e: max(u, round(u * k)) for e, u in units.items()}
            while sum(esc[e] * f[e] for e in esc) > disp + 1e-6:
                m = max(esc, key=lambda e: esc[e] * f[e])
                esc[m] -= 1
            return _rellenar(esc, f, p + (full + 1) * kgm)
    return units


# ---------------------------------------------------------------- generación del plan
def generar_plan(stock_df, ventas_df, prd, cfg, parciales, fecha, manuales=None, hechos_madres=()):
    """Devuelve (filas_plan, sin_mp, resumen). fecha: datetime.date."""
    P = params_de(cfg)
    env2madre, madre_kg = mapa_productos(prd)
    stock = dict(zip(stock_df["Producto"], pd.to_numeric(stock_df["Cantidad Disponible"], errors="coerce").fillna(0)))
    dias = max(1, ventas_df["Fecha Venta"].nunique())
    vend = ventas_df.groupby("Producto / Servicio + Variante")["Cantidad"].sum()
    vd = (vend / dias).to_dict()

    cm, cf = {}, {}
    if cfg is not None and not cfg.empty:
        for _, r in cfg[cfg["Tipo"] == "madre"].iterrows():
            cm[str(r["Producto"])] = r
        for _, r in cfg[cfg["Tipo"] == "formato"].iterrows():
            cf[str(r["Producto"])] = r

    vv = pd.Series({k: v for k, v in vd.items() if k in env2madre and v > 0})
    p80, p40 = (vv.quantile(.8), vv.quantile(.4)) if len(vv) else (0, 0)
    dow = fecha.weekday()
    sabado = dow == 5
    cap_prod = P["cap_prod_sabado"] if sabado else P["cap_prod_semana"]
    cap_unid = P["cap_unid_sabado"] if sabado else P["cap_unid_semana"]

    # unidades vendidas por madre (para detectar formatos esporádicos)
    por_madre = {}
    for e, (m, f) in env2madre.items():
        por_madre.setdefault(m, []).append(e)

    cand = {}   # madre -> lista de dicts
    for e, (m, f) in env2madre.items():
        fc = cf.get(e)
        if fc is not None and _bool(fc["Nunca_envasar"]):
            continue
        mc = cm.get(m)
        dsem = str(mc["Dia_semana"]).strip() if mc is not None else ""
        if dsem and dsem in DIAS and DIAS.index(dsem) != dow:
            continue                                   # producto que se envasa otro día
        dias_obj = _num(mc["Dias_cobertura"]) if mc is not None else 0
        s = stock.get(e, 0)
        v = vd.get(e, 0)
        mant = _num(fc["Mantener_cant"]) if fc is not None else 0
        falta, motivo = 0, ""
        if mant > 0 and s < mant:                      # cantidad manual "por si acaso"
            falta, motivo = math.ceil(mant - s), "MANTENER"
        elif v > 0:
            # formato esporádico: casi sin ventas y sus hermanos sí rotan
            u = vend.get(e, 0)
            otros = sum(vend.get(x, 0) for x in por_madre[m] if x != e)
            if u < P["esporadico_unid"] and otros >= 10:
                continue
            umbral = dias_obj if dias_obj > 0 else P["umbral_dias"]
            if s / v >= umbral:
                continue
            obj = dias_obj if dias_obj > 0 else (P["dias_alta"] if v >= p80 else P["dias_media"] if v >= p40 else P["dias_baja"])
            falta = max(0, math.ceil(obj * v - s))
            mn = _num(mc["Min_unidades"]) if mc is not None else 0
            mn = mn or max(P["min_unidades"], math.ceil(P["min_kg"] / f))
            if falta > 0:
                falta = max(falta, mn)
            motivo = "QUIEBRE" if s <= 0 else "BAJO"
        if falta > 0:
            cand.setdefault(m, []).append(dict(env=e, f=f, falta=int(falta), s=s, v=v, motivo=motivo))

    def prioridad_madre(m, g):
        q = any(x["motivo"] == "QUIEBRE" for x in g)
        demanda = sum(x["v"] * x["f"] for x in g)
        return (0 if q else 1, -demanda)

    orden = sorted(cand.items(), key=lambda kv: prioridad_madre(*kv))
    filas, sin_mp, lineas, unid, omitidos = [], [], 0, 0, 0
    # manuales primero
    manuales = manuales or []
    for mo in manuales:
        pass
    for m, g in orden:
        kgm = madre_kg.get(m)
        p = _num(parciales.get(m, 0))
        stock_kg = stock.get(m, 0) * (kgm or 0)
        if not kgm or stock_kg + p <= 1e-9:
            sin_mp.append(dict(Madre=m, Formatos=", ".join(f"{x['falta']}×{x['env'].split(' Env. ')[-1]}" for x in g),
                               Motivo="sin factor en 'productos'" if not kgm else "sin stock de materia prima",
                               Prioridad="QUIEBRE" if any(x["motivo"] == "QUIEBRE" for x in g) else "BAJO"))
            continue
        units = {x["env"]: x["falta"] for x in g}
        f = {x["env"]: x["f"] for x in g}
        units = _ajustar_a_envase(units, f, kgm, p, stock_kg, P["medio_envase"])
        if not units:
            continue
        # equilibrar: repartir los kg entre TODOS los formatos del producto (incluye los que aún no están bajos)
        if all(x["motivo"] != "MANTENER" for x in g):
            sib, mins = [], {}
            mc = cm.get(m)
            for e in por_madre[m]:
                fc = cf.get(e)
                if fc is not None and _bool(fc["Nunca_envasar"]):
                    continue
                v = vd.get(e, 0)
                if v <= 0:
                    continue
                if vend.get(e, 0) < P["esporadico_unid"] and sum(vend.get(x, 0) for x in por_madre[m] if x != e) >= 10:
                    continue
                fe = env2madre[e][1]
                sib.append(dict(env=e, f=fe, v=v, s=stock.get(e, 0)))
                mn = _num(mc["Min_unidades"]) if mc is not None else 0
                mins[e] = mn or max(P["min_unidades"], math.ceil(P["min_kg"] / fe))
            K = sum(u * f[e] for e, u in units.items())
            eq = _equilibrar(K, sib, mins) if len(sib) > 1 else None
            if eq:
                units = eq
                f = {x["env"]: x["f"] for x in sib}
        nl, nu = len(units), sum(units.values())
        if lineas + nl > cap_prod or unid + nu > cap_unid:
            omitidos += 1
            continue
        lineas += nl; unid += nu
        pr = "QUIEBRE" if any(x["motivo"] == "QUIEBRE" for x in g) else ("MANTENER" if all(x["motivo"] == "MANTENER" for x in g) else "BAJO")
        filas.append(dict(Prioridad=pr, Madre=m, Items=json.dumps(units, ensure_ascii=False), Kg_envase=kgm,
                          Stock_kg=stock_kg, Origen="auto", Nota=""))
    resumen = dict(dias_venta=dias, candidatos=len(cand), en_plan=len(filas), lineas=lineas, unidades=unid,
                   omitidos_por_capacidad=omitidos, sin_mp=len(sin_mp), cap_prod=cap_prod, cap_unid=cap_unid)
    return filas, sin_mp, resumen


def fila_manual(prd, stock_df, madre_env_units, parciales, nota=""):
    """Orden manual del administrador: {env: unidades} de un mismo producto madre."""
    env2madre, madre_kg = mapa_productos(prd)
    envs = list(madre_env_units)
    madre = env2madre[envs[0]][0]
    kgm = madre_kg.get(madre) or 0
    stock = dict(zip(stock_df["Producto"], pd.to_numeric(stock_df["Cantidad Disponible"], errors="coerce").fillna(0))) if stock_df is not None else {}
    return dict(Prioridad="URGENTE", Madre=madre, Items=json.dumps(madre_env_units, ensure_ascii=False),
                Kg_envase=kgm, Stock_kg=stock.get(madre, 0) * kgm, Origen="manual", Nota=nota)


def kg_items(items, env2madre):
    return sum(_num(u) * env2madre.get(e, (None, 0))[1] for e, u in items.items())


def formato_corto(e):
    """'Pasas Rubias Env. 250gr' -> '250 gr'"""
    return re.sub(r"(\d)\s*(gr|kg|g|ml|lt|l)\b", r"\1 \2", e.split(" Env. ")[-1].strip(), flags=re.I)


def texto_items(items):
    return " · ".join(f"{int(u)} × {formato_corto(e)}" for e, u in items.items())

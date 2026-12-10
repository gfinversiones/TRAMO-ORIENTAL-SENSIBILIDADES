"""
App Streamlit - PEF Concesión Tramo Oriental (20 años)
Ejecutar:  streamlit run app.py
"""

from dataclasses import asdict, replace
from io import BytesIO

import altair as alt
import pandas as pd
import streamlit as st

from modelo_tramo_oriental import (
    PLAZO_CONCESION, Supuestos, correr, cuadro_credito, sensibilidad, tabla_doble, tarifa_objetivo, tornado,
)

st.set_page_config(page_title="PEF Tramo Oriental", page_icon="🛣️", layout="wide")

BASE = Supuestos()
OCULTOS = {"tarifa_anio1", "utequis_5cat", "cym_factor_anio1"}   # supuestos que no se muestran en la app (quedan fijos en el valor base)
M = 1e6


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

def pct(x, dec=2):
    return "n/d" if x is None else f"{x * 100:,.{dec}f} %".replace(",", "X").replace(".", ",").replace("X", ".")


def millones(x):
    return f"$ {x / M:,.0f} M".replace(",", ".")


def num(x, dec=2):
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def entrada_pct(etiqueta, valor, clave, paso=0.5, ayuda=None, minimo=-100.0, maximo=1000.0):
    """number_input que muestra % y devuelve fracción."""
    if clave not in st.session_state:
        st.session_state[clave] = float(round(valor * 100, 4))
    v = st.number_input(etiqueta, step=paso, key=clave,
                        min_value=minimo, max_value=maximo, format="%.2f", help=ayuda)
    return v / 100


@st.cache_data(show_spinner=False)
def _tornado(sup: dict, variacion: float, metrica: str):
    return tornado(Supuestos(**sup), variacion, metrica)


@st.cache_data(show_spinner=False)
def _sens(sup: dict, parametro: str, valores: tuple, objetivo):
    return sensibilidad(parametro, list(valores), Supuestos(**sup), con_tarifa_objetivo=objetivo)


@st.cache_data(show_spinner=False)
def _doble(sup: dict, pf, vf: tuple, pc, vc: tuple, metrica):
    return tabla_doble(pf, list(vf), pc, list(vc), metrica, Supuestos(**sup))


def reset():
    for k in list(st.session_state.keys()):
        del st.session_state[k]


# ---------------------------------------------------------------------------
# Barra lateral - supuestos
# ---------------------------------------------------------------------------

sb = st.sidebar
sb.title("Supuestos")
sb.caption(f"Concesión: {PLAZO_CONCESION} años (único plazo del PEF). "
           "Todo lo que cambies impacta desde 2027; 2026 queda con los valores del proyecto "
           "(salvo el monto del crédito, que se desembolsa en 2026).")
sb.button("Volver al caso base", on_click=reset, width="stretch")

with sb.expander("Tránsito (UTEQUIS)", expanded=True):
    u7 = st.number_input("UTEQUIS 7 cat base (desde 2027)", value=BASE.utequis_7cat, step=100_000.0,
                         format="%.0f", key="u7")
    u7n = st.number_input("UTEQUIS 7 cat nuevas base (peajes nuevos)", value=float(BASE.utequis_7cat_nuevas),
                          step=10_000.0, format="%.0f", key="u7n")
    sens_ute = entrada_pct("Sensibilidad UTEQUIS (%, 100 % = base)", BASE.sens_utequis, "ute", 1.0, minimo=0.0)
    delta7 = entrada_pct("Delta UTEQUIS 7 categorías (variación %)", BASE.delta_utequis_7cat, "d7", 1.0)

    # UTEQUIS que efectivamente usa el modelo (CONTROL C20 y C21)
    ute7_apl = u7 * sens_ute * (1 + delta7)
    ute7n_apl = u7n * sens_ute * (1 + delta7)

    def _var(apl, base):
        d = apl / base - 1 if base else 0
        return "" if abs(d) < 1e-9 else f" ({'+' if d > 0 else ''}{pct(d)})"

    st.markdown(
        "**UTEQUIS aplicadas desde 2027**  \n"
        f"7 cat: **{num(ute7_apl, 0)}**{_var(ute7_apl, BASE.utequis_7cat)}  \n"
        f"7 cat nuevas: **{num(ute7n_apl, 0)}**{_var(ute7n_apl, BASE.utequis_7cat_nuevas)}"
    )
    st.caption("Son las que afectan la sensibilidad y el delta. Después crecen al ritmo del tránsito.")

    crec = entrada_pct("Crecimiento anual del tránsito (%)", BASE.crecimiento_transito, "crec", 0.25)
    with st.popover("Más supuestos de tránsito"):
        rampa = [entrada_pct(f"Rampa año {a} (%)", BASE.rampa_anios_2a5[a - 2], f"r{a}", 1.0, minimo=0.0)
                 for a in range(2, 6)]
        a0 = st.slider("Año de inicio peajes nuevos", 2, PLAZO_CONCESION, BASE.anio_inicio_peajes_nuevos, key="a0")
        acum = st.checkbox("Peajes nuevos con crecimiento acumulado desde el año 1",
                           value=BASE.peajes_nuevos_acumulan_crecimiento, key="acum",
                           help="El Excel les aplica un solo año de crecimiento al arrancar.")
        otros = entrada_pct("Otros ingresos (% de peajes)", BASE.otros_ingresos_pct, "otros", 0.1, minimo=0.0)

with sb.expander("Tarifas", expanded=True):
    if "tb" not in st.session_state:
        st.session_state["tb"] = BASE.tarifa_base
    tb = st.number_input("Tarifa base desde el año 2 ($)", step=50.0, min_value=0.0, format="%.2f", key="tb",
                         help="Se puede ajustar sola con el botón «Calcular tarifa» de la parte superior.")

with sb.expander("CAPEX"):
    s_obras = entrada_pct("Obras: puesta en valor + obligatorias (variación %)", BASE.sens_obras, "sobras", 1.0)
    s_rep = entrada_pct("Repavimentación (variación %)", BASE.sens_repavimentacion, "srep", 1.0)

with sb.expander("OPEX"):
    s_opex = entrada_pct("OPEX, todos los rubros (variación %)", BASE.sens_opex, "sopex", 1.0)
    s_cym = entrada_pct("Conservación y Mantenimiento (variación %)", BASE.sens_cym, "scym", 1.0)
    s_at = entrada_pct("Atención al Usuario (variación %)", BASE.sens_atencion, "sat", 1.0)
    s_adm = entrada_pct("Administración (variación %)", BASE.sens_administracion, "sadm", 1.0)
    s_exp = entrada_pct("Explotación (variación %)", BASE.sens_explotacion, "sexp", 1.0)

with sb.expander("Impuestos"):
    gan = entrada_pct("Ganancias (%)", BASE.ganancias, "gan", 1.0, minimo=0.0)
    iibb = entrada_pct("Ingresos Brutos (%)", BASE.iibb, "iibb", 0.1, minimo=0.0)
    iva = entrada_pct("IVA (%)", BASE.iva, "iva", 0.5, minimo=0.0)
    dyc = entrada_pct("Débitos y créditos (%)", BASE.debitos_creditos, "dyc", 0.1, minimo=0.0)
    sel = entrada_pct("Sellos (%)", BASE.sellos, "sel", 0.1, minimo=0.0)
    tas = entrada_pct("Tasas municipales (%)", BASE.tasas_municipales, "tas", 0.1, minimo=0.0)
    tope = entrada_pct("Tope deducción intereses en Ganancias (%)", BASE.tope_intereses_ganancias, "tope", 5.0, minimo=0.0)
    var_am = st.selectbox("Amortización impositiva", [1, 2, 3], index=BASE.variante_amortizacion - 1,
                          format_func={1: "Obras en 20 años y repav. en 5", 2: "Todo en 5 años",
                                       3: "Instantánea"}.get, key="vam")

with sb.expander("Crédito", expanded=True):
    monto = st.number_input("Monto del crédito ($ M)", value=BASE.monto_credito / M, step=5_000.0,
                            min_value=0.0, key="monto") * M
    tna = entrada_pct("Tasa TNA (%)", BASE.tasa_credito, "tna", 0.5, minimo=0.0)
    cuotas = st.slider("Plazo del crédito (cuotas anuales)", 1, PLAZO_CONCESION - 1, BASE.cuotas_credito,
                       key="cuotas", help="2026 es año de gracia: la 1ra cuota se paga en 2027; máximo 19 para cancelar en 2045.")
    sistema = st.radio("Sistema", ["frances", "aleman"], horizontal=True, key="sist",
                       format_func={"frances": "Francés", "aleman": "Alemán"}.get)

with sb.expander("Evaluación"):
    td = entrada_pct("Tasa de descuento del VAN (%)", BASE.tasa_descuento, "td", 0.5, minimo=0.0)

s = replace(
    BASE,
    sens_utequis=sens_ute, delta_utequis_7cat=delta7, crecimiento_transito=crec,
    utequis_7cat=u7, utequis_7cat_nuevas=u7n, rampa_anios_2a5=rampa,
    anio_inicio_peajes_nuevos=a0, peajes_nuevos_acumulan_crecimiento=acum, otros_ingresos_pct=otros,
    tarifa_base=tb,
    sens_obras=s_obras, sens_repavimentacion=s_rep,
    sens_opex=s_opex, sens_cym=s_cym, sens_atencion=s_at, sens_administracion=s_adm,
    sens_explotacion=s_exp,
    ganancias=gan, iibb=iibb, iva=iva, debitos_creditos=dyc, sellos=sel, tasas_municipales=tas,
    tope_intereses_ganancias=tope, variante_amortizacion=var_am,
    monto_credito=monto, tasa_credito=tna, cuotas_credito=cuotas, sistema_credito=sistema,
    tasa_descuento=td,
)



def optimizar_tarifa(sup: dict, tasa: float, objetivo: float):
    """Callback del botón: busca la tarifa base que logra el ratio VAN/VAE objetivo,
    calculado a la tasa de descuento elegida, y la carga en la barra lateral."""
    sup = dict(sup, tasa_descuento=tasa)
    st.session_state["td"] = tasa * 100          # la tasa elegida pasa a ser la del escenario
    try:
        t = tarifa_objetivo(Supuestos(**sup), retorno=objetivo)
        st.session_state["tb"] = t
        st.session_state["msg_opt"] = ("ok", f"Tarifa base ajustada a $ {num(t)}: VAN/VAE de {pct(objetivo)} "
                                             f"descontando al {pct(tasa)}.")
    except ValueError:
        st.session_state["msg_opt"] = ("error", f"No existe una tarifa que dé un VAN/VAE de {pct(objetivo)} "
                                                f"descontando al {pct(tasa)} con estos supuestos.")


r = correr(s)
rb = correr(BASE)

# ---------------------------------------------------------------------------
# Encabezado y métricas
# ---------------------------------------------------------------------------

st.title("PEF Concesión Tramo Oriental")
st.caption("Flujo de fondos a 20 años (2026–2045), montos en pesos corrientes con IVA. "
           "Réplica del Excel corregido; con los supuestos base da TIR 26,38 % y VAN/VAE 15 %.")

with st.container(border=True):
    st.markdown("**🎯 Buscar tarifa para un ratio VAN/VAE objetivo**")
    o1, o2, o3 = st.columns([2, 2, 1.4], vertical_alignment="bottom")
    tasa_opt = o1.number_input("Tasa de descuento del VAN (%)", value=float(s.tasa_descuento * 100), step=0.5,
                               min_value=0.0, max_value=200.0, format="%.2f", key="tasa_opt") / 100
    objetivo = o2.number_input("Ratio VAN/VAE objetivo (%)", value=15.0, step=0.5, min_value=-100.0,
                               max_value=500.0, format="%.2f", key="obj") / 100
    o3.button("Calcular tarifa", type="primary", width="stretch", on_click=optimizar_tarifa,
              args=(asdict(s), tasa_opt, objetivo))
    if "msg_opt" in st.session_state:
        tipo_msg, texto = st.session_state["msg_opt"]
        (st.success if tipo_msg == "ok" else st.error)(texto)
    if abs(s.tasa_descuento - tasa_opt) > 1e-9 or abs(r.retorno - objetivo) > 0.00005:
        st.caption(f"Hoy el VAN/VAE es {pct(r.retorno)} descontando al {pct(s.tasa_descuento)}. "
                   f"Apretá «Calcular tarifa» para llevarlo a {pct(objetivo)} descontando al {pct(tasa_opt)}. "
                   "Si después cambiás otros supuestos, volvé a apretarlo.")


def delta_pp(a, b):
    if a is None or b is None:
        return None
    d = (a - b) * 100
    return None if abs(d) < 1e-6 else f"{d:+.2f} pp".replace(".", ",")


col_metricas, col_prestamo = st.columns([3, 1.1])
with col_metricas:
    c = st.columns(3) + st.columns(3)
    dif_tarifa = s.tarifa_base - BASE.tarifa_base
    if abs(dif_tarifa) < 0.005:
        delta_tarifa = None
    else:
        signo = "+" if dif_tarifa > 0 else "-"
        delta_tarifa = (f"{signo}$ {num(abs(dif_tarifa))} "
                        f"({signo}{pct(abs(dif_tarifa) / BASE.tarifa_base)})")
    # verde cuando la tarifa baja, rojo cuando sube
    c[0].metric("Tarifa base", f"$ {num(s.tarifa_base)}", delta_tarifa, delta_color="inverse")
    c[1].metric("TIR nominal", pct(r.tir), delta_pp(r.tir, rb.tir))
    c[2].metric("TIR modificada", pct(r.tir_modificada), delta_pp(r.tir_modificada, rb.tir_modificada))
    c[3].metric(f"VAN ({pct(s.tasa_descuento, 0)})", millones(r.van),
                None if abs(r.van - rb.van) < M else
                f"{'+' if r.van > rb.van else '-'}$ {num(abs(r.van - rb.van) / M, 0)} M")
    c[4].metric("Retorno VAN/VAE", pct(r.retorno), delta_pp(r.retorno, rb.retorno))
    c[5].metric("Payback obras", f"Año {r.payback_obras}" if r.payback_obras else "No recupera",
                None if r.payback_obras == rb.payback_obras or not r.payback_obras
                else f"{r.payback_obras - rb.payback_obras:+d} años", delta_color="inverse")

# Recuadro del préstamo, a la derecha de las métricas
cuotas_l, intereses_l, _ = cuadro_credito(s)
anio_ini = 2025 + 2
anio_fin = anio_ini + s.cuotas_credito - 1
with col_prestamo.container(border=True):
    st.markdown("**🏦 Préstamo**")
    st.markdown(
        f"Monto: **{millones(s.monto_credito)}**  \n"
        f"Tasa (TNA): **{pct(s.tasa_credito)}**  \n"
        f"Gracia: **2026** (no paga capital ni intereses)  \n"
        f"Plazo: **{s.cuotas_credito} cuotas anuales** ({anio_ini}–{anio_fin})  \n"
        f"Sistema: **{'Francés' if s.sistema_credito == 'frances' else 'Alemán'}**  \n"
        f"1ra cuota: **{millones(cuotas_l[0]) if cuotas_l else '-'}**  \n"
        f"Intereses totales: **{millones(sum(intereses_l))}**"
    )
    st.caption("Se desembolsa en 2026. Durante la gracia no se devengan intereses; las cuotas se calculan "
               "sobre el monto original. Se modifica en «Crédito» de la barra lateral.")

tab_flujo, tab_tabla, tab_sens, tab_sup = st.tabs(
    ["📈 Flujo de fondos", "📋 Tabla anual", "🎯 Sensibilidades", "⚙️ Supuestos"])

df = r.flujo.copy()
anios_cal = [2025 + a for a in df.index]

# ---------------------------------------------------------------------------
# Gráficos
# ---------------------------------------------------------------------------

with tab_flujo:
    g = pd.DataFrame({"Año": anios_cal, "Flujo neto": df["FLUJO NETO"] / M,
                      "Acumulado": df["FLUJO NETO ACUMULADO"] / M})
    barras = alt.Chart(g).mark_bar().encode(
        x=alt.X("Año:O", title=None),
        y=alt.Y("Flujo neto:Q", title="$ M"),
        color=alt.condition("datum['Flujo neto'] >= 0", alt.value("#2E7D32"), alt.value("#C62828")),
        tooltip=[alt.Tooltip("Año:O"), alt.Tooltip("Flujo neto:Q", format=",.0f")])
    linea = alt.Chart(g).mark_line(point=True, color="#1565C0").encode(
        x="Año:O", y="Acumulado:Q",
        tooltip=[alt.Tooltip("Año:O"), alt.Tooltip("Acumulado:Q", format=",.0f")])
    st.subheader("Flujo neto y acumulado ($ M)")
    st.altair_chart(barras + linea, width="stretch")

    col1, col2 = st.columns(2)
    egresos = pd.DataFrame({
        "Año": anios_cal,
        "OPEX": df[["Conservación y Mantenimiento", "Atención al Usuario", "Administración", "Explotación"]].sum(axis=1),
        "Impuestos": df[["IVA a pagar", "Ganancias", "Ingresos Brutos", "Tasas municipales", "Sellos",
                         "Débitos y créditos"]].sum(axis=1),
        "CAPEX": df["TOTAL CAPEX"],
        "Deuda": df["Servicio de la deuda"],
        "Garantías": df["Garantías"],
    }).melt("Año", var_name="Concepto", value_name="Monto")
    egresos["Monto"] /= M
    col1.subheader("Egresos ($ M)")
    col1.altair_chart(alt.Chart(egresos).mark_bar().encode(
        x=alt.X("Año:O", title=None), y=alt.Y("sum(Monto):Q", title="$ M"), color="Concepto:N",
        tooltip=["Año:O", "Concepto:N", alt.Tooltip("Monto:Q", format=",.0f")]), width="stretch")

    ingresos = pd.DataFrame({"Año": anios_cal, "Peajes existentes": df["Peajes existentes"],
                             "Peajes nuevos": df["Peajes nuevos"], "Otros ingresos": df["Otros ingresos"],
                             "Crédito": df["Ingreso crédito"]}).melt("Año", var_name="Concepto", value_name="Monto")
    ingresos["Monto"] /= M
    col2.subheader("Ingresos ($ M)")
    col2.altair_chart(alt.Chart(ingresos).mark_bar().encode(
        x=alt.X("Año:O", title=None), y=alt.Y("sum(Monto):Q", title="$ M"), color="Concepto:N",
        tooltip=["Año:O", "Concepto:N", alt.Tooltip("Monto:Q", format=",.0f")]), width="stretch")

# ---------------------------------------------------------------------------
# Tabla
# ---------------------------------------------------------------------------

with tab_tabla:
    t = (df / M).T
    t.columns = [str(a) for a in anios_cal]
    t.insert(0, "TOTAL", t.sum(axis=1))
    t.loc[["FLUJO NETO ACUMULADO", "Base imponible Ganancias"], "TOTAL"] = None
    st.caption("Montos en $ millones")
    st.dataframe(t.style.format("{:,.0f}", na_rep=""), width="stretch", height=760)

    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        sup = pd.DataFrame([{k: v for k, v in asdict(s).items() if k not in OCULTOS}]).T.rename(columns={0: "Valor"})
        sup.to_excel(w, sheet_name="Supuestos")
        pd.DataFrame([r.metricas()]).T.rename(columns={0: "Valor"}).to_excel(w, sheet_name="Resultados")
        t.to_excel(w, sheet_name="Flujo ($ M)")
    st.download_button("Descargar escenario en Excel", buf.getvalue(), "escenario_tramo_oriental.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------------------------------------------------------------------
# Sensibilidades
# ---------------------------------------------------------------------------

PARAMS = {
    "Sensibilidad UTEQUIS": ("sens_utequis", "mult"),
    "Tarifa base": ("tarifa_base", "mult"),
    "CAPEX obras": ("sens_obras", "add"),
    "CAPEX repavimentación": ("sens_repavimentacion", "add"),
    "OPEX (todos)": ("sens_opex", "add"),
    "Ganancias": ("ganancias", "abs_pct"),
    "Ingresos Brutos": ("iibb", "abs_pct"),
    "Tasa del crédito": ("tasa_credito", "abs_pct"),
    "Monto del crédito": ("monto_credito", "mult"),
    "Cuotas del crédito": ("cuotas_credito", "int"),
    "Crecimiento del tránsito": ("crecimiento_transito", "abs_pct"),
}

with tab_sens:
    sup_dict = asdict(s)

    st.subheader("Tornado")
    a, b = st.columns([1, 1])
    var = a.slider("Variación de cada variable (±%)", 1, 50, 10, key="torvar") / 100
    met = b.selectbox("Métrica", ["TIR", "Retorno VAN/VAE", "VAN"], key="tormet")
    tor = _tornado(sup_dict, var, met)
    tl = tor.melt(id_vars=["Variable"], value_vars=[f"{met} -", f"{met} +"], var_name="Caso", value_name="Valor")
    base_val = tor[f"{met} base"].iloc[0]
    tl["Desvío"] = tl["Valor"] - base_val
    etq_menos, etq_mas = f"-{int(var*100)} %", f"+{int(var*100)} %"
    tl["Caso"] = tl["Caso"].map({f"{met} -": etq_menos, f"{met} +": etq_mas})
    escala = 1 / M if met == "VAN" else 100
    tl["Desvío"] *= escala
    st.altair_chart(alt.Chart(tl).mark_bar().encode(
        y=alt.Y("Variable:N", sort=list(tor["Variable"]), title=None, axis=alt.Axis(labelLimit=300)),
        x=alt.X("Desvío:Q", title=f"Cambio vs. base ({'$ M' if met == 'VAN' else 'pp'})"),
        color=alt.Color("Caso:N", title="Variable", scale=alt.Scale(domain=[etq_menos, etq_mas],
                                                                   range=["#EF6C00", "#1565C0"])),
        tooltip=["Variable", "Caso", alt.Tooltip("Desvío:Q", format=",.2f")]), width="stretch")
    st.caption("La tasa del crédito se mueve ±5 puntos por cada ±10 % (no baja de 0).")

    st.divider()
    st.subheader("Sensibilidad de una variable")
    a, b, c3 = st.columns([2, 1, 1])
    nombre = a.selectbox("Variable", list(PARAMS), key="s1var")
    campo, modo = PARAMS[nombre]
    v0 = getattr(s, campo)
    if modo == "int":
        vals = tuple(sorted({1, 3, 6, 10, 15, 19, int(v0)}))
    elif modo == "mult":
        vals = tuple(v0 * f for f in (0.7, 0.8, 0.9, 1.0, 1.1, 1.2, 1.3))
    elif modo == "add":
        vals = tuple(round(v0 + d, 4) for d in (-0.3, -0.2, -0.1, 0, 0.1, 0.2, 0.3))
    else:
        vals = tuple(max(0.0, round(v0 + d, 4)) for d in (-0.1, -0.05, -0.025, 0, 0.025, 0.05, 0.1))
        vals = tuple(sorted(set(vals)))
    con_obj = b.checkbox("Incluir tarifa para objetivo", True, key="s1obj")
    obj = entrada_pct("Retorno VAN/VAE objetivo (%)", 0.15, "s1objv", 0.5) if con_obj else None
    with c3:
        st.write("")
    with st.spinner("Calculando..."):
        ts = _sens(sup_dict, campo, vals, obj)
    vista = ts.copy()
    for col in ["TIR", "TIR modificada", "Retorno VAN/VAE"]:
        vista[col] = vista[col].map(pct)
    vista["VAN"] = vista["VAN"].map(millones)
    vista["VAI/VAE"] = vista["VAI/VAE"].map(lambda x: num(x, 4))
    if "Tarifa para retorno objetivo" in vista:
        vista["Tarifa para retorno objetivo"] = vista["Tarifa para retorno objetivo"].map(lambda x: f"$ {num(x)}")
    if modo in ("add", "abs_pct"):
        vista[campo] = vista[campo].map(pct)
    elif campo == "monto_credito":
        vista[campo] = vista[campo].map(millones)
    elif campo == "tarifa_base":
        vista[campo] = vista[campo].map(lambda x: f"$ {num(x)}")
    elif modo == "mult":
        vista[campo] = vista[campo].map(lambda x: num(x, 3))
    st.dataframe(vista.rename(columns={campo: nombre}), width="stretch", hide_index=True)

    st.divider()
    st.subheader("Tabla de doble entrada")
    a, b, c3 = st.columns(3)
    nf = a.selectbox("Filas", list(PARAMS), index=2, key="dfil")
    nc = b.selectbox("Columnas", list(PARAMS), index=4, key="dcol")
    md = c3.selectbox("Métrica", ["TIR", "Retorno VAN/VAE", "VAN"], key="dmet")

    def rango(nombre_p):
        cp, mo = PARAMS[nombre_p]
        v = getattr(s, cp)
        if mo == "int":
            return tuple(sorted({3, 6, 10, 15, 19}))
        if mo == "mult":
            return tuple(v * f for f in (0.8, 0.9, 1.0, 1.1, 1.2))
        if mo == "add":
            return tuple(round(v + d, 4) for d in (-0.2, -0.1, 0, 0.1, 0.2))
        return tuple(sorted({max(0.0, round(v + d, 4)) for d in (-0.05, -0.025, 0, 0.025, 0.05)}))

    if nf == nc:
        st.info("Elegí dos variables distintas.")
    else:
        with st.spinner("Calculando..."):
            td2 = _doble(sup_dict, PARAMS[nf][0], rango(nf), PARAMS[nc][0], rango(nc), md)
        fmt = (lambda x: millones(x)) if md == "VAN" else pct

        def etiqueta(nombre_p, v):
            cp, mo = PARAMS[nombre_p]
            if mo in ("add", "abs_pct"):
                return pct(v)
            if cp == "monto_credito":
                return millones(v)
            if cp == "tarifa_base":
                return f"$ {num(v)}"
            if mo == "int":
                return str(v)
            return num(v, 3)

        td2.index = [etiqueta(nf, v) for v in td2.index]
        td2.columns = [etiqueta(nc, v) for v in td2.columns]
        td2.index.name, td2.columns.name = nf, nc
        st.dataframe(td2.map(fmt), width="stretch")

# ---------------------------------------------------------------------------
# Supuestos
# ---------------------------------------------------------------------------

with tab_sup:
    filas = []
    for k, v in asdict(s).items():
        if k in OCULTOS:
            continue
        vb = asdict(BASE)[k]
        filas.append({"Supuesto": k, "Escenario": str(v), "Base": str(vb), "Cambió": "●" if v != vb else ""})
    st.dataframe(pd.DataFrame(filas), width="stretch", hide_index=True, height=700)

# ---------------------------------------------------------------------------
# Pie de página
# ---------------------------------------------------------------------------

st.divider()
st.markdown(
    "<div style='text-align:center; color:#6b7280; font-size:0.9rem; padding:0.5rem 0 1.5rem;'>"
    "Modelo y app armados y diseñados por <b>Mg. Germán Ariel Fuentes</b>"
    "</div>",
    unsafe_allow_html=True,
)

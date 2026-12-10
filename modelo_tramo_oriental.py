"""
Modelo financiero - Concesión Tramo Oriental (CC 20 años)
=========================================================

Este script reproduce en Python el flujo de fondos de la planilla
"TRAMO ORIENTAL - 15-09-25 - CC 20 años - corregido.xlsx" (hojas CONTROL,
FLUJO, OPEX, CAPEX, PRESTAMO, IMPUESTOS, AMORTIZACIONES e HIPOTESIS).

Con los supuestos base devuelve los mismos números que el Excel:
TIR 26,38 %, VAN (10 %) $172.483 M, Retorno VAN/VAE 15,0 % y payback de obras de 12 años.

Qué se puede sensibilizar (todo está en la clase Supuestos):
  - UTEQUIS (sensibilidad global, delta de 7 categorías, crecimiento del tránsito)
  - Tarifas (año 1 y la tarifa base desde el año 2)
  - CAPEX (obras y repavimentación, por separado)
  - OPEX (cada rubro por separado)
  - Impuestos (cada alícuota)
  - Crédito: monto, tasa (TNA), plazo en cuotas anuales (1 a 19) y sistema (francés o alemán)

El plazo de concesión es fijo: 20 años (único plazo del PEF).
Todo cambio de supuestos impacta desde 2027 (año 2); 2026 queda siempre con los valores del proyecto
(única excepción: el monto del crédito, que se desembolsa en 2026).

Uso rápido desde la terminal:
  python modelo_tramo_oriental.py                       # caso base
  python modelo_tramo_oriental.py --validar             # compara con el Excel
  python modelo_tramo_oriental.py --tarifa 4000 --tasa 0.085 --cuotas 10
  python modelo_tramo_oriental.py --tasa 0.085 --objetivo-retorno 0.15   # despeja la tarifa
  python modelo_tramo_oriental.py --sensibilidades      # tablas de sensibilidad
  python modelo_tramo_oriental.py --excel salida.xlsx   # exporta flujo y sensibilidades

Uso desde Python / Jupyter:
  from modelo_tramo_oriental import Supuestos, correr, tarifa_objetivo, sensibilidad
  r = correr(Supuestos(tasa_credito=0.085, cuotas_credito=10))
  print(r.resumen())
  r.flujo            # DataFrame año por año

Requiere: Python 3.8+ y pandas (openpyxl solo para exportar a Excel).
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field, replace, asdict
from typing import Dict, List, Optional

import pandas as pd

PLAZO_CONCESION = 20   # años - único plazo del PEF

# ---------------------------------------------------------------------------
# Datos base tomados de la planilla (todos los montos en $ corrientes, con IVA)
# ---------------------------------------------------------------------------

# CAPEX - Obras de Puesta en Valor (CAPEX!D17 = 42.400 M x 1,106), año 1
PUESTA_EN_VALOR = [42_400_000_000 * 1.106] + [0.0] * 19

# CAPEX - Obras Obligatorias (hoja OBRAS DE REHABILITACIÓN, fila 71)
OBRAS_OBLIGATORIAS = [
    5_308_800_000, 33_611_340_000, 31_774_827_000, 23_214_387_000,
    19_742_100_000, 17_419_500_000, 663_600_000,
] + [0.0] * 13

# CAPEX - Repavimentación (hoja OBRAS REHABILITAC. ORIENTAL, fila 4)
REPAVIMENTACION = [
    18_076_527_705.6, 48_667_574_592.0, 55_620_085_248.0, 55_620_085_248.0,
    45_191_319_264.0, 21_552_783_033.6, 21_552_783_033.6, 29_200_544_755.2,
    36_153_055_411.2, 36_153_055_411.2, 36_153_055_411.2, 36_153_055_411.2,
    29_548_170_288.0, 21_900_408_566.4, 26_767_166_025.6, 26_767_166_025.6,
    26_767_166_025.6, 36_153_055_411.2, 48_667_574_592.0, 48_667_574_592.0,
]


@dataclass
class Supuestos:
    # ---- Tránsito (UTEQUIS) ----------------------------------------------
    utequis_5cat: float = 29_423_095     # CONTROL C19 (año 1, tarifa año 1)
    utequis_7cat: float = 33_836_558.5   # CONTROL C20 (desde el año 2)
    utequis_7cat_nuevas: float = 3_441_950  # CONTROL C21 (peajes nuevos)
    sens_utequis: float = 1.0            # CONTROL C37 - multiplica todas las UTEQUIS
    delta_utequis_7cat: float = 0.0      # CONTROL C22 - solo 7 categorías
    crecimiento_transito: float = 0.03   # CONTROL C36 - anual
    # Rampa de los años 2 a 5 sobre peajes existentes (CONTROL C38:C41)
    rampa_anios_2a5: List[float] = field(default_factory=lambda: [0.85, 0.90, 0.95, 1.00])
    anio_inicio_peajes_nuevos: int = 7   # HIPOTESIS fila 19 (vale 0 hasta el año 6)
    # En el Excel los peajes nuevos arrancan con 1 solo año de crecimiento.
    # Con True arrancan con el crecimiento acumulado desde el año 1.
    peajes_nuevos_acumulan_crecimiento: bool = False
    otros_ingresos_pct: float = 0.01     # FLUJO fila 76 (desde el año 2)

    # ---- Tarifas -----------------------------------------------------------
    tarifa_anio1: float = 1_400.0        # CONTROL C24
    tarifa_base: float = 3_617.5615740627395  # CONTROL C25 - tarifa desde el año 2

    # ---- CAPEX (sensibilidades, 0 = base, 0.10 = +10 %) --------------------
    sens_obras: float = 0.0              # CONTROL C29 (puesta en valor + obligatorias)
    sens_repavimentacion: float = 0.0    # CONTROL C30

    # ---- OPEX (montos anuales con IVA y sensibilidades) --------------------
    opex_cym: float = 27_893_320_000.0           # Conservación y Mantenimiento
    opex_atencion: float = 4_025_840_000.0       # Atención al Usuario
    opex_administracion: float = 4_600_960_000.0
    opex_explotacion: float = 7_465_500_000.0
    cym_factor_anio1: float = 0.8                # OPEX!E19 (el año 1 es el 80 %)
    sens_opex: float = 0.0                       # se suma a todos los rubros
    sens_cym: float = 0.0                        # CONTROL C32
    sens_atencion: float = 0.0                   # CONTROL C33
    sens_administracion: float = 0.0             # CONTROL C34
    sens_explotacion: float = 0.0                # CONTROL C35

    # ---- Impuestos ---------------------------------------------------------
    iibb: float = 0.025                  # Ingresos Brutos
    ganancias: float = 0.35
    debitos_creditos: float = 0.012
    iva: float = 0.21
    iva_opex: float = 0.11               # usado para llevar gastos a sin IVA en Ganancias
    iva_cym: float = 0.1754
    iva_atencion: float = 0.08
    iva_administracion: float = 0.06
    iva_explotacion: float = 0.15
    iva_capex: float = 0.21
    sellos: float = 0.012
    tasas_municipales: float = 0.005
    pct_inversion_gasto: float = 1.0     # CONTROL C56
    tope_intereses_ganancias: float = 0.30   # CONTROL C57 (Art. 85 LIG)
    # 1 = obras en 20 años y repav. en 5 | 2 = todo en 5 años | 3 = instantánea
    variante_amortizacion: int = 1       # CONTROL L16
    anios_sellos: int = 5                # sellos sobre el CAPEX total, prorrateado

    # ---- Crédito -----------------------------------------------------------
    monto_credito: float = 80_000_000_000.0  # CONTROL G24
    tasa_credito: float = 0.0            # CONTROL G26 (TNA)
    cuotas_credito: int = 6              # CONTROL G28 - plazo del crédito en cuotas anuales
                                         # (la 1ra se paga en el año 2; máximo 19 para terminar en el año 20)
    sistema_credito: str = "frances"     # "frances" o "aleman"
    gastos_admin_credito: float = 0.001  # PRESTAMO C10 (se pagan en el año 2, como en el Excel)

    # ---- Garantías ----------------------------------------------------------
    garantia_contrato: float = 15_000_000_000.0   # CONTROL F47
    garantia_obras_1a5: float = 30_000_000_000.0  # CONTROL F48
    garantia_obras_6a20: float = 30_000_000_000.0 # CONTROL F49
    costo_garantia: float = 0.01                  # CONTROL G47/G48

    # ---- Evaluación ----------------------------------------------------------
    tasa_descuento: float = 0.10         # CONTROL G21


# ---------------------------------------------------------------------------
# Funciones financieras (equivalentes a las de Excel)
# ---------------------------------------------------------------------------

def npv_excel(tasa: float, flujos: List[float]) -> float:
    """VNA de Excel: descuenta el primer flujo un período completo."""
    return sum(f / (1 + tasa) ** (t + 1) for t, f in enumerate(flujos))


def irr(flujos: List[float]) -> Optional[float]:
    """TIR. Como el flujo puede cambiar de signo más de una vez (año 1 positivo por el
    crédito), busca todas las raíces entre -90 % y 1000 % y devuelve la más cercana a
    10 %, que es el valor inicial que usa Excel."""
    def f(r):
        return sum(c / (1 + r) ** t for t, c in enumerate(flujos))
    grilla = [-0.9 + i * 0.01 for i in range(int((10 + 0.9) / 0.01) + 1)]
    raices = []
    for lo, hi in zip(grilla, grilla[1:]):
        flo, fhi = f(lo), f(hi)
        if flo == 0:
            raices.append(lo)
            continue
        if flo * fhi < 0:
            for _ in range(200):
                mid = (lo + hi) / 2
                fm = f(mid)
                if flo * fm <= 0:
                    hi = mid
                else:
                    lo, flo = mid, fm
                if hi - lo < 1e-15:
                    break
            raices.append((lo + hi) / 2)
    if not raices:
        return None
    return min(raices, key=lambda r: abs(r - 0.10))


def mirr(flujos: List[float], tasa_fin: float, tasa_reinv: float) -> Optional[float]:
    n = len(flujos)
    fv_pos = sum(c * (1 + tasa_reinv) ** (n - 1 - t) for t, c in enumerate(flujos) if c > 0)
    pv_neg = sum(c / (1 + tasa_fin) ** t for t, c in enumerate(flujos) if c < 0)
    if pv_neg == 0 or fv_pos <= 0:
        return None
    return (fv_pos / -pv_neg) ** (1 / (n - 1)) - 1


def cuadro_credito(s: Supuestos):
    """Devuelve listas (cuota, interés, capital) por número de cuota."""
    n, r, P = s.cuotas_credito, s.tasa_credito, s.monto_credito
    cuotas, intereses, capital = [], [], []
    saldo = P
    for _ in range(n):
        if s.sistema_credito.lower().startswith("a"):   # alemán
            cap = P / n
            inte = r * saldo
            cuota = cap + inte
        else:                                            # francés
            cuota = P / n if r == 0 else P * r / (1 - (1 + r) ** -n)
            inte = r * saldo
            cap = cuota - inte
        saldo -= cap
        cuotas.append(cuota)
        intereses.append(inte)
        capital.append(cap)
    return cuotas, intereses, capital


def _amortizacion(montos: List[float], periodos_max: Optional[int], plazo: int) -> List[float]:
    """Amortización lineal: cada inversión se reparte en partes iguales desde su año
    hasta min(periodos_max, años que le quedan a la concesión)."""
    out = [0.0] * plazo
    for t, m in enumerate(montos[:plazo]):
        if not m:
            continue
        restantes = plazo - t
        p = restantes if periodos_max is None else min(periodos_max, restantes)
        for k in range(t, t + p):
            out[k] += m / p
    return out


# ---------------------------------------------------------------------------
# Modelo
# ---------------------------------------------------------------------------

@dataclass
class Resultado:
    supuestos: Supuestos
    flujo: pd.DataFrame
    tir: Optional[float]
    tir_modificada: Optional[float]
    van: float
    retorno: float          # VAN flujo neto / VAN egresos
    vai_vae: float
    payback_obras: Optional[int]

    def resumen(self) -> str:
        def pct(x):
            return "n/d" if x is None else f"{x:.2%}"
        return (
            f"Concesión: {PLAZO_CONCESION} años | Crédito: ${self.supuestos.monto_credito/1e6:,.0f} M al {self.supuestos.tasa_credito:.2%} en {self.supuestos.cuotas_credito} cuotas\n"
            f"Tarifa base: ${self.supuestos.tarifa_base:,.2f}\n"
            f"TIR nominal:            {pct(self.tir)}\n"
            f"TIR modificada:         {pct(self.tir_modificada)}\n"
            f"VAN ({self.supuestos.tasa_descuento:.0%}):              ${self.van/1e6:,.0f} M\n"
            f"Retorno (VAN/VAE):      {pct(self.retorno)}\n"
            f"VAI/VAE:                {self.vai_vae:.4f}\n"
            f"Payback obras (año):    {self.payback_obras if self.payback_obras else 'no recupera'}"
        )

    def metricas(self) -> Dict[str, float]:
        return {"TIR": self.tir, "TIR modificada": self.tir_modificada, "VAN": self.van,
                "Retorno VAN/VAE": self.retorno, "VAI/VAE": self.vai_vae,
                "Payback obras": self.payback_obras}


def correr(s: Supuestos = None, calcular_tir: bool = True) -> Resultado:
    """Corre el modelo.

    Regla de 2026: el año 1 se calcula SIEMPRE con los supuestos del proyecto (Supuestos() = Excel).
    Cualquier cambio en `s` impacta recién desde 2027 (año 2). La única excepción es el monto del
    crédito, que se desembolsa en 2026: ese ingreso usa el monto del escenario.
    """
    s = s or Supuestos()
    s0 = Supuestos()                      # supuestos del proyecto, fijos para 2026
    N = PLAZO_CONCESION
    if not 1 <= s.cuotas_credito <= N - 1:
        raise ValueError(f"El crédito debe tener entre 1 y {N-1} cuotas para cancelarse dentro de los {N} años")
    anios = list(range(1, N + 1))
    P = [s0] + [s] * (N - 1)              # supuestos vigentes en cada año
    g = s.crecimiento_transito

    # ---------------- Ingresos (con IVA) ----------------
    ute7 = s.utequis_7cat * s.sens_utequis * (1 + s.delta_utequis_7cat)
    ute7n = s.utequis_7cat_nuevas * s.sens_utequis * (1 + s.delta_utequis_7cat)

    existentes, nuevos = [], []
    for i, a in enumerate(anios):
        if a == 1:
            existentes.append(s0.utequis_5cat * s0.tarifa_anio1)
        elif a <= 5:
            existentes.append(ute7 * s.tarifa_base * s.rampa_anios_2a5[a - 2] * (1 + g) ** (a - 1))
        else:
            existentes.append(existentes[-1] * (1 + g))

        a0 = s.anio_inicio_peajes_nuevos
        if a < a0:
            nuevos.append(0.0)
        elif a == a0:
            exp = (a0 - 1) if s.peajes_nuevos_acumulan_crecimiento else 1
            nuevos.append(ute7n * s.tarifa_base * (1 + g) ** exp)
        else:
            nuevos.append(nuevos[-1] * (1 + g))
    otros = [0.0 if a == 1 else (e + n) * s.otros_ingresos_pct
             for a, e, n in zip(anios, existentes, nuevos)]
    credito_in = [s.monto_credito if a == 1 else 0.0 for a in anios]
    ing_gravados = [e + n + o for e, n, o in zip(existentes, nuevos, otros)]
    ing_total = [x + c for x, c in zip(ing_gravados, credito_in)]

    # ---------------- OPEX (con IVA) ----------------
    def rubro(campo, campo_sens):
        out = []
        for i, q in enumerate(P):
            base = getattr(q, campo)
            if i == 0:
                out.append(base * (q.cym_factor_anio1 if campo == "opex_cym" else 1.0))
            else:
                out.append(base * (1 + getattr(q, campo_sens) + q.sens_opex))
        return out
    cym = rubro("opex_cym", "sens_cym")
    aten = rubro("opex_atencion", "sens_atencion")
    adm = rubro("opex_administracion", "sens_administracion")
    expl = rubro("opex_explotacion", "sens_explotacion")
    opex4 = [a + b + c + d for a, b, c, d in zip(cym, aten, adm, expl)]

    # ---------------- CAPEX (con IVA) ----------------
    def sens_desde_2027(serie, sens):
        return [x if i == 0 else x * (1 + sens) for i, x in enumerate(serie)]
    pv = sens_desde_2027(PUESTA_EN_VALOR, s.sens_obras)
    obl = sens_desde_2027(OBRAS_OBLIGATORIAS, s.sens_obras)
    rep = sens_desde_2027(REPAVIMENTACION, s.sens_repavimentacion)
    capex = [a + b + c for a, b, c in zip(pv, obl, rep)]

    # ---------------- Crédito ----------------
    cuotas, intereses, _ = cuadro_credito(s)
    _, intereses0, _ = cuadro_credito(s0)
    serv_deuda = [0.0] * N
    for k, c in enumerate(cuotas):          # cuota k+1 se paga en el año k+2
        serv_deuda[k + 1] += c
    serv_deuda[1] += s.monto_credito * s.gastos_admin_credito
    # IVA sobre intereses (PRESTAMO col H): el Excel imputa la cuota k al año k; 2026 usa el crédito del proyecto
    iva_int = [0.0] * N
    for k in range(min(len(intereses), N)):
        q, ints = (s0, intereses0) if k == 0 else (s, intereses)
        iva_int[k] = (ints[k] if k < len(ints) else 0.0) * q.iva / (1 + q.iva)

    # ---------------- Garantías ----------------
    gar = [q.garantia_contrato * q.costo_garantia
           + (q.garantia_obras_1a5 if a <= 5 else q.garantia_obras_6a20) * q.costo_garantia
           for a, q in zip(anios, P)]

    # ---------------- Impuestos ----------------
    iibb = [x / (1 + q.iva) * q.iibb for x, q in zip(ing_gravados, P)]
    tasas = [x / (1 + q.iva) * q.tasas_municipales for x, q in zip(ing_gravados, P)]
    # Débitos y créditos: 2026 con el ingreso y la alícuota del proyecto
    dyc = [(ing_gravados[0] + s0.monto_credito) * s0.debitos_creditos] + \
          [x * s.debitos_creditos for x in ing_total[1:]]
    # Sellos sobre el CAPEX total del contrato, en cuotas iguales: 2026 con el contrato del proyecto
    capex0 = [a + b + c for a, b, c in zip(PUESTA_EN_VALOR, OBRAS_OBLIGATORIAS, REPAVIMENTACION)]
    sellos0 = sum(capex0) / (1 + s0.iva) * s0.sellos / s0.anios_sellos
    sellos_s = sum(capex) / (1 + s.iva) * s.sellos / s.anios_sellos
    sellos = [sellos0 if a == 1 else (sellos_s if a <= s.anios_sellos else 0.0) for a in anios]

    # Amortizaciones impositivas (sin IVA)
    def amortizaciones(q):
        inv = [(a + b) * q.pct_inversion_gasto / (1 + q.iva_capex) for a, b in zip(pv, obl)]
        rp = [x * q.pct_inversion_gasto / (1 + q.iva_capex) for x in rep]
        if q.variante_amortizacion == 1:
            return [a + b for a, b in zip(_amortizacion(inv, None, N), _amortizacion(rp, 5, N))]
        if q.variante_amortizacion == 2:
            return [a + b for a, b in zip(_amortizacion(inv, 5, N), _amortizacion(rp, 5, N))]
        return [a + b for a, b in zip(inv, rp)]
    amort = amortizaciones(s)
    amort[0] = amortizaciones(s0)[0]

    # Ganancias (hoja IMPUESTOS, filas 46 a 66)
    gan_ing = [x / (1 + q.iva) for x, q in zip(ing_gravados, P)]
    gan_gastos = [o / (1 + q.iva_opex) + gg for o, gg, q in zip(opex4, gar, P)]
    imp_deduc = [a + b + c + d for a, b, c, d in zip(iibb, sellos, tasas, dyc)]
    base_antes = [i - gst - imp for i, gst, imp in zip(gan_ing, gan_gastos, imp_deduc)]
    int_deduc = []
    for i, (b, q) in enumerate(zip(base_antes, P)):
        tope = b * q.tope_intereses_ganancias if b > 0 else 0.0
        if i == 0:                           # 2026: cuota 1 del crédito del proyecto (igual que el Excel)
            interes = intereses0[0] if intereses0 else 0.0
            int_deduc.append(min(tope, interes))
        elif i > s.cuotas_credito:           # ya no hay cuota
            int_deduc.append(0.0)
        else:
            k = i - 1
            interes = intereses[k] if k < len(intereses) else 0.0
            int_deduc.append(min(tope, interes))
    bi = [b - d - am for b, d, am in zip(base_antes, int_deduc, amort)]
    ganancias, acum_prev = [], 0.0
    for x, q in zip(bi, P):
        if x < 0 or x + acum_prev < 0:
            ganancias.append(0.0)
        else:
            ganancias.append((x + acum_prev) * q.ganancias)
        acum_prev = 0.0 if x + acum_prev > 0 else x + acum_prev

    # IVA (hoja IMPUESTOS, filas 33 a 41)
    def c_iva(m, t):
        return m * t / (1 + t)
    iva_pago, acum_prev = [], 0.0
    for i in range(N):
        q = P[i]
        credito = (c_iva(cym[i], q.iva_cym) + c_iva(aten[i], q.iva_atencion)
                   + c_iva(adm[i], q.iva_administracion) + c_iva(expl[i], q.iva_explotacion)
                   + c_iva(capex[i], q.iva_capex) + c_iva(int_deduc[i], q.iva)
                   + iva_int[i] + c_iva(gar[i], q.iva))
        debito = c_iva(ing_gravados[i], q.iva)
        pos = debito - credito
        acum = pos + acum_prev if pos + acum_prev < 0 else pos
        if acum < 0:
            pago = 0.0
        elif acum_prev < 0:
            pago = acum + acum_prev
        else:
            pago = acum
        iva_pago.append(pago)
        acum_prev = acum

    impuestos = [a + b + c + d + e + f for a, b, c, d, e, f in
                 zip(iva_pago, ganancias, iibb, tasas, sellos, dyc)]

    # ---------------- Flujo de fondos ----------------
    opex_total = [o + d + t for o, d, t in zip(opex4, serv_deuda, impuestos)]
    res_oper = [i - o - gg for i, o, gg in zip(ing_total, opex_total, gar)]
    flujo_neto = [r - c for r, c in zip(res_oper, capex)]
    egresos = [o + c + gg for o, c, gg in zip(opex_total, capex, gar)]
    acumulado, ac = [], 0.0
    for f in flujo_neto:
        ac += f
        acumulado.append(ac)

    total_obras = sum(pv) + sum(obl)
    payback = next((a for a, x in zip(anios, acumulado) if x >= total_obras), None)

    van = npv_excel(s.tasa_descuento, flujo_neto)
    vae = npv_excel(s.tasa_descuento, egresos)
    vai = npv_excel(s.tasa_descuento, ing_total)

    df = pd.DataFrame({
        "Año": anios,
        "Peajes existentes": existentes,
        "Peajes nuevos": nuevos,
        "Otros ingresos": otros,
        "Ingreso crédito": credito_in,
        "TOTAL INGRESOS": ing_total,
        "Conservación y Mantenimiento": cym,
        "Atención al Usuario": aten,
        "Administración": adm,
        "Explotación": expl,
        "Servicio de la deuda": serv_deuda,
        "IVA a pagar": iva_pago,
        "Ganancias": ganancias,
        "Ingresos Brutos": iibb,
        "Tasas municipales": tasas,
        "Sellos": sellos,
        "Débitos y créditos": dyc,
        "TOTAL OPEX + impuestos + deuda": opex_total,
        "Garantías": gar,
        "RESULTADO OPERATIVO": res_oper,
        "Obras de Puesta en Valor": pv,
        "Obras Obligatorias": obl,
        "Repavimentación": rep,
        "TOTAL CAPEX": capex,
        "FLUJO NETO": flujo_neto,
        "FLUJO NETO ACUMULADO": acumulado,
        "Amortización impositiva": amort,
        "Base imponible Ganancias": bi,
    }).set_index("Año")

    return Resultado(
        supuestos=s, flujo=df, tir=irr(flujo_neto) if calcular_tir else None,
        tir_modificada=mirr(flujo_neto, s.tasa_credito, s.tasa_descuento) if calcular_tir else None,
        van=van, retorno=van / vae, vai_vae=vai / vae, payback_obras=payback,
    )


# ---------------------------------------------------------------------------
# Herramientas de sensibilidad
# ---------------------------------------------------------------------------

def tarifa_objetivo(s: Supuestos = None, retorno: float = None, tir: float = None,
                    lo: float = 1.0, hi: float = 200_000.0) -> float:
    """Despeja la tarifa base (desde el año 2) que logra el retorno VAN/VAE o la TIR pedida.
    Equivale a la Búsqueda de objetivo con la que se fijó CONTROL C25."""
    s = s or Supuestos()
    if (retorno is None) == (tir is None):
        raise ValueError("Indicá retorno o tir (uno solo)")

    def f(t):
        r = correr(replace(s, tarifa_base=t), calcular_tir=tir is not None)
        if retorno is not None:
            return r.retorno - retorno
        valor = r.tir
        if valor is None:   # sin cambio de signo: todo positivo = TIR "infinita", todo negativo = muy baja
            valor = 100.0 if r.flujo["FLUJO NETO"].sum() > 0 else -1.0
        return valor - tir

    flo, fhi = f(lo), f(hi)
    if flo * fhi > 0:
        raise ValueError("No hay tarifa en el rango que cumpla el objetivo")
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = f(mid)
        if abs(fm) < 1e-10 or hi - lo < 1e-6:
            break
        if flo * fm < 0:
            hi = mid
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


def sensibilidad(parametro: str, valores: list, s: Supuestos = None,
                 con_tarifa_objetivo: Optional[float] = None) -> pd.DataFrame:
    """Tabla de sensibilidad de un parámetro.
    Si con_tarifa_objetivo tiene un valor (ej. 0.15), además despeja la tarifa
    que mantiene ese retorno VAN/VAE para cada caso."""
    s = s or Supuestos()
    filas = []
    for v in valores:
        sv = replace(s, **{parametro: v})
        r = correr(sv)
        fila = {parametro: v, **r.metricas()}
        if con_tarifa_objetivo is not None:
            fila["Tarifa para retorno objetivo"] = tarifa_objetivo(sv, retorno=con_tarifa_objetivo)
        filas.append(fila)
    return pd.DataFrame(filas)


def tabla_doble(param_filas: str, valores_filas: list, param_cols: str, valores_cols: list,
                metrica: str = "TIR", s: Supuestos = None) -> pd.DataFrame:
    """Tabla de doble entrada (como una tabla de datos de Excel)."""
    s = s or Supuestos()
    datos = {}
    for vc in valores_cols:
        col = []
        for vf in valores_filas:
            col.append(correr(replace(s, **{param_filas: vf, param_cols: vc})).metricas()[metrica])
        datos[vc] = col
    df = pd.DataFrame(datos, index=valores_filas)
    df.index.name, df.columns.name = param_filas, param_cols
    return df


def tornado(s: Supuestos = None, variacion: float = 0.10, metrica: str = "TIR") -> pd.DataFrame:
    """Impacto de mover cada variable clave +/- la variación indicada."""
    s = s or Supuestos()
    base = correr(s).metricas()[metrica]
    casos = {
        "UTEQUIS": ("sens_utequis", lambda v, d: v * (1 + d)),
        "Tarifa base": ("tarifa_base", lambda v, d: v * (1 + d)),
        "CAPEX obras": ("sens_obras", lambda v, d: v + d),
        "CAPEX repavimentación": ("sens_repavimentacion", lambda v, d: v + d),
        "OPEX": ("sens_opex", lambda v, d: v + d),
        "Ganancias": ("ganancias", lambda v, d: v * (1 + d)),
        "Ingresos Brutos": ("iibb", lambda v, d: v * (1 + d)),
        "Tasa del crédito (+/- 5 pp)": ("tasa_credito", lambda v, d: max(0.0, v + 0.5 * d)),
        "Monto del crédito": ("monto_credito", lambda v, d: v * (1 + d)),
    }
    filas = []
    for nombre, (p, fn) in casos.items():
        v0 = getattr(s, p)
        baja = correr(replace(s, **{p: fn(v0, -variacion)})).metricas()[metrica]
        alta = correr(replace(s, **{p: fn(v0, variacion)})).metricas()[metrica]
        filas.append({"Variable": nombre, f"{metrica} -": baja, f"{metrica} base": base,
                      f"{metrica} +": alta, "Rango": abs((alta or 0) - (baja or 0))})
    return pd.DataFrame(filas).sort_values("Rango", ascending=False).reset_index(drop=True)


# ---------------------------------------------------------------------------
# Validación contra el Excel corregido
# ---------------------------------------------------------------------------

EXCEL_FLUJO_NETO = [
    7826732394.166199, -44138328474.978134, -42345150604.002914, -23100458443.55983,
    1194769279.86612, 21146695426.457275, 40510881784.43811, 49016330256.8152,
    44690991245.239235, 46791247730.43772, 50337716778.14164, 53965240581.580025,
    62310300241.32905, 70758588521.16238, 69234417637.87833, 71823588198.91046,
    74893851871.11882, 72236256193.96475, 71088002695.67427, 87142155624.71724,
]
EXCEL_METRICAS = {"TIR": 0.2638288446522672, "TIR modificada": 0.15615216057371617,
                  "VAN": 172483175589.52655, "Retorno VAN/VAE": 0.15000013247555885,
                  "Payback obras": 12}


def validar() -> bool:
    r = correr(Supuestos())
    ok = True
    print("Año  Excel (M$)        Python (M$)       Dif")
    for a, e, p in zip(r.flujo.index, EXCEL_FLUJO_NETO, r.flujo["FLUJO NETO"]):
        d = p - e
        ok &= abs(d) < 1.0
        print(f"{a:>3}  {e/1e6:>15,.1f}  {p/1e6:>15,.1f}  {d:>10,.2f}")
    m = r.metricas()
    for k, v in EXCEL_METRICAS.items():
        dif = abs((m[k] or 0) - v)
        ok &= dif < (1e-6 if isinstance(v, float) and abs(v) < 10 else 1.0)
        print(f"{k:<16} Excel {v:,.6f}   Python {m[k]:,.6f}")
    print("\nVALIDACIÓN OK" if ok else "\nHAY DIFERENCIAS")
    return ok


# ---------------------------------------------------------------------------
# Línea de comandos
# ---------------------------------------------------------------------------

def _args():
    p = argparse.ArgumentParser(description="Modelo Tramo Oriental - sensibilidades")
    p.add_argument("--validar", action="store_true", help="compara el caso base con el Excel")
    p.add_argument("--tarifa", type=float, help="tarifa base desde el año 2")
    p.add_argument("--tarifa-anio1", type=float)
    p.add_argument("--utequis", type=float, help="sensibilidad UTEQUIS (1 = base, 1.1 = +10 %%)")
    p.add_argument("--crecimiento", type=float, help="crecimiento anual del tránsito")
    p.add_argument("--capex-obras", type=float, help="sens. obras (0.1 = +10 %%)")
    p.add_argument("--capex-repav", type=float, help="sens. repavimentación (0.1 = +10 %%)")
    p.add_argument("--opex", type=float, help="sens. OPEX todos los rubros (0.1 = +10 %%)")
    p.add_argument("--ganancias", type=float)
    p.add_argument("--iibb", type=float)
    p.add_argument("--iva", type=float)
    p.add_argument("--debcred", type=float, help="impuesto a los débitos y créditos")
    p.add_argument("--sellos", type=float)
    p.add_argument("--tasas-municipales", type=float)
    p.add_argument("--tasa", type=float, help="TNA del crédito (0.085 = 8,5 %%)")
    p.add_argument("--monto-credito", type=float)
    p.add_argument("--cuotas", type=int, help="plazo del crédito en cuotas anuales (1 a 19)")
    p.add_argument("--sistema", choices=["frances", "aleman"])
    p.add_argument("--objetivo-retorno", type=float, help="despeja la tarifa para este VAN/VAE")
    p.add_argument("--objetivo-tir", type=float, help="despeja la tarifa para esta TIR")
    p.add_argument("--sensibilidades", action="store_true", help="imprime tablas de sensibilidad")
    p.add_argument("--excel", help="exporta flujo y sensibilidades a este archivo .xlsx")
    return p.parse_args()


def main():
    a = _args()
    if a.validar:
        validar()
        return
    mapa = {"tarifa": "tarifa_base", "tarifa_anio1": "tarifa_anio1",
            "utequis": "sens_utequis", "crecimiento": "crecimiento_transito",
            "capex_obras": "sens_obras", "capex_repav": "sens_repavimentacion",
            "opex": "sens_opex", "ganancias": "ganancias", "iibb": "iibb", "iva": "iva",
            "debcred": "debitos_creditos", "sellos": "sellos",
            "tasas_municipales": "tasas_municipales", "tasa": "tasa_credito",
            "monto_credito": "monto_credito", "cuotas": "cuotas_credito",
            "sistema": "sistema_credito"}
    cambios = {campo: getattr(a, arg) for arg, campo in mapa.items() if getattr(a, arg) is not None}
    s = Supuestos(**cambios)

    if a.objetivo_retorno is not None or a.objetivo_tir is not None:
        t = tarifa_objetivo(s, retorno=a.objetivo_retorno, tir=a.objetivo_tir)
        print(f"Tarifa base necesaria: ${t:,.2f}\n")
        s = replace(s, tarifa_base=t)

    r = correr(s)
    print(r.resumen())

    hojas = {}
    if a.sensibilidades or a.excel:
        pd.set_option("display.width", 200)
        hojas["Tornado TIR"] = tornado(s)
        hojas["Sens tarifa"] = sensibilidad("tarifa_base", [3000, 3300, 3617.56, 4000, 4500], s)
        hojas["Sens UTEQUIS"] = sensibilidad("sens_utequis", [0.8, 0.9, 1.0, 1.1, 1.2], s,
                                             con_tarifa_objetivo=0.15)
        hojas["Sens tasa credito"] = sensibilidad("tasa_credito", [0, 0.05, 0.085, 0.12, 0.2], s,
                                                  con_tarifa_objetivo=0.15)
        hojas["Sens monto credito"] = sensibilidad("monto_credito", [0, 40e9, 80e9, 120e9, 160e9], s,
                                                   con_tarifa_objetivo=0.15)
        hojas["Sens cuotas credito"] = sensibilidad("cuotas_credito", [3, 6, 10, 15, 19],
                                                    replace(s, tasa_credito=max(s.tasa_credito, 0.085)),
                                                    con_tarifa_objetivo=0.15)
        hojas["TIR CAPEX x OPEX"] = tabla_doble("sens_obras", [-0.2, -0.1, 0, 0.1, 0.2],
                                                "sens_opex", [-0.2, -0.1, 0, 0.1, 0.2], "TIR", s)
        if a.sensibilidades:
            for nombre, df in hojas.items():
                print(f"\n=== {nombre} ===")
                print(df.to_string(float_format=lambda x: f"{x:,.4f}" if abs(x) < 10 else f"{x:,.0f}"))
    if a.excel:
        with pd.ExcelWriter(a.excel) as w:
            pd.DataFrame([asdict(s)]).T.rename(columns={0: "Valor"}).to_excel(w, sheet_name="Supuestos")
            pd.DataFrame([r.metricas()]).T.rename(columns={0: "Valor"}).to_excel(w, sheet_name="Resultados")
            r.flujo.T.to_excel(w, sheet_name="Flujo")
            for nombre, df in hojas.items():
                df.to_excel(w, sheet_name=nombre[:31])
        print(f"\nExportado a {a.excel}")


if __name__ == "__main__":
    main()

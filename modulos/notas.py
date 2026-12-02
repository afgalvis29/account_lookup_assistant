"""
NOTAS MANUALES — calcula el valor exacto que se digita en SISCOM (Facturación → Notas manuales).

Idea (caso 9001-26, cuenta 70000000):
  - Tarifas (tarifas) entrega un DIFERENCIAL MENSUAL por concepto (ej. TLU julio -1.234,56).
  - Una factura NO coincide con el mes: la 2608 del ciclo E-16 va del 19-jul al 18-ago
    (13 días de julio + 18 de agosto).
  - Por eso cada factura lleva una línea por cada mes que toca:
        valor = diferencial del mes / días del mes × días de ese mes dentro de la factura
  - Control: la nota (crédito) no puede ser mayor a lo que se cobró en ese concepto en esa factura.

Entradas posibles:
  a) El Excel de Tarifas ("Estructura ajustes_Usuarios_UrbaRur ...xlsx").
  b) Valores digitados a mano (solicitudes del equipo).
Salida: Excel "Notas a cargar" + cálculo + controles, y la fecha en que el ajuste sale en la factura (Agenda).
"""
import calendar
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .datos import MESES_EN

# Concepto del archivo de Tarifas -> (texto a buscar en el encabezado, columna del plano para saber cuánto se cobró)
CONCEPTOS = {
    "TBL": (r"TBL", "COMP_TBL"),
    "TRT": (r"TRT", "COMP_TRT"),
    "TLU": (r"TLU", "COMP_TLU"),
    "TCCS": (r"TCCS", "COMP_TCS"),                         # ❓ confirmar que TCCS = TCS del plano
    "TCS no aprovechable": (r"No\s*Aprov", "COMP_TCS18"),   # = TCS18
    "TCS aprovechable": (r"Aprov\s*-", "COMP_TCS12"),       # ❓ confirmar TCS12
    "TDF": (r"TDF", "COMP_TDF"),
    "TTL": (r"TTL", "COMP_TTL"),
    "TVIAT": (r"TVIAT", "COMP_TVIAT"),
    "Taprov": (r"Taprov", "COMP_TRA"),
    "Descuento de calidad": (r"Descuento", None),
}
CODIGOS_TARIFA_RURAL = {"2", "12", "14"}


# ---------------------------------------------------------------- utilidades
def fecha_plano(txt):
    """'19-JUN-26' -> date(2026, 6, 19)."""
    d, m, a = str(txt).strip().split("-")
    return date(2000 + int(a[-2:]), int(MESES_EN[m.upper()]), int(d))


def nombre_mes(aamm):
    meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
             "noviembre", "diciembre"]
    return f"{meses[int(aamm[2:]) - 1]} 20{aamm[:2]}"


def dias_por_mes(ini: date, fin: date):
    """Días (inclusive) de cada mes calendario dentro de [ini, fin] -> {'2606': 12, '2607': 18}."""
    out = {}
    d = ini
    while d <= fin:
        ult = date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])
        hasta = min(ult, fin)
        out[f"{d.year % 100:02d}{d.month:02d}"] = (hasta - d).days + 1
        d = date(hasta.year + (hasta.month == 12), hasta.month % 12 + 1, 1)
    return out


def dias_del_mes(aamm):
    return calendar.monthrange(2000 + int(aamm[:2]), int(aamm[2:]))[1]


def _num(x):
    try:
        return float(str(x).replace(",", "."))
    except ValueError:
        return 0.0


# ---------------------------------------------------------------- entrada: archivo de Tarifas
def leer_tarifas(ruta):
    """Devuelve una tabla: cuenta | mes (AAMM) | concepto | diferencial | ajustar_subsidio (S/N)."""
    ruta = Path(str(ruta).strip().strip('"'))
    wb = load_workbook(ruta, data_only=True)
    filas = []
    for ws in wb:
        enc = None
        for r in ws.iter_rows(min_row=1, max_row=10):
            textos = [str(c.value or "") for c in r]
            if any(t.strip() == "Año" for t in textos) and any(t.strip() == "Mes" for t in textos):
                enc = {i: t for i, t in enumerate(textos)}
                fila_enc = r[0].row
                break
        if not enc:
            continue
        i_cta = 0
        i_ano = next(i for i, t in enc.items() if t.strip() == "Año")
        i_mes = next(i for i, t in enc.items() if t.strip() == "Mes")
        i_sub = next((i for i, t in enc.items() if re.search(r"ajuste\s+Subsidio", t, re.I)), None)
        cols = {}
        for i, t in enc.items():
            if not t.startswith("Diferencial") and not t.startswith("Descuento"):
                continue
            for nombre, (patron, _) in CONCEPTOS.items():   # "No Aprov" se revisa antes que "Aprov"
                if nombre not in cols.values() and re.search(patron, t, re.I):
                    cols[i] = nombre
                    break
        for r in ws.iter_rows(min_row=fila_enc + 1, values_only=True):
            cta, ano, mes = r[i_cta], r[i_ano], r[i_mes]
            if not re.fullmatch(r"\d{5,10}", str(cta or "").strip()) or not ano or not mes:
                continue                                          # filas de cálculos sueltos debajo de la tabla
            aamm = f"{int(ano) % 100:02d}{int(str(mes).strip()):02d}"
            for i, concepto in cols.items():
                v = _num(r[i]) if r[i] not in (None, "") else 0
                if v:
                    filas.append({"cuenta": str(cta).strip(), "mes": aamm, "concepto": concepto, "diferencial": v,
                                  "ajustar_subsidio": str(r[i_sub] or "").strip().upper() if i_sub is not None else ""})
    if not filas:
        raise ValueError(f"No encontré diferenciales en {ruta.name}. ¿Es el formato estándar de Tarifas?")
    return limpiar_repetidos(pd.DataFrame(filas))


def limpiar_repetidos(aj):
    """Tarifas a veces copia la misma fila dos veces (ej. 70000000 en el 11-11-26). Si es idéntica se deja una sola;
    si el mismo mes/concepto trae DOS valores distintos, se para: hay que preguntarle cuál es."""
    clave = ["cuenta", "mes", "concepto"]
    rep = aj[aj.duplicated(clave, keep=False)]
    if rep.empty:
        return aj
    distintos = rep.groupby(clave)["diferencial"].nunique()
    distintos = distintos[distintos > 1]
    if not distintos.empty:
        txt = ", ".join(f"{c} {nombre_mes(m)} {k}" for c, m, k in distintos.index)
        raise ValueError(f"El Excel de Tarifas trae dos valores distintos para: {txt}. Pregúntale cuál es el bueno.")
    n = len(aj) - len(aj.drop_duplicates(clave))
    for c, g in rep.groupby("cuenta"):
        print(f"   ♻️  {c}: venía repetida en el Excel de Tarifas ({len(g) // 2} fila(s) de más). Se usa una sola vez.")
    return aj.drop_duplicates(clave).reset_index(drop=True)


def facturas_cubiertas(fact, meses_tarifas):
    """Facturas cuyos días caen TODOS en meses que Tarifas calculó = las facturas que él calculó.
    -> (periodos elegidos, avisos de facturas que solo tocan parte de esos meses)."""
    elegidos, parciales = [], []
    for _, fa in fact.iterrows():
        dpm = dias_por_mes(fa["_ini"], fa["_fin"])
        dentro = [m for m in dpm if m in meses_tarifas]
        if dentro and len(dentro) == len(dpm):
            elegidos.append(fa["FACG_PERIODO"])
        elif dentro:
            parciales.append(fa["FACG_PERIODO"])
    return sorted(set(elegidos)), sorted(set(parciales) - set(elegidos))


# ---------------------------------------------------------------- facturas de la cuenta
def facturas_cuenta(datos, cuenta):
    """Facturas (tipo 1) y notas ya facturadas (tipo 2) de la cuenta, una fila por factura."""
    f = datos.facturas
    f = f[f["SRVS_SUSCRIPCION"] == str(cuenta)].copy()
    if f.empty:
        return f, f
    comp = [c for c in f.columns if c.startswith("COMP_")]
    clave = ["TIPO_FACTURACION", "FACG_NUMERO"]
    otras = [c for c in f.columns if c not in comp and c not in clave]
    g = f.groupby(clave, as_index=False).agg({**{c: "sum" for c in comp}, **{c: "first" for c in otras}})
    return g[g["TIPO_FACTURACION"] == "1"], g[g["TIPO_FACTURACION"] == "2"]


# ---------------------------------------------------------------- cálculo
def calcular(datos, ajustes, periodos=None, motivo="tipo de población", mensual=True):
    """ajustes: tabla cuenta | mes | concepto | diferencial (de leer_tarifas o digitada).
    periodos: lista para todas las cuentas (ej. ['2607','2608']), dict {cuenta: [periodos]} (lo que pide el oficio
              a cada cuenta) o None = AUTOMÁTICO: las facturas que caen completas en los meses que Tarifas calculó.
    mensual=False: el valor ya es el de la factura (no se prorratea); 'mes' es entonces el periodo de la factura.
    Devuelve (lineas, controles, avisos)."""
    lineas, controles, avisos = [], [], []
    for cuenta, aj in ajustes.groupby("cuenta"):
        fact, notas = facturas_cuenta(datos, cuenta)
        if fact.empty:
            avisos.append(f"{cuenta}: no está en los planos de la copia rápida (opción 1 para actualizar).")
            continue
        fact = fact.assign(_ini=fact["FECINIPERIODO"].map(fecha_plano), _fin=fact["FECFINPERIODO"].map(fecha_plano))
        fact = fact.sort_values("_ini")
        meses_tarifas = sorted(aj["mes"].unique())
        usados = {m: 0 for m in meses_tarifas}
        pers = periodos.get(str(cuenta)) if isinstance(periodos, dict) else periodos
        if mensual and not pers:
            pers, parciales = facturas_cubiertas(fact, meses_tarifas)
            for p in parciales:
                avisos.append(f"{cuenta}: la factura {p} toca meses que Tarifas calculó, pero no completa; "
                              "no se incluyó (si la pide el oficio, faltan meses → pedirle a Tarifas).")
            if not pers:
                avisos.append(f"{cuenta}: ninguna factura cae completa en los meses que calculó Tarifas "
                              f"({', '.join(nombre_mes(m) for m in meses_tarifas)}).")
                continue
        for _, fa in fact.iterrows():
            per = fa["FACG_PERIODO"]
            if pers and per not in pers:
                continue
            dpm = {per: None} if not mensual else dias_por_mes(fa["_ini"], fa["_fin"])
            toca = [m for m in dpm if m in usados] if mensual else ([per] if per in usados else [])
            if not toca:
                continue
            if motivo == "tipo de población" and str(fa.get("CODIGO_TARIFA", "")) in CODIGOS_TARIFA_RURAL:
                avisos.append(f"{cuenta}: la factura {per} ({fa['_ini']:%d-%m}→{fa['_fin']:%d-%m}) ya salió RURAL "
                              f"(código {fa['CODIGO_TARIFA']}): no se ajusta.")
                continue
            if mensual:
                faltan = [m for m in dpm if m not in usados]
                for m in faltan:
                    avisos.append(f"{cuenta}: la factura {per} cobra {dpm[m]} días de {nombre_mes(m)} y Tarifas no "
                                  f"dio diferencial de ese mes → PEDIRLE {nombre_mes(m).upper()}.")
            for m in toca:
                if mensual:
                    usados[m] += dpm[m]
                for _, a in aj[aj["mes"] == m].iterrows():
                    dm = dias_del_mes(m) if mensual else None
                    valor = round(a["diferencial"] / dm * dpm[m], 2) if mensual else round(a["diferencial"], 2)
                    lineas.append({
                        "Cuenta": cuenta, "Periodo factura": per, "Factura (plano)": fa["FACG_NUMERO"],
                        "Desde": fa["_ini"], "Hasta": fa["_fin"], "Ciclo": fa["CICL_NOMBRE"],
                        "Concepto": a["concepto"], "Mes del diferencial": nombre_mes(m) if mensual else per,
                        "Diferencial mensual": a["diferencial"] if mensual else None,
                        "Días del mes en la factura": dpm[m] if mensual else None,
                        "Días del mes": dm, "Valor a digitar": valor,
                        "Fórmula": (f"{a['diferencial']:.2f} / {dm} × {dpm[m]}" if mensual else "valor directo"),
                        "Ajustar subsidio (Tarifas)": a.get("ajustar_subsidio", ""),
                    })
        if mensual:
            for m, n in usados.items():
                if n == 0:
                    avisos.append(f"{cuenta}: Tarifas dio diferencial de {nombre_mes(m)}, pero ninguna factura "
                                  f"pedida cobra días de ese mes.")
                elif n < dias_del_mes(m):
                    avisos.append(f"{cuenta}: de {nombre_mes(m)} se ajustan {n} de {dias_del_mes(m)} días "
                                  f"(los demás no están en las facturas pedidas o ya salieron rurales).")
        # control: la nota no supera lo cobrado (factura + notas que ya salieron en el plano para esa factura)
        lc = pd.DataFrame([l for l in lineas if l["Cuenta"] == cuenta])
        if lc.empty:
            continue
        for (per, num, concepto), g in lc.groupby(["Periodo factura", "Factura (plano)", "Concepto"]):
            col = CONCEPTOS[concepto][1]
            fa = fact[fact["FACG_NUMERO"] == num].iloc[0]
            cobrado = float(fa.get(col, 0) or 0) if col else None
            previas = float(notas[notas["FACG_PERIODO"] == per][col].sum()) if col and not notas.empty else 0.0
            nota = round(g["Valor a digitar"].sum(), 2)
            if cobrado is None:
                estado = "❓ sin columna en el plano para comparar"
            elif nota < 0 and abs(nota) > cobrado + previas + 0.005:
                estado = "❌ SUPERA lo cobrado: SISCOM la rechaza. Devolver a Tarifas."
            else:
                estado = "✅ cabe"
            controles.append({"Cuenta": cuenta, "Periodo factura": per, "Concepto": concepto,
                              "Cobrado en la factura": cobrado, "Notas que ya salieron en el plano": previas,
                              "Total de esta nota": nota,
                              "Queda cobrado": None if cobrado is None else round(cobrado + previas + nota, 2),
                              "Control": estado})
            sub = set(g["Ajustar subsidio (Tarifas)"]) - {""}
            if "S" in sub:
                avisos.append(f"{cuenta} {per} {concepto}: Tarifas marcó 'ajustar subsidio = S' pero no trae valor "
                              "de subsidio. Por la regla del empalme solo se carga el concepto. ❓ Confirmar con "
                              "Tarifas si el subsidio se recalcula solo.")
    return pd.DataFrame(lineas), pd.DataFrame(controles), avisos


# ---------------------------------------------------------------- cuándo sale en la factura
def cuando_sale(rutas, ciclo, hoy=None):
    """Primera liquidación de servicio del ciclo desde hoy, según la Agenda de facturación."""
    hoy = hoy or datetime.now()
    agenda = Path(rutas.consultas) / "Agenda facturacion 2026 - consulta.xlsx"
    if not agenda.exists():
        return None
    df = pd.read_excel(agenda, sheet_name=0)
    df = df[(df["Ciclo_SISCOM"].astype(str).str.strip() == str(ciclo).strip())]
    df = df[pd.to_datetime(df["Liquidacion_ASEO (Proveedor TI)"]) >= pd.Timestamp(hoy.date())]
    if df.empty:
        return None
    r = df.sort_values("Liquidacion_ASEO (Proveedor TI)").iloc[0]
    return {"periodo": str(r["Periodo_aseo"]), "liq_aseo": pd.Timestamp(r["Liquidacion_ASEO (Proveedor TI)"]),
            "liq_operador": pd.Timestamp(r["Liquidacion_operador (Comercializadora/Comercializadora 2)"]),
            "pago": pd.Timestamp(r["Pago_oportuno"]), "operador": r["Operador"]}


# ---------------------------------------------------------------- salida
def observacion(motivo, periodo):
    if motivo == "tipo de población":
        return f"Se ejecuta la liquidacion por concepto de cambio de tipo poblacion, periodo {periodo}."
    return f"Se reliquida la facturacion del periodo {periodo} por concepto de {motivo}."


def guardar(carpeta, lineas, controles, avisos, motivo, codigos, fechas):
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / "Notas manuales - valores a cargar.xlsx"
    cargar = lineas.assign(**{"Código SISCOM": lineas["Concepto"].map(lambda c: codigos.get(c, "❓"))})
    cargar["Observación (Adicionar)"] = cargar["Periodo factura"].map(lambda p: observacion(motivo, p))
    a_cargar = cargar[["Cuenta", "Periodo factura", "Código SISCOM", "Concepto", "Mes del diferencial",
                       "Valor a digitar", "Observación (Adicionar)"]]
    calc = cargar.drop(columns=["Observación (Adicionar)"])
    sale = pd.DataFrame([{"Cuenta": c, "Ciclo": f.get("ciclo"), "Sale en la factura": f.get("periodo"),
                          "Liquidación servicio (Proveedor TI)": f.get("liq_aseo"),
                          "Factura del operador": f.get("liq_operador"), "Pago oportuno": f.get("pago")}
                         for c, f in fechas.items() if f])
    with pd.ExcelWriter(ruta, engine="openpyxl") as xw:
        a_cargar.to_excel(xw, sheet_name="Notas a cargar", index=False)
        calc.to_excel(xw, sheet_name="Cálculo", index=False)
        controles.to_excel(xw, sheet_name="Controles", index=False)
        sale.to_excel(xw, sheet_name="Cuándo sale", index=False)
        pd.DataFrame({"Avisos": avisos or ["Sin avisos"]}).to_excel(xw, sheet_name="Avisos", index=False)
    wb = load_workbook(ruta)
    for ws in wb:
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for col in ws.columns:
            largo = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(10, largo + 2), 70)
            for c in col[1:]:
                if isinstance(c.value, (datetime, date)):
                    c.number_format = "DD/MM/YYYY"
                elif isinstance(c.value, float):
                    c.number_format = "#,##0.00"
        ws.freeze_panes = "A2"
    wb.save(ruta)
    return ruta


def mostrar(lineas, controles, avisos, codigos, motivo, fechas):
    print("\n   VALORES PARA DIGITAR EN SISCOM (Facturación → Notas manuales, causal 'gestión empresa')")
    for (cta, per), g in lineas.groupby(["Cuenta", "Periodo factura"]):
        print(f"\n   Cuenta {cta} · periodo inicio = fin = {per}  "
              f"({g['Desde'].iloc[0]:%d-%m-%Y} → {g['Hasta'].iloc[0]:%d-%m-%Y})")
        for _, l in g.iterrows():
            print(f"     {codigos.get(l['Concepto'], '❓'):<24} {l['Mes del diferencial']:<16} "
                  f"{l['Valor a digitar']:>12,.2f}   ({l['Fórmula']})")
        print(f"     Observación: {observacion(motivo, per)}")
    if not controles.empty:
        print("\n   CONTROL (la nota no puede superar lo cobrado):")
        for _, c in controles.iterrows():
            print(f"     {c['Cuenta']} {c['Periodo factura']} {c['Concepto']}: cobrado {c['Cobrado en la factura']:,.2f}"
                  f" | nota {c['Total de esta nota']:,.2f} | {c['Control']}")
    for c, f in fechas.items():
        if f:
            print(f"\n   {c}: sale en la factura {f['periodo']} del ciclo {f['ciclo']} → liquidación servicio "
                  f"{f['liq_aseo']:%d-%m-%Y}, factura {f['operador']} {f['liq_operador']:%d-%m-%Y}, "
                  f"pago oportuno {f['pago']:%d-%m-%Y}. Cargar la nota ANTES de la liquidación de servicio.")
    for a in avisos:
        print(f"   ⚠️  {a}")


def _fechas(rutas, datos, cuentas):
    out = {}
    for c in cuentas:
        cat = datos.catastro
        r = cat[cat["CUENTA_CONTRATO"] == str(c)]
        ciclo = r["CICLO"].iloc[0] if len(r) else None
        f = cuando_sale(rutas, ciclo) if ciclo else None
        if f:
            f["ciclo"] = ciclo
        out[c] = f
    return out


# ---------------------------------------------------------------- menús
def _pedir_periodos():
    t = input("Periodos de factura (ej. 2607,2608) [Enter = AUTOMÁTICO por cuenta, según los meses de Tarifas]: ").strip()
    return [p.strip() for p in re.split(r"[,; ]+", t) if p.strip()] or None


def plan_por_cuenta(datos, aj, periodos_oficio=None):
    """Qué factura va con cada cuenta. Usa el oficio si lo hay; si no, lo deduce de los meses de Tarifas.
    Si los dos existen y no coinciden, avisa (sin cambiar nada)."""
    plan, avisos = {}, []
    for cuenta, g in aj.groupby("cuenta"):
        fact, _ = facturas_cuenta(datos, cuenta)
        if fact.empty:
            continue
        fact = fact.assign(_ini=fact["FECINIPERIODO"].map(fecha_plano), _fin=fact["FECFINPERIODO"].map(fecha_plano))
        auto, _ = facturas_cubiertas(fact, set(g["mes"]))
        ofi = (periodos_oficio or {}).get(str(cuenta))
        plan[cuenta] = ofi or auto
        if ofi and auto and sorted(ofi) != sorted(auto):
            avisos.append(f"{cuenta}: el oficio pide {', '.join(ofi)} y los meses de Tarifas corresponden a "
                          f"{', '.join(auto)}. Se usa lo del oficio; revisa si a Tarifas le faltan meses.")
    return plan, avisos


def _carpeta(rutas, nombre):
    from .salida import carpeta_consulta
    return carpeta_consulta(rutas, "Notas", nombre)


def con_archivo_tarifas(rutas, datos, config, ruta=None, motivo="tipo de población", carpeta=None,
                       periodos_oficio=None):
    """periodos_oficio: {cuenta: [periodos]} leídos del requerimiento (opción 8 → 6). Sin él, se deducen solos."""
    ruta = ruta or input("Arrastra aquí el Excel de Tarifas y pulsa Enter: ")
    if not str(ruta).strip():
        return
    aj = leer_tarifas(ruta)
    print(f"   {aj['cuenta'].nunique()} cuenta(s), meses {', '.join(nombre_mes(m) for m in sorted(aj['mes'].unique()))}, "
          f"conceptos {', '.join(sorted(aj['concepto'].unique()))}")
    plan, avisos_plan = plan_por_cuenta(datos, aj, periodos_oficio)
    print("\n   Facturas a ajustar por cuenta " + ("(del oficio):" if periodos_oficio else "(según los meses de Tarifas):"))
    for c, p in plan.items():
        meses = ", ".join(nombre_mes(m) for m in sorted(aj[aj["cuenta"] == c]["mes"].unique()))
        print(f"     {c}: {', '.join(p) or '—'}   (Tarifas: {meses})")
    for a in avisos_plan:
        print(f"   ⚠️  {a}")
    elegido = _pedir_periodos()
    lineas, controles, avisos = calcular(datos, aj, elegido or plan, motivo)
    avisos = avisos_plan + avisos
    if lineas.empty:
        print("   No salió ninguna línea. Revisa los avisos:")
        for a in avisos:
            print(f"   ⚠️  {a}")
        return
    codigos = getattr(config, "CONCEPTOS_NOTA_SISCOM", {})
    fechas = _fechas(rutas, datos, sorted(lineas["Cuenta"].unique()))
    mostrar(lineas, controles, avisos, codigos, motivo, fechas)
    carpeta = carpeta or _carpeta(rutas, "_".join(sorted(lineas["Cuenta"].unique()))[:30])
    return guardar(carpeta, lineas, controles, avisos, motivo, codigos, fechas)


def a_mano(rutas, datos, config):
    """Solicitudes del equipo: se digitan los valores (mensuales o ya de la factura)."""
    cuenta = input("Cuenta contrato: ").strip()
    if not cuenta:
        return
    motivo = input("Motivo (ej. tipo de población, unidades, estrato) [tipo de población]: ").strip() or "tipo de población"
    modo = input("¿Los valores son MENSUALES (se reparten por días) o ya son el valor de la FACTURA? [M/f]: ")
    mensual = modo.strip().lower() != "f"
    nombres = list(CONCEPTOS)
    print("   Conceptos: " + " · ".join(f"{i + 1}={n}" for i, n in enumerate(nombres)))
    filas = []
    while True:
        t = input("   Concepto (número), mes o periodo AAMM y valor, ej. '3 2607 -1234.56' (Enter = terminar): ").strip()
        if not t:
            break
        try:
            n, m, v = t.split()
            filas.append({"cuenta": cuenta, "mes": m, "concepto": nombres[int(n) - 1], "diferencial": _num(v),
                          "ajustar_subsidio": ""})
        except (ValueError, IndexError):
            print("   No entendí. Escribe: número de concepto, AAMM y valor.")
    if not filas:
        return
    lineas, controles, avisos = calcular(datos, pd.DataFrame(filas), _pedir_periodos(), motivo, mensual)
    if lineas.empty:
        for a in avisos:
            print(f"   ⚠️  {a}")
        return
    codigos = getattr(config, "CONCEPTOS_NOTA_SISCOM", {})
    fechas = _fechas(rutas, datos, [cuenta])
    mostrar(lineas, controles, avisos, codigos, motivo, fechas)
    return guardar(_carpeta(rutas, cuenta), lineas, controles, avisos, motivo, codigos, fechas)


def menu(rutas, datos_fn, config):
    while True:
        print("\n" + "-" * 60 + "\n  NOTAS MANUALES — valores para digitar en SISCOM\n" + "-" * 60)
        print("  1. Con el Excel de Tarifas (diferenciales por mes)")
        print("  2. Digitar los valores a mano (solicitudes del equipo)")
        print("  0. Volver")
        o = input("\nOpción: ").strip().strip('"')
        if o in ("0", ""):
            return
        try:
            if o.lower().endswith((".xlsx", ".xlsm")):
                r = con_archivo_tarifas(rutas, datos_fn(), config, o)
            elif o == "1":
                r = con_archivo_tarifas(rutas, datos_fn(), config)
            elif o == "2":
                r = a_mano(rutas, datos_fn(), config)
            else:
                continue
            if r:
                print(f"\n✅ Excel listo:\n   {r}")
                import os
                if os.name == "nt":
                    os.startfile(r.parent)
        except Exception as e:
            print(f"\n❌ {e}")

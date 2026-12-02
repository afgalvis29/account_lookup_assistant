"""Las consultas: ficha de una cuenta, búsqueda por dirección o nombre, y cruce en lote."""
import re

import pandas as pd

from . import direcciones

ACTIVA = lambda r: r.get("ESTADO") == "S" and r.get("ESTADO_COBRO") == "S"


def limpiar_cuenta(valor):
    s = re.sub(r"\D", "", str(valor or "").split(".")[0])
    return s.lstrip("0") or s


# ---------------------------------------------------------------- facturas de una cuenta
def facturas_de(datos, cuentas, ultimos=None):
    f = datos.facturas
    if f.empty:
        return f
    f = f[f["SRVS_SUSCRIPCION"].isin(cuentas)]
    if f.empty:
        return f
    # un FACG_NUMERO puede venir en varias filas (SECUENCIA): se suman los valores
    num = [c for c in f.columns if f[c].dtype.kind in "fi"]
    txt = [c for c in f.columns if c not in num and c not in ("FACG_NUMERO", "SRVS_SUSCRIPCION", "SECUENCIA")]
    g = f.groupby(["SRVS_SUSCRIPCION", "FACG_NUMERO"], as_index=False).agg({**{c: "sum" for c in num},
                                                                           **{c: "first" for c in txt}})
    g = g.sort_values(["SRVS_SUSCRIPCION", "FACG_PERIODO", "FACG_NUMERO"], ascending=[True, False, False])
    if ultimos:
        per = sorted(g["FACG_PERIODO"].unique(), reverse=True)[:ultimos]
        g = g[g["FACG_PERIODO"].isin(per)]
    return g


def _n(f, c):
    v = f.get(c, 0) if hasattr(f, "get") else 0
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def es_nota(f):
    """En el plano de facturación TIPO_FACTURACION = 1 es la factura del mes y 2 es una NOTA de ajuste
    (reliquidación, anulación...). Ojo: en el CATASTRO ese mismo nombre significa DIRECTA/CONJUNTA."""
    return str(f.get("TIPO_FACTURACION", "1")) == "2"


def resumen_factura(f):
    """Fila del plano -> los conceptos con el nombre que trae la factura."""
    d = {
        "Periodo": f["FACG_PERIODO"], "Tipo": "Nota de ajuste" if es_nota(f) else "Factura",
        "Factura / nota N°": f["FACG_NUMERO"], "Ciclo": f["CICL_NOMBRE"],
        "Desde": f["FECINIPERIODO"], "Hasta": f["FECFINPERIODO"], "Días": f["DIAS_PERIODO"],
        "Dirección facturada": f["PRED_DIRECCION"], "Dirección de envío": f["PRED_DIRENVIO"],
        "Estrato": f["PARM_ESTRATO"], "Clase de uso": f["CLAU_CLASEUSO"],
        "Tipo población (1 urbano, 2 rural)": f.get("TIPO_POBLACION", ""), "Código tarifa": f.get("CODIGO_TARIFA", ""),
        "Uso especial": f.get("PARM_USOESPECIAL", ""), "Frecuencia barrido": f.get("FREC_BARRIDO", ""),
        "UR": f["BASE_UR"], "UR desocupadas": f["UR_DES"], "UNR": f["BASE_UNR"], "UNR desocupadas": f["UNR_DES"],
        "Periodo desocupado": f["PERIODODESOCUPADO"] or "N",
        "Servicio servicio": _n(f, "VALOR_VIG_ACTUAL_PERIODO_RES") + _n(f, "VALOR_VIG_ACTUAL_PERIODO_NRES"),
        "Subsidio": _n(f, "SUBSIDIO_PERIODO_RES") + _n(f, "SUBSIDIO_PERIODO_NRES"),
        "Contribución": _n(f, "CONTRIBCION_PERIODO_RES") + _n(f, "CONTRIBCION_PERIODO_NRES"),
        "Cargo fijo x desocupado (ajuste tarifa julio)": _n(f, "DEVOLUCIONES"),
        "Otros ajustes / descuentos": _n(f, "OTROS_AJUSTES") + _n(f, "OTROS_DESCUENTOS") + _n(f, "DESCUENTO_CALIDAD"),
        "Notas crédito": _n(f, "OTROS_NUEVOS_CREDITOS"), "Notas débito": _n(f, "OTROS_NUEVOS_DEBITOS"),
        "Servicios especiales": _n(f, "SERVICIOS_ESPECIALES"),
        "Recargo por no pago": _n(f, "RECARGOS_NUEVOS_RES") + _n(f, "RECARGOS_NUEVOS_NRES"),
        "Deudas anteriores": _n(f, "DEUDA_CAPITAL_MESES_ANT_RES") + _n(f, "DEUDA_CAPITAL_MESES_ANT_NRES")
                             + _n(f, "DEUDA_INT_MESES_ANT"),
        "Cuota financiación / diferido": _n(f, "CUOTA_FINANCIACION"), "Ajuste a la decena": _n(f, "AJUSTE_DECENA"),
        "Total factura": _n(f, "FACG_VALRTOTAL"), "Último pago": _n(f, "PAGOVALOR"), "Fecha pago": f["PAGOFECHA"],
    }
    from .datos import COMPONENTES
    for k, nombre in COMPONENTES.items():
        d[f"  {nombre}"] = _n(f, f"COMP_{k}")
    return d


# ---------------------------------------------------------------- factura explicada (¿suma o resta?)
# En el plano cada valor YA trae su signo: positivo = SUMA a la factura, negativo = RESTA.
# El total de la factura es la suma directa de estos conceptos (comprobado: 99,99 % de las facturas de 2609).
CONCEPTOS = [
    ("Cargo del servicio del periodo", ("VALOR_VIG_ACTUAL_PERIODO_RES", "VALOR_VIG_ACTUAL_PERIODO_NRES"),
     "Lo que cuesta el servicio del mes: barrido, limpieza urbana, recolección, disposición, etc. "
     "(el detalle está más abajo y YA está incluido aquí)."),
    ("Subsidio", ("SUBSIDIO_PERIODO_RES", "SUBSIDIO_PERIODO_NRES"),
     "Descuento que paga el Distrito a los estratos 1, 2 y 3."),
    ("Contribución", ("CONTRIBCION_PERIODO_RES", "CONTRIBCION_PERIODO_NRES"),
     "Cobro adicional a estratos 5 y 6 y a comercios/industrias; con eso se pagan los subsidios."),
    ("Cargo fijo x desocupado", ("DEVOLUCIONES",),
     "OJO: aunque dice 'cargo', es un DESCUENTO. Es el ajuste de tarifa de julio 2026 (hasta $206,65 por "
     "unidad, según los días facturados) y se aplicó a TODAS las cuentas, ocupadas o no."),
    ("Notas crédito", ("OTROS_NUEVOS_CREDITOS",),
     "Ajuste A FAVOR del usuario cargado en este periodo (reliquidación, corrección de un cobro)."),
    ("Notas débito", ("OTROS_NUEVOS_DEBITOS",),
     "Ajuste EN CONTRA del usuario (se le cobra algo que faltó)."),
    ("Descuentos / ajustes", ("OTROS_DESCUENTOS", "DESCUENTO_CALIDAD", "OTROS_AJUSTES"),
     "Otros descuentos (por ejemplo, por calidad del servicio) o ajustes."),
    ("Servicios especiales", ("SERVICIOS_ESPECIALES",), "Servicios aparte del servicio normal (ej. recolección especial)."),
    ("Recargo por no pago", ("RECARGOS_NUEVOS_RES", "RECARGOS_NUEVOS_NRES"),
     "Intereses por no pagar a tiempo."),
    ("Deuda de meses anteriores", ("DEUDA_CAPITAL_MESES_ANT_RES", "DEUDA_CAPITAL_MESES_ANT_NRES"),
     "Lo que quedó sin pagar de facturas anteriores."),
    ("Intereses de meses anteriores", ("DEUDA_INT_MESES_ANT",), "Intereses que venían de antes."),
    ("Cuota de financiación", ("CUOTA_FINANCIACION",), "Cuota de un acuerdo de pago (deuda diferida)."),
    ("Ajuste a la decena", ("AJUSTE_DECENA",),
     "Redondeo para que el total quede en decenas: sube o baja unos pocos pesos."),
]


def _efecto(v):
    if abs(v) < 0.005:
        return "—"
    return "➕ SUMA (sube la factura)" if v > 0 else "➖ RESTA (baja la factura)"


def _por_que(nombre, v, f, r):
    """Por qué ESTA cuenta tiene ese concepto (en palabras simples)."""
    estrato = str(f.get("PARM_ESTRATO", "") or (r or {}).get("ESTRATO", ""))
    unidades = _n(f, "BASE_UR") + _n(f, "BASE_UNR")
    if nombre == "Subsidio" and v:
        return f"La cuenta es estrato {estrato}: le toca subsidio."
    if nombre == "Contribución" and v:
        return f"Estrato {estrato} / clase de uso {f.get('CLAU_CLASEUSO', '')}: le toca pagar contribución."
    if nombre == "Cargo fijo x desocupado" and v and unidades:
        return f"{_plata_txt(abs(v) / unidades)} por unidad ({unidades:g} unidades, {f.get('DIAS_PERIODO', '')} días)."
    if nombre == "Cargo del servicio del periodo" and str(f.get("PERIODODESOCUPADO") or "N") == "S":
        return f"Periodo desocupado: {f.get('UR_DES', 0)} UR y {f.get('UNR_DES', 0)} UNR desocupadas pagan solo lo fijo."
    if nombre == "Deuda de meses anteriores" and v:
        return "Si pagó el mes pasado y esto no baja, puede ser un pago no aplicado: revisar recaudo."
    return ""


def explicar_factura(f, r=None):
    """Fila del plano -> tabla para entender la factura: concepto, valor, si SUMA o RESTA, qué es y por qué."""
    from .datos import COMPONENTES
    filas, suma = [], 0.0
    nota = es_nota(f)
    for nombre, campos, que_es in CONCEPTOS:
        v = sum(_n(f, c) for c in campos)
        suma += v
        if abs(v) < 0.005 and nombre != "Cargo del servicio del periodo":
            continue
        filas.append({"Concepto (como sale en la factura)": nombre, "Valor": round(v, 2), "¿Suma o resta?": _efecto(v),
                      "Qué es": que_es, "En esta cuenta": _por_que(nombre, v, f, r)})
    total = _n(f, "FACG_VALRTOTAL")
    cuadra = abs(suma - total) <= 1
    filas.append({"Concepto (como sale en la factura)": "TOTAL A PAGAR" if not nota else "TOTAL DE LA NOTA",
                  "Valor": round(total, 2), "¿Suma o resta?": "",
                  "Qué es": ("Suma de todo lo de arriba (con su signo)." if cuadra else
                             f"OJO: lo de arriba suma {_plata_txt(suma)} y el total dice {_plata_txt(total)}. "
                             "Hay un concepto que el plano no trae: revisar la factura en PDF."),
                  "En esta cuenta": ("Nota de ajuste: negativo = se le abona al usuario; positivo = se le cobra más."
                                     if nota else "")})
    filas.append({"Concepto (como sale en la factura)": "", "Valor": None, "¿Suma o resta?": "", "Qué es": "",
                  "En esta cuenta": ""})
    filas.append({"Concepto (como sale en la factura)": "DETALLE del cargo del servicio (ya está sumado arriba)",
                  "Valor": None, "¿Suma o resta?": "", "Qué es": "", "En esta cuenta": ""})
    explic = {"TBL": "Barrer calles y espacio público. A lo RURAL no se le cobra.",
              "TLU": "Corte de césped, poda de árboles, lavado de áreas públicas. A lo RURAL se le cobra muy poco (~$30).",
              "TRT": "Recoger la basura y llevarla. Depende de las toneladas.",
              "TDF": "Llevar la basura al relleno (Doña Juana).", "TTL": "Tratar los lixiviados del relleno.",
              "TRA": "Aprovechamiento (reciclaje).", "TCS": "Comercialización: facturar y atender al usuario.",
              "TVIAT": "Por confirmar con facturación.", "TCS12": "Por confirmar con facturación.",
              "TCS18": "Por confirmar con facturación."}
    for k, nombre in COMPONENTES.items():
        v = _n(f, f"COMP_{k}")
        if abs(v) >= 0.005:
            filas.append({"Concepto (como sale en la factura)": f"   {nombre}", "Valor": round(v, 2),
                          "¿Suma o resta?": "(incluido en el servicio)", "Qué es": explic.get(k, ""),
                          "En esta cuenta": ""})
    return filas, cuadra


def explicar_corto(f):
    """Una línea por concepto para la pantalla."""
    filas, cuadra = explicar_factura(f)
    out = []
    for x in filas:
        if x["Valor"] is None or str(x["¿Suma o resta?"]).startswith("(incluido"):
            continue
        signo = "+" if "SUMA" in x["¿Suma o resta?"] else "−" if "RESTA" in x["¿Suma o resta?"] else \
            "=" if x["Concepto (como sale en la factura)"].startswith("TOTAL") else " "
        out.append(f"      {signo} {x['Concepto (como sale en la factura)']:<32} {_plata_txt(x['Valor']):>14}")
    if not cuadra:
        out.append("      ⚠ no cuadra con el total: revisar el PDF de la factura")
    return out


# ---------------------------------------------------------------- alertas
def alertas(datos, r, facturas, config):
    """Lista de (nivel, texto). nivel: 'revisar' o 'info'."""
    a = []
    if r.get("ESTADO") != "S" or r.get("ESTADO_COBRO") != "S":
        a.append(("revisar", f"Cuenta con estado {r.get('ESTADO')} y estado de cobro {r.get('ESTADO_COBRO')}: "
                             "no está activa para cobro."))
    if direcciones.incompleta(r.get("DIRECCION")):
        a.append(("revisar", f"La dirección en catastro está incompleta ('{r.get('DIRECCION')}')."))
    for d in duplicados(datos, r):
        a.append(("revisar", f"Misma unidad con otra cuenta: {d['CUENTA_CONTRATO']} ({d['TIPO_FACTURACION']}, "
                             f"{d['DIRECCION']}, estado {d['ESTADO']}/{d['ESTADO_COBRO']}). Posible doble facturación."))
    pos = posibles_de(datos, r) if r.get("DIR_APTO") else []
    if len(pos):
        a.append(("info", f"Hay {len(pos)} cuenta(s) con la misma torre y apto en otra dirección cercana o del mismo "
                          "conjunto. Verifica si es el mismo inmueble (hoja 'Posible misma unidad')."))
    marcado = (r.get("UHD") not in ("", "0")) or (r.get("UNHD") not in ("", "0")) or \
              (r.get("INIDCAPREDIODESOC") not in ("", "0"))
    if marcado:
        a.append(("info", f"Catastro la marca como desocupada (UR desocupadas {r.get('UHD') or 0}, "
                          f"UNR desocupadas {r.get('UNHD') or 0}, indicador {r.get('INIDCAPREDIODESOC') or '-'})."))
    # --- tipo de población rural
    rural = str(r.get("TIPO_POBLACION", "")).upper().startswith("RUR")
    if rural and str(r.get("MICROBARRIDO") or "0") not in ("", "0"):
        a.append(("revisar", f"Es RURAL pero tiene microruta de barrido {r.get('MICROBARRIDO')}: hay que retirarla "
                             "(a lo rural no se le presta barrido)."))
    # --- uso especial
    uso = str(r.get("USO_ESPECIAL") or "")
    if "SIN APORTE" in uso.upper():
        a.append(("revisar", "Tiene uso especial 'Sin Aporte'. La Auditoría externa pidió retirarlo cuando no hay norma que "
                             "lo respalde (caso 80000000): revisa si procede y si hay que ajustar la contribución."))
    elif uso:
        a.append(("info", f"Uso especial en catastro: {uso}."))
    # --- dirección incompleta: la única fuente es la factura de Comercializadora
    if direcciones.incompleta(r.get("DIRECCION")):
        if r.get("TIPO_FACTURACION") == "CONJUNTA" and r.get("CUENTA_FAC_CONJUNTA"):
            a.append(("revisar", f"Para confirmar la dirección hay que pedir a Comercializadora la factura de la cuenta "
                                 f"{r.get('CUENTA_FAC_CONJUNTA')} (no hay otra fuente). Queda en la lista "
                                 "'Pedir factura Comercializadora' para mandar varias juntas."))
        else:
            a.append(("revisar", "La cuenta es DIRECTA (no tiene factura de Comercializadora): la dirección se confirma con "
                                 "visita o con el usuario."))
    if not facturas.empty:
        u = facturas[~facturas.apply(es_nota, axis=1)].iloc[0] if (~facturas.apply(es_nota, axis=1)).any() \
            else facturas.iloc[0]
        # notas de ajuste ya cargadas
        for _, n in facturas[facturas.apply(es_nota, axis=1)].iterrows():
            a.append(("info", f"Nota de ajuste N° {n['FACG_NUMERO']} sobre el periodo {n['FACG_PERIODO']} por "
                              f"{_plata_txt(_n(n, 'FACG_VALRTOTAL'))} (aparece en el plano {n.get('PLANO', '')})."))
        # rural facturada con tarifa urbana -> reliquidar la limpieza urbana
        if rural:
            ref = datos.estado.get("rural_tlu", {})
            total = 0.0
            det = []
            for _, x in facturas[~facturas.apply(es_nota, axis=1)].iterrows():
                unidades = _n(x, "BASE_UR") + _n(x, "BASE_UNR")
                if unidades <= 0:
                    continue
                tlu_u = _n(x, "COMP_TLU") / unidades
                rur = ref.get(x.get("PLANO", ""), {}).get(x["FECINIPERIODO"])
                if rur is None:
                    vals = list(ref.get(x.get("PLANO", ""), {}).values())
                    rur = sorted(vals)[len(vals) // 2] if vals else None
                if rur is not None and tlu_u > 5 * rur + 100:
                    dif = round((tlu_u - rur) * unidades, 2)
                    total += dif
                    det.append(f"{x['FACG_PERIODO']}: {_plata_txt(dif)}")
            if det:
                a.append(("revisar", "Es RURAL pero se le cobró 'Limpieza urbana' con tarifa URBANA: reliquidar con "
                                     f"tarifa rural (nota manual 'Reliquidación tipo población'). Estimado antes de "
                                     f"subsidio/contribución: {', '.join(det)} (total {_plata_txt(total)})."))
        # deuda que no baja aunque paga
        normales = facturas[~facturas.apply(es_nota, axis=1)]
        deudas = [round(_n(x, "DEUDA_CAPITAL_MESES_ANT_RES") + _n(x, "DEUDA_CAPITAL_MESES_ANT_NRES")) for _, x in normales.iterrows()]
        pagos = [_n(x, "PAGOVALOR") for _, x in normales.iterrows()]
        if len(deudas) >= 2 and deudas[0] > 0 and len(set(deudas[:3])) == 1 and min(pagos[:3]) > 0:
            a.append(("revisar", f"La deuda anterior se queda fija en {_plata_txt(deudas[0])} aunque la persona paga "
                                 "cada mes: posible pago revertido o no aplicado. Revisar recaudo (movimientos de pago "
                                 "en SISCOM) y conciliar con Comercializadora."))
        if marcado and (u["PERIODODESOCUPADO"] or "N") != "S":
            a.append(("revisar", f"Está marcada desocupada en catastro, pero la factura {u['FACG_PERIODO']} "
                                 "no aplicó periodo desocupado."))
        dev = facturas[facturas["DEVOLUCIONES"] != 0]
        for _, f in dev.iterrows():
            unidades = max(int(float(f["BASE_UR"] or 0)) + int(float(f["BASE_UNR"] or 0)), 1)
            por_unidad = abs(f["DEVOLUCIONES"]) / unidades
            valor = f"{f['DEVOLUCIONES']:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            texto = f"Factura {f['FACG_PERIODO']} trae devoluciones/ajustes por ${valor}"
            if por_unidad <= config.AJUSTE_JULIO_UNIDAD + 0.05:
                texto += (f": es el ajuste de tarifa de julio 2026 (hasta $206,65 por unidad, proporcional a los "
                          "días facturados). En la factura sale con el nombre 'Cargo fijo x desocupado', "
                          "pero NO es la tarifa de desocupado: se le aplicó a todas las cuentas, ocupadas o no.")
            a.append(("info", texto))
        if direcciones.partes(u["PRED_DIRECCION"])["clave"] != r.get("DIR_CLAVE"):
            a.append(("info", f"La dirección de la factura ('{u['PRED_DIRECCION']}') no es igual a la de catastro."))
    elif datos.periodos:
        a.append(("info", f"No tiene facturas en los planos cargados ({', '.join(datos.periodos)})."))
    return a


def _plata_txt(v):
    return ("-" if v < 0 else "") + f"${abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def duplicados(datos, r):
    """Otras cuentas con EXACTAMENTE la misma dirección base + torre + apto (doble cuenta casi segura)."""
    if not r.get("DIR_APTO"):
        return []
    m = datos.por(("DIR_TORRE", "DIR_APTO"), (r["DIR_TORRE"], r["DIR_APTO"]))
    m = m[(m["DIR_CLAVE"] == r["DIR_CLAVE"]) & (m["CUENTA_CONTRATO"] != r["CUENTA_CONTRATO"])]
    return m.to_dict("records")


def _coord(x):
    try:
        v = float(x)
        return v if v != 0 else None
    except (TypeError, ValueError):
        return None


def posibles_misma_unidad(datos, torre, apto, x0=None, y0=None, nombres=(), excluir=(), metros=200):
    """Misma torre y apto con OTRA dirección, cerca (<200 m) o del mismo propietario/conjunto. Para revisar."""
    if not apto:
        return datos.catastro.iloc[0:0]
    m = datos.por(("DIR_TORRE", "DIR_APTO"), (torre, apto))
    m = m[~m["CUENTA_CONTRATO"].isin(excluir)].copy()
    if m.empty:
        return m
    ox = pd.to_numeric(m["COORDENADAX"], errors="coerce").replace(0, float("nan"))
    oy = pd.to_numeric(m["COORDENADAY"], errors="coerce").replace(0, float("nan"))
    m["Distancia (m)"] = (((ox - x0) ** 2 + (oy - y0) ** 2) ** 0.5 * 111000).round(0) if x0 and y0 else float("nan")
    nombres = {n for n in nombres if n}
    ok = (m["Distancia (m)"] <= metros) | m["NOMBRE"].isin(nombres)
    return m[ok].sort_values("Distancia (m)")


def posibles_de(datos, r):
    base = datos.por(("DIR_CLAVE",), r["DIR_CLAVE"])
    nombres = set(base["NOMBRE"].value_counts().head(2).index)
    excl = {r["CUENTA_CONTRATO"]} | {d["CUENTA_CONTRATO"] for d in duplicados(datos, r)}
    p = posibles_misma_unidad(datos, r.get("DIR_TORRE"), r.get("DIR_APTO"), _coord(r.get("COORDENADAX")),
                              _coord(r.get("COORDENADAY")), nombres, excl)
    return p[p["DIR_CLAVE"] != r["DIR_CLAVE"]]


def vecinos(datos, r, n=10):
    """Cuentas en las mismas coordenadas exactas (sirve para direcciones incompletas)."""
    if not _coord(r.get("COORDENADAX")):
        return datos.catastro.iloc[0:0]
    m = datos.por(("COORDENADAX", "COORDENADAY"), (r["COORDENADAX"], r["COORDENADAY"]))
    m = m[m["CUENTA_CONTRATO"] != r["CUENTA_CONTRATO"]]
    return m.head(n)


# ---------------------------------------------------------------- consultas
def ficha(datos, cuenta, config):
    cuenta = limpiar_cuenta(cuenta)
    c = datos.catastro
    fila = c[(c["CUENTA_CONTRATO"] == cuenta) | (c["SUSCRIPTOR"] == cuenta)]
    fact = facturas_de(datos, [cuenta], config.PERIODOS_EN_FICHA)
    if fila.empty:
        return {"cuenta": cuenta, "existe": False, "facturas": fact, "alertas": [("revisar",
                "La cuenta no existe en el catastro de Regional A.")], "catastro": None, "vecinos": c.iloc[0:0], "duplicados": [], "posibles": c.iloc[0:0]}
    r = fila.iloc[0].to_dict()
    return {"cuenta": cuenta, "existe": True, "catastro": r, "facturas": fact,
            "alertas": alertas(datos, r, fact, config),
            "vecinos": vecinos(datos, r) if direcciones.incompleta(r.get("DIRECCION")) else datos.catastro.iloc[0:0],
            "duplicados": duplicados(datos, r), "posibles": posibles_de(datos, r)}


def buscar_direccion(datos, texto):
    """Busca por dirección. Devuelve (coincidencias, resumen por torre, partes de lo buscado)."""
    q = direcciones.partes(texto)
    c = datos.catastro
    m = datos.por(("DIR_CLAVE",), q["clave"])
    if m.empty and len(q["clave"]) >= 6:                                   # tolera placa con más dígitos
        m = c[c["DIR_CLAVE"].str.startswith(q["clave"])]
    resumen = (m.groupby("DIR_TORRE").agg(Unidades=("CUENTA_CONTRATO", "size"),
                                          Activas=("ESTADO", lambda s: (s == "S").sum()),
                                          Directa=("TIPO_FACTURACION", lambda s: (s == "DIRECTA").sum()),
                                          Conjunta=("TIPO_FACTURACION", lambda s: (s == "CONJUNTA").sum()))
               .reset_index().rename(columns={"DIR_TORRE": "Torre"}) if not m.empty else pd.DataFrame())
    exacta = m
    if q["torre"]:
        exacta = exacta[exacta["DIR_TORRE"] == q["torre"]]
    if q["apto"]:
        exacta = exacta[exacta["DIR_APTO"] == q["apto"]]
    posibles = c.iloc[0:0]
    if exacta.empty and q["apto"]:
        x0 = pd.to_numeric(m["COORDENADAX"], errors="coerce").replace(0, float("nan")).median() if not m.empty else None
        y0 = pd.to_numeric(m["COORDENADAY"], errors="coerce").replace(0, float("nan")).median() if not m.empty else None
        nombres = set(m["NOMBRE"].value_counts().head(2).index) if not m.empty else set()
        posibles = posibles_misma_unidad(datos, q["torre"], q["apto"], x0, y0, nombres)
    return {"buscado": q, "todas": m, "exacta": exacta, "torres": resumen, "posibles": posibles}


def buscar_nombre(datos, texto, limite=2000):
    t = re.sub(r"\s+", " ", str(texto).upper()).strip()
    c = datos.catastro
    return c[c["NOMBRE"].str.upper().str.contains(re.escape(t), na=False)].head(limite)


def cruzar_lote(datos, tabla, col_cuenta=None, col_dir=None, config=None):
    """Cruza una lista (DataFrame) contra catastro y el último plano. Devuelve la tabla enriquecida."""
    c = datos.catastro.set_index("CUENTA_CONTRATO")
    filas = []
    for _, x in tabla.iterrows():
        r = None
        if col_cuenta:
            cta = limpiar_cuenta(x[col_cuenta])
            if cta in c.index:
                r = c.loc[cta]
                r = (r.iloc[0] if isinstance(r, pd.DataFrame) else r).to_dict()
                r["CUENTA_CONTRATO"] = cta
        elif col_dir:
            b = buscar_direccion(datos, x[col_dir])["exacta"]
            if len(b) == 1:
                r = b.iloc[0].to_dict()
        filas.append(r)
    fact = facturas_de(datos, [r["CUENTA_CONTRATO"] for r in filas if r], getattr(config, "PERIODOS_EN_FICHA", 4))
    normales = fact[~fact.apply(es_nota, axis=1)] if not fact.empty else fact
    ult = normales.drop_duplicates("SRVS_SUSCRIPCION").set_index("SRVS_SUSCRIPCION") if not normales.empty else None
    out = []
    for (_, x), r in zip(tabla.iterrows(), filas):
        base = x.to_dict()
        if not r:
            base.update({"¿En catastro?": "No", "Alertas": "No se encontró en catastro" +
                         (" (dirección con 0 o varias coincidencias)" if col_dir else "")})
            out.append(base)
            continue
        f = fact[fact["SRVS_SUSCRIPCION"] == r["CUENTA_CONTRATO"]]
        al = alertas(datos, r, f, config)
        base.update({"¿En catastro?": "Sí", "Cuenta catastro": r["CUENTA_CONTRATO"], "Nombre catastro": r["NOMBRE"],
                     "Dirección catastro": r["DIRECCION"], "Barrio": r["BARRIO"],
                     "Clase de uso": r["DESCRIPCION_TIPOPRODUCTOR"], "UR": r["UH"], "UNR": r["UNH"],
                     "Estado": r["ESTADO"], "Estado cobro": r["ESTADO_COBRO"], "Ciclo": r["CICLO"],
                     "Tipo facturación": r["TIPO_FACTURACION"], "Cuenta Comercializadora": r["CUENTA_FAC_CONJUNTA"],
                     "Fecha ingreso": r["FECHA_INGRESO"], "Coord X": r["COORDENADAX"], "Coord Y": r["COORDENADAY"]})
        if ult is not None and r["CUENTA_CONTRATO"] in ult.index:
            u = ult.loc[r["CUENTA_CONTRATO"]]
            base.update({"Último periodo": u["FACG_PERIODO"], "Total última factura": u["FACG_VALRTOTAL"],
                         "Dirección facturada": u["PRED_DIRECCION"]})
        base["Alertas"] = " | ".join(t for n, t in al if n == "revisar")
        base["Notas"] = " | ".join(t for n, t in al if n == "info")
        out.append(base)
    return pd.DataFrame(out)


# ---------------------------------------------------------------- revisión de todo el catastro
def revision_general(datos):
    """Busca en TODO el catastro y el último plano los casos que la Auditoría externa suele observar."""
    c = datos.catastro
    activa = (c["ESTADO"] == "S") & (c["ESTADO_COBRO"] == "S")
    rural = c["TIPO_POBLACION"].str.upper().str.startswith("RUR")
    hojas = {}
    hojas["Rural con barrido"] = c[activa & rural & ~c["MICROBARRIDO"].isin(["", "0"])]
    hojas["Uso especial Sin Aporte"] = c[c["USO_ESPECIAL"].str.upper().str.contains("SIN APORTE", na=False)]
    marcado = (~c["INIDCAPREDIODESOC"].fillna("").isin(["", "0"])) | (pd.to_numeric(c["UHD"], errors="coerce").fillna(0) > 0)
    if datos.periodos:
        per = datos.periodos[-1]
        f = datos.facturas
        f = f[(f["PLANO"] == per) & (f["TIPO_FACTURACION"] == "1")]
        des = f.drop_duplicates("SRVS_SUSCRIPCION", keep="last").set_index("SRVS_SUSCRIPCION")["PERIODODESOCUPADO"]
        m = c[activa & marcado].copy()
        m["Desocupado en " + per] = m["CUENTA_CONTRATO"].map(des).fillna("Sin factura").replace("", "N")
        hojas[f"Desocupado sin aplicar {per}"] = m[m["Desocupado en " + per].isin(["N"])]
        ref = datos.estado.get("rural_tlu", {}).get(per, {})
        if ref:
            vals = sorted(ref.values())
            mediana = vals[len(vals) // 2]
            u = pd.to_numeric(f["BASE_UR"], errors="coerce").fillna(0) + pd.to_numeric(f["BASE_UNR"], errors="coerce").fillna(0)
            f = f.assign(tlu_u=f["COMP_TLU"] / u.where(u > 0))
            sosp = set(f[f["tlu_u"] > 5 * mediana + 100]["SRVS_SUSCRIPCION"])
            r = c[activa & rural & c["CUENTA_CONTRATO"].isin(sosp)].copy()
            hojas[f"Rural con tarifa urbana {per}"] = r
    inc = c[activa & c["DIRECCION"].map(direcciones.incompleta)]
    hojas["Dirección incompleta"] = inc
    return hojas

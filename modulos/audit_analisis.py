"""Analiza un requerimiento de la Auditoría externa contra el catastro y los planos, y propone la respuesta.

Cada tipo devuelve un dict con:
  parrafos  : [(tipo, texto)]  tipo 'p' = párrafo, 'v' = viñeta, 't' = subtítulo en negrilla
              lo que va entre [corchetes] sale RESALTADO en amarillo en el Word: es lo que tú debes confirmar
  hojas     : {"nombre": DataFrame}  para el Excel de revisión (solo para ti)
  anexo     : (título, DataFrame) o None  -> el anexo que se radica con el oficio
  pendientes: ["lo que falta hacer antes de enviar"]
  resumen   : [líneas para el correo a Jefe]
"""
import re
from collections import Counter

import pandas as pd

from . import buscador

PARAMETROS = [("BARRIDO", "frecuencia de barrido"), ("RECOLECCION", "frecuencia de recolección"),
              ("PUERTAAPUERTA", "puerta a puerta"), ("MICRORECOLECCION", "microruta de recolección"),
              ("MICRORECOLECCION_PICO", "microruta de recolección pico"), ("MICROBARRIDO", "microruta de barrido"),
              ("MICROCONTENERIZACION", "microruta de contenerización"),
              ("MICROCONTENERIZACION_PICO", "microruta de contenerización pico")]
NUMEROS = ["cero", "una", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez"]


def vacio(v):
    return str(v if v is not None else "").strip().lstrip("0") in ("", ".", "NAN", "nan")


def en_letras(n):
    return f"{NUMEROS[n]} ({n})" if n < len(NUMEROS) else f"{n}"


def lista_y(items):
    items = [str(i) for i in items]
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " y " + items[-1]


def _moda(serie):
    vals = [str(v).strip() for v in serie if not vacio(v)]
    if not vals:
        return "", 0, 0
    v, n = Counter(vals).most_common(1)[0]
    return v, n, len(vals)


def _rurales(r):
    return str(r.get("TIPO_POBLACION", "")).upper().startswith("RUR")


def _filas(datos, cuentas):
    c = datos.catastro
    m = c[c["CUENTA_CONTRATO"].isin(cuentas)].drop_duplicates("CUENTA_CONTRATO")
    faltan = [x for x in cuentas if x not in set(m["CUENTA_CONTRATO"])]
    return m, faltan


def _conjunto(grupo):
    """Nombre del conjunto: el NOMBRE que más se repite en el predio (si parece de conjunto)."""
    n = grupo["NOMBRE"].value_counts()
    nombre = n.index[0] if len(n) else ""
    return nombre.title() if re.search(r"CONJUNTO|EDIFICIO|AGRUPACION|RESIDENCIAL|URBANIZACION", nombre) else ""


def _soporte(df, extra=()):
    cols = ["CUENTA_CONTRATO", "NOMBRE", "DIRECCION", "BARRIO", "CODIGO_BARRIO", "ESTADO", "ESTADO_COBRO",
            "FECHA_INGRESO", "TIPO_POBLACION", "MANZANA", "LOTE"] + [p for p, _ in PARAMETROS] + list(extra)
    return df[[c for c in cols if c in df.columns]]


def tabla_cuentas(datos, cuentas, config):
    """Catastro + alertas de cada cuenta (para la hoja de revisión)."""
    m, faltan = _filas(datos, cuentas)
    filas = []
    fact = buscador.facturas_de(datos, list(m["CUENTA_CONTRATO"]), config.PERIODOS_EN_FICHA)
    for _, r in m.iterrows():
        f = fact[fact["SRVS_SUSCRIPCION"] == r["CUENTA_CONTRATO"]] if not fact.empty else fact
        al = buscador.alertas(datos, r.to_dict(), f, config)
        filas.append({**_soporte(pd.DataFrame([r])).iloc[0].to_dict(),
                      "Alertas": " | ".join(t for _, t in al)})
    for x in faltan:
        filas.append({"CUENTA_CONTRATO": x, "Alertas": "NO está en el catastro actual"})
    return pd.DataFrame(filas)


# ============================================================ por predio (manzana/lote y parámetros)
def _por_predio(datos, m, campos, pedidas):
    """Para cada cuenta pedida, los valores de las DEMÁS unidades del mismo predio (misma dirección base)."""
    grupos, propuesta = {}, []
    for clave, g in m.groupby("DIR_CLAVE"):
        todas = datos.por(("DIR_CLAVE",), clave)
        ref = todas[~todas["CUENTA_CONTRATO"].isin(pedidas)]
        ref_ok = ref[~ref[campos[0]].map(vacio)]
        valores = {c: _moda(ref_ok[c]) for c in campos}
        sin_cobro = ref[ref[campos[0]].map(vacio) & (ref["ESTADO_COBRO"] != "S")]
        grupos[clave] = {"base": base_texto(g["DIRECCION"].iloc[0]), "cuentas": list(g["CUENTA_CONTRATO"]),
                         "conjunto": _conjunto(todas), "barrio": g["BARRIO"].iloc[0],
                         "codigo_barrio": _moda(ref_ok["CODIGO_BARRIO"])[0] if "CODIGO_BARRIO" in ref_ok else "",
                         "referencias": len(ref_ok), "valores": valores, "sin_cobro_sin_dato": len(sin_cobro)}
        for _, r in g.iterrows():
            propuesta.append({"Cuenta contrato": r["CUENTA_CONTRATO"], "Nombre": r["NOMBRE"],
                              "Dirección": r["DIRECCION"], "Predio (dirección base)": base_texto(g["DIRECCION"].iloc[0]),
                              **{f"{c} actual": r.get(c, "") for c in campos},
                              **{f"{c} asignado": valores[c][0] for c in campos},
                              "Unidades del predio usadas de referencia": len(ref_ok)})
    return grupos, pd.DataFrame(propuesta)


def base_texto(direccion):
    """'CL 235 A 54 52 TO 4 AP 304' -> 'CL 235 A 54 52' (tal como está escrito en el catastro)."""
    d = re.sub(r"\s+", " ", str(direccion or "")).strip()
    return re.split(r"\s(?:TO|AP|IN|CA|CS|LC|BQ|MZ|OF|PI|ET|UN|ED|BG|PQ)\s", d + " ", maxsplit=1)[0].strip()


def _nombre_grupo(g):
    return f"{g['conjunto']} ({g['base']})" if g["conjunto"] else f"Predio {g['base']}"


def _vecinos_barrido(datos, r, metros=300):
    """Microruta de barrido más común de las cuentas URBANAS cercanas que sí la tienen."""
    x0, y0 = buscador._coord(r.get("COORDENADAX")), buscador._coord(r.get("COORDENADAY"))
    if not x0 or not y0:
        return "", 0
    c = datos.catastro
    dx = (pd.to_numeric(c["COORDENADAX"], errors="coerce") - x0) * 111000
    dy = (pd.to_numeric(c["COORDENADAY"], errors="coerce") - y0) * 111000
    cerca = c[((dx ** 2 + dy ** 2) ** 0.5 <= metros) & ~c["MICROBARRIDO"].map(vacio)
              & ~c["TIPO_POBLACION"].str.upper().str.startswith("RUR")]
    v, n, _ = _moda(cerca["MICROBARRIDO"])
    return v, n


def parametros(datos, req, config):
    pedidas = req["cuentas_anexo"] or req["cuentas_texto"]
    barrido = [c for c in req["cuentas_texto"] if c not in req["cuentas_anexo"]] if req["cuentas_anexo"] else []
    if not req["cuentas_anexo"]:
        barrido = [c for c in req["cuentas_texto"] if any("barrido" in s.lower() and c in s for s in req["solicitudes"])]
        pedidas = [c for c in pedidas if c not in barrido]
    campos = [p for p, _ in PARAMETROS]
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    corte = req["corte"] or "[corte]"
    intro = (f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa solicita asignar los "
             f"parámetros operativos a {len(pedidas)} cuentas contrato activas y con cobro básico del catastro de "
             f"suscriptores con corte a {corte}")
    if barrido:
        intro += f", así como el parámetro de barrido a {en_letras(len(barrido))} cuentas contrato"
    out["parrafos"].append(("p", intro + ", nos permitimos informar lo siguiente:"))
    filas_anexo = []
    if pedidas:
        m, faltan = _filas(datos, pedidas)
        grupos, prop = _por_predio(datos, m, campos, set(pedidas) | set(barrido))
        out["hojas"]["Propuesta parámetros"] = prop
        nconj = sum(1 for g in grupos.values() if g["conjunto"])
        if barrido:
            out["parrafos"].append(("t", f"Parámetros operativos ({len(pedidas)} cuentas contrato)"))
        if nconj == len(grupos):
            out["parrafos"].append(("p", f"Las {len(pedidas)} cuentas contrato corresponden a unidades de "
                                         f"{'un conjunto residencial' if nconj == 1 else f'{en_letras(nconj)} conjuntos residenciales'}"
                                         f" del barrio {m['BARRIO'].mode().iloc[0].title()}, así:"))
        else:
            out["parrafos"].append(("p", f"Las {len(pedidas)} cuentas contrato se ubican en los siguientes predios:"))
        refs = []
        for clave, g in grupos.items():
            v = g["valores"]
            if not g["referencias"]:
                out["parrafos"].append(("v", f"{_nombre_grupo(g)}: {len(g['cuentas'])} cuenta(s) contrato. "
                                             "[NO HAY OTRAS UNIDADES DEL PREDIO CON PARÁMETROS: PEDIRLOS A OPERACIONES]"))
                out["pendientes"].append(f"{_nombre_grupo(g)}: no hay de dónde copiar los parámetros. Pedirlos a "
                                         "Operaciones.")
                continue
            partes = [f"frecuencia de barrido {v['BARRIDO'][0]}", f"frecuencia de recolección {v['RECOLECCION'][0]}",
                      f"microruta de recolección {v['MICRORECOLECCION'][0]}"
                      + (f" (pico {v['MICRORECOLECCION_PICO'][0]})" if v["MICRORECOLECCION_PICO"][0] else "")]
            mb, nmb, _ = v["MICROBARRIDO"]
            if mb:
                # Regla de Facturación (27-oct-2026): se toma la microruta del mismo conjunto, sin confirmar con Operaciones
                partes.append(f"microruta de barrido {mb}")
            else:
                vb, nb = _vecinos_barrido(datos, m[m["DIR_CLAVE"] == clave].iloc[0])
                partes.append(f"microruta de barrido [{vb or '?'} — CONFIRMAR CON OPERACIONES]")
                out["pendientes"].append(f"{_nombre_grupo(g)}: las demás unidades NO tienen microruta de barrido. "
                                         f"Las cuentas urbanas cercanas usan la {vb or '(ninguna)'} ({nb} cuentas a menos "
                                         "de 300 m). Confirmar con Operaciones antes de cargar.")
                v["MICROBARRIDO"] = (f"{vb} (confirmar)" if vb else "", 0, 0)
            if v["MICROCONTENERIZACION"][0]:
                partes.append(f"microruta de contenerización {v['MICROCONTENERIZACION'][0]}")
            out["parrafos"].append(("v", f"{_nombre_grupo(g)}: {len(g['cuentas'])} cuenta"
                                         f"{'s' if len(g['cuentas']) > 1 else ''} contrato, a la"
                                         f"{'s' if len(g['cuentas']) > 1 else ''} que se asignaron "
                                         f"{lista_y(partes)}."))
            refs.append(f"{g['referencias']} cuentas de {g['conjunto'] or 'el predio ' + g['base']}")
            if g["sin_cobro_sin_dato"]:
                out["pendientes"].append(
                    f"OJO (no va en el oficio): en {_nombre_grupo(g)} hay {g['sin_cobro_sin_dato']} unidades más SIN "
                    "parámetros que todavía no tienen cobro. Cuando se activen, la Auditoría externa las va a pedir: "
                    "conviene cargarles los mismos parámetros de una vez.")
            for c in g["cuentas"]:
                filas_anexo.append({"Cuenta contrato": c, "Predio": g["base"], "Conjunto": g["conjunto"],
                                    **{n.capitalize(): v[p][0] for p, n in PARAMETROS}})
        if refs:
            out["parrafos"].append(("p", "Los parámetros asignados corresponden a los registrados en el catastro de "
                                         f"suscriptores para las demás unidades de cada copropiedad ({lista_y(refs)}), "
                                         "toda vez que las unidades de un mismo conjunto se ubican sobre el mismo predio "
                                         "y son atendidas por las mismas microrutas."))
        for x in faltan:
            out["pendientes"].append(f"La cuenta {x} no está en el catastro actual: revisar.")
    if barrido:
        mb, faltan = _filas(datos, barrido)
        out["parrafos"].append(("t", f"Parámetro de barrido ({en_letras(len(barrido))} cuentas contrato)"))
        rur = mb[mb.apply(lambda r: _rurales(r), axis=1)]
        urb = mb[~mb.index.isin(rur.index)]
        if len(rur):
            out["parrafos"].append(("p", f"Las cuentas contrato N° {lista_y(rur['CUENTA_CONTRATO'])} se encuentran "
                                         "clasificadas actualmente con tipo de población rural [CONFIRMAR FECHA Y MOTIVO "
                                         "DE LA RECLASIFICACIÓN], razón por la cual no les aplica el parámetro de barrido, "
                                         "al igual que a las demás cuentas contrato rurales del catastro de suscriptores."))
            out["pendientes"].append(f"Confirmar por qué {lista_y(rur['CUENTA_CONTRATO'])} hoy son RURALES (a la fecha "
                                     "de corte de la Auditoría externa eran urbanas) y desde cuándo.")
            for _, r in rur.iterrows():
                filas_anexo.append({"Cuenta contrato": r["CUENTA_CONTRATO"], "Predio": base_texto(r["DIRECCION"]),
                                    "Conjunto": "", "Observación": "Tipo de población RURAL: no aplica barrido"})
        props = []
        for _, r in urb.iterrows():
            ref = datos.por(("DIR_CLAVE",), r["DIR_CLAVE"])
            ref = ref[~ref["CUENTA_CONTRATO"].isin(barrido)]
            v, n, _ = _moda(ref["MICROBARRIDO"])
            fuente = f"{n} de {len(ref)} unidades del mismo predio"
            if not v:
                v, n = _vecinos_barrido(datos, r)
                fuente = f"{n} cuentas urbanas a menos de 300 m"
            props.append((r["CUENTA_CONTRATO"], v, fuente))
            filas_anexo.append({"Cuenta contrato": r["CUENTA_CONTRATO"], "Predio": base_texto(r["DIRECCION"]),
                                "Conjunto": "", "Microruta de barrido": v, "Observación": f"Tomada de {fuente}"})
        if props:
            # Regla de Facturación (27-oct-2026): microruta del mismo conjunto. Solo se confirma si el conjunto no tiene.
            del_conjunto = all(v and "predio" in f for _, v, f in props)
            valores = sorted({v or "?" for _, v, _ in props})
            txt = (f"A las cuentas contrato N° {lista_y([c for c, _, _ in props])}, clasificadas con tipo de población "
                   f"urbana, se les asignó la microruta de barrido "
                   + (f"{lista_y(valores)}, la misma de las demás unidades del conjunto." if del_conjunto
                      else f"[{lista_y(valores)} — CONFIRMAR CON OPERACIONES]."))
            out["parrafos"].append(("p", txt))
            if not del_conjunto:
                out["pendientes"].append("Microruta de barrido propuesta para " +
                                         "; ".join(f"{c}: {v or '?'} ({f})" for c, v, f in props) +
                                         ". El conjunto no tiene: confirmar con Operaciones.")
        for x in faltan:
            out["pendientes"].append(f"La cuenta {x} no está en el catastro actual: revisar.")
    out["parrafos"].append(("p", "La actualización fue incorporada en el SISCOM el [FECHA DEL CARGUE]."))
    out["pendientes"].insert(0, "Cargar los parámetros del anexo en SISCOM (o pedírselo a quien los carga) y poner la "
                                "fecha del cargue en el oficio.")
    out["anexo"] = ("Anexo parámetros operativos", pd.DataFrame(filas_anexo))
    out["anexo_linea"] = (f"Relación de cuentas contrato con la asignación de parámetros operativos "
                          f"({len(filas_anexo)} registros).")
    out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, list(pedidas) + list(barrido), config)
    return out


def manzana_lote(datos, req, config):
    pedidas = req["cuentas_anexo"] or req["cuentas_texto"]
    campos = ["MANZANA", "LOTE", "CODIGO_BARRIO"]
    m, faltan = _filas(datos, pedidas)
    grupos, prop = _por_predio(datos, m, campos, set(pedidas))
    out = {"parrafos": [], "hojas": {"Propuesta manzana y lote": prop}, "anexo": None, "pendientes": [],
           "resumen": []}
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"solicita asignar los códigos de manzana y lote a {len(pedidas)} cuentas contrato "
                                 f"activas y con cobro básico del catastro de suscriptores con corte a "
                                 f"{req['corte'] or '[corte]'}, nos permitimos informar lo siguiente:"))
    out["parrafos"].append(("p", f"Las {len(pedidas)} cuentas contrato corresponden a las siguientes unidades, así:"))
    refs, filas = [], []
    for g in grupos.values():
        v = g["valores"]
        if not v["MANZANA"][0]:
            out["parrafos"].append(("v", f"{_nombre_grupo(g)}: {len(g['cuentas'])} cuenta(s) contrato. [NO HAY "
                                         "OTRAS UNIDADES DEL PREDIO CON MANZANA Y LOTE: CONSULTAR CATASTRO DISTRITAL]"))
            out["pendientes"].append(f"{_nombre_grupo(g)}: no hay de dónde copiar manzana y lote.")
            continue
        out["parrafos"].append(("v", f"{_nombre_grupo(g)}: {len(g['cuentas'])} cuenta(s) contrato, a las que se asignó "
                                     f"la manzana {v['MANZANA'][0]} y el lote {v['LOTE'][0]}."))
        refs.append(f"{g['referencias']} cuentas de {g['conjunto'] or 'el predio ' + g['base']}")
        for c in g["cuentas"]:
            filas.append({"Cuenta contrato": c, "Predio": g["base"], "Conjunto": g["conjunto"],
                          "Código barrio": v["CODIGO_BARRIO"][0], "Manzana": v["MANZANA"][0], "Lote": v["LOTE"][0]})
    if refs:
        out["parrafos"].append(("p", "Los códigos asignados corresponden a los registrados en el catastro de suscriptores "
                                     f"para las demás unidades de cada copropiedad ({lista_y(refs)}), toda vez que las "
                                     "unidades de un mismo conjunto se ubican sobre el mismo predio."))
    out["parrafos"].append(("p", "La actualización fue incorporada en el SISCOM mediante el cargue de novedades masivas "
                                 "el [FECHA DEL CARGUE]."))
    out["pendientes"].insert(0, "Cargar manzana y lote en SISCOM (actualización masiva) y poner la fecha en el oficio.")
    for x in faltan:
        out["pendientes"].append(f"La cuenta {x} no está en el catastro actual: revisar.")
    out["anexo"] = ("Anexo manzana y lote", pd.DataFrame(filas))
    out["anexo_linea"] = (f"Relación de cuentas contrato con asignación de código de manzana y lote "
                          f"({len(filas)} registros).")
    out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, pedidas, config)
    return out


def _plata(v):
    return f"${v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]


def _vigencia(per):
    per = str(per)
    return f"{MESES[int(per[2:]) - 1]} ({per})" if len(per) == 4 and per[2:].isdigit() else per


def uso_especial(datos, req, config):
    pedidas = req["cuentas_anexo"] or req["cuentas_texto"]
    m, faltan = _filas(datos, pedidas)
    marca = re.search(r"[“\"]([^”\"]+)[”\"]", " ".join(req["solicitudes"]) or req["tema"])
    marca = marca.group(1) if marca else "[uso especial]"
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"solicita retirar la clasificación de uso especial “{marca}” de "
                                 f"{'la cuenta contrato N° ' + pedidas[0] if len(pedidas) == 1 else 'las cuentas contrato N° ' + lista_y(pedidas)}"
                                 " y aplicar los ajustes correspondientes en la facturación, nos permitimos informar "
                                 "lo siguiente:"))
    quedan = datos.catastro[datos.catastro["USO_ESPECIAL"].str.upper().str.contains(marca.upper(), regex=False,
                                                                                     na=False)]
    fact = buscador.facturas_de(datos, list(m["CUENTA_CONTRATO"]))
    filas = []
    for _, r in m.iterrows():
        tiene = marca.upper() in str(r.get("USO_ESPECIAL", "")).upper()
        if tiene:
            out["pendientes"].append(f"La cuenta {r['CUENTA_CONTRATO']} TODAVÍA tiene '{r['USO_ESPECIAL']}' en el "
                                     "catastro: retirarla en SISCOM.")
        out["parrafos"].append(("p", f"Se retiró la marcación de uso especial “{marca}” de la cuenta contrato N° "
                                     f"{r['CUENTA_CONTRATO']}, clasificada como {r['DESCRIPCION_TIPOPRODUCTOR']}, el "
                                     "[FECHA DEL AJUSTE]."))
        f = fact[(fact["SRVS_SUSCRIPCION"] == r["CUENTA_CONTRATO"]) & ~fact.apply(buscador.es_nota, axis=1)] \
            if not fact.empty else fact
        contrib = []
        for _, x in f.sort_values("FACG_PERIODO").iterrows():
            v = buscador._n(x, "CONTRIBCION_PERIODO_RES") + buscador._n(x, "CONTRIBCION_PERIODO_NRES")
            contrib.append((x["FACG_PERIODO"], v))
            filas.append({"Cuenta": r["CUENTA_CONTRATO"], "Periodo": x["FACG_PERIODO"], "Factura": x["FACG_NUMERO"],
                          "Contribución cobrada": v, "Subsidio": buscador._n(x, "SUBSIDIO_PERIODO_RES"),
                          "Total factura": buscador._n(x, "FACG_VALRTOTAL"), "Uso especial en el plano": x.get(
                              "PARM_USOESPECIAL", "")})
        estrato = str(r.get("ESTRATO", ""))
        if contrib and all(v > 0 for _, v in contrib):
            out["parrafos"].append(("p", "En cuanto a la facturación, se verificó que en las vigencias "
                                         f"{lista_y([_vigencia(p) for p, _ in contrib])} se liquidó y cobró la "
                                         f"contribución correspondiente al estrato {estrato}, por valores de "
                                         f"{lista_y([_plata(v) for _, v in contrib])}, respectivamente. Por lo tanto, "
                                         "la marcación no afectó el valor facturado en esas vigencias y no se requieren "
                                         "ajustes adicionales."))
        elif contrib:
            sin = [p for p, v in contrib if v <= 0]
            out["parrafos"].append(("p", f"En las vigencias {lista_y([_vigencia(p) for p in sin])} no se liquidó "
                                         "contribución, por lo que se efectuó el ajuste [DETALLE Y VALOR DEL AJUSTE]."))
            out["pendientes"].append(f"{r['CUENTA_CONTRATO']}: no se cobró contribución en {lista_y(sin)}: cargar el "
                                     "ajuste y poner el valor en el oficio.")
        out["pendientes"].append(f"Revisar la factura del mes en curso de {r['CUENTA_CONTRATO']} (no está en los planos "
                                 "cargados): confirmar que cobró la contribución.")
    otras = quedan[~quedan["CUENTA_CONTRATO"].isin(pedidas)]
    if len(otras):
        out["pendientes"].append(f"OJO: hay {len(otras)} cuenta(s) más con '{marca}' en el catastro: "
                                 f"{', '.join(otras['CUENTA_CONTRATO'].head(10))}.")
    elif len(pedidas) == 1:
        out["parrafos"].append(("p", "No se encontraron otras cuentas del catastro de suscriptores con dicha marcación."))
    out["hojas"]["Contribución por periodo"] = pd.DataFrame(filas)
    out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, pedidas, config)
    out["anexo_linea"] = "No aplica."
    out["pendientes"].insert(0, "Retirar la marcación en SISCOM y poner la fecha en el oficio.")
    return out


def reliquidacion_rural(datos, cuenta):
    """[(periodo, diferencia)] de limpieza urbana cobrada con tarifa urbana a una cuenta rural."""
    f = buscador.facturas_de(datos, [cuenta])
    if f.empty:
        return []
    ref = datos.estado.get("rural_tlu", {})
    out = []
    for _, x in f[~f.apply(buscador.es_nota, axis=1)].sort_values("FACG_PERIODO").iterrows():
        u = buscador._n(x, "BASE_UR") + buscador._n(x, "BASE_UNR")
        if u <= 0:
            continue
        tlu = buscador._n(x, "COMP_TLU") / u
        rur = ref.get(x.get("PLANO", ""), {}).get(x["FECINIPERIODO"])
        if rur is None:
            vals = sorted(ref.get(x.get("PLANO", ""), {}).values())
            rur = vals[len(vals) // 2] if vals else None
        if rur is not None and tlu > 5 * rur + 100:
            out.append((x["FACG_PERIODO"], round((tlu - rur) * u, 2)))
    return out


def _corta(s):
    """La solicitud sin la justificación ('; toda vez que...') y en minúscula inicial."""
    s = re.split(r"[;,]\s*(?:toda vez|teniendo en cuenta|considerando|de conformidad|lo anterior)", s, maxsplit=1)[0]
    return (s[0].lower() + s[1:]).strip(" .") if s else s


def tipo_poblacion(datos, req, config):
    pedidas = req["cuentas_texto"]
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"solicita {'; '.join(_corta(s) for s in req['solicitudes']) or '[RESUMEN]'}"
                                 ", nos permitimos informar lo siguiente:"))
    for s in req["solicitudes"]:
        cuentas = [c for c in pedidas if c in s]
        sn = s.lower()
        m, _ = _filas(datos, cuentas)
        if "barrido" in sn and cuentas:
            ya = m[m["MICROBARRIDO"].map(vacio)]["CUENTA_CONTRATO"].tolist()
            falta = [c for c in cuentas if c not in ya]
            out["parrafos"].append(("t", "Retiro del código de barrido"))
            out["parrafos"].append(("p", f"Se retiró la microruta de barrido de las cuentas contrato N° "
                                         f"{lista_y(cuentas)}, clasificadas con tipo de población rural, el "
                                         "[FECHA DEL AJUSTE]."))
            if falta:
                out["pendientes"].append(f"{lista_y(falta)} TODAVÍA tienen microruta de barrido en el catastro: retirarla.")
            cat = datos.catastro
            otras = cat[cat["TIPO_POBLACION"].str.upper().str.startswith("RUR") & ~cat["MICROBARRIDO"].map(vacio)
                        & ~cat["CUENTA_CONTRATO"].isin(cuentas) & (cat["ESTADO"] == "S") & (cat["ESTADO_COBRO"] == "S")]
            if len(otras):
                out["pendientes"].append(f"Hay {len(otras)} cuenta(s) rurales ACTIVAS más con microruta de barrido: "
                                         f"{', '.join(otras['CUENTA_CONTRATO'].head(15))}. Para tu control: NO van en "
                                         "el oficio (solo se responde lo que pidieron).")
                out["hojas"]["Rurales con barrido"] = _soporte(otras)
        elif "reliquid" in sn and cuentas:
            out["parrafos"].append(("t", "Reliquidación con tarifa rural"))
            for c in cuentas:
                det = reliquidacion_rural(datos, c)
                if det:
                    out["parrafos"].append(("p", f"Cuenta contrato N° {c}: una vez validadas las facturas de "
                                                 f"{lista_y([_vigencia(p) for p, _ in det])}, se confirmó que fueron "
                                                 "liquidadas con tipo de población urbano, aplicando el componente de "
                                                 "limpieza urbana de la tarifa urbana. En consecuencia, se efectuó la "
                                                 "reliquidación con tarifa rural mediante nota manual con la observación "
                                                 "“Reliquidación tipo población”, por la diferencia del componente de "
                                                 "limpieza urbana, así:"))
                    for p, v in det:
                        out["parrafos"].append(("v", f"Vigencia {_vigencia(p)}: [{_plata(v)} — CONFIRMAR VALOR DE LA NOTA]"))
                    out["parrafos"].append(("p", "Los ajustes fueron incorporados en el SISCOM el [FECHA DEL AJUSTE] y se "
                                                 "verán reflejados en la próxima facturación del suscriptor."))
                    out["pendientes"].append(f"Cargar la nota de {c} (estimado: "
                                             f"{', '.join(f'{p} {_plata(v)}' for p, v in det)}; es la diferencia "
                                             "ANTES de subsidio/contribución).")
                else:
                    out["parrafos"].append(("p", f"Cuenta contrato N° {c}: [RESPONDER — en los planos cargados no se "
                                                 "encontró cobro de limpieza urbana con tarifa urbana]"))
        else:
            out["parrafos"].append(("p", f"[RESPONDER: {s}]"))
    out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, pedidas, config)
    out["anexo_linea"] = "No aplica."
    return out


def _pide(req, defecto):
    """La primera solicitud, corta y en minúscula, para el párrafo de entrada ('... solicita revisar ...')."""
    return _corta(req["solicitudes"][0]) if req["solicitudes"] else defecto


def predio_sin_construir(datos, req, config):
    """'Verificación de cuentas con marcación especial Predio Sin Construir' que están activas y con cobro.
    La respuesta depende de una verificación en terreno (¿el predio ya está construido?): el oficio trae las DOS
    opciones en amarillo y tú borras la que no aplica. En el Excel van los datos para decidir."""
    pedidas = req["cuentas_anexo"] or req["cuentas_texto"]
    m, faltan = _filas(datos, pedidas)
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    pide = _pide(req, "revisar la marcación especial de “Predio Sin Construir” y, en caso de que aplique, "
                      "actualizar a no cobro del servicio")
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"solicita {pide}, nos permitimos informar lo siguiente:"))
    for _, r in m.iterrows():
        cta, dirc = r["CUENTA_CONTRATO"], r.get("DIRECCION", "")
        conj = _conjunto(datos.catastro[datos.catastro["NOMBRE"] == r.get("NOMBRE", "")])
        donde = f"ubicado en {dirc}" + (f" ({conj})" if conj else "")
        sigue = "SIN CONSTRUIR" in str(r.get("USO_ESPECIAL", "")).upper()
        desoc = sum(buscador._n(r, c) for c in ("UHD", "UNHD"))
        out["parrafos"].append(("p", f"[OPCIÓN A, si el predio YA está construido: borra esta etiqueta y la opción B] Se verificó que el predio de la cuenta "
                                     f"contrato N° {cta}, {donde}, corresponde a una unidad construida; por lo tanto, se "
                                     "retiró la marcación especial “Predio Sin Construir” el [FECHA DEL AJUSTE] y la "
                                     "cuenta continúa activa y con cobro del servicio."))
        out["parrafos"].append(("p", f"[OPCIÓN B, si el predio NO está construido: borra esta etiqueta y la opción A] Se verificó que el predio de la cuenta "
                                     f"contrato N° {cta}, {donde}, corresponde a un predio sin construir; en "
                                     "consecuencia, se actualizó a no cobro del servicio el [FECHA DEL AJUSTE]."))
        datos_cta = (f"{cta}: estado {r.get('ESTADO', '')}/{r.get('ESTADO_COBRO', '')}, uso especial "
                     f"'{r.get('USO_ESPECIAL', '') or '(ninguno)'}', {r.get('DESCRIPCION_TIPOPRODUCTOR', '')}, "
                     f"ingresó {r.get('FECHA_INGRESO', '')}, unidades desocupadas {desoc:g}"
                     + (f", conjunto {conj}" if conj else ""))
        out["pendientes"].append(f"Decidir: ¿el predio ya está construido? (A) o no (B). Borra la opción que no "
                                 f"aplica. Datos: {datos_cta}.")
        if not sigue:
            out["pendientes"].append(f"{cta}: en el catastro de hoy YA NO tiene la marca 'Predio Sin Construir'.")
    for x in faltan:
        out["pendientes"].append(f"La cuenta {x} NO está en el catastro actual.")
    out["pendientes"].insert(0, "Hacer el ajuste en SISCOM (retirar la marca o pasar a no cobro) y poner la fecha.")
    c = datos.catastro
    otras = c[c["USO_ESPECIAL"].str.upper().str.contains("SIN CONSTRUIR", na=False) & (c["ESTADO"] == "S")
              & (c["ESTADO_COBRO"] == "S") & ~c["CUENTA_CONTRATO"].isin(pedidas)]
    if len(otras):
        out["pendientes"].append(f"Para tu control (NO va en el oficio): hay {len(otras)} cuenta(s) más con 'Predio "
                                 "Sin Construir' activas y con cobro (hoja 'Otras con la marca').")
        out["hojas"]["Otras con la marca"] = _soporte(otras, ["USO_ESPECIAL", "UHD", "UNHD"])
    out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, pedidas, config)
    out["anexo_linea"] = "No aplica."
    return out


def informe_gestion(datos, req, config):
    """Piden cargar (o corregir) una versión de un INFORME DE GESTIÓN en SISCOM ('Gestión de Informes').
    No es un cambio de catastro: el oficio informa que se cargó y en qué fecha. Las cuentas que mencione se
    muestran en el Excel solo para confirmar que el catastro ya está como dicen."""
    pedidas = list(dict.fromkeys(req["cuentas_anexo"] + req["cuentas_texto"]))
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    texto = " ".join(req["solicitudes"])
    pide = _pide(req, "[RESUMEN DE LO QUE SOLICITA]")
    pide = re.sub(r",?\s*dichos ajustes en el", " los ajustes del", pide)
    pide = re.sub(r",?\s*dichos ajustes", " los ajustes solicitados", pide)
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"solicita {pide}, nos permitimos informar lo siguiente:"))
    v = re.search(r"versi[oó]n\s+(\d+)\s+del\s+informe\s+de\s+gesti[oó]n\s+de\s+([a-záéíóú]+\s+de\s+\d{4})", texto, re.I)
    version, mes = (v.group(1), v.group(2)) if v else ("[N°]", "[MES Y AÑO]")
    que = ("los ajustes en el plano georreferenciado de las Estaciones de Clasificación y Aprovechamiento – ECAS y su "
           "reporte de rechazos" if re.search(r"ECAS?\b", texto) else "los ajustes solicitados")
    out["parrafos"].append(("p", f"Se remitió la versión {version} del informe de gestión de {mes} a través del módulo "
                                 f"“Gestión de Informes” del SISCOM el [FECHA DE CARGUE], incorporando {que}, para la "
                                 "revisión y validación técnica de la Auditoría externa."))
    out["pendientes"].insert(0, f"Esto NO se resuelve en catastro: confirma con quien carga los informes de gestión en "
                                f"SISCOM que la versión {version} de {mes} quedó cargada, y pon la fecha de cargue.")
    if pedidas:
        t = tabla_cuentas(datos, pedidas, config)
        m, _ = _filas(datos, pedidas)
        estado = [f"{r['CUENTA_CONTRATO']}: uso especial '{r.get('USO_ESPECIAL', '') or 'ninguno'}'" for _, r in
                  m.iterrows()]
        out["pendientes"].append("Para tu control, el catastro de hoy dice: " + "; ".join(estado) + ".")
        out["hojas"]["Cuentas (catastro hoy)"] = t
    out["anexo_linea"] = "No aplica."
    return out


def generico(datos, req, config):
    pedidas = list(dict.fromkeys(req["cuentas_anexo"] + req["cuentas_texto"]))
    out = {"parrafos": [], "hojas": {}, "anexo": None, "pendientes": [], "resumen": []}
    resumen = f"solicita {_pide(req, '')}" if req["solicitudes"] else "[RESUMEN DE LO QUE SOLICITA]"
    out["parrafos"].append(("p", f"En atención al radicado **{req['radicado']}**, mediante el cual la Auditoría externa "
                                 f"{resumen}, nos permitimos informar lo siguiente:"))
    for s in req["solicitudes"] or ["[lo que pide la Auditoría externa]"]:
        out["parrafos"].append(("v", f"[RESPONDER: {s}]"))
    if pedidas:
        out["hojas"]["Cuentas (catastro hoy)"] = tabla_cuentas(datos, pedidas, config)
    out["pendientes"].append("Este tipo de requerimiento no tiene respuesta automática: redacta los puntos en amarillo.")
    out["anexo_linea"] = "[ANEXOS]"
    return out


ANALIZADORES = {"parametros": parametros, "manzana_lote": manzana_lote, "uso_especial": uso_especial,
                "tipo_poblacion": tipo_poblacion, "predio_sin_construir": predio_sin_construir,
                "informe_gestion": informe_gestion, "generico": generico}

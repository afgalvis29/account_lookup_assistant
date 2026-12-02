"""Pedirle a Tarifas (tarifas) el cálculo para reliquidar por cambio de tipo de población (urbano -> rural).

Se usa en la opción 8 de la Auditoría externa:
  - sola, al crear un requerimiento de tipo de población que pide RELIQUIDAR (opción 1), y
  - a mano para uno ya creado (opción 7).

Qué deja:
  - "Solicitud cálculo tarifario <radicado>.xlsx" en la carpeta del requerimiento:
      hoja "Para Tarifas": una fila por factura (cuenta, periodo, ciclo, desde-hasta, conjunta/directa, código de tarifa
      actual -> nuevo y los días de cada mes que toca).
      hoja "Meses a calcular": cuenta + mes calendario (es lo que Tarifas devuelve: un diferencial por mes).
  - Borrador en Outlook a Tarifas (lvargas@, CC Recepción, Jefe y Jurídica), sobre el hilo del requerimiento si está en
    tu bandeja, con el Excel adjunto (NO se envía solo) + el texto en un .txt.
  - El correo lleva, por cuenta, los datos que Tarifas pidió en el 9001-26: conjunta/directa, codificación 11 a la 12,
    DINC, estrato, clase de uso, unidades, tipo de aforo, ciclo, lo cobrado (TLU y TCS no aprovechable) por factura
    y los meses a calcular.

Reglas (cerebro: "Códigos urbano y rural" y "Notas manuales: prorrateo por días del mes"):
  - Código de tarifa: conjunta 11 -> 12 · conjunta con DINC 13 -> 14 · directa 1 -> 2.
  - Facturas que ya salieron rurales (2, 12 o 14) no se piden.
  - Se piden TODOS los meses calendario que toca cada factura (la 2607 de E-16 también toca junio).
  - Si la cuenta pasó de conjunta a directa en esos periodos, Tarifas también ajusta comercialización (TCS).
"""
import re
from datetime import date

import pandas as pd

from .notas import dias_por_mes, fecha_plano, nombre_mes

NUEVO_CODIGO = {"11": "12", "13": "14", "1": "2"}
YA_RURAL = {"2", "12", "14"}
FACTURACION = {"3": "Conjunta", "4": "Directa"}
MESES = {m: i for i, m in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                      "septiembre", "octubre", "noviembre", "diciembre"], 1)}
ASUNTO = "Cálculo tarifario reliquidación tipo de población – {radicado}"
# Como en el hilo del 9001-26 (30-10-2026): Para Tarifas; CC Recepción, Jefe y Jurídica.
# Se pueden cambiar en config.py -> AUDITORÍA_CORREOS = {..., "tarifas": ..., "tarifas_cc": ...}
CORREO_TARIFAS = "tarifas@empresa.com"
CC_TARIFAS = "recepcion@empresa.com; jefe@empresa.com; juridica@empresa.com"
CLASE = {"01": "residencial", "07": "multiusuario residencial", "08": "multiusuario no residencial",
         "02": "pequeño productor", "05": "gran productor"}


def pide_reliquidar(req):
    return any("reliquid" in s.lower() for s in req.get("solicitudes", []))


def periodos_del_texto(texto):
    """'2607', 'julio de 2026', 'julio y agosto de 2026' -> ['2607', '2608'] (periodos de factura)."""
    t = (texto or "").lower()
    out = set(re.findall(r"\b(2[5-9](?:0[1-9]|1[0-2]))\b", t))
    for grupo, anio in re.findall(r"((?:(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|"
                                  r"noviembre|diciembre)(?:\s*,\s*|\s+y\s+|\s+a\s+)?)+)\s+de\s+(20\d\d)", t):
        for m in re.findall("|".join(MESES), grupo):
            out.add(f"{int(anio) % 100:02d}{MESES[m]:02d}")
    return sorted(out)


def periodos_por_cuenta(texto):
    """Lee cada punto 'Reliquidar ... cuenta(s) X y Y en la(s) vigencia(s) de ... (2609)' del oficio y devuelve
    {cuenta: [periodos]}. Así cada cuenta solo pide SUS periodos (no todos los del oficio)."""
    out = {}
    for seg in re.split(r"(?i)\breliquidar\b", texto or "")[1:]:
        seg = seg.split(";")[0]                     # 'toda vez que…' ya no habla de periodos
        pers = periodos_del_texto(seg)
        for c in re.findall(r"\b\d{8}\b", seg):
            out.setdefault(c, [])
            out[c] = sorted(set(out[c]) | set(pers))
    return {c: p for c, p in out.items() if p}


def _plata(v):
    return f"{float(v or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _unico(valores):
    """['3','3'] -> '3' ; ['3','4'] -> '3 / 4' (si cambió entre facturas)."""
    v = list(dict.fromkeys(str(x) for x in valores if str(x).strip() != ""))
    return " / ".join(v) if v else "❓"


def _clase(cod):
    cod = str(cod or "").strip()
    return CLASE.get(cod[:2], f"clase {cod}") if cod else "❓"


def _num(x, c):
    try:
        return float(x.get(c, 0) or 0)
    except (TypeError, ValueError):
        return 0.0


def _codigo(x):
    return str(x or "").strip().lstrip("0") or ""


def detalle(datos, cuentas, periodos):
    """-> (DataFrame 'Para Tarifas', DataFrame 'Meses a calcular', avisos)."""
    f = datos.facturas
    f = f[f["SRVS_SUSCRIPCION"].isin([str(c) for c in cuentas]) & (f["TIPO_FACTURACION"].astype(str) == "1")]
    if periodos and not isinstance(periodos, dict):
        f = f[f["FACG_PERIODO"].isin(periodos)]
    f = f.drop_duplicates(["SRVS_SUSCRIPCION", "FACG_NUMERO"]).sort_values(["SRVS_SUSCRIPCION", "FACG_PERIODO"])
    filas, meses, avisos = [], {}, []
    for c in cuentas:
        g = f[f["SRVS_SUSCRIPCION"] == str(c)]
        if isinstance(periodos, dict) and periodos.get(str(c)):
            g = g[g["FACG_PERIODO"].isin(periodos[str(c)])]
        if g.empty:
            avisos.append(f"{c}: no hay facturas de esos periodos en los planos cargados.")
            continue
        clases = set(g["CLASE_FACTURACION"].astype(str))
        if {"3", "4"} <= clases:
            avisos.append(f"{c}: pasó de conjunta a directa en esos periodos → Tarifas también ajusta comercialización (TCS).")
        for _, x in g.iterrows():
            cod = _codigo(x.get("CODIGO_TARIFA"))
            if cod in YA_RURAL:
                avisos.append(f"{c} {x['FACG_PERIODO']}: ya salió rural (código {cod}) → no se pide.")
                continue
            nuevo = NUEVO_CODIGO.get(cod)
            if not nuevo:
                avisos.append(f"{c} {x['FACG_PERIODO']}: código de tarifa '{cod}' no reconocido → revisar a mano.")
            ini, fin = fecha_plano(x["FECINIPERIODO"]), fecha_plano(x["FECFINPERIODO"])
            dpm = dias_por_mes(ini, fin) if ini and fin else {}
            filas.append({"Cuenta": str(c), "Factura (periodo)": x["FACG_PERIODO"], "Ciclo": x.get("CICL_NOMBRE", ""),
                          "Desde": f"{ini:%d/%m/%Y}" if ini else "", "Hasta": f"{fin:%d/%m/%Y}" if fin else "",
                          "Facturación": FACTURACION.get(str(x.get("CLASE_FACTURACION")), x.get("CLASE_FACTURACION")),
                          "Código tarifa actual": cod, "Código tarifa nuevo": nuevo or "❓",
                          "DINC": "Sí" if str(x.get("INDICADOR_DINC", "")).strip().upper() == "S" or cod in ("13", "14")
                          else "No (indicador vacío)",
                          "Estrato": x.get("PARM_ESTRATO", ""), "Clase de uso": _clase(x.get("CLAU_CLASEUSO")),
                          "Código clase uso": x.get("CLAU_CLASEUSO", ""),
                          "UR": int(_num(x, "BASE_UR")), "UNR": int(_num(x, "BASE_UNR")),
                          "Tipo aforo": x.get("TIPOAFORO", "❓") or "❓",
                          "TLU cobrado": round(_num(x, "COMP_TLU"), 2),
                          "TCS no aprovechable cobrado": round(_num(x, "COMP_TCS18"), 2),
                          "Meses que toca (días)": " + ".join(f"{nombre_mes(m)} ({d} d)" for m, d in dpm.items())})
            for m, d in dpm.items():
                k = (str(c), m)
                meses.setdefault(k, {"Cuenta": str(c), "Mes": nombre_mes(m), "aamm": m, "Cambio de código": set(),
                                     "Facturas": []})
                meses[k]["Cambio de código"].add(f"{cod} → {nuevo or '❓'}")
                meses[k]["Facturas"].append(f"{x['FACG_PERIODO']} ({d} d)")
    tabla_meses = pd.DataFrame([{**v, "Cambio de código": ", ".join(sorted(v["Cambio de código"])),
                                 "Facturas": ", ".join(v["Facturas"])}
                                for _, v in sorted(meses.items())]).drop(columns="aamm", errors="ignore")
    return pd.DataFrame(filas), tabla_meses, avisos


def _y(lista):
    lista = list(lista)
    return lista[0] if len(lista) == 1 else ", ".join(lista[:-1]) + " y " + lista[-1] if lista else ""


def _fecha_corta(t):
    m = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
    d, mes, _ = t.split("/")
    return f"{int(d)}-{m[int(mes) - 1]}"


def texto_correo(radicado, tabla, meses, avisos_tcs):
    """Mismo contenido que se le dio a Tarifas en el 9001-26: tipo de facturación, codificación, DINC, datos de la
    cuenta (estrato, clase, unidades, aforo, ciclo), lo cobrado por factura y los meses a calcular."""
    cuentas = list(dict.fromkeys(tabla["Cuenta"]))
    bloques = []
    for c in cuentas:
        g = tabla[tabla["Cuenta"] == c]
        fact = _unico(g["Facturación"]).lower()
        cambio = _unico(g["Código tarifa actual"] + " a la " + g["Código tarifa nuevo"])
        dinc = ("Aplica DINC." if (g["DINC"] == "Sí").any() else
                f"No aplica DINC: el indicador está vacío en las facturas de {_y(list(g['Factura (periodo)']))}.")
        ur, unr = _unico(g["UR"]), _unico(g["UNR"])
        unidades = (f"{ur} unidad{'es' if ur not in ('1',) else ''}" if unr == "0"
                    else f"{ur} UR y {unr} UNR")
        aforo = _unico(g["Tipo aforo"])
        aforo = "" if aforo == "❓" else f", aforo tipo {aforo}"
        cobrado = " · ".join(f"{r['Factura (periodo)']}: TLU {_plata(r['TLU cobrado'])} y TCS no aprovechable "
                             f"{_plata(r['TCS no aprovechable cobrado'])}" for _, r in g.iterrows())
        fechas = _y([f"la {r['Factura (periodo)']} va del {_fecha_corta(r['Desde'])} al {_fecha_corta(r['Hasta'])}"
                     for _, r in g.iterrows()])
        mm = meses[meses["Cuenta"] == c]["Mes"].tolist()
        bloques.append(
            f"Cuenta {c}: es {fact} y pasa de la codificación {cambio} (de urbana a rural). {dinc}\n"
            f"Datos de la cuenta: estrato {_unico(g['Estrato'])}, {_unico(g['Clase de uso'])}, {unidades}{aforo}, "
            f"ciclo {_unico(g['Ciclo'])}.\n"
            f"Lo cobrado: {cobrado}.\n"
            f"Facturas a reliquidar: {_y(list(g['Factura (periodo)']))}. "
            f"Meses a calcular: {_y(mm)} ({fechas}).")
    extra = "".join(f"\n{a}" for a in avisos_tcs)
    return ("Hola Tarifas, buen día.\n\n"
            f"Agradezco tu colaboración realizando el cálculo tarifario para la reliquidación de "
            f"{'la cuenta' if len(cuentas) == 1 else 'las cuentas'} {_y(cuentas)} de tarifa "
            f"urbana a tarifa rural (requerimiento de la Auditoría externa {radicado}).\n\n" + "\n\n".join(bloques) + extra +
            "\n\nTe agradezco enviarlo en el formato estándar, con el diferencial mensual por concepto de cada mes. "
            "Ten en cuenta que SISCOM no permite cargar una nota mayor a lo cobrado en el concepto.\n\n"
            "Muchas gracias.")


def crear_borrador(texto, radicado, adjunto, correos=None, asunto_correo=""):
    """Borrador en Outlook (NO se envía). Responde sobre el hilo del requerimiento si está en tu bandeja."""
    import win32com.client
    from .audit_correos import _original, _poner_cuerpo
    c = {"tarifas": CORREO_TARIFAS, "tarifas_cc": CC_TARIFAS, **(correos or {})}
    app = win32com.client.Dispatch("Outlook.Application")
    orig = _original(app.GetNamespace("MAPI"), radicado)
    if orig is not None:
        m = orig.Reply()
        donde = "sobre el hilo del requerimiento"
    else:
        m = app.CreateItem(0)
        m.Subject = f"RE: {asunto_correo}" if asunto_correo else ASUNTO.format(radicado=radicado)
        donde = "correo nuevo (no encontré el hilo en tu bandeja)"
    m.To = c["tarifas"]
    m.CC = c.get("tarifas_cc", "")
    _poner_cuerpo(m, texto)
    m.Attachments.Add(str(adjunto))
    m.Save()
    return f"Borrador a Tarifas en Borradores ({donde}), con el Excel adjunto."


def preparar(datos, req, carpeta, config, cuentas=None, preguntar=True):
    """Arma Excel + borrador. -> (ruta del Excel | None, avisos)."""
    from .salida import _guardar
    cuentas = cuentas or list(dict.fromkeys(req.get("cuentas_texto", []) + req.get("cuentas_anexo", [])))
    if not cuentas:
        return None, ["No encontré cuentas para pedirle el cálculo a Tarifas."]
    texto = " ".join(req.get("solicitudes", [])) or req.get("texto", "")
    por_cuenta = {c: p for c, p in periodos_por_cuenta(texto).items() if c in [str(x) for x in cuentas]}
    propuestos = [] if por_cuenta else periodos_del_texto(texto)
    print(f"\n   Cálculo tarifario para Tarifas — cuentas: {', '.join(cuentas)}")
    periodos = por_cuenta or propuestos
    if por_cuenta:
        print("   Periodos que pide el oficio, por cuenta:")
        for c, p in por_cuenta.items():
            print(f"     {c}: {', '.join(p)}")
    if preguntar:
        t = input(f"   Enter = usar " + ("esos periodos" if por_cuenta else
                  (', '.join(propuestos) if propuestos else "todos los de los planos")) +
                  " · o escribe periodos para TODAS las cuentas (ej. 2607,2608): ").strip()
        if t:
            periodos = [p for p in re.split(r"[,;\s]+", t) if p]
    tabla, meses, avisos = detalle(datos, cuentas, periodos)
    if tabla.empty:
        return None, avisos or ["No salió ninguna factura para pedirle a Tarifas."]
    ruta = carpeta / f"Solicitud cálculo tarifario {req['radicado']}.xlsx"
    _guardar(ruta, {"Para Tarifas": tabla, "Meses a calcular": meses})
    texto = texto_correo(req["radicado"], tabla, meses, [a for a in avisos if "TCS" in a])
    (carpeta / "Correo a Tarifas.txt").write_text(texto, encoding="utf-8")
    print(f"   ✅ {ruta.name}: {len(tabla)} factura(s), {len(meses)} mes(es) a calcular")
    for a in avisos:
        print(f"   ⚠ {a}")
    try:
        print("   ✉ " + crear_borrador(texto, req["radicado"], ruta, getattr(config, "AUDITORÍA_CORREOS", None),
                                     req.get("asunto_correo", "")))
    except Exception as e:
        print(f"   ⚠ No pude crear el borrador en Outlook ({e}). El texto quedó en 'Correo a Tarifas.txt'.")
    return ruta, avisos

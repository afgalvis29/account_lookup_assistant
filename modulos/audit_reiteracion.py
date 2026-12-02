"""Reiteraciones de la Auditoría externa (desde 12-11-2026, casos 9004-26 reitera 9003-26 y la del 9001-26).

Cuando no respondemos a tiempo, la Auditoría externa manda un comunicado NUEVO que "reitera" el original.
Se responden los DOS:
  1. El original, con su respuesta formal (el flujo normal de la opción 8).
  2. La reiteración: un oficio corto que dice que el original ya se respondió, con el número GC y la fecha de
     radicación de esa respuesta, un resumen de lo que se respondió y la copia del oficio adjunta.

Aquí está lo que reconoce la reiteración y arma el texto de su oficio. La carpeta y el seguimiento los maneja
audit_menu (opción 8 → 1, igual que cualquier requerimiento: se arrastra el correo).
"""
import re
from pathlib import Path

RE_RAD_SUELTO = re.compile(r"CONTRATANTE-INT-ZONA\d-\d{3,5}-\s?\d{2}")
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]


def _rad(t):
    return re.sub(r"\s", "", t)


def reiterados(req):
    """Radicados que esta comunicación reitera (vacío si no es reiteración).
    Lo decide el TEMA ('Reiteración comunicado N° CONTRATANTE-INT-9003-26 ...') o el asunto del correo
    ('... Reitera CONTRATANTE-INT-9003-26 ...'). No cuenta su propio radicado."""
    fuentes = [req.get("tema", ""), req.get("asunto_correo", "")]
    out = []
    for f in fuentes:
        f = re.sub(r"\s+", " ", f or "")
        if not re.search(r"\breitera", f, re.I):
            continue
        out += [_rad(x) for x in RE_RAD_SUELTO.findall(f)]
    propio = req.get("radicado", "")
    return [r for r in dict.fromkeys(out) if r != propio]


def fecha_original(req, rad):
    """'... comunicado N° CONTRATANTE-INT-9003-26 radicado el 28 de octubre de 2026 ...' -> '28 de octubre de 2026'."""
    t = re.sub(r"\s+", " ", req.get("texto", ""))
    t = re.sub(r"(ZONA\d-\d{3,5}-)\s(\d{2})", r"\1\2", t)
    m = re.search(re.escape(rad) + r"\s*,?\s*(?:radicad[oa]|de fecha|del)\s*(?:el\s+)?(\d{1,2} de [a-záéíóú]+ de \d{4})",
                  t, re.I)
    return m.group(1) if m else ""


def plazo_inmediato(req):
    """La reiteración pide responder 'de manera inmediata': no trae días hábiles propios."""
    return bool(re.search(r"manera\s+inmediata|inmediat[oa]\s+al\s+recibo", req.get("texto", ""), re.I))


def corto(rad):
    m = re.search(r"ZONA\d-(\d{3,5}-\d{2})", rad)
    return m.group(1) if m else rad


def resumen(parrafos_original):
    """Lo que se respondió en el original, sin el párrafo de entrada ('En atención al radicado ...')."""
    out = []
    for tipo, t in parrafos_original or []:
        if t.startswith(("En atención al radicado", "Respetad")):
            continue
        out.append(t)
    return out


def armar(req, originales):
    """Párrafos, asunto, cierre y anexo del oficio de la reiteración.

    originales: lista de dicts {radicado, fecha_comunicado, gc, fecha_radicacion, parrafos, word}
    Lo que no se sabe sale entre [corchetes] (amarillo en el Word)."""
    pendientes = []
    nombres = []
    for o in originales:
        if not o.get("gc"):
            o["gc_txt"] = f"[GC de la respuesta al {corto(o['radicado'])}]"
            pendientes.append(f"El {corto(o['radicado'])} todavía no tiene consecutivo GC: termínalo primero "
                              f"(opción 2) y luego vuelve a armar esta reiteración.")
        else:
            o["gc_txt"] = o["gc"]
        if o.get("fecha_radicacion"):
            o["fr_txt"] = f"radicado el {o['fecha_radicacion']}"
        else:
            o["fr_txt"] = "radicado el [fecha de radicación]"
            pendientes.append(f"Fecha de radicación del {o['gc_txt']} (respuesta al {corto(o['radicado'])}): "
                              "ponla cuando Radicación lo radique (opción 5 en el original la deja anotada).")
        if not o.get("parrafos"):
            pendientes.append(f"No encontré el oficio de respuesta del {corto(o['radicado'])}: escribe el resumen "
                              "a mano en el Word.")
        nombres.append(o)

    def comunicado(o):
        f = f" del {o['fecha_comunicado']}" if o.get("fecha_comunicado") else ""
        return f"N° **{o['radicado']}**{f}"

    if len(nombres) == 1:
        o = nombres[0]
        entrada = (f"En atención al radicado de la referencia, mediante el cual la Auditoría externa reitera el comunicado "
                   f"{comunicado(o)}, nos permitimos informar que dicho comunicado fue atendido por la Empresa "
                   f"Distrito Capital S.A.S. E.S.P. mediante el oficio N° **{o['gc_txt']}**, {o['fr_txt']}, el cual "
                   "se adjunta a la presente comunicación.")
    else:
        lista = "; ".join(f"el comunicado {comunicado(o)} mediante el oficio N° **{o['gc_txt']}**, {o['fr_txt']}"
                          for o in nombres)
        entrada = (f"En atención al radicado de la referencia, mediante el cual la Auditoría externa reitera varios "
                   f"comunicados, nos permitimos informar que fueron atendidos por la Empresa "
                   f"S.A.S. E.S.P. así: {lista}. Los oficios se adjuntan a la presente comunicación.")
    parrafos = [("p", entrada)]
    for o in nombres:
        quien = f"el oficio N° {o['gc_txt']}" if len(nombres) > 1 else "dicha respuesta"
        res = resumen(o.get("parrafos"))
        if res:
            parrafos.append(("p", f"En {quien} se informó lo siguiente:"))
            parrafos += [("v", t) for t in res]
        else:
            parrafos.append(("p", f"En {quien} se informó: [resumen de la respuesta]"))
    rads = " y ".join(o["radicado"] for o in nombres)
    gcs = " y ".join(o["gc_txt"] for o in nombres)
    varios = len(nombres) > 1
    asunto = (f"Respuesta a la reiteración de{'l' if not varios else ' los'} comunicado{'s' if varios else ''} "
              f"{rads}, atendido{'s' if varios else ''} mediante {'los oficios' if varios else 'el oficio'} {gcs}, "
              f"y solicitud de cierre del requerimiento.")
    cierre = (f"En virtud de lo expuesto y teniendo en cuenta que {'los comunicados' if varios else 'el comunicado'} "
              f"N° {rads} {'fueron atendidos' if varios else 'fue atendido'} mediante "
              f"{'los oficios' if varios else 'el oficio'} N° {gcs}, solicitamos respetuosamente a la Auditoría externa "
              "dar por atendida la presente reiteración y proceder con su cierre.")
    anexo = "; ".join(f"Oficio {o['gc_txt']} (respuesta al comunicado {o['radicado']})" for o in nombres) + "."
    return {"parrafos": parrafos, "asunto": asunto, "cierre": cierre, "anexo_linea": anexo,
            "sin_soporte": True, "pendientes": pendientes, "hojas": {}, "anexo": None}


def respuesta_de(carpeta, fila=None):
    """El oficio de respuesta de la carpeta del original: (word, gc, fecha_radicacion).
    Prefiere el Word que ya tiene consecutivo (GC-2026-0000 ...) sobre el GC-2026-XXXX."""
    fila = fila if fila is not None else {}
    words = [w for w in Path(carpeta).glob("*.docx") if not w.name.startswith("~$") and "Respuesta" in w.name]
    con_gc = [w for w in words if re.match(r"GC-\d{4}-\d{3,6}\b", w.name)]
    word = max(con_gc or words, key=lambda w: w.stat().st_mtime, default=None)
    gc = str(fila.get("Respuesta (GC)", "") or "").strip()
    if not re.fullmatch(r"GC-\d{4}-\d{3,6}", gc):
        m = re.match(r"(GC-\d{4}-\d{3,6})\b", word.name) if word else None
        gc = m.group(1) if m else ""
    fr = str(fila.get("Fecha radicación", "") or "").strip()
    if fr:
        try:
            from datetime import datetime
            d = datetime.strptime(fr[:10], "%d/%m/%Y")
            fr = f"{d.day} de {MESES[d.month - 1]} de {d.year}"
        except ValueError:
            pass
    return word, gc, fr

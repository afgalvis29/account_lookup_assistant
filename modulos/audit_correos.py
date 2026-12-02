"""Los dos correos de cada requerimiento (quedan en Borradores de TU Outlook, no se envían solos):

1. A Jefe y Jurídica: "Proyecto la respuesta al requerimiento ..." con el Word (y el anexo) para que lo apruebe.
   Si el correo original de Recepción está en tu bandeja, se responde sobre ese mismo hilo (RE:).
2. A Radicación: "Radicación respuesta RAD ..." con el Word, el anexo y el requerimiento, para firma del Dr. Cerezo
   y radicación. Envíalo cuando Jefe apruebe.
"""
import html
import re

# Correos (se pueden cambiar en config.py con AUDITORÍA_CORREOS = {...})
CORREOS = {
    "jefe": "jefe@empresa.com",
    "radicacion": "radicacion@empresa.com",
    "recepcion": "recepcion@empresa.com",
    "juridica": "juridica@empresa.com",
    # Jurídica: aprueba junto con Jefe (desde 04-11-2026 van en el correo inicial de aprobación)
    "juridica": "contacto4@empresa.com; contacto@externo.com",
}
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
NUM = {1: "un (1)", 2: "dos (2)", 3: "tres (3)", 4: "cuatro (4)", 5: "cinco (5)", 10: "diez (10)"}


RE_RAD = re.compile(r"CONTRATANTE-INT-ZONA\d-\d{3,5}-\d{2}")


def es_de(radicado, asunto):
    """True si el correo es de ESTE requerimiento. El radicado propio es el PRIMERO del asunto: en
    '... RAD CONTRATANTE-INT-9004-26-ZONA. Reitera CONTRATANTE-INT-9003-26 ...' el correo es del 9004, no del 9003
    (antes el 9003 se confundía con su reiteración y podía borrar sus borradores o responder sobre el hilo que no era)."""
    m = RE_RAD.search(asunto or "")
    return bool(m) and m.group(0) == radicado


def _sin_corchetes(t):
    return re.sub(r"\*\*(.+?)\*\*", r"\1", t)


def _parrafos(x):
    return x["parrafos"] if isinstance(x, dict) else x


def texto_jefe(req, analisis, gc=""):
    L = ["Buen día,", "", f"Proyecto la respuesta{' ' + gc if gc else ''} al requerimiento RAD {req['radicado']}.", "",
         "En donde respondemos resolviendo la solicitud:", ""]
    ps = _parrafos(analisis)
    # el primer párrafo es la entrada ('En atención al radicado...'); en una reiteración ES la respuesta
    for tipo, t in (ps if ps and "reitera" in ps[0][1] else ps[1:]):
        if t.startswith("La actualización fue") or t.startswith("Los ajustes fueron"):
            continue
        L.append(("• " if tipo == "v" else "") + _sin_corchetes(t))
        L.append("")
    if any("[" in t for _, t in _parrafos(analisis)):
        L += ["(Lo que está entre corchetes lo confirmo antes de radicar.)", ""]
    L += ["Quedo pendiente de su aprobación para solicitar la firma y radicación a Radicación.", "", "Cordialmente."]
    return "\n".join(L)


def texto_radicacion(req, analisis, limite, gc="", hay_anexo=None):
    r = req["recibido"]
    plazo = NUM.get(req["plazo_dias"], str(req["plazo_dias"]))
    tema = re.sub(r"^ZONA\s?\d\.?\s*", "", req["tema"]).rstrip(".")
    tema = tema[0].lower() + tema[1:] if tema else "el requerimiento"
    L = ["Buenos días, Radicación", "",
         f"Espero que estés muy bien. Adjunto el oficio{' ' + gc if gc else ''} de respuesta al comunicado RAD "
         f"{req['radicado']} de la "
         f"Auditoría externa (la Auditoría externa), sobre {tema}. La respuesta ya fue revisada y aprobada por la "
         "Dra. Jefe.", ""]
    if hay_anexo is None:
        hay_anexo = isinstance(analisis, dict) and analisis.get("anexo") is not None
    if hay_anexo:
        L += ["Adjunto el documento principal de respuesta y el anexo que debe quedar radicado también.", ""]
    L += [f"Te agradezco mucho si nos colaboras con la radicación una vez cuente con la firma del Dr. Guillermo "
          f"Cerezo. El plazo de respuesta es de {plazo} días hábiles desde el recibo del comunicado "
          f"({r.day} de {MESES[r.month - 1]}), es decir, hasta el {limite.day} de {MESES[limite.month - 1]}. Por lo "
          "tanto, es importante radicarlo lo más pronto posible.", "", "Quedo atento a cualquier comentario.", "",
          "Cordialmente,"]
    return "\n".join(L)


def _html(texto):
    partes = []
    for linea in texto.split("\n"):
        partes.append(f"<p class=MsoNormal>{html.escape(linea) or '&nbsp;'}</p>")
    return "<div style='font-family:Calibri,Arial;font-size:11pt'>" + "".join(partes) + "</div>"


def _poner_cuerpo(mail, texto):
    """Pone el texto ARRIBA, conservando tu firma y el hilo anterior (si es respuesta)."""
    try:
        mail.GetInspector                                  # carga la firma de Outlook en el cuerpo
    except Exception:
        pass
    actual = mail.HTMLBody or ""
    nuevo = _html(texto)
    if re.search(r"<body[^>]*>", actual, re.I):
        mail.HTMLBody = re.sub(r"(<body[^>]*>)", lambda m: m.group(1) + nuevo, actual, count=1, flags=re.I)
    else:
        mail.HTMLBody = nuevo + actual


def _original(ns, radicado):
    """El correo con el requerimiento en tu Bandeja de entrada (el más reciente con ese radicado en el asunto)."""
    try:
        bandeja = ns.GetDefaultFolder(6)
        items = bandeja.Items
        items.Sort("[ReceivedTime]", True)
        for i in range(1, min(items.Count, 600) + 1):
            it = items.Item(i)
            try:
                if es_de(radicado, it.Subject or ""):
                    return it
            except Exception:
                continue
    except Exception:
        pass
    return None


def borrar_borradores(radicado, solo_radicacion=False):
    """Borra de tus Borradores los correos viejos de este requerimiento (para no mandar dos)."""
    import win32com.client
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    items = ns.GetDefaultFolder(16).Items
    viejos = []
    for i in range(1, items.Count + 1):
        try:
            asunto = items.Item(i).Subject or ""
            if es_de(radicado, asunto) and (not solo_radicacion or asunto.lower().startswith(("radicación", "radicacion"))):
                viejos.append(items.Item(i))
        except Exception:
            continue
    for it in viejos:
        it.Delete()
    return len(viejos)


def _adjuntar(mail, archivos):
    for a in archivos:
        if a:
            mail.Attachments.Add(str(a))


def crear_jefe(req, parrafos, archivos, correos=None, gc=""):
    """Borrador a Jefe (aprobación): oficio + anexo + soportes (si hay), sobre el hilo de Recepción."""
    import win32com.client
    c = {**CORREOS, **(correos or {})}
    app = win32com.client.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    orig = _original(ns, req["radicado"])
    if orig is not None:
        m = orig.ReplyAll()
        msg = "Correo a Jefe en Borradores (respuesta sobre el hilo del requerimiento)."
    else:
        m = app.CreateItem(0)
        m.Subject = f"RE: {req['asunto_correo'] or 'Respuesta ' + req['radicado']}"
        msg = "Correo a Jefe en Borradores (correo nuevo: no encontré el original en tu bandeja)."
    m.To = "; ".join(x for x in [c["jefe"], c.get("juridica", "")] if x)
    m.CC = "; ".join([c["juridica"], c["recepcion"]])
    _poner_cuerpo(m, texto_jefe(req, parrafos, gc))
    _adjuntar(m, [archivos["word"], archivos.get("anexo")] + list(archivos.get("soportes", [])))
    m.Save()
    return msg


def crear_radicacion(req, parrafos, archivos, limite, correos=None, gc=""):
    """Borrador a Radicación (firma y radicación): oficio + anexo + soportes + PDF del requerimiento."""
    import win32com.client
    c = {**CORREOS, **(correos or {})}
    app = win32com.client.Dispatch("Outlook.Application")
    g = app.CreateItem(0)
    g.To = c["radicacion"]
    g.CC = "; ".join([c["recepcion"], c["juridica"], c["jefe"]])
    g.Subject = f"Radicación respuesta RAD {req['radicado']}."
    _poner_cuerpo(g, texto_radicacion(req, parrafos, limite, gc, bool(archivos.get("anexo"))))
    _adjuntar(g, [archivos["word"], archivos.get("anexo")] + list(archivos.get("soportes", [])) +
              list(archivos.get("requerimiento", [])))
    g.Save()
    return "Correo a Radicación en Borradores."


def enviados(radicado, dias=60):
    """{'jefe': fecha, 'radicacion': fecha} si ya salieron de tu cuenta."""
    import win32com.client
    from datetime import datetime
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    items = ns.GetDefaultFolder(5).Items
    items.Sort("[SentOn]", True)
    out, hoy = {}, datetime.now()
    for i in range(1, items.Count + 1):
        it = items.Item(i)
        try:
            s = it.SentOn
            f = datetime(s.year, s.month, s.day, s.hour, s.minute)
            if (hoy - f).days > dias:
                break
            asunto = it.Subject or ""
            if not es_de(radicado, asunto):
                continue
            para = (it.To or "").lower()
            if asunto.lower().startswith("radicación respuesta") or asunto.lower().startswith("radicacion respuesta"):
                out.setdefault("radicacion", f)
            elif "jefe" in para or "jefe" in para:
                out.setdefault("jefe", f)
        except Exception:
            continue
    return out

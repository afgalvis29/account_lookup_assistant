"""Arma el oficio de respuesta en Word a partir de la plantilla aprobada (plantillas/oficio_base.docx).

FORMATO JURÍDICA (desde 10-11-2026, modelo: GC-2026-0000 revisado por Jurídica / Jurídica):
  - Tahoma 10; fecha en letras y números: "Regional A once (11) de noviembre de dos mil veintiséis (2026)".
  - Tabla: Asunto (descriptivo + solicitud de cierre) / Tema ("ZONA. ...") / Referencia (radicado de la Auditoría externa).
  - Inicio: "En atención al radicado de la referencia, mediante el cual ... con fundamento en las siguientes
    consideraciones."  Cierre: "En virtud de lo expuesto ... dar por atendida ... y proceder con su cierre."
  - Espacio para la imagen de soporte (pantallazo SISCOM) con su pie "Imagen 1: Fuente SISCOM, ...".
  - Pie: Copia CONTRATANTE, (Anexo si hay), Elaboró / Revisó / Aprobó.
Usa el mismo membrete, destinataria y firma de la plantilla. Solo cambia: número, fecha, tabla, cuerpo y Anexo.
Lo que va entre [corchetes] queda RESALTADO EN AMARILLO: es lo que debes confirmar antes de enviarlo.
**texto** sale en negrilla.
"""
import copy
import re
from datetime import datetime

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn

# Correos que ya no se usan en los oficios -> el correcto (se corrige en el texto Y en el enlace mailto).
# 2026-10-27: la copia a la CONTRATANTE va a contratante@entidad.gov.co (no a notificacionesjudiciales@).
CORREOS_CAMBIAR = {"contratante@entidad.gov.co": "contratante@entidad.gov.co"}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]


def fecha_larga(f):
    return f"{f.day} de {MESES[f.month - 1]} de {f.year}"


_UNI = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez", "once", "doce",
        "trece", "catorce", "quince", "dieciséis", "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno",
        "veintidós", "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete", "veintiocho",
        "veintinueve"]
_DEC = {3: "treinta", 4: "cuarenta", 5: "cincuenta", 6: "sesenta", 7: "setenta", 8: "ochenta", 9: "noventa"}


def _letras(n):
    """0 a 99 en letras."""
    if n < 30:
        return _UNI[n]
    d, u = divmod(n, 10)
    return _DEC[d] + (f" y {_UNI[u]}" if u else "")


def fecha_juridica(f):
    """'once (11) de noviembre de dos mil veintiséis (2026)' (formato de Jurídica)."""
    anio = "dos mil" + (f" {_letras(f.year - 2000)}" if f.year > 2000 else "")
    return f"{_letras(f.day)} ({f.day}) de {MESES[f.month - 1]} de {anio} ({f.year})"


def estilo_juridica(parrafos):
    """Ajusta el primer párrafo al estilo de Jurídica:
    'En atención al radicado **X**, ... nos permitimos informar lo siguiente:'
      -> 'En atención al radicado de la referencia, ... nos permitimos dar respuesta, con fundamento en las
          siguientes consideraciones.'"""
    out = list(parrafos)
    for i, (tipo, t) in enumerate(out):
        if t.startswith("En atención al radicado"):
            t = re.sub(r"^En atención al radicado\s+\*\*[^*]+\*\*\s*,?", "En atención al radicado de la referencia,", t)
            t = re.sub(r",?\s*nos permitimos informar lo siguiente\s*:?\s*$",
                       ", nos permitimos dar respuesta, con fundamento en las siguientes consideraciones.", t)
            out[i] = (tipo, t)
            break
    return out


def _es_observacion(req):
    return "observaci" in (req.get("tema", "") + " " + " ".join(req.get("solicitudes", []))).lower()


def cierre_por_defecto(req):
    que = "dar por atendida la observación" if _es_observacion(req) else "dar por atendido el requerimiento"
    return ("En virtud de lo expuesto y teniendo en cuenta que se atendió lo solicitado, solicitamos respetuosamente "
            f"a la Auditoría externa {que} y proceder con su cierre.")


def asunto_por_defecto(req):
    cierre = "solicitud de cierre de observación" if _es_observacion(req) else "solicitud de cierre del requerimiento"
    return f"[Pronunciamiento sobre ... (describa en una línea)] y {cierre}."


def tema_juridica(req):
    t = re.sub(r"\s+", " ", req.get("tema") or "").strip()
    if not t:
        return "[TEMA]"
    return t if re.match(r"ZONA\s?\d", t, re.I) else f"ZONA. {t}"


def _poner_texto(parrafo, texto):
    """Cambia el texto de un párrafo conservando el formato de su primera 'run'."""
    runs = parrafo.runs
    if not runs:
        parrafo.add_run(texto)
        return
    runs[0].text = texto
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def _celda(tabla, etiqueta, texto):
    for fila in tabla.rows:
        if fila.cells[0].text.strip().lower().startswith(etiqueta.lower()):
            _poner_texto(fila.cells[-1].paragraphs[0], texto)
            return True
    return False


def _celda_formato(tabla, etiqueta, texto):
    """Como _celda, pero respeta **negrilla** y [amarillo]."""
    for fila in tabla.rows:
        if fila.cells[0].text.strip().lower().startswith(etiqueta.lower()):
            p = fila.cells[-1].paragraphs[0]
            r0 = p._element.find(qn("w:r"))
            rpr = copy.deepcopy(r0.find(qn("w:rPr"))) if r0 is not None and r0.find(qn("w:rPr")) is not None \
                else p._element.makeelement(qn("w:rPr"), {})
            for r in p._element.findall(qn("w:r")):
                p._element.remove(r)
            _llenar(p._element, texto, rpr)
            return True
    return False


def _llenar(p_el, texto, rpr_base):
    """Llena el párrafo (elemento XML ya sin runs) con el texto: **negrilla** y [amarillo]."""
    from docx.text.paragraph import Paragraph
    par = Paragraph(p_el, None)
    for trozo in re.split(r"(\*\*.+?\*\*|\[[^\]]+\])", texto):
        if not trozo:
            continue
        r = par.add_run(trozo.strip("*") if trozo.startswith("**") else trozo)
        r._element.insert(0, copy.deepcopy(rpr_base))
        if trozo.startswith("**"):
            r.bold = True
        if trozo.startswith("["):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            r.bold = True


def corregir_correos(doc):
    """Cambia los correos viejos (CORREOS_CAMBIAR) en el texto y en los enlaces del oficio. Devuelve cuántos cambió."""
    n = 0
    for t in doc.element.body.iter(qn("w:t")):
        for viejo, nuevo in CORREOS_CAMBIAR.items():
            if t.text and viejo in t.text.lower():
                t.text = re.sub(re.escape(viejo), nuevo, t.text, flags=re.I)
                n += 1
    for rel in doc.part.rels.values():
        if rel.is_external:
            for viejo, nuevo in CORREOS_CAMBIAR.items():
                if viejo in rel._target.lower():
                    rel._target = re.sub(re.escape(viejo), nuevo, rel._target, flags=re.I)
                    n += 1
    return n


def _texto(e):
    return "".join(e.itertext()).strip()


def _vacio_de(p_el):
    v = copy.deepcopy(p_el)
    for r in v.findall(qn("w:r")) + v.findall(qn("w:hyperlink")):
        v.remove(r)
    return v


def generar(plantilla, destino, req, analisis, hoy=None):
    hoy = hoy or datetime.now()
    doc = Document(str(plantilla))
    pars = doc.paragraphs
    # número y fecha (formato Jurídica)
    for i, p in enumerate(pars):
        t = p.text.strip()
        if t.startswith("Radicado No") and i + 1 < len(pars):
            _poner_texto(pars[i + 1], "GC-2026-XXXX")
        elif re.match(r"Ciudad,?\s+\w", t):
            _poner_texto(p, f"Regional A {fecha_juridica(hoy)}")
    # tabla Asunto / Tema / Referencia (y Subtema si la plantilla lo trae)
    if doc.tables:
        tb = doc.tables[0]
        _celda_formato(tb, "Asunto", analisis.get("asunto") or asunto_por_defecto(req))
        _celda(tb, "Tema", tema_juridica(req))
        _celda(tb, "Referencia", req.get("radicado") or "[RADICADO]")
        _celda(tb, "Subtema", req.get("subtema") or "Comercial y Financiera / Catastro")
    # cuerpo: entre "Respetada Doctora:" y el cierre ("En virtud de lo expuesto" / "Lo anterior")
    cuerpo = doc.element.body
    hijos = list(cuerpo.iterchildren())
    ini = next(i for i, e in enumerate(hijos) if _texto(e).startswith("Respetad"))
    fin = next(i for i, e in enumerate(hijos) if _texto(e).startswith(("En virtud", "Lo anterior")))
    entre = hijos[ini + 1:fin]
    con_ppr = [e for e in entre if e.tag == qn("w:p") and e.find(qn("w:pPr")) is not None and _texto(e)]
    def _estilo(e):
        st = e.find(qn("w:pPr")).find(qn("w:pStyle"))
        return st.get(qn("w:val")) if st is not None else "Normal"
    con_ppr = sorted(con_ppr, key=lambda e: _estilo(e) != "Normal")      # primero los de estilo Normal
    proto_p = next((e for e in con_ppr if e.find(qn("w:pPr")).find(qn("w:numPr")) is None
                    and e.find(qn("w:pPr")).find(qn("w:jc")) is not None
                    and e.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) in ("both", "justify")
                    and not _texto(e).startswith("Imagen")), con_ppr[0])
    proto_v = next((e for e in con_ppr if e.find(qn("w:pPr")).find(qn("w:numPr")) is not None), None)
    proto_pie = next((e for e in con_ppr if _texto(e).startswith("Imagen")), None)
    vacio = next((e for e in entre if e.tag == qn("w:p") and not _texto(e) and e.find(qn("w:r")) is None), None)
    vacio = vacio if vacio is not None else _vacio_de(proto_p)
    rpr = copy.deepcopy(proto_p.find(qn("w:r")).find(qn("w:rPr")))
    for b in rpr.findall(qn("w:b")):
        rpr.remove(b)
    for e in entre:
        cuerpo.remove(e)
    ancla = hijos[ini]

    def poner(base, texto, sangria=False):
        nonlocal ancla
        nuevo = _vacio_de(base)
        if sangria:
            from docx.text.paragraph import Paragraph
            from docx.shared import Cm
            Paragraph(nuevo, None).paragraph_format.left_indent = Cm(0.63)
        _llenar(nuevo, texto, rpr)
        ancla.addnext(nuevo)
        ancla = nuevo

    def espacio():
        nonlocal ancla
        v = copy.deepcopy(vacio)
        ancla.addnext(v)
        ancla = v

    espacio()                                          # línea en blanco después de "Respetada Doctora:"
    parrafos = estilo_juridica(analisis["parrafos"])
    for n, (tipo, texto) in enumerate(parrafos):
        if tipo == "v":
            if proto_v is not None:
                poner(proto_v, texto)
            else:
                poner(proto_p, "• " + texto, sangria=True)
        else:
            poner(proto_p, f"**{texto}**" if tipo == "t" else texto)
        siguiente = parrafos[n + 1][0] if n + 1 < len(parrafos) else None
        if tipo == "t" or (siguiente == "v" and (tipo == "v" or texto.rstrip().endswith(":"))):
            continue                                   # título pegado a su texto; lista sin espacios
        espacio()
    # soporte: imagen (pantallazo) + pie, como en el oficio revisado por Jurídica
    # (las reiteraciones no lo llevan: el soporte es el oficio de respuesta al original, que va adjunto)
    if not analisis.get("sin_soporte"):
        poner(proto_p, "Como soporte de lo anterior, se presenta la siguiente evidencia registrada en el sistema:")
        espacio()
        pie = proto_pie if proto_pie is not None else proto_p
        poner(pie, "[PEGUE AQUÍ EL PANTALLAZO DE SOPORTE. Si no aplica, borre este párrafo, el anterior y el pie de imagen]")
        poner(pie, "Imagen 1: Fuente SISCOM, [descripción de la imagen]")
        espacio()
    # cierre
    p_cierre = hijos[fin]
    from docx.text.paragraph import Paragraph
    for r in p_cierre.findall(qn("w:r")):
        p_cierre.remove(r)
    _llenar(p_cierre, analisis.get("cierre") or cierre_por_defecto(req), rpr)
    # anexo: después de la línea "Copia:" (si hay anexo)
    anexo = (analisis.get("anexo_linea") or "").strip()
    if anexo and not anexo.lower().startswith("no aplica"):
        ya = next((p for p in doc.paragraphs if p.text.strip().startswith("Anexo")), None)
        if ya is not None:
            _poner_texto(ya, f"Anexo: {anexo}")
        else:
            copia = next((p for p in doc.paragraphs if p.text.strip().startswith("Copia")), None)
            if copia is not None:
                nuevo = _vacio_de(copia._element)            # sin el texto ni el enlace del correo
                nuevo.append(copy.deepcopy(copia._element.find(qn("w:r"))))
                copia._element.addnext(nuevo)
                _poner_texto(Paragraph(nuevo, copia._parent), f"Anexo: {anexo}")
    corregir_correos(doc)
    doc.save(str(destino))
    return destino


def pendientes_en_word(analisis):
    """Lo que quedó entre [corchetes] (resaltado en amarillo)."""
    return [m for _, t in analisis["parrafos"] for m in re.findall(r"\[([^\]]+)\]", t)]


def leer_cuerpo(ruta):
    """Los párrafos del oficio YA corregido (entre 'Respetada Doctora:' y 'En virtud...' / 'Lo anterior...')."""
    doc = Document(str(ruta))
    out, dentro = [], False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("Respetad"):
            dentro = True
            continue
        if t.startswith(("Lo anterior", "En virtud")):
            break
        if t.startswith(("Imagen ", "Como soporte de lo anterior", "[PEGUE AQU")):
            continue                                   # la evidencia no va en el texto del correo
        if dentro and t:
            ppr = p._element.find(qn("w:pPr"))
            es_v = (ppr is not None and ppr.find(qn("w:numPr")) is not None) or t.startswith("• ")
            out.append(("v" if es_v else "p", t.lstrip("• ").strip()))
    return out


def amarillos(ruta):
    """Lo que sigue resaltado en amarillo o entre [corchetes] (= sin confirmar)."""
    doc = Document(str(ruta))
    pars = list(doc.paragraphs) + [p for t in doc.tables for f in t.rows for c in f.cells for p in c.paragraphs]
    out = []
    for p in pars:
        actual = ""
        for r in p.runs:
            if r.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                actual += r.text
            elif actual.strip():
                out.append(actual.strip())
                actual = ""
        if actual.strip():
            out.append(actual.strip())
        out += [m for m in re.findall(r"\[([^\]]+)\]", p.text) if m not in " ".join(out)]
    return list(dict.fromkeys(out))


def poner_consecutivo(origen, destino, gc):
    """Pone el consecutivo (ej. GC-2026-0000) donde dice 'Radicado No.:' y guarda con el nombre nuevo."""
    doc = Document(str(origen))
    pars = doc.paragraphs
    for i, p in enumerate(pars):
        if p.text.strip().startswith("Radicado No") and i + 1 < len(pars):
            _poner_texto(pars[i + 1], gc)
            break
    corregir_correos(doc)          # también arregla oficios armados antes del cambio de correo
    doc.save(str(destino))
    return destino

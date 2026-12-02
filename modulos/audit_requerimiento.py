"""Lee un requerimiento de la Auditoría externa: el correo (.msg), el PDF o una carpeta con PDF + anexos.

Saca del PDF: radicado (CONTRATANTE-INT-9002-26), fecha del comunicado, TEMA, SUBTEMA, lo que se solicita,
el plazo (días hábiles) y las cuentas que menciona. Del anexo (csv / xlsx) saca la lista de cuentas.
Del correo saca la fecha en que llegó a la Empresa (Radicación - AL) y su número de radicado interno.
"""
import re
import shutil
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd

MESES = {m: i for i, m in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                     "septiembre", "octubre", "noviembre", "diciembre"], 1)}
RE_RAD = re.compile(r"CONTRATANTE-INT-ZONA\d-\d{3,5}-\d{2}")
RE_CUENTA = re.compile(r"(?<!\d)([178]\d{7})(?!\d)")


def _sin_tildes(t):
    return unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().lower()


def _fecha_es(texto):
    """'16 de octubre de 2026' -> datetime"""
    m = re.search(r"(\d{1,2})\s+de\s+([a-záéíóú]+)\s+de\s+(\d{4})", texto, re.I)
    if not m:
        return None
    mes = MESES.get(_sin_tildes(m.group(2)))
    return datetime(int(m.group(3)), mes, int(m.group(1))) if mes else None


def texto_pdf(ruta):
    """Texto del PDF en orden de lectura, sin los pies de página (dirección, 'Página 1 de 2', radicado repetido)."""
    import fitz
    with fitz.open(str(ruta)) as doc:
        t = "\n".join(p.get_text("text", sort=True) for p in doc)
    lineas, rad_visto = [], False
    for ln in t.splitlines():
        s = ln.strip()
        if re.fullmatch(r"CONTRATANTE-INT-ZONA\d-\d{3,5}-\d{2}", s):
            if rad_visto:
                continue
            rad_visto = True
        if re.match(r"(Calle 74|P[aá]gina \d+ de \d+)", s):
            continue
        lineas.append(ln)
    return "\n".join(lineas)


VIÑETA = r"[•\-–▪●]"
RELLENO = re.compile(r"realizar (?:el|los) respectivos? ajustes? y remitir|remitir (?:el|los) (?:respectivos? )?soportes?"
                     r"|remitir lo requerido", re.I)


def _dentro_de_cita(t, pos):
    """True si `pos` cae dentro de un texto entre comillas (lo que la Auditoría externa cita de un oficio anterior)."""
    antes = t[:pos]
    return antes.count("“") > antes.count("”")


def _limpia_item(texto):
    texto = re.sub(r"\s+", " ", texto).strip(" .;")
    texto = re.split(r"\.\s*;", texto, maxsplit=1)[0]      # '...de 2026.; y una vez sea entregado...' = explicación
    # la coletilla del plazo no es parte de lo que piden
    texto = re.split(r",?\s+en un (?:tiempo|plazo|t[eé]rmino) no mayor", texto, maxsplit=1, flags=re.I)[0]
    return texto.strip(" .;,")


def _solicitudes(t):
    """Lo que pide la Auditoría externa. Sirve para los dos formatos que usan:
    1. En lista:  '... se solicita (al Contratista) (lo siguiente):'  + viñetas (•, -, –).
    2. En línea:  'Por consiguiente, se solicita al Contratista de la ZONA incorporar ...'  (un párrafo, sin viñetas).
    No toma lo que está entre comillas (citas de oficios anteriores) ni la coletilla 'realizar el ajuste y remitir el
    soporte en un tiempo no mayor a...' cuando ya hay pedidos concretos."""
    items = []
    # 1) en lista: la última vez que lo dice (la primera suele ser el antecedente)
    m = None
    for x in re.finditer(r"solicita(?:\s+al\s+Contratista(?:\s+del\s+ZONA\s?\d)?)?(?:\s+lo\s+siguiente)?\s*:", t,
                         re.I):
        if not _dentro_de_cita(t, x.start()):
            m = x
    if m:
        resto = t[m.end():m.end() + 4000]
        for pedazo in re.split(r"(?:^|\n)\s*" + VIÑETA + r"\s+", resto)[1:]:
            corte = re.search(r"\n\s*\n", pedazo)
            texto = pedazo[:corte.start()] if corte else pedazo
            items.append(_limpia_item(texto))
            if corte and pedazo[corte.end():].strip():  # después de la viñeta viene un párrafo normal: se acabó
                break
    # 2) en línea: 'se solicita al Contratista (de la ZONA) <verbo> ...' hasta el fin del párrafo
    for x in re.finditer(r"se\s+solicita\s+al\s+Contratista(?:\s+del\s+ZONA\s?\d)?\s*,?\s+(?!lo\s+siguiente)"
                         r"([a-záéíóúñ]+r\b.*?)(?=\n\s*\n|$)", t, re.I | re.S):
        if _dentro_de_cita(t, x.start()):
            continue
        items.append(_limpia_item(x.group(1)))
    items = [i[0].upper() + i[1:] for i in dict.fromkeys(i for i in items if i)]
    concretos = [i for i in items if not RELLENO.search(i)]
    return concretos or items


def _bloque(texto, desde, hasta):
    m = re.search(desde + r"(.*?)" + hasta, texto, re.S | re.I)
    return re.sub(r"\s+", " ", m.group(1)).strip(" .:") if m else ""


def leer_pdf(ruta):
    t = texto_pdf(ruta)
    rad = RE_RAD.search(t)
    items = _solicitudes(t)
    plazo = None
    for x in re.finditer(r"\((\d+)\)\s*d[ií]as\s+h[aá]biles", t):
        if not _dentro_de_cita(t, x.start()):      # el plazo de un oficio citado no es el de este
            plazo = x
    m_ref = re.search(r"Respuesta\s+a\s+(?:los|el)\s+(?:radicados?|comunicados?)\s+N?°?\s*((?:GC-\d{4}-\s?\d+[\s,y]*)+)",
                      re.sub(r"\s+", " ", t[:1500]), re.I)
    tema = _bloque(t, r"TEMA\s*:", r"SUBTEMA\s*:")
    tema = re.sub(r"(ZONA\d-\d{3,5}-)\s+(\d{2})", r"\1\2", tema)   # 'CONTRATANTE-INT-9003- 26' (salto de línea) -> junto
    corte = re.search(r"corte\s+(?:a\s+|de\s+|al\s+)*(\d{1,2}\s+de\s+)?([a-záéíóú]+\s+de\s+\d{4})", t, re.I)
    firmante = re.search(r"\n\s*([A-ZÁÉÍÓÚÑ ]{8,})\s*\n\s*Gerente de Auditor", t)
    return {
        "pdf": Path(ruta), "texto": t,
        "radicado": rad.group(0) if rad else "",
        "fecha_comunicado": _fecha_es(t[:400]),
        "referencia": _bloque(t, r"REFERENCIA\s*:", r"TEMA\s*:") or "Contrato 287 de 2018",
        "tema": tema,
        "subtema": _bloque(t, r"SUBTEMA\s*:", r"(?:Al contestar|Al responder|Respetad|\n\s*\n)"),
        "solicitudes": items,
        "plazo_dias": int(plazo.group(1)) if plazo else 3,
        "plazo_explicito": bool(plazo),
        "responde_a": [re.sub(r"\s", "", x) for x in re.findall(r"GC-\d{4}-\s?\d+", m_ref.group(1))] if m_ref else [],
        "corte": re.sub(r"\s+", " ", corte.group(2)) if corte else "",
        "cuentas_texto": list(dict.fromkeys(RE_CUENTA.findall(t))),
        "firmante": firmante.group(1).strip() if firmante else "NOMBRE DEL FIRMANTE",
    }


def leer_anexo(ruta):
    """Cuentas de un anexo csv/xlsx de la Auditoría externa -> (DataFrame, columna de cuenta)."""
    ruta = Path(ruta)
    if ruta.suffix.lower() in (".csv", ".txt"):
        df = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(ruta, sep=None, engine="python", dtype=str, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
    else:
        hojas = pd.read_excel(ruta, sheet_name=None, dtype=str)
        df = max(hojas.values(), key=len)
    if df is None or df.empty:
        return None, None
    col = next((c for c in df.columns if re.fullmatch(r"CUENTA[ _]?CONTRATO", str(c).strip(), re.I)), None) or \
        next((c for c in df.columns if re.search(r"CUENTA|CONTRATO", str(c), re.I)), None)
    return df, col


def _largo(p):
    """En Windows, el prefijo largo deja manejar rutas de más de 260 letras."""
    import os
    p = os.path.abspath(str(p))
    return "\\\\?\\" + p if os.name == "nt" and not p.startswith("\\\\?\\") else p


def borrar(carpeta):
    try:
        shutil.rmtree(_largo(carpeta), ignore_errors=True)
    except Exception:
        pass


def _recortar(t, n):
    return t if len(t) <= n else t[:n].rsplit(" ", 1)[0]


def nombre_corto(nombre, largo=45):
    """Windows no deja rutas de más de 260 letras: los nombres largos de los correos/adjuntos se recortan."""
    p = Path(nombre)
    tallo = re.sub(r"[\\/:*?\"<>|]", " ", p.stem)
    tallo = re.sub(r"\s+", " ", tallo).strip()
    return (tallo[:largo].strip() or "archivo") + p.suffix


def leer_correo(ruta, destino):
    """Guarda los adjuntos del .msg en `destino` y devuelve datos del correo."""
    import extract_msg
    m = extract_msg.Message(str(ruta))
    destino.mkdir(parents=True, exist_ok=True)
    guardados = []
    for a in m.attachments:
        nombre = a.longFilename or a.shortFilename or ""
        if not nombre or re.match(r"image\d*\.(png|jpg|jpeg|gif)$", nombre, re.I):
            continue
        try:
            datos = a.data
            if isinstance(datos, (bytes, bytearray)):
                f = destino / nombre_corto(nombre)
                f.write_bytes(datos)
                guardados.append(f)
        except Exception:
            pass
    cuerpo = m.body or ""
    # la fecha en que llegó a la Empresa: el correo de "Radicación - AL" (el más viejo del hilo)
    fechas = re.findall(r"Enviado(?: el)?:\s*\w+,\s*(\d{1,2} de \w+ de \d{4})", cuerpo)
    recibido = _fecha_es(fechas[-1]) if fechas else None
    rad_al = re.search(r"radicado\s*#\s*\"?(\d+)", cuerpo, re.I)
    fecha_msg = None
    try:
        fecha_msg = m.date.replace(tzinfo=None) if m.date else None
    except Exception:
        pass
    asunto = m.subject or ""
    m.close()
    return {"asunto": asunto, "recibido": recibido or fecha_msg, "radicado_al": rad_al.group(1) if rad_al else "",
            "adjuntos": guardados, "cuerpo": cuerpo}


def titulo_corto(asunto, tema):
    """'... RAD CONTRATANTE-INT-9002-26-ZONA. Asignar Coordenadas y Parámetros Sep-26' -> 'Asignar Coordenadas y ...'"""
    m = re.search(r"ZONA\d\.\s*(.+)$", asunto or "")
    t = (m.group(1) if m else "") or re.sub(r"^ZONA\s?\d\.?\s*", "", tema or "")
    # 'Respuesta a los radicados N° GC-2026-0000 y GC-2026- 3516 Clasificación...' -> 'Clasificación...'
    t = re.sub(r"^(?:Respuesta|Observaci[oó]n)\s+a(?:l)?\s+(?:los\s+|el\s+)?(?:radicados?|comunicados?)\s*N?°?\s*"
               r"(?:(?:GC|CONTRATANTE)[-\w]*-\s?\d+[\s,.y-]*)+", "", t, flags=re.I).strip(" .-")
    t = re.sub(r"CONTRATANTE-INT-ZONA\d-", "", t)                 # 'Reitera CONTRATANTE-INT-9003-26 ...' -> 'Reitera 9003-26 ...'
    t = re.sub(r"[\\/:*?\"<>|]", " ", t)
    t = re.sub(r"[“”\"']", "", re.sub(r"\s+", " ", t)).strip()
    if len(t) > 55:
        t = t[:55].rsplit(" ", 1)[0]
    return t


def cargar(entrada, carpeta_base, preguntar=None):
    """entrada = ruta a .msg / .pdf / carpeta. Crea la carpeta del requerimiento y devuelve el dict completo."""
    entrada = Path(str(entrada).strip().strip('"'))
    if not entrada.exists():
        raise FileNotFoundError(f"No encuentro: {entrada}")
    for viejo in carpeta_base.glob("_entrando*"):          # restos de una corrida que falló
        borrar(viejo)
    temporal = carpeta_base / f"_entrando_{datetime.now():%H%M%S}"
    temporal.mkdir(parents=True, exist_ok=True)
    correo = {"asunto": "", "recibido": None, "radicado_al": "", "adjuntos": [], "cuerpo": ""}
    if entrada.suffix.lower() == ".msg":
        correo = leer_correo(entrada, temporal)
        shutil.copy2(entrada, temporal / nombre_corto(entrada.name))
    elif entrada.is_dir():
        for p in entrada.iterdir():
            if p.is_file():
                shutil.copy2(p, temporal / nombre_corto(p.name))
    else:
        shutil.copy2(entrada, temporal / nombre_corto(entrada.name))
    pdfs = [p for p in temporal.glob("*.pdf")]
    req = None
    for p in pdfs:
        r = leer_pdf(p)
        if r["radicado"]:
            req = r
            break
    if req is None:
        raise RuntimeError("No encontré el PDF del requerimiento (el que dice CONTRATANTE-INT-...). Si el correo solo trae "
                           "el link de SharePoint, descarga el PDF y arrástralo junto con el correo en una carpeta.")
    anexos = [p for p in temporal.iterdir() if p.suffix.lower() in (".csv", ".xlsx", ".xls", ".txt")]
    cuentas_anexo, tabla_anexo = [], None
    for a in anexos:
        df, col = leer_anexo(a)
        if col:
            tabla_anexo = df
            cuentas_anexo += [re.sub(r"\D", "", str(x)) for x in df[col].dropna()]
    recibido = correo["recibido"]
    if recibido is None:
        t = (preguntar or input)("¿Qué día llegó el requerimiento a la Empresa? (dd/mm/aaaa, Enter = hoy): ").strip()
        recibido = datetime.strptime(t, "%d/%m/%Y") if t else datetime.now()
    req.update({
        "asunto_correo": correo["asunto"], "recibido": recibido, "radicado_al": correo["radicado_al"],
        "cuentas_anexo": list(dict.fromkeys(c for c in cuentas_anexo if c)), "tabla_anexo": tabla_anexo,
        "anexos_auditoria": anexos, "titulo": titulo_corto(correo["asunto"], req["tema"]),
    })
    corto = re.search(r"ZONA\d-(\d{3,5}-\d{2})", req["radicado"])
    nombre = re.sub(r"[\\/:*?\"<>|]", " ", f"{corto.group(1) if corto else req['radicado']} {_recortar(req['titulo'], 35)}").strip()
    carpeta = carpeta_base / nombre
    entrada_dir = carpeta / "1 Requerimiento"
    entrada_dir.mkdir(parents=True, exist_ok=True)
    for p in temporal.iterdir():
        destino = entrada_dir / p.name
        if not destino.exists():
            shutil.move(str(p), str(destino))
    borrar(temporal)
    req["carpeta"] = carpeta
    req["pdf"] = entrada_dir / req["pdf"].name
    req["anexos_auditoria"] = [entrada_dir / a.name for a in anexos]
    return req


def tipo_de(req):
    """Qué clase de requerimiento es. Se decide por LO QUE PIDEN (las solicitudes); el TEMA solo si no se pudo leer
    lo que piden (el tema de una 'Respuesta a los radicados...' habla del asunto viejo, no de lo que piden ahora)."""
    pide = _sin_tildes(" ".join(req["solicitudes"]))
    tema = _sin_tildes(req["tema"])
    t = pide or tema
    if re.search(r"informe de gestion|gestion de informes|version \d+ del informe", pide):
        return "informe_gestion"
    if "sin construir" in t or (not pide and "sin construir" in tema):
        return "predio_sin_construir"
    if "parametros operativos" in t or "coordenadas" in t:
        return "parametros"
    if "manzana" in t:
        return "manzana_lote"
    if "uso especial" in t:
        return "uso_especial"
    if "tipo de poblacion" in t or "rural" in t:
        return "tipo_poblacion"
    if pide:                                       # lo que piden no encaja: se mira el tema
        return tipo_de({**req, "solicitudes": []}) if tema else "generico"
    return "generico"

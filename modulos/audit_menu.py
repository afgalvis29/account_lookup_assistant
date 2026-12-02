"""Opción 8 del buscador: REQUERIMIENTOS DE LA AUDITORÍA (solo en tu PC).

1. Nuevo requerimiento: arrastras el correo (.msg) de Recepción / Radicación AL, o el PDF, o una carpeta.
   -> carpeta Auditoría externa\\<radicado> <tema> con:
        1 Requerimiento\\         lo que llegó (PDF + anexo de la Auditoría externa + correo)
        Revisión <radicado>.xlsx  lo que encontró en catastro/planos + propuesta + LO QUE TE FALTA (solo para ti)
        GC-2026-XXXX Respuesta <radicado>.docx   el oficio (lo amarillo = por confirmar)
        Anexo <radicado>.xlsx      si aplica (lo que se radica con el oficio)
   -> 2 borradores en tu Outlook: a Jefe (aprobación) y a Radicación (firma y radicación)
   -> si es de tipo de población y pide RELIQUIDAR: Excel + borrador a Tarifas pidiendo el cálculo tarifario
   -> fila en 'Seguimiento auditoría externa.xlsx' con la fecha límite
2. Seguimiento: revisa en tus Enviados si ya salieron los correos y actualiza el estado y los días que quedan.
3. Ya se radicó: anota el número GC y la fecha.

REITERACIONES (desde 12-11-2026): si el comunicado "reitera" otro (ej. 9004-26 reitera 9003-26), la opción 1 lo
reconoce sola, busca la carpeta del original y su oficio de respuesta, y arma el oficio de la reiteración: que el
original ya se respondió (GC + fecha de radicación), un resumen de lo que se respondió y la copia del oficio adjunta
(en '2 Soportes'). En el seguimiento queda enlazada con el original para responder los dos.
"""
import os
import re
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import audit_analisis as A
from . import audit_correos as C
from . import audit_oficio as O
from . import audit_reiteracion as RT
from . import audit_requerimiento as R
from . import audit_seguimiento as S
from . import audit_tarifas as ST

PLANTILLA = Path(__file__).resolve().parent.parent / "plantillas" / "oficio_base.docx"
NOMBRES_TIPO = {"parametros": "Parámetros operativos / coordenadas", "manzana_lote": "Manzana y lote",
                "uso_especial": "Uso especial", "tipo_poblacion": "Tipo de población (urbano/rural)",
                "predio_sin_construir": "Predio sin construir (marcación especial)",
                "informe_gestion": "Informe de gestión en SISCOM (versión / ajustes)",
                "generico": "Otro (respuesta manual)", "reiteracion": "Reiteración (el original ya se respondió)"}


def carpeta_base(rutas):
    """regional_a\\auditoria\\ (antes Auditoría externa\\): aquí va el Seguimiento."""
    c = getattr(rutas, "auditoria", rutas.base / "Auditoría externa")
    c.mkdir(parents=True, exist_ok=True)
    return c


def carpeta_respuestas(rutas):
    """Auditoría externa\\respuestas_requerimientos\\ : aquí va una carpeta por requerimiento."""
    c = carpeta_base(rutas) / "respuestas_requerimientos"
    c.mkdir(parents=True, exist_ok=True)
    return c


def _guardar_req(carpeta, req, limite):
    import json
    datos = {"radicado": req["radicado"], "tema": req["tema"], "subtema": req["subtema"],
             "recibido": req["recibido"].strftime("%Y-%m-%d"), "limite": limite.strftime("%Y-%m-%d"),
             "plazo_dias": req["plazo_dias"], "asunto_correo": req.get("asunto_correo", ""),
             "pdf": Path(req["pdf"]).name}
    (carpeta / "_datos_requerimiento.json").write_text(json.dumps(datos, ensure_ascii=False, indent=1),
                                                       encoding="utf-8")


def _cargar_req(carpeta, fila):
    """Datos del requerimiento: del json que deja la opción 1, o (carpetas viejas) del PDF + el seguimiento."""
    import json
    j = carpeta / "_datos_requerimiento.json"
    if j.exists():
        d = json.loads(j.read_text(encoding="utf-8"))
        d["recibido"] = datetime.strptime(d["recibido"], "%Y-%m-%d")
        d["limite"] = datetime.strptime(d["limite"], "%Y-%m-%d")
        d["pdf"] = carpeta / "1 Requerimiento" / d["pdf"]
        return d
    req_dir = carpeta / "1 Requerimiento"
    pdf = next((p for p in req_dir.glob("*.pdf") if R.leer_pdf(p)["radicado"]), None)
    if pdf is None:
        raise RuntimeError(f"No encuentro el PDF del requerimiento en {req_dir}")
    d = R.leer_pdf(pdf)
    asunto = ""
    msg = next(iter(req_dir.glob("*.msg")), None)
    if msg:
        try:
            import extract_msg
            m = extract_msg.Message(str(msg))
            asunto = m.subject or ""
            m.close()
        except Exception:
            pass
    d.update({"asunto_correo": asunto, "pdf": pdf,
              "recibido": datetime.strptime(fila["Recibido"], "%d/%m/%Y"),
              "limite": datetime.strptime(fila["Fecha límite"], "%d/%m/%Y")})
    return d


def _buscar_carpeta(rutas, fila):
    c = Path(str(fila.get("Carpeta", "")))
    if str(fila.get("Carpeta", "")) and c.exists():
        return c
    corto = re.search(r"ZONA\d-(\d{3,5}-\d{2})", fila["Radicado Auditoría externa"])
    claves = [fila["Radicado Auditoría externa"]] + ([corto.group(1)] if corto else [])
    for d in sorted(carpeta_base(rutas).rglob("*"), key=lambda p: len(str(p))):
        if d.is_dir() and d.name != "1 Requerimiento" and any(d.name.startswith(k) for k in claves):
            return d
    raise RuntimeError(f"No encuentro la carpeta de {fila['Radicado Auditoría externa']} dentro de "
                       f"{carpeta_base(rutas)}. ¿La moviste a otra parte?")


def _libre(ruta):
    ruta, n = Path(ruta), 2
    while ruta.exists():
        ruta = ruta.with_name(f"{ruta.stem.split(' (v')[0]} (v{n}){ruta.suffix}")
        n += 1
    return ruta


def _excel(ruta, hojas):
    from .salida import _guardar
    _guardar(ruta, {k: v for k, v in hojas.items() if v is not None and len(v.columns)})


def nuevo(rutas, datos, config, entrada=None):
    entrada = entrada or input("Arrastra aquí el correo (.msg), el PDF o la carpeta del requerimiento y pulsa Enter: ")
    if not str(entrada).strip():
        return None
    base = carpeta_base(rutas)
    req = R.cargar(entrada, carpeta_respuestas(rutas))
    if RT.reiterados(req):
        return nueva_reiteracion(rutas, req)
    tipo = R.tipo_de(req)
    limite = S.sumar_habiles(req["recibido"], req["plazo_dias"])
    print(f"\n   {req['radicado']} — {req['titulo']}")
    print(f"   Tema: {req['tema']}")
    print(f"   Llegó: {req['recibido']:%d/%m/%Y}  ->  vence: {limite:%d/%m/%Y} "
          f"({S.habiles_entre(datetime.now(), limite)} días hábiles)")
    print(f"   Tipo: {NOMBRES_TIPO[tipo]}")
    for s in req["solicitudes"]:
        print(f"     • {s[:140]}")
    cuentas = list(dict.fromkeys(req["cuentas_anexo"] + req["cuentas_texto"]))
    print(f"   Cuentas: {len(cuentas)} ({len(req['cuentas_anexo'])} del anexo, {len(req['cuentas_texto'])} del texto)")
    print("   Revisando catastro y planos...")
    an = A.ANALIZADORES[tipo](datos, req, config)
    if not req.get("plazo_explicito", True):
        an["pendientes"].append(f"El comunicado no dice plazo: el seguimiento usa {req['plazo_dias']} días hábiles.")
    if req.get("responde_a"):
        an["pendientes"].append(f"Es respuesta a nuestros oficios {', '.join(req['responde_a'])}: revisa lo que "
                                "dijimos ahí para no contradecirlo.")
    if not req["solicitudes"]:
        an["pendientes"].insert(0, "No pude leer qué piden (formato nuevo): mira el PDF y avísale a Dexter con el PDF.")
    carpeta = req["carpeta"]
    if tipo == "tipo_poblacion" and ST.pide_reliquidar(req):
        ruta_st, _ = ST.preparar(datos, req, carpeta, config)
        if ruta_st:
            an["pendientes"].insert(0, "Enviar a Tarifas el borrador 'Cálculo tarifario…' (Borradores). Cuando responda: "
                                       "opción 6 con su Excel.")
    # Excel de revisión (solo para ti)
    lo_que_pide = pd.DataFrame({"Lo que pide la Auditoría externa": req["solicitudes"] or ["(no se pudo leer: ver PDF)"]})
    pend = an["pendientes"] + [f"Confirmar en el Word: {p}" for p in O.pendientes_en_word(an)]
    hojas = {"Lo que falta (para ti)": pd.DataFrame({"Pendiente": pend or ["Nada: revisa y envía"]}),
             "Lo que pide": lo_que_pide, **an["hojas"]}
    _excel(_libre(carpeta / f"Revisión {req['radicado']}.xlsx"), hojas)
    # anexo y oficio
    ruta_anexo = None
    if an.get("anexo") is not None and len(an["anexo"][1]):
        ruta_anexo = _libre(carpeta / f"Anexo {req['radicado']}.xlsx")
        _excel(ruta_anexo, {"Anexo": an["anexo"][1]})
    word = _libre(carpeta / f"GC-2026-XXXX Respuesta {req['radicado']}.docx")
    O.generar(PLANTILLA, word, req, an)
    print(f"\n   ✅ Oficio: {word.name}")
    if ruta_anexo:
        print(f"   ✅ Anexo: {ruta_anexo.name}")
    if pend:
        print("\n   Lo que te falta antes de enviar:")
        for p in pend:
            print(f"     - {p}")
    (carpeta / "2 Soportes").mkdir(exist_ok=True)
    _guardar_req(carpeta, req, limite)
    S.registrar(base, req, NOMBRES_TIPO[tipo], limite, pend, carpeta, len(cuentas))
    print("\n   Siguiente: ajusta el Word (lo amarillo), pide el consecutivo GC al bot y usa la opción 2")
    print("   (correo a Jefe). Si alguna vez quieres mandar un pantallazo, déjalo en '2 Soportes' (opcional).")
    if os.name == "nt":
        os.startfile(carpeta)
    return carpeta


def _originales(rutas, req, df):
    """Para cada radicado reiterado: la carpeta del original, su oficio, el GC y la fecha de radicación."""
    out, avisos = [], []
    for rad in RT.reiterados(req):
        o = {"radicado": rad, "fecha_comunicado": RT.fecha_original(req, rad), "gc": "", "fecha_radicacion": "",
             "parrafos": [], "word": None, "carpeta": None}
        filas = df[df["Radicado Auditoría externa"] == rad]
        fila = filas.iloc[0].to_dict() if len(filas) else {"Radicado Auditoría externa": rad, "Carpeta": ""}
        try:
            o["carpeta"] = _buscar_carpeta(rutas, fila)
        except RuntimeError:
            avisos.append(f"No encontré la carpeta del {RT.corto(rad)}. Si nunca se cargó, arrastra primero su correo "
                          "(opción 1) y respóndelo; luego vuelve a cargar esta reiteración.")
            out.append(o)
            continue
        word, gc, fr = RT.respuesta_de(o["carpeta"], fila)
        o.update({"word": word, "gc": gc, "fecha_radicacion": fr})
        if word:
            try:
                o["parrafos"] = O.leer_cuerpo(word)
            except Exception as e:
                avisos.append(f"No pude leer {word.name} ({e}).")
        out.append(o)
    return out, avisos


def nueva_reiteracion(rutas, req):
    """La comunicación reitera uno o varios requerimientos: oficio corto + copia de la respuesta al original."""
    import shutil
    base = carpeta_base(rutas)
    df = S.leer(base)
    if RT.plazo_inmediato(req):
        req["plazo_dias"] = 1                             # "de manera inmediata": se le da un día hábil
    limite = S.sumar_habiles(req["recibido"], req["plazo_dias"])
    rads = RT.reiterados(req)
    print(f"\n   {req['radicado']} — REITERACIÓN de {', '.join(RT.corto(r) for r in rads)}")
    print(f"   Llegó: {req['recibido']:%d/%m/%Y}  ->  vence: {limite:%d/%m/%Y} "
          f"({'inmediato, ' if RT.plazo_inmediato(req) else ''}{S.habiles_entre(datetime.now(), limite)} días hábiles)")
    originales, avisos = _originales(rutas, req, df)
    carpeta = req["carpeta"]
    soportes = carpeta / "2 Soportes"
    soportes.mkdir(exist_ok=True)
    for o in originales:
        estado = "sin carpeta" if o["carpeta"] is None else \
            f"respuesta {o['gc'] or 'SIN GC todavía'}" + (f", radicada el {o['fecha_radicacion']}"
                                                          if o["fecha_radicacion"] else ", sin fecha de radicación")
        print(f"   Original {RT.corto(o['radicado'])}: {estado}")
        # la copia del oficio del original va adjunta (si ya está el PDF firmado, ese; si no, el Word)
        if o["carpeta"] is not None:
            pdf = next((p for p in o["carpeta"].glob("*.pdf") if o["gc"] and p.name.startswith(o["gc"])), None)
            copia = pdf or o["word"]
            if copia is not None:
                shutil.copy2(copia, soportes / copia.name)
                if pdf is None:
                    avisos.append(f"En '2 Soportes' quedó el Word {copia.name}. Si ya tienes el PDF firmado y "
                                  "radicado, cámbialo por ese.")
            # el original queda marcado en el seguimiento: hay que responder los dos
            filas = df.index[df["Radicado Auditoría externa"] == o["radicado"]]
            if len(filas):
                i = filas[0]
                nota = f"- Reiterado por {req['radicado']} (vence {limite:%d/%m/%Y}): responder los dos."
                if nota not in str(df.at[i, "Pendientes"]):
                    df.at[i, "Pendientes"] = (str(df.at[i, "Pendientes"]) + "\n" + nota).strip()
    S.guardar(base, df)
    an = RT.armar(req, originales)
    pend = avisos + an["pendientes"]
    if not RT.plazo_inmediato(req) and not req.get("plazo_explicito", True):
        pend.append(f"El comunicado no dice plazo: el seguimiento usa {req['plazo_dias']} días hábiles.")
    word = _libre(carpeta / f"GC-2026-XXXX Respuesta {req['radicado']}.docx")
    O.generar(PLANTILLA, word, req, an)
    pend += [f"Confirmar en el Word: {p}" for p in O.pendientes_en_word(an)]
    hojas = {"Lo que falta (para ti)": pd.DataFrame({"Pendiente": pend or ["Nada: revisa y envía"]}),
             "Originales": pd.DataFrame([{"Radicado original": o["radicado"], "Comunicado del": o["fecha_comunicado"],
                                          "Respuesta (GC)": o["gc"], "Radicada el": o["fecha_radicacion"],
                                          "Oficio": o["word"].name if o["word"] else "",
                                          "Carpeta": str(o["carpeta"] or "")} for o in originales])}
    _excel(_libre(carpeta / f"Revisión {req['radicado']}.xlsx"), hojas)
    print(f"\n   ✅ Oficio de la reiteración: {word.name}")
    if pend:
        print("\n   Lo que te falta antes de enviar:")
        for p in pend:
            print(f"     - {p}")
    _guardar_req(carpeta, req, limite)
    S.registrar(base, req, f"{NOMBRES_TIPO['reiteracion']}: {', '.join(rads)}", limite, pend, carpeta,
                0)
    print("\n   Siguiente: igual que siempre. Termina el original primero (si falta), pide el GC de esta y usa la")
    print("   opción 2: el correo a Jefe lleva este oficio + la copia de la respuesta al original.")
    if os.name == "nt":
        os.startfile(carpeta)
    return carpeta


def _elegir(df, texto):
    activos = df[~df["Estado"].astype(str).str.startswith("4")]
    if activos.empty:
        print("   No hay requerimientos pendientes en el seguimiento.")
        return None
    print()
    for n, (_, x) in enumerate(activos.iterrows(), 1):
        print(f"   {n}. {x['Radicado Auditoría externa']:<24} vence {x['Fecha límite']}  {x['Estado']}")
    e = input(f"\n{texto} (número de la lista o radicado): ").strip()
    if e.isdigit() and 1 <= int(e) <= len(activos):
        return activos.index[int(e) - 1]
    m = activos[activos["Radicado Auditoría externa"].str.contains(re.escape(e), na=False)] if e else activos.iloc[0:0]
    return m.index[0] if len(m) else None


def _preparar(rutas, df, i, gc=None):
    """Busca la carpeta y el Word final; pone el consecutivo. -> dict con todo lo que se adjunta, o None."""
    fila = df.loc[i]
    rad = fila["Radicado Auditoría externa"]
    carpeta = _buscar_carpeta(rutas, fila)
    words = sorted([w for w in carpeta.glob("*.docx") if not w.name.startswith("~$")],
                   key=lambda w: w.stat().st_mtime, reverse=True)
    if not words:
        print(f"   No hay ningún Word en {carpeta}")
        return None
    word = words[0]
    print(f"   Oficio: {word.name}")
    try:
        with open(word, "r+b"):
            pass
    except PermissionError:
        print("   ⚠ El Word está abierto: ciérralo (guardando tus cambios) y vuelve a intentar.")
        return None
    faltan = O.amarillos(word)
    if faltan:
        print("   ⚠ Todavía hay cosas en amarillo / entre corchetes en el Word:")
        for f in faltan:
            print(f"      - {f}")
        if not input("   ¿Crear el correo igual? (s/n): ").strip().lower().startswith("s"):
            return None
    final = carpeta / f"{gc} Respuesta {rad}.docx"
    O.poner_consecutivo(word, final, gc)
    if final != word:
        try:
            word.unlink()
        except OSError:
            pass
    anexo = next(iter(sorted([a for a in carpeta.glob("Anexo*.xlsx") if not a.name.startswith("~$")],
                             key=lambda a: a.stat().st_mtime, reverse=True)), None)
    sop = carpeta / "2 Soportes"
    soportes = [p for p in sop.glob("*") if p.is_file() and not p.name.startswith("~$")] if sop.exists() else []
    req = _cargar_req(carpeta, fila)
    return {"carpeta": carpeta, "word": final, "anexo": anexo, "soportes": soportes, "req": req,
            "parrafos": O.leer_cuerpo(final), "rad": rad}


def _pedir_gc(previo=""):
    while True:
        gc = input(f"Consecutivo que te dio el bot (ej. GC-2026-0000){' [Enter = ' + previo + ']' if previo else ''}: ")
        gc = gc.strip().upper().replace(" ", "") or previo
        if re.fullmatch(r"GC-\d{4}-\d{3,6}", gc):
            return gc
        print("   Debe verse así: GC-2026-0000")


def correo_jefe(rutas, config):
    """Opción 2: ya ajusté el oficio y tengo el consecutivo -> borrador a Jefe con todo adjunto."""
    base = carpeta_base(rutas)
    df = S.leer(base)
    i = _elegir(df, "¿Cuál requerimiento?")
    if i is None:
        return
    gc = _pedir_gc(str(df.at[i, "Respuesta (GC)"] or ""))
    x = _preparar(rutas, df, i, gc)
    if not x:
        return
    print(f"   Adjuntos: {x['word'].name}" + (f", {x['anexo'].name}" if x["anexo"] else "") +
          (f", {len(x['soportes'])} soporte(s)" if x["soportes"] else ""))
    try:
        n = C.borrar_borradores(x["rad"])
        if n:
            print(f"   (Borré {n} borrador(es) viejo(s) de este requerimiento)")
        print("   ✉ " + C.crear_jefe(x["req"], x["parrafos"], x, getattr(config, "AUDITORÍA_CORREOS", None), gc))
    except Exception as e:
        print(f"   ⚠ No pude crear el borrador en Outlook ({e}). Te dejo el texto en la carpeta.")
    (x["carpeta"] / "Correo a Jefe.txt").write_text(C.texto_jefe(x["req"], x["parrafos"], gc), encoding="utf-8")
    df.at[i, "Respuesta (GC)"] = gc
    df.at[i, "Carpeta"] = str(x["carpeta"])
    if str(df.at[i, "Estado"]).startswith("1"):
        df.at[i, "Estado"] = f"1 Correo a Jefe listo ({gc})"
    S.guardar(base, df)
    print("\n   ✅ Revisa y envía el borrador a Jefe. Cuando ella apruebe: opción 3 (correo a Radicación).")


def correo_radicacion(rutas, config):
    """Opción 3: Jefe aprobó -> borrador a Radicación con el oficio (por si se corrigió algo), anexo y requerimiento."""
    base = carpeta_base(rutas)
    df = S.leer(base)
    i = _elegir(df, "¿Cuál aprobó Jefe?")
    if i is None:
        return
    gc = str(df.at[i, "Respuesta (GC)"] or "")
    if not gc:
        print("   Este requerimiento todavía no tiene consecutivo: usa primero la opción 2.")
        gc = _pedir_gc()
    x = _preparar(rutas, df, i, gc)
    if not x:
        return
    print(f"   Adjuntos: {x['word'].name}" + (f", {x['anexo'].name}" if x["anexo"] else "") +
          (f", {len(x['soportes'])} soporte(s)" if x["soportes"] else "") +
          f" + requerimiento ({Path(x['req']['pdf']).name})")
    try:
        n = C.borrar_borradores(x["rad"], solo_radicacion=True)
        if n:
            print(f"   (Borré {n} borrador(es) viejo(s) a Radicación de este requerimiento)")
        print("   ✉ " + C.crear_radicacion(x["req"], x["parrafos"], {**x, "requerimiento": [x["req"]["pdf"]]},
                                     x["req"]["limite"], getattr(config, "AUDITORÍA_CORREOS", None), gc))
    except Exception as e:
        print(f"   ⚠ No pude crear el borrador en Outlook ({e}). Te dejo el texto en la carpeta.")
    (x["carpeta"] / "Correo a Radicación.txt").write_text(
        C.texto_radicacion(x["req"], x["parrafos"], x["req"]["limite"], gc, bool(x["anexo"])), encoding="utf-8")
    if not str(df.at[i, "Estado"]).startswith(("3", "4")):
        df.at[i, "Estado"] = f"{S.ESTADOS[1]} — aprobado; correo a Radicación listo"
    S.guardar(base, df)
    print("\n   ✅ Revisa y envía el borrador a Radicación.")


def seguimiento(rutas):
    base = carpeta_base(rutas)
    df = S.leer(base)
    if df.empty:
        print("   Todavía no hay requerimientos registrados.")
        return
    for i, x in df.iterrows():
        if str(x["Estado"]).startswith("4"):
            continue
        try:
            env = C.enviados(x["Radicado Auditoría externa"])
        except Exception:
            env = {}
        if "radicacion" in env and not str(x["Estado"]).startswith(("3", "4")):
            df.at[i, "Estado"] = f"{S.ESTADOS[2]} ({env['radicacion']:%d/%m %H:%M})"
        elif "jefe" in env and str(x["Estado"]).startswith("1"):
            df.at[i, "Estado"] = f"{S.ESTADOS[1]} ({env['jefe']:%d/%m %H:%M})"
    r = S.guardar(base, df)
    df = S.leer(base)
    print()
    for _, x in df.iterrows():
        q = x["Días hábiles que quedan"]
        marca = "✅" if str(x["Estado"]).startswith("4") else "⛔" if q not in ("",) and int(q) < 0 else \
            "🔴" if q not in ("",) and int(q) == 0 else "🟡" if q not in ("",) and int(q) <= 1 else "🟢"
        print(f"   {marca} {x['Radicado Auditoría externa']:<24} vence {x['Fecha límite']}  "
              f"{'(' + q + ' días)' if q else '':<10} {x['Estado']}")
    print(f"\n   Detalle: {r}")


def radicado(rutas):
    base = carpeta_base(rutas)
    df = S.leer(base)
    rad = input("Radicado de la Auditoría externa (ej. 9002 o CONTRATANTE-INT-9002-26): ").strip()
    m = df[df["Radicado Auditoría externa"].str.contains(re.escape(rad), na=False)] if rad else df.iloc[0:0]
    if m.empty:
        print("   No lo encuentro en el seguimiento.")
        return
    previo = df.at[m.index[0], "Respuesta (GC)"]
    gc = input(f"Número de la respuesta radicada [Enter = {previo or 'ninguno'}]: ").strip().upper() or previo
    fecha = input("Fecha de radicación (dd/mm/aaaa, Enter = hoy): ").strip() or datetime.now().strftime("%d/%m/%Y")
    i = m.index[0]
    df.at[i, "Respuesta (GC)"] = gc
    df.at[i, "Fecha radicación"] = fecha
    df.at[i, "Estado"] = f"{S.ESTADOS[3]} {gc}"
    S.guardar(base, df)
    carpeta = Path(df.at[i, "Carpeta"])
    for w in (carpeta.glob("GC-2026-XXXX*.docx") if carpeta.exists() else []):
        try:
            w.rename(w.with_name(w.name.replace("GC-2026-XXXX", gc)))
        except OSError:
            pass
    print(f"   ✅ {df.at[i, 'Radicado Auditoría externa']} queda radicado con {gc}.")


def pedir_tarifas(rutas, datos_fn, config):
    """Opción 7: para un requerimiento ya creado, Excel + borrador a Tarifas con el cálculo tarifario."""
    base = carpeta_base(rutas)
    df = S.leer(base)
    i = _elegir(df, "¿Para cuál requerimiento?")
    if i is None:
        return
    carpeta = _buscar_carpeta(rutas, df.loc[i])
    req = _cargar_req(carpeta, df.loc[i])
    try:
        req.update({k: v for k, v in R.leer_pdf(req["pdf"]).items() if k in ("solicitudes", "cuentas_texto", "texto")})
    except Exception as e:
        print(f"   ⚠ No pude releer el PDF ({e}).")
    t = input(f"   Cuentas (Enter = {', '.join(req.get('cuentas_texto', [])) or 'ninguna encontrada'}): ").strip()
    cuentas = [c for c in re.split(r"[,;\s]+", t) if c] or req.get("cuentas_texto", [])
    ruta, avisos = ST.preparar(datos_fn(), req, carpeta, config, cuentas)
    if not ruta:
        for a in avisos:
            print(f"   ⚠ {a}")
        return
    print("\n   ✅ Revisa y envía el borrador a Tarifas. Cuando responda: opción 6 con su Excel.")


def notas_requerimiento(rutas, datos_fn, config):
    """Opción 6: Excel de Tarifas → valores para SISCOM, usando los periodos que el oficio pide a CADA cuenta."""
    from . import notas
    periodos, carpeta = None, None
    df = S.leer(carpeta_base(rutas))
    i = _elegir(df, "¿De cuál requerimiento? (Enter = ninguno, se deduce de los meses de Tarifas)")
    if i is not None:
        carpeta = _buscar_carpeta(rutas, df.loc[i])
        req = _cargar_req(carpeta, df.loc[i])
        try:
            req.update({k: v for k, v in R.leer_pdf(req["pdf"]).items() if k in ("solicitudes", "texto")})
        except Exception as e:
            print(f"   ⚠ No pude releer el PDF ({e}). Se deduce de los meses de Tarifas.")
        periodos = ST.periodos_por_cuenta(" ".join(req.get("solicitudes", [])) or req.get("texto", "")) or None
    r = notas.con_archivo_tarifas(rutas, datos_fn(), config, periodos_oficio=periodos,
                                 carpeta=(carpeta / "Notas manuales") if carpeta else None)
    if r:
        print(f"\n✅ Excel listo:\n   {r}")


def menu(rutas, datos_fn, config):
    while True:
        print("\n" + "-" * 60 + "\n  REQUERIMIENTOS DE LA AUDITORÍA\n" + "-" * 60)
        print("  1. Nuevo requerimiento (revisión + oficio + anexo)")
        print("  2. Oficio terminado + consecutivo GC: correo a JEFE con todo adjunto")
        print("  3. Jefe aprobó: correo a RADICACION (firma y radicación) con todo adjunto")
        print("  4. Seguimiento (plazos y en qué va cada uno)")
        print("  5. Ya se radicó: anotar la fecha")
        print("  6. Notas manuales del requerimiento (Excel de Tarifas → valores para SISCOM)")
        print("  7. Pedir a Tarifas el cálculo tarifario (reliquidación urbano → rural)")
        print("  0. Volver")
        o = input("\nOpción: ").strip()
        if o == "0" or not o:
            return
        if o.strip('"').lower().endswith((".msg", ".pdf")) or Path(o.strip('"')).is_dir():
            try:                                       # arrastraste el archivo aquí: es un requerimiento nuevo
                nuevo(rutas, datos_fn(), config, o)
            except Exception as e:
                print(f"\n❌ {e}")
            continue
        try:
            if o == "1":
                nuevo(rutas, datos_fn(), config)
            elif o == "2":
                correo_jefe(rutas, config)
            elif o == "3":
                correo_radicacion(rutas, config)
            elif o == "4":
                seguimiento(rutas)
            elif o == "5":
                radicado(rutas)
            elif o == "6":
                notas_requerimiento(rutas, datos_fn, config)
            elif o == "7":
                pedir_tarifas(rutas, datos_fn, config)
        except Exception as e:
            print(f"\n❌ {e}")

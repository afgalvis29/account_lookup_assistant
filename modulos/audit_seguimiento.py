"""Seguimiento de los requerimientos de la Auditoría externa: 'Auditoría externa/Seguimiento auditoría externa.xlsx'.

Una fila por requerimiento: cuándo llegó, fecha límite (días hábiles, sin festivos), en qué va y dónde está.
"""
from datetime import datetime, timedelta

import pandas as pd

# Festivos de Colombia (revísalos cada año)
FESTIVOS = {datetime(2026, m, d) for m, d in [(1, 1), (1, 12), (3, 23), (4, 2), (4, 3), (5, 1), (5, 18), (6, 8),
                                               (6, 15), (6, 29), (7, 20), (8, 7), (8, 17), (10, 12), (11, 2),
                                               (11, 16), (12, 8), (12, 25)]} | \
           {datetime(2027, m, d) for m, d in [(1, 1), (1, 11), (3, 22), (3, 25), (3, 26), (5, 1), (5, 10), (5, 31),
                                               (6, 7), (7, 5), (7, 20), (8, 7), (8, 16), (10, 18), (11, 1), (11, 15),
                                               (12, 8), (12, 25)]}
ESTADOS = ["1 Borradores listos", "2 Enviado a Jefe", "3 Enviado a Radicación para radicar", "4 Radicado"]
COLUMNAS = ["Radicado Auditoría externa", "N° radicado AL", "Tema", "Tipo", "Cuentas", "Fecha comunicado",
            "Recibido", "Fecha límite", "Días hábiles que quedan", "Estado", "Respuesta (GC)", "Fecha radicación",
            "Pendientes", "Carpeta"]


def habil(d):
    d = datetime(d.year, d.month, d.day)
    return d.weekday() < 5 and d not in FESTIVOS


def sumar_habiles(desde, n):
    d = datetime(desde.year, desde.month, desde.day)
    while n > 0:
        d += timedelta(days=1)
        if habil(d):
            n -= 1
    return d


def habiles_entre(hoy, limite):
    """Días hábiles que quedan (0 = hoy es el último día; negativo = vencido)."""
    hoy = datetime(hoy.year, hoy.month, hoy.day)
    limite = datetime(limite.year, limite.month, limite.day)
    if hoy > limite:
        n, d = 0, limite
        while d < hoy:
            d += timedelta(days=1)
            if habil(d):
                n -= 1
        return n
    n, d = 0, hoy
    while d < limite:
        d += timedelta(days=1)
        if habil(d):
            n += 1
    return n


def ruta(base):
    return base / "Seguimiento auditoría externa.xlsx"


def leer(base):
    r = ruta(base)
    if r.exists():
        df = pd.read_excel(r, dtype=str).fillna("")
        for c in COLUMNAS:
            if c not in df.columns:
                df[c] = ""
        return df[COLUMNAS]
    return pd.DataFrame(columns=COLUMNAS)


def guardar(base, df):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    hoy = datetime.now()
    for i, x in df.iterrows():
        try:
            lim = datetime.strptime(str(x["Fecha límite"])[:10], "%d/%m/%Y")
            df.at[i, "Días hábiles que quedan"] = "" if str(x["Estado"]).startswith("4") else str(habiles_entre(hoy, lim))
        except ValueError:
            pass
    r = ruta(base)
    df.to_excel(r, index=False)
    wb = load_workbook(r)
    ws = wb.active
    rojo, amarillo, verde = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFF2CC", "E2EFDA"))
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    hdr = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        est = str(row[hdr.index("Estado")].value or "")
        q = row[hdr.index("Días hábiles que quedan")].value
        fill = verde if est.startswith("4") else rojo if q not in (None, "") and int(q) <= 0 else \
            amarillo if q not in (None, "") and int(q) <= 1 else None
        if fill:
            for c in row:
                c.fill = fill
    anchos = {"Tema": 50, "Pendientes": 60, "Carpeta": 40}
    from openpyxl.utils import get_column_letter
    for i, h in enumerate(hdr, 1):
        ws.column_dimensions[get_column_letter(i)].width = anchos.get(h, 16)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(r)
    return r


def registrar(base, req, tipo, limite, pendientes, carpeta, cuentas):
    df = leer(base)
    fila = {"Radicado Auditoría externa": req["radicado"], "N° radicado AL": req.get("radicado_al", ""),
            "Tema": req["tema"], "Tipo": tipo, "Cuentas": str(cuentas),
            "Fecha comunicado": req["fecha_comunicado"].strftime("%d/%m/%Y") if req.get("fecha_comunicado") else "",
            "Recibido": req["recibido"].strftime("%d/%m/%Y"), "Fecha límite": limite.strftime("%d/%m/%Y"),
            "Estado": ESTADOS[0], "Pendientes": "\n".join(f"- {p}" for p in pendientes), "Carpeta": str(carpeta)}
    if (df["Radicado Auditoría externa"] == req["radicado"]).any():
        i = df.index[df["Radicado Auditoría externa"] == req["radicado"]][0]
        for k, v in fila.items():
            if k in ("Estado",) and df.at[i, k] and not df.at[i, k].startswith("1"):
                continue                                   # no se devuelve el estado si ya avanzó
            df.at[i, k] = v
    else:
        df = pd.concat([df, pd.DataFrame([fila])], ignore_index=True)
    return guardar(base, df)

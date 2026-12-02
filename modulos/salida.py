"""Arma la respuesta de cada consulta: carpeta con Excel + borrador del correo (+ txt para SISCOM si aplica)."""
import re
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

DECISIONES = ["Sin cambio", "Nota / ajuste en factura", "Actualizar catastro en SISCOM", "Inactivar cuenta",
              "Visita en terreno", "Escalar"]

from . import buscador

AZUL = PatternFill("solid", fgColor="1F4E78")
ROJO = PatternFill("solid", fgColor="FCE4D6")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")

NOMBRES_CATASTRO = {"CUENTA_CONTRATO": "Cuenta", "SUSCRIPTOR": "Suscriptor", "NOMBRE": "Nombre",
                    "DIRECCION": "Dirección", "BARRIO": "Barrio", "DESCRIPCION_TIPOPRODUCTOR": "Clase de uso",
                    "ESTRATO": "Estrato", "UH": "UR", "UNH": "UNR", "UHD": "UR desocupadas", "UNHD": "UNR desocupadas",
                    "ESTADO": "Estado", "ESTADO_COBRO": "Estado cobro", "CICLO": "Ciclo",
                    "TIPO_FACTURACION": "Tipo facturación", "CUENTA_FAC_CONJUNTA": "Cuenta Comercializadora / facturación",
                    "FECHA_INGRESO": "Fecha ingreso catastro", "FECHA_AFORO": "Fecha aforo", "LOCALIDAD": "Localidad",
                    "CHIP": "CHIP", "COORDENADAX": "Coord X", "COORDENADAY": "Coord Y", "PUERTAAPUERTA": "Puerta a puerta",
                    "INIDCAPREDIODESOC": "Indicador desocupado", "TIPO_POBLACION": "Tipo población",
                    "MICROBARRIDO": "Microruta barrido", "USO_ESPECIAL": "Uso especial"}


def carpeta_consulta(rutas, tipo, clave):
    clave = re.sub(r"[^\w\- ]", "", str(clave))[:40].strip()
    c = rutas.consultas / f"{datetime.now():%Y-%m-%d %H%M} {tipo} {clave}"
    c.mkdir(parents=True, exist_ok=True)
    return c


def _tabla_catastro(df):
    cols = [c for c in NOMBRES_CATASTRO if c in df.columns]
    extra = [c for c in df.columns if c.startswith("Distancia")]
    return df[cols + extra].rename(columns=NOMBRES_CATASTRO)


def _formatear(ruta):
    wb = load_workbook(ruta)
    for ws in wb:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
            cell.fill = AZUL
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = Font(name="Arial", size=10)
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
        for i, col in enumerate(ws.columns, 1):
            largo = max(len(str(x.value or "")) for x in col)
            ws.column_dimensions[get_column_letter(i)].width = min(60, max(10, largo + 2))
        ws.freeze_panes = "A2"
        if ws.max_row > 1:
            ws.auto_filter.ref = ws.dimensions
        hdr = [c.value for c in ws[1]]
        if "Nivel" in hdr:
            for row in ws.iter_rows(min_row=2):
                if row[hdr.index("Nivel")].value == "Revisar":
                    for cell in row:
                        cell.fill = ROJO
        if "Alertas" in hdr:
            for row in ws.iter_rows(min_row=2):
                if row[hdr.index("Alertas")].value:
                    row[hdr.index("Alertas")].fill = ROJO
        if ws.title == "Decisión" and ws.max_row > 1:
            dv = DataValidation(type="list", formula1='"' + ",".join(DECISIONES) + '"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"B2:B{ws.max_row}")
        for k in ("Decisión", "Ajuste a cargar", "Observación"):
            if k in hdr:
                for row in ws.iter_rows(min_row=2):
                    row[hdr.index(k)].fill = AMARILLO
    wb.save(ruta)


def _guardar(ruta, hojas):
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            if df is not None:
                df.to_excel(w, sheet_name=nombre[:31], index=False)
    _formatear(ruta)


def _plata(v):
    return f"${v:,.0f}".replace(",", ".")


GLOSARIO = pd.DataFrame([
    ("Servicio servicio", "VALOR_VIG_ACTUAL_PERIODO_RES / _NRES", "Lo que vale el servicio del periodo (suma de los componentes)."),
    ("Subsidio", "SUBSIDIO_PERIODO_RES / _NRES", "Descuento a estratos 1, 2 y 3 (negativo)."),
    ("Contribución", "CONTRIBCION_PERIODO_RES / _NRES", "Sobrecosto a estratos 5, 6 y no residenciales (positivo)."),
    ("Cargo fijo x desocupado", "DEVOLUCIONES", "Ajuste de tarifa de julio 2026: hasta $206,65 por unidad, "
     "proporcional a los días facturados. Se aplicó a TODAS las cuentas; el nombre engaña."),
    ("Periodo desocupado", "PERIODODESOCUPADO = S y UR_DES", "Las unidades desocupadas pagan solo lo fijo: la "
     "recolección, disposición y aprovechamiento bajan casi a cero."),
    ("Recargo por no pago", "RECARGOS_NUEVOS_RES / _NRES", "Interés por la deuda vencida."),
    ("Deudas anteriores", "DEUDA_CAPITAL_MESES_ANT_* + DEUDA_INT_MESES_ANT", "Lo que quedó sin pagar de meses anteriores."),
    ("Cuota financiación / diferido", "CUOTA_FINANCIACION", "Cuota de un acuerdo de pago."),
    ("Notas crédito", "OTROS_NUEVOS_CREDITOS", "Ajustes a favor del usuario cargados en el periodo."),
    ("Ajuste a la decena", "AJUSTE_DECENA", "Redondeo del total."),
    ("Nota de ajuste", "TIPO_FACTURACION = 2 en el plano", "Reliquidación o anulación de un periodo ya facturado "
     "(fila aparte, con su propio número). En catastro TIPO_FACTURACION es otra cosa: DIRECTA / CONJUNTA."),
    ("Barrido y limpieza", "COMP_TBL", "Componente de barrido (no se cobra a lo rural)."),
    ("Limpieza urbana (CLUS)", "COMP_TLU", "Corte de césped, poda, lavado. A lo RURAL se le cobra casi nada (~$30)."),
    ("Recolección y transporte", "COMP_TRT", "Variable: depende de las toneladas."),
    ("Disposición final", "COMP_TDF", "Variable."), ("Tratamiento de lixiviados", "COMP_TTL", "Variable."),
    ("Aprovechamiento", "COMP_TRA", "Variable."), ("Comercialización", "COMP_TCS", "Fijo por suscriptor."),
    ("VIAT, TCS12, TCS18", "COMP_TVIAT, COMP_TCS12, COMP_TCS18", "Por confirmar con facturación."),
], columns=["Concepto en la factura", "Campo del plano", "Qué es"])
GLOSARIO.insert(1, "¿Suma o resta?", GLOSARIO["Concepto en la factura"].map({
    "Servicio servicio": "➕ Suma", "Subsidio": "➖ Resta", "Contribución": "➕ Suma",
    "Cargo fijo x desocupado": "➖ Resta (aunque diga 'cargo')", "Recargo por no pago": "➕ Suma",
    "Deudas anteriores": "➕ Suma", "Cuota financiación / diferido": "➕ Suma", "Notas crédito": "➖ Resta",
    "Ajuste a la decena": "Sube o baja unos pesos", "Nota de ajuste": "Negativa = abono; positiva = cobro",
    "Periodo desocupado": "Baja el servicio (paga solo lo fijo)", "VIAT, TCS12, TCS18": "Por confirmar",
}).fillna("Ya está dentro de 'Servicio servicio'"))


def factura_explicada(facturas, r=None):
    """Todas las facturas/notas, una debajo de otra, con cada concepto: valor, ¿suma o resta?, qué es."""
    bloques = []
    for _, x in facturas.iterrows():
        tipo = "NOTA DE AJUSTE" if buscador.es_nota(x) else "FACTURA"
        bloques.append({"Concepto (como sale en la factura)": f"{tipo} {x['FACG_NUMERO']} — periodo {x['FACG_PERIODO']} "
                        f"(del {x['FECINIPERIODO']} al {x['FECFINPERIODO']})", "Valor": None, "¿Suma o resta?": "",
                        "Qué es": "", "En esta cuenta": ""})
        filas, _ = buscador.explicar_factura(x, r)
        bloques += filas
        bloques.append({k: None for k in bloques[0]})
    return pd.DataFrame(bloques)


def registrar_pedido_comercializadora(rutas, filas):
    """Acumula en 'Pedir factura Comercializadora.xlsx' las cuentas cuya dirección solo se confirma con la factura de Comercializadora."""
    if not filas:
        return
    ruta = rutas.consultas / "Pedir factura Comercializadora.xlsx"
    nuevo = pd.DataFrame(filas)
    if ruta.exists():
        viejo = pd.read_excel(ruta, dtype=str)
        nuevo = pd.concat([viejo, nuevo[~nuevo["Cuenta"].isin(viejo["Cuenta"])]], ignore_index=True)
    _guardar(ruta, {"Pendientes": nuevo})


def _fila_comercializadora(r):
    return {"Cuenta": r["CUENTA_CONTRATO"], "Cuenta Comercializadora": r.get("CUENTA_FAC_CONJUNTA", ""),
            "Dirección en catastro": r["DIRECCION"], "Nombre": r["NOMBRE"],
            "Fecha consulta": datetime.now().strftime("%d/%m/%Y"), "Estado": "Pendiente pedir a Comercializadora",
            "Dirección según Comercializadora": ""}


def _hoja_decision(cuentas):
    """Hoja para el paso siguiente: qué hacer con cada cuenta (nota/ajuste, actualización, nada)."""
    return pd.DataFrame({"Cuenta": cuentas, "Decisión": "", "Ajuste a cargar": "", "Observación": ""})


# ---------------------------------------------------------------- ficha de una cuenta
def ficha(rutas, datos, f, config):
    carpeta = carpeta_consulta(rutas, "Cuenta", f["cuenta"])
    r = f["catastro"]
    al = pd.DataFrame([{"Nivel": "Revisar" if n == "revisar" else "Información", "Detalle": t}
                       for n, t in f["alertas"]]) if f["alertas"] else pd.DataFrame({"Nivel": [], "Detalle": []})
    fact = pd.DataFrame([buscador.resumen_factura(x) for _, x in f["facturas"].iterrows()])
    hojas = {"Alertas": al}
    if not f["facturas"].empty:
        hojas["Factura explicada"] = factura_explicada(f["facturas"], r)
    if r:
        hojas["Catastro"] = _tabla_catastro(pd.DataFrame([r])).T.reset_index().set_axis(["Campo", "Valor"], axis=1)
    hojas["Facturas"] = fact
    if f["duplicados"]:
        hojas["Misma unidad (otra cuenta)"] = _tabla_catastro(pd.DataFrame(f["duplicados"]))
    if len(f.get("posibles", [])):
        hojas["Posible misma unidad"] = _tabla_catastro(f["posibles"])
    if len(f["vecinos"]):
        hojas["Mismas coordenadas"] = _tabla_catastro(f["vecinos"])
    hojas["Decisión"] = _hoja_decision([f["cuenta"]])
    hojas["Conceptos"] = GLOSARIO
    _guardar(carpeta / f"Ficha cuenta {f['cuenta']}.xlsx", hojas)
    if r and any("factura de la cuenta" in t for _, t in f["alertas"]):
        registrar_pedido_comercializadora(rutas, [_fila_comercializadora(r)])

    # ---- correo
    L = ["Buen día,", "", f"Revisé la cuenta {f['cuenta']}:", ""]
    if not r:
        L.append(f"- La cuenta {f['cuenta']} no está registrada en el catastro de Regional A "
                 f"(catastro del {datos.estado.get('catastro_fecha', '')}).")
    else:
        activa = "activa" if buscador.ACTIVA(r) else f"con estado {r['ESTADO']} y estado de cobro {r['ESTADO_COBRO']}"
        conj = (f" con Comercializadora (cuenta {r['CUENTA_FAC_CONJUNTA']})" if r["TIPO_FACTURACION"] == "CONJUNTA" else "")
        L.append(f"- En catastro está {activa}, a nombre de {r['NOMBRE']}, en la dirección {r['DIRECCION']} "
                 f"(barrio {r['BARRIO'] or 'sin barrio'}).")
        L.append(f"- Clase de uso {r['DESCRIPCION_TIPOPRODUCTOR']}, {r['UH'] or 0} unidad(es) residencial(es) y "
                 f"{r['UNH'] or 0} no residencial(es), ciclo {r['CICLO']}, facturación {r['TIPO_FACTURACION'].lower()}{conj}.")
        L.append(f"- Ingresó a catastro el {r['FECHA_INGRESO']}.")
    normales = f["facturas"][~f["facturas"].apply(buscador.es_nota, axis=1)] if not f["facturas"].empty else f["facturas"]
    if not normales.empty:
        u = normales.iloc[0]
        L.append(f"- Última factura: periodo {u['FACG_PERIODO']}, factura {u['FACG_NUMERO']}, total "
                 f"{_plata(u['FACG_VALRTOTAL'])}, del {u['FECINIPERIODO']} al {u['FECFINPERIODO']}.")
    if f["alertas"]:
        L += ["", "Hallazgos:"] + [f"- {t}" for n, t in f["alertas"]]
    L += ["", "Adjunto la ficha con el detalle de catastro y de las últimas facturas.", "", "Quedo atento.", "",
          config.FIRMA]
    (carpeta / "Correo de respuesta.txt").write_text("\n".join(L), encoding="utf-8")
    return carpeta


# ---------------------------------------------------------------- búsqueda por dirección / nombre
def direccion(rutas, datos, texto, res, config):
    carpeta = carpeta_consulta(rutas, "Direccion", texto)
    q = res["buscado"]
    hojas = {"Resultado": _tabla_catastro(res["exacta"]) if len(res["exacta"]) else None,
             "Unidades por torre": res["torres"] if len(res["torres"]) else None,
             "Todas en esa dirección": _tabla_catastro(res["todas"]) if len(res["todas"]) else None,
             "Posible misma unidad": _tabla_catastro(res["posibles"]) if len(res["posibles"]) else None}
    if not any(v is not None for v in hojas.values()):
        hojas = {"Resultado": pd.DataFrame({"Resultado": [f"No se encontró '{texto}' en catastro"]})}
    _guardar(carpeta / "Busqueda direccion.xlsx", hojas)

    L = ["Buen día,", "", f"Revisé en catastro la dirección {texto}:", ""]
    unidad = " ".join(x for x in [f"torre {q['torre']}" if q["torre"] else "", f"apto {q['apto']}" if q["apto"] else ""] if x)
    if len(res["exacta"]) == 1:
        r = res["exacta"].iloc[0]
        L.append(f"- Corresponde a la cuenta {r['CUENTA_CONTRATO']}, a nombre de {r['NOMBRE']}, registrada como "
                 f"{r['DIRECCION']}, estado {r['ESTADO']}/{r['ESTADO_COBRO']}, facturación {r['TIPO_FACTURACION'].lower()}.")
    elif len(res["exacta"]) > 1:
        L.append(f"- Hay {len(res['exacta'])} cuentas con esa dirección {unidad}: "
                 + ", ".join(res["exacta"]["CUENTA_CONTRATO"].head(10)) + ". Ver el detalle en el adjunto.")
        tipos = set(res["exacta"]["TIPO_FACTURACION"])
        if q["apto"] and len(tipos) > 1:
            L.append("- Ojo: la misma unidad tiene cuenta DIRECTA y CONJUNTA. Posible doble facturación.")
    elif len(res["todas"]):
        torres = [t for t in res["torres"]["Torre"] if t]
        L.append(f"- La dirección base {q['base']} sí está en catastro, con {len(res['todas'])} unidades"
                 + (f" en las torres {', '.join(sorted(torres, key=lambda x: (len(x), x)))}." if torres else "."))
        if q["torre"] and q["torre"] not in torres:
            L.append(f"- La torre {q['torre']} NO está registrada en catastro: esas unidades no tienen cuenta todavía.")
        elif unidad:
            L.append(f"- La unidad {unidad} no aparece registrada con esa dirección.")
    else:
        L.append(f"- No encontramos la dirección {q['base']} en el catastro de Regional A.")
    if len(res["posibles"]):
        L.append(f"- Con la misma torre y apto, cerca o del mismo conjunto, aparecen: "
                 + "; ".join(f"{x['CUENTA_CONTRATO']} ({x['DIRECCION']})" for _, x in res["posibles"].head(5).iterrows())
                 + ". Puede ser el mismo inmueble registrado con otra dirección.")
    L += ["", "Adjunto el detalle.", "", "Quedo atento.", "", config.FIRMA]
    (carpeta / "Correo de respuesta.txt").write_text("\n".join(L), encoding="utf-8")
    return carpeta


def nombre(rutas, datos, texto, res, config):
    carpeta = carpeta_consulta(rutas, "Nombre", texto)
    _guardar(carpeta / "Busqueda nombre.xlsx", {"Resultado": _tabla_catastro(res) if len(res) else
                                                pd.DataFrame({"Resultado": [f"Sin resultados para '{texto}'"]})})
    return carpeta


# ---------------------------------------------------------------- lote
def lote(rutas, datos, tabla, origen, config, periodo=None):
    carpeta = carpeta_consulta(rutas, "Lote", origen)
    alerta = tabla["Alertas"].fillna("").ne("") if "Alertas" in tabla else pd.Series(False, index=tabla.index)
    no = (tabla["¿En catastro?"] == "No").sum()
    resumen = pd.DataFrame({"Concepto": ["Filas en la lista", "En catastro", "No están en catastro", "Con alertas"],
                            "Cantidad": [len(tabla), len(tabla) - no, no, int(alerta.sum())]})
    tipos = {}
    for t in tabla.get("Alertas", pd.Series(dtype=str)).fillna(""):
        for parte in filter(None, t.split(" | ")):
            if "No se encontró" in parte:
                continue
            k = ("Pedir factura a Comercializadora" if "factura de la cuenta" in parte else
                 "Rural con microruta de barrido" if "microruta" in parte else
                 "Rural facturada con tarifa urbana" if "tarifa URBANA" in parte else
                 "Uso especial Sin Aporte" if "Sin Aporte" in parte else
                 "Deuda que no baja (posible pago revertido)" if "deuda anterior" in parte else
                 "Dirección incompleta" if "incompleta" in parte else "Misma unidad con otra cuenta"
                 if "Misma unidad" in parte else "Cuenta inactiva / sin cobro" if "estado" in parte
                 else "Desocupado sin aplicar" if "desocupada" in parte else "Otra")
            tipos[k] = tipos.get(k, 0) + 1
    if tipos:
        resumen = pd.concat([resumen, pd.DataFrame({"Concepto": [f"  {k}" for k in tipos], "Cantidad": list(tipos.values())})])
    if "Tipo facturación" in tabla:
        tf = tabla["Tipo facturación"].fillna("Sin dato").value_counts()
        resumen = pd.concat([resumen, pd.DataFrame({"Concepto": [f"Facturación {k.lower()}" for k in tf.index],
                                                    "Cantidad": tf.values})])
    cuentas = tabla.get("Cuenta catastro", pd.Series(dtype=str)).dropna().tolist()
    _guardar(carpeta / f"Cruce {origen}.xlsx", {"Resumen": resumen, "Cruce": tabla,
                                                "Decisión": _hoja_decision(cuentas), "Conceptos": GLOSARIO})
    comercializadora = tabla[tabla.get("Alertas", pd.Series("", index=tabla.index)).fillna("").str.contains("factura de la cuenta")]
    if len(comercializadora):
        cat = datos.catastro.set_index("CUENTA_CONTRATO")
        registrar_pedido_comercializadora(rutas, [_fila_comercializadora({**cat.loc[c].to_dict(), "CUENTA_CONTRATO": c})
                                      for c in comercializadora["Cuenta catastro"] if c in cat.index])
    txt = escribir_txt(carpeta, datos, cuentas, periodo) if cuentas else []

    L = ["Buen día,", "", f"Crucé la lista '{origen}' contra el catastro de Regional A "
         f"(catastro del {datos.estado.get('catastro_fecha', '')}):", ""]
    L += [f"- {r.Concepto.strip()}: {r.Cantidad:,}".replace(",", ".") for r in resumen.itertuples()]
    L += ["", "En el archivo adjunto está el cruce cuenta por cuenta; las alertas están resaltadas.", "",
          "Quedo atento.", "", config.FIRMA]
    (carpeta / "Correo de respuesta.txt").write_text("\n".join(L), encoding="utf-8")
    return carpeta, txt


# ---------------------------------------------------------------- txt para SISCOM
def escribir_txt(carpeta, datos, cuentas, periodo=None):
    """Un txt por tipo de facturación (formato SISCOM 'cuenta|'), con el periodo en el nombre."""
    periodo = periodo or (datos.periodos[-1] if datos.periodos else datetime.now().strftime("%y%m"))
    c = datos.catastro.set_index("CUENTA_CONTRATO")["TIPO_FACTURACION"]
    unicas = list(dict.fromkeys(buscador.limpiar_cuenta(x) for x in cuentas))
    hechos = []
    for tipo in ("DIRECTA", "CONJUNTA"):
        lista = [x for x in unicas if x in c.index and c.get(x) == tipo]
        if lista:
            ruta = carpeta / f"{periodo} - {tipo}.txt"
            with open(ruta, "w", newline="") as fh:
                fh.write("".join(f"{x}|\r\n" for x in lista))
            hechos.append((ruta.name, len(lista)))
    sin = [x for x in unicas if x not in c.index]
    if sin:
        (carpeta / "Cuentas no encontradas en catastro.txt").write_text("\n".join(sin), encoding="utf-8")
        hechos.append(("Cuentas no encontradas en catastro.txt", len(sin)))
    return hechos


def revision(rutas, datos, hojas, config):
    carpeta = carpeta_consulta(rutas, "Revision", "catastro completo")
    resumen = pd.DataFrame({"Revisión": list(hojas), "Cuentas": [len(v) for v in hojas.values()]})
    salida = {"Resumen": resumen}
    for k, v in hojas.items():
        salida[k] = _tabla_catastro(v).join(v[[c for c in v.columns if c.startswith("Desocupado en")]]) \
            if len(v) else pd.DataFrame({"Resultado": ["Sin casos"]})
    salida["Conceptos"] = GLOSARIO
    _guardar(carpeta / "Revision catastro.xlsx", salida)
    return carpeta, resumen

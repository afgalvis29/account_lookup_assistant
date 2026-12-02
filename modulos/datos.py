"""
Lee el catastro y los planos de SISCOM y guarda una 'copia rápida' (.pkl) para que las consultas tarden segundos.
Solo se reconvierte un archivo cuando cambia (por fecha y tamaño).
"""
import bz2
import json
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import direcciones

VERSION = 5          # si cambia, la copia rápida se vuelve a armar sola (trae columnas nuevas)

COL_CATASTRO = ["SUSCRIPTOR", "CUENTA_CONTRATO", "LOCALIDAD", "ZONA", "TIPO_PRODUCTOR", "DESCRIPCION_TIPOPRODUCTOR",
                "USO_ESPECIAL", "ESTRATO", "ESTADO", "ESTADO_COBRO", "CICLO", "FECHA_INGRESO", "NOMBRE", "DIRECCION",
                "BARRIO", "FECHA_AFORO", "UH", "UNH", "UHD", "UNHD", "INIDCAPREDIODESOC", "PUERTAAPUERTA",
                "CODIGO_MULTI", "COORDENADAX", "COORDENADAY", "CHIP", "TIPO_FACTURACION", "CUENTA_FAC_CONJUNTA",
                "MANZANA", "LOTE", "CODIGO_BARRIO", "TIPO_POBLACION", "MICROBARRIDO", "BARRIDO", "CARACTERISTICA",
                "FECHA_CARACTERISTICA", "RECOLECCION", "MICRORECOLECCION",
                "MICRORECOLECCION_PICO", "MICROCONTENERIZACION", "MICROCONTENERIZACION_PICO", "INDICADOR_DINC"]

# Componentes de la tarifa (en el plano vienen por residencial _RES_ y no residencial _NRES_; se guardan sumados)
COMPONENTES = {"TBL": "Barrido y limpieza", "TLU": "Limpieza urbana (CLUS)", "TRT": "Recolección y transporte",
               "TDF": "Disposición final", "TTL": "Tratamiento de lixiviados", "TRA": "Aprovechamiento",
               "TCS": "Comercialización", "TVIAT": "VIAT (por confirmar)", "TCS12": "TCS12 (por confirmar)",
               "TCS18": "TCS18 (por confirmar)"}

COL_PLANO = ["TIPO_FACTURACION", "FACG_PERIODO", "SRVS_SUSCRIPCION", "FACG_NUMERO", "SECUENCIA", "SUBS_ESTADO",
             "CICL_NOMBRE", "FECFACTURACION", "FECLIMITEDEPAGO", "FECINIPERIODO", "FECFINPERIODO", "DIAS_PERIODO",
             "PERS_NOMBRE", "PRED_DIRECCION", "PRED_DIRENVIO", "PARM_ESTRATO", "CLAU_CLASEUSO", "PERIODODESOCUPADO",
             "BASE_UR", "UR_DES", "BASE_UNR", "UNR_DES", "EDADFACTURA", "PAGOVALOR", "PAGOFECHA", "FACG_VALRTOTAL",
             "VALOR_VIG_ACTUAL_PERIODO_RES", "VALOR_VIG_ACTUAL_PERIODO_NRES", "SUBSIDIO_PERIODO_RES",
             "SUBSIDIO_PERIODO_NRES", "CONTRIBCION_PERIODO_RES", "CONTRIBCION_PERIODO_NRES", "RECARGOS_NUEVOS_RES",
             "RECARGOS_NUEVOS_NRES", "CUOTA_FINANCIACION", "AJUSTE_DECENA", "OTROS_NUEVOS_DEBITOS",
             "OTROS_NUEVOS_CREDITOS", "DEUDA_CAPITAL_MESES_ANT_RES", "DEUDA_CAPITAL_MESES_ANT_NRES",
             "DESCUENTO_CALIDAD", "OTROS_DESCUENTOS", "OTROS_AJUSTES", "DEVOLUCIONES", "CLASE_FACTURACION",
             "FREC_BARRIDO", "TIPO_POBLACION", "PARM_USOESPECIAL", "DEUDA_INT_MESES_ANT", "SERVICIOS_ESPECIALES",
             "CODIGO_TARIFA", "PAGADOR", "TIPOAFORO", "INDICADOR_DINC"] + \
            [f"VIG_ACTUAL_PERIODO_{t}_{k}" for k in COMPONENTES for t in ("RES", "NRES")]

NUMERICAS = ["FACG_VALRTOTAL", "VALOR_VIG_ACTUAL_PERIODO_RES", "VALOR_VIG_ACTUAL_PERIODO_NRES",
             "SUBSIDIO_PERIODO_RES", "SUBSIDIO_PERIODO_NRES", "CONTRIBCION_PERIODO_RES", "CONTRIBCION_PERIODO_NRES",
             "RECARGOS_NUEVOS_RES", "RECARGOS_NUEVOS_NRES", "CUOTA_FINANCIACION", "AJUSTE_DECENA",
             "OTROS_NUEVOS_DEBITOS", "OTROS_NUEVOS_CREDITOS", "DEUDA_CAPITAL_MESES_ANT_RES",
             "DEUDA_CAPITAL_MESES_ANT_NRES", "DESCUENTO_CALIDAD", "OTROS_DESCUENTOS", "OTROS_AJUSTES", "DEVOLUCIONES",
             "PAGOVALOR", "DEUDA_INT_MESES_ANT", "SERVICIOS_ESPECIALES"]


def _abrir(ruta: Path):
    return bz2.open(ruta, "rt", encoding="latin-1") if ruta.suffix.lower() == ".bz2" else open(ruta, encoding="latin-1")


def _firma(ruta: Path):
    st = ruta.stat()
    return f"{ruta.name}|{st.st_size}|{int(st.st_mtime)}"


def _leer_estado(rutas):
    f = rutas.rapida / "estado.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}


def _guardar_estado(rutas, estado):
    (rutas.rapida / "estado.json").write_text(json.dumps(estado, indent=2, ensure_ascii=False), encoding="utf-8")


def _archivos_datos(carpeta: Path, patron: str):
    return sorted([p for p in carpeta.glob(patron) if p.is_file() and not p.name.startswith("~$")],
                  key=lambda p: p.stat().st_mtime)


# ---------------------------------------------------------------- catastro
def ordenar_catastro(rutas, avisar=print):
    """Deja en 'actual' solo el más reciente; los demás pasan a 'historico' con su fecha."""
    archivos = _archivos_datos(rutas.catastro_actual, "*")
    if not archivos:
        raise FileNotFoundError(f"No hay ningún catastro en:\n  {rutas.catastro_actual}\n"
                                "Descarga el plano de catastro de SISCOM (.bz2) y déjalo en esa carpeta.")
    for viejo in archivos[:-1]:
        fecha = datetime.fromtimestamp(viejo.stat().st_mtime).strftime("%Y-%m-%d")
        destino = rutas.catastro_historico / f"{fecha} {viejo.name}"
        if destino.exists():
            destino = destino.with_name(f"{destino.stem} ({int(viejo.stat().st_mtime)}){destino.suffix}")
        shutil.move(str(viejo), str(destino))
        avisar(f"   catastro anterior movido a historico: {destino.name}")
    return archivos[-1]


def actualizar_catastro(rutas, avisar=print):
    fuente = ordenar_catastro(rutas, avisar)
    estado = _leer_estado(rutas)
    destino = rutas.rapida / "catastro.pkl"
    if estado.get("catastro") == _firma(fuente) and destino.exists() and estado.get("version") == VERSION:
        avisar(f"   catastro al día ({fuente.name})")
        return
    avisar(f"   leyendo catastro {fuente.name} (puede tardar 1 minuto)...")
    with _abrir(fuente) as fh:
        df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False,
                         usecols=lambda c: c in COL_CATASTRO)
    df = df.apply(lambda s: s.str.strip())
    p = df["DIRECCION"].map(direcciones.partes)
    df["DIR_BASE"] = p.map(lambda x: x["base"])
    df["DIR_CLAVE"] = p.map(lambda x: x["clave"])
    df["DIR_TORRE"] = p.map(lambda x: x["torre"])
    df["DIR_APTO"] = p.map(lambda x: x["apto"])
    df.to_pickle(destino)
    estado["catastro"] = _firma(fuente)
    estado["catastro_archivo"] = fuente.name
    estado["catastro_fecha"] = datetime.fromtimestamp(fuente.stat().st_mtime).strftime("%d/%m/%Y")
    estado["catastro_cuentas"] = len(df)
    _guardar_estado(rutas, estado)
    avisar(f"   catastro listo: {len(df):,} cuentas")


# ---------------------------------------------------------------- planos
class PlanoVacio(Exception):
    pass


def _periodo_de(ruta: Path):
    """Lee las primeras filas del plano para saber de qué periodo es (ej. '2609')."""
    with _abrir(ruta) as fh:
        cabeza = fh.read(20000)
    if "ORA-" in cabeza or cabeza.count("\n") < 3:
        raise PlanoVacio(f"{ruta.name} salió VACÍO de SISCOM (error de la consulta: en el filtro de fecha se escribió "
                         "un número, ej. 2026, y SISCOM espera una FECHA). Descárgalo otra vez poniendo la fecha "
                         "completa (ej. 30/09/2026) y bórralo de la carpeta.")
    with _abrir(ruta) as fh:
        df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=["FACG_PERIODO"], nrows=5000)
    df = df[df["FACG_PERIODO"].str.strip().str.fullmatch(r"\d{4}")]
    return df["FACG_PERIODO"].str.strip().mode()[0]


def _sumar_componentes(df):
    """VIG_ACTUAL_PERIODO_RES_TBL + ..._NRES_TBL -> COMP_TBL (y así con cada componente): menos memoria."""
    for k in COMPONENTES:
        cols = [c for c in (f"VIG_ACTUAL_PERIODO_RES_{k}", f"VIG_ACTUAL_PERIODO_NRES_{k}") if c in df]
        df[f"COMP_{k}"] = sum(pd.to_numeric(df[c].str.replace(",", "."), errors="coerce").fillna(0) for c in cols) \
            if cols else 0.0
        df.drop(columns=cols, inplace=True)
    return df


def _referencia_rural(df):
    """Valor de 'Limpieza urbana' por unidad que se cobra a las cuentas RURALES, por fecha de inicio del periodo.
    Sirve para estimar la reliquidación cuando una cuenta rural se facturó con tarifa urbana."""
    f = df[(df["TIPO_POBLACION"] == "2") & (df["CLASE_FACTURACION"].isin(["3", "4"]))].copy()
    if f.empty:
        return {}
    u = pd.to_numeric(f["BASE_UR"], errors="coerce").fillna(0) + pd.to_numeric(f["BASE_UNR"], errors="coerce").fillna(0)
    f["tlu_u"] = f["COMP_TLU"] / u.where(u > 0)
    f = f[f["tlu_u"] > 0]
    return f.groupby("FECINIPERIODO")["tlu_u"].median().round(2).to_dict()


MESES_EN = {"JAN": "01", "FEB": "02", "MAR": "03", "APR": "04", "MAY": "05", "JUN": "06", "JUL": "07", "AUG": "08",
            "SEP": "09", "OCT": "10", "NOV": "11", "DEC": "12"}
MINIMO_PERIODO = 1000      # un periodo con menos filas son solo notas sueltas: van con el mes en que se facturaron


def _mes_facturacion(fecha):
    """'28-SEP-26' -> '2609'."""
    try:
        d, m, a = str(fecha).split("-")
        return a[-2:] + MESES_EN[m.upper()]
    except (ValueError, KeyError):
        return ""


def _cobertura(ruta: Path):
    """Qué periodos trae un plano y cuántas filas de cada uno (un plano puede traer varios meses)."""
    _periodo_de(ruta)                                      # avisa si salió vacío
    with _abrir(ruta) as fh:
        s = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=["FACG_PERIODO"])["FACG_PERIODO"]
    s = s.str.strip()
    return {k: int(v) for k, v in s[s.str.fullmatch(r"\d{4}")].value_counts().items()}


def actualizar_planos(rutas, avisar=print):
    """Lee todos los PlanoFacturacion* de la carpeta planos (sueltos o en subcarpetas; de un mes o de varios) y
    guarda una copia rápida por periodo. Si dos planos traen el mismo periodo, gana el más nuevo."""
    estado = _leer_estado(rutas)
    planos = estado.setdefault("planos", {})
    archivos = [p for p in rutas.planos.rglob("PlanoFacturacion*") if p.is_file() and not p.name.startswith("~$")]
    if not archivos:
        avisar(f"   (no hay planos de facturación todavía en {rutas.planos})")
    cobertura = estado.setdefault("cobertura_por_archivo", {})
    dueño = {}                                             # periodo -> archivo más nuevo que lo trae completo
    for f in sorted(archivos, key=lambda p: p.stat().st_mtime):
        firma = _firma(f)
        try:
            if firma not in cobertura:
                avisar(f"   revisando qué meses trae {f.name}...")
                cobertura[firma] = _cobertura(f)
        except PlanoVacio as e:
            avisar(f"   ⚠ {e}")
            continue
        for per, n in cobertura[firma].items():
            if n >= MINIMO_PERIODO:
                dueño[per] = f
    por_archivo = {}
    for per, f in dueño.items():
        por_archivo.setdefault(f, []).append(per)
    for fuente, pers in por_archivo.items():
        firma = _firma(fuente)
        pendientes = [p for p in pers if not (planos.get(p) == firma and (rutas.rapida / f"facturas_{p}.pkl").exists()
                                              and estado.get("version") == VERSION)]
        for p in sorted(set(pers) - set(pendientes)):
            avisar(f"   plano {p} al día")
        if not pendientes:
            continue
        avisar(f"   leyendo {fuente.name} (periodos {', '.join(sorted(pendientes))})...")
        partes = {p: [] for p in pendientes}
        with _abrir(fuente) as fh:
            for ch in pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=lambda c: c in COL_PLANO,
                                  chunksize=200000):
                ch = ch.apply(lambda s: s.str.strip())
                destino = ch["FACG_PERIODO"].where(ch["FACG_PERIODO"].isin(pers),
                                                   ch["FECFACTURACION"].map(_mes_facturacion))
                ch = ch[destino.isin(pendientes)]
                if ch.empty:
                    continue
                destino = destino[ch.index]
                ch = _sumar_componentes(ch)
                for c in NUMERICAS:
                    if c in ch:
                        ch[c] = pd.to_numeric(ch[c].str.replace(",", "."), errors="coerce").fillna(0)
                for p, g in ch.groupby(destino):
                    partes[p].append(g)
        for per in sorted(pendientes):
            df = pd.concat(partes[per], ignore_index=True) if partes[per] else pd.DataFrame(columns=COL_PLANO)
            estado.setdefault("rural_tlu", {})[per] = _referencia_rural(df)
            df.to_pickle(rutas.rapida / f"facturas_{per}.pkl")
            planos[per] = firma
            avisar(f"   plano {per} listo: {len(df):,} facturas")
    estado["version"] = VERSION
    _guardar_estado(rutas, estado)


def actualizar(rutas, avisar=print):
    rutas.crear()
    actualizar_catastro(rutas, avisar)
    actualizar_planos(rutas, avisar)


# ---------------------------------------------------------------- lectura
class Datos:
    """Carga la copia rápida una sola vez por sesión."""

    def __init__(self, rutas):
        self.rutas = rutas
        f = rutas.rapida / "catastro.pkl"
        if not f.exists():
            raise FileNotFoundError("Todavía no hay copia rápida. Corre primero la opción 1 (Actualizar datos).")
        self.catastro = pd.read_pickle(f)
        self.estado = _leer_estado(rutas)
        self._facturas = None
        self._idx = {}

    def por(self, columnas, valor):
        """Filas del catastro con esos valores, usando un índice (rápido aunque se consulte miles de veces)."""
        clave = tuple(columnas)
        if clave not in self._idx:
            self._idx[clave] = self.catastro.groupby(list(columnas), sort=False).indices
        pos = self._idx[clave].get(valor)
        return self.catastro.iloc[pos] if pos is not None else self.catastro.iloc[0:0]

    @property
    def periodos(self):
        return sorted(p.stem.split("_")[1] for p in self.rutas.rapida.glob("facturas_*.pkl"))

    @property
    def facturas(self):
        if self._facturas is None:
            partes = [pd.read_pickle(self.rutas.rapida / f"facturas_{p}.pkl").assign(PLANO=p) for p in self.periodos]
            self._facturas = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame(columns=COL_PLANO + ["PLANO"])
        return self._facturas

    def info(self):
        e = self.estado
        per = ", ".join(self.periodos) or "ninguno"
        return (f"Catastro: {e.get('catastro_archivo', '?')} ({e.get('catastro_fecha', '?')}, "
                f"{e.get('catastro_cuentas', 0):,} cuentas) | Planos: {per}")

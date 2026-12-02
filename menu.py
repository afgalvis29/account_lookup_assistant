"""
BUSCADOR DE CUENTAS — Regional A
Responde las consultas del equipo con el catastro y los planos de facturación, sin abrir el archivo pesado.
"""
import os
import re
import sys
from pathlib import Path

import pandas as pd

try:
    import config
except ImportError:
    sys.exit("Falta config.py: copia config_ejemplo.py como config.py y pon tu CARPETA_DATOS.")

from modulos import buscador, datos as D, audit_menu, notas, salida
from modulos.rutas import Rutas

RUTAS = Rutas(config.CARPETA_DATOS)
_DATOS = None


def datos():
    global _DATOS
    if _DATOS is None:
        print("Cargando copia rápida...")
        _DATOS = D.Datos(RUTAS)
    return _DATOS


def abrir(carpeta):
    print(f"\n✅ Respuesta lista en:\n   {carpeta}")
    if os.name == "nt":
        os.startfile(carpeta)


def mostrar_alertas(al):
    for n, t in al:
        print(f"   {'⚠️ ' if n == 'revisar' else 'ℹ️ '} {t}")


# ---------------------------------------------------------------- opciones
def op_actualizar():
    global _DATOS
    D.actualizar(RUTAS)
    _DATOS = None
    print("\n" + datos().info())


def op_cuenta():
    cta = input("Cuenta contrato: ").strip()
    if not cta:
        return
    f = buscador.ficha(datos(), cta, config)
    r = f["catastro"]
    if r:
        print(f"\n   {r['CUENTA_CONTRATO']} | {r['NOMBRE']} | {r['DIRECCION']} | {r['DESCRIPCION_TIPOPRODUCTOR']} | "
              f"{r['ESTADO']}/{r['ESTADO_COBRO']} | {r['CICLO']} | {r['TIPO_FACTURACION']}")
    for i, (_, x) in enumerate(f["facturas"].iterrows()):
        tipo = "Nota" if buscador.es_nota(x) else "Factura"
        print(f"   {tipo} {x['FACG_PERIODO']}: {x['FACG_NUMERO']}  total ${x['FACG_VALRTOTAL']:,.0f}")
        if i == 0:                                         # la más reciente, explicada
            print("\n".join(buscador.explicar_corto(x)))
    mostrar_alertas(f["alertas"])
    abrir(salida.ficha(RUTAS, datos(), f, config))


def op_direccion():
    texto = input("Dirección (ej. CL 153 73 31 TO 3 AP 1105): ").strip()
    if not texto:
        return
    res = buscador.buscar_direccion(datos(), texto)
    q = res["buscado"]
    print(f"\n   Buscado: {q['base']}  torre '{q['torre']}'  apto '{q['apto']}'")
    print(f"   {len(res['todas'])} unidades con esa dirección base; {len(res['exacta'])} coinciden exacto")
    if len(res["torres"]):
        print(res["torres"].to_string(index=False))
    if len(res["posibles"]):
        print(f"   {len(res['posibles'])} posible(s) misma unidad con otra dirección")
    abrir(salida.direccion(RUTAS, datos(), texto, res, config))


def op_nombre():
    texto = input("Nombre o conjunto (ej. BUENAVISTA LIVING): ").strip()
    if not texto:
        return
    res = buscador.buscar_nombre(datos(), texto)
    print(f"\n   {len(res)} cuentas")
    if len(res):
        print(res["TIPO_FACTURACION"].value_counts().to_string())
    abrir(salida.nombre(RUTAS, datos(), texto, res, config))


def _leer_lista(ruta):
    ruta = Path(ruta.strip().strip('"'))
    if ruta.suffix.lower() in (".csv", ".txt"):
        return {"lista": pd.read_csv(ruta, dtype=str, sep=None, engine="python")}, ruta
    xl = pd.ExcelFile(ruta)
    return {h: xl.parse(h, dtype=str) for h in xl.sheet_names}, ruta


def _detectar_columna(df, cat):
    nombres = [c for c in df.columns if re.search(r"CUENTA|IDU|CONTRATO|RADICAR|SUSCRIP", str(c), re.I)]
    candidatas = nombres + [c for c in df.columns if c not in nombres]
    mejor, puntaje = None, 0
    for c in candidatas:
        v = df[c].dropna().astype(str).map(buscador.limpiar_cuenta).head(300)
        if v.empty:
            continue
        p = v.isin(cat).mean()
        if p > puntaje:
            mejor, puntaje = c, p
    return (mejor, puntaje) if puntaje >= 0.3 else (None, 0)


def op_lote(ruta=None):
    ruta = ruta or input("Arrastra aquí el Excel con las cuentas (o direcciones) y pulsa Enter: ")
    if not ruta.strip():
        return
    hojas, ruta = _leer_lista(ruta)
    nombre_hoja = max(hojas, key=lambda h: len(hojas[h]))
    df = hojas[nombre_hoja].dropna(how="all")
    df = df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed") or df[c].notna().any()]]
    cat = set(datos().catastro["CUENTA_CONTRATO"])
    col, p = _detectar_columna(df, cat)
    col_dir = None
    if col:
        print(f"   Hoja '{nombre_hoja}', {len(df)} filas. Columna de cuentas: '{col}' ({p:.0%} existen en catastro)")
    else:
        dirs = [c for c in df.columns if re.search(r"DIRECC", str(c), re.I)]
        if not dirs:
            print("   No encontré una columna de cuentas ni de direcciones. Revisa el archivo.")
            return
        col_dir = dirs[0]
        print(f"   No hay cuentas; cruzo por la columna de dirección '{col_dir}'")
    per = datos().periodos
    periodo = input(f"Periodo para los txt de SISCOM [Enter = {per[-1] if per else 'actual'}]: ").strip() or None
    print("   Cruzando...")
    tabla = buscador.cruzar_lote(datos(), df, col, col_dir, config)
    carpeta, txt = salida.lote(RUTAS, datos(), tabla, ruta.stem, config, periodo)
    for nombre, n in txt:
        print(f"   {nombre}: {n} cuentas")
    abrir(carpeta)


def op_txt():
    print("Pega las cuentas (una por línea). Línea vacía para terminar:")
    cuentas = []
    while True:
        x = input().strip()
        if not x:
            break
        cuentas += re.findall(r"\d{5,10}", x)
    if not cuentas:
        return
    per = datos().periodos
    periodo = input(f"Periodo (AAMM) [Enter = {per[-1] if per else 'actual'}]: ").strip() or None
    carpeta = salida.carpeta_consulta(RUTAS, "Txt", f"{len(cuentas)} cuentas")
    for nombre, n in salida.escribir_txt(carpeta, datos(), cuentas, periodo):
        print(f"   {nombre}: {n} cuentas")
    abrir(carpeta)


def op_revision():
    print("   Revisando todo el catastro y el último plano...")
    carpeta, resumen = salida.revision(RUTAS, datos(), buscador.revision_general(datos()), config)
    print(resumen.to_string(index=False))
    abrir(carpeta)


OPCIONES = {"1": ("Actualizar datos (catastro y planos nuevos)", op_actualizar),
            "2": ("Buscar una cuenta", op_cuenta),
            "3": ("Buscar por dirección", op_direccion),
            "4": ("Buscar por nombre o conjunto", op_nombre),
            "5": ("Cruzar una lista (Excel que te mandan)", op_lote),
            "6": ("Solo generar txt para SISCOM (directa / conjunta)", op_txt),
            "7": ("Revisión general: rurales, desocupados, Sin Aporte, direcciones", op_revision),
            "8": ("REQUERIMIENTOS DE LA AUDITORÍA (oficio + correos)", lambda: audit_menu.menu(RUTAS, datos, config)),
            "9": ("NOTAS MANUALES: valores exactos para SISCOM (Tarifas o solicitudes del equipo)",
                  lambda: notas.menu(RUTAS, datos, config))}


def main():
    RUTAS.crear()
    if len(sys.argv) > 1:                                   # arrastrar un archivo sobre el .bat
        arch = sys.argv[1]
        if arch.lower().endswith((".msg", ".pdf")):         # correo o PDF = requerimiento de Auditoría externa
            audit_menu.nuevo(RUTAS, datos(), config, arch)
        else:                                               # Excel = cruce en lote
            op_lote(arch)
        return
    while True:
        print("\n" + "=" * 60 + "\n  BUSCADOR DE CUENTAS — Regional A")
        try:
            print("  " + datos().info())
        except FileNotFoundError:
            print("  (sin copia rápida todavía: usa la opción 1)")
        print("=" * 60)
        for k, (t, _) in OPCIONES.items():
            print(f"  {k}. {t}")
        print("  0. Salir")
        o = input("\nOpción: ").strip()
        if o == "0":
            break
        if o in OPCIONES:
            try:
                OPCIONES[o][1]()
            except FileNotFoundError as e:
                print(f"\n❌ {e}")
            except Exception as e:                           # que un error no cierre el menú
                print(f"\n❌ Error: {e}")


if __name__ == "__main__":
    main()

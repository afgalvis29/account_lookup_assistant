"""
Buscar conjuntos por NOMBRE PARECIDO en el catastro (solo lectura, corre en tu PC).

Toma los conjuntos que quedaron "Falta dirección" / "NO ENCONTRADO" en el Excel del análisis DE
(regional_a\\consultas\\Analisis facturacion DE*.xlsx, el más nuevo) y los busca en la copia rápida del catastro
(regional_a\\datos\\catastro\\_copia_rapida\\catastro.pkl):
  - sin tildes, mayúsculas, sin signos (ALCALÁ = ALCALA, VERONA. = VERONA, E-HOUSE = E HOUSE)
  - sin palabras de relleno (CONJUNTO, RESIDENCIAL, EDIFICIO, PH, APARTAMENTOS, EL, LA, DE...)
  - con errores de letra (BOSSCATTA ~ BOSCATTA) y palabras pegadas/separadas (BOSQUESABANA ~ BOSQUE SABANA)
Agrupa lo encontrado por dirección de predio y deja un Excel en regional_a\\consultas.
"""
import difflib
import math
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------- rutas
def _raiz():
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


RAIZ = _raiz()
CONSULTAS = RAIZ / "regional_a" / "consultas"
PKL = RAIZ / "regional_a" / "datos" / "catastro" / "_copia_rapida" / "catastro.pkl"

RELLENO = {"CONJUNTO", "CONJ", "CJ", "RESIDENCIAL", "RESIDENCIA", "EDIFICIO", "EDIF", "ED", "AGRUPACION",
           "AGRUP", "PH", "P", "H", "PROPIEDAD", "HORIZONTAL", "URBANIZACION", "URB", "APARTAMENTOS", "APTOS",
           "APARTAMENTO", "EL", "LA", "LOS", "LAS", "DE", "DEL", "Y", "E", "EN", "TORRE", "ETAPA", "MULTIFAMILIAR"}
SIMILITUD = 0.84          # qué tan parecida debe ser una palabra para contar como la misma (errores de letra)
MAX_GRUPOS = 6            # direcciones candidatas que se muestran por conjunto


def normalizar(t):
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().upper()
    t = re.sub(r"[^A-Z0-9 ]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def palabras_clave(nombre):
    return [w for w in normalizar(nombre).split() if w not in RELLENO]


# ---------------------------------------------------------------- insumo
def conjuntos_a_buscar():
    archivos = sorted([p for p in CONSULTAS.glob("Analisis facturacion DE*.xlsx") if not p.name.startswith("~$")],
                      key=lambda p: p.stat().st_mtime, reverse=True)
    if not archivos:
        sys.exit(f"No encuentro el Excel 'Analisis facturacion DE*.xlsx' en {CONSULTAS}")
    fuente = archivos[0]
    print(f"Insumo: {fuente.name}")
    nombres = []
    for hoja in pd.ExcelFile(fuente).sheet_names:
        if hoja.lower().startswith(("punto 1", "punto 3")):
            df = pd.read_excel(fuente, sheet_name=hoja, dtype=str).fillna("")
            if df.shape[1] < 2:
                continue
            col_n, col_d = df.columns[0], df.columns[1]
            m = df[col_d].str.upper().str.contains("FALTA DIRECCI|NO ENCONTRADO", regex=True)
            nombres += [n.strip() for n in df.loc[m, col_n] if n.strip()]
    vistos, unicos = set(), []
    for n in nombres:
        if normalizar(n) not in vistos:
            vistos.add(normalizar(n))
            unicos.append(n)
    return fuente, unicos


# ---------------------------------------------------------------- búsqueda
def main():
    if not PKL.exists():
        sys.exit(f"No encuentro la copia rápida del catastro:\n  {PKL}\nAbre una vez el buscador de cuentas para que la arme.")
    fuente, conjuntos = conjuntos_a_buscar()
    print(f"Conjuntos a buscar: {len(conjuntos)}")
    print("Leyendo catastro (copia rápida)...")
    cat = pd.read_pickle(PKL)
    cat["NOMBRE_N"] = cat["NOMBRE"].map(normalizar)
    cat["NOMBRE_SIN_ESP"] = cat["NOMBRE_N"].str.replace(" ", "", regex=False)
    for c in ("UH", "UNH", "UHD", "UNHD"):
        cat[c] = pd.to_numeric(cat[c], errors="coerce").fillna(0)
    cat["UNIDADES"] = cat[["UH", "UNH", "UHD", "UNHD"]].sum(axis=1)

    # índice palabra -> nombres únicos que la tienen
    nombres_u = cat["NOMBRE_N"].unique()
    pos_nombre = pd.Index(nombres_u)
    indice = defaultdict(set)
    for i, n in enumerate(nombres_u):
        for w in set(n.split()):
            indice[w].add(i)
    total = len(nombres_u)
    por_largo = defaultdict(list)
    for w in indice:
        por_largo[len(w)].append(w)

    def variantes(w):
        """La palabra y las parecidas del catastro (errores de letra). Números: solo exactos."""
        if w.isdigit() or len(w) <= 3:
            return [w] if w in indice else []
        cand = [x for L in range(len(w) - 2, len(w) + 3) for x in por_largo.get(L, []) if x[0] == w[0]]
        return difflib.get_close_matches(w, cand, n=8, cutoff=SIMILITUD) or []

    def peso(w):
        return math.log(total / (1 + len(indice.get(w, ()))))

    resumen, detalle = [], []
    for k, conj in enumerate(conjuntos, 1):
        print(f"  [{k}/{len(conjuntos)}] {conj}")
        claves = palabras_clave(conj) or normalizar(conj).split()
        pesos = {w: max(peso(w), 0.5) for w in claves}
        puntos = defaultdict(float)
        coincide = defaultdict(set)
        for w in claves:
            for v in variantes(w):
                for i in indice[v]:
                    if w not in coincide[i]:
                        puntos[i] += pesos[w]
                        coincide[i].add(w)
        # palabras pegadas o separadas: BOSQUESABANA / BOSQUE SABANA, E HOUSE / EHOUSE
        pegado = "".join(claves)
        if len(pegado) >= 5:
            hallados = cat.loc[cat["NOMBRE_SIN_ESP"].str.contains(pegado, regex=False), "NOMBRE_N"].unique()
            for i in pos_nombre.get_indexer(hallados):
                if i >= 0:
                    puntos[i] = max(puntos[i], sum(pesos.values()))
                    coincide[i] = set(claves)
        maximo = sum(pesos.values())
        buenos = {i: p / maximo for i, p in puntos.items() if p / maximo >= 0.5}
        if not buenos:
            resumen.append({"Conjunto": conj, "Palabras buscadas": " ".join(claves), "Resultado": "No aparece",
                            "Mejor dirección": "", "Nombre en catastro": "", "Cuentas": 0, "Unidades": 0,
                            "Directas": 0, "Conjuntas": 0, "Ingreso más reciente": "", "Coincidencia": "",
                            "Otras direcciones posibles": 0})
            continue
        nombres_ok = {nombres_u[i]: s for i, s in buenos.items()}
        sub = cat[cat["NOMBRE_N"].isin(nombres_ok)].copy()
        sub["SCORE"] = sub["NOMBRE_N"].map(nombres_ok)
        base = sub["DIR_BASE"].where(sub["DIR_BASE"].astype(str).str.strip() != "", sub["DIRECCION"])
        sub["DIR_GRUPO"] = base
        grupos = []
        for dir_g, g in sub.groupby("DIR_GRUPO"):
            tf = g["TIPO_FACTURACION"].str.upper()
            grupos.append({
                "Conjunto": conj, "Dirección de predio": dir_g,
                "Nombre en catastro": g["NOMBRE"].mode().iat[0],
                "Cuentas": len(g), "Unidades": int(g["UNIDADES"].sum()),
                "Directas": int((tf == "DIRECTA").sum()), "Conjuntas": int((tf == "CONJUNTA").sum()),
                "Activas S/S": int(((g["ESTADO"] == "S") & (g["ESTADO_COBRO"] == "S")).sum()),
                "Ingreso más antiguo": g["FECHA_INGRESO"].min(), "Ingreso más reciente": g["FECHA_INGRESO"].max(),
                "Coincidencia": round(float(g["SCORE"].max()), 2),
            })
        grupos.sort(key=lambda d: (-d["Coincidencia"], -d["Cuentas"]))
        detalle += grupos[:MAX_GRUPOS]
        m = grupos[0]
        nivel = "Alta" if m["Coincidencia"] >= 0.99 else ("Media" if m["Coincidencia"] >= 0.7 else "Baja")
        resumen.append({"Conjunto": conj, "Palabras buscadas": " ".join(claves),
                        "Resultado": f"Encontrado ({nivel})", "Mejor dirección": m["Dirección de predio"],
                        "Nombre en catastro": m["Nombre en catastro"], "Cuentas": m["Cuentas"],
                        "Unidades": m["Unidades"], "Directas": m["Directas"], "Conjuntas": m["Conjuntas"],
                        "Ingreso más reciente": m["Ingreso más reciente"], "Coincidencia": m["Coincidencia"],
                        "Otras direcciones posibles": len(grupos) - 1})

    salida = CONSULTAS / f"Conjuntos por nombre parecido {datetime.now():%Y-%m-%d_%H%M}.xlsx"
    notas = pd.DataFrame({"Cómo leerlo": [
        f"Insumo: {fuente.name}. Catastro: copia rápida del buscador ({PKL.name}).",
        "Se quitan tildes, signos y palabras de relleno (CONJUNTO, RESIDENCIAL, EDIFICIO, PH, EL, LA, DE...).",
        "Se aceptan errores de letra (palabras ~84 % iguales) y palabras pegadas/separadas.",
        "Coincidencia 1 = están todas las palabras del nombre. Menos de 1 = solo algunas (las raras pesan más).",
        "Alta = todas las palabras; Media = la mayoría; Baja = revisar a mano. 'Detalle' trae hasta 6 direcciones por conjunto.",
        "Revisa siempre que la dirección tenga sentido (un nombre corto como WELL o LUAR puede salir en otros predios).",
    ]})
    with pd.ExcelWriter(salida) as xw:
        pd.DataFrame(resumen).to_excel(xw, sheet_name="Resumen", index=False)
        pd.DataFrame(detalle).to_excel(xw, sheet_name="Detalle", index=False)
        notas.to_excel(xw, sheet_name="Cómo leerlo", index=False)
    r = pd.DataFrame(resumen)
    print("\n" + "=" * 60)
    print(r["Resultado"].str.split(" ").str[0].value_counts().to_string())
    print(f"\nListo: {salida}")


if __name__ == "__main__":
    main()

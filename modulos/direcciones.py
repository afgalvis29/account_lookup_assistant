"""Normaliza direcciones para poder compararlas: 'Calle 153 # 73-31 Torre 3 Apto 1105' -> CL 153 73 31 | TO 3 | AP 1105."""
import re
import unicodedata

VIAS = {"CALLE": "CL", "CLL": "CL", "CL": "CL", "CARRERA": "KR", "CRA": "KR", "KRA": "KR", "CR": "KR", "KR": "KR",
        "AVENIDA CARRERA": "AK", "AK": "AK", "AVENIDA CALLE": "AC", "AC": "AC", "DIAGONAL": "DG", "DG": "DG",
        "TRANSVERSAL": "TV", "TV": "TV", "TR": "TV", "AVENIDA": "AV", "AV": "AV"}
UNIDADES = {"TORRE": "TO", "TO": "TO", "T": "TO", "APARTAMENTO": "AP", "APTO": "AP", "AP": "AP", "APT": "AP",
            "INTERIOR": "IN", "INT": "IN", "IN": "IN", "CASA": "CS", "CS": "CS", "CA": "CS", "LOCAL": "LC",
            "LC": "LC", "LOCL": "LC", "BLOQUE": "BQ", "BQ": "BQ", "MANZANA": "MZ", "MZ": "MZ", "OFICINA": "OF",
            "OF": "OF", "PISO": "PI", "PI": "PI", "ETAPA": "ET", "ET": "ET", "PARQUEADERO": "PQ", "PQ": "PQ",
            "BODEGA": "BG", "BG": "BG", "PF": "PF", "CC": "CC", "TT": "TT", "AD": "AD", "LT": "LT", "LOTE": "LT"}


def _limpio(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode().upper()
    t = re.sub(r"AVENIDA\s+CARRERA", "AK", t)
    t = re.sub(r"AVENIDA\s+CALLE", "AC", t)
    t = t.replace("°", " ").replace("º", " ")
    t = re.sub(r"[#\-,.;:]", " ", t)
    t = re.sub(r"\bN ?O\b", " ", t)                            # "NO 73", "N.º 73", "N O"
    t = re.sub(r"(\d)([A-Z])", r"\1 \2", t)                     # 55C -> 55 C
    t = re.sub(r"([A-Z])(\d)", r"\1 \2", t)                     # TO1 -> TO 1
    return re.sub(r"\s+", " ", t).strip()


def partes(texto):
    """Devuelve dict: base ('CL 153 73 31'), torre, apto, resto, clave (base compacta)."""
    tokens = _limpio(texto).split()
    if tokens and tokens[0] in VIAS:
        tokens[0] = VIAS[tokens[0]]
    base, unidades, i = [], {}, 0
    while i < len(tokens):
        tk = tokens[i]
        if i > 0 and tk in UNIDADES and (i + 1 < len(tokens)):
            break
        base.append(tk)
        i += 1
    while i < len(tokens):                                      # pares "TO 3", "AP 1105"
        clave = UNIDADES.get(tokens[i], tokens[i])
        valor = []
        i += 1
        while i < len(tokens) and tokens[i] not in UNIDADES:
            valor.append(tokens[i])
            i += 1
        unidades.setdefault(clave, " ".join(valor))
    to = (unidades.get("TO") or unidades.get("IN") or unidades.get("BQ") or unidades.get("MZ") or "").split()
    ap = (unidades.get("AP") or unidades.get("CS") or unidades.get("LC") or unidades.get("OF") or "").split()
    if len(to) >= 2 and not ap:                                  # "TO 1 306" -> torre 1, apto 306
        to, ap = to[:1], to[1:]
    b = " ".join(base)
    # letras pegadas al número: "55 C" -> "55C" y "BIS" junto
    b = re.sub(r"(\d) ([A-Z]{1,3})\b(?! ?\d{3})", r"\1\2", b)
    return {"base": b, "torre": "".join(to), "apto": "".join(ap), "clave": re.sub(r"[^A-Z0-9]", "", b)}


def incompleta(texto):
    """Una dirección urbana necesita vía + número + placa (3 grupos de números). 'CL 116 # 55C' tiene 2."""
    b = partes(texto)["base"]
    return len(re.findall(r"\d+", b)) < 3

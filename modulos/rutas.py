"""Dónde está cada cosa. Usa las carpetas que ya existen en OneDrive y crea solo las que falten.

Estructura (desde oct-2026):  <OneDrive>\regional_a\datos\catastro\actual · historico · _copia_rapida
                               <OneDrive>\regional_a\datos\planos\facturacion_auditoria
                               <OneDrive>\regional_a\consultas · facturas_pdf · auditoria
Si todavía está la estructura vieja (catastro\regional_a, Facturacion\regional_a\planos, Consultas\regional_a, Auditoría externa),
la usa: así la herramienta funciona antes y después de reorganizar las carpetas.
"""
from pathlib import Path


def elegir(*opciones):
    """La primera ruta que exista (nueva primero, vieja después). Si ninguna existe: la nueva."""
    for o in opciones:
        if Path(o).exists():
            return Path(o)
    return Path(opciones[0])


class Rutas:
    def __init__(self, base: Path, ciudad: str = "regional_a"):
        b = self.base = Path(base)
        datos = b / ciudad / "datos"
        self.catastro_actual = elegir(datos / "catastro" / "actual", b / "catastro" / ciudad / "actual")
        self.catastro_historico = elegir(datos / "catastro" / "historico", b / "catastro" / ciudad / "historico")
        self.rapida = elegir(datos / "catastro" / "_copia_rapida", b / "catastro" / "_copia_rapida" / ciudad)
        self.planos = elegir(datos / "planos" / "facturacion_auditoria", b / "Facturacion" / ciudad / "planos")
        self.facturas_pdf = elegir(b / ciudad / "facturas_pdf", b / "Facturacion" / ciudad / "facturas pdf")
        self.consultas = elegir(b / ciudad / "consultas", b / "Consultas" / ciudad)        # aquí salen las respuestas
        self.auditoria = elegir(b / ciudad / "auditoria", b / "Auditoría externa")    # requerimientos + Seguimiento

    def crear(self):
        for p in (self.catastro_actual, self.catastro_historico, self.planos, self.facturas_pdf,
                  self.consultas, self.rapida):
            p.mkdir(parents=True, exist_ok=True)

"""
config.py — Tu configuración. Solo cambia algo aquí si mueves las carpetas.
"""
from pathlib import Path

# --- Dónde está cada cosa (sirve con la estructura NUEVA de carpetas y con la VIEJA) ---------------
def _raiz_onedrive():
    """La carpeta OneDrive de la empresa: se busca hacia arriba desde esta herramienta (sirve en cualquier PC)."""
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


def elegir(*opciones):
    """La primera carpeta/archivo que exista (primero la ubicación nueva, luego la vieja). Si ninguna existe: la nueva."""
    for o in opciones:
        if Path(o).exists():
            return Path(o)
    return Path(opciones[0])


RAIZ = _raiz_onedrive()                       # ...\OneDrive - Empresa

# Carpeta raíz de tu OneDrive (la herramienta busca ahí regional_a\datos, regional_a\consultas, regional_a\auditoria)
CARPETA_DATOS = RAIZ

# Tu firma para el borrador del correo
FIRMA = "Analista\nProfesional Comercial Senior"

# Cuántos periodos de facturación muestra la ficha (los más recientes)
PERIODOS_EN_FICHA = 4

# Valor por unidad del ajuste de tarifa de julio 2026 (en la factura sale como "Cargo fijo x desocupado")
AJUSTE_JULIO_UNIDAD = 206.65

# Requerimientos de la Auditoría externa: a quién van los dos correos (Jefe aprueba, Radicación radica)
AUDITORÍA_CORREOS = {
    "jefe": "jefe@empresa.com",
    "radicacion": "radicacion@empresa.com",
    "recepcion": "recepcion@empresa.com",
    "juridica": "juridica@empresa.com",
    # Jurídica: van en "Para" del correo de aprobación junto con Jefe (desde 04-11-2026)
    "juridica": "contacto4@empresa.com; contacto@externo.com",
}

# Notas manuales (opción 9): código y nombre del concepto en SISCOM. Completa los ❓ la primera vez que los veas.
# TLU verificado en la nota de la cuenta 70000000 (10-11-2026). "RE" = residencial.
CONCEPTOS_NOTA_SISCOM = {
    "TLU": "6002 Ajuste TLU-RE",
    "TCS no aprovechable": "❓ (concepto 18)",
}

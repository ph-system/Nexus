"""Facturas simuladas por negocio (panel Facturas).

Cada negocio es un modulo con:
    NEGOCIO, TITULO
    fechas() -> ['YYYY-MM-DD', ...]          fotos simulables, mas reciente primero
    simular(fecha) -> dict                   {negocio, titulo, fecha, periodo, total, bloques, supuestos, ...}
    serie(fecha) -> [{fecha, total, <bloque>: monto}]   evolucion del mes hasta la fecha
    detalle(fecha) -> dict                   simular + detalle por operacion (Excel)

El permiso de cada negocio es el modulo 'factura-<negocio>' (SQL/019_facturas.sql).
Para sumar un negocio: crear su modulo aqui, registrarlo en NEGOCIOS y agregar su modulo en la base.
"""
from services.factura import sc_telefonia

NEGOCIOS = {
    sc_telefonia.NEGOCIO: sc_telefonia,
}


def modulo_permiso(negocio: str) -> str:
    return f"factura-{negocio}"

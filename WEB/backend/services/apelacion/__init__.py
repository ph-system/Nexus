"""Apelacion de facturas por negocio (panel Apelación de Facturas).

Cada negocio es un modulo con:
    NEGOCIO, TITULO
    periodos() -> [{periodo: 'YYYY-MM', archivo, filas, usuario, ts_carga}]   meses ya cargados
    cargar(periodo, nombre_archivo, contenido, usuario) -> dict              guarda la factura y la analiza
    analizar(periodo) -> dict                                                 resumen + casos a apelar
    excel(periodo) -> (BytesIO, nombre)                                       Excel de apelacion

El mes lo elige la usuaria al subir el archivo (el nombre del archivo no siempre lo trae).
El permiso de cada negocio es el modulo 'apelacion-<negocio>' (SQL/021_apelaciones.sql).
"""
from services.apelacion import itau_vv
from services.apelacion.comun import ArchivoInvalido  # noqa: F401  (lo usa el router)

NEGOCIOS = {
    itau_vv.NEGOCIO: itau_vv,
}


def modulo_permiso(negocio: str) -> str:
    return f"apelacion-{negocio}"

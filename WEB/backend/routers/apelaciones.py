"""Panel Apelación de Facturas: se sube la factura del banco de un mes y se arman los casos a apelar.

Cada negocio tiene su permiso 'apelacion-<negocio>' (hijo del panel 'apelaciones'). El mes lo elige la
usuaria al subir el archivo ('YYYY-MM'); el nombre del archivo no siempre lo trae.
"""
from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from fastapi.responses import StreamingResponse

from auth.dependencies import current_user
from excel_export import xlsx_response
from routers._errores import error_500
from services.apelacion import NEGOCIOS, ArchivoInvalido, modulo_permiso
from services.apelacion.comun import MAX_BYTES


router = APIRouter()


def _negocio(negocio: str, user: dict):
    modulo = NEGOCIOS.get(negocio)
    if modulo is None:
        raise HTTPException(status_code=404, detail=f"Negocio sin apelación: {negocio}")
    # Misma regla que auth.dependencies.require_module, con el modulo del negocio pedido.
    if modulo_permiso(negocio) not in user.get("access", []):
        raise HTTPException(status_code=403, detail=f"Sin permiso para módulo {modulo_permiso(negocio)}")
    return modulo


def _call(fn, *args):
    try:
        return fn(*args)
    except ArchivoInvalido as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc


@router.get("/{negocio}/periodos")
def periodos(negocio: str, user: dict = Depends(current_user)) -> dict:
    modulo = _negocio(negocio, user)
    return {"negocio": negocio, "titulo": modulo.TITULO, "periodos": _call(modulo.periodos)}


@router.post("/{negocio}/cargar")
def cargar(
    negocio: str,
    archivo: UploadFile = File(...),
    periodo: str = Form(...),
    user: dict = Depends(current_user),
) -> dict:
    modulo = _negocio(negocio, user)
    # Un byte de mas basta para saber que supera el limite, sin leer el archivo completo.
    contenido = archivo.file.read(MAX_BYTES + 1)
    return _call(modulo.cargar, periodo, archivo.filename or "", contenido, user.get("email") or "")


@router.get("/{negocio}/{periodo}/excel")
def excel(negocio: str, periodo: str, user: dict = Depends(current_user)) -> StreamingResponse:
    modulo = _negocio(negocio, user)
    contenido, nombre = _call(modulo.excel, periodo)
    return xlsx_response(contenido, nombre)


@router.get("/{negocio}/{periodo}")
def analisis(negocio: str, periodo: str, user: dict = Depends(current_user)) -> dict:
    modulo = _negocio(negocio, user)
    return _call(modulo.analizar, periodo)

"""Panel Carterizados: carga de los Excel de carterizado a sus tablas (ver services/carterizados_service.py).

Solo lo abren el super admin y los usuarios con el panel asignado (auth/permissions.py, SOLO_ASIGNADOS).

Formulario de previsualizar / cargar / rechazos:
- archivo: el Excel, o el texto pegado desde Excel (el panel lo envia como 'Pegado desde Excel.tsv').
- cartera: codigo; en previsualizar puede ir vacio (se reconoce por el nombre del archivo).
- mes: 'YYYY-MM', obligatorio: todas las filas se cargan en ese mes (el Excel no trae columna de mes).
- ejecutivos: JSON {nombre en el archivo: nombre elegido} con las elecciones manuales ("" = como viene).
- modo: 'reemplazar' (el mes completo, por defecto) o 'agregar' (suma al mes; solo pisa los clientes que vienen).
"""
import json

from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from fastapi.responses import StreamingResponse

from auth.dependencies import require_module
from excel_export import xlsx_response
from routers._errores import error_500
from services import carterizados_service as svc


MODULO = "carterizados-carga"

router = APIRouter(dependencies=[Depends(require_module(MODULO))])


def _call(fn, *args):
    try:
        return fn(*args)
    except svc.ArchivoInvalido as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc


def _leer(archivo: UploadFile) -> bytes:
    # Un byte de mas basta para saber que supera el limite, sin leer el archivo completo.
    return archivo.file.read(svc.MAX_BYTES + 1)


def _manual(ejecutivos: str) -> dict[str, str]:
    if not ejecutivos:
        return {}
    try:
        datos = json.loads(ejecutivos)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Elecciones de ejecutivos inválidas") from exc
    if not isinstance(datos, dict):
        raise HTTPException(status_code=400, detail="Elecciones de ejecutivos inválidas")
    return {str(k): str(v or "") for k, v in datos.items()}


@router.get("/carteras")
def carteras() -> list[dict]:
    return svc.listar_carteras()


@router.get("/resumen")
def resumen() -> list[dict]:
    return _call(svc.resumen_carteras)


@router.get("/{cartera}/plantilla")
def plantilla(cartera: str) -> StreamingResponse:
    nombre, contenido = _call(svc.plantilla, cartera)
    return xlsx_response(iter([contenido]), nombre)


@router.post("/previsualizar")
def previsualizar(
    archivo: UploadFile = File(...),
    cartera: str = Form(""),
    mes: str = Form(""),
    ejecutivos: str = Form(""),
    modo: str = Form("reemplazar"),
) -> dict:
    return _call(svc.previsualizar, cartera, archivo.filename or "", _leer(archivo), mes, _manual(ejecutivos), modo)


@router.post("/cargar")
def cargar(
    archivo: UploadFile = File(...),
    cartera: str = Form(...),
    mes: str = Form(""),
    ejecutivos: str = Form(""),
    modo: str = Form("reemplazar"),
    user: dict = Depends(require_module(MODULO)),
) -> dict:
    return _call(
        svc.cargar, cartera, archivo.filename or "", _leer(archivo), user.get("email") or "", mes, _manual(ejecutivos), modo
    )


@router.post("/rechazos")
def rechazos(
    archivo: UploadFile = File(...),
    cartera: str = Form(...),
    mes: str = Form(""),
    ejecutivos: str = Form(""),
) -> StreamingResponse:
    nombre, contenido = _call(svc.rechazos_excel, cartera, archivo.filename or "", _leer(archivo), mes, _manual(ejecutivos))
    return xlsx_response(iter([contenido]), nombre)

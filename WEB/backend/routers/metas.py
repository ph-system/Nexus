"""Panel de Metas: ingreso de las metas mensuales por negocio (ver services/metas_service.py).

Solo lo abren el super admin y los usuarios con el panel asignado (auth/permissions.py, SOLO_ASIGNADOS).
"""
from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel

from auth.dependencies import require_module
from routers._errores import error_500
from services import metas_service as svc


MODULO = "metas-ingreso"

router = APIRouter(dependencies=[Depends(require_module(MODULO))])


class GuardarMetasRequest(BaseModel):
    version: str
    # {seccion: [{columna: texto ingresado}]}
    secciones: dict[str, list[dict[str, str | None]]]
    confirmar: bool = False


def _call(fn, *args):
    try:
        return fn(*args)
    except svc.MetasInvalidas as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except svc.MetasCambiaron as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc


@router.get("/estado/{periodo}")
def estado(periodo: str) -> list[dict]:
    return _call(svc.listar_estado, periodo)


@router.get("/{negocio}/{periodo}")
def obtener(negocio: str, periodo: str) -> dict:
    return _call(svc.obtener, negocio, periodo)


@router.put("/{negocio}/{periodo}")
def guardar(negocio: str, periodo: str, payload: GuardarMetasRequest, user: dict = Depends(require_module(MODULO))) -> dict:
    return _call(svc.guardar, negocio, periodo, payload.version, payload.secciones, payload.confirmar, int(user["id"]))

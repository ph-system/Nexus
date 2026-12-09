"""Panel Facturas: factura simulada de cada negocio, a la fecha de cada foto del bench.

Cada negocio tiene su permiso 'factura-<negocio>' (hijo del panel 'facturas'). El Excel con el
detalle por operacion es solo para super admin.
"""
from datetime import datetime

from fastapi import APIRouter, Depends, HTTPException, Query

from auth.dependencies import current_user, require_roles
from excel_export import workbook_response
from routers._errores import error_500
from services.factura import NEGOCIOS, modulo_permiso


router = APIRouter()


def _negocio(negocio: str, user: dict):
    modulo = NEGOCIOS.get(negocio)
    if modulo is None:
        raise HTTPException(status_code=404, detail=f"Negocio sin factura: {negocio}")
    # Misma regla que auth.dependencies.require_module, con el modulo del negocio pedido.
    if modulo_permiso(negocio) not in user.get("access", []):
        raise HTTPException(status_code=403, detail=f"Sin permiso para módulo {modulo_permiso(negocio)}")
    return modulo


@router.get("/{negocio}/fechas")
def fechas(negocio: str, user: dict = Depends(current_user)) -> dict:
    modulo = _negocio(negocio, user)
    try:
        return {"negocio": negocio, "titulo": modulo.TITULO, "fechas": modulo.fechas()}
    except Exception as exc:
        raise error_500(exc) from exc


@router.get("/{negocio}/serie")
def serie(negocio: str, fecha: str | None = Query(default=None), user: dict = Depends(current_user)) -> dict:
    modulo = _negocio(negocio, user)
    try:
        return {"negocio": negocio, "serie": modulo.serie(fecha)}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc


@router.get("/{negocio}/export")
def export(
    negocio: str,
    fecha: str | None = Query(default=None),
    user: dict = Depends(require_roles("super_admin")),
):
    modulo = _negocio(negocio, user)
    try:
        datos = modulo.detalle(fecha)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc

    resumen = [{"Bloque": b["label"], "Casos": b["casos"], "Monto": b["monto"]} for b in datos["bloques"]]
    resumen.append({"Bloque": "Total", "Casos": None, "Monto": datos["total"]})
    hojas = [{
        "title": "Resumen",
        "headers": ["Bloque", "Casos", "Monto"],
        "rows": resumen,
        "widths": [22, 10, 14],
        "number_formats": {"Monto": "#,##0", "Casos": "#,##0"},
    }]
    if datos.get("vigente"):
        hojas.append({
            "title": "Vigente por ciclo",
            "headers": ["Ciclo", "Estado", "Casos", "Casos alto", "Deuda inicial", "Monto", "Tasa", "Meta", "% Cumpl", "Nivel", "Comision"],
            "rows": [{
                "Ciclo": v["ciclo"], "Estado": v["estado"], "Casos": v["casos"], "Casos alto": v["casos_alto"],
                "Deuda inicial": v["deuda_ini"], "Monto": v["monto"], "Tasa": v["tasa"], "Meta": v["meta"],
                "% Cumpl": v["cumplimiento"], "Nivel": v["nivel"], "Comision": v["comision"],
            } for v in datos["vigente"]],
            "number_formats": {
                "Deuda inicial": "#,##0", "Monto": "#,##0", "Comision": "#,##0",
                "Tasa": "0.00%", "Meta": "0.00%", "% Cumpl": "0.00%",
            },
        })
    formatos = {k: "#,##0" for k in (
        "Deuda_Ini", "Deuda_Act", "Contenido", "Normalizado", "Recupero", "Base", "Comision", "Monto")}
    for clave, titulo in (("vigente", "Vigente"), ("anticipa", "Anticipa"), ("castigo", "Castigo"), ("negocios", "Negocios")):
        filas = datos["detalle"].get(clave) or []
        if filas:
            hojas.append({"title": titulo, "headers": list(filas[0]), "rows": filas, "number_formats": formatos})
    hojas.append({
        "title": "Supuestos",
        "headers": ["Tema", "Detalle"],
        "rows": [{"Tema": s["tema"], "Detalle": s["detalle"]} for s in datos["supuestos"]],
        "widths": [22, 120],
    })
    sello = datetime.now().strftime("%Y%m%d_%H%M")
    return workbook_response(hojas, f"factura_{negocio}_{datos['fecha']}_{sello}.xlsx")


@router.get("/{negocio}")
def factura(negocio: str, fecha: str | None = Query(default=None), user: dict = Depends(current_user)) -> dict:
    modulo = _negocio(negocio, user)
    try:
        return modulo.simular(fecha)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise error_500(exc) from exc

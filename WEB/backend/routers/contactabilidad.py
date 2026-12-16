import logging

from fastapi import APIRouter, Depends, HTTPException, Query
from fastapi.responses import Response, StreamingResponse

import contactabilidad_foto
from auth.dependencies import require_module, require_roles
from excel_export import excel_response
from services import reporte_pdf
from services.contactabilidad_itau_vencida_service import (
    PeriodoSinContencion,
    _parse_period,
    get_detalle,
    get_detalle_export_rows,
    get_dashboard,
    get_evolucion,
    get_estado_contacto,
    get_filter_values,
    get_resumen,
    get_tubo,
)


router = APIRouter(dependencies=[Depends(require_module("contactabilidad"))])
logger = logging.getLogger(__name__)


def _sin_contencion(exc: PeriodoSinContencion) -> HTTPException:
    """404 con el mensaje del negocio: nunca se cae a la carga de otro período."""
    return HTTPException(status_code=404, detail=str(exc))


def _filters(
    periodo: str | None,
    segmento: list[str] | None,
    canal: list[str] | None,
    fase_cliente: list[str] | None,
    glosa_tipo_cartera: list[str] | None,
    producto: list[str] | None,
    tipo_campana: list[str] | None,
    detalle_marca: list[str] | None,
    estado_contencion: list[str] | None,
    estado_contacto: list[str] | None,
    medible: list[str] | None = None,
) -> dict:
    return {"periodo": periodo, "segmento": segmento, "canal": canal, "fase_cliente": fase_cliente, "glosa_tipo_cartera": glosa_tipo_cartera, "producto": producto, "tipo_campana": tipo_campana, "detalle_marca": detalle_marca, "estado_contencion": estado_contencion, "estado_contacto": estado_contacto, "medible": medible}


@router.get("/itau-vencida/filtros")
def filtros(periodo: str | None = Query(default=None)) -> dict:
    try:
        return get_filter_values({"periodo": periodo})
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail="No fue posible cargar los filtros") from exc


@router.get("/itau-vencida/resumen")
def resumen(
    periodo: str | None = None, segmento: list[str] | None = Query(default=None), canal: list[str] | None = Query(default=None), fase_cliente: list[str] | None = Query(default=None), glosa_tipo_cartera: list[str] | None = Query(default=None), producto: list[str] | None = Query(default=None), tipo_campana: list[str] | None = Query(default=None), detalle_marca: list[str] | None = Query(default=None), estado_contencion: list[str] | None = Query(default=None), estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None),
) -> dict:
    try:
        return get_resumen(_filters(periodo, segmento, canal, fase_cliente, glosa_tipo_cartera, producto, tipo_campana, detalle_marca, estado_contencion, estado_contacto, medible))
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail="No fue posible cargar el resumen") from exc


@router.get("/itau-vencida/dashboard")
def dashboard(
    periodo: str | None = None,
    segmento: list[str] | None = Query(default=None),
    canal: list[str] | None = Query(default=None),
    fase_cliente: list[str] | None = Query(default=None),
    glosa_tipo_cartera: list[str] | None = Query(default=None),
    producto: list[str] | None = Query(default=None),
    tipo_campana: list[str] | None = Query(default=None),
    detalle_marca: list[str] | None = Query(default=None),
    estado_contencion: list[str] | None = Query(default=None),
    estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None),
    search: str | None = None,
    page: int = Query(default=1, ge=1),
    page_size: int = Query(default=100, ge=1, le=500),
    sort_by: str = "rut",
    sort_direction: str = "asc",
) -> dict:
    try:
        filters = _filters(
            periodo,
            segmento,
            canal,
            fase_cliente,
            glosa_tipo_cartera,
            producto,
            tipo_campana,
            detalle_marca,
            estado_contencion,
            estado_contacto,
            medible,
        )
        filters.update({
            "search": search,
            "page": page,
            "page_size": page_size,
            "sort_by": sort_by,
            "sort_direction": sort_direction,
        })
        return get_dashboard(filters)
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        logger.exception("Error en dashboard de Contactabilidad Itaú Vencida")
        raise HTTPException(status_code=500, detail="No fue posible cargar el dashboard de contactabilidad") from exc


def _data_endpoint(fn):
    def endpoint(
        periodo: str | None = None, segmento: list[str] | None = Query(default=None), canal: list[str] | None = Query(default=None), fase_cliente: list[str] | None = Query(default=None), glosa_tipo_cartera: list[str] | None = Query(default=None), producto: list[str] | None = Query(default=None), tipo_campana: list[str] | None = Query(default=None), detalle_marca: list[str] | None = Query(default=None), estado_contencion: list[str] | None = Query(default=None), estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None),
    ) -> dict:
        try:
            return fn(_filters(periodo, segmento, canal, fase_cliente, glosa_tipo_cartera, producto, tipo_campana, detalle_marca, estado_contencion, estado_contacto, medible))
        except PeriodoSinContencion as exc:
            raise _sin_contencion(exc) from exc
        except Exception as exc:
            raise HTTPException(status_code=500, detail="No fue posible cargar la información") from exc
    return endpoint


router.add_api_route("/itau-vencida/estado-contacto", _data_endpoint(get_estado_contacto), methods=["GET"])
router.add_api_route("/itau-vencida/tubo", _data_endpoint(get_tubo), methods=["GET"])
router.add_api_route("/itau-vencida/evolucion", _data_endpoint(get_evolucion), methods=["GET"])


@router.get("/itau-vencida/detalle")
def detalle(
    periodo: str | None = None, segmento: list[str] | None = Query(default=None), canal: list[str] | None = Query(default=None), fase_cliente: list[str] | None = Query(default=None), glosa_tipo_cartera: list[str] | None = Query(default=None), producto: list[str] | None = Query(default=None), tipo_campana: list[str] | None = Query(default=None), detalle_marca: list[str] | None = Query(default=None), estado_contencion: list[str] | None = Query(default=None), estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None), search: str | None = None, page: int = Query(default=1, ge=1), page_size: int = Query(default=100, ge=1, le=500), sort_by: str = "rut", sort_direction: str = "asc",
) -> dict:
    try:
        filters = _filters(periodo, segmento, canal, fase_cliente, glosa_tipo_cartera, producto, tipo_campana, detalle_marca, estado_contencion, estado_contacto, medible)
        filters.update({"search": search, "page": page, "page_size": page_size, "sort_by": sort_by, "sort_direction": sort_direction})
        return get_detalle(filters)
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        logger.exception("Error en detalle de Contactabilidad Itaú Vencida")
        raise HTTPException(status_code=500, detail="No fue posible cargar el detalle") from exc


@router.get("/itau-vencida/detalle/export")
def detalle_export(
    periodo: str | None = None, segmento: list[str] | None = Query(default=None), canal: list[str] | None = Query(default=None), fase_cliente: list[str] | None = Query(default=None), glosa_tipo_cartera: list[str] | None = Query(default=None), producto: list[str] | None = Query(default=None), tipo_campana: list[str] | None = Query(default=None), detalle_marca: list[str] | None = Query(default=None), estado_contencion: list[str] | None = Query(default=None), estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None), search: str | None = None,
) -> StreamingResponse:
    try:
        filters = _filters(periodo, segmento, canal, fase_cliente, glosa_tipo_cartera, producto, tipo_campana, detalle_marca, estado_contencion, estado_contacto, medible)
        filters.update({"search": search})
        period, process_date, headers, rows = get_detalle_export_rows(filters)
        return excel_response(
            headers,
            rows,
            "Detalle",
            f"contactabilidad_itau_vencida_{period}_contencion_{process_date}.xlsx",
        )
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        logger.exception("Error al exportar el detalle de Contactabilidad Itaú Vencida")
        raise HTTPException(status_code=500, detail="No fue posible exportar el detalle") from exc


@router.post(
    "/itau-vencida/recalcular", status_code=202, dependencies=[Depends(require_roles("super_admin"))]
)
def recalcular(periodo: str | None = Query(default=None)) -> dict:
    """Solo super admin: rehace la foto del periodo (por ejemplo, para tomar una carga nueva del CRM).
    Mientras se arma se sigue viendo la anterior; al terminar, las paginas abiertas se recargan."""
    try:
        period = _parse_period(periodo)
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    contactabilidad_foto.recalcular_en_segundo_plano(period)
    return {"periodo": period, "estado": contactabilidad_foto.estado(period)}


# Nombre de cada filtro en el informe PDF (mismo orden que la pagina).
FILTROS_PDF = (
    ("Segmento", "segmento"), ("Canal", "canal"), ("Fase cliente", "fase_cliente"), ("Producto", "glosa_tipo_cartera"),
    ("Tipo campaña", "tipo_campana"), ("Detalle marca", "detalle_marca"),
    ("Estado contención", "estado_contencion"), ("Medible", "medible"), ("Estado contacto", "estado_contacto"),
)


@router.get("/itau-vencida/pdf")
def informe_pdf(
    periodo: str | None = None, segmento: list[str] | None = Query(default=None), canal: list[str] | None = Query(default=None), fase_cliente: list[str] | None = Query(default=None), glosa_tipo_cartera: list[str] | None = Query(default=None), producto: list[str] | None = Query(default=None), tipo_campana: list[str] | None = Query(default=None), detalle_marca: list[str] | None = Query(default=None), estado_contencion: list[str] | None = Query(default=None), estado_contacto: list[str] | None = Query(default=None), medible: list[str] | None = Query(default=None),
) -> Response:
    """Informe PDF del dashboard con los mismos filtros (resumen, tubo y evolucion diaria)."""
    try:
        filters = _filters(periodo, segmento, canal, fase_cliente, glosa_tipo_cartera, producto, tipo_campana, detalle_marca, estado_contencion, estado_contacto, medible)
        filters.update({"page": 1, "page_size": 1})
        data = get_dashboard(filters)
        texto = " · ".join(f"{etiqueta}: {', '.join(filters[clave])}" for etiqueta, clave in FILTROS_PDF if filters.get(clave)) or "Sin filtros"
        contenido = reporte_pdf.contactabilidad_pdf(data, texto)
    except PeriodoSinContencion as exc:
        raise _sin_contencion(exc) from exc
    except Exception as exc:
        logger.exception("Error al generar el PDF de Contactabilidad Itaú Vencida")
        raise HTTPException(status_code=500, detail="No fue posible generar el PDF") from exc
    nombre = f"Contactabilidad_Itau_Vencida_{data.get('periodo') or ''}"
    return Response(contenido, media_type="application/pdf", headers={"Content-Disposition": f'attachment; filename="{nombre}.pdf"'})

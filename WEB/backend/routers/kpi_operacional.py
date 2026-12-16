import re
import unicodedata

from fastapi import APIRouter, Depends, Query
from fastapi.responses import Response

import kpi_foto
from auth.dependencies import current_user, require_module, require_roles
from auth.negocios_kpi import acotar_lista, filtrar_opciones, negocios_permitidos
from services import reporte_pdf
from services.kpi_operacional_service import SEGMENTACION
from routers._errores import error_500


router = APIRouter(dependencies=[Depends(require_module("kpi-operacional"))])


def _filters(mandante, cartera, tramo, producto, zona, canal=None, medible=None) -> dict:
    return {"mandante": mandante, "cartera": cartera, "tramo": tramo, "producto": producto, "zona": zona, "canal": canal,
            "medible": medible}


def _mandantes_del_usuario(user: dict, mandante: list[str] | None) -> list[str] | None:
    """Supervisores: solo los mandantes de su productividad; sin eleccion = todos los suyos (auth/negocios_kpi.py)."""
    return acotar_lista(user, "operacional", mandante, list(SEGMENTACION))


@router.get("/filtros")
def filtros(
    mandante: list[str] | None = Query(default=None),
    cartera: list[str] | None = Query(default=None),
    tramo: list[str] | None = Query(default=None),
    producto: list[str] | None = Query(default=None),
    user: dict = Depends(current_user),
) -> dict:
    permitidos = negocios_permitidos(user, "operacional")
    if permitidos is not None and not permitidos:
        return {"mandantes": [], "labels": {}, "visibles": {}, "sin_negocio": True}
    mandante = _mandantes_del_usuario(user, mandante)
    try:
        # Desde la foto del dia (kpi_foto.py): no se recalcula con cada carga.
        data = kpi_foto.get_filter_values(_filters(mandante, cartera, tramo, producto, None))
    except Exception as exc:
        raise error_500(exc) from exc
    data["mandantes"] = filtrar_opciones(data["mandantes"], permitidos, clave="valor")
    data["sin_negocio"] = False
    return data


@router.get("/dashboard")
def dashboard(
    mandante: list[str] | None = Query(default=None),
    cartera: list[str] | None = Query(default=None),
    tramo: list[str] | None = Query(default=None),
    producto: list[str] | None = Query(default=None),
    zona: list[str] | None = Query(default=None),
    canal: list[str] | None = Query(default=None),
    medible: list[str] | None = Query(default=None),
    user: dict = Depends(current_user),
) -> dict:
    """Mes en curso (a la fecha de la foto del dia) vs los 3 meses anteriores al mismo dia habil restante y a su
    cierre. Se sirve desde la foto del dia (kpi_foto.py)."""
    mandante = _mandantes_del_usuario(user, mandante)
    try:
        return kpi_foto.get_dashboard(_filters(mandante, cartera, tramo, producto, zona, canal, medible))
    except Exception as exc:
        raise error_500(exc) from exc


def _alcance(filters: dict, labels: dict) -> str:
    """Filtros aplicados en palabras, para el informe PDF."""
    partes = [", ".join(filters.get("mandante") or []) or "Todos los mandantes"]
    for campo, defecto in (("cartera", "Cartera"), ("producto", "Producto"), ("tramo", "Tramo"), ("zona", "Zona"),
                           ("canal", "Canal"), ("medible", "Medible")):
        valores = filters.get(campo) or []
        if valores:
            partes.append(f"{labels.get(campo, defecto)}: {', '.join(valores)}")
    return " · ".join(partes)


def _nombre_archivo(*partes: str) -> str:
    texto = unicodedata.normalize("NFKD", " ".join(p for p in partes if p)).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9-]+", "_", texto).strip("_")


@router.get("/pdf")
def pdf(
    mandante: list[str] | None = Query(default=None),
    cartera: list[str] | None = Query(default=None),
    tramo: list[str] | None = Query(default=None),
    producto: list[str] | None = Query(default=None),
    zona: list[str] | None = Query(default=None),
    canal: list[str] | None = Query(default=None),
    medible: list[str] | None = Query(default=None),
    user: dict = Depends(current_user),
) -> Response:
    """Informe PDF del dashboard con los mismos filtros (desde la foto del dia)."""
    eleccion = mandante
    mandante = _mandantes_del_usuario(user, mandante)
    try:
        filtros = _filters(mandante, cartera, tramo, producto, zona, canal, medible)
        data = kpi_foto.get_dashboard(filtros)
        labels = kpi_foto.get_filter_values(_filters(mandante, cartera, tramo, producto, None)).get("labels", {})
        alcance = _alcance(filtros, labels)
        contenido = reporte_pdf.kpi_operacional_pdf(data, alcance, labels.get("tramo", "Tramo"))
    except Exception as exc:
        raise error_500(exc) from exc
    nombre = _nombre_archivo("KPI_Operacional", ", ".join(eleccion or []) or "Todos", (data.get("hoy") or ""))
    return Response(contenido, media_type="application/pdf", headers={"Content-Disposition": f'attachment; filename="{nombre}.pdf"'})


@router.get("/foto")
def foto() -> dict:
    """Hora de la foto del dia y si se esta recalculando."""
    return kpi_foto.estado()


@router.post("/recalcular", status_code=202, dependencies=[Depends(require_roles("super_admin"))])
def recalcular() -> dict:
    """Solo super admin: vuelve a armar la foto del dia ahora. Mientras tanto se sigue viendo la anterior."""
    kpi_foto.recalcular_en_segundo_plano("super admin")
    return kpi_foto.estado()

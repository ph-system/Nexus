"""Contactabilidad Itau Vencida.

Las consultas de la pagina leen la foto de la contencion (contactabilidad_foto.py): tablas chicas con lo que no
depende de los filtros (gestiones del CRM y promesas por RUT) ya calculado. Aqui solo se filtra y se agrega.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
from functools import lru_cache
import json
import logging
from time import monotonic
from typing import Any

import cache
import contactabilidad_foto as foto
from database import run_query, run_query_sets
from feriados_chile import dias_habiles_al_cierre
from services.itau_vencida_service import condicion_medible


logger = logging.getLogger(__name__)


TABLES = {
    "contencion": "contencion_itau_vencida",
    "crm": "tmp_GEST_CRM",
    "promesas": "tmp_FECHA_COMPROMISO_CRM",
}
DEFAULT_GESTOR = "PHOENIX"
CRM_CARTERA = 523
SORT_COLUMNS = {
    "rut": "rut",
    "operacion": "operacion",
    "gestor": "gestor",
    "segmento": "segmento",
    "cantidad_gestiones": "cantidad_gestiones",
    "ultima_gestion": "ultima_gestion",
    "estado_contacto": "estado_contacto",
}
EXPORT_HEADERS = [
    "OP",
    "RUT",
    "DV",
    "NOMBRE",
    "GLOSA TIPO CARTERA",
    "PRODUCTO",
    "CANAL",
    "SEGMENTO",
    "DETALLE MARCA",
    "CAMPAÑA",
    "FECHA GESTION",
    "TIPO GESTION",
    "GESTION",
    "CONTENCION",
    "FECHA PROMESA",
    "PROMESA CUMPLIDA",
    "MEDIBLE",
]
EXPORT_MAX_ROWS = 200000
# Filtro de la pagina -> columna de dbo.ctb_iv_operacion.
FILTER_COLUMNS = {
    "segmento": "segmento",
    "canal": "canal",
    "fase_cliente": "fase_cliente",
    "glosa_tipo_cartera": "glosa_tipo_cartera",
    "producto": "producto",
    "tipo_campana": "tipo_campana",
    "detalle_marca": "detalle_marca",
}
FILTER_KEYS = (*FILTER_COLUMNS, "estado_contencion", "medible", "estado_contacto")
FOTO_OPERACION = "[dbo].[ctb_iv_operacion]"
FOTO_CLIENTE = "[dbo].[ctb_iv_cliente]"
FOTO_DIA = "[dbo].[ctb_iv_cliente_dia]"


@cache.al_limpiar
def _olvidar_columnas() -> None:
    """Al cambiar los datos (cache.clear) se olvidan las columnas leidas."""
    _columns.cache_clear()


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _clean_list(value: Any) -> list[str]:
    if value is None:
        return []
    values = value if isinstance(value, (list, tuple)) else [value]
    return [_text(item) for item in values if _text(item)]


def _safe_div(num: float, den: float) -> float:
    return 0.0 if not den else num / den


class PeriodoSinContencion(Exception):
    """El período pedido no tiene ninguna carga de contención."""


def _periodos_disponibles() -> list[str]:
    """Períodos YYYY-MM con al menos una carga de contención, del más reciente al más antiguo."""

    def cargar() -> list[str]:
        rows = run_query(
            "SELECT DISTINCT CONVERT(char(7), fecha, 126) AS periodo "
            "FROM (SELECT DISTINCT [fecha_carga] AS fecha FROM [dbo].[contencion_itau_vencida] "
            "      WHERE [fecha_carga] IS NOT NULL) f "
            "ORDER BY periodo DESC"
        )
        return [_text(row.get("periodo")) for row in rows if _text(row.get("periodo"))]

    return list(cache.cached(("contactabilidad_itau_vencida", "periodos"), cargar))


def _parse_period(value: Any) -> str:
    """Normaliza la entrada a YYYY-MM. Sin valor, toma el período más reciente con contención."""
    raw = _text(value)
    if not raw:
        periodos = _periodos_disponibles()
        if not periodos:
            raise PeriodoSinContencion("No existe información de contención disponible.")
        return periodos[0]
    for fmt in ("%Y-%m", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw[: len(fmt) + 2], fmt).date().strftime("%Y-%m")
        except ValueError:
            continue
    raise ValueError(f"Período inválido: {value}")


def _period_bounds(period: str) -> tuple[date, date]:
    """Primer día del período y primer día del período siguiente (límite superior exclusivo)."""
    year, month = int(period[:4]), int(period[5:7])
    start = date(year, month, 1)
    end = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
    return start, end


def _foto(period: str) -> dict:
    """Foto al dia del período (la construye si falta o cambió la contención). Nunca cae a otro período."""
    control = foto.asegurar(period)
    if not control:
        raise PeriodoSinContencion(
            f"No existe información de contención para el período {period}."
        )
    return control


def _resolve_contencion_date(period: str) -> str:
    """Última FECHA_CARGA de contención dentro del período (la de su foto)."""
    return _foto(period)["fecha_carga"]


def _quote(identifier: str) -> str:
    return "[" + identifier.replace("]", "]]" ) + "]"


def _table(table_key: str) -> str:
    return "[dbo].[" + TABLES[table_key] + "]"


@lru_cache(maxsize=8)
def _columns(table_key: str) -> dict[str, str]:
    rows = run_query(
        """
        SELECT COLUMN_NAME
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_SCHEMA = ? AND TABLE_NAME = ?
        ORDER BY ORDINAL_POSITION
        """,
        ("dbo", TABLES[table_key]),
    )
    return {str(row["COLUMN_NAME"]).lower(): str(row["COLUMN_NAME"]) for row in rows}


def _resolve(table_key: str, *names: str, required: bool = True) -> str | None:
    columns = _columns(table_key)
    for name in names:
        if name.lower() in columns:
            return columns[name.lower()]
    if required:
        raise RuntimeError(f"No se encontró columna {names} en {TABLES[table_key]}")
    return None


def _value_expr(alias: str, column: str | None) -> str:
    return f"{alias}.{_quote(column)}" if column else "NULL"


def _in_filter(column_expr: str, values: list[str], params: list[Any]) -> str:
    if not values:
        return ""
    params.extend(values)
    marks = ",".join("?" for _ in values)
    return f" AND UPPER({column_expr}) IN ({marks})"


def _resolved() -> dict[str, str | None]:
    """Columnas de las tablas de origen (las usa contactabilidad_foto para construir la foto)."""
    return {
        "c_rut": _resolve("contencion", "RUT"),
        "c_operacion": _resolve("contencion", "OPER"),
        "c_fecha": _resolve("contencion", "fecha_carga", "FECHA_CARGA"),
        "c_segmento": _resolve("contencion", "SEGMENTO"),
        "c_canal": _resolve("contencion", "CANAL"),
        "c_gestor": _resolve("contencion", "GESTOR"),
        "c_fase": _resolve("contencion", "FASE_PROY_MAX"),
        "c_producto": _resolve("contencion", "PRODUCTO"),
        "c_glosa_tipo_cartera": _resolve("contencion", "GLOSA_TIPO_CARTERA", required=False),
        "c_campana": _resolve("contencion", "TIPO_CAMPANA"),
        "c_marca": _resolve("contencion", "DETALLE_MARCA"),
        "c_contencion": _resolve("contencion", "CONTENCION", "SALDO_CONT"),
        "c_nombre": _resolve("contencion", "NOMBRE", required=False),
        "c_dv": _resolve("contencion", "DV1", "DV", required=False),
        "g_rut": _resolve("crm", "RUT", "Rut", "Numero_Cliente", "Cliente"),
        "g_operacion": _resolve("crm", "OPER", "Operacion", "Numero_Cuenta", required=False),
        "g_fecha": _resolve("crm", "GestionFecha", "fecha_gestion", "FECHA_GESTION"),
        "g_accion": _resolve("crm", "AccionGestion", "ACCION_GESTION"),
        "g_contacto": _resolve("crm", "CONTACTOGESTION", "CONTACTO_GESTION"),
        "g_cartera": _resolve("crm", "cartera", "CARTERA"),
        "p_rut": _resolve("promesas", "RutCliente", "RUT", "Rut"),
        "p_fecha_gestion": _resolve("promesas", "FechaGestion", "fecha_gestion"),
        "p_fecha_compromiso": _resolve("promesas", "FechaCompromiso", required=False),
        "p_cartera": _resolve("promesas", "cartera", "CARTERA"),
    }


def _medible_expr(period: str, alias: str = "c") -> tuple[str, list[Any]]:
    """'SI'/'NO' por operacion de la contencion segun los medibles del mes (misma regla que la productividad)."""
    condicion, params = condicion_medible(period, alias)
    return f"CASE WHEN {condicion} THEN 'SI' ELSE 'NO' END", params


def _filtros_normalizados(filters: dict, *excluir: str) -> dict[str, list[str]]:
    """Solo los filtros de datos, limpios y ordenados: es la clave de la cache (sin paginación ni búsqueda)."""
    salida = {}
    for key in FILTER_KEYS:
        if key in excluir:
            continue
        values = sorted(set(_clean_list(filters.get(key))))
        if values:
            salida[key] = values
    return salida


def _filter_sql_and_params(filters: dict, period: str) -> tuple[str, list[Any]]:
    """WHERE sobre la foto de operaciones (alias o), empezando por el período."""
    params: list[Any] = [period]
    parts = [" WHERE o.[periodo] = ?"]
    for key, column in FILTER_COLUMNS.items():
        parts.append(_in_filter(f"o.{_quote(column)}", _clean_list(filters.get(key)), params))
    contencion_state = _clean_list(filters.get("estado_contencion"))
    if contencion_state:
        marks = ",".join("?" for _ in contencion_state)
        parts.append(f" AND CASE WHEN o.[contuvo] = 1 THEN 'SI' ELSE 'NO' END IN ({marks})")
        params.extend(contencion_state)
    medible = [v.upper() for v in _clean_list(filters.get("medible")) if v.upper() in ("SI", "NO")]
    if medible:
        parts.append(f" AND o.[medible] IN ({','.join('?' for _ in medible)})")
        params.extend(medible)
    return "".join(parts), params


def _clasificado_sql(filters: dict, period: str) -> tuple[str, list[Any]]:
    """Crea #universo_cliente (clientes que pasan los filtros) y #clasificado (con el estado de contacto)."""
    filter_sql, params = _filter_sql_and_params(filters, period)
    params.append(period)
    contact_filter = _clean_list(filters.get("estado_contacto"))
    contact_sql = ""
    if contact_filter:
        contact_sql = f" WHERE estado_contacto IN ({','.join('?' for _ in contact_filter)})"
        params.extend(contact_filter)
    sql = f"""
    SET NOCOUNT ON;

    SELECT o.[rut],
           MAX(o.[operacion]) AS operacion,
           MAX(CAST(o.[contuvo] AS int)) AS tiene_contencion
    INTO #universo_cliente
    FROM {FOTO_OPERACION} o
    {filter_sql}
    GROUP BY o.[rut];

    CREATE UNIQUE CLUSTERED INDEX IX_tmp_contactabilidad_cliente_rut
        ON #universo_cliente(rut);

    SELECT u.rut,
           u.operacion,
           '{DEFAULT_GESTOR}' AS gestor,
           ISNULL(cl.total_eventos, 0) AS total_eventos,
           ISNULL(cl.total_call_terreno, 0) AS total_call_terreno,
           ISNULL(cl.tiene_titular, 0) AS tiene_titular,
           ISNULL(cl.tiene_tercero, 0) AS tiene_tercero,
           ISNULL(cl.tiene_call_terreno, 0) AS tiene_call_terreno,
           ISNULL(cl.tiene_otra, 0) AS tiene_otra,
           ISNULL(cl.total_call, 0) AS total_call,
           ISNULL(cl.total_terreno, 0) AS total_terreno,
           ISNULL(cl.tiene_call, 0) AS tiene_call,
           ISNULL(cl.tiene_terreno, 0) AS tiene_terreno,
           cl.ultima_gestion,
           ISNULL(cl.tiene_promesa, 0) AS tiene_promesa,
           CASE WHEN cl.tiene_promesa = 1 AND u.tiene_contencion = 1
                THEN 1 ELSE 0 END AS promesa_cumplida,
           cl.ultima_gestion_promesa,
           cl.fecha_promesa,
           cl.mg_accion AS tipo_gestion,
           CASE WHEN u.tiene_contencion = 1 THEN 'SI' ELSE 'NO' END AS contuvo,
           ISNULL(cl.tiene_titular, 0) AS es_titular,
           CASE WHEN ISNULL(cl.tiene_titular, 0) = 0 AND cl.tiene_tercero = 1
                THEN 1 ELSE 0 END AS es_tercero,
           CASE WHEN cl.total_eventos > 0 AND cl.tiene_titular = 0 AND cl.tiene_tercero = 0
                THEN 1 ELSE 0 END AS es_sin_contacto,
           CASE WHEN ISNULL(cl.total_eventos, 0) = 0 THEN 1 ELSE 0 END AS es_sin_gestion,
           CASE
             WHEN cl.tiene_titular = 1 THEN 'Contacto Titular'
             WHEN cl.tiene_tercero = 1 THEN 'Contacto Tercero'
             WHEN cl.total_eventos > 0 THEN 'Sin Contacto'
             ELSE 'Sin Gestión'
           END AS estado_contacto,
           ISNULL(cl.total_eventos, 0) AS cantidad_gestiones
    INTO #clasificado_base
    FROM #universo_cliente u
    LEFT JOIN {FOTO_CLIENTE} cl ON cl.[periodo] = ? AND cl.[rut] = u.rut;

    SELECT *
    INTO #clasificado
    FROM #clasificado_base
    {contact_sql};

    CREATE UNIQUE CLUSTERED INDEX IX_tmp_contactabilidad_clasificado_rut
        ON #clasificado(rut);
    """
    return sql, params


def _indicadores(period: str, version: str, filtros: dict) -> dict:
    """Resumen, estado de contacto, tubo y evolución diaria del mes: no dependen de la página del detalle."""

    def calcular() -> dict:
        sql, params = _clasificado_sql(filtros, period)
        params.append(period)
        sql += f"""
    SELECT COUNT(*) AS total_clientes,
           -- Todas las gestiones del CRM (como el KPI Operacional); call y terreno van aparte.
           COALESCE(SUM(total_eventos), 0) AS total_gestiones,
           COALESCE(SUM(CASE WHEN total_eventos > 0 THEN 1 ELSE 0 END), 0) AS clientes_gestionados,
           COALESCE(SUM(es_titular), 0) AS contacto_titular,
           COALESCE(SUM(es_tercero), 0) AS contacto_tercero,
           COALESCE(SUM(es_sin_contacto), 0) AS sin_contacto,
           COALESCE(SUM(tiene_call_terreno), 0) AS clientes_call_terreno,
           COALESCE(SUM(es_sin_gestion), 0) AS sin_gestion,
           COALESCE(SUM(tiene_promesa), 0) AS casos_promesa,
           COALESCE(SUM(promesa_cumplida), 0) AS promesas_cumplidas,
           COALESCE(SUM(total_call), 0) AS gestiones_call,
           COALESCE(SUM(total_terreno), 0) AS gestiones_terreno,
           COALESCE(SUM(tiene_call), 0) AS clientes_call,
           COALESCE(SUM(tiene_terreno), 0) AS clientes_terreno
    INTO #resumen
    FROM #clasificado;

    SELECT total_clientes, total_gestiones, clientes_gestionados, contacto_titular,
           contacto_tercero, sin_contacto, clientes_call_terreno, sin_gestion,
           casos_promesa, promesas_cumplidas,
           gestiones_call, gestiones_terreno, clientes_call, clientes_terreno
    FROM #resumen;

    SELECT '{DEFAULT_GESTOR}' AS gestor, estado, clientes,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(clientes AS decimal(18,6)) / total_clientes END AS porcentaje
    FROM (
        SELECT 'Contacto Titular' AS estado, contacto_titular AS clientes, total_clientes FROM #resumen
        UNION ALL SELECT 'Contacto Tercero', contacto_tercero, total_clientes FROM #resumen
        UNION ALL SELECT 'Sin Contacto', sin_contacto, total_clientes FROM #resumen
        UNION ALL SELECT 'Sin Gestión', sin_gestion, total_clientes FROM #resumen
    ) estados;

    SELECT '{DEFAULT_GESTOR}' AS gestor,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(total_gestiones AS decimal(18,6)) / total_clientes END AS recurrencia,
           total_clientes AS casos_asignados,
           clientes_gestionados AS casos_con_gestion,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(clientes_gestionados AS decimal(18,6)) / total_clientes END AS porcentaje_gestionado,
           contacto_titular AS casos_contacto_titular,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(contacto_titular AS decimal(18,6)) / total_clientes END AS porcentaje_contacto_titular,
           contacto_tercero AS casos_contacto_tercero,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(contacto_tercero AS decimal(18,6)) / total_clientes END AS porcentaje_contacto_tercero,
           sin_contacto AS casos_sin_contacto,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(sin_contacto AS decimal(18,6)) / total_clientes END AS porcentaje_sin_contacto,
           casos_promesa,
           CASE WHEN total_clientes = 0 THEN 0 ELSE CAST(casos_promesa AS decimal(18,6)) / total_clientes END AS porcentaje_promesa,
           promesas_cumplidas,
           CASE WHEN casos_promesa = 0 THEN 0 ELSE CAST(promesas_cumplidas AS decimal(18,6)) / casos_promesa END AS porcentaje_promesa_cumplida
    FROM #resumen;

    -- Gestiones por día de los clientes del universo (sin el filtro de estado de contacto).
    SELECT CONVERT(char(10), d.[fecha], 126) AS fecha,
           SUM(d.[gestiones]) AS total_gestiones,
           SUM(d.[call_terreno]) AS clientes_gestionados,
           SUM(d.[titular]) AS contacto_titular
    FROM {FOTO_DIA} d
    INNER JOIN #universo_cliente u ON u.rut = d.[rut]
    WHERE d.[periodo] = ?
    GROUP BY d.[fecha]
    ORDER BY fecha;
    """
        started = monotonic()
        result_sets = run_query_sets(sql, tuple(params))
        logger.info(
            "Contactabilidad Itaú Vencida procesada: periodo=%s foto=%s tiempo=%.3fs",
            period, version, monotonic() - started,
        )
        return {
            "resumen": result_sets[0][0] if result_sets and result_sets[0] else {},
            "estado": result_sets[1] if len(result_sets) > 1 else [],
            "tubo": result_sets[2] if len(result_sets) > 2 else [],
            "evolucion": result_sets[3] if len(result_sets) > 3 else [],
        }

    key = ("contactabilidad_itau_vencida", "indicadores", period, version, json.dumps(filtros, sort_keys=True))
    return deepcopy(cache.cached(key, calcular))


def _paginacion(filters: dict) -> dict:
    sort = SORT_COLUMNS.get(_text(filters.get("sort_by")), "rut")
    return {
        "search": _text(filters.get("search")),
        "page": max(1, int(filters.get("page") or 1)),
        "page_size": min(500, max(1, int(filters.get("page_size") or 100))),
        "sort": sort,
        "direction": "DESC" if _text(filters.get("sort_direction")).upper() == "DESC" else "ASC",
    }


def _detalle_rows(period: str, version: str, filtros: dict, pag: dict) -> tuple[list[dict], int]:
    """Página del detalle por cliente."""

    def calcular() -> tuple[list[dict], int]:
        sql, params = _clasificado_sql(filtros, period)
        where = ""
        if pag["search"]:
            where = " WHERE CONVERT(nvarchar(255), [rut]) LIKE ? OR COALESCE([operacion], '') LIKE ?"
            params.extend([f"%{pag['search']}%", f"%{pag['search']}%"])
        params.extend([(pag["page"] - 1) * pag["page_size"], pag["page_size"]])
        order_by = f"[{pag['sort']}] {pag['direction']}" + (", [rut]" if pag["sort"] != "rut" else "")
        sql += f"""
    SELECT [rut], [operacion], [ultima_gestion], [tipo_gestion], [contuvo], [fecha_promesa],
           [gestor], [cantidad_gestiones], [estado_contacto],
           COUNT(*) OVER() AS total_rows
    FROM #clasificado
    {where}
    ORDER BY {order_by}
    OFFSET ? ROWS FETCH NEXT ? ROWS ONLY;
    """
        result_sets = run_query_sets(sql, tuple(params))
        rows = result_sets[-1] if result_sets else []
        total = int(rows[0].get("total_rows") or 0) if rows else 0
        for row in rows:
            row.pop("total_rows", None)
        return rows, total

    key = (
        "contactabilidad_itau_vencida", "detalle", period, version,
        json.dumps(filtros, sort_keys=True), json.dumps(pag, sort_keys=True),
    )
    return deepcopy(cache.cached(key, calcular))


def _summary_response(row: dict, period: str, process_date: str) -> dict:
    total = int(row.get("total_clientes") or 0)
    managed = int(row.get("clientes_gestionados") or 0)
    gestures = int(row.get("total_gestiones") or 0)
    titular = int(row.get("contacto_titular") or 0)
    tercero = int(row.get("contacto_tercero") or 0)
    sin_contacto = int(row.get("sin_contacto") or 0)
    sin_gestion = int(row.get("sin_gestion") or 0)
    promesas = int(row.get("casos_promesa") or 0)
    cumplidas = int(row.get("promesas_cumplidas") or 0)
    gestiones_call = int(row.get("gestiones_call") or 0)
    gestiones_terreno = int(row.get("gestiones_terreno") or 0)
    clientes_call = int(row.get("clientes_call") or 0)
    clientes_terreno = int(row.get("clientes_terreno") or 0)
    return {
        "periodo": period,
        "fecha_contencion": process_date,
        "fecha_proceso": process_date,
        "total_gestiones": gestures,
        "total_clientes": total,
        "clientes_gestionados": managed,
        "recurrencia": _safe_div(gestures, total),
        "porcentaje_gestionado": _safe_div(managed, total),
        "contacto_titular": titular,
        "porcentaje_contacto_titular": _safe_div(titular, total),
        "contacto_tercero": tercero,
        "porcentaje_contacto_tercero": _safe_div(tercero, total),
        "sin_contacto": sin_contacto,
        "porcentaje_sin_contacto": _safe_div(sin_contacto, total),
        "clientes_call_terreno": int(row.get("clientes_call_terreno") or 0),
        "sin_gestion": sin_gestion,
        "porcentaje_sin_gestion": _safe_div(sin_gestion, total),
        "casos_promesa": promesas,
        "porcentaje_promesa": _safe_div(promesas, total),
        "promesas_cumplidas": cumplidas,
        "porcentaje_promesa_cumplida": _safe_div(cumplidas, promesas),
        # Call (TELEFONICA) y Terreno por separado; total_gestiones son todas (discador, SMS, mail, etc. incluidos).
        "gestiones_call": gestiones_call,
        "gestiones_terreno": gestiones_terreno,
        "clientes_call": clientes_call,
        "clientes_terreno": clientes_terreno,
        "porcentaje_clientes_call": _safe_div(clientes_call, total),
        "porcentaje_clientes_terreno": _safe_div(clientes_terreno, total),
        "recurrencia_call": _safe_div(gestiones_call, total),
        "recurrencia_terreno": _safe_div(gestiones_terreno, total),
    }


def _dashboard_response(filters: dict, include_detail: bool = True, include_evolucion: bool = True) -> dict:
    period = _parse_period(filters.get("periodo") or filters.get("fecha_proceso"))
    control = _foto(period)
    process_date, version = control["fecha_carga"], control["construida_en"]
    filtros = _filtros_normalizados(filters)
    datos = _indicadores(period, version, filtros)

    summary = _summary_response(datos["resumen"], period, process_date)
    total = summary["total_clientes"]
    for row in datos["evolucion"]:
        managed = int(row.get("clientes_gestionados") or 0)
        row["porcentaje_gestionado"] = _safe_div(managed, total)
        row["porcentaje_contacto_titular"] = _safe_div(int(row.get("contacto_titular") or 0), managed)

    pag = _paginacion(filters)
    detail_rows, detail_total = _detalle_rows(period, version, filtros, pag) if include_detail else ([], 0)
    detalle = {
        "rows": detail_rows,
        "items": detail_rows,
        "page": pag["page"],
        "page_size": pag["page_size"],
        "total": detail_total,
        "periodo": period,
        "fecha_contencion": process_date,
        "fecha_proceso": process_date,
    }
    return {
        "periodo": period,
        "fecha_contencion": process_date,
        "resumen": summary,
        "estado": {"rows": datos["estado"], "total_clientes": total},
        "estado_contacto": {"rows": datos["estado"], "total_clientes": total},
        "tubo": {"rows": datos["tubo"]},
        "evolucion": get_evolucion_comparativa(filters) if include_evolucion else None,
        "detalle": detalle,
    }


def get_dashboard(filters: dict) -> dict:
    return _dashboard_response(filters, include_detail=True)


def get_resumen(filters: dict) -> dict:
    return _dashboard_response(filters, include_detail=False, include_evolucion=False)["resumen"]


def get_estado_contacto(filters: dict) -> dict:
    return _dashboard_response(filters, include_detail=False, include_evolucion=False)["estado"]


def get_tubo(filters: dict) -> dict:
    return _dashboard_response(filters, include_detail=False, include_evolucion=False)["tubo"]


def get_evolucion(filters: dict) -> dict:
    return get_evolucion_comparativa(filters)


def get_detalle(filters: dict) -> dict:
    return _dashboard_response(filters, include_detail=True, include_evolucion=False)["detalle"]


def _previous_period(period: str) -> str:
    year, month = int(period[:4]), int(period[5:7])
    return f"{year - 1}-12" if month == 1 else f"{year}-{month - 1:02d}"


def _period_title(period: str) -> str:
    meses = ("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
             "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")
    return f"{meses[int(period[5:7]) - 1]} {period[:4]}"


def _calendario_habiles(period: str) -> dict[str, int]:
    """Fecha ISO -> días hábiles al cierre, en negativo (0 = último día hábil del mes).

    Se calcula con el catálogo de feriados de Chile en vez de leer
    dbo.tmp_BENCH_CONTROL_DIARIO: esa tabla sólo trae los días que el Excel BENCH
    alcanzó a cargar (a junio de 2026 le falta el día 1, que es hábil). Para agosto y
    julio de 2026 ambos criterios dan exactamente el mismo resultado.
    """
    start, end = _period_bounds(period)
    return dias_habiles_al_cierre(start, end)


def _serie_titular_diaria(filtros: dict, period: str, control: dict | None) -> dict | None:
    """Universo y contacto titular por día del período. None si el mes no tiene contención."""
    if not control:
        return None
    filter_sql, params = _filter_sql_and_params(filtros, period)
    params.append(period)
    sql = f"""
    SET NOCOUNT ON;

    SELECT DISTINCT o.[rut]
    INTO #universo_periodo
    FROM {FOTO_OPERACION} o
    {filter_sql};

    CREATE UNIQUE CLUSTERED INDEX IX_tmp_contactabilidad_evol_rut
        ON #universo_periodo(rut);

    SELECT COUNT(*) AS total_casos FROM #universo_periodo;

    -- Un RUT cuenta una sola vez por día, aunque tenga varias gestiones TITULAR ese mismo día.
    SELECT CONVERT(char(10), d.[fecha], 126) AS fecha,
           SUM(d.[titular]) AS casos_titular
    FROM {FOTO_DIA} d
    INNER JOIN #universo_periodo u ON u.rut = d.[rut]
    WHERE d.[periodo] = ? AND d.[titular] = 1
    GROUP BY d.[fecha]
    ORDER BY fecha;
    """
    result_sets = run_query_sets(sql, tuple(params))
    total = int(result_sets[0][0].get("total_casos") or 0) if result_sets and result_sets[0] else 0
    por_fecha = {
        _text(row.get("fecha")): int(row.get("casos_titular") or 0)
        for row in (result_sets[1] if len(result_sets) > 1 else [])
    }
    return {
        "periodo": period,
        "etiqueta": _period_title(period),
        "fecha_contencion": control["fecha_carga"],
        "total_casos": total,
        "por_fecha": por_fecha,
    }


def get_evolucion_comparativa(filters: dict) -> dict:
    """% Contacto Titular DIARIO del período contra el mes anterior, alineados por
    días hábiles al cierre. Cada mes usa su propia contención como denominador."""
    period = _parse_period(filters.get("periodo") or filters.get("fecha_proceso"))
    control_actual = _foto(period)
    previo = _previous_period(period)
    control_anterior = foto.asegurar(previo)
    # El estado de contacto no afecta la serie: no entra en la clave.
    filtros = _filtros_normalizados(filters, "estado_contacto")
    key = (
        "contactabilidad_itau_vencida", "series", period,
        control_actual["construida_en"], (control_anterior or {}).get("construida_en"),
        json.dumps(filtros, sort_keys=True),
    )
    actual, anterior = deepcopy(cache.cached(key, lambda: (
        _serie_titular_diaria(filtros, period, control_actual),
        _serie_titular_diaria(filtros, previo, control_anterior),
    )))

    hoy = date.today().isoformat()

    def puntos(serie: dict | None) -> dict[int, dict]:
        if not serie:
            return {}
        salida: dict[int, dict] = {}
        for fecha, dias in _calendario_habiles(serie["periodo"]).items():
            # Las gestiones llegan hasta la fecha de la contención: un día posterior (o que
            # todavía no ocurre) no genera punto; uno anterior sin contacto titular vale 0%.
            if fecha > hoy or fecha > serie["fecha_contencion"]:
                continue
            casos = serie["por_fecha"].get(fecha, 0)
            salida[dias] = {
                "fecha": fecha,
                "casos_titular": casos,
                "porcentaje_titular": _safe_div(casos, serie["total_casos"]),
            }
        return salida

    puntos_actual, puntos_anterior = puntos(actual), puntos(anterior)
    rows = []
    for dias in sorted(set(puntos_actual) | set(puntos_anterior)):
        a, b = puntos_actual.get(dias), puntos_anterior.get(dias)
        rows.append({
            "dias_habiles_cierre": dias,
            "actual": a,
            "anterior": b,
            "diferencia_pp": (
                round((a["porcentaje_titular"] - b["porcentaje_titular"]) * 100, 2)
                if a and b else None
            ),
        })

    def meta(serie: dict | None) -> dict | None:
        return None if not serie else {
            "periodo": serie["periodo"],
            "etiqueta": serie["etiqueta"],
            "fecha_contencion": serie["fecha_contencion"],
            "total_casos": serie["total_casos"],
        }

    return {
        "periodo_actual": meta(actual),
        "periodo_anterior": meta(anterior),
        "rows": rows,
    }


def get_detalle_export_rows(filters: dict) -> tuple[str, str, list[str], list[dict]]:
    """Detalle a grano operación para el Excel.

    El universo son TODAS las operaciones de la contención que pasan los filtros,
    la misma base que usan los indicadores del dashboard.
    """
    period = _parse_period(filters.get("periodo") or filters.get("fecha_proceso"))
    process_date = _resolve_contencion_date(period)
    filter_sql, params = _filter_sql_and_params(filters, period)

    # El filtro y la búsqueda se aplican sobre el cliente ya clasificado, igual que en
    # el dashboard, para que la descarga traiga exactamente lo que muestra la pantalla.
    conditions = []
    contact_filter = _clean_list(filters.get("estado_contacto"))
    if contact_filter:
        conditions.append(f"estado_contacto IN ({','.join('?' for _ in contact_filter)})")
        params.extend(contact_filter)
    search = _text(filters.get("search"))
    if search:
        conditions.append(
            "(CONVERT(nvarchar(255), rut_contencion) LIKE ? OR COALESCE(operacion, '') LIKE ?)"
        )
        params.extend([f"%{search}%", f"%{search}%"])
    search_sql = (" WHERE " + " AND ".join(conditions)) if conditions else ""

    sql = f"""
    SET NOCOUNT ON;

    SELECT TOP {EXPORT_MAX_ROWS}
           operacion AS [OP],
           rut_contencion AS [RUT],
           dv AS [DV],
           nombre AS [NOMBRE],
           glosa_tipo_cartera AS [GLOSA TIPO CARTERA],
           producto AS [PRODUCTO],
           canal AS [CANAL],
           segmento AS [SEGMENTO],
           detalle_marca AS [DETALLE MARCA],
           campana AS [CAMPAÑA],
           gestion_fecha AS [FECHA GESTION],
           accion AS [TIPO GESTION],
           contacto AS [GESTION],
           contencion AS [CONTENCION],
           fecha_promesa AS [FECHA PROMESA],
           promesa_cumplida AS [PROMESA CUMPLIDA],
           medible AS [MEDIBLE]
    FROM (
        SELECT o.[operacion], o.[rut] AS rut_contencion, o.[dv], o.[nombre], o.[glosa_tipo_cartera],
               o.[producto], o.[canal], o.[segmento], o.[detalle_marca], o.[tipo_campana] AS campana,
               o.[contencion], o.[medible], cl.mg_fecha AS gestion_fecha, cl.mg_accion AS accion,
               cl.mg_contacto AS contacto, cl.fecha_promesa,
               -- Misma regla que el dashboard: la contención se evalúa a nivel CLIENTE,
               -- así que basta una operación del RUT con saldo contenido mayor que cero.
               CASE
                 WHEN ISNULL(cl.tiene_promesa, 0) = 0 THEN ''
                 WHEN MAX(CASE WHEN ISNULL(o.[contencion], 0) > 0 THEN 1 ELSE 0 END)
                        OVER (PARTITION BY o.[rut]) = 1 THEN 'SI'
                 ELSE 'NO'
               END AS promesa_cumplida,
               CASE
                 WHEN cl.mg_contacto = 'TITULAR' THEN 'Contacto Titular'
                 WHEN cl.mg_contacto IN ('TERCERO', 'TERCEROS', 'CONTACTO TERCERO') THEN 'Contacto Tercero'
                 WHEN cl.total_eventos > 0 THEN 'Sin Contacto'
                 ELSE 'Sin Gestión'
               END AS estado_contacto
        FROM {FOTO_OPERACION} o
        LEFT JOIN {FOTO_CLIENTE} cl ON cl.[periodo] = o.[periodo] AND cl.[rut] = o.[rut]
        {filter_sql}
    ) detalle
    {search_sql}
    ORDER BY rut_contencion, operacion;
    """
    started = monotonic()
    rows = run_query(sql, tuple(params))
    logger.info(
        "Export Contactabilidad Itaú Vencida: periodo=%s contencion=%s filas=%s tiempo=%.3fs",
        period,
        process_date,
        len(rows),
        monotonic() - started,
    )
    return period, process_date, EXPORT_HEADERS, rows


def get_filter_values(filters: dict | str | None = None) -> dict:
    """Opciones de los filtros del período. Acepta el período como texto (así lo pide el precalentamiento)."""
    source = {"periodo": filters} if isinstance(filters, str) else (filters or {})
    period = _parse_period(source.get("periodo") or source.get("fecha_proceso"))
    control = _foto(period)
    key = ("contactabilidad_itau_vencida", "filtros", period, control["construida_en"])
    return deepcopy(cache.cached(key, lambda: _filter_values_uncached(period, control["fecha_carga"])))


def _filter_values_uncached(period: str, process_date: str) -> dict:
    value_columns = [
        ("segmentos", "segmento"),
        ("canales", "canal"),
        ("fases_cliente", "fase_cliente"),
        ("glosas_tipo_cartera", "glosa_tipo_cartera"),
        ("sub_productos", "producto"),
        ("tipos_campana", "tipo_campana"),
        ("detalles_marca", "detalle_marca"),
    ]
    statements = [
        f"SELECT DISTINCT {_quote(column)} AS valor FROM {FOTO_OPERACION} "
        f"WHERE [periodo] = ? AND {_quote(column)} IS NOT NULL AND {_quote(column)} <> '' ORDER BY valor"
        for _, column in value_columns
    ]
    result_sets = run_query_sets(
        "SET NOCOUNT ON;\n" + ";\n".join(statements), tuple(period for _ in value_columns)
    )

    def values(index: int) -> list[str]:
        return [_text(row.get("valor")) for row in result_sets[index] if _text(row.get("valor"))]

    option_values = {key: values(index) for index, (key, _) in enumerate(value_columns)}
    logger.info("Filtros Contactabilidad Itaú Vencida obtenidos: periodo=%s contencion=%s", period, process_date)
    return {
        "periodos": _periodos_disponibles(),
        "periodo": period,
        "fecha_contencion": process_date,
        "fecha_proceso": process_date,
        "segmentos": option_values["segmentos"],
        "canales": option_values["canales"],
        "gestores": [DEFAULT_GESTOR],
        "fases_cliente": option_values["fases_cliente"],
        "glosas_tipo_cartera": option_values["glosas_tipo_cartera"],
        "sub_productos": option_values["sub_productos"],
        "productos": option_values["sub_productos"],
        "tipos_campana": option_values["tipos_campana"],
        "detalles_marca": option_values["detalles_marca"],
        "estados_contencion": ["SI", "NO"],
        "medibles": ["SI", "NO"],
        "estados_contacto": ["Contacto Titular", "Contacto Tercero", "Sin Contacto", "Sin Gestión"],
    }

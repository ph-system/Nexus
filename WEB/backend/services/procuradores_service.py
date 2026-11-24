"""Productividad de procuradores.

Notificaciones, embargos, oficios e incautaciones salen del CRM judicial (otro servidor) para Santander Consumer
y Tanner, y de la API de hitos (integrations/api_hitos.py) para Forum.
Recupero castigo y gestion judicial se ingresan a mano. Metas, pesos y logros manuales: dbo.procuradores_metas.

Una meta con ejecutivo GRUPAL es de la cartera: su logro cuenta las gestiones de todos los usuarios de esa
cartera y se aplica a cada uno de sus ejecutivos.
Una meta de un ejecutivo sin usuario_crm tambien cuenta toda la cartera, pero solo para el: es el responsable
de esa variable, sin importar quien hizo la gestion (Tanner).
"""
from __future__ import annotations

import os
import threading
import time
from collections import Counter
from datetime import date

import cache
from cache import cached_view
from database import get_connection, run_query, run_query_judicial
from integrations import api_hitos
from services._comunes import clean as _clean


AUTOMATICAS = ("notificaciones", "embargos", "oficios", "incautaciones")
MANUALES = ("recupero", "gestion_judicial")
ETIQUETAS = {
    "notificaciones": "Notificaciones",
    "embargos": "Embargos",
    "oficios": "Oficios",
    "incautaciones": "Incautaciones",
    "recupero": "Recupero castigo",
    "gestion_judicial": "Gestión judicial",
}
GRUPAL = "GRUPAL"
TOPE_CUMPLIMIENTO = 1.3  # por variable
# Cartera en procuradores_metas -> titulo.
CARTERAS = {"SANTANDER CONSUMER": "Santander Consumer", "TANNER": "Tanner", "FORUM": "Forum"}
# Carteras que salen de la API de hitos (no del CRM): variable del .env con su cliente_id en la API.
CARTERAS_API = {"FORUM": "API_BI_CLIENTE_FORUM"}
# Variable -> endpoint de la API y filtros extra. Notificaciones: igual que en el CRM, sin las del art. 52.
ENDPOINTS_API = {
    "notificaciones": ("notificaciones", {"tipos": ["NOTIFICACION_PERSONAL", "NOTIFICACION_ART_44"]}),
    "embargos": ("embargos", {}),
    "oficios": ("oficios", {}),
    "incautaciones": ("incautaciones", {}),
}
# procurador_id de la API -> nombre como en el CRM, para que calce con usuario_crm de las metas.
PROCURADORES_API = {
    25: "NATHALY ESTEFANIA VILLANUEVA GUZMAN",
    27: "VIVIANA SANCHEZ",
    31: "JIMENA MILLAR HERNANDEZ",
}

_GESTIONES_SQL = """
SET NOCOUNT ON;
DECLARE @desde DATE = ?, @hasta DATE = ?;

-- La vista del CRM se lee UNA vez: solo las filas que usan las reglas, de toda la historia. Los NOT EXISTS
-- directo sobre la vista la recorrian completa en cada fila (mas de 10 min); sobre #h tarda segundos.
IF OBJECT_ID('tempdb..#h') IS NOT NULL DROP TABLE #h;
SELECT
    v.MANDANTE AS mandante, v.[NUMERO OPERACION] AS op, v.ESTADO AS estado, v.SUBESTADO AS subestado,
    v.[FECHA GESTIÓN] AS fecha, v.[NOMBRE USUARIO] AS usuario, v.TRIBUNAL AS tribunal,
    CASE WHEN v.ESTADO = 'DEMANDA PROVEIDA' AND v.DETALLE LIKE 'ESTADO ANTERIOR NOTIFICACION%' THEN 1 ELSE 0 END AS revierte
INTO #h
FROM vw_histo_juicio_Reporte v
WHERE v.MANDANTE IN ('TANNER', 'SANTANDER CONSUMER')
  AND (
        v.SUBESTADO IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL', 'EMBARGO VEHICULO',
                        'ENCARGA INCAUTACION RECEPTOR', 'INCAUTA VEHÍCULO')
        OR v.ESTADO IN ('DEMANDA PRESENTADA', 'REACTIVADO')
        OR (v.ESTADO = 'DEMANDA PROVEIDA' AND v.DETALLE LIKE 'ESTADO ANTERIOR NOTIFICACION%')
  );
CREATE CLUSTERED INDEX ix_h ON #h (op, mandante, fecha);

-- Causas que volvieron de NOTIFICACION a DEMANDA PROVEIDA desde el inicio del mes.
IF OBJECT_ID('tempdb..#revertidas') IS NOT NULL DROP TABLE #revertidas;
SELECT r.op, r.mandante, MAX(r.fecha) AS ultima
INTO #revertidas
FROM #h r
WHERE r.revierte = 1 AND r.fecha >= @desde
GROUP BY r.op, r.mandante;

SELECT
    'notificaciones' AS variable, h.mandante AS cartera, h.op, h.usuario,
    MIN(h.tribunal) AS tribunal, MIN(h.fecha) AS fecha
FROM #h h
WHERE h.estado = 'NOTIFICACION'
  AND h.subestado IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL')
  AND h.fecha >= @desde
  AND h.fecha < @hasta
  -- Ya notificada antes del mes: no cuenta, salvo que despues se haya presentado una demanda nueva.
  -- Si la causa se reactivo despues de esa notificacion, tampoco cuenta.
  AND NOT EXISTS (
        SELECT 1 FROM #h prev
        WHERE prev.op = h.op
          AND prev.mandante = h.mandante
          AND prev.subestado IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL')
          AND prev.fecha < @desde
          AND (
                EXISTS (
                    SELECT 1 FROM #h reac
                    WHERE reac.op = prev.op
                      AND reac.mandante = prev.mandante
                      AND reac.estado = 'REACTIVADO'
                      AND reac.fecha >= prev.fecha
                      AND reac.fecha <= h.fecha
                )
                OR NOT EXISTS (
                    SELECT 1 FROM #h dem
                    WHERE dem.op = prev.op
                      AND dem.mandante = prev.mandante
                      AND dem.estado = 'DEMANDA PRESENTADA'
                      AND dem.fecha > prev.fecha
                      AND dem.fecha <= h.fecha
                )
          )
  )
  -- Notificacion revertida: si despues la causa vuelve de NOTIFICACION a DEMANDA PROVEIDA, no cuenta.
  AND NOT EXISTS (
        SELECT 1 FROM #revertidas rev
        WHERE rev.op = h.op
          AND rev.mandante = h.mandante
          AND rev.ultima >= h.fecha
  )
GROUP BY h.mandante, h.op, h.usuario

UNION ALL

SELECT
    'embargos', h.mandante, h.op, h.usuario, MIN(h.tribunal), MIN(h.fecha)
FROM #h h
WHERE h.estado = 'EMBARGO'
  AND h.subestado = 'EMBARGO VEHICULO'
  AND h.fecha >= @desde
  AND h.fecha < @hasta
  AND NOT EXISTS (
        SELECT 1 FROM #h prev
        WHERE prev.op = h.op
          AND prev.mandante = h.mandante
          AND prev.subestado = 'EMBARGO VEHICULO'
          AND prev.fecha < @desde
  )
GROUP BY h.mandante, h.op, h.usuario

UNION ALL

SELECT
    'oficios', d.MANDANTE, d.OP, h.usuario, MIN(h.tribunal), MIN(h.fecha)
FROM (
    SELECT DISTINCT MANDANTE, OP
    FROM dbo.vw_consulta_informacion_deudores_Reporte
    WHERE MANDANTE IN ('TANNER', 'SANTANDER CONSUMER')
      AND [FECHA EMBARGO] >= @desde
      AND [FECHA EMBARGO] < @hasta
) d
INNER JOIN #h h ON h.op = d.OP AND h.mandante = d.MANDANTE
WHERE h.estado = 'EMBARGO'
  AND h.subestado = 'ENCARGA INCAUTACION RECEPTOR'
  AND h.fecha >= @desde
  AND h.fecha < @hasta
  -- Causa reactivada: no cuenta si el encargo ya estaba registrado antes de la reactivacion.
  AND NOT EXISTS (
        SELECT 1 FROM #h prev
        INNER JOIN #h reac
            ON reac.op = prev.op
           AND reac.mandante = prev.mandante
           AND reac.estado = 'REACTIVADO'
           AND reac.fecha >= prev.fecha
           AND reac.fecha <= h.fecha
        WHERE prev.op = d.OP
          AND prev.mandante = d.MANDANTE
          AND prev.subestado = 'ENCARGA INCAUTACION RECEPTOR'
          AND prev.fecha < @desde
  )
GROUP BY d.MANDANTE, d.OP, h.usuario

UNION ALL

SELECT
    'incautaciones', h.mandante, h.op, h.usuario, MIN(h.tribunal), MIN(h.fecha)
FROM #h h
WHERE h.estado = 'INCAUTADO'
  AND h.subestado = 'INCAUTA VEHÍCULO'
  AND h.fecha >= @desde
  AND h.fecha < @hasta
  AND NOT EXISTS (
        SELECT 1 FROM #h prev
        WHERE prev.op = h.op
          AND prev.mandante = h.mandante
          AND prev.subestado = 'INCAUTA VEHÍCULO'
          AND prev.fecha < @desde
  )
GROUP BY h.mandante, h.op, h.usuario
"""


def _usuario_key(value: object) -> str:
    return _clean(value).upper()


def _rango(periodo: str) -> tuple[str, str]:
    desde = date.fromisoformat(f"{periodo[:7]}-01")
    hasta = date(desde.year + desde.month // 12, desde.month % 12 + 1, 1)
    return desde.isoformat(), hasta.isoformat()


# Gestiones del CRM judicial y de la API: cache propia de 15 min. Son fuentes externas, asi que no se borra con
# cache.clear() (que corre con cada carga del ETL en la base de la plataforma) y las consultas corren pocas veces.
GESTIONES_TTL = 15 * 60  # segundos
_gestiones_cache: dict[tuple, tuple[float, list[dict]]] = {}
_gestiones_locks: dict[tuple, threading.Lock] = {}
_gestiones_guard = threading.Lock()


def _guardado(clave: tuple, cargar) -> list[dict]:
    """Resultado de cargar() guardado GESTIONES_TTL. Un error no se guarda. Quien lo recibe no debe modificarlo."""
    with _gestiones_guard:
        lock = _gestiones_locks.setdefault(clave, threading.Lock())
    with lock:  # si dos pedidos llegan a la vez, la consulta corre una sola vez
        guardado = _gestiones_cache.get(clave)
        if guardado and time.monotonic() - guardado[0] < GESTIONES_TTL:
            return guardado[1]
        filas = cargar()
        _gestiones_cache[clave] = (time.monotonic(), filas)
        return filas


def _cliente_api(variable_env: str) -> int:
    if not api_hitos.configurada():
        raise RuntimeError("faltan API_BI_USER / API_BI_PASSWORD en el .env")
    valor = os.getenv(variable_env, "").strip()
    if not valor:
        raise RuntimeError(f"falta {variable_env} en el .env")
    return int(valor)


def _hitos_api(cartera: str, cliente_id: int) -> list[dict]:
    """Primer hito de cada pagare en toda la historia del cliente (distinct sin fecha), por variable.
    Asi un pagare cuenta solo en el mes de su primer hito, como en el CRM (ya hecha antes del mes no cuenta)."""
    filas = []
    for variable, (endpoint, extra) in ENDPOINTS_API.items():
        for hito in api_hitos.hitos(endpoint, {"cliente_id": cliente_id, "distinct": True, **extra}):
            fecha = hito.get("fecha_tramite_1")
            procurador_id = hito.get("procurador_id")
            filas.append({
                "variable": variable,
                "cartera": cartera,
                "op": hito.get("numero_pagare") or hito.get("rol") or "",
                "usuario": PROCURADORES_API.get(procurador_id, f"PROCURADOR {procurador_id}") if procurador_id else "",
                "tribunal": hito.get("tribunal_nombre") or "",
                "fecha": date.fromisoformat(fecha) if fecha else None,
            })
    return filas


def _gestiones(periodo: str) -> tuple[list[dict], dict[str, str]]:
    """Gestiones del mes (CRM + API) y aviso de las carteras de la API que no se pudieron leer."""
    filas = list(_guardado(("crm", periodo), lambda: run_query_judicial(_GESTIONES_SQL, _rango(periodo))))
    avisos = {}
    desde, hasta = (date.fromisoformat(d) for d in _rango(periodo))
    for cartera, variable_env in CARTERAS_API.items():
        try:
            cliente_id = _cliente_api(variable_env)
            hitos = _guardado(("api", cartera), lambda: _hitos_api(cartera, cliente_id))
        except Exception as exc:  # la API caida no debe botar las demas carteras
            avisos[cartera] = f"No se pudo consultar la API de hitos: {exc}"
            continue
        filas += [h for h in hitos if h["fecha"] and desde <= h["fecha"] < hasta]
    return filas, avisos


def _metas(periodo: str) -> list[dict]:
    return run_query(
        """
        SELECT cartera, ejecutivo, variable, usuario_crm, CAST(peso AS float) AS peso,
               CAST(meta AS float) AS meta, CAST(logro_manual AS float) AS logro_manual
        FROM dbo.procuradores_metas
        WHERE periodo = ?
        """,
        (periodo,),
    )


def _periodos() -> list[str]:
    rows = run_query("SELECT DISTINCT periodo FROM dbo.procuradores_metas ORDER BY periodo DESC")
    return [row["periodo"] for row in rows]


def _resolve_period(periodo: str | None) -> str:
    text = _clean(periodo)[:7]
    if text:
        return text
    periodos = _periodos()
    if not periodos:
        raise RuntimeError("No hay metas de procuradores cargadas")
    return periodos[0]


def _ejecutivos(metas: list[dict], cartera: str) -> list[str]:
    return sorted({m["ejecutivo"] for m in metas if m["cartera"] == cartera and m["ejecutivo"] != GRUPAL})


@cached_view
def get_filter_values(periodo: str | None = None) -> dict:
    periodos = _periodos()
    return {"periodos": periodos, "carteras": [{"value": k, "label": v} for k, v in CARTERAS.items()]}


def _logro(meta: dict, conteos: Counter, sin_datos: set[str]) -> float | None:
    if meta["variable"] in MANUALES:
        return meta["logro_manual"]
    if meta["cartera"] in sin_datos:  # la API no respondio: N/D, no 0
        return None
    if meta["ejecutivo"] == GRUPAL or not meta["usuario_crm"]:
        return sum(n for (cartera, variable, _), n in conteos.items() if cartera == meta["cartera"] and variable == meta["variable"])
    return conteos[(meta["cartera"], meta["variable"], _usuario_key(meta["usuario_crm"]))]


def _variable(meta: dict, conteos: Counter, sin_datos: set[str]) -> dict:
    logro = _logro(meta, conteos, sin_datos)
    return {
        "logro": logro,
        "meta": meta["meta"],
        "peso": meta["peso"],
        "cumplimiento": None if logro is None or not meta["meta"] else min(logro / meta["meta"], TOPE_CUMPLIMIENTO),
        "grupal": meta["ejecutivo"] == GRUPAL,
        "manual": meta["variable"] in MANUALES,
    }


def _fila(metas: list[dict], cartera: str, ejecutivo: str, conteos: Counter, sin_datos: set[str]) -> dict:
    propias = [m for m in metas if m["cartera"] == cartera and m["ejecutivo"] in (ejecutivo, GRUPAL)]
    # Solo las variables con meta: una gestion de otra variable no se muestra ni suma.
    variables = {m["variable"]: _variable(m, conteos, sin_datos) for m in propias}

    pendientes = [ETIQUETAS[k] for k, v in variables.items() if v["peso"] and v["logro"] is None]
    cumplimiento = sum(v["peso"] * (v["cumplimiento"] or 0) for v in variables.values())
    return {
        "ejecutivo": ejecutivo,
        "variables": variables,
        "cumplimiento": None if cartera in sin_datos else cumplimiento,
        "pendientes": pendientes,
    }


@cached_view
def get_general(filters: dict) -> dict:
    periodo = _resolve_period(filters.get("periodo"))
    metas = _metas(periodo)
    gestiones, avisos = _gestiones(periodo)
    conteos = Counter((r["cartera"], r["variable"], _usuario_key(r["usuario"])) for r in gestiones)
    sin_datos = set(avisos)

    carteras = [
        {
            "cartera": cartera,
            "titulo": titulo,
            "fuente": "api" if cartera in CARTERAS_API else "crm",
            "aviso": avisos.get(cartera, ""),
            "rows": [_fila(metas, cartera, ejecutivo, conteos, sin_datos) for ejecutivo in _ejecutivos(metas, cartera)],
        }
        for cartera, titulo in CARTERAS.items()
        if any(m["cartera"] == cartera for m in metas)
    ]
    return {
        "periodo": periodo,
        "tope_cumplimiento": TOPE_CUMPLIMIENTO,
        "carteras": carteras,
        "metas": [{**m, "cartera_titulo": CARTERAS.get(m["cartera"], m["cartera"])} for m in metas],
    }


@cached_view
def get_detalle(filters: dict) -> list[dict]:
    """Una fila por gestion contada: operacion, usuario, tribunal y fecha. Trae todas las gestiones, tengan o no
    meta (el Excel tiene una hoja por gestion); el cumplimiento solo muestra las variables con meta."""
    periodo = _resolve_period(filters.get("periodo"))
    filas = [
        {
            "variable": row["variable"],
            "gestion": ETIQUETAS[row["variable"]],
            "cartera": row["cartera"],
            "cartera_titulo": CARTERAS.get(row["cartera"], row["cartera"]),
            "op": row["op"],
            "usuario": _clean(row["usuario"]),
            "tribunal": _clean(row["tribunal"]),
            "fecha": row["fecha"].isoformat() if row["fecha"] else "",
        }
        for row in _gestiones(periodo)[0]
    ]
    return sorted(filas, key=lambda f: (f["cartera"], f["gestion"], f["usuario"], f["fecha"]))


def guardar_logros(periodo: str, valores: list[dict], user_id: int) -> None:
    """Guarda recupero y gestion judicial. Valor vacio = sin ingresar. Todo o nada."""
    for item in valores:
        if item["variable"] not in MANUALES:
            raise ValueError(f"{item['variable']} no se ingresa a mano")
        if item.get("valor") is not None and item["valor"] < 0:
            raise ValueError("El logro no puede ser negativo")

    with get_connection() as cn:
        cur = cn.cursor()
        for item in valores:
            cur.execute(
                """
                UPDATE dbo.procuradores_metas
                SET logro_manual = ?, actualizado_por = ?, actualizado_en = SYSDATETIME()
                WHERE periodo = ? AND cartera = ? AND ejecutivo = ? AND variable = ?
                """,
                (item.get("valor"), user_id, periodo[:7], item["cartera"], item["ejecutivo"], item["variable"]),
            )
            if cur.rowcount == 0:
                cn.rollback()
                raise ValueError(f"No hay meta de {item['variable']} para {item['ejecutivo']} en {periodo}")
        cn.commit()
    cache.clear()

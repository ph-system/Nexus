"""Productividad de procuradores.

Notificaciones, embargos, oficios e incautaciones salen del CRM judicial (otro servidor) para Santander Consumer
y Tanner, y de la base PostgreSQL de la plataforma judicial (BD_HOST, tabla gestion_causa) para Forum.
Recupero castigo y gestion judicial se ingresan a mano, salvo el recupero de Tanner y Santander Consumer desde
RECUPERO_CORREO_DESDE (hasta RECUPERO_CORREO_HASTA): lo cargan recupero_tanner.py y recupero_sc.py desde el correo. Metas, pesos y logros manuales: dbo.procuradores_metas.

Una meta con ejecutivo GRUPAL es de la cartera: su logro cuenta las gestiones de todos los usuarios de esa
cartera y se aplica a cada uno de sus ejecutivos.
Una meta de un ejecutivo sin usuario_crm tambien cuenta toda la cartera, pero solo para el: es el responsable
de esa variable, sin importar quien hizo la gestion (Tanner).

Santander Consumer, desde REPARTO_SC_DESDE: la gestion no se acredita al usuario que la registro en el CRM sino a
la procuradora del tribunal de la causa (REPARTO_SC); el usuario original queda en registrado_por.
"""
from __future__ import annotations

import re
import threading
import time
import unicodedata
from collections import Counter
from datetime import date, datetime

import cache
from cache import cached_view
from database import get_connection, run_query, run_query_forum, run_query_judicial
from services._comunes import clean as _clean


AUTOMATICAS = ("notificaciones", "embargos", "oficios", "incautaciones")
MANUALES = ("recupero", "gestion_judicial")
# Carteras cuyo recupero llega por correo y desde que periodo; octubre quedo como se ingreso a mano.
RECUPERO_CORREO_DESDE = {"TANNER": "2026-11", "SANTANDER CONSUMER": "2026-11"}
# Ultimo periodo cuyo logro sale del correo; despues se ingresa a mano, aunque el detalle se siga cargando.
# SC desde dic-2026: logro manual (decision de la usuaria 2026-12-10).
RECUPERO_CORREO_HASTA = {"SANTANDER CONSUMER": "2026-11"}
# Carteras cuyo recupero del correo es solo el avance: el cierre del mes lo ingresa la usuaria en la web y desde ahi
# el correo ya no lo cambia (decision de la usuaria 2026-12-10, Tanner).
RECUPERO_CORREO_EDITABLE = {"TANNER"}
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
# Santander Consumer: gestiones acreditadas por tribunal (N° Juzgado Civil de Santiago -> usuario_crm de las metas).
SANTANDER = "SANTANDER CONSUMER"
REPARTO_SC_DESDE = "2026-11"
_NATHALY, _MARIA_PAZ, _YENIFER = "NATHALY ESTEFANIA VILLANUEVA GUZMAN", "MARÍA PAZ PINTO", "YENIFER POBLETE CASANOVA"
REPARTO_SC = {
    **{n: _NATHALY for n in (3, 4, 5, 7, 8, 9, 16, 22, 29, 30)},
    **{n: _MARIA_PAZ for n in (2, 10, 11, 12, 13, 14, 15, 17, 18, 19)},
    **{n: _YENIFER for n in (1, 6, 20, 21, 23, 24, 25, 26, 27, 28)},
}
SIN_REPARTO = "SIN PROCURADOR (TRIBUNAL SIN REPARTO)"  # no suma a nadie; queda visible en el detalle
_JUZGADO_SANTIAGO = re.compile(r"^(\d+)\D*JUZGADO CIVIL DE SANTIAGO$")

# Forum sale de la base de la plataforma judicial (BD_HOST), no del CRM: cliente_id de Forum en esa base.
FORUM = "FORUM"
FORUM_CLIENTE_ID = 5

# Gestiones de Forum: mismas reglas que el CRM (_GESTIONES_SQL), sobre gestion_causa y su arbol de estados.
# La gestion se acredita al procurador de la gestion (o el de la causa si la gestion no lo trae).
# El arbol de Forum no tiene REACTIVADO, asi que no hay excepcion por reactivacion. Oficios no cruza la fecha de
# embargo de deudores (no existe en esta base): cuenta solo el primer encargo de incautacion de la operacion.
# Incautaciones: en este arbol es INCAUTACION / RETIRO VEHICULO (en el CRM, INCAUTADO / INCAUTA VEHICULO).
_GESTIONES_FORUM_SQL = """
WITH h AS (
    SELECT
        TRIM(gc.op) AS op,
        gc.causa_id,
        c.rol,
        ea.estado,
        ea.subestado,
        eant.estado AS estado_anterior,
        gc.fecha_gestion AS fecha,
        UPPER(TRIM(COALESCE(u.nombre, ''))) AS usuario,
        COALESCE(t.nombre, '') AS tribunal
    FROM gestion_causa gc
    JOIN gestion_arbol_estado ea ON ea.id = gc.arbol_estado_id
    LEFT JOIN gestion_arbol_estado eant ON eant.id = gc.arbol_estado_anterior_id
    LEFT JOIN causa c ON c.id = gc.causa_id
    LEFT JOIN usuario u ON u.id = COALESCE(gc.procurador_id, c.procurador_id)
    LEFT JOIN tribunal t ON t.id = c.tribunal_id
    WHERE gc.cliente_id = %(cliente)s
      AND COALESCE(TRIM(gc.op), '') <> ''
      AND (
            ea.subestado IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL', 'EMBARGO VEHICULO',
                             'ENCARGA INCAUTACION RECEPTOR', 'RETIRO VEHICULO')
            OR ea.estado = 'DEMANDA PRESENTADA'
            OR (ea.estado = 'DEMANDA PROVEIDA' AND eant.estado = 'NOTIFICACION')
      )
),
-- Causas que volvieron de NOTIFICACION a DEMANDA PROVEIDA desde el inicio del mes.
revertidas AS (
    SELECT op, MAX(fecha) AS ultima
    FROM h
    WHERE estado = 'DEMANDA PROVEIDA' AND estado_anterior = 'NOTIFICACION' AND fecha >= %(desde)s
    GROUP BY op
)
SELECT 'notificaciones' AS variable, h.op, h.usuario, MIN(h.tribunal) AS tribunal, MIN(h.fecha) AS fecha,
       MIN(h.causa_id) AS causa_id, MIN(h.rol) AS rol
FROM h
WHERE h.estado = 'NOTIFICACION'
  AND h.subestado IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL')
  AND h.fecha >= %(desde)s
  AND h.fecha < %(hasta)s
  -- Ya notificada antes del mes: no cuenta, salvo que despues se haya presentado una demanda nueva.
  AND NOT EXISTS (
        SELECT 1 FROM h prev
        WHERE prev.op = h.op
          AND prev.subestado IN ('NOTIFICACION ART 44 DEL CPC', 'NOTIFICACION PERSONAL')
          AND prev.fecha < %(desde)s
          AND NOT EXISTS (
                SELECT 1 FROM h dem
                WHERE dem.op = prev.op
                  AND dem.estado = 'DEMANDA PRESENTADA'
                  AND dem.fecha > prev.fecha
                  AND dem.fecha <= h.fecha
          )
  )
  -- Notificacion revertida: si despues la causa vuelve de NOTIFICACION a DEMANDA PROVEIDA, no cuenta.
  AND NOT EXISTS (SELECT 1 FROM revertidas rev WHERE rev.op = h.op AND rev.ultima >= h.fecha)
GROUP BY h.op, h.usuario

UNION ALL

SELECT v.variable, h.op, h.usuario, MIN(h.tribunal), MIN(h.fecha), MIN(h.causa_id), MIN(h.rol)
FROM h
JOIN (VALUES
        ('embargos', 'EMBARGO', 'EMBARGO VEHICULO'),
        ('oficios', 'EMBARGO', 'ENCARGA INCAUTACION RECEPTOR'),
        ('incautaciones', 'INCAUTACION', 'RETIRO VEHICULO')
     ) AS v(variable, estado, subestado)
  ON v.estado = h.estado AND v.subestado = h.subestado
WHERE h.fecha >= %(desde)s
  AND h.fecha < %(hasta)s
  -- Solo la primera vez en la historia de la operacion.
  AND NOT EXISTS (
        SELECT 1 FROM h prev
        WHERE prev.op = h.op
          AND prev.estado = h.estado
          AND prev.subestado = h.subestado
          AND prev.fecha < %(desde)s
  )
GROUP BY v.variable, h.op, h.usuario
"""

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


def es_recupero_correo(periodo: str, cartera: str, variable: str) -> bool:
    """El logro se carga desde el correo: no se ingresa a mano."""
    desde = RECUPERO_CORREO_DESDE.get(cartera)
    hasta = RECUPERO_CORREO_HASTA.get(cartera)
    return (variable == "recupero" and desde is not None and periodo[:7] >= desde
            and (hasta is None or periodo[:7] <= hasta))


def _recupero_bloqueado(periodo: str, cartera: str, variable: str) -> bool:
    """El logro llega del correo y no se puede ingresar a mano."""
    return es_recupero_correo(periodo, cartera, variable) and cartera not in RECUPERO_CORREO_EDITABLE


def _rango(periodo: str) -> tuple[str, str]:
    desde = date.fromisoformat(f"{periodo[:7]}-01")
    hasta = date(desde.year + desde.month // 12, desde.month % 12 + 1, 1)
    return desde.isoformat(), hasta.isoformat()


# Gestiones del CRM judicial y de la base de Forum: fuentes externas, asi que no se borran con cache.clear() (que
# corre con cada carga del ETL en la base de la plataforma). La productividad muestra siempre lo ultimo: solo se
# comparte la consulta ACTUALIZADO_TTL segundos, para que los pedidos de una misma visita (cumplimiento, detalle,
# Excel) no repitan la consulta del CRM (~5 s). El informe de diferencias (API de hitos, toda la historia) usa 15 min.
GESTIONES_TTL = 15 * 60  # segundos
ACTUALIZADO_TTL = 30  # segundos
_gestiones_cache: dict[tuple, tuple[float, list[dict]]] = {}
_gestiones_locks: dict[tuple, threading.Lock] = {}
_gestiones_guard = threading.Lock()


def _guardado(clave: tuple, cargar, ttl: float = GESTIONES_TTL) -> list[dict]:
    """Resultado de cargar() guardado ttl segundos. Un error no se guarda. Quien lo recibe no debe modificarlo."""
    with _gestiones_guard:
        lock = _gestiones_locks.setdefault(clave, threading.Lock())
    with lock:  # si dos pedidos llegan a la vez, la consulta corre una sola vez
        guardado = _gestiones_cache.get(clave)
        if guardado and time.monotonic() - guardado[0] < ttl:
            return guardado[1]
        filas = cargar()
        _gestiones_cache[clave] = (time.monotonic(), filas)
        return filas


def _gestiones_forum(periodo: str) -> list[dict]:
    desde, hasta = _rango(periodo)
    filas = run_query_forum(_GESTIONES_FORUM_SQL, {"cliente": FORUM_CLIENTE_ID, "desde": desde, "hasta": hasta})
    return [
        {
            **fila,
            "cartera": FORUM,
            "fecha": fila["fecha"].date() if isinstance(fila["fecha"], datetime) else fila["fecha"],
        }
        for fila in filas
    ]


def _procurador_sc(tribunal: object) -> str:
    texto = unicodedata.normalize("NFKD", _clean(tribunal)).encode("ascii", "ignore").decode()
    match = _JUZGADO_SANTIAGO.match(" ".join(texto.upper().split()))
    return REPARTO_SC.get(int(match.group(1)), SIN_REPARTO) if match else SIN_REPARTO


def _repartir_sc(filas: list[dict], periodo: str) -> list[dict]:
    """Filas nuevas con usuario = quien recibe la gestion y registrado_por = quien la registro en el CRM.
    En SC (desde REPARTO_SC_DESDE) recibe la procuradora del tribunal. Como la SQL agrupa por quien la registro,
    una operacion con dos usuarios en el mes se deja una sola vez por procuradora, con la primera fecha."""
    reparte = periodo[:7] >= REPARTO_SC_DESDE
    salida: dict[tuple, dict] = {}
    otras = []
    for fila in filas:
        nueva = {**fila, "registrado_por": fila["usuario"]}
        if not (reparte and fila["cartera"] == SANTANDER):
            otras.append(nueva)
            continue
        nueva["usuario"] = _procurador_sc(fila["tribunal"])
        clave = (nueva["variable"], nueva["cartera"], nueva["op"], nueva["usuario"])
        previa = salida.get(clave)
        if previa is None or (nueva["fecha"] and (not previa["fecha"] or nueva["fecha"] < previa["fecha"])):
            salida[clave] = nueva
    return otras + list(salida.values())


def _gestiones(periodo: str) -> tuple[list[dict], dict[str, str]]:
    """Gestiones del mes (CRM + base de Forum) y aviso si la base de Forum no se pudo leer."""
    filas = _repartir_sc(_guardado(("crm", periodo), lambda: run_query_judicial(_GESTIONES_SQL, _rango(periodo)), ACTUALIZADO_TTL), periodo)
    avisos = {}
    try:
        filas += [{**f, "registrado_por": f["usuario"]} for f in _guardado(("forum", periodo), lambda: _gestiones_forum(periodo), ACTUALIZADO_TTL)]
    except Exception as exc:  # la base de Forum caida no debe botar las demas carteras
        avisos[FORUM] = f"No se pudo consultar la base de Forum: {exc}"
    return filas, avisos


_METAS_SQL = """
SELECT cartera, ejecutivo, variable, usuario_crm, CAST(peso AS float) AS peso,
       CAST(meta AS float) AS meta, CAST(logro_manual AS float) AS logro_manual,
       CAST(CASE WHEN actualizado_por IS NULL THEN 0 ELSE 1 END AS bit) AS ingresado
FROM dbo.procuradores_metas
WHERE periodo = {periodo}
"""


def _metas(periodo: str) -> list[dict]:
    return run_query(_METAS_SQL.format(periodo="?"), (periodo,))


def _metas_o_estructura(periodo: str) -> tuple[list[dict], bool]:
    """(metas del periodo, True si aun no tiene metas). Sin metas se usan los procuradores, variables y usuarios
    del ultimo mes anterior con metas, sin meta, peso ni logro: se ven las gestiones, sin cumplimiento."""
    metas = _metas(periodo)
    if metas:
        return metas, False
    anterior = _METAS_SQL.format(
        periodo="(SELECT MAX(periodo) FROM dbo.procuradores_metas WHERE periodo < ?)"
    )
    return [{**m, "peso": None, "meta": None, "logro_manual": None} for m in run_query(anterior, (periodo,))], True


def _periodos() -> list[str]:
    """Meses con metas y el mes en curso, aunque aun no tenga metas."""
    rows = run_query("SELECT DISTINCT periodo FROM dbo.procuradores_metas")
    return sorted({row["periodo"] for row in rows} | {date.today().isoformat()[:7]}, reverse=True)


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
        # Recupero y gestion judicial sin ingresar (ni llegados por correo): 0, no pendiente.
        return meta["logro_manual"] if meta["logro_manual"] is not None else 0.0
    if meta["cartera"] in sin_datos:  # la base de Forum no respondio: N/D, no 0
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
    cumplimiento = sum((v["peso"] or 0) * (v["cumplimiento"] or 0) for v in variables.values())
    sin_metas = all(v["meta"] is None for v in variables.values())
    return {
        "ejecutivo": ejecutivo,
        "variables": variables,
        "cumplimiento": None if cartera in sin_datos or sin_metas else cumplimiento,
        "pendientes": pendientes,
    }


def get_general(filters: dict) -> dict:  # sin cached_view: siempre con las gestiones al dia
    periodo = _resolve_period(filters.get("periodo"))
    metas, sin_metas = _metas_o_estructura(periodo)
    gestiones, avisos = _gestiones(periodo)
    conteos = Counter((r["cartera"], r["variable"], _usuario_key(r["usuario"])) for r in gestiones)
    sin_datos = set(avisos)

    carteras = [
        {
            "cartera": cartera,
            "titulo": titulo,
            "fuente": "forum" if cartera == FORUM else "crm",
            "aviso": avisos.get(cartera, ""),
            "rows": [_fila(metas, cartera, ejecutivo, conteos, sin_datos) for ejecutivo in _ejecutivos(metas, cartera)],
        }
        for cartera, titulo in CARTERAS.items()
        if any(m["cartera"] == cartera for m in metas)
    ]
    return {
        "periodo": periodo,
        "tope_cumplimiento": TOPE_CUMPLIMIENTO,
        "sin_metas": sin_metas,
        "carteras": carteras,
        # Sin metas del mes no hay metas que mostrar ni logros que ingresar.
        "metas": [] if sin_metas else [
            {
                **m,
                "cartera_titulo": CARTERAS.get(m["cartera"], m["cartera"]),
                "automatico": _recupero_bloqueado(periodo, m["cartera"], m["variable"]),
                # Se llena desde el correo, pero se puede ingresar el cierre (y entonces el correo no lo cambia).
                "desde_correo": es_recupero_correo(periodo, m["cartera"], m["variable"])
                and m["cartera"] in RECUPERO_CORREO_EDITABLE,
            }
            for m in metas
        ],
    }


def get_detalle(filters: dict) -> list[dict]:  # sin cached_view: siempre con las gestiones al dia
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
            "registrado_por": _clean(row["registrado_por"]),
            "tribunal": _clean(row["tribunal"]),
            "fecha": row["fecha"].isoformat() if row["fecha"] else "",
        }
        for row in _gestiones(periodo)[0]
    ]
    return sorted(filas, key=lambda f: (f["cartera"], f["gestion"], f["usuario"], f["fecha"]))


def guardar_logros(periodo: str, valores: list[dict], user_id: int) -> None:
    """Guarda recupero y gestion judicial. Valor vacio = sin ingresar. Todo o nada.
    El recupero que llega por correo se omite, para no pisarlo con lo que tenia abierto el formulario, salvo el de
    RECUPERO_CORREO_EDITABLE: lo que se ingresa es el cierre (la pagina solo lo manda si se cambio)."""
    valores = [v for v in valores if not _recupero_bloqueado(periodo, v["cartera"], v["variable"])]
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

"""Foto del dia del KPI Operacional: se calcula una vez al dia (9:00) y la pagina se sirve siempre desde ella.

Los datos del KPI vienen con un dia de desfase (gestiones, pagos, compromisos), asi que durante el dia no cambian:
no tiene sentido recalcular con cada carga. A las HORA se arma la foto (vista inicial, cada mandante e Itau Vencida
con Medible SI/NO, mas las combinaciones que se pidieron en la foto anterior) y reemplaza a la anterior de una vez;
mientras se arma se sigue viendo la anterior. Una combinacion de filtros que no esta en la foto se calcula al pedirla
(con la fecha de la foto) y queda guardada en ella.

Un super admin puede forzar el recalculo (POST /api/kpi-operacional/recalcular). La foto se guarda en
archivos/kpi_foto.json para que un reinicio de la API no obligue a recalcular. Se apaga con KPI_FOTO=0.
"""
from __future__ import annotations

import copy
import json
import logging
import os
import threading
import time as _time
from datetime import date, datetime, time
from pathlib import Path

from services import kpi_operacional_service as servicio


logger = logging.getLogger("uvicorn.error")

HORA = time(9, 0)
ARCHIVO = Path(__file__).resolve().parent / "archivos" / "kpi_foto.json"
MAX_EXTRA = 100  # combinaciones pedidas en la foto anterior que se recalculan en la nueva (las mas usadas)
INTERVALO = 60  # segundos entre revisiones del hilo
CAMPOS_DASHBOARD = (*servicio.DIMENSIONES, "medible")
CAMPOS_FILTROS = ("mandante", "cartera", "tramo", "producto")

_foto: dict | None = None
_lock = threading.Lock()  # lecturas y escrituras de _foto
_armando = threading.Lock()  # un solo armado a la vez
_claves_en_curso: dict[str, threading.Lock] = {}  # una sola consulta por clave pedida fuera de la foto


def _normalizar(filters: dict | None, campos: tuple[str, ...]) -> dict:
    filters = filters or {}
    return {campo: sorted(servicio._valores(filters, campo)) for campo in campos if servicio._valores(filters, campo)}


def _clave(filtros: dict) -> str:
    return json.dumps(filtros, sort_keys=True, ensure_ascii=False)


def _vacia(hoy: date) -> dict:
    return {"fecha_hora": None, "hoy": hoy.isoformat(), "vistas": {}, "filtros": {}, "combinaciones": {}, "usos": {}}


def estado() -> dict:
    with _lock:
        fecha_hora = _foto.get("fecha_hora") if _foto else None
    return {"fecha_hora": fecha_hora, "calculando": _armando.locked(), "hora_diaria": HORA.strftime("%H:%M")}


def _foto_actual() -> dict:
    """La foto vigente; si todavia no hay ninguna (primer inicio), una vacia de hoy que se llena al pedir."""
    global _foto
    with _lock:
        if _foto is None:
            _foto = _vacia(date.today())
        return _foto


def _desde_foto(seccion: str, clave: str, calcular) -> dict:
    foto = _foto_actual()
    with _lock:
        valor = foto[seccion].get(clave)
        if valor is not None:
            foto["usos"][clave] = foto["usos"].get(clave, 0) + 1
            return copy.deepcopy(valor)
    # No esta en la foto: se calcula con la fecha de la foto y se agrega (una sola vez por clave).
    with _lock:
        candado = _claves_en_curso.setdefault(f"{seccion}:{clave}", threading.Lock())
    with candado:
        with _lock:
            valor = foto[seccion].get(clave)
        if valor is None:
            valor = calcular(date.fromisoformat(foto["hoy"]), foto["combinaciones"])
            with _lock:
                foto[seccion][clave] = valor
                foto["usos"][clave] = foto["usos"].get(clave, 0) + 1
            if foto is _foto:
                _guardar(foto)
    return copy.deepcopy(valor)


def get_dashboard(filters: dict) -> dict:
    filtros = _normalizar(filters, CAMPOS_DASHBOARD)
    data = _desde_foto(
        "vistas", _clave(filtros), lambda hoy, memo: servicio.get_dashboard(filtros, hoy=hoy, memo=memo)
    )
    data["foto"] = estado()
    return data


def get_filter_values(filters: dict | None) -> dict:
    filtros = _normalizar(filters, CAMPOS_FILTROS)
    return _desde_foto(
        "filtros", _clave(filtros), lambda hoy, memo: servicio.get_filter_values(filtros, hoy=hoy, memo=memo)
    )


def _vistas_base() -> list[dict]:
    """Lo que se pide al abrir la pagina: todos los mandantes, cada mandante solo e Itau Vencida con Medible."""
    vistas = [{}] + [{"mandante": [m]} for m in servicio.SEGMENTACION]
    vistas += [{"mandante": [servicio.MANDANTE_MEDIBLE], "medible": [v]} for v in servicio.MEDIBLE_VALORES]
    return vistas


def construir_foto(motivo: str = "") -> bool:
    """Arma la foto de hoy y reemplaza la vigente al terminar. False si ya habia un armado en curso."""
    global _foto
    if not _armando.acquire(blocking=False):
        return False
    inicio = _time.perf_counter()
    try:
        hoy = date.today()
        nueva = _vacia(hoy)
        memo = nueva["combinaciones"]
        with _lock:
            anterior = copy.deepcopy(_foto) if _foto else _vacia(hoy)
        # Base + combinaciones pedidas en la foto anterior (las mas usadas primero).
        extra = sorted(anterior["usos"], key=lambda k: -anterior["usos"][k])[:MAX_EXTRA]
        vistas = [_clave(_normalizar(v, CAMPOS_DASHBOARD)) for v in _vistas_base()]
        filtros = [_clave(_normalizar(v, CAMPOS_FILTROS)) for v in _vistas_base()]
        vistas += [k for k in extra if k in anterior["vistas"] and k not in vistas]
        filtros += [k for k in extra if k in anterior["filtros"] and k not in filtros]
        for seccion, claves, calcular in (
            ("filtros", filtros, servicio.get_filter_values),
            ("vistas", vistas, servicio.get_dashboard),
        ):
            for clave in dict.fromkeys(claves):
                try:
                    nueva[seccion][clave] = calcular(json.loads(clave), hoy=hoy, memo=memo)
                    nueva["usos"][clave] = anterior["usos"].get(clave, 0)
                except Exception as exc:  # una vista que falla no detiene la foto
                    logger.warning("Foto KPI: no se pudo calcular %s %s: %s", seccion, clave, exc)
        nueva["fecha_hora"] = datetime.now().isoformat(timespec="seconds")
        with _lock:
            _foto = nueva
        _guardar(nueva)
        logger.info(
            "Foto KPI Operacional lista (%s): %s vistas en %.0fs",
            motivo or "manual", len(nueva["vistas"]), _time.perf_counter() - inicio,
        )
        # Las paginas abiertas consultan la version de datos y piden de nuevo.
        import datos_version

        datos_version.VERSION += 1
        return True
    finally:
        _armando.release()


def recalcular_en_segundo_plano(motivo: str) -> bool:
    """Lanza construir_foto en un hilo. False si ya habia un armado en curso."""
    if _armando.locked():
        return False
    threading.Thread(target=construir_foto, args=(motivo,), name="kpi_foto_armado", daemon=True).start()
    return True


def _guardar(foto: dict) -> None:
    try:
        ARCHIVO.parent.mkdir(parents=True, exist_ok=True)
        with _lock:
            # combinaciones es el memo del servicio: ademas de las filas por periodo trae claves compuestas (tuplas, p. ej.
            # fechas_datos) que JSON no admite y cuyos valores son fechas. No se guardan: se recalculan al pedirlas.
            combinaciones = {k: v for k, v in foto["combinaciones"].items() if isinstance(k, str)}
            texto = json.dumps({**foto, "combinaciones": combinaciones}, ensure_ascii=False, default=str)
        temporal = ARCHIVO.with_suffix(".tmp")
        temporal.write_text(texto, encoding="utf-8")
        temporal.replace(ARCHIVO)
    except Exception as exc:
        logger.warning("Foto KPI: no se pudo guardar %s: %s", ARCHIVO, exc)


def _cargar() -> None:
    global _foto
    try:
        foto = json.loads(ARCHIVO.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return
    except Exception as exc:
        logger.warning("Foto KPI: no se pudo leer %s: %s", ARCHIVO, exc)
        return
    if foto.get("fecha_hora") and foto.get("hoy"):
        with _lock:
            _foto = foto
        logger.info("Foto KPI Operacional cargada del disco (%s)", foto["fecha_hora"])


def toca_armar(ahora: datetime, foto: dict | None) -> bool:
    """Hay que armar la foto si no hay ninguna lista, o si ya son las HORA y la vigente no es de hoy."""
    if not foto or not foto.get("fecha_hora"):
        return True
    return ahora.time() >= HORA and foto.get("hoy") != ahora.date().isoformat()


def _ciclo() -> None:
    _cargar()
    while True:
        with _lock:
            foto = _foto
        if toca_armar(datetime.now(), foto) and not _armando.locked():
            try:
                construir_foto("diaria" if foto and foto.get("fecha_hora") else "inicio")
            except Exception as exc:
                logger.warning("Foto KPI: fallo el armado: %s", exc)
        _time.sleep(INTERVALO)


def iniciar() -> None:
    if os.getenv("KPI_FOTO", "1").strip().lower() in ("0", "false", "no"):
        return
    threading.Thread(target=_ciclo, name="kpi_foto", daemon=True).start()

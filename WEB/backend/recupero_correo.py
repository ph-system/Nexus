"""Lo comun de los recuperos que llegan por correo (recupero_tanner.py y recupero_sc.py)."""
from __future__ import annotations

import logging
import os
import threading
import time
import unicodedata
from collections.abc import Callable
from datetime import date, datetime, timedelta
from datetime import time as hora_del_dia
from decimal import Decimal

from database import load_env_files


logger = logging.getLogger("uvicorn.error")

REINTENTO = 10 * 60  # segundos, si Graph o la base no responden
ESPERA = 60  # segundos entre miradas al reloj (no consulta el buzon)


class CorreoInvalido(Exception):
    """El correo (o su archivo) no se puede usar."""


def normal(value: object) -> str:
    """Sin tildes, en mayusculas y con un solo espacio entre palabras."""
    texto = unicodedata.normalize("NFKD", str(value if value is not None else "")).encode("ascii", "ignore").decode()
    return " ".join(texto.upper().split())


def remitente(correo: dict) -> str:
    return (((correo.get("from") or {}).get("emailAddress") or {}).get("address") or "").lower()


def recibido(correo: dict) -> datetime:
    """Hora local, como las demas fechas de la base."""
    return datetime.fromisoformat(correo["receivedDateTime"].replace("Z", "+00:00")).astimezone().replace(tzinfo=None)


def meses_vigentes(hoy: date) -> tuple[date, list[str]]:
    """Desde cuando buscar correos (inicio del mes anterior) y los periodos que se esperan (anterior y actual)."""
    inicio = hoy.replace(day=1)
    anterior = (inicio - timedelta(days=1)).replace(day=1)
    return anterior, [f"{anterior:%Y-%m}", f"{inicio:%Y-%m}"]


def actualizar_meta(cur, cartera: str, periodo: str, valor: Decimal, origen: str) -> int:
    """Logro de recupero de la cartera, solo si cambio. No crea metas. Devuelve cuantas filas cambio.
    No toca un logro que ingreso una persona en la web (actualizado_por con usuario): ese es el cierre del mes."""
    cur.execute(
        """
        UPDATE dbo.procuradores_metas
        SET logro_manual = ?, actualizado_por = NULL, actualizado_en = SYSDATETIME()
        WHERE periodo = ? AND cartera = ? AND variable = 'recupero'
          AND actualizado_por IS NULL
          AND (logro_manual IS NULL OR logro_manual <> ?)
        """,
        (valor, periodo, cartera, valor),
    )
    cambiadas = max(cur.rowcount, 0)
    if cambiadas:
        logger.info("recupero %s: %s = %s MM$ ('%s')", cartera, periodo, valor, origen)
    return cambiadas


def programada(ahora: datetime, hora: hora_del_dia) -> datetime:
    """Ultima pasada que correspondia hasta ahora: hoy a la hora, o ayer si todavia no es la hora."""
    hoy = datetime.combine(ahora.date(), hora)
    return hoy if ahora >= hoy else hoy - timedelta(days=1)


def _ciclo(nombre: str, hora: hora_del_dia, cargar: Callable[[], object]) -> None:
    hecha: datetime | None = None
    while True:
        espera = ESPERA
        pendiente = programada(datetime.now(), hora)
        if hecha != pendiente:
            try:
                cargar()
                hecha = pendiente
            except Exception as exc:  # la pasada del dia no se da por hecha hasta que resulta
                logger.warning("%s: %s", nombre, exc)
                espera = REINTENTO
        time.sleep(espera)


def iniciar(nombre: str, hora: hora_del_dia, cargar: Callable[[], object]) -> None:
    """Corre cargar() al iniciar (por si el backend estaba apagado) y despues una vez al dia a la hora. Se apaga con
    NOMBRE=0 en el entorno."""
    load_env_files()
    if os.getenv(nombre.upper(), "1").strip().lower() in ("0", "false", "no"):
        return
    threading.Thread(target=_ciclo, args=(nombre, hora, cargar), name=nombre, daemon=True).start()

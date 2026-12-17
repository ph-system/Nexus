"""Copia diaria de la asignacion de Tanner, Forum y Veritus desde el CRM 3.0 (tabla documento) -> dbo.tmp_documento_crm.

El CRM guarda solo la asignacion del dia: cada carga pisa la anterior (lo que sigue asignado queda en ALTA con la fecha
de esa carga y lo que salio, en BAJA con la de la ultima en que vino). El KPI Operacional mide el mes completo, asi que
aqui se guardan fotos y el SP (SQL/007) cuenta todas las operaciones vistas en el mes.

Un hilo revisa el CRM cada INTERVALO segundos y guarda la foto solo si cambio. Cada foto lleva:
  - las operaciones en ALTA, y
  - las BAJA del mes, para no perder las que entraron y salieron con el backend apagado.

Diferencias entre carteras:
  - Tanner se recarga a diario: su foto es del dia de la ultima carga (los primeros dias del mes el CRM aun tiene la
    asignacion del mes anterior).
  - Forum y Veritus se cargan de a partes y siguen en ALTA: su foto es del dia de la copia, y solo se guarda otra si
    algo cambio desde la ultima del mes (Veritus son 20 mil operaciones).

Solo lee el CRM. Se apaga con DOCUMENTO_CRM=0 en el entorno. Desde WEB/backend:
    python documento_crm.py --dry-run    # muestra lo que guardaria
    python documento_crm.py --forzar     # guarda aunque las activas hayan bajado a menos de la mitad
"""
from __future__ import annotations

import argparse
import logging
import os
import threading
import time
from collections import Counter
from datetime import date, datetime, timedelta

from database import get_connection, load_env_files


logger = logging.getLogger("uvicorn.error")

TANNER, FORUM, VERITUS = 519, 574, 575
CARTERAS = {TANNER: "TANNER", FORUM: "FORUM", VERITUS: "VERITUS"}
RECARGA_DIARIA = {TANNER}
VIGENTE, CASTIGO, SIN_CLASIFICAR = "VIGENTE", "CASTIGO", "SIN CLASIFICAR"

INTERVALO = 15 * 60  # segundos entre revisiones
CARGA_QUIETA = timedelta(minutes=10)  # una carga del CRM mas reciente que esto puede estar a medias
CAIDA_MINIMA = 0.5  # activas / activas de la foto anterior: con menos que esto no se guarda

COLUMNAS = (
    "fecha_foto", "crm_cartera", "operacion", "periodo", "rut", "cartera", "saldo", "dias_mora", "estado_gestion",
    "fecha_carga_crm", "codigo_producto", "nombre_producto", "estado_juicio", "estudio",
)


class FotoInvalida(Exception):
    """La asignacion del CRM no se puede usar todavia."""


def _crm():
    import pymysql  # solo lo usa esta copia: si falta el paquete, el resto del backend sigue funcionando

    load_env_files()
    faltan = [n for n in ("DB3_HOST", "DB3_USER", "DB3_PASSWORD", "DB3_NAME") if not os.getenv(n)]
    if faltan:
        raise RuntimeError("Faltan variables del CRM 3.0 en .env: " + ", ".join(faltan))
    return pymysql.connect(
        host=os.getenv("DB3_HOST"),
        port=int(os.getenv("DB3_PORT") or 3306),
        user=os.getenv("DB3_USER"),
        password=os.getenv("DB3_PASSWORD"),
        database=os.getenv("DB3_NAME"),
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor,
        connect_timeout=30,
        read_timeout=120,
    )


def _texto(valor: object) -> str | None:
    return " ".join(str(valor if valor is not None else "").split()) or None


def clasificar(crm_cartera: int, codigo: str | None, estado_juicio: str | None) -> str:
    """Vigente o Castigo de una operacion."""
    if crm_cartera == VERITUS:  # cartera castigada completa
        return CASTIGO
    codigo = (codigo or "").upper()
    if crm_cartera == TANNER:
        # codigoProducto trae el estado de cobranza: CASTIGO, o NO RECUPERADO / CONTENIDO / BAJA90 / ... en las vigentes.
        return CASTIGO if codigo == "CASTIGO" else VIGENTE
    if "VIGENTE" in codigo:  # Dual Vigente
        return VIGENTE
    # Dual castigo, Castigo Juicio; sin codigo, por el estado del juicio (Propuesta Castigo Juicio).
    if "CASTIGO" in codigo or (not codigo and "CASTIGO" in (estado_juicio or "").upper()):
        return CASTIGO
    return SIN_CLASIFICAR


def leer(cur, crm_cartera: int, hoy: date) -> list[dict]:
    """Foto de la cartera en el CRM, lista para guardar."""
    cur.execute(
        "SELECT COUNT(*) AS activas, MAX(fechaCarga) AS carga, NOW() AS ahora FROM documento "
        "WHERE idCartera = %s AND estadoGestion = 'ALTA'",
        (crm_cartera,),
    )
    estado = cur.fetchone()
    if not estado["activas"] or estado["carga"] is None:
        raise FotoInvalida("el CRM no tiene operaciones activas")
    if estado["ahora"] - estado["carga"] < CARGA_QUIETA:
        raise FotoInvalida("la carga del CRM puede estar en curso")

    foto = estado["carga"].date() if crm_cartera in RECARGA_DIARIA else hoy
    # BAJA del mes: en Tanner, las que vinieron en alguna carga del mes; en las demas, las dadas de baja en el mes.
    fecha_baja = "fechaCarga" if crm_cartera in RECARGA_DIARIA else "fechaActualizacionCarga"
    cur.execute(
        f"""
        SELECT nroDocumento, rut, deudaTotal, diasMora, estadoGestion, fechaCarga, codigoProducto, nombreProducto, ad4, ad12
        FROM documento
        WHERE idCartera = %s AND (estadoGestion = 'ALTA' OR (estadoGestion = 'BAJA' AND {fecha_baja} >= %s))
        ORDER BY (estadoGestion = 'ALTA'), fechaCarga, idRegistro
        """,
        (crm_cartera, foto.replace(day=1)),
    )
    filas: dict[str, dict] = {}
    for r in cur.fetchall():
        operacion = _texto(r["nroDocumento"])
        if not operacion or not r["rut"]:
            continue
        codigo, juicio, estudio = _texto(r["codigoProducto"]), _texto(r["ad4"]), _texto(r["ad12"])
        if crm_cartera == VERITUS:  # ahi ad4 y ad12 traen otros datos
            juicio = estudio = None
        # Una operacion repetida vale una vez: la activa y mas reciente (viene al final).
        filas[operacion] = {
            "fecha_foto": foto, "crm_cartera": crm_cartera, "operacion": operacion, "periodo": f"{foto:%Y-%m}",
            "rut": int(r["rut"]), "cartera": clasificar(crm_cartera, codigo, juicio), "saldo": r["deudaTotal"],
            "dias_mora": r["diasMora"], "estado_gestion": r["estadoGestion"], "fecha_carga_crm": r["fechaCarga"],
            "codigo_producto": codigo, "nombre_producto": _texto(r["nombreProducto"]), "estado_juicio": juicio,
            "estudio": estudio,
        }
    return list(filas.values())


def _huella(filas) -> set[tuple]:
    """Lo que identifica una foto: si es igual a la guardada no se vuelve a escribir (dispararia un recalculo)."""
    return {
        (f["operacion"], f["rut"], f["cartera"], int(f["saldo"] or 0), f["estado_gestion"], f["estado_juicio"])
        for f in filas
    }


def guardar(filas: list[dict], forzar: bool = False) -> int:
    """Reemplaza la foto de esa cartera y dia, todo o nada. Devuelve las filas guardadas (0 = no habia cambios)."""
    foto, crm_cartera = filas[0]["fecha_foto"], filas[0]["crm_cartera"]
    clave = (foto.isoformat(), crm_cartera)
    activas = sum(f["estado_gestion"] == "ALTA" for f in filas)
    with get_connection() as cn:
        cur = cn.cursor()
        try:
            # Dos backends abiertos a la vez no guardan la misma foto al mismo tiempo.
            cur.execute(
                "SET NOCOUNT ON; DECLARE @r INT; EXEC @r = sp_getapplock @Resource = 'documento_crm', "
                "@LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 30000; SELECT @r;"
            )
            if cur.fetchval() < 0:
                raise FotoInvalida("otra copia esta en curso")
            cur.execute(
                "SELECT operacion, rut, cartera, saldo, estado_gestion, estado_juicio FROM dbo.tmp_documento_crm "
                "WHERE crm_cartera = ? AND fecha_foto = " + (
                    "?" if crm_cartera in RECARGA_DIARIA
                    else "(SELECT MAX(fecha_foto) FROM dbo.tmp_documento_crm WHERE crm_cartera = ? AND periodo = ?)"
                ),
                (crm_cartera, foto.isoformat()) if crm_cartera in RECARGA_DIARIA
                else (crm_cartera, crm_cartera, filas[0]["periodo"]),
            )
            columnas = [c[0] for c in cur.description]
            if _huella(dict(zip(columnas, r)) for r in cur.fetchall()) == _huella(filas):
                cn.rollback()
                return 0
            previas = cur.execute(
                "SELECT COUNT(*) FROM dbo.tmp_documento_crm WHERE crm_cartera = ? AND estado_gestion = 'ALTA' AND "
                "fecha_foto = (SELECT MAX(fecha_foto) FROM dbo.tmp_documento_crm WHERE crm_cartera = ?)",
                (crm_cartera, crm_cartera),
            ).fetchval()
            if previas and activas < previas * CAIDA_MINIMA and not forzar:
                raise FotoInvalida(f"las activas bajaron de {previas} a {activas}; revisar y usar --forzar si es correcto")
            cur.execute("DELETE FROM dbo.tmp_documento_crm WHERE fecha_foto = ? AND crm_cartera = ?", clave)
            cur.fast_executemany = True
            cur.executemany(
                f"INSERT INTO dbo.tmp_documento_crm ({', '.join(COLUMNAS)}) VALUES ({', '.join('?' * len(COLUMNAS))})",
                [tuple(v.isoformat() if type(v) is date else v for v in (f[c] for c in COLUMNAS)) for f in filas],
            )
            cn.commit()
        except Exception:
            cn.rollback()
            raise
    return len(filas)


def copiar(forzar: bool = False, dry_run: bool = False) -> dict[int, int]:
    """Copia las carteras. Una que no se puede usar no detiene a las demas."""
    resultado: dict[int, int] = {}
    cn = _crm()
    try:
        with cn.cursor() as cur:
            cur.execute("SET SESSION TRANSACTION READ ONLY")
            for crm_cartera, nombre in CARTERAS.items():
                try:
                    filas = leer(cur, crm_cartera, date.today())
                    resultado[crm_cartera] = len(filas) if dry_run else guardar(filas, forzar)
                except FotoInvalida as exc:
                    logger.warning("documento_crm: %s no se copio: %s", nombre, exc)
                    continue
                if dry_run:
                    conteo = Counter((f["cartera"], f["estado_gestion"]) for f in filas)
                    print(f"{nombre} foto {filas[0]['fecha_foto']}: {len(filas)} operaciones, {dict(conteo)}, "
                          f"{sum(int(f['saldo'] or 0) for f in filas) / 1e6:,.1f} MM$")
                elif resultado[crm_cartera]:
                    logger.info("documento_crm: %s al %s, %s operaciones", nombre, filas[0]["fecha_foto"], len(filas))
    finally:
        cn.close()
    return resultado


def _ciclo() -> None:
    while True:
        try:
            copiar()
        except Exception as exc:  # el CRM o la base no responden: se reintenta en la proxima vuelta
            logger.warning("documento_crm: %s", exc)
        time.sleep(INTERVALO)


def iniciar() -> None:
    load_env_files()
    if os.getenv("DOCUMENTO_CRM", "1").strip().lower() in ("0", "false", "no"):
        return
    threading.Thread(target=_ciclo, name="documento_crm", daemon=True).start()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Copia la asignacion de Tanner, Forum y Veritus desde el CRM 3.0")
    parser.add_argument("--dry-run", action="store_true", help="Muestra lo que guardaria, sin guardar")
    parser.add_argument("--forzar", action="store_true", help="Guarda aunque las activas hayan bajado a menos de la mitad")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    inicio = datetime.now()
    guardado = copiar(forzar=args.forzar, dry_run=args.dry_run)
    if not args.dry_run:
        print({CARTERAS[c]: n for c, n in guardado.items()}, f"en {(datetime.now() - inicio).total_seconds():.1f}s")

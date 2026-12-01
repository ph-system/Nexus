"""Recupero de Tanner desde el correo: detalle de pagos y logro de recupero castigo de procuradores.

A diario llega al buzon un correo con el recupero de Tanner y dos Excel: vigente y castigo. Un hilo revisa el buzon
una vez al dia (HORA; y al iniciar, para ponerse al dia si el backend estaba apagado) y guarda:
  - dbo.tmp_tanner_recupero: una fila por pago de PHOENIX, con tipo CASTIGO o VIGENTE segun el nombre del archivo.
  - dbo.procuradores_metas: solo el castigo (MM$), como logro de la meta TANNER / recupero del mes.

Reglas:
  - Asunto: contiene "recupero" y "tanner" (llega como "Recupero Tanner ..." y "Recupero Vigente y Castigo TANNER ...").
  - Los archivos traen todas las empresas: se toma solo Gestor = PHOENIX.
  - Son acumulados del mes: por tipo y periodo vale el correo mas nuevo, que reemplaza al anterior.
  - El mes sale del archivo, no de la fecha del correo (los primeros dias llega el cierre del mes anterior): en
    castigo, de la columna Periodo; en vigente, de FECHA_PAGO.
  - Un archivo que no se puede leer bien no se usa: queda el aviso en el log y vale el correo anterior. Los dos
    archivos son independientes: si falla uno, el otro se carga igual.

Solo lee el buzon. No crea metas: si las del mes aun no estan cargadas, la pasada del dia siguiente las completa.
El trigger de datos_version sobre procuradores_metas renueva la cache y las paginas abiertas.

Se apaga con RECUPERO_TANNER=0 en el entorno. Para ver que guardaria, sin guardar:
    python recupero_tanner.py --dry-run
"""
from __future__ import annotations

import argparse
import logging
import os
import threading
import time
import unicodedata
import zipfile
from collections import Counter
from datetime import date, datetime, timedelta
from datetime import time as hora_del_dia
from decimal import ROUND_HALF_UP, Decimal
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from database import get_connection, load_env_files
from integrations.graph_mail import buscar_correos, descargar_adjunto, listar_adjuntos
from services.procuradores_service import RECUPERO_CORREO_DESDE


logger = logging.getLogger("uvicorn.error")

BUZON = "ctrejo@phoenixservice.cl"  # se cambia con RECUPERO_TANNER_BUZON
DOMINIO_REMITENTE = "@phoenixservice.cl"  # un correo de afuera con el mismo asunto no se considera
CARTERA, VARIABLE = "TANNER", "recupero"
GESTOR = "PHOENIX"
CASTIGO, VIGENTE = "CASTIGO", "VIGENTE"
# Columnas de cada archivo (sin tildes, en mayusculas). Las de OBLIGATORIAS no pueden faltar.
COLUMNAS = {
    CASTIGO: {"mes": "PERIODO", "operacion": "ID DEL CREDITO (T)", "monto": "MONTO DEL PAGO (NL)", "gestor": "GESTOR",
              "tipo_pago": "TIPO DE PAGO (CK)", "canal_venta": "CANAL_VENTA"},
    VIGENTE: {"mes": "FECHA_PAGO", "operacion": "ID_CREDITO", "monto": "MONTO", "gestor": "GESTOR",
              "canal_pago": "CANAL_PAGO", "rut": "RUT", "dv": "DV"},
}
OBLIGATORIAS = ("mes", "operacion", "monto", "gestor")
CAMPOS = ("operacion", "monto", "fecha_pago", "tipo_pago", "canal_pago", "canal_venta", "rut", "dv", "gestor")
HORA = hora_del_dia(11, 0)  # una vez al dia; un correo que llega despues se toma al dia siguiente
REINTENTO = 10 * 60  # segundos, si Graph o la base no responden
ESPERA = 60  # segundos entre miradas al reloj (no consulta el buzon)
TAMANO_MAXIMO = 10 * 1024 * 1024  # bytes; el mas grande (vigente) pesa unos 400 KB
CENTESIMA = Decimal("0.01")


class ArchivoInvalido(Exception):
    """El correo no trae un archivo que se pueda usar."""


def _normal(value: object) -> str:
    texto = unicodedata.normalize("NFKD", str(value if value is not None else "")).encode("ascii", "ignore").decode()
    return " ".join(texto.upper().split())


def _periodo(value: object) -> str | None:
    """202611 -> '2026-11'. None si la fila no trae periodo (la vacia y la de filtros aplicados del final)."""
    texto = str(int(value)) if isinstance(value, float) and value.is_integer() else str(value or "").strip()
    if len(texto) != 6 or not texto.isdigit() or not 1 <= int(texto[4:]) <= 12:
        return None
    return f"{texto[:4]}-{texto[4:]}"


def _mes(tipo: str, value: object) -> str | None:
    if tipo == CASTIGO:
        return _periodo(value)
    return f"{value:%Y-%m}" if isinstance(value, date) else None  # datetime tambien es date


def _texto(value: object) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split()) or None


def _pago(tipo: str, dato: dict) -> dict:
    operacion, rut, dv = _texto(dato["operacion"]), _texto(dato.get("rut")), _texto(dato.get("dv"))
    if not operacion:
        raise ArchivoInvalido(f"pago de {GESTOR} sin operacion")
    fecha = dato["mes"] if tipo == VIGENTE else None
    return {
        "operacion": operacion,
        "monto": Decimal(str(dato["monto"])).quantize(CENTESIMA, ROUND_HALF_UP),
        "fecha_pago": fecha.date() if isinstance(fecha, datetime) else fecha,
        "tipo_pago": _texto(dato.get("tipo_pago")),
        "canal_pago": _texto(dato.get("canal_pago")),
        "canal_venta": _texto(dato.get("canal_venta")),
        "rut": int(rut) if rut and rut.isdigit() else None,
        "dv": dv.upper()[:1] if dv else None,
        "gestor": GESTOR,
    }


def leer_archivo(tipo: str, contenido: bytes) -> dict[str, list[dict]]:
    """{periodo: pagos de PHOENIX}. Un periodo sin pagos de PHOENIX no aparece."""
    try:
        filas = load_workbook(BytesIO(contenido), data_only=True).worksheets[0].iter_rows(values_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, IndexError, ValueError) as exc:
        raise ArchivoInvalido(f"no es un Excel legible ({exc})") from exc

    titulos = [_normal(c) for c in next(filas, ())]
    faltan = [COLUMNAS[tipo][campo] for campo in OBLIGATORIAS if COLUMNAS[tipo][campo] not in titulos]
    if faltan:
        raise ArchivoInvalido("faltan columnas: " + ", ".join(faltan))
    indice = {campo: titulos.index(titulo) for campo, titulo in COLUMNAS[tipo].items() if titulo in titulos}

    meses: Counter = Counter()  # pagos por mes, de todas las empresas
    pagos: dict[str, list[dict]] = {}
    for fila in filas:
        dato = {campo: fila[i] for campo, i in indice.items()}
        mes, monto = _mes(tipo, dato["mes"]), dato["monto"]
        if mes is None and monto is None:
            continue
        if mes is None or isinstance(monto, bool) or not isinstance(monto, (int, float)):
            raise ArchivoInvalido(f"fila con {COLUMNAS[tipo]['mes']} o monto invalido: {dato['mes']!r} / {monto!r}")
        meses[mes] += 1
        if _normal(dato["gestor"]) == GESTOR:
            pagos.setdefault(mes, []).append(_pago(tipo, dato))

    if not meses:
        raise ArchivoInvalido("no trae pagos")
    if tipo == VIGENTE and len(meses) > 1:
        # El archivo es de un mes: un pago suelto de otro mes no debe reemplazar el detalle completo de ese mes.
        principal = meses.most_common(1)[0][0]
        logger.warning("recupero_tanner: el vigente trae varios meses %s, se toma como %s", dict(meses), principal)
        todos = [pago for lista in pagos.values() for pago in lista]
        pagos = {principal: todos} if todos else {}
    negativos = [periodo for periodo, lista in pagos.items() if sum(p["monto"] for p in lista) < 0]
    if negativos:
        raise ArchivoInvalido(f"el recupero de {GESTOR} es negativo en {', '.join(negativos)}")
    return pagos


def es_correo_recupero(correo: dict) -> bool:
    asunto = _normal(correo.get("subject"))
    remitente = ((correo.get("from") or {}).get("emailAddress") or {}).get("address") or ""
    return "RECUPERO" in asunto and "TANNER" in asunto and remitente.lower().endswith(DOMINIO_REMITENTE)


def tipo_archivo(nombre: str) -> str | None:
    """CASTIGO o VIGENTE segun el nombre. El vigente llega como 'Recupero_Vigente' o 'Recupero Tanner dd-mm' (a
    secas). None = otro archivo, no se usa."""
    nombre = _normal(nombre)
    if not nombre.endswith(".XLSX") or ("CASTIGO" in nombre and "VIGENTE" in nombre):
        return None
    if "CASTIGO" in nombre:
        return CASTIGO
    return VIGENTE if "VIGENTE" in nombre or ("RECUPERO" in nombre and "TANNER" in nombre) else None


# Correos ya leidos (por id), para no volver a descargarlos en cada pasada. Un error de red no se guarda.
_leidos: dict[str, dict[tuple[str, str], dict]] = {}


def _leer_correo(buzon: str, correo: dict) -> dict[tuple[str, str], dict]:
    """{(tipo, periodo): {pagos, archivo, asunto, recibido}} del correo."""
    if correo["id"] in _leidos:
        return _leidos[correo["id"]]
    adjuntos = listar_adjuntos(buzon, correo["id"])
    recibido = datetime.fromisoformat(correo["receivedDateTime"].replace("Z", "+00:00")).astimezone()
    recibido = recibido.replace(tzinfo=None)  # hora local, como las demas fechas de la base
    salida: dict[tuple[str, str], dict] = {}
    for tipo in (CASTIGO, VIGENTE):
        archivos = [a for a in adjuntos if tipo_archivo(a.get("name") or "") == tipo]
        try:
            if len(archivos) != 1:
                raise ArchivoInvalido(f"trae {len(archivos)} archivos (se espera 1)")
            if archivos[0].get("size", 0) > TAMANO_MAXIMO:
                raise ArchivoInvalido(f"{archivos[0]['name']} es demasiado grande")
            pagos = leer_archivo(tipo, descargar_adjunto(buzon, correo["id"], archivos[0]["id"]))
        except ArchivoInvalido as exc:
            logger.warning("recupero_tanner: no se usa %s de '%s' (%s): %s", tipo, correo["subject"], recibido, exc)
            continue
        if not pagos:
            logger.warning("recupero_tanner: %s de '%s' no trae pagos de %s", tipo, correo["subject"], GESTOR)
        for periodo, lista in pagos.items():
            salida[(tipo, periodo)] = {
                "pagos": lista,
                "archivo": archivos[0]["name"],
                "asunto": correo["subject"],
                "recibido": recibido,
            }
    _leidos[correo["id"]] = salida
    return salida


def _valor(pagos: list[dict]) -> Decimal:
    """Suma de los pagos en MM$."""
    return (sum(p["monto"] for p in pagos) / 1_000_000).quantize(CENTESIMA, ROUND_HALF_UP)


def obtener_recupero(hoy: date | None = None) -> dict[tuple[str, str], dict]:
    """{(tipo, periodo): archivo} del correo mas nuevo que trae cada tipo y periodo, desde RECUPERO_CORREO_DESDE."""
    load_env_files()
    buzon = os.getenv("RECUPERO_TANNER_BUZON", "").strip() or BUZON
    inicio_mes = (hoy or date.today()).replace(day=1)
    desde = (inicio_mes - timedelta(days=1)).replace(day=1)
    esperados = {
        (tipo, periodo)
        for tipo in (CASTIGO, VIGENTE)
        for periodo in (f"{desde:%Y-%m}", f"{inicio_mes:%Y-%m}")
        if periodo >= RECUPERO_CORREO_DESDE
    }

    salida: dict[tuple[str, str], dict] = {}
    for correo in buscar_correos(buzon, desde, "tanner"):  # del mas nuevo al mas antiguo
        if not es_correo_recupero(correo):
            continue
        for clave, archivo in _leer_correo(buzon, correo).items():
            if clave[1] >= RECUPERO_CORREO_DESDE:
                salida.setdefault(clave, archivo)
        if esperados <= salida.keys():
            break
    return salida


def _guardar_detalle(cur, tipo: str, periodo: str, archivo: dict) -> int:
    """Reemplaza los pagos del periodo y tipo si el correo es mas nuevo que el guardado. Devuelve cuantos guardo."""
    guardado = cur.execute(
        "SELECT MAX(correo_recibido) FROM dbo.tmp_tanner_recupero WITH (UPDLOCK, HOLDLOCK) WHERE periodo = ? AND tipo = ?",
        (periodo, tipo),
    ).fetchval()
    if guardado is not None and archivo["recibido"] <= guardado:
        return 0
    cur.execute("DELETE FROM dbo.tmp_tanner_recupero WHERE periodo = ? AND tipo = ?", (periodo, tipo))
    cur.executemany(
        f"""
        INSERT INTO dbo.tmp_tanner_recupero (periodo, tipo, archivo, correo_recibido, {', '.join(CAMPOS)})
        VALUES (?, ?, ?, ?, {', '.join('?' * len(CAMPOS))})
        """,
        [(periodo, tipo, archivo["archivo"], archivo["recibido"], *(p[c] for c in CAMPOS)) for p in archivo["pagos"]],
    )
    return len(archivo["pagos"])


def guardar(recupero: dict[tuple[str, str], dict]) -> tuple[int, int]:
    """Guarda el detalle y actualiza las metas cuyo valor cambio, todo o nada. Devuelve (pagos, metas)."""
    pagos = metas = 0
    with get_connection() as cn:
        cur = cn.cursor()
        try:
            for (tipo, periodo), archivo in recupero.items():
                nuevos = _guardar_detalle(cur, tipo, periodo, archivo)
                pagos += nuevos
                if nuevos:
                    logger.info("recupero_tanner: %s %s, %s pagos ('%s')", tipo, periodo, nuevos, archivo["archivo"])
                if tipo != CASTIGO:
                    continue
                valor = _valor(archivo["pagos"])
                cur.execute(
                    """
                    UPDATE dbo.procuradores_metas
                    SET logro_manual = ?, actualizado_por = NULL, actualizado_en = SYSDATETIME()
                    WHERE periodo = ? AND cartera = ? AND variable = ?
                      AND (logro_manual IS NULL OR logro_manual <> ?)
                    """,
                    (valor, periodo, CARTERA, VARIABLE, valor),
                )
                if cur.rowcount > 0:
                    metas += cur.rowcount
                    logger.info("recupero_tanner: %s = %s MM$ ('%s')", periodo, valor, archivo["asunto"])
            cn.commit()
        except Exception:
            cn.rollback()
            raise
    return pagos, metas


def _programada(ahora: datetime) -> datetime:
    """Ultima pasada que correspondia hasta ahora: hoy a la HORA, o ayer si todavia no es la hora."""
    hoy = datetime.combine(ahora.date(), HORA)
    return hoy if ahora >= hoy else hoy - timedelta(days=1)


def _ciclo() -> None:
    hecha: datetime | None = None
    while True:
        espera = ESPERA
        pendiente = _programada(datetime.now())
        if hecha != pendiente:
            try:
                guardar(obtener_recupero())
                hecha = pendiente
            except Exception as exc:  # la pasada del dia no se da por hecha hasta que resulta
                logger.warning("recupero_tanner: %s", exc)
                espera = REINTENTO
        time.sleep(espera)


def iniciar() -> None:
    load_env_files()
    if os.getenv("RECUPERO_TANNER", "1").strip().lower() in ("0", "false", "no"):
        return
    threading.Thread(target=_ciclo, name="recupero_tanner", daemon=True).start()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Carga el recupero de Tanner desde el correo")
    parser.add_argument("--dry-run", action="store_true", help="Muestra lo que guardaria, sin guardar")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    encontrado = obtener_recupero()
    for (clase, mes), item in sorted(encontrado.items()):
        print(f"{mes} {clase}: {len(item['pagos'])} pagos, {_valor(item['pagos'])} MM$ | {item['archivo']} | {item['recibido']}")
    if not encontrado:
        print("Sin recupero de Tanner en el correo.")
    if not args.dry_run:
        print("Pagos guardados: {}. Metas actualizadas: {}.".format(*guardar(encontrado)))

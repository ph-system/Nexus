"""Recupero judicial de Santander Consumer desde el correo: detalle de pagos y logro de recupero de procuradores.

Santander envia "Recupero judicial" al buzon (no todos los dias), con los datos en tablas dentro del cuerpo: el detalle
de PH.LEGAL por operacion y el resumen por gestor. Un hilo lo revisa una vez al dia (HORA; y al iniciar) y guarda:
  - dbo.tmp_sc_recupero_judicial: una fila por pago de PH.LEGAL.
  - dbo.procuradores_metas: la suma en MM$, sin decimales, como logro de SANTANDER CONSUMER / recupero, solo hasta
    RECUPERO_CORREO_HASTA (nov-2026). Desde dic-2026 ese logro se ingresa a mano y aqui solo se guarda el detalle.

Reglas:
  - Asunto con "recupero judicial", enviado por Santander. Los reenvios internos repiten el mismo dato y no se leen; las
    respuestas (RE:) tampoco: citan correos anteriores.
  - El mes sale del texto "recupero judicial al 30-11" (dia y mes del corte), no de la fecha del correo: el cierre llega
    el mes siguiente. Sin ese texto el correo no se usa.
  - Es acumulado del mes: por periodo vale el corte mas nuevo, que reemplaza al anterior.
  - Control: el detalle debe sumar lo mismo que PH.LEGAL en el resumen; si no, el correo no se usa.
  - En algunos correos (los de cierre) hay operaciones en notacion cientifica (6,50071E+11) y ese numero no se puede
    recuperar: se guarda como viene, con operacion_legible = 0. El monto es correcto.

Solo lee el buzon. Se apaga con RECUPERO_SC=0 en el entorno. Para ver que guardaria, sin guardar:
    python recupero_sc.py --dry-run
"""
from __future__ import annotations

import argparse
import logging
import os
import re
from datetime import date, datetime
from datetime import time as hora_del_dia
from decimal import ROUND_HALF_UP, Decimal
from html.parser import HTMLParser

import recupero_correo
from database import get_connection, load_env_files
from integrations.graph_mail import buscar_correos, leer_cuerpo
from recupero_correo import CorreoInvalido, normal, recibido, remitente
from services.procuradores_service import RECUPERO_CORREO_DESDE, SANTANDER, es_recupero_correo


logger = logging.getLogger("uvicorn.error")

BUZON = "cluco@phlegal.cl"  # se cambia con RECUPERO_SC_BUZON
DOMINIO_REMITENTE = "@santanderconsumer.cl"
ASUNTO = "recupero judicial"
GESTOR = "PH.LEGAL"
HORA = hora_del_dia(13, 0)  # los correos llegan entre las 10:00 y las 12:30
DIAS_CORTE = 45  # un corte mas antiguo que esto respecto del correo es un error de tipeo

_CORTE = re.compile(r"RECUPERO JUDICIAL (?:AL )?(\d{1,2})[-/](\d{1,2})(?!\d)")
_MONTO = re.compile(r"-?(\d+|\d{1,3}(\.\d{3})+)")


class _Tablas(HTMLParser):
    """Tablas del correo (tambien las anidadas) como listas de filas, y el texto que va fuera de las celdas."""

    def __init__(self) -> None:
        super().__init__()
        self.tablas: list[list[list[str]]] = []
        self.texto: list[str] = []
        self._abiertas: list[list[list[str]]] = []
        self._en_celda = False
        self._omitir = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("style", "script"):
            self._omitir += 1
        elif tag == "table":
            self.tablas.append([])
            self._abiertas.append(self.tablas[-1])
            self._en_celda = False
        elif tag == "tr" and self._abiertas:
            self._abiertas[-1].append([])
        elif tag in ("td", "th") and self._abiertas and self._abiertas[-1]:
            self._abiertas[-1][-1].append("")
            self._en_celda = True

    def handle_endtag(self, tag):
        if tag in ("style", "script"):
            self._omitir = max(self._omitir - 1, 0)
        elif tag == "table" and self._abiertas:
            self._abiertas.pop()
            self._en_celda = False
        elif tag in ("td", "th"):
            self._en_celda = False

    def handle_data(self, data):
        if self._omitir:
            return
        if self._en_celda:
            self._abiertas[-1][-1][-1] += data
        else:
            self.texto.append(data)


def _monto(texto: str) -> Decimal | None:
    limpio = texto.replace("$", "").replace(" ", "")
    return Decimal(limpio.replace(".", "")) if _MONTO.fullmatch(limpio) else None


def _corte(texto: str, llegada: date) -> date:
    """Fecha de corte del primer 'recupero judicial al dd-mm' (los de mas abajo son correos citados)."""
    match = _CORTE.search(normal(texto))
    if not match:
        raise CorreoInvalido("no dice 'recupero judicial al dd-mm'")
    dia, mes = int(match.group(1)), int(match.group(2))
    try:
        corte = date(llegada.year - (mes > llegada.month), mes, dia)
    except ValueError as exc:
        raise CorreoInvalido(f"fecha de corte invalida: {match.group(0)}") from exc
    if not 0 <= (llegada - corte).days <= DIAS_CORTE:
        raise CorreoInvalido(f"el corte {corte:%d-%m-%Y} no calza con un correo del {llegada:%d-%m-%Y}")
    return corte


def leer_correo(html: str, llegada: date) -> tuple[date, list[dict]]:
    """(fecha de corte, pagos de PH.LEGAL) del cuerpo del correo."""
    parser = _Tablas()
    parser.feed(html)
    parser.close()
    corte = _corte(" ".join(parser.texto), llegada)

    tablas = [[[" ".join(celda.split()) for celda in fila] for fila in tabla] for tabla in parser.tablas]
    detalles = [t for t in tablas if any(normal(c).startswith("DETALLES PARA SUMA") for f in t[:2] for c in f)]
    resumenes = [t for t in tablas if t and t[0] and normal(t[0][0]) == "ETIQUETAS DE FILA"]
    if len(detalles) != 1 or len(resumenes) != 1:
        raise CorreoInvalido(f"trae {len(detalles)} tablas de detalle y {len(resumenes)} de resumen (se espera 1 y 1)")

    cabeceras = [i for i, f in enumerate(detalles[0]) if [normal(c) for c in f[:3]] == ["OPERACION", "GESTOR", "SUMA TOTAL"]]
    if len(cabeceras) != 1:
        raise CorreoInvalido("el detalle no tiene las columnas OPERACION, GESTOR y Suma Total")
    pagos = []
    for fila in detalles[0][cabeceras[0] + 1:]:
        if len(fila) < 3 or normal(fila[1]) != GESTOR:
            continue
        monto = _monto(fila[2])
        if not fila[0] or monto is None:
            raise CorreoInvalido(f"fila con operacion o monto invalido: {fila[:3]}")
        pagos.append({"operacion": fila[0], "legible": bool(re.fullmatch(r"\d{9,}", fila[0])), "monto": monto})
    if not pagos:
        raise CorreoInvalido(f"el detalle no trae pagos de {GESTOR}")

    informado = [_monto(f[1]) for f in resumenes[0] if len(f) > 1 and normal(f[0]) == GESTOR]
    suma = sum(p["monto"] for p in pagos)
    if informado != [suma]:
        raise CorreoInvalido(f"el detalle suma {suma} y el resumen informa {informado}")
    if suma < 0:
        raise CorreoInvalido(f"el recupero de {GESTOR} es negativo")
    return corte, pagos


def es_correo_recupero(correo: dict) -> bool:
    asunto = normal(correo.get("subject"))
    if "RECUPERO JUDICIAL" not in asunto or not remitente(correo).endswith(DOMINIO_REMITENTE):
        return False
    return not re.match(r"(\[EXT\] ?)?RE:", asunto)


# Correos ya leidos (por id), para no volver a pedirlos en cada pasada. None = no se usa. Un error de red no se guarda.
_leidos: dict[str, dict | None] = {}


def _leer(buzon: str, correo: dict) -> dict | None:
    if correo["id"] not in _leidos:
        llegada = recibido(correo)
        html = leer_cuerpo(buzon, correo["id"])
        try:
            corte, pagos = leer_correo(html, llegada.date())
            _leidos[correo["id"]] = {"corte": corte, "recibido": llegada, "asunto": correo["subject"], "pagos": pagos}
        except CorreoInvalido as exc:
            logger.warning("recupero_sc: no se usa '%s' (%s): %s", correo["subject"], llegada, exc)
            _leidos[correo["id"]] = None
    return _leidos[correo["id"]]


def _valor(pagos: list[dict]) -> Decimal:
    """Suma de los pagos en MM$, sin decimales (decision de la usuaria)."""
    return (sum(p["monto"] for p in pagos) / 1_000_000).quantize(Decimal(1), ROUND_HALF_UP)


def obtener_recupero(hoy: date | None = None) -> dict[str, dict]:
    """{periodo: correo} con el corte mas nuevo de cada periodo, desde RECUPERO_CORREO_DESDE."""
    load_env_files()
    buzon = os.getenv("RECUPERO_SC_BUZON", "").strip() or BUZON
    desde, _ = recupero_correo.meses_vigentes(hoy or date.today())
    salida: dict[str, dict] = {}
    for correo in buscar_correos(buzon, desde, ASUNTO, con_adjuntos=False):
        dato = _leer(buzon, correo) if es_correo_recupero(correo) else None
        if not dato or f"{dato['corte']:%Y-%m}" < RECUPERO_CORREO_DESDE[SANTANDER]:
            continue
        previo = salida.setdefault(f"{dato['corte']:%Y-%m}", dato)
        if (dato["corte"], dato["recibido"]) > (previo["corte"], previo["recibido"]):
            salida[f"{dato['corte']:%Y-%m}"] = dato
    return salida


def _guardar_detalle(cur, periodo: str, dato: dict) -> int:
    """Reemplaza los pagos del periodo si el corte (o el correo, a igual corte) es mas nuevo. Devuelve cuantos guardo."""
    guardado = cur.execute(
        "SELECT TOP 1 fecha_corte, correo_recibido FROM dbo.tmp_sc_recupero_judicial WITH (UPDLOCK, HOLDLOCK) WHERE periodo = ?",
        (periodo,),
    ).fetchone()
    if guardado and (dato["corte"], dato["recibido"]) <= (guardado[0], guardado[1]):
        return 0
    cur.execute("DELETE FROM dbo.tmp_sc_recupero_judicial WHERE periodo = ?", (periodo,))
    cur.executemany(
        """
        INSERT INTO dbo.tmp_sc_recupero_judicial
            (periodo, operacion, operacion_legible, monto, gestor, fecha_corte, asunto, correo_recibido)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (periodo, p["operacion"], int(p["legible"]), p["monto"], GESTOR, dato["corte"], dato["asunto"], dato["recibido"])
            for p in dato["pagos"]
        ],
    )
    return len(dato["pagos"])


def guardar(recupero: dict[str, dict]) -> tuple[int, int]:
    """Guarda el detalle y actualiza las metas cuyo valor cambio, todo o nada. Devuelve (pagos, metas)."""
    pagos = metas = 0
    with get_connection() as cn:
        cur = cn.cursor()
        try:
            for periodo, dato in recupero.items():
                nuevos = _guardar_detalle(cur, periodo, dato)
                if nuevos:
                    logger.info("recupero_sc: %s al %s, %s pagos", periodo, dato["corte"], nuevos)
                pagos += nuevos
                if es_recupero_correo(periodo, SANTANDER, "recupero"):  # despues de RECUPERO_CORREO_HASTA es manual
                    metas += recupero_correo.actualizar_meta(cur, SANTANDER, periodo, _valor(dato["pagos"]), dato["asunto"])
            cn.commit()
        except Exception:
            cn.rollback()
            raise
    return pagos, metas


def iniciar() -> None:
    recupero_correo.iniciar("recupero_sc", HORA, lambda: guardar(obtener_recupero()))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Carga el recupero judicial de Santander Consumer desde el correo")
    parser.add_argument("--dry-run", action="store_true", help="Muestra lo que guardaria, sin guardar")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    encontrado = obtener_recupero()
    for mes, item in sorted(encontrado.items()):
        ilegibles = sum(not p["legible"] for p in item["pagos"])
        print(f"{mes}: {len(item['pagos'])} pagos ({ilegibles} sin operacion legible), {_valor(item['pagos'])} MM$ | "
              f"al {item['corte']} | recibido {item['recibido']}")
    if not encontrado:
        print("Sin recupero de Santander Consumer en el correo.")
    if not args.dry_run:
        print("Pagos guardados: {}. Metas actualizadas: {}.".format(*guardar(encontrado)))

"""Ajustes de Itau Vigente y Vencida con la factura del banco del mes (panel Apelacion, services/apelacion/itau_vv.py).

Si el mes tiene factura cargada:
- No cuenta para la ejecutiva lo contenido que el banco no pago y no se puede apelar: filas de la factura con honorario
  vacio o 0 que no son casos apelables, y operaciones contenidas al cierre que no vienen en la factura y no se pueden
  apelar. El caso sigue en la meta (saldo inicial) con contenido 0.
- Las operaciones renegociadas segun la factura (FLAG_RENE_MES = 1) se suman a los Negocios, ademas de las que marca
  la contencion (RENE_MES).
- fecha_pago: FECHA_PAGO de la factura por operacion (el dia real del pago; la contencion solo muestra la primera
  foto en que aparece contenida).

Las exclusiones salen del analisis de apelacion, que tarda: se calculan al subir la factura (guardar_excluidas) y
quedan en dbo.apelacion_itau_vv_excluidas. Cruce por RUT + ultimos 7 digitos de la operacion, igual que la apelacion.
"""
from __future__ import annotations

from datetime import date

import cache
from database import get_connection, run_query


NEGOCIO = "itau-vv"
TABLA_DETALLE = "dbo.apelacion_itau_vv_detalle"
TABLA_EXCLUIDAS = "dbo.apelacion_itau_vv_excluidas"
CACHE_TTL = 3600
MOTIVO_HONORARIO_0 = "Honorario 0 sin apelación"
MOTIVO_NO_FACTURADO = "No facturado sin apelación"


def clave(rut, oper) -> tuple[int, str] | None:
    """(RUT, ultimos 7 digitos de la operacion) para cruzar con la factura."""
    try:
        rut_int = int(float(rut))
    except (TypeError, ValueError):
        return None
    digitos = "".join(ch for ch in str(oper or "") if ch.isdigit())
    return rut_int, digitos[-7:].zfill(7)


def _mes(periodo) -> date:
    """Primer dia del mes de 'YYYY-MM-DD', 'YYYY-MM' o date."""
    texto = str(periodo)[:7]
    return date(int(texto[:4]), int(texto[5:7]), 1)


def excluidas_de_analisis(analisis: dict) -> dict[tuple[int, str], str]:
    """Del analisis de apelacion (itau_vv.analizar): operaciones con honorario vacio o 0 en la factura que no son
    casos apelables, y contenidas al cierre no facturadas que no se pueden apelar."""
    apelables = {c["fila"] for c in analisis["casos"] if c["apelable"] and c["fila"] is not None}
    mes = _mes(analisis["periodo"])
    excluidas: dict[tuple[int, str], str] = {}
    for f in run_query(f"SELECT fila, rut, oper7, honorario FROM {TABLA_DETALLE} WHERE periodo = ?", (mes,)):
        if not f["honorario"] and f["fila"] not in apelables:
            excluidas[(int(f["rut"]), str(f["oper7"]))] = MOTIVO_HONORARIO_0
    for c in analisis["casos"]:
        if c["tipo"] == "no_facturado" and not c["apelable"]:
            excluidas.setdefault((int(c["rut"]), str(c["oper7"])), MOTIVO_NO_FACTURADO)
    return excluidas


def guardar_excluidas(analisis: dict) -> int:
    """Reemplaza las exclusiones del mes del analisis. Se llama al subir la factura."""
    mes = _mes(analisis["periodo"])
    excluidas = excluidas_de_analisis(analisis)
    with get_connection() as cn:
        cur = cn.cursor()
        cur.fast_executemany = True
        cur.execute(f"DELETE FROM {TABLA_EXCLUIDAS} WHERE periodo = ?", (mes,))
        if excluidas:
            cur.executemany(
                f"INSERT INTO {TABLA_EXCLUIDAS} (periodo, rut, oper7, motivo) VALUES (?, ?, ?, ?)",
                [(mes, rut, oper7, motivo) for (rut, oper7), motivo in excluidas.items()],
            )
        cn.commit()
    cache.clear()
    return len(excluidas)


def ajustes(periodo) -> dict | None:
    """Ajustes del mes de periodo, o None si el mes no tiene factura cargada."""
    mes = _mes(periodo)
    carga = run_query(
        "SELECT archivo, ts_carga FROM dbo.apelacion_cargas WHERE negocio = ? AND periodo = ?",
        (NEGOCIO, mes),
    )
    if not carga:
        return None
    key = ("itau_factura_ajustes", mes.isoformat(), str(carga[0]["ts_carga"]))
    return cache.cached(key, lambda: _ajustes(mes, carga[0]["archivo"]), ttl=CACHE_TTL)


def _ajustes(mes: date, archivo: str | None) -> dict:
    excluidas = {
        (int(r["rut"]), str(r["oper7"])): r["motivo"]
        for r in run_query(f"SELECT rut, oper7, motivo FROM {TABLA_EXCLUIDAS} WHERE periodo = ?", (mes,))
    }
    rene = {
        (int(r["rut"]), str(r["oper7"]))
        for r in run_query(f"SELECT rut, oper7 FROM {TABLA_DETALLE} WHERE periodo = ? AND flag_rene_mes = 1", (mes,))
    }
    # Si una operacion viene en mas de una fila de la factura, la primera fecha de pago.
    fecha_pago = {
        (int(r["rut"]), str(r["oper7"])): r["fecha_pago"]
        for r in run_query(
            f"SELECT rut, oper7, MIN(fecha_pago) AS fecha_pago FROM {TABLA_DETALLE} "
            "WHERE periodo = ? AND fecha_pago IS NOT NULL GROUP BY rut, oper7",
            (mes,),
        )
    }
    return {
        "excluidas": excluidas,
        "rene": rene,
        "fecha_pago": fecha_pago,
        "resumen": {
            "periodo": mes.strftime("%Y-%m"),
            "archivo": archivo,
            "honorario_0": sum(1 for m in excluidas.values() if m == MOTIVO_HONORARIO_0),
            "no_facturadas": sum(1 for m in excluidas.values() if m == MOTIVO_NO_FACTURADO),
            "excluidas": len(excluidas),
            "rene_factura": len(rene),
        },
    }

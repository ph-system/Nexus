"""Factura simulada de Santander Consumer Telefonia, foto a foto del bench.

Replica el calculo de la factura real (Excel 'Telefonia - Phoenix' de Santander), validado contra
octubre 2026. Los parametros (tarifado, tramos, topes, montos) estan en sc_telefonia_params.json.

Bloques, para la foto F del mes P:
- Vigente C1-C8: tramos C de dbo.tmp_bench_STC_tel en F, sin las operaciones de la base Anticipa.
  Paga por operacion segun estado (Normalizado > Contenido), impacto, ciclo y nivel. El nivel sale
  del % de cumplimiento = tasa por monto de la foto / meta implicita de octubre.
- Anticipa: base Anticipa del mes (dbo.tmp_bench_anticipa_tel, ultima foto <= F) con
  ASIG_FINAL = PHOENIX (TELEFONIA). Monto fijo por operacion segun tramo de cumplimiento.
- Castigo F1-F4: tramos F del bench en F; recupero y dacion de dbo.tmp_bench_SC_Castigo_tel
  (ultima foto <= F del mes). Abono / extinto / dacion -> % con topes por tramo.
- Negocios: dbo.negocios_cierre (negocio sc-telefonia) del mes, monto fijo por producto.

Alto Impacto: marca heredada de la factura real mas reciente cargada en dbo.factura_alto_impacto
(periodo <= P); sin marca, regla deducida de octubre (deuda >= 8M, RUT empresa, RENE, juicio, perfil malo).

No se consideran premios, aceleradores, horas extras ni apelaciones.
"""
from __future__ import annotations

import bisect
import json
from collections import defaultdict
from functools import lru_cache
from pathlib import Path

import cache
from database import get_connection


NEGOCIO = "sc-telefonia"
TITULO = "SC Telefonía"
CICLOS = ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"]
TRAMOS_CASTIGO = ["F1", "F2", "F3", "F4"]
ZONAS = ["ZONA NORTE CENTRO", "ZONA METROPOLITANA", "ZONA CENTRO SUR"]
SALIDAS = {"A": "Abono", "E": "Extinto", "D": "Dación"}
ASIG_ANTICIPA = "PHOENIX (TELEFONIA)"
# Primer mes con parametros calibrados (factura de octubre 2026).
DESDE_PERIODO = "202610"


@lru_cache(maxsize=1)
def params() -> dict:
    return json.loads((Path(__file__).with_name("sc_telefonia_params.json")).read_text(encoding="utf-8"))


# ---------------------------------------------------------------- utilidades

def _op(valor) -> str:
    texto = str(valor or "").strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto.lstrip("0")


def _num(valor) -> float:
    try:
        return float(valor or 0)
    except (TypeError, ValueError):
        return 0.0


def _iso(foto: str) -> str:
    return f"{foto[:4]}-{foto[4:6]}-{foto[6:8]}"


def _foto(fecha: str) -> str:
    return "".join(ch for ch in str(fecha or "") if ch.isdigit())[:8]


def _miles(n: float) -> str:
    return f"{round(n):,}".replace(",", ".")


def _foto_menos_dias(foto: str, dias: int) -> str:
    from datetime import date, timedelta
    d = date(int(foto[:4]), int(foto[4:6]), int(foto[6:8])) - timedelta(days=dias)
    return d.strftime("%Y%m%d")


def _consulta(sql: str, params_sql: tuple = ()) -> list[tuple]:
    with get_connection() as cn:
        cur = cn.cursor()
        cur.execute(sql, params_sql)
        while cur.description is None and cur.nextset():
            pass
        return [tuple(r) for r in cur.fetchall()] if cur.description else []


def _tabla_existe(nombre: str) -> bool:
    return bool(_consulta("SELECT 1 FROM sys.tables WHERE schema_id = SCHEMA_ID('dbo') AND name = ?", (nombre,)))


def _ultima_le(fotos: list[str], foto: str) -> str | None:
    """Ultima foto <= foto (fotos ordenadas)."""
    i = bisect.bisect_right(fotos, foto)
    return fotos[i - 1] if i else None


def _nivel(cumplimiento: float) -> int:
    desde = params()["niveles"]["desde"]
    return max(1, bisect.bisect_right(desde, cumplimiento))


# ---------------------------------------------------------------- fechas

def _cargar_fechas() -> list[str]:
    filas = _consulta(
        """
        SELECT DISTINCT fld_FECHA
        FROM dbo.tmp_bench_STC_tel
        WHERE version_carga IS NULL AND fld_FECHA >= ? AND LEN(fld_FECHA) = 8
        """,
        (DESDE_PERIODO + "01",),
    )
    return sorted({r[0] for r in filas if r[0] and r[0].isdigit()}, reverse=True)


def _fotos() -> list[str]:
    return cache.cached(("factura", NEGOCIO, "fotos"), _cargar_fechas)


def fechas() -> list[str]:
    """Fotos del bench con factura simulable, mas reciente primero ('YYYY-MM-DD')."""
    return [_iso(f) for f in _fotos()]


# ---------------------------------------------------------------- datos del mes

def _cargar_mes(periodo: str) -> dict:
    """Todo lo que usa la simulacion para las fotos del mes, en una lectura por tabla."""
    desde, hasta = periodo + "01", periodo + "31"

    # Bench tardia: (foto, op, tramo, deuda_ini, deuda_act, contenido, normalizado, rut, rene, juicio, zona)
    bench = defaultdict(list)
    for f, op, tramo, di, da, c, n, rut, rene, juicio, zona in _consulta(
        """
        SELECT fld_FECHA, fld_OPERACION, fld_TRAMO_MORA, fld_DEUDA_INI, fld_DEUDA_ACT,
               fld_CONTENIDO, fld_NORMALIZADO, fld_RUT,
               CASE WHEN fld_M_RENE = 'RENE' THEN 1 ELSE 0 END,
               CASE WHEN NULLIF(LTRIM(RTRIM(fld_ESTADO_JUICIO)), '') IS NULL THEN 0 ELSE 1 END,
               CASE WHEN fld_TRAMO_MORA LIKE 'F%' THEN fld_ZONA END
        FROM dbo.tmp_bench_STC_tel
        WHERE version_carga IS NULL AND fld_FECHA BETWEEN ? AND ?
          AND (fld_TRAMO_MORA LIKE 'C%' OR fld_TRAMO_MORA LIKE 'F%')
        """,
        (desde, hasta),
    ):
        bench[f].append((
            _op(op), (tramo or "").strip().upper(), _num(di), _num(da), _num(c), _num(n),
            _num(rut), bool(rene), bool(juicio), (zona or "").strip(),
        ))

    # Perfil malo (cluster de la temprana): operaciones marcadas por foto, desde el mes anterior.
    malos = defaultdict(set)
    previo = f"{int(periodo[:4]) - (periodo[4:] == '01')}{12 if periodo[4:] == '01' else int(periodo[4:]) - 1:02d}01"
    for f, op in _consulta(
        """
        SELECT fld_FECHA, fld_OPERACION
        FROM dbo.tmp_bench_temp_STC
        WHERE version_carga IS NULL AND fld_EMPRESA LIKE '%TELEF%' AND fld_FECHA BETWEEN ? AND ?
          AND (fld_C1_CLUSTER = 'MALO' OR fld_PERFIL_FINAL = '04_MALO')
        """,
        (previo, hasta),
    ):
        malos[f].add(_op(op))
    # Fotos de la temprana con datos (aunque no tengan malos) para elegir la ultima <= F.
    fotos_temp = sorted(r[0] for r in _consulta(
        """
        SELECT DISTINCT fld_FECHA FROM dbo.tmp_bench_temp_STC
        WHERE version_carga IS NULL AND fld_EMPRESA LIKE '%TELEF%' AND fld_FECHA BETWEEN ? AND ?
        """,
        (previo, hasta),
    ))

    # Bench castigo: recupero sumado y dacion por operacion y foto.
    castigo = defaultdict(dict)
    for f, op, recup, dacion in _consulta(
        """
        SELECT fld_FECHA, fld_OPERACION, SUM(ISNULL(fld_RECUP, 0)),
               MAX(CASE WHEN UPPER(LTRIM(RTRIM(fld_DACION))) = 'SI' THEN 1 ELSE 0 END)
        FROM dbo.tmp_bench_SC_Castigo_tel
        WHERE version_carga IS NULL AND fld_FECHA BETWEEN ? AND ?
        GROUP BY fld_FECHA, fld_OPERACION
        """,
        (desde, hasta),
    ):
        castigo[f][_op(op)] = (_num(recup), bool(dacion))

    # Base Anticipa del mes: todas las operaciones de la base (salen del vigente) y las asignadas a Phoenix.
    anticipa = defaultdict(dict)
    if _tabla_existe("tmp_bench_anticipa_tel"):
        for f, op, asig, di, rut, score, contenido in _consulta(
            """
            SELECT fld_FECHA, fld_OPERACION, fld_ASIG_FINAL, fld_DEUDA_INI, fld_RUT, fld_T_SCORE, fld_CONTENIDO
            FROM dbo.tmp_bench_anticipa_tel
            WHERE version_carga IS NULL AND fld_PERIODO = ?
            """,
            (periodo,),
        ):
            anticipa[f][_op(op)] = (
                (asig or "").strip().upper() == ASIG_ANTICIPA, _num(di), _num(rut),
                str(score or "").strip().startswith("04"), _num(contenido),
            )

    # Alto Impacto heredado de la factura real mas reciente (periodo <= P), y las ops Anticipa de esa factura.
    marcas, anticipa_factura, periodo_marcas = {}, set(), None
    if _tabla_existe("factura_alto_impacto"):
        filas = _consulta(
            """
            SELECT periodo, operacion, marca, hoja FROM dbo.factura_alto_impacto
            WHERE negocio = ? AND periodo = (
                SELECT MAX(periodo) FROM dbo.factura_alto_impacto WHERE negocio = ? AND periodo <= ?
            )
            """,
            (NEGOCIO, NEGOCIO, periodo),
        )
        for per, op, marca, hoja in filas:
            periodo_marcas = per
            marcas[_op(op)] = (marca or "").strip()
            if hoja == "Anticipa" and per == periodo:
                anticipa_factura.add(_op(op))

    negocios = _consulta(
        """
        SELECT UPPER(LTRIM(RTRIM(producto))), LTRIM(RTRIM(ISNULL(ejecutivo, ''))), operacion
        FROM dbo.negocios_cierre
        WHERE negocio = ? AND periodo = DATEFROMPARTS(?, ?, 1)
        """,
        (NEGOCIO, int(periodo[:4]), int(periodo[4:])),
    )

    return {
        "bench": dict(bench),
        "malos": dict(malos),
        "fotos_temp": fotos_temp,
        "castigo": dict(castigo),
        "fotos_castigo": sorted(castigo),
        "anticipa": dict(anticipa),
        "fotos_anticipa": sorted(anticipa),
        "marcas": marcas,
        "periodo_marcas": periodo_marcas,
        "anticipa_factura": anticipa_factura,
        "negocios": negocios,
    }


def _mes(periodo: str) -> dict:
    return cache.cached(("factura", NEGOCIO, "mes", periodo), lambda: _cargar_mes(periodo))


# ---------------------------------------------------------------- calculo

def _alto_regla(deuda: float, rut: float, rene: bool, juicio: bool, malo: bool) -> str:
    regla = params()["alto_impacto_regla"]
    if deuda >= regla["deuda_min"]:
        return "ALTO IMPACTO - >8M"
    if rut >= regla["rut_empresa_min"]:
        return "ALTO IMPACTO - EMPRESA"
    if rene:
        return "ALTO IMPACTO - RENE"
    if juicio:
        return "ALTO IMPACTO - JUICIO"
    if malo:
        return "ALTO IMPACTO - ROJO"
    return ""


def _calcular(foto: str, detalle: bool = False) -> dict:
    p = params()
    periodo = foto[:6]
    mes = _mes(periodo)
    filas = mes["bench"].get(foto)
    if not filas:
        raise ValueError(f"No hay bench de SC Telefonía para la fecha {_iso(foto)}")

    marcas = mes["marcas"]
    foto_temp = _ultima_le(mes["fotos_temp"], foto)
    malos = mes["malos"].get(foto_temp, set()) if foto_temp else set()

    # ---- Base Anticipa (ultima foto <= F; si llega despues, la primera del mes)
    foto_ant = _ultima_le(mes["fotos_anticipa"], foto) or (mes["fotos_anticipa"][0] if mes["fotos_anticipa"] else None)
    if foto_ant:
        base_ant = mes["anticipa"][foto_ant]
        fuente_ant = f"Base Anticipa del visor, foto {_iso(foto_ant)}"
    elif mes["anticipa_factura"]:
        base_ant = {op: (True, 0.0, 0.0, False, 0.0) for op in mes["anticipa_factura"]}
        fuente_ant = f"Sin base Anticipa cargada: operaciones de la factura real {periodo}"
    else:
        base_ant = {}
        fuente_ant = "Sin base Anticipa cargada para el mes: el bloque queda en 0 y el vigente no excluye operaciones"

    # ---- Vigente
    vig = [r for r in filas if r[1] in CICLOS and r[0] not in base_ant]
    heredadas = por_regla = 0
    ops_vig = []
    for op, tramo, di, da, c, n, rut, rene, juicio, _ in vig:
        if op in marcas:
            marca = marcas[op]
            heredadas += 1
        else:
            marca = _alto_regla(di, rut, rene, juicio, op in malos)
            por_regla += 1
        estado = "normalizado" if n > 0 else ("contenido" if c > 0 else "")
        ops_vig.append((op, tramo, di, c, n, marca, estado))

    deuda = defaultdict(float)
    cont = defaultdict(float)
    norm = defaultdict(float)
    for op, tramo, di, c, n, _, _ in ops_vig:
        deuda[tramo] += di
        cont[tramo] += c
        norm[tramo] += n

    metas = p["metas_implicitas"]

    def cumplimiento(ciclo: str, estado: str) -> tuple[float, float | None, float]:
        """(tasa, meta, % cumpl) del ciclo para el estado."""
        if ciclo in ("C2", "C3"):
            clave = f"{ciclo} - {'Normalizado' if estado == 'normalizado' else 'Contenido'}"
        else:
            clave = ciclo
        base = norm if (ciclo in ("C2", "C3") and estado == "normalizado") else cont
        tasa = base[ciclo] / deuda[ciclo] if deuda[ciclo] else 0.0
        meta = metas.get(clave)
        return tasa, meta, (tasa / meta if meta else 0.0)

    tarifado = p["tarifado_vigente"]
    pago_vig = []
    resumen_vig = {}
    for op, tramo, di, c, n, marca, estado in ops_vig:
        clave = (tramo, estado or "sin pago")
        fila = resumen_vig.setdefault(clave, {"casos": 0, "alto": 0, "deuda_ini": 0.0, "monto": 0.0, "comision": 0})
        fila["casos"] += 1
        fila["deuda_ini"] += di
        fila["monto"] += n if estado == "normalizado" else c
        pago = 0
        nivel = None
        if estado:
            _, _, cum = cumplimiento(tramo, estado)
            nivel = _nivel(cum)
            impacto = "alto" if marca else "normal"
            pago = tarifado[estado][impacto][tramo][nivel - 1]
            fila["alto"] += bool(marca)
        fila["comision"] += pago
        if detalle:
            pago_vig.append({
                "Operacion": op, "Tramo": tramo, "Deuda_Ini": di, "Contenido": c, "Normalizado": n,
                "Estado": estado.capitalize() or "Sin pago", "Alto_Impacto": marca,
                "Fuente_Impacto": "Factura" if op in marcas else "Regla", "Nivel": nivel, "Comision": pago,
            })

    vigente = []
    for ciclo in CICLOS:
        for estado in ("contenido", "normalizado", "sin pago"):
            fila = resumen_vig.get((ciclo, estado))
            if not fila:
                continue
            tasa = meta = cum = nivel = None
            if estado != "sin pago":
                tasa, meta, cum = cumplimiento(ciclo, estado)
                nivel = _nivel(cum)
            vigente.append({
                "ciclo": ciclo, "estado": estado.capitalize(), "casos": fila["casos"], "casos_alto": fila["alto"],
                "deuda_ini": round(fila["deuda_ini"]), "monto": round(fila["monto"]),
                "tasa": tasa, "meta": meta, "cumplimiento": cum, "nivel": nivel, "comision": fila["comision"],
            })
    total_vig = sum(f["comision"] for f in vigente)

    # ---- Anticipa
    pa = p["anticipa"]
    tramo_ant = bisect.bisect_right(pa["desde"], pa["cumplimiento"]) - 1
    tarifa_alto, tarifa_normal = pa["alto"][tramo_ant], pa["normal"][tramo_ant]
    casos_alto = casos_normal = 0
    det_ant = []
    for op, (phoenix, di, rut, score_malo, contenido) in base_ant.items():
        if not phoenix:
            continue
        marca = marcas[op] if op in marcas else _alto_regla(di, rut, False, False, score_malo)
        if marca:
            casos_alto += 1
        else:
            casos_normal += 1
        if detalle:
            det_ant.append({
                "Operacion": op, "Deuda_Ini": di, "Contenido": contenido, "Alto_Impacto": marca,
                "Fuente_Impacto": "Factura" if op in marcas else "Regla",
                "Comision": tarifa_alto if marca else tarifa_normal,
            })
    total_ant = casos_alto * tarifa_alto + casos_normal * tarifa_normal

    # ---- Castigo
    foto_cas = _ultima_le(mes["fotos_castigo"], foto)
    recup_cas = mes["castigo"].get(foto_cas, {}) if foto_cas else {}
    tabla9 = p["castigo"]["tabla"]
    castigo = defaultdict(lambda: {"casos": 0, "base": 0.0, "comision": 0})
    det_cas = []
    casos_f = 0
    for op, tramo, di, da, c, n, rut, rene, juicio, zona in filas:
        if tramo not in TRAMOS_CASTIGO:
            continue
        casos_f += 1
        recup, dacion = recup_cas.get(op, (0.0, False))
        rec = recup if recup > 0 else (di - da if (da > 0 and di > da) else 0.0)
        if dacion:
            salida = "D"
        elif da == 0 and rec > 0:
            salida = "E"
        elif rec > 0:
            salida = "A"
        else:
            continue
        regla = tabla9[tramo][salida]
        base = di if salida == "D" else rec
        pago = round(min(max(base * regla["pct"], regla["min"]), regla["max"]))
        zona = zona or "Sin Dato"
        fila = castigo[(zona, tramo, salida)]
        fila["casos"] += 1
        fila["base"] += base
        fila["comision"] += pago
        if detalle:
            det_cas.append({
                "Operacion": op, "Tramo": tramo, "Zona": zona, "Deuda_Ini": di, "Deuda_Act": da,
                "Recupero": rec, "Salida": SALIDAS[salida], "Base": base, "Comision": pago,
            })
    castigo_filas = [
        {"zona": z, "tramo": t, "salida": SALIDAS[s], "casos": v["casos"], "base": round(v["base"]), "comision": v["comision"]}
        for (z, t, s), v in sorted(castigo.items(), key=lambda kv: (
            ZONAS.index(kv[0][0]) if kv[0][0] in ZONAS else 9, kv[0][1], "AED".index(kv[0][2])))
    ]
    total_cas = sum(f["comision"] for f in castigo_filas)

    # ---- Negocios
    montos = p["negocios"]
    neg = defaultdict(lambda: {"casos": 0, "monto": 0})
    det_neg = []
    for producto, ejecutivo, operacion in mes["negocios"]:
        monto = montos.get(producto, 0)
        if producto == "DACION" and ejecutivo.upper() in ("", ASIG_ANTICIPA):
            monto = 0
        neg[producto]["casos"] += 1
        neg[producto]["monto"] += monto
        if detalle:
            det_neg.append({"Producto": producto, "Operacion": operacion, "Ejecutivo": ejecutivo, "Monto": monto})
    negocios = [
        {"producto": k, "casos": v["casos"], "tarifa": montos.get(k, 0), "monto": v["monto"]}
        for k, v in sorted(neg.items())
    ]
    total_neg = sum(f["monto"] for f in negocios)

    bloques = [
        {"key": "vigente", "label": "Vigente C1–C8", "monto": total_vig, "casos": sum(f["casos"] for f in vigente if f["estado"] != "Sin pago")},
        {"key": "anticipa", "label": "Anticipa", "monto": total_ant, "casos": casos_alto + casos_normal},
        {"key": "castigo", "label": "Castigo F1–F4", "monto": total_cas, "casos": sum(f["casos"] for f in castigo_filas)},
        {"key": "negocios", "label": "Negocios", "monto": total_neg, "casos": sum(f["casos"] for f in negocios)},
    ]

    # El bench castigo se carga aparte (etl_bench_sc_castigo_tel.py): avisar si quedo atrasado.
    foto_atrasada = _foto_menos_dias(foto, 4)
    pct_ant = f"{pa['cumplimiento'] * 100:.2f}".replace(".", ",")
    supuestos = [
        {"tema": "Cumplimiento vigente", "detalle": "Tasa por monto de la foto dividida por la meta que se deduce de la factura de octubre (tasa de octubre / % pagado). Cambia el nivel de tarifa de cada ciclo."},
        {"tema": "Alto Impacto", "detalle": (
            f"{_miles(heredadas)} operaciones del vigente con la marca de la factura {mes['periodo_marcas'] or '(no cargada)'}; "
            f"{_miles(por_regla)} por regla (deuda ≥ 8M, RUT empresa, RENE, juicio o perfil malo)."
        )},
        {"tema": "Anticipa", "detalle": (
            f"{fuente_ant}. Cumplimiento fijo, el de octubre ({pct_ant}%): "
            f"${tarifa_alto} alto / ${tarifa_normal} normal por operación."
        ), "alerta": not foto_ant},
        {"tema": "Castigo", "detalle": (
            f"Recupero y dación del bench castigo, foto {_iso(foto_cas)}." if foto_cas
            else "Sin bench castigo del mes: recupero = deuda inicial − deuda actual y sin daciones."
        ) + f" {_miles(casos_f)} operaciones F en el bench.", "alerta": not foto_cas or foto_cas < foto_atrasada},
        {"tema": "Negocios", "detalle": "Solo los cargados en Negocios para productividad (sc-telefonia). Reconducciones de otros supervisores o FOGAIN no cargadas no suman."},
        {"tema": "No incluido", "detalle": "Premios, aceleradores, horas extras y apelaciones."},
    ]

    resultado = {
        "negocio": NEGOCIO,
        "titulo": TITULO,
        "fecha": _iso(foto),
        "periodo": periodo,
        "total": total_vig + total_ant + total_cas + total_neg,
        "bloques": bloques,
        "vigente": vigente,
        "anticipa": {
            "casos_alto": casos_alto, "casos_normal": casos_normal, "cumplimiento": pa["cumplimiento"],
            "tarifa_alto": tarifa_alto, "tarifa_normal": tarifa_normal, "monto": total_ant, "fuente": fuente_ant,
        },
        "castigo": castigo_filas,
        "negocios": negocios,
        "supuestos": supuestos,
    }
    if detalle:
        resultado["detalle"] = {"vigente": pago_vig, "anticipa": det_ant, "castigo": det_cas, "negocios": det_neg}
    return resultado


def _resumen_foto(foto: str) -> dict:
    return cache.cached(("factura", NEGOCIO, "foto", foto), lambda: _calcular(foto))


def _foto_valida(fecha: str | None) -> str:
    fotos = _fotos()
    if not fotos:
        raise ValueError("No hay bench de SC Telefonía cargado")
    foto = _foto(fecha) if fecha else fotos[0]
    if foto not in fotos:
        raise ValueError(f"No hay bench de SC Telefonía para la fecha {fecha}")
    return foto


def simular(fecha: str | None = None) -> dict:
    """Factura simulada a la fecha (o a la ultima foto)."""
    import copy
    return copy.deepcopy(_resumen_foto(_foto_valida(fecha)))


def serie(fecha: str | None = None) -> list[dict]:
    """Total y bloques de cada foto del mes hasta la fecha: la evolucion dia a dia."""
    foto = _foto_valida(fecha)
    fotos = sorted(f for f in _fotos() if f[:6] == foto[:6] and f <= foto)
    salida = []
    for f in fotos:
        r = _resumen_foto(f)
        salida.append({"fecha": r["fecha"], "total": r["total"], **{b["key"]: b["monto"] for b in r["bloques"]}})
    return salida


def detalle(fecha: str | None = None) -> dict:
    """Simulacion con el detalle por operacion (para el Excel)."""
    return _calcular(_foto_valida(fecha), detalle=True)

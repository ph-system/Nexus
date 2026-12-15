from __future__ import annotations

import copy
from datetime import date

from cache import cached, cached_view
from database import run_query
from services._comunes import cap_pct as _cap, cumplimiento_meta as _cumplimiento_meta, pct as _safe_div


PRODUCT_CONFIG = {
    "hipotecario": {
        "nombre_meta": "Contención Hipotecario",
        "producto_cliente": "Hipoteca+FFGG",
        "empresa": "PHOENIX HIPOTECARIO",
        "ciclos": [1, 2, 3],
    },
    "consumo": {
        "nombre_meta": "Contención Consumo",
        "producto_cliente": "Consumo",
        "empresa": "PHOENIX CONSUMO",
        "ciclos": [1, 2],
    },
    "pyme": {
        "nombre_meta": "Pyme",
        "producto_cliente": "Pyme",
        "empresa": "PHOENIX Pyme",
        "ciclos": [1, 2, 3],
    },
    "tarjeta": {
        "nombre_meta": "Tarjeta",
        "producto_cliente": "Consumo",
        "empresa": "PHOENIX TC",
        "ciclos": [0, 99],
    },
    # Desde diciembre 2026: carteras digitales, por ciclo con su meta (metas entregadas el 2026-12-14).
    # producto_cliente None = todas las operaciones de la empresa. Un producto con "sin_meta": True solo informa
    # la contencion (sin meta ni cumplimiento) y no entra al total general.
    "hipotecario_digital": {
        "nombre_meta": "Hipoteca Digital",
        "producto_cliente": None,
        "empresa": "PHOENIX DIGITAL HIPOTECARIO",
        "ciclos": [4, 5, 6, 7],
    },
    "consumo_digital": {
        "nombre_meta": "Consumo Digital",
        "producto_cliente": None,
        "empresa": "PHOENIX DIGITAL",
        "ciclos": [3, 4, 5, 6],
    },
    # Desde octubre 2026: la cartera 'Grupal' de todos los productos se mide junta.
    "multiproducto": {
        "nombre_meta": "Multiproducto Grupal",
        "producto_cliente": None,
        "empresa": None,
        "ciclos": [0],
    },
}

PRODUCT_ORDER = ["hipotecario", "consumo", "pyme", "tarjeta"]
PRODUCTOS_DIGITALES = ["hipotecario_digital", "consumo_digital"]
GENERAL_PRODUCT_ORDER = {
    "hipotecario": 1,
    "consumo": 2,
    "pyme": 3,
    "tarjeta": 4,
    "hipotecario_digital": 5,
    "consumo_digital": 6,
    "multiproducto": 7,
}

# Nombre con que el carterizado trae la cartera sin ejecutivo (el 'Grupal'); desde diciembre 2026, 'Equipo Apoyo'.
NOMBRES_GRUPAL = ("Grupal", "Equipo Apoyo")


def _ejecutivo_sql(alias: str) -> str:
    """Ejecutivo del carterizado en SQL: vacio o un nombre de NOMBRES_GRUPAL -> 'Grupal'."""
    nombre = f"NULLIF(LTRIM(RTRIM({alias}.ejecutivo)), '')"
    grupal = ", ".join(f"'{n}'" for n in NOMBRES_GRUPAL)
    return f"CASE WHEN {nombre} IS NULL OR {nombre} IN ({grupal}) THEN 'Grupal' ELSE {nombre} END"

# Reglas que rigen desde este periodo:
#  - Tarjeta solo ciclos 1 a 4, en un unico tramo 'Multiciclo' (sin Ciclo 0).
#  - Hipotecario pondera sus ciclos como Pyme y Consumo (antes tomaba el ciclo de mayor deuda).
#  - Los RUT 'Grupal' salen de cada producto y forman el bloque 'multiproducto' (ciclos 0 a 7),
#    trabajado por los ejecutivos cargados con producto 'multiproducto' en dbo.sth_ejecutivos_ciclo.
REGLAS_MULTIPRODUCTO_DESDE = "2026-10-01"
MULTIPRODUCTO_CICLOS = (0, 7)
MULTIPRODUCTO_TRAMO = "Todos"
TARJETA_CICLOS_MULTIPRODUCTO = (1, 4)

# Cumplimiento (%) fijado a mano por (periodo, ejecutivo en minusculas, producto): reemplaza al calculado con la meta.
# La deuda, el saldo y el % contenido siguen siendo los reales.
CUMPLIMIENTO_FIJO = {
    ("2026-11-01", "edith sequera", "multiproducto"): 111.0,
}


# Desde diciembre 2026: carteras digitales y Pyme por ciclo (Pyme 0 a 3), cada ciclo con su meta.
REGLAS_DIGITAL_DESDE = "2026-12-01"
PYME_CICLOS_DESDE_DIGITAL = [0, 1, 2, 3]


def _reglas_multiproducto(periodo: str) -> bool:
    return str(periodo)[:10] >= REGLAS_MULTIPRODUCTO_DESDE


def _reglas_digital(periodo: str) -> bool:
    return str(periodo)[:10] >= REGLAS_DIGITAL_DESDE


def _productos_del_periodo(periodo: str) -> list[str]:
    if not _reglas_multiproducto(periodo):
        return PRODUCT_ORDER
    digitales = PRODUCTOS_DIGITALES if _reglas_digital(periodo) else []
    return PRODUCT_ORDER + digitales + ["multiproducto"]


def _sin_meta(product_key: str) -> bool:
    return bool(PRODUCT_CONFIG[product_key].get("sin_meta"))


def ciclos_del_periodo(product_key: str, periodo: str) -> list[int]:
    """Ciclos que se miden por separado (un tramo 'Ciclo N' cada uno) en el periodo."""
    if product_key == "pyme" and _reglas_digital(periodo):
        return PYME_CICLOS_DESDE_DIGITAL
    return PRODUCT_CONFIG[product_key]["ciclos"]


def _multiciclo(product_key: str, periodo: str) -> tuple[int, int] | None:
    """(ciclo desde, ciclo hasta) de los productos que se miden en un solo tramo 'Multiciclo' (ciclo 99)."""
    if product_key == "tarjeta" and _reglas_multiproducto(periodo):
        return TARJETA_CICLOS_MULTIPRODUCTO
    return None


def _producto_grupal(periodo: str) -> str:
    """Producto cuya fila 'Grupal' se reparte entre integrantes (dbo.sth_ejecutivos_ciclo)."""
    return "multiproducto" if _reglas_multiproducto(periodo) else "tarjeta"
TRAMO_ORDER = {
    "Ciclo 0": 0,
    "Ciclo 1": 1,
    "Ciclo 2": 2,
    "Ciclo 3": 3,
    "Ciclo 4": 4,
    "Ciclo 5": 5,
    "Ciclo 6": 6,
    "Ciclo 7": 7,
    "Multiciclo": 8,
    "Ciclos 1 a 4": 4,
}



def _period_start(periodo: str | None) -> str:
    if periodo:
        text = str(periodo).strip()
        if len(text) >= 10:
            return text[:10]
        return text

    sql = """
    SELECT CONVERT(char(10), MAX(DATEFROMPARTS(YEAR(fecha_carga), MONTH(fecha_carga), 1)), 126) AS periodo
    FROM dbo.tmp_bench_STH
    """
    rows = run_query(sql)
    return (rows[0].get("periodo") if rows else None) or date.today().replace(day=1).isoformat()


def _products_with_cycle_config(periodo: str) -> set[str]:
    """Productos con asignacion ejecutivo-ciclo cargada para el periodo.

    Si un producto no aparece aqui, su bloque se calcula sin filtrar por ciclo
    asignado, que es el comportamiento historico.
    """
    sql = """
    SELECT DISTINCT LOWER(LTRIM(RTRIM(producto))) AS producto
    FROM dbo.sth_ejecutivos_ciclo
    WHERE periodo = ?
      AND activo = 1
    """
    return {row["producto"] for row in run_query(sql, (periodo,)) if row.get("producto")}


def _grupal_members(periodo: str) -> dict[str, list[str]]:
    """Ejecutivos que componen el grupal de cada producto en el periodo.

    Hasta septiembre 2026 es tarjeta y desde octubre es multiproducto (ver _producto_grupal):
    sus filas en dbo.sth_ejecutivos_ciclo no filtran ciclos, indican quienes trabajan el
    grupal. Va una fila por ejecutivo y el ciclo se ignora. Cada uno reemplaza a la fila
    'Grupal' con las mismas cifras. Si no hay filas para el periodo, se sigue mostrando 'Grupal'.
    """
    sql = """
    SELECT DISTINCT
        LOWER(LTRIM(RTRIM(producto))) AS producto,
        LTRIM(RTRIM(ejecutivo)) AS ejecutivo
    FROM dbo.sth_ejecutivos_ciclo
    WHERE periodo = ?
      AND LOWER(LTRIM(RTRIM(producto))) = ?
      AND activo = 1
    ORDER BY ejecutivo
    """
    members: dict[str, list[str]] = {}
    for row in run_query(sql, (periodo, _producto_grupal(periodo))):
        if row.get("producto") and row.get("ejecutivo"):
            members.setdefault(row["producto"], []).append(row["ejecutivo"])
    return members


def _vigencias(periodo: str) -> dict[tuple[str, str], dict]:
    """Asignaciones del periodo con cambio a mitad de mes (desde/hasta/cartera_de en dbo.sth_ejecutivos_ciclo).

    {(ejecutivo en minusculas, producto): {"peso", "dias", "desde", "hasta", "cartera_de", "ciclos"}}. peso = dias
    vigentes / dias del mes. Solo vienen las filas con vigencia o cartera_de: el resto pesa 1 (todo el mes).
    """
    def cargar() -> dict:
        sql = """
        SELECT
            LTRIM(RTRIM(ejecutivo)) AS ejecutivo,
            LOWER(LTRIM(RTRIM(producto))) AS producto,
            ciclo,
            CONVERT(char(10), CASE WHEN desde > CAST(? AS date) THEN desde ELSE CAST(? AS date) END, 126) AS desde,
            CONVERT(char(10), CASE WHEN hasta < EOMONTH(?) THEN hasta ELSE EOMONTH(?) END, 126) AS hasta,
            DAY(EOMONTH(?)) AS dias_mes,
            NULLIF(LTRIM(RTRIM(cartera_de)), '') AS cartera_de
        FROM dbo.sth_ejecutivos_ciclo
        WHERE periodo = ?
          AND activo = 1
          AND (desde IS NOT NULL OR hasta IS NOT NULL OR NULLIF(LTRIM(RTRIM(cartera_de)), '') IS NOT NULL)
        """
        result: dict[tuple[str, str], dict] = {}
        for r in run_query(sql, (periodo,) * 6):
            desde, hasta = date.fromisoformat(r["desde"]), date.fromisoformat(r["hasta"])
            dias = max(0, (hasta - desde).days + 1)
            item = result.setdefault(
                (r["ejecutivo"].lower(), r["producto"]),
                {
                    "ejecutivo": r["ejecutivo"],
                    "producto": r["producto"],
                    "dias": dias,
                    "peso": dias / int(r["dias_mes"]),
                    "desde": r["desde"],
                    "hasta": r["hasta"],
                    "cartera_de": r.get("cartera_de"),
                    "ciclos": set(),
                },
            )
            item["ciclos"].add(int(r["ciclo"]))
        return result
    return cached(("sth", "vigencias", periodo), cargar)


def _producto_de(producto_cliente, empresa, periodo: str) -> str | None:
    """Producto del periodo de una operacion del bench (SQL Server compara sin mayusculas ni espacios finales).
    Un producto sin producto_cliente toma todas las operaciones de su empresa."""
    norm = lambda value: str(value or "").strip().upper()
    for key in _productos_del_periodo(periodo):
        cfg = PRODUCT_CONFIG[key]
        if key == "multiproducto" or norm(cfg["empresa"]) != norm(empresa):
            continue
        if cfg["producto_cliente"] is None or norm(cfg["producto_cliente"]) == norm(producto_cliente):
            return key
    return None


def _fotos_operaciones(periodo: str) -> list[dict]:
    """Operaciones de dbo.sth_bench_foto del periodo: lo que tenia un ejecutivo antes de un cambio a mitad de mes
    (el bench STH se pisa cada dia). Con producto_sth = 'multiproducto' son las del grupal (carterizado anterior) y
    suman en el bloque multiproducto (ciclo 0) si su producto y ciclo entran en el."""
    def cargar() -> list[dict]:
        sql = """
        IF OBJECT_ID('dbo.sth_bench_foto', 'U') IS NOT NULL
            SELECT
                LTRIM(RTRIM(ejecutivo)) AS ejecutivo,
                CONVERT(char(10), fecha_foto, 126) AS fecha_foto,
                rut, operacion, empresa, producto_cliente, ciclo, contenido, monto,
                LOWER(LTRIM(RTRIM(producto_sth))) AS producto_sth
            FROM dbo.sth_bench_foto
            WHERE periodo = ?
        """
        filas = []
        for r in run_query(sql, (periodo,)):
            producto = _producto_de(r.get("producto_cliente"), r.get("empresa"), periodo)
            if producto is None or r.get("ciclo") is None:
                continue
            ciclo = int(r["ciclo"])
            if r.get("producto_sth") == "multiproducto":
                if not MULTIPRODUCTO_CICLOS[0] <= ciclo <= MULTIPRODUCTO_CICLOS[1]:
                    continue
                producto, ciclo_bloque = "multiproducto", 0
            else:
                ciclo_bloque = ciclo
            filas.append({
                **r, "producto": producto, "ciclo": ciclo_bloque, "ciclo_bench": ciclo, "monto": float(r.get("monto") or 0),
            })
        return filas
    return cached(("sth", "fotos", periodo), cargar)


def _fotos(periodo: str) -> dict[tuple[str, str, int], dict]:
    """Foto agregada por (ejecutivo en minusculas, producto, ciclo): deuda, saldo contenido y fecha de la foto."""
    result: dict[tuple[str, str, int], dict] = {}
    for r in _fotos_operaciones(periodo):
        item = result.setdefault(
            (r["ejecutivo"].lower(), r["producto"], r["ciclo"]),
            {"deuda": 0.0, "saldo": 0.0, "fecha_foto": r["fecha_foto"]},
        )
        item["deuda"] += r["monto"]
        if int(r.get("contenido") or 0) == 1:
            item["saldo"] += r["monto"]
    return result


def _expand_cartera_de(rows: list[dict], producto: str, vigencias: dict, fotos: dict) -> list[dict]:
    """Agrega una fila para quien trabajo una cartera antes del cambio (cartera_de), marcada compartida=True: en los
    totales pesa una sola vez. Si hay foto de antes del cambio (dbo.sth_bench_foto) lleva esas cifras; si no, las de
    hoy de la duena del carterizado."""
    copias: list[dict] = []
    for vig in vigencias.values():
        if vig["producto"] != producto or not vig["cartera_de"]:
            continue
        duena = vig["cartera_de"].lower()
        for ciclo in sorted(vig["ciclos"]):
            base = next(
                (r for r in rows if (r.get("ejecutivo") or "").strip().lower() == duena and int(r["ciclo"]) == ciclo),
                None,
            )
            foto = fotos.get((vig["ejecutivo"].lower(), producto, ciclo))
            if base is None and foto:
                base = next((r for r in rows if int(r["ciclo"]) == ciclo), None)
            if base is None:
                continue
            copia = {**base, "ejecutivo": vig["ejecutivo"], "compartida": True, "cartera_de": vig["cartera_de"]}
            copia.pop("grupal", None)
            if foto:
                pct = _safe_div(foto["saldo"], foto["deuda"])
                cumpl = _cumplimiento_meta(pct, float(copia.get("meta_contenido_pct") or 0))
                copia.update({
                    "deuda_asignada": foto["deuda"],
                    "saldo_contenido": foto["saldo"],
                    "porcentaje_contenido": pct,
                    "cumplimiento_meta": cumpl,
                    "cumplimiento_final": cumpl,
                    "fecha_foto": foto["fecha_foto"],
                })
            copias.append(copia)
    return rows + copias


def _aplicar_fotos_grupal(rows: list[dict], producto: str, vigencias: dict, fotos: dict) -> list[dict]:
    """Integrante del grupal que dejo de trabajarlo a mitad de mes: su fila lleva la foto de antes del cambio
    (foto=True). En los totales cuenta la de los demas integrantes, que es la cartera de hoy."""
    result = []
    for row in rows:
        clave = ((row.get("ejecutivo") or "").strip().lower(), producto, int(row["ciclo"]))
        foto = fotos.get(clave)
        if row.get("grupal") and foto and clave[:2] in vigencias:
            pct = _safe_div(foto["saldo"], foto["deuda"])
            cumpl = _cumplimiento_meta(pct, float(row.get("meta_contenido_pct") or 0))
            row = {
                **row,
                "deuda_asignada": foto["deuda"],
                "saldo_contenido": foto["saldo"],
                "porcentaje_contenido": pct,
                "cumplimiento_meta": cumpl,
                "cumplimiento_final": cumpl,
                "fecha_foto": foto["fecha_foto"],
                "foto": True,
            }
        result.append(row)
    return result


def _aplicar_cumplimiento_fijo(rows: list[dict], producto: str, periodo: str) -> list[dict]:
    """Reemplaza el cumplimiento de las filas con valor en CUMPLIMIENTO_FIJO (marcadas con cumplimiento_fijo)."""
    result = []
    for row in rows:
        fijo = CUMPLIMIENTO_FIJO.get((str(periodo)[:10], (row.get("ejecutivo") or "").strip().lower(), producto))
        if fijo is not None:
            row = {**row, "cumplimiento_meta": fijo, "cumplimiento_final": fijo, "cumplimiento_fijo": fijo}
        result.append(row)
    return result


def _expand_grupal(rows: list[dict], integrantes: list[str]) -> list[dict]:
    """Reemplaza cada fila 'Grupal' por una copia por integrante, marcada con grupal=True."""
    if not integrantes:
        return rows
    propias = {
        ((r.get("ejecutivo") or "").strip().lower(), int(r["ciclo"]))
        for r in rows
        if (r.get("ejecutivo") or "").strip().lower() != "grupal"
    }
    expanded: list[dict] = []
    for row in rows:
        if (row.get("ejecutivo") or "").strip().lower() != "grupal":
            expanded.append(row)
            continue
        for nombre in integrantes:
            # Si el integrante ya tiene fila propia en el ciclo, se conserva la propia.
            if (nombre.lower(), int(row["ciclo"])) not in propias:
                expanded.append({**row, "ejecutivo": nombre, "grupal": True})
    return expanded


def _tramos_trabajados(tramos: list[str]) -> str:
    """'Ciclo 2' + 'Ciclo 3' -> 'Ciclos 2 y 3'. Otros nombres de tramo se unen con ' y '."""
    if len(tramos) == 1:
        return tramos[0]
    if all(t.startswith("Ciclo ") for t in tramos):
        numeros = [t[len("Ciclo "):] for t in tramos]
        return f"Ciclos {', '.join(numeros[:-1])} y {numeros[-1]}"
    return " y ".join(tramos)


def _tramo_meta(product_key: str, ciclo: int, periodo: str) -> str:
    """Nombre del tramo que se muestra. El cruce con las metas usa el tramo de la tabla."""
    if product_key == "multiproducto":
        return f"Ciclos {MULTIPRODUCTO_CICLOS[0]} a {MULTIPRODUCTO_CICLOS[1]}"
    rango = _multiciclo(product_key, periodo)
    if rango:
        return f"Ciclos {rango[0]} a {rango[1]}"
    if product_key == "tarjeta":
        if ciclo == 0:
            return "Ciclo 0"
        return "Multiciclo"
    return f"Ciclo {ciclo}"


def _build_detail_for_product(
    periodo: str,
    product_key: str,
    productos_con_ciclo: set[str] | None = None,
) -> dict:
    config = PRODUCT_CONFIG[product_key]
    ciclos = ciclos_del_periodo(product_key, periodo)
    if productos_con_ciclo is None:
        productos_con_ciclo = _products_with_cycle_config(periodo)

    ejecutivo_sql = _ejecutivo_sql("c")
    rango_multiciclo = _multiciclo(product_key, periodo)

    if product_key == "multiproducto":
        # Cartera 'Grupal' de todos los productos del periodo, ciclos 0 a 7, medida contra una sola meta.
        productos = [key for key in _productos_del_periodo(periodo) if key != "multiproducto"]
        pares_sql = " OR ".join(
            "(b.fld_Empresa = ?)" if PRODUCT_CONFIG[key]["producto_cliente"] is None
            else "(b.[fld_Producto cliente] = ? AND b.fld_Empresa = ?)"
            for key in productos
        )
        valores_pares = [
            valor
            for key in productos
            for valor in (PRODUCT_CONFIG[key]["producto_cliente"], PRODUCT_CONFIG[key]["empresa"])
            if valor is not None
        ]
        sql = f"""
        WITH base AS (
            SELECT
                CAST(b.fld_Contenido AS INT) AS contenido,
                CAST(b.[fld_MM$ Monto] AS FLOAT) AS monto
            FROM dbo.tmp_bench_STH b
            LEFT JOIN dbo.tmp_carterizado_STH c
                ON b.fld_Rut = c.rut
               AND CONVERT(date, c.mes_carterizado) = ?
            WHERE b.fecha_carga = (
                SELECT MIN(t.fecha_carga)
                FROM dbo.tmp_bench_STH t
                WHERE t.fecha_carga BETWEEN ? AND EOMONTH(?)
            )
              AND ({pares_sql})
              AND CAST(b.fld_Ciclo AS INT) BETWEEN ? AND ?
              AND {ejecutivo_sql} = 'Grupal'
        )
        SELECT
            'Grupal' AS ejecutivo,
            0 AS ciclo,
            SUM(base.monto) AS deuda_asignada,
            SUM(CASE WHEN base.contenido = 1 THEN base.monto ELSE 0 END) AS saldo_contenido,
            m.meta_contenido_pct,
            m.ponderador_nivel_1_pct
        FROM base
        LEFT JOIN dbo.sth_metas_mensuales m
          ON m.periodo = ?
         AND m.producto = ?
         AND m.tramo = ?
         AND m.activo = 1
        GROUP BY m.meta_contenido_pct, m.ponderador_nivel_1_pct
        HAVING COUNT(*) > 0
        """
        params = [
            periodo, periodo, periodo,
            *valores_pares,
            *MULTIPRODUCTO_CICLOS,
            periodo, config["nombre_meta"], MULTIPRODUCTO_TRAMO,
        ]
        rows = run_query(sql, tuple(params))
    elif product_key == "tarjeta" or rango_multiciclo:
        # Un solo tramo 'Multiciclo' (tarjeta desde octubre 2026, digitales desde diciembre 2026).
        if rango_multiciclo:
            ciclo_sql = "99"
            tramo_sql = "'Multiciclo'"
            filtro_ciclo = f"CAST(b.fld_Ciclo AS INT) BETWEEN {rango_multiciclo[0]} AND {rango_multiciclo[1]}"
        else:
            ciclo_sql = "CASE WHEN CAST(b.fld_Ciclo AS INT) = 0 THEN 0 ELSE 99 END"
            tramo_sql = "CASE WHEN CAST(b.fld_Ciclo AS INT) = 0 THEN 'Ciclo 0' ELSE 'Multiciclo' END"
            filtro_ciclo = "(CAST(b.fld_Ciclo AS INT) = 0 OR CAST(b.fld_Ciclo AS INT) BETWEEN 1 AND 6)"
        filtro_producto = "" if config["producto_cliente"] is None else "AND b.[fld_Producto cliente] = ?"
        sql = f"""
        WITH base AS (
            SELECT
                {ejecutivo_sql} AS ejecutivo,
                {ciclo_sql} AS ciclo,
                {tramo_sql} AS tramo,
                CAST(b.fld_Contenido AS INT) AS contenido,
                CAST(b.[fld_MM$ Monto] AS FLOAT) AS monto
            FROM dbo.tmp_bench_STH b
            LEFT JOIN dbo.tmp_carterizado_STH c
                ON b.fld_Rut = c.rut
               AND CONVERT(date, c.mes_carterizado) = ?
            WHERE b.fecha_carga = (
                SELECT MIN(t.fecha_carga)
                FROM dbo.tmp_bench_STH t
                WHERE t.fecha_carga BETWEEN ? AND EOMONTH(?)
            )
              {filtro_producto}
              AND b.fld_Empresa = ?
              AND {filtro_ciclo}
        )
        SELECT
            base.ejecutivo,
            base.ciclo,
            base.tramo,
            SUM(base.monto) AS deuda_asignada,
            SUM(CASE WHEN base.contenido = 1 THEN base.monto ELSE 0 END) AS saldo_contenido,
            m.meta_contenido_pct,
            m.ponderador_nivel_1_pct
        FROM base
        LEFT JOIN dbo.sth_metas_mensuales m
          ON m.periodo = ?
         AND m.producto = ?
         AND m.tramo = base.tramo
         AND m.activo = 1
        GROUP BY base.ejecutivo, base.ciclo, base.tramo, m.meta_contenido_pct, m.ponderador_nivel_1_pct
        """
        params = [
            periodo, periodo, periodo,
            *([] if config["producto_cliente"] is None else [config["producto_cliente"]]),
            config["empresa"], periodo, config["nombre_meta"],
        ]
        rows = run_query(sql, tuple(params))
    else:
        ciclo_marks = ",".join("?" for _ in ciclos)
        extra_cycle_exec_filter = ""
        params_exec: list[str] = []

        if product_key in productos_con_ciclo:
            extra_cycle_exec_filter = f"""
            AND (
                {ejecutivo_sql} = 'Grupal'
                OR EXISTS (
                    SELECT 1
                    FROM dbo.sth_ejecutivos_ciclo ec
                    WHERE ec.periodo = ?
                        AND ec.producto = ?
                        AND ec.ciclo = CAST(b.fld_Ciclo AS INT)
                        AND LTRIM(RTRIM(ec.ejecutivo)) =
                            {ejecutivo_sql}
                        AND ec.activo = 1
                )
            )
            """
            params_exec.extend([periodo, product_key])

        filtro_producto = "" if config["producto_cliente"] is None else "AND b.[fld_Producto cliente] = ?"
        sql = f"""
        WITH base AS (
            SELECT
                {ejecutivo_sql} AS ejecutivo,
                CAST(b.fld_Ciclo AS INT) AS ciclo,
                CAST(b.fld_Contenido AS INT) AS contenido,
                CAST(b.[fld_MM$ Monto] AS FLOAT) AS monto
            FROM dbo.tmp_bench_STH b
            LEFT JOIN dbo.tmp_carterizado_STH c
                ON b.fld_Rut = c.rut
               AND CONVERT(date, c.mes_carterizado) = ?
            WHERE b.fecha_carga = (
                SELECT MIN(t.fecha_carga)
                FROM dbo.tmp_bench_STH t
                WHERE t.fecha_carga BETWEEN ? AND EOMONTH(?)
            )
              {filtro_producto}
              AND b.fld_Empresa = ?
              AND CAST(b.fld_Ciclo AS INT) IN ({ciclo_marks})
              {extra_cycle_exec_filter}
        ),
        agg AS (
            SELECT
                ejecutivo,
                ciclo,
                SUM(monto) AS deuda_asignada,
                SUM(CASE WHEN contenido = 1 THEN monto ELSE 0 END) AS saldo_contenido
            FROM base
            GROUP BY ejecutivo, ciclo
        )
        SELECT
            agg.ejecutivo,
            agg.ciclo,
            agg.deuda_asignada,
            agg.saldo_contenido,
            m.meta_contenido_pct,
            m.ponderador_nivel_1_pct
        FROM agg
        LEFT JOIN dbo.sth_metas_mensuales m
          ON m.periodo = ?
         AND m.producto = ?
         AND m.tramo = CONCAT('Ciclo ', agg.ciclo)
         AND m.activo = 1
        """

        params = [
            periodo, periodo, periodo,
            *([] if config["producto_cliente"] is None else [config["producto_cliente"]]),
            config["empresa"], *ciclos, *params_exec, periodo, config["nombre_meta"],
        ]
        rows = run_query(sql, tuple(params))

    detail_rows: list[dict] = []
    for row in rows:
        deuda = float(row.get("deuda_asignada") or 0)
        saldo = float(row.get("saldo_contenido") or 0)
        pct = _safe_div(saldo, deuda)
        meta = float(row.get("meta_contenido_pct") or 0)
        ponderador = float(row.get("ponderador_nivel_1_pct") or 0)
        # Productos sin meta: solo se informa la contencion; meta y cumplimiento quedan vacios.
        cumplimiento = None if _sin_meta(product_key) else _cumplimiento_meta(pct, meta)

        detail_rows.append(
            {
                "producto": product_key,
                "producto_meta": config["nombre_meta"],
                "ejecutivo": row.get("ejecutivo") or "Grupal",
                "ciclo": int(row.get("ciclo") or 0),
                "tramo": _tramo_meta(product_key, int(row.get("ciclo") or 0), periodo),
                "deuda_asignada": deuda,
                "saldo_contenido": saldo,
                "porcentaje_contenido": pct,
                "meta_contenido_pct": None if _sin_meta(product_key) else meta,
                "ponderador_nivel_1_pct": None if _sin_meta(product_key) else ponderador,
                "cumplimiento_meta": cumplimiento,
                "cumplimiento_final": cumplimiento,
            }
        )

    detail_rows.sort(key=lambda x: (x["ciclo"], x["ejecutivo"]))

    return {
        "producto": product_key,
        "producto_meta": config["nombre_meta"],
        "rows": detail_rows,
    }


@cached_view
def get_metas(filters: dict) -> list[dict]:
    """Metas activas del periodo (dbo.sth_metas_mensuales) por producto y tramo, en el orden de la pagina."""
    periodo = _period_start(filters.get("periodo"))
    sql = """
    SELECT
        LTRIM(RTRIM(producto)) AS producto,
        LTRIM(RTRIM(tramo)) AS tramo,
        CAST(meta_contenido_pct AS float) AS meta_contenido_pct,
        CAST(ponderador_nivel_1_pct AS float) AS ponderador_nivel_1_pct
    FROM dbo.sth_metas_mensuales
    WHERE periodo = ?
      AND activo = 1
    """
    orden_producto = {config["nombre_meta"]: GENERAL_PRODUCT_ORDER[key] for key, config in PRODUCT_CONFIG.items()}
    orden_tramo = {"Ciclo 0": 0, **TRAMO_ORDER}
    rows = [
        {
            "periodo": periodo,
            "producto": row.get("producto") or "",
            "tramo": row.get("tramo") or "",
            "meta_contenido_pct": row.get("meta_contenido_pct"),
            "ponderador_nivel_1_pct": row.get("ponderador_nivel_1_pct"),
        }
        for row in run_query(sql, (periodo,))
    ]
    rows.sort(key=lambda r: (orden_producto.get(r["producto"], 99), orden_tramo.get(r["tramo"], 99), r["tramo"]))
    return rows


# Ultima gestion del RUT en el mes: la mas reciente de la cartera STH en el CRM, de cualquier usuario, sin el
# discador (sus codigos no son una gestion de la ejecutiva). Se muestra en el detalle y se puede filtrar.
SIN_GESTION = "SIN GESTION"
ULTIMA_GESTION_SQL = """
    SELECT rut, RespuestaGestion, GestionFecha, telefono
    FROM (
        SELECT
            g.rut,
            g.RespuestaGestion,
            g.GestionFecha,
            g.telefono,
            ROW_NUMBER() OVER (PARTITION BY g.rut ORDER BY g.GestionFecha DESC, g.GestionHora DESC) AS rn
        FROM dbo.tmp_GEST_CRM g
        WHERE g.cartera = 530
          AND g.GestionFecha >= ?
          AND g.GestionFecha < DATEADD(MONTH, 1, CAST(? AS date))
          AND g.AccionGestion <> 'Gestion Discador'
    ) x
    WHERE rn = 1
"""


def _ultimas_gestiones_mes(periodo: str) -> dict[str, dict]:
    """Ultima gestion de cada RUT del mes, en cache: es la misma para todas las paginas del detalle."""
    def cargar() -> dict[str, dict]:
        return {
            str(r.get("rut") or "").strip(): {
                "respuesta": (r.get("RespuestaGestion") or "").strip(),
                "fecha": str(r.get("GestionFecha") or ""),
                "telefono": str(r.get("telefono") or "").strip(),
            }
            for r in run_query(ULTIMA_GESTION_SQL, (periodo, periodo))
        }
    return cached(("sth", "ultimas_gestiones", periodo), cargar)


# Mejor gestion del RUT en el mes: contacto titular de mayor prioridad (y la mas reciente dentro de ella).
PRIORIDAD_MEJOR_GESTION = [
    "COMPROMISO DE PAGO TELEFONICO",
    "COMPROMISO HTML",
    "OFERTA HIPOTECARIA",
    "OFERTA DERIVACIÓN EN LINEA",
    "OFERTA CAMPAÑA",
    "APOYO EN LINEA CAMPAÑA HB",
    "OFERTA CAMPAÑA WHATSAPP",
    "POSTERGA FECHA DE PAGO",
    "SOLICITA RENEGOCIAR",
    "TRAMITANDO CAMPAÑA RENEGOCIACION",
    "CLIENTE PAGO O REGULARIZO",
    "CLIENTE TITULAR CORTA LLAMADO",
    "RECHAZA PAGAR",
    "POSTERGAR LLAMADO",
    "CESANTE",
    "CIERRE DE PRODUCTO",
    "DESCONOCE DEUDA",
    "TÉRMINO DE CONTRATO",
    "FRAUDE",
    "ENFERMEDAD GRAVE - PROPIA",
    "SOBRECARGA FINANCIERA POR IMPREVISTOS MAYORES",
    "ENFERMEDAD PROPIA O TERCERO",
    "ENFERMEDAD GRAVE - DE UN FAMILIAR DIRECTO",
    "EMERGENCIA FAMILIAR RELEVANTE - FALLECIMIENTO",
    "EMERGENCIA FAMILIAR RELEVANTE - ACCIDENTES",
    "GASTOS MÉDICOS O URGENCIAS NO CUBIERTAS POR S",
    "REDUCCIÓN DE JORNADA",
    "TRAMITANDO SEGURO",
    "CAÍDA DE COMISIONES",
    "INUBICABLE",
]
_PRIORIDAD_CASES = "\n".join(
    f"WHEN N'{respuesta.replace("'", "''")}' THEN {posicion}"
    for posicion, respuesta in enumerate(PRIORIDAD_MEJOR_GESTION, start=1)
)
MEJOR_GESTION_SQL = f"""
    SELECT rut, UsuarioGestion, RespuestaGestion, GestionFecha, telefono
    FROM (
        SELECT
            g.rut,
            g.UsuarioGestion,
            g.RespuestaGestion,
            g.GestionFecha,
            g.telefono,
            ROW_NUMBER() OVER (
                PARTITION BY g.rut
                ORDER BY
                    CASE g.RespuestaGestion
                        {_PRIORIDAD_CASES}
                        ELSE 999
                    END,
                    g.GestionFecha DESC,
                    g.GestionHora DESC
            ) AS rn
        FROM dbo.tmp_GEST_CRM g
        WHERE g.cartera = 530
          AND g.GestionFecha >= ?
          AND g.GestionFecha < DATEADD(MONTH, 1, CAST(? AS date))
          AND g.AccionGestion = 'CONTACTO TITULAR'
    ) x
    WHERE rn = 1
"""


def _mejores_gestiones_mes(periodo: str) -> dict[str, dict]:
    """Mejor gestion de cada RUT del mes, en cache: es la misma para todas las paginas del detalle."""
    def cargar() -> dict[str, dict]:
        return {str(r.get("rut") or "").strip(): r for r in run_query(MEJOR_GESTION_SQL, (periodo, periodo))}
    return cached(("sth", "mejores_gestiones", periodo), cargar)


@cached_view
def get_filter_values(periodo: str | None = None) -> dict:
    sql_periodos = """
    SELECT DISTINCT CONVERT(char(10), DATEFROMPARTS(YEAR(fecha_carga), MONTH(fecha_carga), 1), 126) AS periodo
    FROM dbo.tmp_bench_STH
    WHERE fecha_carga IS NOT NULL
    ORDER BY periodo DESC
    """
    periodos = [r["periodo"] for r in run_query(sql_periodos) if r.get("periodo")]

    # Con periodo, solo los ejecutivos carterizados ese mes (los que tienen datos en las vistas).
    periodo_sql = "WHERE CONVERT(date, mes_carterizado) = ?" if periodo else ""
    sql_ejecutivos = f"""
    SELECT DISTINCT ISNULL(NULLIF(LTRIM(RTRIM(ejecutivo)), ''), 'Grupal') AS ejecutivo
    FROM dbo.tmp_carterizado_STH
    {periodo_sql}
    ORDER BY ejecutivo
    """
    params = (_period_start(periodo),) if periodo else ()
    ejecutivos = [r["ejecutivo"] for r in run_query(sql_ejecutivos, params) if r.get("ejecutivo")]
    if periodo:
        # Los integrantes del grupal no estan carterizados, pero tienen fila propia en las vistas.
        integrantes = {n for nombres in _grupal_members(_period_start(periodo)).values() for n in nombres}
        ejecutivos = sorted(set(ejecutivos) | integrantes)
        # Con reglas multiproducto la fila 'Grupal' se reemplaza por sus integrantes en todas las vistas.
        if integrantes and _reglas_multiproducto(_period_start(periodo)):
            ejecutivos = [e for e in ejecutivos if e.strip().lower() != "grupal"]

    productos_detalle = sorted({config["producto_cliente"] for config in PRODUCT_CONFIG.values() if config["producto_cliente"]})

    # Valores del filtro "Ultima gestion" del detalle: las ultimas gestiones que hay en el mes.
    ultimas_gestiones: list[str] = []
    mejores_gestiones: list[str] = []
    if periodo:
        respuestas = {u["respuesta"] for u in _ultimas_gestiones_mes(_period_start(periodo)).values() if u["respuesta"]}
        ultimas_gestiones = sorted(respuestas) + [SIN_GESTION]
        mejores = {
            (m.get("RespuestaGestion") or "").strip()
            for m in _mejores_gestiones_mes(_period_start(periodo)).values()
        }
        mejores_gestiones = sorted(v for v in mejores if v) + [SIN_GESTION]

    return {
        "periodos": periodos,
        "ejecutivos": ejecutivos,
        "productos": PRODUCT_ORDER,
        "productos_detalle": productos_detalle,
        "ciclos": list(range(0, 8)),
        "ultimas_gestiones": ultimas_gestiones,
        "mejores_gestiones": mejores_gestiones,
    }


@cached_view
def get_detail_view(filters: dict) -> list[dict]:
    periodo = _period_start(filters.get("periodo"))
    ejecutivo_filter = (filters.get("ejecutivo") or "").strip().lower()
    productos_con_ciclo = _products_with_cycle_config(periodo)
    integrantes_grupal = _grupal_members(periodo)
    multiproducto = _reglas_multiproducto(periodo)
    vigencias = _vigencias(periodo)
    fotos = _fotos(periodo)

    result: list[dict] = []
    for product in _productos_del_periodo(periodo):
        # La consulta del producto no depende del ejecutivo: se guarda una vez por periodo.
        data = copy.deepcopy(
            cached(
                ("sth", "detalle_producto", periodo, product),
                lambda: _build_detail_for_product(periodo, product, productos_con_ciclo),
            )
        )
        rows = _expand_grupal(data["rows"], integrantes_grupal.get(product, []))
        rows = _aplicar_fotos_grupal(rows, product, vigencias, fotos)
        rows = _expand_cartera_de(rows, product, vigencias, fotos)
        rows = _aplicar_cumplimiento_fijo(rows, product, periodo)

        # Con reglas multiproducto la cartera 'Grupal' solo se mide en su propio bloque.
        sin_grupal = product != "multiproducto" if multiproducto else product in ("hipotecario", "consumo")
        if sin_grupal:
            rows = [r for r in rows if (r.get("ejecutivo") or "").strip().lower() != "grupal"]

        if ejecutivo_filter:
            rows = [r for r in rows if (r.get("ejecutivo") or "").strip().lower() == ejecutivo_filter]

        sin_meta = _sin_meta(product)
        cycle_totals: list[dict] = []
        grouped: dict[int, dict] = {}
        # La deuda del grupal viene repetida en cada integrante: se suma una sola vez por ciclo.
        grupal_sumado: set[int] = set()
        # Igual con la cartera compartida (cartera_de): se suma la de la duena, o la copia si la duena no esta.
        propias = {
            ((r.get("ejecutivo") or "").strip().lower(), int(r["ciclo"])) for r in rows if not r.get("compartida")
        }
        compartida_sumada: set[tuple[str, int]] = set()
        # El integrante con foto de antes del cambio no suma si hay otro integrante con la cartera de hoy.
        grupal_hoy = {int(r["ciclo"]) for r in rows if r.get("grupal") and not r.get("foto")}

        def _repetida(row) -> bool:
            if not row.get("compartida"):
                return False
            clave = (row["cartera_de"].strip().lower(), int(row["ciclo"]))
            if clave in propias or clave in compartida_sumada:
                return True
            compartida_sumada.add(clave)
            return False

        for row in rows:
            ciclo = int(row["ciclo"])
            item = grouped.setdefault(
                ciclo,
                {
                    "ciclo": ciclo,
                    "tramo": _tramo_meta(product, ciclo, periodo),
                    "deuda_asignada": 0.0,
                    "saldo_contenido": 0.0,
                    "meta_contenido_pct": float(row.get("meta_contenido_pct") or 0),
                    "ponderador_nivel_1_pct": float(row.get("ponderador_nivel_1_pct") or 0),
                },
            )
            if row.get("grupal"):
                if row.get("foto") and ciclo in grupal_hoy:
                    continue
                if ciclo in grupal_sumado:
                    continue
                grupal_sumado.add(ciclo)
            if _repetida(row):
                continue
            item["deuda_asignada"] += float(row.get("deuda_asignada") or 0)
            item["saldo_contenido"] += float(row.get("saldo_contenido") or 0)

        for ciclo in sorted(grouped.keys()):
            item = grouped[ciclo]
            pct = _safe_div(item["saldo_contenido"], item["deuda_asignada"])
            cumplimiento_meta = None if sin_meta else _cumplimiento_meta(pct, item["meta_contenido_pct"])
            cycle_totals.append(
                {
                    "ciclo": ciclo,
                    "tramo": item["tramo"],
                    "deuda_asignada": item["deuda_asignada"],
                    "saldo_contenido": item["saldo_contenido"],
                    "porcentaje_contenido": pct,
                    "meta_contenido_pct": None if sin_meta else item["meta_contenido_pct"],
                    "ponderador_nivel_1_pct": None if sin_meta else item["ponderador_nivel_1_pct"],
                    "cumplimiento_meta": cumplimiento_meta,
                    "cumplimiento_final": cumplimiento_meta,
                }
            )

        by_ejecutivo: dict[str, dict] = {}
        for row in rows:
            ejecutivo = row["ejecutivo"]
            row_exec = by_ejecutivo.setdefault(
                ejecutivo,
                {
                    "ejecutivo": ejecutivo,
                    "ciclos": {},
                },
            )
            row_exec["ciclos"][str(row["ciclo"])] = row

        for row_exec in by_ejecutivo.values():
            ciclos_data = list(row_exec["ciclos"].values())
            if sin_meta:
                row_exec["cumplimiento_final"] = None
                continue
            if not ciclos_data:
                row_exec["cumplimiento_final"] = 0.0
                continue

            if product == "consumo":
                row_exec["cumplimiento_final"] = _cap(
                    sum(float(x.get("cumplimiento_meta") or 0) * (float(x.get("ponderador_nivel_1_pct") or 0) / 100.0) for x in ciclos_data)
                )
            elif product == "pyme":
                row_exec["cumplimiento_final"] = _cap(
                    sum(float(x.get("cumplimiento_meta") or 0) * (float(x.get("ponderador_nivel_1_pct") or 0) / 100.0) for x in ciclos_data)
                )
            elif product == "hipotecario" and not multiproducto:
                # Hasta septiembre 2026: el ciclo con mas deuda. Desde octubre pondera como los demas.
                elegido = max(ciclos_data, key=lambda x: float(x.get("deuda_asignada") or 0))
                row_exec["cumplimiento_final"] = float(elegido.get("cumplimiento_meta") or 0)
            else:
                row_exec["cumplimiento_final"] = _cap(
                    sum(float(x.get("cumplimiento_meta") or 0) * (float(x.get("ponderador_nivel_1_pct") or 0) / 100.0) for x in ciclos_data)
                )

            for data in ciclos_data:
                data["cumplimiento_final"] = row_exec["cumplimiento_final"]

        pivot_rows = list(by_ejecutivo.values())
        def _min_ciclo(row):
            ciclos = [int(c) for c in row["ciclos"].keys()]
            return min(ciclos) if ciclos else 99

        # Grupal siempre al final del bloque.
        def _es_grupal(row):
            return 1 if str(row["ejecutivo"]).strip().lower() == "grupal" else 0

        if product in ("hipotecario", "pyme"):
            # Escalera: primero los ejecutivos del ciclo 1, luego ciclo 2, etc.
            pivot_rows.sort(key=lambda x: (_es_grupal(x), _min_ciclo(x), str(x["ejecutivo"] or "")))
        else:
            pivot_rows.sort(key=lambda x: (_es_grupal(x), str(x["ejecutivo"] or "")))

        deuda_total_final = 0.0
        suma_final_ponderada = 0.0
        grupal_ponderado = False
        ejecutivos_bloque = {str(r["ejecutivo"]).strip().lower() for r in pivot_rows}
        solo_grupal = lambda r: r["ciclos"] and all(x.get("grupal") for x in r["ciclos"].values())
        con_foto = lambda r: any(x.get("foto") for x in r["ciclos"].values())
        hay_grupal_hoy = any(solo_grupal(r) and not con_foto(r) for r in pivot_rows)
        for row_exec in pivot_rows:
            # Los integrantes del grupal comparten la misma deuda: pesa una sola vez (la de hoy, no la de una foto).
            if solo_grupal(row_exec):
                if con_foto(row_exec) and hay_grupal_hoy:
                    continue
                if grupal_ponderado:
                    continue
                grupal_ponderado = True
            # La cartera compartida pesa en la duena (si esta en el bloque), no de nuevo en la copia.
            deuda_ref = sum(
                float(x.get("deuda_asignada") or 0)
                for x in row_exec["ciclos"].values()
                if not (x.get("compartida") and x["cartera_de"].strip().lower() in ejecutivos_bloque)
            )
            deuda_total_final += deuda_ref
            suma_final_ponderada += float(row_exec.get("cumplimiento_final") or 0) * deuda_ref

        total_cumplimiento_final = (suma_final_ponderada / deuda_total_final) if deuda_total_final else 0.0
        if sin_meta:
            total_cumplimiento_final = None

        for item in cycle_totals:
            item["cumplimiento_final"] = total_cumplimiento_final

        result.append(
            {
                "producto": product,
                "producto_meta": data["producto_meta"],
                "periodo": periodo,
                "rows": rows,
                "pivot_rows": pivot_rows,
                "ciclos": sorted(grouped.keys()),
                "totales_por_ciclo": cycle_totals,
                "cumplimiento_final_bloque": total_cumplimiento_final,
            }
        )

    return result


def get_operations_detail_view(filters: dict, ver_rut: bool = False) -> dict:
    """Detalle por operacion. ver_rut: el RUT solo se entrega a quienes no son ejecutivos."""
    periodo = _period_start(filters.get("periodo"))
    ultima_gestion = str(filters.get("ultima_gestion") or "").strip()
    mejor_gestion = str(filters.get("mejor_gestion") or "").strip()
    operacion = str(filters.get("operacion") or "").strip()
    ejecutivo = str(filters.get("ejecutivo") or "").strip()
    producto = str(filters.get("producto") or "").strip()
    ciclo = str(filters.get("ciclo") or "").strip()
    contenido = str(filters.get("contenido") or "").strip()
    page = max(1, int(filters.get("page") or 1))
    page_size = min(500, max(1, int(filters.get("page_size") or 100)))
    offset = (page - 1) * page_size

    # Carteras que ve el ejecutivo: la propia, la que trabajo antes de un cambio a mitad de mes (cartera_de) y,
    # si es integrante, la del grupal (los integrantes no suelen tener carterizado propio).
    carteras_ejecutivo: list[str] = []
    params_where_ejecutivo: list[str] = []
    con_grupal = False
    if ejecutivo and ejecutivo.lower() != "grupal":
        integrantes = {n.lower() for nombres in _grupal_members(periodo).values() for n in nombres}
        con_grupal = ejecutivo.lower() in integrantes
        carteras_ejecutivo = [ejecutivo] + sorted({
            v["cartera_de"] for (nombre, _), v in _vigencias(periodo).items()
            if nombre == ejecutivo.lower() and v["cartera_de"]
        })

    carterizado_filter = ""
    join_type = "LEFT JOIN"
    params: list = [periodo, periodo]
    where_clauses = []

    if carteras_ejecutivo and not con_grupal and len(carteras_ejecutivo) == 1:
        carterizado_filter = "AND LTRIM(RTRIM(car.ejecutivo)) = ?"
        params.append(ejecutivo)
        join_type = "INNER JOIN"
    elif carteras_ejecutivo:
        nombres = carteras_ejecutivo + (["Grupal"] if con_grupal else [])
        where_clauses.append(f"base.ejecutivo IN ({','.join('?' for _ in nombres)})")
        params_where_ejecutivo = nombres

    params.extend([periodo, periodo])

    # Con filtro de ultima o mejor gestion se calculan para todas las operaciones (no solo las de la pagina).
    # Primero van los parametros de los CTE (en su orden) y despues los del WHERE.
    gestion_ctes = ""
    gestion_joins = ""
    for valor, alias, nombre, sql in (
        (ultima_gestion, "ug", "ultima", ULTIMA_GESTION_SQL),
        (mejor_gestion, "mg", "mejor", MEJOR_GESTION_SQL),
    ):
        if not valor:
            continue
        gestion_ctes += f", {nombre} AS ({sql})"
        gestion_joins += f"\n    LEFT JOIN {nombre} {alias} ON {alias}.rut = base.rut"
        params.extend([periodo, periodo])
    params.extend(params_where_ejecutivo)
    for valor, alias in ((ultima_gestion, "ug"), (mejor_gestion, "mg")):
        if not valor:
            continue
        if valor.upper() == SIN_GESTION:
            where_clauses.append(f"NULLIF(LTRIM(RTRIM({alias}.RespuestaGestion)), '') IS NULL")
        else:
            where_clauses.append(f"LTRIM(RTRIM({alias}.RespuestaGestion)) = ?")
            params.append(valor)

    if ejecutivo.lower() == "grupal":
        where_clauses.append("base.ejecutivo = 'Grupal'")
    if operacion:
        where_clauses.append("CAST(base.operacion AS VARCHAR(100)) LIKE ?")
        params.append(f"%{operacion}%")
    if producto:
        where_clauses.append("base.producto = ?")
        params.append(producto)
    if ciclo:
        where_clauses.append("CAST(base.ciclo AS VARCHAR(20)) = ?")
        params.append(ciclo)
    if contenido in {"0", "1"}:
        where_clauses.append("base.contenido = ?")
        params.append(int(contenido))

    extra_where = ""
    if where_clauses:
        extra_where = "WHERE " + " AND ".join(where_clauses)

    page_sql = f"""
    WITH carterizado AS (
        SELECT
            car.rut,
            MAX(NULLIF(LTRIM(RTRIM(car.ejecutivo)), '')) AS ejecutivo
        FROM dbo.tmp_carterizado_STH car
        WHERE car.mes_carterizado >= ?
          AND car.mes_carterizado < DATEADD(DAY, 1, CAST(? AS date))
          {carterizado_filter}
        GROUP BY car.rut
    ),
    base AS (
        SELECT
            bench.fld_Rut AS rut,
            ISNULL(car.ejecutivo, 'Grupal') AS ejecutivo,
            bench.fld_Operaciones AS operacion,
            CASE WHEN TRY_CAST(bench.fld_Contenido AS INT) <> 0 THEN 1 ELSE 0 END AS contenido,
            TRY_CAST(bench.fld_Ciclo AS INT) AS ciclo,
            CAST(ISNULL(bench.[fld_MM$ Monto], 0) AS FLOAT) AS deuda,
            bench.[fld_Producto cliente] AS producto
        FROM dbo.tmp_bench_STH bench
        {join_type} carterizado car
            ON bench.fld_Rut = car.rut
        WHERE bench.fecha_carga = (
            SELECT MIN(t.fecha_carga)
            FROM dbo.tmp_bench_STH t
            WHERE t.fecha_carga >= ?
              AND t.fecha_carga < DATEADD(MONTH, 1, CAST(? AS date))
        )
    ){gestion_ctes}
    SELECT
        base.*,
        COUNT_BIG(1) OVER () AS total_count
    FROM base
    {gestion_joins}
    {extra_where}
    ORDER BY base.ciclo, base.deuda DESC, base.operacion
    OFFSET ? ROWS FETCH NEXT ? ROWS ONLY
    OPTION (RECOMPILE)
    """

    page_rows = run_query(page_sql, tuple([*params, offset, page_size]))
    total = int(page_rows[0].get("total_count") or 0) if page_rows else 0

    unique_ruts: list = []
    seen_ruts: set[str] = set()
    for row in page_rows:
        rut = row.get("rut")
        key = str(rut or "").strip()
        if key and key not in seen_ruts:
            seen_ruts.add(key)
            unique_ruts.append(rut)

    commitment_by_rut: dict[str, dict] = {}

    if unique_ruts:
        rut_marks = ",".join("?" for _ in unique_ruts)
        commitment_sql = f"""
        WITH ranked AS (
            SELECT
                fc.RutCliente,
                fc.FechaCompromiso,
                ROW_NUMBER() OVER (
                    PARTITION BY fc.RutCliente
                    ORDER BY fc.FechaGestion DESC, fc.FechaCompromiso DESC
                ) AS rn
            FROM dbo.tmp_FECHA_COMPROMISO_CRM fc
            WHERE fc.cartera = 530
              AND fc.FechaGestion >= ?
              AND fc.FechaGestion < DATEADD(MONTH, 1, CAST(? AS date))
              AND fc.RutCliente IN ({rut_marks})
        )
        SELECT RutCliente, FechaCompromiso
        FROM ranked
        WHERE rn = 1
        """
        for row in run_query(commitment_sql, tuple([periodo, periodo, *unique_ruts])):
            commitment_by_rut[str(row.get("RutCliente") or "").strip()] = row

    ultimas_mes = _ultimas_gestiones_mes(periodo) if page_rows else {}
    mejores_mes = _mejores_gestiones_mes(periodo) if page_rows else {}
    rows = []
    for row in page_rows:
        rut_key = str(row.get("rut") or "").strip()
        management = mejores_mes.get(rut_key, {})
        commitment = commitment_by_rut.get(rut_key, {})
        ultima = ultimas_mes.get(rut_key, {})
        rows.append(
            {
                "periodo": periodo,
                **({"rut": rut_key} if ver_rut else {}),
                "ejecutivo": row.get("ejecutivo") or "Grupal",
                "operacion": row.get("operacion"),
                "contenido": int(row.get("contenido") or 0),
                "ciclo": row.get("ciclo"),
                "deuda": float(row.get("deuda") or 0),
                "producto": row.get("producto") or "",
                "usuario_gestion": management.get("UsuarioGestion") or "",
                "mejor_gestion": management.get("RespuestaGestion") or "",
                "gestion_fecha": str(management.get("GestionFecha") or ""),
                "telefono_gestion": management.get("telefono") or "",
                "fecha_compromiso": str(commitment.get("FechaCompromiso") or ""),
                "ultima_gestion": ultima.get("respuesta") or "",
                "ultima_gestion_fecha": ultima.get("fecha") or "",
                "ultima_gestion_telefono": ultima.get("telefono") or "",
            }
        )

    return {
        "data": rows,
        "total": total,
        "page": page,
        "page_size": page_size,
    }


@cached_view
def get_general_view(filters: dict) -> list[dict]:
    detail = get_detail_view(filters)
    producto_grupal = _producto_grupal(_period_start(filters.get("periodo")))
    vigencias = _vigencias(_period_start(filters.get("periodo")))
    by_exec: dict[str, dict] = {}

    for block in detail:
        product = block["producto"]
        for row in block["rows"]:
            ejecutivo = row["ejecutivo"]
            # Grupal se muestra en la vista general solo asociado a su producto grupal
            # (TC hasta septiembre 2026, Multiproducto desde octubre).
            if str(ejecutivo).strip().lower() == "grupal" and product != producto_grupal:
                continue
            current = by_exec.setdefault(
                ejecutivo,
                {
                    "ejecutivo": ejecutivo,
                    "hipotecario": None,
                    "consumo": None,
                    "pyme": None,
                    "tarjeta": None,
                    "hipotecario_digital": None,
                    "consumo_digital": None,
                    "multiproducto": None,
                    "cumplimiento_final": 0.0,
                    "producto_trabajado": "",
                    "tramo_trabajado": "",
                    "deuda_referencia": 0.0,
                    "grupal": False,
                },
            )

            current[product] = None if row["cumplimiento_final"] is None else float(row["cumplimiento_final"])
            # Se acumula por producto: el ejecutivo puede ver varios ciclos del mismo producto.
            acc = current.setdefault("_productos", {}).setdefault(
                product,
                {"deuda": 0.0, "ciclos": [], "grupal": False, "cumplimiento_final": 0.0},
            )
            acc["deuda"] += float(row["deuda_asignada"] or 0)
            acc["ciclos"].append((int(row["ciclo"]), row["tramo"]))
            acc["grupal"] = bool(row.get("grupal"))
            acc["cumplimiento_final"] = current[product]
            if row.get("compartida"):
                acc["cartera_de"] = row["cartera_de"]
            if row.get("fecha_foto"):
                acc["fecha_foto"] = row["fecha_foto"]

    def _tramo(product: str, acc: dict) -> str:
        if product == producto_grupal == "tarjeta":
            # Hasta septiembre 2026 TC (grupal) se trabaja completo, no por tramo.
            return "Todos"
        return _tramos_trabajados([tramo for _, tramo in sorted(set(acc["ciclos"]))])

    for current in by_exec.values():
        productos = current["_productos"]
        nombre = str(current["ejecutivo"]).strip().lower()
        vigentes = {p: vigencias[(nombre, p)] for p in productos if (nombre, p) in vigencias}
        if vigentes:
            # Cambio a mitad de mes: cada producto pesa por sus dias; el trabajado es el vigente al cierre.
            peso_total = sum(v["peso"] for v in vigentes.values()) or 1.0
            product = max(vigentes, key=lambda p: (vigentes[p]["hasta"], productos[p]["deuda"]))
            current["cumplimiento_final"] = sum(
                productos[p]["cumplimiento_final"] * v["peso"] for p, v in vigentes.items()
            ) / peso_total
            current["detalle_proporcional"] = [
                {
                    "producto": p,
                    "tramo": _tramo(p, productos[p]),
                    "desde": v["desde"],
                    "hasta": v["hasta"],
                    "dias": v["dias"],
                    "peso": v["peso"],
                    "cumplimiento": productos[p]["cumplimiento_final"],
                    "fecha_foto": productos[p].get("fecha_foto"),
                }
                for p, v in sorted(vigentes.items(), key=lambda kv: kv[1]["desde"])
            ]
        else:
            # Producto trabajado: el de mayor deuda asignada, prefiriendo los que tienen meta.
            product = max(productos, key=lambda p: (productos[p]["cumplimiento_final"] is not None, productos[p]["deuda"]))
            current["cumplimiento_final"] = productos[product]["cumplimiento_final"]
        acc = productos[product]
        current["producto_trabajado"] = product
        current["deuda_referencia"] = acc["deuda"]
        current["grupal"] = acc["grupal"]
        current["_orden_tramo"] = min(TRAMO_ORDER.get(tramo, 99) for _, tramo in acc["ciclos"])
        current["tramo_trabajado"] = _tramo(product, acc)

    rows = list(by_exec.values())
    rows.sort(
        key=lambda x: (
            GENERAL_PRODUCT_ORDER.get(str(x.get("producto_trabajado") or "").strip().lower(), 99),
            x.get("_orden_tramo", 99),
            -float(x.get("cumplimiento_final") or 0),
            str(x.get("ejecutivo") or ""),
        )
    )
    # Total: cada cartera pesa una sola vez. Los integrantes de un grupal comparten la misma deuda, y quien cambio a
    # mitad de mes aporta cada producto que vio con el cumplimiento de esa cartera (la compartida cuenta en su duena).
    carteras: dict[tuple, tuple[float, float]] = {}
    copias: dict[tuple, tuple[float, float]] = {}
    for r in rows:
        productos = r.pop("_productos")
        r.pop("_orden_tramo", None)
        if r.get("detalle_proporcional"):
            piezas = [(p, productos[p]) for p in (d["producto"] for d in r["detalle_proporcional"])]
        else:
            piezas = [(r["producto_trabajado"], productos[r["producto_trabajado"]])]
        for product, acc in piezas:
            # Los productos sin meta (digitales) no entran al cumplimiento total.
            if acc["cumplimiento_final"] is None:
                continue
            if acc["grupal"]:
                clave = ("grupal", product, _tramo(product, acc))
            else:
                clave = ("cartera", product, (acc.get("cartera_de") or r["ejecutivo"]).strip().lower())
            # La copia compartida (con foto de antes del cambio puede traer otras cifras) solo cuenta si la duena no esta.
            destino = copias if acc.get("cartera_de") or acc.get("fecha_foto") else carteras
            destino.setdefault(clave, (acc["deuda"], acc["cumplimiento_final"]))
    for clave, valor in copias.items():
        carteras.setdefault(clave, valor)
    total_deuda = sum(deuda for deuda, _ in carteras.values())
    total_cumpl = sum(deuda * cumpl for deuda, cumpl in carteras.values())
    rows.append(
        {
            "ejecutivo": "Total general",
            "hipotecario": None,
            "consumo": None,
            "pyme": None,
            "tarjeta": None,
            "hipotecario_digital": None,
            "consumo_digital": None,
            "multiproducto": None,
            "cumplimiento_final": (total_cumpl / total_deuda) if total_deuda else 0.0,
            "producto_trabajado": "",
            "tramo_trabajado": "",
            "deuda_referencia": total_deuda,
        }
    )
    return rows


def _bloque_operacion(row: dict, periodo: str, productos_con_ciclo: set[str], ciclos_ejecutivo: set[tuple]) -> tuple[str, int] | None:
    """(producto, ciclo) del bloque de la vista desglosada en que suma la operacion, con las mismas reglas
    que _build_detail_for_product y get_detail_view. None si no suma en ninguno."""
    multiproducto = _reglas_multiproducto(periodo)
    producto = _producto_de(row["producto_cliente"], row["empresa"], periodo)
    if producto is None or row["ciclo"] is None:
        return None
    ciclo = int(row["ciclo"])
    grupal = row["ejecutivo"].strip().lower() == "grupal"
    if multiproducto and grupal:
        return ("multiproducto", 0) if MULTIPRODUCTO_CICLOS[0] <= ciclo <= MULTIPRODUCTO_CICLOS[1] else None
    if grupal and (multiproducto or producto in ("hipotecario", "consumo")):
        return None
    rango = _multiciclo(producto, periodo)
    if rango:
        return (producto, 99) if rango[0] <= ciclo <= rango[1] else None
    if producto == "tarjeta":
        if ciclo == 0:
            return ("tarjeta", 0)
        return ("tarjeta", 99) if 1 <= ciclo <= 6 else None
    if ciclo not in ciclos_del_periodo(producto, periodo):
        return None
    if producto in productos_con_ciclo and not grupal and (row["ejecutivo"].strip().lower(), producto, ciclo) not in ciclos_ejecutivo:
        return None
    return producto, ciclo


def get_operaciones_excel(filters: dict) -> list[dict]:
    """Operaciones del primer bench del mes que suman en la vista desglosada, con su bloque (producto y ciclo)."""
    periodo = _period_start(filters.get("periodo"))
    sql = f"""
    SELECT
        b.fld_Rut AS rut,
        {_ejecutivo_sql("c")} AS ejecutivo,
        b.fld_Operaciones AS operacion,
        TRY_CAST(b.fld_Ciclo AS INT) AS ciclo,
        CAST(b.fld_Contenido AS INT) AS contenido,
        CAST(b.[fld_MM$ Monto] AS FLOAT) AS monto,
        b.[fld_Producto cliente] AS producto_cliente,
        b.fld_Empresa AS empresa
    FROM dbo.tmp_bench_STH b
    LEFT JOIN dbo.tmp_carterizado_STH c
        ON b.fld_Rut = c.rut
       AND CONVERT(date, c.mes_carterizado) = ?
    WHERE b.fecha_carga = (
        SELECT MIN(t.fecha_carga)
        FROM dbo.tmp_bench_STH t
        WHERE t.fecha_carga BETWEEN ? AND EOMONTH(?)
    )
    """
    ciclos_ejecutivo = {
        (str(r["ejecutivo"]).strip().lower(), str(r["producto"]).strip().lower(), int(r["ciclo"]))
        for r in run_query(
            "SELECT ejecutivo, producto, ciclo FROM dbo.sth_ejecutivos_ciclo WHERE periodo = ? AND activo = 1",
            (periodo,),
        )
        if r.get("ejecutivo") and r.get("producto") and r.get("ciclo") is not None
    }
    productos_con_ciclo = _products_with_cycle_config(periodo)
    # Quien trabajo una cartera antes de un cambio a mitad de mes: (duena, producto, ciclo) -> [ejecutivos].
    # Si hay foto de antes del cambio (dbo.sth_bench_foto), sus operaciones van en vez de la copia de las de hoy.
    fotos = _fotos(periodo)
    compartidas: dict[tuple[str, str, int], list[str]] = {}
    filas: list[dict] = []
    for v in _vigencias(periodo).values():
        if not v["cartera_de"]:
            continue
        for c in v["ciclos"]:
            if (v["ejecutivo"].lower(), v["producto"], c) not in fotos:
                compartidas.setdefault((v["cartera_de"].strip().lower(), v["producto"], c), []).append(v["ejecutivo"])
    for r in _fotos_operaciones(periodo):
        v = _vigencias(periodo).get((r["ejecutivo"].lower(), r["producto"]))
        # Cartera compartida (cartera_de) o grupal que el integrante dejo a mitad de mes.
        if not v or not (v["cartera_de"] or r["producto"] == "multiproducto") or r["ciclo"] not in v["ciclos"]:
            continue
        contenido = int(r.get("contenido") or 0) == 1
        filas.append({
            "producto": r["producto"],
            "ciclo": r["ciclo"],
            "tramo": _tramo_meta(r["producto"], r["ciclo"], periodo),
            "ejecutivo": v["ejecutivo"],
            "rut": r["rut"],
            "operacion": r["operacion"],
            "ciclo_bench": r["ciclo_bench"],
            "producto_cliente": r["producto_cliente"],
            "deuda": r["monto"],
            "contenido": contenido,
            "saldo_contenido": r["monto"] if contenido else 0.0,
            "compartida": True,
            "fecha_foto": r["fecha_foto"],
        })
    for row in run_query(sql, (periodo, periodo, periodo)):
        bloque = _bloque_operacion(row, periodo, productos_con_ciclo, ciclos_ejecutivo)
        if bloque is None:
            continue
        producto, ciclo = bloque
        monto = float(row["monto"] or 0)
        contenido = int(row["contenido"] or 0) == 1
        fila = {
            "producto": producto,
            "ciclo": ciclo,
            "tramo": _tramo_meta(producto, ciclo, periodo),
            "ejecutivo": row["ejecutivo"],
            "rut": row["rut"],
            "operacion": row["operacion"],
            "ciclo_bench": row["ciclo"],
            "producto_cliente": row["producto_cliente"],
            "deuda": monto,
            "contenido": contenido,
            "saldo_contenido": monto if contenido else 0.0,
        }
        filas.append(fila)
        for nombre in compartidas.get((row["ejecutivo"].strip().lower(), producto, ciclo), []):
            filas.append({**fila, "ejecutivo": nombre, "compartida": True})
    return filas

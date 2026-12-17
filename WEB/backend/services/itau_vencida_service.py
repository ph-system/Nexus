from __future__ import annotations

from datetime import date, datetime

from cache import cached_view
from database import run_query
from services import itau_factura_ajustes
from services._comunes import cap_fraccion as _cap, clean_text as _clean_text, in_list as _in_list, periodo_from_fecha as _periodo_from_fecha, razon as _safe_div


DEFAULT_EXECUTIVE = "PHOENIX"
GESTOR_PHOENIX = "PHOENIX"


def _parse_fecha_carga(value: str | None) -> str:
    text = _clean_text(value)
    if not text:
        rows = run_query(
            """
            SELECT TOP 1 CONVERT(char(10), fecha_carga, 126) AS fecha_carga
            FROM dbo.contencion_itau_vencida
            WHERE fecha_carga IS NOT NULL
              AND GESTOR = ?
            GROUP BY fecha_carga
            ORDER BY fecha_carga DESC
            """,
            (GESTOR_PHOENIX,),
        )
        if not rows or not rows[0].get("fecha_carga"):
            raise RuntimeError("No hay fechas de carga disponibles para Itaú Vencida")
        return str(rows[0]["fecha_carga"])

    if len(text) >= 10:
        text = text[:10]

    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass

    raise RuntimeError(f"Fecha de carga inválida: {value}")


PRODUCTOS = ("CONSUMO", "HIPOTECARIO")
CUMPLIMIENTO_MAX = 1.3


def _load_metas(periodo: str) -> dict[str, dict]:
    """Metas de la ultima vigencia <= periodo: {producto: {"ponderacion": x, "fases": {fase: meta}}}."""
    metas: dict[str, dict] = {}
    for row in run_query(
        """
        SELECT producto, fase, CAST(meta_contencion AS float) AS meta_contencion, CAST(ponderacion AS float) AS ponderacion
        FROM dbo.itau_vencida_metas
        WHERE activo = 1
          AND periodo = (SELECT MAX(periodo) FROM dbo.itau_vencida_metas WHERE activo = 1 AND periodo <= ?)
        """,
        (periodo,),
    ):
        producto = _clean_text(row.get("producto")).upper()
        entry = metas.setdefault(producto, {"ponderacion": float(row.get("ponderacion") or 0), "fases": {}})
        entry["fases"][int(row["fase"])] = float(row.get("meta_contencion") or 0)
    return metas


# Carterizado del mes deduplicado por RUT (o por operacion), para no duplicar saldos. Las filas con oper (noviembre
# 2026, SQL/024) cruzan por operacion y las sin oper por RUT: dos cruces por igualdad para mantener el HASH JOIN.
BASE_CTE = f"""
WITH carterizado AS (
    SELECT
        LTRIM(RTRIM(c.rut)) AS rut,
        NULLIF(LTRIM(RTRIM(c.oper)), '') AS oper,
        LTRIM(RTRIM(c.ejecutivo)) AS ejecutivo,
        ROW_NUMBER() OVER (
            PARTITION BY COALESCE(NULLIF(LTRIM(RTRIM(c.oper)), ''), LTRIM(RTRIM(c.rut)))
            ORDER BY c.fecha_carga DESC, c.id DESC
        ) AS rn
    FROM dbo.tmp_carterizado_ITAU_VENCIDA c
    WHERE c.mes_carterizado = ?
), base AS (
    SELECT
        ISNULL(NULLIF(COALESCE(cop.ejecutivo, car.ejecutivo), ''), '{DEFAULT_EXECUTIVE}') AS Ejecutivo,
        b.RUT,
        CASE UPPER(LTRIM(RTRIM(b.GLOSA_TIPO_CARTERA)))
            WHEN 'CONSUMO' THEN 'CONSUMO'
            WHEN 'VIVIENDA' THEN 'HIPOTECARIO'
            ELSE 'OTRO'
        END AS Producto,
        CAST(b.FASE_PROY_MAX AS int) AS Fase,
        COALESCE(CAST(b.SALDO_INI AS float), 0) AS SALDO_INI,
        COALESCE(CAST(b.SALDO_CONT AS float), 0) AS SALDO_CONT,
        b.OPER,
        b.NOMBRE,
        COALESCE(CAST(b.RENE_MES AS int), 0) AS RENE_MES
    FROM dbo.contencion_itau_vencida b
    -- HASH: sin el hint SQL Server recalcula el carterizado por cada fila de la contencion (~20 s).
    LEFT HASH JOIN carterizado car
        ON car.rut = CONVERT(varchar(20), b.RUT)
       AND car.rn = 1
       AND car.oper IS NULL
    LEFT HASH JOIN carterizado cop
        ON cop.oper = LTRIM(RTRIM(b.OPER))
       AND cop.rn = 1
    WHERE b.fecha_carga = ?
      AND b.GESTOR = ?
      /*MEDIBLES*/
)
"""

# Columnas de la contencion que se pueden usar como filtro de casos medibles (lista blanca:
# el nombre de columna se interpola en el SQL, los valores siempre van como parametros).
COLUMNAS_MEDIBLES = ("DETALLE_MARCA", "CANAL", "PRODUCTO", "SEGMENTO", "FASE_PROY_MAX")
# Siempre se mide el canal de terreno y las fases 4 a 7 (Hipotecario no tiene meta en la 7).
# No se configuran: valen para todos los meses.
FILTROS_FIJOS = {"CANAL": ("TERRENO PREJUDICIAL",), "FASE_PROY_MAX": ("4", "5", "6", "7")}


def filtros_fijos() -> list[dict]:
    return [{"columna": columna, "valor": valor} for columna, valores in FILTROS_FIJOS.items() for valor in valores]


def _load_filtros_medibles(periodo: str) -> list[dict]:
    """Valores medibles del mes (periodo 'YYYY-MM' en la tabla). No se heredan del mes anterior.
    En un mes configurado, canal y fases son siempre los fijos, diga lo que diga la tabla."""
    guardados = [
        {
            "columna": _clean_text(row.get("columna")).upper(),
            "valor": _clean_text(row.get("valor")),
        }
        for row in run_query(
            """
            SELECT columna, valor
            FROM dbo.itau_vencida_filtros_medibles
            WHERE periodo = ?
              AND activo = 1
            ORDER BY columna, valor
            """,
            (periodo[:7],),
        )
    ]
    if not guardados:
        return []
    configurados = [f for f in guardados if f["columna"] not in FILTROS_FIJOS]
    return sorted(filtros_fijos() + configurados, key=lambda f: (f["columna"], f["valor"]))


def _filtros_calculo(periodo: str) -> list[dict]:
    """Filtros con que se calcula la productividad. Un mes sin casos medibles cargados muestra todo:
    solo canal y fases fijos, sin restringir detalle marca, producto ni segmento."""
    return _load_filtros_medibles(periodo) or filtros_fijos()


def _medibles_sql(filtros: list[dict], alias: str = "b") -> tuple[str, list]:
    """Solo es medible lo configurado: en cada columna con valores, el caso debe tener uno de ellos
    (columnas con AND). Una columna sin valores no restringe. Sin filtros no hay casos medibles
    (la productividad usa _filtros_calculo, que nunca llega vacio).
    alias: alias de dbo.contencion_itau_vencida en la consulta (se interpola: solo valores fijos del codigo)."""
    if not filtros:
        return "AND 1 = 0", []
    clauses: list[str] = []
    params: list = []
    for columna in COLUMNAS_MEDIBLES:
        valores = [f["valor"].upper() for f in filtros if f["columna"] == columna]
        if valores:
            clauses.append(f"AND ISNULL(UPPER(LTRIM(RTRIM({alias}.[{columna}]))), '') IN ({', '.join('?' for _ in valores)})")
            params.extend(valores)
    return "\n      ".join(clauses), params


# Filtro Medible de Contactabilidad y KPI Operacional: Hipotecario (GLOSA_TIPO_CARTERA 'VIVIENDA') se mide solo en
# las fases 4 a 6 (no tiene meta en la 7); el resto usa las fases fijas 4 a 7.
FASES_MEDIBLES_HIPOTECARIO = (4, 5, 6)


def condicion_medible(periodo: str, alias: str = "b") -> tuple[str, list]:
    """Condicion SQL (sin AND inicial) que es verdadera cuando la operacion de la contencion es medible en el mes:
    la regla de la productividad y, en Hipotecario, solo las fases FASES_MEDIBLES_HIPOTECARIO.
    Para usar en CASE WHEN ... o en un WHERE."""
    sql, params = _medibles_sql(_filtros_calculo(periodo[:7]), alias)
    fases = ", ".join(str(int(f)) for f in FASES_MEDIBLES_HIPOTECARIO)
    glosa = f"ISNULL(UPPER(LTRIM(RTRIM({alias}.GLOSA_TIPO_CARTERA))), '')"
    # Solo Consumo y Vivienda (Hipotecario), los productos con meta: Comercial u otra glosa no es medible.
    productos = (
        f"AND {glosa} IN ('CONSUMO', 'VIVIENDA')"
        f" AND ({glosa} <> 'VIVIENDA' OR TRY_CAST({alias}.FASE_PROY_MAX AS int) IN ({fases}))"
    )
    return f"(1 = 1 {sql} {productos})", params


def _base_cte(periodo: str, fecha_carga: str, filtros: list[dict]) -> tuple[str, list]:
    medibles_sql, medibles_params = _medibles_sql(filtros)
    return BASE_CTE.replace("/*MEDIBLES*/", medibles_sql), [periodo, fecha_carga, GESTOR_PHOENIX, *medibles_params]


@cached_view
def get_filter_values(fecha_carga: str | None = None) -> dict:
    fechas_carga = [
        r["fecha_carga"]
        for r in run_query(
            """
            -- Meses anteriores: solo su ultima carga; mes actual: todas las cargas.
            WITH f AS (
                SELECT DISTINCT CAST(fecha_carga AS date) AS fecha
                FROM dbo.contencion_itau_vencida
                WHERE fecha_carga IS NOT NULL
                  AND GESTOR = ?
            )
            SELECT CONVERT(char(10), fecha, 126) AS fecha_carga
            FROM (SELECT fecha, MAX(fecha) OVER (PARTITION BY YEAR(fecha), MONTH(fecha)) AS ultima FROM f) x
            WHERE fecha = ultima
               OR fecha >= DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1)
            ORDER BY fecha DESC
            """,
            (GESTOR_PHOENIX,),
        )
        if r.get("fecha_carga")
    ]

    ejecutivos: list[str] = []
    if fechas_carga:
        fecha_carga = fecha_carga[:10] if fecha_carga else fechas_carga[0]
        periodo = _periodo_from_fecha(fecha_carga)
        cte_sql, cte_params = _base_cte(periodo, fecha_carga, _filtros_calculo(periodo))
        ejecutivos = [
            r["Ejecutivo"]
            for r in run_query(
                cte_sql + "SELECT DISTINCT Ejecutivo FROM base ORDER BY Ejecutivo",
                tuple(cte_params),
            )
            if r.get("Ejecutivo")
        ]

    return {
        "fechas_carga": fechas_carga,
        "ejecutivos": ejecutivos,
    }


def _empty_acc() -> dict:
    return {
        "casos": set(),
        "operaciones": 0,
        "saldo_ini": 0.0,
        "saldo_cont": 0.0,
        **_empty_productos(),
        "fases": {},
    }


def _empty_productos() -> dict:
    return {producto: {"saldo_ini": 0.0, "saldo_cont": 0.0, "meta_monto": 0.0} for producto in PRODUCTOS}


def _add(acc: dict, row: dict, metas: dict) -> None:
    saldo_ini = float(row.get("Saldo_Ini") or 0)
    saldo_cont = float(row.get("Saldo_Cont") or 0)
    acc["operaciones"] += int(row.get("Operaciones") or 0)
    acc["saldo_ini"] += saldo_ini
    acc["saldo_cont"] += saldo_cont

    # Solo las fases con meta entran al cumplimiento del producto.
    producto = row.get("Producto")
    meta_fase = metas.get(producto, {}).get("fases", {}).get(row.get("Fase"))
    if meta_fase is None:
        return
    fase = acc["fases"].setdefault(row.get("Fase"), _empty_productos())
    for target in (acc[producto], fase[producto]):
        target["saldo_ini"] += saldo_ini
        target["saldo_cont"] += saldo_cont
        target["meta_monto"] += saldo_ini * meta_fase


def _producto_values(out: dict, producto: str, data: dict) -> float | None:
    key = producto.lower()
    cumplimiento = _cap(_safe_div(data["saldo_cont"], data["meta_monto"]), CUMPLIMIENTO_MAX) if data["meta_monto"] else None
    out[f"{key}_saldo_ini"] = data["saldo_ini"]
    out[f"{key}_saldo_cont"] = data["saldo_cont"]
    out[f"{key}_meta_monto"] = data["meta_monto"]
    out[f"{key}_cumplimiento"] = cumplimiento
    return cumplimiento


def _fases_detalle(acc: dict, metas: dict) -> list[dict]:
    """Detalle por fase del ejecutivo: solo fases con meta; sin cumplimiento final porque la ponderacion es por producto."""
    fases = sorted({fase for producto in PRODUCTOS for fase in metas.get(producto, {}).get("fases", {})})
    detalle = []
    for fase in fases:
        data = acc["fases"].get(fase, _empty_productos())
        item = {"fase": fase}
        for producto in PRODUCTOS:
            _producto_values(item, producto, data[producto])
            item[f"{producto.lower()}_meta_pct"] = metas.get(producto, {}).get("fases", {}).get(fase)
        detalle.append(item)
    return detalle


def _result(nombre: str, casos: int, acc: dict, metas: dict) -> dict:
    out = {
        "ejecutivo": nombre,
        "casos": casos,
        "operaciones": acc["operaciones"],
        "saldo_ini": acc["saldo_ini"],
        "saldo_cont": acc["saldo_cont"],
        "pct_contencion": _safe_div(acc["saldo_cont"], acc["saldo_ini"]),
    }

    ponderado = 0.0
    peso_total = 0.0
    for producto in PRODUCTOS:
        cumplimiento = _producto_values(out, producto, acc[producto])
        if cumplimiento is not None:
            peso = metas.get(producto, {}).get("ponderacion", 0.0)
            ponderado += cumplimiento * peso
            peso_total += peso

    # Si el ejecutivo no tiene saldo con meta en un producto, su ponderacion se reparte en el otro.
    out["cumplimiento"] = _safe_div(ponderado, peso_total) if peso_total else None
    out["fases"] = _fases_detalle(acc, metas)
    return out


# Cobertura Terreno (informativa, no pondera): % de RUT de Terreno Prejudicial con visita en terreno previa al pago.
META_COBERTURA_TERRENO = 0.8
# Cartera Itau Vencida en el CRM de gestiones (dbo.tmp_GEST_CRM).
CRM_CARTERA = 523
# Canales de dbo.kpi_accion_canal que validan lo contenido (cualquier llamada, incluido el discador, o visita).
CANALES_GESTION_CONTENCION = ("LLAMADA", "TERRENO")


def _cobertura_terreno(periodo: str, fecha_carga: str, ejecutivo: str = "") -> dict[str, tuple[int, int]]:
    """{ejecutivo: (ruts, ruts_cubiertos)} sobre todos los RUT Terreno Prejudicial de la contencion, cualquier fase.
    Un RUT esta cubierto si tuvo una gestion TERRENO en el mes antes de pagar. La fecha de pago es la primera carga
    de contencion del mes en que el RUT aparece con saldo contenido; si aun no paga, vale cualquier visita hasta la fecha."""
    sql, params = _cobertura_terreno_sql(
        periodo,
        fecha_carga,
        ejecutivo,
        f"""SELECT
        u.Ejecutivo,
        COUNT(*) AS Ruts,
        SUM({CUBIERTO_SQL}) AS Cubiertos""",
        "GROUP BY u.Ejecutivo",
    )
    return {
        (row.get("Ejecutivo") or DEFAULT_EXECUTIVE): (int(row.get("Ruts") or 0), int(row.get("Cubiertos") or 0))
        for row in run_query(sql, tuple(params))
    }


# RUT cubierto: visita en terreno en el mes antes del pago (o, si aun no paga, hasta la fecha consultada).
CUBIERTO_SQL = "CASE WHEN t.RUT IS NOT NULL AND (p.fecha_pago IS NULL OR t.primera_visita < p.fecha_pago) THEN 1 ELSE 0 END"


@cached_view
def get_cobertura_detalle(filters: dict) -> list[dict]:
    """Una fila por ejecutivo y RUT de Terreno Prejudicial con su fecha de pago, primera visita y si quedo cubierto
    (la cuenta por ejecutivo da la cobertura terreno del resumen)."""
    fecha_carga = _parse_fecha_carga(filters.get("fecha_carga"))
    sql, params = _cobertura_terreno_sql(
        _periodo_from_fecha(fecha_carga),
        fecha_carga,
        "",
        f"""SELECT
        u.Ejecutivo,
        u.RUT,
        CONVERT(char(10), p.fecha_pago, 126) AS fecha_pago,
        CONVERT(char(10), t.primera_visita, 126) AS primera_visita,
        {CUBIERTO_SQL} AS Cubierto""",
        "",
    )
    filas = [
        {
            "ejecutivo": row.get("Ejecutivo") or DEFAULT_EXECUTIVE,
            "rut": str(int(row["RUT"])) if row.get("RUT") is not None else "",
            "fecha_pago": _clean_text(row.get("fecha_pago")) or None,
            "primera_visita": _clean_text(row.get("primera_visita")) or None,
            "cubierto": bool(row.get("Cubierto")),
        }
        for row in run_query(sql, tuple(params))
    ]
    filas.sort(key=lambda f: (f["ejecutivo"] == DEFAULT_EXECUTIVE, f["ejecutivo"], f["rut"]))
    return filas


def _cobertura_terreno_sql(periodo: str, fecha_carga: str, ejecutivo: str, select_sql: str, group_sql: str) -> tuple[str, list]:
    """Consulta de la cobertura terreno; select_sql/group_sql definen el nivel (ejecutivo o RUT)."""
    cte_sql = BASE_CTE.replace("/*MEDIBLES*/", f"AND UPPER(LTRIM(RTRIM(b.CANAL))) IN ({_in_list(CANALES_NEGOCIOS)})")
    params: list = [periodo, fecha_carga, GESTOR_PHOENIX, periodo, fecha_carga, GESTOR_PHOENIX, periodo, fecha_carga]
    filter_sql = ""
    if ejecutivo:
        filter_sql = "WHERE UPPER(u.Ejecutivo) = UPPER(LTRIM(RTRIM(?)))"
        params.append(ejecutivo)
    sql = (
        cte_sql
        + f""", univ AS (
        SELECT DISTINCT Ejecutivo, RUT FROM base
    ), pago AS (
        SELECT RUT, MIN(fecha_carga) AS fecha_pago
        FROM (
            SELECT RUT, fecha_carga
            FROM dbo.contencion_itau_vencida
            WHERE fecha_carga >= ?
              AND fecha_carga <= ?
              AND GESTOR = ?
              AND UPPER(LTRIM(RTRIM(CANAL))) IN ({_in_list(CANALES_NEGOCIOS)})
            GROUP BY RUT, fecha_carga
            HAVING SUM(COALESCE(CAST(SALDO_CONT AS float), 0)) > 0
        ) x
        GROUP BY RUT
    ), terreno AS (
        -- Basta con la primera visita del mes: si es anterior al pago, el RUT esta cubierto.
        SELECT TRY_CAST(g.rut AS bigint) AS RUT, MIN(CAST(g.GestionFecha AS date)) AS primera_visita
        FROM dbo.tmp_GEST_CRM g
        INNER JOIN dbo.kpi_accion_canal ac
            ON ac.valor = UPPER(LTRIM(RTRIM(g.AccionGestion)))
           AND ac.canal = 'TERRENO'
        WHERE g.cartera = {CRM_CARTERA}
          AND g.GestionFecha >= ?
          AND g.GestionFecha <= ?
        GROUP BY TRY_CAST(g.rut AS bigint)
    )
    {select_sql}
    FROM univ u
    LEFT JOIN pago p
        ON p.RUT = u.RUT
    LEFT JOIN terreno t
        ON t.RUT = u.RUT
    {filter_sql}
    {group_sql}
    -- Sin el hint SQL Server cruza las gestiones del CRM con nested loops y la consulta pasa de 4 s a mas de 10 min.
    OPTION (HASH JOIN)
    """
    )
    return sql, params


def _cobertura_values(ruts: int, cubiertos: int) -> dict:
    return {
        "cobertura_ruts": ruts,
        "cobertura_cubiertos": cubiertos,
        "cobertura_pct": _safe_div(cubiertos, ruts) if ruts else None,
    }


@cached_view
def get_general(filters: dict) -> dict:
    fecha_carga = _parse_fecha_carga(filters.get("fecha_carga"))
    ejecutivo = _clean_text(filters.get("ejecutivo"))
    if not ejecutivo:
        return _general(fecha_carga)

    # Filtrar por ejecutivo dentro del SQL hace que SQL Server elija un plan mucho peor (de 3 s a 2 min para
    # algunos ejecutivos). Se calcula la vista completa (queda en cache) y se deja solo al ejecutivo: el total
    # filtrado es la fila de ese ejecutivo, igual que antes.
    data = get_general({"fecha_carga": fecha_carga})
    clave = ejecutivo.upper()
    rows = [row for row in data["rows"] if str(row["ejecutivo"]).strip().upper() == clave]
    if rows:
        total = {**rows[0], "ejecutivo": "Total general"}
    else:
        total = _result("Total general", 0, _empty_acc(), _load_metas(data["periodo"]))
        total.update(_cobertura_values(0, 0))
    return {**data, "rows": rows, "total": total}


def _general(fecha_carga: str) -> dict:
    periodo = _periodo_from_fecha(fecha_carga)

    # Sin casos medibles cargados se muestra todo (solo canal y fases fijos).
    filtros_medibles = _load_filtros_medibles(periodo)
    medibles_configurados = bool(filtros_medibles)
    filtros_medibles = filtros_medibles or filtros_fijos()
    cte_sql, params = _base_cte(periodo, fecha_carga, filtros_medibles)
    params += [periodo, fecha_carga, GESTOR_PHOENIX, periodo, fecha_carga]

    # Lo contenido solo cuenta si el RUT tuvo una gestion telefonica o en terreno en el mes antes de pagar.
    # Sin contenido valido el caso sigue en la meta (saldo inicial) con contenido 0. La fecha de pago es la
    # primera carga de contencion del mes en que el RUT aparece con saldo contenido.
    sql = (
        cte_sql
        + _pago_gestion_cte()
        + f"""
    SELECT
        b.Ejecutivo,
        b.Producto,
        b.Fase,
        b.RUT,
        b.OPER,
        COUNT(*) AS Operaciones,
        SUM(b.SALDO_INI) AS Saldo_Ini,
        SUM(CASE WHEN {CONTENIDO_VALIDO_SQL} THEN b.SALDO_CONT ELSE 0 END) AS Saldo_Cont
    FROM base b
    LEFT JOIN pago p
        ON p.RUT = b.RUT
    LEFT JOIN gestion ge
        ON ge.RUT = b.RUT
    GROUP BY b.Ejecutivo, b.Producto, b.Fase, b.RUT, b.OPER
    -- Ver _cobertura_terreno: sin el hint el cruce con el CRM se va a nested loops y no termina.
    OPTION (HASH JOIN)
    """
    )

    metas = _load_metas(periodo)
    ajuste = itau_factura_ajustes.ajustes(periodo)
    excluidas = ajuste["excluidas"] if ajuste else {}
    por_ejecutivo: dict[str, dict] = {}
    total = _empty_acc()
    for row in run_query(sql, tuple(params)):
        # Lo que el banco no pago en la factura y no se puede apelar no cuenta como contenido.
        if itau_factura_ajustes.clave(row.get("RUT"), row.get("OPER")) in excluidas:
            row["Saldo_Cont"] = 0.0
        nombre = row.get("Ejecutivo") or DEFAULT_EXECUTIVE
        acc = por_ejecutivo.setdefault(nombre, _empty_acc())
        acc["casos"].add(row.get("RUT"))
        total["casos"].add(row.get("RUT"))
        _add(acc, row, metas)
        _add(total, row, metas)

    # La cobertura se mide sobre todo Terreno Prejudicial: un ejecutivo puede tenerla aunque no tenga casos medibles.
    cobertura = _cobertura_terreno(periodo, fecha_carga)
    for nombre in cobertura:
        por_ejecutivo.setdefault(nombre, _empty_acc())

    rows = []
    for nombre, acc in sorted(por_ejecutivo.items()):
        result = _result(nombre, len(acc["casos"]), acc, metas)
        result.update(_cobertura_values(*cobertura.get(nombre, (0, 0))))
        rows.append(result)
    total_result = _result("Total general", len(total["casos"]), total, metas)
    total_result.update(
        _cobertura_values(sum(r for r, _ in cobertura.values()), sum(c for _, c in cobertura.values()))
    )
    metas_vista = [
        {
            "producto": producto,
            "fase": fase,
            "meta_contencion": meta,
            "ponderacion": metas[producto]["ponderacion"],
        }
        for producto in PRODUCTOS
        if producto in metas
        for fase, meta in sorted(metas[producto]["fases"].items())
    ]

    return {
        "fecha_carga": fecha_carga,
        "periodo": periodo,
        "metas": metas_vista,
        "filtros_medibles": filtros_medibles,
        "medibles_configurados": medibles_configurados,
        "ajuste_factura": ajuste["resumen"] if ajuste else None,
        "meta_cobertura_terreno": META_COBERTURA_TERRENO,
        "rows": rows,
        "total": total_result,
    }


def _pago_gestion_cte() -> str:
    """CTE pago (primera carga del mes con saldo contenido del RUT) y gestion (primera gestion telefonica o en terreno
    del mes). Parametros: periodo, fecha_carga, GESTOR, periodo, fecha_carga."""
    return f""", pago AS (
        SELECT RUT, MIN(fecha_carga) AS fecha_pago
        FROM (
            SELECT RUT, fecha_carga
            FROM dbo.contencion_itau_vencida
            WHERE fecha_carga >= ?
              AND fecha_carga <= ?
              AND GESTOR = ?
            GROUP BY RUT, fecha_carga
            HAVING SUM(COALESCE(CAST(SALDO_CONT AS float), 0)) > 0
        ) x
        GROUP BY RUT
    ), gestion AS (
        SELECT TRY_CAST(g.rut AS bigint) AS RUT, MIN(CAST(g.GestionFecha AS date)) AS primera_gestion
        FROM dbo.tmp_GEST_CRM g
        INNER JOIN dbo.kpi_accion_canal ac
            ON ac.valor = UPPER(LTRIM(RTRIM(g.AccionGestion)))
           AND ac.canal IN ({_in_list(CANALES_GESTION_CONTENCION)})
        WHERE g.cartera = {CRM_CARTERA}
          AND g.GestionFecha >= ?
          AND g.GestionFecha <= ?
        GROUP BY TRY_CAST(g.rut AS bigint)
    )
    """


# Lo contenido solo cuenta si el RUT tuvo una gestion antes de pagar (o, si aun no paga, hasta la fecha).
CONTENIDO_VALIDO_SQL = "ge.primera_gestion IS NOT NULL AND (p.fecha_pago IS NULL OR ge.primera_gestion < p.fecha_pago)"


@cached_view
def get_contencion_detalle(filters: dict) -> list[dict]:
    """Una fila por operacion medible con el ejecutivo del carterizado, igual que get_general: saldo_cont es el
    contenido valido (con gestion antes del pago) y la suma por ejecutivo, producto y fase con meta da el resumen.
    meta_pct = meta de contencion de su producto y fase (None: no entra al cumplimiento)."""
    fecha_carga = _parse_fecha_carga(filters.get("fecha_carga"))
    periodo = _periodo_from_fecha(fecha_carga)
    metas = _load_metas(periodo)
    ajuste = itau_factura_ajustes.ajustes(periodo)
    excluidas = ajuste["excluidas"] if ajuste else {}
    pagos_factura = ajuste.get("fecha_pago", {}) if ajuste else {}
    cte_sql, params = _base_cte(periodo, fecha_carga, _filtros_calculo(periodo))
    params += [periodo, fecha_carga, GESTOR_PHOENIX, periodo, fecha_carga]
    rows = run_query(
        cte_sql
        + _pago_gestion_cte()
        + f"""
    SELECT
        b.Ejecutivo, b.RUT, b.NOMBRE, b.OPER, b.Producto, b.Fase, b.SALDO_INI,
        b.SALDO_CONT AS Saldo_Cont_Banco,
        CASE WHEN {CONTENIDO_VALIDO_SQL} THEN b.SALDO_CONT ELSE 0 END AS Saldo_Cont,
        CONVERT(char(10), p.fecha_pago, 126) AS fecha_pago,
        CONVERT(char(10), ge.primera_gestion, 126) AS primera_gestion
    FROM base b
    LEFT JOIN pago p
        ON p.RUT = b.RUT
    LEFT JOIN gestion ge
        ON ge.RUT = b.RUT
    OPTION (HASH JOIN)
    """,
        tuple(params),
    )
    filas = []
    for row in rows:
        clave = itau_factura_ajustes.clave(row.get("RUT"), row.get("OPER"))
        motivo = excluidas.get(clave)
        pago_factura = pagos_factura.get(clave)
        filas.append(
            {
                "ejecutivo": row.get("Ejecutivo") or DEFAULT_EXECUTIVE,
                "rut": str(int(row["RUT"])) if row.get("RUT") is not None else "",
                "nombre": _clean_text(row.get("NOMBRE")),
                "operacion": _clean_text(row.get("OPER")),
                "producto": row.get("Producto"),
                "fase": row.get("Fase"),
                "saldo_ini": float(row.get("SALDO_INI") or 0),
                "saldo_cont_banco": float(row.get("Saldo_Cont_Banco") or 0),
                "saldo_cont": 0.0 if motivo else float(row.get("Saldo_Cont") or 0),
                "fecha_pago": _clean_text(row.get("fecha_pago")) or None,
                "primera_gestion": _clean_text(row.get("primera_gestion")) or None,
                # FECHA_PAGO de la factura del banco (dia real del pago); None si el mes no tiene factura o la
                # operacion no viene en ella.
                "fecha_pago_factura": pago_factura.isoformat() if pago_factura else None,
                "meta_pct": metas.get(row.get("Producto"), {}).get("fases", {}).get(row.get("Fase")),
                # Contenido que no cuenta por la factura del banco (honorario 0 o no facturado, sin apelacion).
                "ajuste_factura": motivo,
            }
        )
    filas.sort(key=lambda f: (f["ejecutivo"] == DEFAULT_EXECUTIVE, f["ejecutivo"], f["rut"], f["operacion"]))
    return filas


# Canal que define los negocios (renegociaciones) de Itau Vencida; el Call/Contact Center es de Itau Vigente.
CANALES_NEGOCIOS = ("TERRENO PREJUDICIAL",)


# Desde octubre 2026 una renegociacion cuenta como negocio solo si la operacion tiene saldo contenido.
NEGOCIOS_CON_CONTENIDO_DESDE = "2026-10-01"


def negocios_sql(periodo: str) -> str:
    """Condicion SQL de negocio sobre el CTE base: renegociada en el mes (RENE_MES = 1) y, desde octubre 2026,
    con saldo contenido."""
    sql = "RENE_MES = 1"
    if periodo >= NEGOCIOS_CON_CONTENIDO_DESDE:
        sql += " AND SALDO_CONT > 0"
    return sql


def negocios_where(periodo: str, ajuste: dict | None) -> str:
    """Condicion SQL de los negocios. Con factura del mes se trae todo el universo y negocios_filtrar deja los
    negocios de la contencion mas las RENE de la factura (asi no se arma una lista larga de operaciones en el SQL)."""
    return "1 = 1" if ajuste else negocios_sql(periodo)


def negocios_filtrar(rows: list[dict], periodo: str, ajuste: dict | None) -> list[dict]:
    """Con factura del mes: negocio = la regla de negocios_sql (RENE_MES de la contencion) o renegociada segun la
    factura (FLAG_RENE_MES). Cada fila queda con ORIGEN (Contencion / Factura). Requiere RENE_MES en las filas."""
    if not ajuste:
        return rows
    rene = ajuste["rene"]
    out = []
    for row in rows:
        contencion = int(row.get("RENE_MES") or 0) == 1 and (
            periodo < NEGOCIOS_CON_CONTENIDO_DESDE or float(row.get("SALDO_CONT") or 0) > 0
        )
        if contencion or itau_factura_ajustes.clave(row.get("RUT"), row.get("OPER")) in rene:
            out.append({**row, "ORIGEN": "Contención" if contencion else "Factura"})
    return out


def negocios_result(rows: list[dict]) -> dict:
    """Negocios = operaciones renegociadas en el mes (ver negocios_sql): resumen por ejecutivo y detalle."""

    def _empty(nombre: str) -> dict:
        return {"ejecutivo": nombre, "negocios": 0, "ruts": set(), "saldo_ini": 0.0, "saldo_cont": 0.0}

    por_ejecutivo: dict[str, dict] = {}
    total = _empty("Total general")
    detalle = []
    for row in rows:
        nombre = row.get("Ejecutivo") or DEFAULT_EXECUTIVE
        acc = por_ejecutivo.setdefault(nombre, _empty(nombre))
        saldo_ini = float(row.get("SALDO_INI") or 0)
        saldo_cont = float(row.get("SALDO_CONT") or 0)
        for target in (acc, total):
            target["negocios"] += 1
            target["ruts"].add(row.get("RUT"))
            target["saldo_ini"] += saldo_ini
            target["saldo_cont"] += saldo_cont
        detalle.append(
            {
                "ejecutivo": nombre,
                "rut": str(int(row["RUT"])) if row.get("RUT") is not None else "",
                "nombre": _clean_text(row.get("NOMBRE")),
                "operacion": _clean_text(row.get("OPER")),
                "producto": row.get("Producto"),
                "fase": row.get("Fase"),
                "saldo_ini": saldo_ini,
                "saldo_cont": saldo_cont,
                # Con factura del mes: si el negocio viene de la contencion o solo de la factura.
                "origen": row.get("ORIGEN"),
            }
        )

    def _out(acc: dict) -> dict:
        return {**acc, "ruts": len(acc["ruts"])}

    # PHOENIX (lo que no cruza con carterizado o no tiene gestion) va al final de las listas.
    return {
        "rows": [_out(acc) for _, acc in sorted(por_ejecutivo.items(), key=lambda item: (item[0] == DEFAULT_EXECUTIVE, item[0]))],
        "total": _out(total),
        "detalle": sorted(detalle, key=lambda d: (d["ejecutivo"] == DEFAULT_EXECUTIVE, d["ejecutivo"], d["rut"], d["operacion"])),
    }


@cached_view
def get_negocios(filters: dict) -> dict:
    fecha_carga = _parse_fecha_carga(filters.get("fecha_carga"))
    periodo = _periodo_from_fecha(fecha_carga)
    ejecutivo = _clean_text(filters.get("ejecutivo"))

    # Negocios de Vencida = todo el canal Terreno Prejudicial (sin filtro de casos medibles ni de fase).
    # El ejecutivo sale del carterizado; lo que no cruza queda en PHOENIX.
    # Con factura del mes se suman las RENE de la factura (services/itau_factura_ajustes.py).
    ajuste = itau_factura_ajustes.ajustes(periodo)
    cte_sql = BASE_CTE.replace("/*MEDIBLES*/", f"AND UPPER(LTRIM(RTRIM(b.CANAL))) IN ({_in_list(CANALES_NEGOCIOS)})")
    params: list = [periodo, fecha_carga, GESTOR_PHOENIX]
    filter_sql = ""
    if ejecutivo:
        filter_sql = "AND UPPER(Ejecutivo) = UPPER(LTRIM(RTRIM(?)))"
        params.append(ejecutivo)
    rows = run_query(
        cte_sql
        + f"""
    SELECT Ejecutivo, RUT, NOMBRE, OPER, Producto, Fase, SALDO_INI, SALDO_CONT, RENE_MES
    FROM base
    WHERE {negocios_where(periodo, ajuste)}
    {filter_sql}
    """,
        tuple(params),
    )
    rows = negocios_filtrar(rows, periodo, ajuste)
    return {
        "fecha_carga": fecha_carga,
        "periodo": periodo,
        "ajuste_factura": ajuste["resumen"] if ajuste else None,
        **negocios_result(rows),
    }

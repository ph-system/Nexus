"""KPI Operacional: lee las tablas consolidadas que arma dbo.sp_kpi_operacional_cargar (SQL/007_kpi_operacional.sql).

Sin filtro de periodo: compara el mes en curso (hasta hoy) con los 3 meses anteriores cortados al mismo dia habil
restante antes del cierre (corte equivalente). Gestiones, pagos y compromisos se calculan a ese corte y tambien al
cierre de cada mes (la ultima informacion disponible); los deltas usan el corte equivalente y la proyeccion, el cierre.
Dias habiles = lun-vie sin feriados de feriados_chile (los años fuera del catalogo cuentan solo lun-vie).

Universo:
  - Casos = RUT unico por mandante (dentro de un mandante, un RUT en dos carteras cuenta una vez). Itau es un
    mandante por cartera (ITAÚ VIGENTE / VENCIDA / CASTIGO).
  - Asignacion = la final de cada mes (no se corta por dia).
  - Gestiones: contacto al corte segun la fecha del primer contacto de cada tipo.
  - Pagos: meses cerrados = la ultima foto disponible del mes; mes actual = la ultima foto hasta hoy
    (y fecha de pago <= corte cuando la fuente la trae).
    Solo cuentan los pagos de la asignacion; los de RUT fuera de ella quedan con tramo 'Sin asignación'
    (salvo Itau Castigo: un RUT con recupero no asignado se arrastra de la asignacion del mes anterior y, si
    tampoco estaba, cuenta en Stock o MCV segun su COBRADOR_DES).
  - Compromisos generados hasta el corte, de RUT asignados.
"""

from __future__ import annotations

import calendar
from datetime import date, timedelta

from database import run_query, run_query_sets
from feriados_chile import es_habil
from services._comunes import clean as _clean
from services.itau_vencida_service import GESTOR_PHOENIX, condicion_medible


SIN_PRODUCTO = "Sin producto"
SIN_ASIGNACION = "Sin asignación"
MESES_COMPARACION = 4  # mes actual + 3 anteriores
DIMENSIONES = ("mandante", "cartera", "tramo", "producto", "zona", "canal")
# Cada mes se calcula al cierre y al corte equivalente; sufijo de las columnas SQL de cada uno.
CORTES_TIPO = {"cierre": "", "eq": "_eq"}
# Mandantes del bench STH (cartera CRM 530) cuyo monto de compromiso es la deuda de las operaciones comprometidas.
MANDANTES_DEUDA_SQL = "N'SANTANDER', N'SANTANDER ESPECIALISTA'"
# Filtro Medible (SI/NO): solo Itau Vencida, con los casos medibles que se cargan cada mes
# (dbo.itau_vencida_filtros_medibles, misma regla que la productividad).
MANDANTE_MEDIBLE = "ITAÚ VENCIDA"
# Mandantes cuyos pagos son la foto de la contencion: en el mes en curso un compromiso esta vigente (pendiente) si
# vence desde la fecha de la contencion en adelante; los que vencieron antes sin pago son rotos (incumplidos).
MANDANTES_CONTENCION = ("ITAÚ VENCIDA", "ITAÚ VIGENTE")
MEDIBLE_VALORES = ("SI", "NO")
# Itau Vencida: la asignacion (operaciones y saldo) es la de la contencion Phoenix, no el archivo Asignacion_PHOENIX
# que carga sp_kpi_operacional_cargar (le faltan operaciones, sobre todo tarjetas, y trae otro saldo). Se usa la ultima
# carga de contencion de cada mes, fases 4 a 7, glosa Consumo o Vivienda, con SALDO_INI como saldo asignado.
# Un mes sin contencion cargada sigue con kpi_asignacion.
FASES_ITV = (4, 7)


def _itv_sql(cargas: str) -> str:
    """Asignacion de Itau Vencida desde la contencion: una fila por (periodo, operacion), con las mismas columnas que
    kpi_asignacion. cargas = subconsulta con (periodo, fecha) = carga de contencion que se usa en cada mes."""
    operacion = "TRY_CAST(LTRIM(RTRIM(b.OPER)) AS decimal(20, 0))"
    return f"""
        SELECT k.periodo, N'{MANDANTE_MEDIBLE}' AS mandante, N'VENCIDA' AS cartera,
               N'Fase ' + CAST(MAX(CAST(b.FASE_PROY_MAX AS int)) AS nvarchar(2)) AS tramo,
               MAX(CASE UPPER(LTRIM(RTRIM(b.GLOSA_TIPO_CARTERA)))
                       WHEN 'CONSUMO' THEN N'Consumo' WHEN 'VIVIENDA' THEN N'Hipoteca' END) AS producto,
               CAST(NULL AS nvarchar(100)) AS zona,
               MAX(LTRIM(RTRIM(b.CANAL))) AS canal,
               CAST(MAX(b.RUT) AS bigint) AS rut,
               SUM(CAST(ISNULL(b.SALDO_INI, 0) AS float)) AS saldo,
               {operacion} AS op_num
        FROM ({cargas}) k
        INNER JOIN dbo.contencion_itau_vencida b ON b.fecha_carga = k.fecha AND b.GESTOR = N'{GESTOR_PHOENIX}'
        WHERE CAST(b.FASE_PROY_MAX AS int) BETWEEN {FASES_ITV[0]} AND {FASES_ITV[1]}
          AND UPPER(LTRIM(RTRIM(b.GLOSA_TIPO_CARTERA))) IN ('CONSUMO', 'VIVIENDA')
          AND {operacion} IS NOT NULL
        GROUP BY k.periodo, {operacion}"""

# Segmentacion de cada mandante (orden de despliegue). Los valores son los que guarda el SP de carga.
SEGMENTACION: dict[str, dict] = {
    "GM": {
        "tramo_label": "Bucket",
        "tramos": ["6-30", "31-60", "61-90", "91-150"],
    },
    "SANTANDER": {
        "cartera_label": "Producto",
        "carteras": ["Hipoteca", "Consumo", "Pyme", "TC"],
        "tramo_label": "Ciclo",
        # Todos los ciclos que traen los datos (C0, C1, ...) del producto elegido.
        "tramos_desde_datos": True,
    },
    # Mismo bench STH y cartera CRM 530; producto por empresa (PHOENIX DIGITAL = Consumo,
    # PHOENIX DIGITAL HIPOTECARIO = Hipoteca).
    "SANTANDER ESPECIALISTA": {
        "cartera_label": "Producto",
        "carteras": ["Hipoteca", "Consumo"],
        "tramo_label": "Ciclo",
        "tramos_desde_datos": True,
    },
    "SC TELEFONÍA": {
        "tramo_label": "Segmento",
        # Solo C1, C2 y C3 (el SP de carga deja fuera los demas tramos).
        "tramos": ["C1", "C2", "C3"],
    },
    "SC PILOTO": {
        "tramo_label": "Segmento",
        # Bench de mora tardia telefonia, con los segmentos de mora tardia de SC Terreno.
        "tramos": ["Susc. CV", "C5", "C6", "Pre Castigo", "Castigo"],
    },
    "BANCO INTERNACIONAL": {
        # Solo filtro de tramo: 30-90 y 90+ son la cartera Vigente; Castigo, la cartera Castigo.
        "tramo_label": "Tramo",
        "tramos": ["30-90", "90+", "Castigo"],
    },
    "SC TERRENO": {
        "tramo_label": "Segmento",
        # Entra toda la asignacion: C1 y C2 (y cualquier tramo que la regla no clasifica) quedan con su tramo.
        "tramos": ["C1", "C2", "C3", "Susc. CV", "C5", "C6", "Pre Castigo", "Castigo"],
        "zonas": ["Norte", "Metropolitana", "Sur"],
    },
    # Bench judicial (gestiones CRM 518). Pagos: Vigente = baja de la deuda con ultimo pago en el mes; Castigo = logro de
    # recupero de Procuradores (ver SQL/007).
    "SC JUDICIAL": {
        "carteras": ["VIGENTE", "CASTIGO"],
    },
    # Itau: un mandante por cartera. Canal = el de la contencion (los valores salen de los datos); Castigo no lo trae.
    "ITAÚ VIGENTE": {
        "tramo_label": "Fase",
        "tramos": ["Fase 1", "Fase 2", "Fase 3"],
        "productos": ["Consumo", "Hipoteca"],
        "canal_carteras": ["VIGENTE"],
    },
    "ITAÚ VENCIDA": {
        "tramo_label": "Fase",
        "tramos": ["Fase 4", "Fase 5", "Fase 6", "Fase 7"],
        "productos": ["Consumo", "Hipoteca"],
        "canal_carteras": ["VENCIDA"],
    },
    "ITAÚ CASTIGO": {
        "tramo_label": "Tipo",
        "tramos": ["Stock", "MCV"],
    },
    "LA ARAUCANA": {
        "carteras": ["VIGENTE", "CASTIGO", "+365"],
    },
    "FORUM": {
        # Asignacion del CRM 3.0 (documento_crm.py); pagos de Procuradores, como Castigo. Sin clasificar: el CRM no dice la cartera.
        "carteras": ["VIGENTE", "CASTIGO", "SIN CLASIFICAR"],
    },
    "TANNER": {
        "carteras": ["VIGENTE", "CASTIGO"],
    },
    # Cartera castigo sin filtros adicionales (asignacion del CRM 3.0, documento_crm.py); gestiones CRM 575,
    # pagos de dbo.tmp_veritus_pagos.
    "VERITUS": {},
}

TIPO_KPI = {
    "casos": ("int", "pct"),
    "operaciones": ("int", "pct"),
    "saldo": ("money", "pct"),
    "contactabilidad": ("pct", "pp"),
    "cobertura": ("pct", "pp"),
    "pagos": ("money", "pct"),
    "recuperacion": ("pct", "pp"),
    "gestionados": ("int", "pct"),
    "contacto_directo": ("int", "pct"),
    "contacto_indirecto": ("int", "pct"),
    "sin_contacto": ("int", "pct"),
    "compromisos": ("int", "pct"),
    "cumplidos": ("int", "pct"),
    "incumplidos": ("int", "pct"),
    "pendientes": ("int", "pct"),
    "pct_cumplidos": ("pct", "pp"),
    "pct_incumplidos": ("pct", "pp"),
    "intensidad": ("dec", "pct"),
    "sin_gestion": ("pct", "pp"),
    "no_gestionados": ("int", "pct"),
    "monto_comprometido": ("money", "pct"),
    "contactables": ("int", "pct"),
    "alcance_contacto": ("pct", "pp"),
    "contactables_logrados": ("int", "pct"),
    "contactables_pendientes": ("int", "pct"),
    "avance_alcance": ("pct", "pp"),
    # Promesas por cliente (mismo criterio que el panel de Contactabilidad).
    "clientes_promesa": ("int", "pct"),
    "pct_clientes_promesa": ("pct", "pp"),
    "clientes_promesa_cumplida": ("int", "pct"),
    "pct_clientes_promesa_cumplida": ("pct", "pp"),
}


def _safe_div(num: float, den: float) -> float | None:
    return num / den if den else None


def _iso(value) -> str | None:
    return value.isoformat() if hasattr(value, "isoformat") else value


# ------------------------------------------------------------
# Cortes
# ------------------------------------------------------------
def _fin_de_mes(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def _como_fecha(valor) -> date | None:
    if valor is None:
        return None
    return valor if isinstance(valor, date) else date.fromisoformat(str(valor)[:10])


def pagos_al(periodo: str, hoy: date, mandantes: list[str] | None = None) -> dict[str, date]:
    """Hasta que dia llegan los pagos de cada mandante en el periodo (el archivo de pagos no llega todos los dias).

    Se toma la misma foto que usa el KPI (la ultima <= hoy de cada fuente). Si la fuente trae fecha de pago, el
    ultimo pago, pero al menos el dia anterior a la foto (un dia sin pagos no atrasa la fecha); si no la trae (foto
    del estado de la cartera, p. ej. la contencion), la fecha de la foto."""
    mand_sql = f" AND p.mandante IN ({', '.join('?' for _ in mandantes)})" if mandantes else ""
    filas = run_query(
        f"""
        SELECT p.mandante, p.fuente, MAX(p.fecha_pago) AS pago, MAX(p.fecha_foto) AS foto
        FROM dbo.kpi_pagos_diario p
        INNER JOIN (
            SELECT fuente, MAX(fecha_foto) AS foto
            FROM dbo.kpi_pagos_diario
            WHERE periodo = ? AND fecha_foto <= ?
            GROUP BY fuente
        ) f ON f.fuente = p.fuente AND f.foto = p.fecha_foto
        WHERE p.periodo = ?{mand_sql}
        GROUP BY p.mandante, p.fuente""",
        [periodo, hoy.isoformat(), periodo, *(mandantes or [])],
    )
    out: dict[str, date] = {}
    for fila in filas:
        foto, pago = _como_fecha(fila["foto"]), _como_fecha(fila["pago"])
        hasta = max(pago, foto - timedelta(days=1)) if pago else foto
        # Un mandante con varias fuentes (p. ej. contencion y castigo): la mas reciente.
        out[fila["mandante"]] = min(max(hasta, out.get(fila["mandante"], hasta)), hoy)
    return out


def gestiones_al(periodo: str, hoy: date) -> dict[str, date]:
    """Hasta que dia llegan las gestiones del CRM de cada mandante en el periodo (la ultima gestion cargada de sus
    carteras CRM)."""
    filas = run_query(
        """
        SELECT k.mandante, MAX(x.f) AS hasta
        FROM dbo.kpi_gestiones_rut g
        INNER JOIN dbo.kpi_crm_cartera k ON k.crm_cartera = g.crm_cartera
        CROSS APPLY (VALUES (g.fecha_primera_gestion), (g.fecha_primer_directo), (g.fecha_primer_indirecto)) x(f)
        WHERE g.periodo = ?
        GROUP BY k.mandante""",
        [periodo],
    )
    return {f["mandante"]: min(_como_fecha(f["hasta"]), hoy) for f in filas if f["hasta"] is not None}


def _fechas_datos(periodo: str, hoy: date, memo: dict | None = None) -> dict[str, dict[str, date]]:
    """{mandante: {"pagos": fecha, "gestiones": fecha}} del mes en curso (igual para todos los filtros: se guarda en
    memo durante el armado de la foto)."""
    clave = ("fechas_datos", periodo, hoy.isoformat())
    if memo is not None and clave in memo:
        return memo[clave]
    pagos, gestiones = pagos_al(periodo, hoy), gestiones_al(periodo, hoy)
    out = {m: {"pagos": pagos.get(m), "gestiones": gestiones.get(m)} for m in {*pagos, *gestiones}}
    if memo is not None:
        memo[clave] = out
    return out


def _habiles_restantes(dia: date) -> int:
    """Dias habiles despues de `dia` hasta el fin de su mes."""
    fin = _fin_de_mes(dia.year, dia.month)
    return sum(es_habil(dia + timedelta(days=i)) for i in range(1, (fin - dia).days + 1))


def _corte_equivalente(year: int, month: int, n: int) -> date:
    """Ultima fecha del mes a la que aun le quedan `n` dias habiles para el cierre."""
    fin = _fin_de_mes(year, month)
    if n <= 0:
        return fin
    habiles = [d for d in (date(year, month, i) for i in range(1, fin.day + 1)) if es_habil(d)]
    if n > len(habiles):
        return date(year, month, 1)
    return max(habiles[-n] - timedelta(days=1), date(year, month, 1))


def _cortes(hoy: date) -> list[tuple[str, date, date]]:
    """(periodo, corte al cierre, corte equivalente): mes actual hasta hoy y los 3 anteriores al cierre y al
    mismo dia habil restante que hoy."""
    out = [(f"{hoy.year:04d}-{hoy.month:02d}", hoy, hoy)]
    restantes = _habiles_restantes(hoy)
    year, month = hoy.year, hoy.month
    for _ in range(MESES_COMPARACION - 1):
        year, month = (year - 1, 12) if month == 1 else (year, month - 1)
        out.append((f"{year:04d}-{month:02d}", _fin_de_mes(year, month), _corte_equivalente(year, month, restantes)))
    return out


# ------------------------------------------------------------
# Filtros
# ------------------------------------------------------------
def _valores(filters: dict, field: str) -> list[str]:
    """Valores elegidos de un filtro (admite uno o varios), sin vacios ni repetidos."""
    raw = filters.get(field)
    if raw is None or isinstance(raw, str):
        raw = [raw]
    out: list[str] = []
    for item in raw:
        value = _clean(item)
        if value and value not in out:
            out.append(value)
    return out


def _unico(filters: dict, field: str) -> str:
    """El valor del filtro cuando se eligio exactamente uno; con ninguno o varios, ''."""
    valores = _valores(filters, field)
    return valores[0] if len(valores) == 1 else ""


def _dimension_filters(filters: dict, alias: str, include: tuple[str, ...] = DIMENSIONES) -> tuple[str, list]:
    """Filtros de mandante/cartera/tramo/producto/zona/canal (mismas columnas en asignacion y pagos)."""
    clauses: list[str] = []
    params: list = []
    for field in include:
        valores = _valores(filters, field)
        if not valores:
            continue
        sin_producto = field == "producto" and SIN_PRODUCTO in valores
        if sin_producto:
            valores = [v for v in valores if v != SIN_PRODUCTO]
        partes = []
        if valores:
            partes.append(f"{alias}.{field} IN ({', '.join('?' for _ in valores)})")
            params.extend(valores)
        if sin_producto:
            partes.append(f"{alias}.producto IS NULL")
        clauses.append(partes[0] if len(partes) == 1 else f"({' OR '.join(partes)})")
    return "".join(f" AND {c}" for c in clauses), params


def _ordered(opciones: list[str], disponibles: set[str]) -> list[dict]:
    """Opciones de la configuracion en su orden; las que no tienen datos en el mes actual van deshabilitadas.
    Valores con datos que no estan en la configuracion se agregan al final."""
    out = [{"valor": v, "con_datos": v in disponibles} for v in opciones]
    out += [{"valor": v, "con_datos": True} for v in sorted(disponibles - set(opciones))]
    return out


def _union(listas) -> list[str]:
    out: list[str] = []
    for lista in listas:
        out += [v for v in lista if v not in out]
    return out


def _combinaciones(periodo: str, memo: dict | None = None) -> list[dict]:
    """Combinaciones distintas de dimensiones del mes (pocas filas). memo: diccionario {periodo: filas} de la foto del
    dia (kpi_foto.py), para no repetir la consulta; sin memo se consulta siempre."""
    if memo is not None and periodo in memo:
        return memo[periodo]
    inicio = date(int(periodo[:4]), int(periodo[5:7]), 1)
    fin = (inicio + timedelta(days=32)).replace(day=1)
    cargas = f"""
            SELECT CAST(? AS char(7)) AS periodo, MAX(x.fecha_carga) AS fecha
            FROM dbo.contencion_itau_vencida x
            WHERE x.GESTOR = N'{GESTOR_PHOENIX}' AND x.fecha_carga >= ? AND x.fecha_carga < ?
            HAVING MAX(x.fecha_carga) IS NOT NULL"""
    sql = f"""
        SET NOCOUNT ON;
        SELECT * INTO #itv FROM ({_itv_sql(cargas)}) i;
        SELECT DISTINCT mandante, cartera, tramo, ISNULL(producto, N'{SIN_PRODUCTO}') AS producto, zona, canal
        FROM (
            SELECT mandante, cartera, tramo, producto, zona, canal
            FROM dbo.kpi_asignacion
            WHERE periodo = ? AND NOT (mandante = N'{MANDANTE_MEDIBLE}' AND EXISTS (SELECT 1 FROM #itv))
            UNION ALL
            SELECT mandante, cartera, tramo, producto, zona, canal FROM #itv
        ) x"""
    filas = run_query_sets(sql, (periodo, inicio.isoformat(), fin.isoformat(), periodo))[-1]
    if memo is not None:
        memo[periodo] = filas
    return filas


def _coincide(row: dict, filters: dict, include: tuple[str, ...] = DIMENSIONES) -> bool:
    """Mismo criterio que _dimension_filters (producto 'Sin producto' = NULL, ya normalizado en la consulta)."""
    return all(row.get(f) in _valores(filters, f) for f in include if _valores(filters, f))


def _hay_asignacion(periodo: str, filters: dict, memo: dict | None = None) -> bool:
    return any(_coincide(row, filters) for row in _combinaciones(periodo, memo))


def _fin_mes_anterior(hoy: date) -> date:
    return hoy.replace(day=1) - timedelta(days=1)


def get_filter_values(filters: dict | None = None, hoy: date | None = None, memo: dict | None = None) -> dict:
    filters = filters or {}
    hoy = hoy or date.today()
    periodo_actual = _cortes(hoy)[0][0]
    # Un segmento sin asignacion este mes sigue disponible si la tuvo el mes anterior (el dashboard muestra ese mes).
    combinaciones = _combinaciones(periodo_actual, memo) + _combinaciones(_cortes(_fin_mes_anterior(hoy))[0][0], memo)

    def distinct(field: str, include: tuple[str, ...]) -> set[str]:
        return {row[field] for row in combinaciones if row.get(field) and _coincide(row, filters, include)}

    # Los filtros especificos solo aplican con un unico mandante elegido.
    mandante = _unico(filters, "mandante")
    carteras = _valores(filters, "cartera")
    out = {
        "periodo_actual": periodo_actual,
        "mandantes": _ordered(list(SEGMENTACION), distinct("mandante", ())),
        "labels": {"cartera": "Cartera", "tramo": "Tramo", "producto": "Producto", "zona": "Zona", "canal": "Canal",
                   "medible": "Medible"},
        "visibles": {"cartera": False, "tramo": False, "producto": False, "zona": False, "canal": False,
                     "medible": False},
        "carteras": [],
        "tramos": [],
        "productos": [],
        "zonas": [],
        "canales": [],
        "medibles": [],
    }
    config = SEGMENTACION.get(mandante)
    if not config:
        return out

    out["labels"]["cartera"] = config.get("cartera_label", "Cartera")
    out["labels"]["tramo"] = config.get("tramo_label", "Tramo")

    if config.get("carteras"):
        out["visibles"]["cartera"] = True
        out["carteras"] = _ordered(config["carteras"], distinct("cartera", ("mandante",)))

    if config.get("tramos_desde_datos"):
        # (largo, texto): C2 antes que C10.
        tramos = sorted(distinct("tramo", ("mandante", "cartera")), key=lambda v: (len(v), v))
    elif config.get("tramos_por_cartera"):
        por_cartera = config["tramos_por_cartera"]
        tramos = _union(por_cartera.get(c, []) for c in carteras) if carteras else _union(por_cartera.values())
    else:
        tramos = config.get("tramos", [])
    if tramos:
        out["visibles"]["tramo"] = True
        out["tramos"] = _ordered(tramos, distinct("tramo", ("mandante", "cartera")) & set(tramos))

    productos = config.get("productos") or _union(config.get("productos_por_cartera", {}).get(c, []) for c in carteras)
    if productos:
        out["visibles"]["producto"] = True
        out["productos"] = _ordered(productos, distinct("producto", ("mandante", "cartera", "tramo")) & set(productos))

    if config.get("zonas"):
        out["visibles"]["zona"] = True
        out["zonas"] = _ordered(config["zonas"], distinct("zona", ("mandante", "cartera", "tramo", "producto")) & set(config["zonas"]))

    # Canal: sin cartera elegida o con alguna que lo trae; elegir un canal deja fuera las carteras sin canal.
    canal_carteras = config.get("canal_carteras", [])
    if canal_carteras and (not carteras or set(carteras) & set(canal_carteras)):
        out["visibles"]["canal"] = True
        out["canales"] = _ordered([], distinct("canal", ("mandante", "cartera", "tramo", "producto")))

    if mandante == MANDANTE_MEDIBLE:
        out["visibles"]["medible"] = True
        out["medibles"] = _ordered(list(MEDIBLE_VALORES), set(MEDIBLE_VALORES))
    return out


def _medible_elegido(filters: dict) -> str:
    """'SI' o 'NO' cuando aplica el filtro Medible (mandante unico Itau Vencida y un solo valor); si no, ''."""
    if _unico(filters, "mandante") != MANDANTE_MEDIBLE:
        return ""
    valores = {v.upper() for v in _valores(filters, "medible")} & set(MEDIBLE_VALORES)
    return valores.pop() if len(valores) == 1 else ""


def _medible_sql(medible: str, cortes: list[tuple[str, date, date]]) -> tuple[str, str, list]:
    """(SQL que arma #medible, condicion sobre #asig a, parametros). #medible = operaciones medibles de cada mes en
    la ultima carga de contencion Phoenix del mes, segun los medibles configurados ese mes."""
    if not medible:
        return "", "", []
    selects: list[str] = []
    params: list = []
    for periodo, _, _ in cortes:
        condicion, cond_params = condicion_medible(periodo, "b")
        selects.append(f"""
        SELECT ? AS periodo, TRY_CAST(LTRIM(RTRIM(b.OPER)) AS decimal(20, 0)) AS op_num
        FROM dbo.contencion_itau_vencida b
        WHERE b.GESTOR = ?
          AND b.fecha_carga = (
              SELECT MAX(x.fecha_carga) FROM dbo.contencion_itau_vencida x
              WHERE x.GESTOR = ? AND CONVERT(char(7), x.fecha_carga, 126) = ?
          )
          AND {condicion}""")
        params += [periodo, GESTOR_PHOENIX, GESTOR_PHOENIX, periodo, *cond_params]
    crear = f"""
    SELECT DISTINCT periodo, op_num
    INTO #medible
    FROM ({" UNION ALL ".join(selects)}
    ) m
    WHERE op_num IS NOT NULL;
    CREATE CLUSTERED INDEX IX_medible ON #medible(periodo, op_num);
"""
    existe = "EXISTS" if medible == "SI" else "NOT EXISTS"
    condicion_asig = (
        f" AND {existe} (SELECT 1 FROM #medible m WHERE m.periodo = a.periodo"
        f" AND m.op_num = a.op_num)"
    )
    return crear, condicion_asig, params


# ------------------------------------------------------------
# Dashboard
# ------------------------------------------------------------
# Sin cache aca: la pagina lee la foto del dia (kpi_foto.py), que llama a esta funcion una vez por vista.
def get_dashboard(filters: dict, hoy: date | None = None, memo: dict | None = None) -> dict:
    hoy = hoy or date.today()
    filters = {k: _valores(filters, k) for k in (*DIMENSIONES, "medible")}
    mandante = _unico(filters, "mandante")
    medible = _medible_elegido(filters)
    periodo_en_curso = _cortes(hoy)[0][0]
    # Sin asignacion del mes en curso (p. ej. primeros dias del mes): se muestra el mes anterior, ya cerrado.
    mes_anterior = not _hay_asignacion(periodo_en_curso, filters, memo)
    referencia = _fin_mes_anterior(hoy) if mes_anterior else hoy
    cortes = _cortes(referencia)
    # Cada mandante se compara con los meses anteriores a la altura de SUS datos: los pagos y las gestiones no
    # llegan todos hasta el mismo dia (p. ej. Itau Vencida con pagos al 15 se compara con noviembre a los mismos
    # dias habiles del cierre que el 15, no que hoy). Mes ya cerrado: corte equivalente = cierre, sin ajuste.
    datos_al = {} if mes_anterior else _fechas_datos(periodo_en_curso, hoy, memo)
    cortes_m = []
    for periodo, _corte, _eq in cortes[1:]:
        year, month = int(periodo[:4]), int(periodo[5:7])
        for m, fechas in datos_al.items():
            eq = {k: _corte_equivalente(year, month, _habiles_restantes(f or hoy)) for k, f in fechas.items()}
            cortes_m.append((periodo, m, eq["pagos"], eq["gestiones"]))
    medible_crear, medible_asig, medible_params = _medible_sql(medible, cortes)
    # Con filtro Medible los pagos se filtran por operacion, igual que la asignacion (por RUT entrarian pagos de
    # otras operaciones del mismo cliente, p. ej. Hipoteca fase 7).
    pagos_medible = (
        f" AND {'EXISTS' if medible == 'SI' else 'NOT EXISTS'}"
        " (SELECT 1 FROM #medible m WHERE m.periodo = p.periodo AND m.op_num = p.op_num)"
        if medible else ""
    )

    # Cargas de contencion de cada mes para la asignacion de Itau Vencida (ninguna si el filtro de mandante la excluye).
    con_itv = not filters["mandante"] or MANDANTE_MEDIBLE in filters["mandante"]
    itv_cargas = f"""
            SELECT c.periodo, MAX(x.fecha_carga) AS fecha
            FROM #cortes c
            INNER JOIN dbo.contencion_itau_vencida x
                ON x.GESTOR = N'{GESTOR_PHOENIX}'
               AND x.fecha_carga >= CAST(c.periodo + '-01' AS date)
               AND x.fecha_carga < DATEADD(month, 1, CAST(c.periodo + '-01' AS date))
            WHERE {"1 = 1" if con_itv else "1 = 0"}
            GROUP BY c.periodo"""

    dim_a_sql, dim_a_params = _dimension_filters(filters, "a")
    dim_p_sql, dim_p_params = _dimension_filters(filters, "p")
    mand_sql, mand_params = _dimension_filters(filters, "p", ("mandante",))
    cortes_values = ", ".join("(?, ?, ?)" for _ in cortes)
    # Fechas como texto ISO: el driver ODBC "SQL Server" no enlaza parametros date.
    cortes_params = [v for periodo, corte, corte_eq in cortes for v in (periodo, corte.isoformat(), corte_eq.isoformat())]
    cortes_m_sql = (
        "INSERT INTO #cortes_m (periodo, mandante, eq_pag, eq_gest) VALUES "
        + ", ".join("(?, ?, ?, ?)" for _ in cortes_m) + ";"
        if cortes_m else ""
    )
    cortes_m_params = [v for periodo, m, ep, eg in cortes_m for v in (periodo, m, ep.isoformat(), eg.isoformat())]
    # Mes en curso, Itau Vencida y Vigente: los compromisos vencen (pasan a rotos) al corte de la contencion.
    corte_estado = [
        (m, datos_al[m]["pagos"]) for m in MANDANTES_CONTENCION if m in datos_al and datos_al[m].get("pagos")
    ]
    corte_estado_sql = (
        "INSERT INTO #corte_estado (mandante, fecha) VALUES " + ", ".join("(?, ?)" for _ in corte_estado) + ";"
        if corte_estado else ""
    )
    corte_estado_params = [v for m, f in corte_estado for v in (m, f.isoformat())]
    # Con un mandante se desglosa por cartera y tramo; con ninguno o varios, por mandante.
    seg_cols = "mandante, cartera, tramo" if mandante else "mandante"
    seg_cols_a = ", ".join(f"a.{c}" for c in seg_cols.split(", "))
    seg_cols_p = ", ".join(f"p.{c}" for c in seg_cols.split(", "))

    def pagos_al_corte(tabla: str, foto: str, corte: str) -> str:
        # corte: expresion SQL del corte (c = #cortes, cm = #cortes_m del mandante).
        """Pagos al corte (con todos los segmentos del mandante: los compromisos se cruzan por RUT)."""
        return f"""
    SELECT p.periodo, p.mandante, p.cartera,
           -- Itau Vencida con asignacion desde la contencion: tramo, producto y canal de esa asignacion (cruce por
           -- operacion); un pago de una operacion fuera de ella queda 'Sin asignación'.
           CASE WHEN ip.periodo IS NULL THEN p.tramo ELSE ISNULL(i.tramo, N'{SIN_ASIGNACION}') END AS tramo,
           CASE WHEN ip.periodo IS NULL THEN p.producto ELSE i.producto END AS producto,
           p.zona,
           CASE WHEN ip.periodo IS NULL THEN p.canal ELSE ISNULL(i.canal, p.canal) END AS canal,
           p.rut, TRY_CAST(LTRIM(RTRIM(p.operacion)) AS decimal(20, 0)) AS op_num, CAST(p.monto AS float) AS monto,
           p.pago_efectivo, ISNULL(p.fecha_pago, p.fecha_foto) AS f_pago, p.fecha_foto,
           CASE WHEN f.{foto} IS NULL AND p.fecha_pago IS NULL THEN 1 ELSE 0 END AS aprox
    INTO {tabla}
    FROM dbo.kpi_pagos_diario p
    INNER JOIN #fotos f ON f.periodo = p.periodo AND f.fuente = p.fuente AND f.mandante = p.mandante
                       AND p.fecha_foto = ISNULL(f.{foto}, f.f_min)
    INNER JOIN #cortes c ON c.periodo = p.periodo
    LEFT JOIN #cortes_m cm ON cm.periodo = p.periodo AND cm.mandante = p.mandante
    LEFT JOIN #itv_periodos ip ON ip.periodo = p.periodo AND p.mandante = N'{MANDANTE_MEDIBLE}'
    LEFT JOIN #itv i ON ip.periodo IS NOT NULL AND i.periodo = p.periodo
                    AND i.op_num = TRY_CAST(LTRIM(RTRIM(p.operacion)) AS decimal(20, 0))
    WHERE (p.fecha_pago IS NULL OR p.fecha_pago <= {corte}){mand_sql};
    CREATE INDEX IX_{tabla[1:]} ON {tabla}(periodo, mandante, rut);"""

    def pagos_por_mes(tabla: str) -> str:
        """Pagos por mes (solo los de la asignacion cuentan como pagos del KPI)."""
        return f"""(
        SELECT p.periodo,
               SUM(CASE WHEN p.tramo <> N'{SIN_ASIGNACION}' THEN p.monto ELSE 0 END) AS pagos,
               SUM(CASE WHEN p.tramo = N'{SIN_ASIGNACION}' THEN p.monto ELSE 0 END) AS pagos_fuera,
               MAX(p.aprox) AS aprox,
               MAX(p.fecha_foto) AS foto
        FROM {tabla} p
        WHERE 1 = 1{dim_p_sql}{pagos_medible}
        GROUP BY p.periodo
    )"""

    # Itau Vencida: pagos de operaciones dentro de los filtros (su asignacion es por operacion, desde la contencion).
    cumplido_dims = f" AND (p.mandante <> N'{MANDANTE_MEDIBLE}' OR (1 = 1{dim_p_sql}))" if dim_p_sql else ""

    def cumplido(tabla: str) -> str:
        """Compromiso con un pago efectivo del mismo mandante + RUT desde la fecha de gestion, en una cartera que
        atiende su cartera CRM (cartera NULL en kpi_crm_cartera = cualquiera; 523 = Itau Vencida o Vigente).
        Con filtro Medible, solo cuentan los pagos de operaciones medibles (o no medibles), como en el panel de
        Contactabilidad. En Itau Vencida, ademas, solo los de operaciones dentro de los filtros (producto, fase, ...):
        el panel cuenta como cumplida la promesa de un cliente que contuvo alguna operacion del filtro."""
        return f"""EXISTS (
                       SELECT 1 FROM {tabla} p
                       WHERE p.periodo = c.periodo AND p.mandante = c.mandante AND p.rut = c.rut
                         AND p.pago_efectivo = 1
                         AND p.f_pago >= c.f_gest{pagos_medible}{cumplido_dims}
                         AND EXISTS (
                             SELECT 1 FROM dbo.kpi_crm_cartera k
                             WHERE k.crm_cartera = c.crm_cartera AND k.mandante = c.mandante
                               AND (k.cartera IS NULL OR k.cartera = p.cartera)
                         )
                   )"""

    sql = f"""
    SET NOCOUNT ON;

    CREATE TABLE #cortes (periodo CHAR(7) NOT NULL PRIMARY KEY, corte DATE NOT NULL, corte_eq DATE NOT NULL);
    INSERT INTO #cortes (periodo, corte, corte_eq) VALUES {cortes_values};
    -- Corte equivalente de cada mandante en los meses anteriores, a la altura de sus pagos y de sus gestiones.
    -- Un mandante sin fila usa el de #cortes.
    CREATE TABLE #cortes_m (periodo CHAR(7) NOT NULL, mandante NVARCHAR(100) NOT NULL, eq_pag DATE NOT NULL,
                            eq_gest DATE NOT NULL, PRIMARY KEY (periodo, mandante));
    {cortes_m_sql}
    -- Mes en curso: dia desde el que un compromiso sigue vigente, por mandante (sin fila: hoy).
    CREATE TABLE #corte_estado (mandante NVARCHAR(100) NOT NULL PRIMARY KEY, fecha DATE NOT NULL);
    {corte_estado_sql}
{medible_crear}
    -- Itau Vencida: asignacion desde la ultima carga de contencion Phoenix de cada mes (ver _itv_sql).
    SELECT * INTO #itv FROM ({_itv_sql(itv_cargas)}) i;
    CREATE CLUSTERED INDEX IX_itv ON #itv(periodo, op_num);
    SELECT DISTINCT periodo INTO #itv_periodos FROM #itv;

    -- Asignacion final de cada mes con los filtros.
    -- op_num: operacion como numero (la asignacion trae ceros a la izquierda y el CRM no).
    SELECT a.periodo, a.mandante, a.cartera, a.tramo, a.rut, a.saldo, a.op_num
    INTO #asig
    FROM (
        SELECT a.periodo, a.mandante, a.cartera, a.tramo, a.producto, a.zona, a.canal, a.rut,
               CAST(a.saldo_asignado AS float) AS saldo,
               TRY_CAST(LTRIM(RTRIM(a.operacion)) AS decimal(20, 0)) AS op_num
        FROM dbo.kpi_asignacion a
        INNER JOIN #cortes c ON c.periodo = a.periodo
        WHERE NOT (a.mandante = N'{MANDANTE_MEDIBLE}' AND a.periodo IN (SELECT periodo FROM #itv_periodos))
        UNION ALL
        SELECT periodo, mandante, cartera, tramo, producto, zona, canal, rut, saldo, op_num FROM #itv
    ) a
    WHERE 1 = 1{dim_a_sql}{medible_asig};
    CREATE CLUSTERED INDEX IX_asig ON #asig(periodo, mandante, rut);

    -- RUT asignados por mes y cartera (base de casos, gestiones, alcance y compromisos).
    SELECT DISTINCT periodo, mandante, cartera, rut
    INTO #asig_rut
    FROM #asig;
    CREATE CLUSTERED INDEX IX_asig_rut ON #asig_rut(periodo, mandante, rut);

    -- Mejor contacto por mandante + RUT asignado (lo usan el contacto y el alcance). Cada cartera CRM del RUT
    -- entra una vez aunque el RUT este en dos carteras que la comparten (Itau Vencida y Vigente = 523).
    SELECT s.periodo, s.mandante, s.rut,
           MIN(g.fecha_primera_gestion) AS f_gest,
           MIN(g.fecha_primer_directo) AS f_dir,
           MIN(g.fecha_primer_indirecto) AS f_ind,
           SUM(CAST(ISNULL(g.n_gestiones, 0) AS bigint)) AS n_gestiones
    INTO #gest
    FROM (
        SELECT DISTINCT s.periodo, s.mandante, s.rut, k.crm_cartera
        FROM #asig_rut s
        INNER JOIN dbo.kpi_crm_cartera k
            ON k.mandante = s.mandante AND (k.cartera IS NULL OR k.cartera = s.cartera)
    ) s
    INNER JOIN dbo.kpi_gestiones_rut g
        ON g.periodo = s.periodo AND g.crm_cartera = s.crm_cartera AND g.rut = s.rut
    GROUP BY s.periodo, s.mandante, s.rut;
    CREATE CLUSTERED INDEX IX_gest ON #gest(periodo, mandante, rut);

    -- Alcance de contacto: RUT asignado con contacto titular en alguno de los 3 meses anteriores, en cualquier
    -- cartera CRM del KPI (no solo la de su mandante).
    SELECT DISTINCT g.periodo, g.rut
    INTO #directos
    FROM dbo.kpi_gestiones_rut g
    WHERE g.fecha_primer_directo IS NOT NULL
      AND g.periodo >= (SELECT CONVERT(char(7), DATEADD(month, -3, CAST(MIN(periodo) + '-01' AS date)), 120) FROM #cortes)
      AND g.periodo < (SELECT MAX(periodo) FROM #cortes);
    CREATE CLUSTERED INDEX IX_directos ON #directos(periodo, rut);

    SELECT DISTINCT s.periodo, s.mandante, s.rut
    INTO #hist
    FROM #asig_rut s
    CROSS APPLY (VALUES (1), (2), (3)) m(n)
    INNER JOIN #directos d
        ON d.periodo = CONVERT(char(7), DATEADD(month, -m.n, CAST(s.periodo + '-01' AS date)), 120)
       AND d.rut = s.rut;

    -- Foto de pagos de cada fuente: meses cerrados = la ultima foto disponible del mes (aunque llegue despues
    -- del cierre); mes actual = la ultima <= hoy (si no hay, la primera).
    -- f_eq: la ultima foto <= corte equivalente (si el corte equivalente es el cierre, con la regla del cierre).
    --  Por fuente y mandante: f_ok mira todas las fotos de la fuente; f_eq, el corte equivalente del mandante.
    SELECT DISTINCT p.periodo, p.fuente, p.mandante, p.fecha_foto
    INTO #pf
    FROM dbo.kpi_pagos_diario p
    WHERE p.periodo IN (SELECT periodo FROM #cortes){mand_sql};

    SELECT d.periodo, d.fuente, m.mandante,
           MAX(CASE WHEN d.fecha_foto <= c.corte OR c.periodo <> ? THEN d.fecha_foto END) AS f_ok,
           MAX(CASE WHEN d.fecha_foto <= ISNULL(cm.eq_pag, c.corte_eq)
                      OR (ISNULL(cm.eq_pag, c.corte_eq) = c.corte AND c.periodo <> ?)
                    THEN d.fecha_foto END) AS f_eq,
           MIN(d.fecha_foto) AS f_min
    INTO #fotos
    FROM (SELECT DISTINCT periodo, fuente, fecha_foto FROM #pf) d
    INNER JOIN (SELECT DISTINCT periodo, fuente, mandante FROM #pf) m ON m.periodo = d.periodo AND m.fuente = d.fuente
    INNER JOIN #cortes c ON c.periodo = d.periodo
    LEFT JOIN #cortes_m cm ON cm.periodo = d.periodo AND cm.mandante = m.mandante
    GROUP BY d.periodo, d.fuente, m.mandante;

    -- Pagos al cierre (#pagos) y al corte equivalente (#pagos_eq).
    {pagos_al_corte("#pagos", "f_ok", "c.corte")}
    {pagos_al_corte("#pagos_eq", "f_eq", "ISNULL(cm.eq_pag, c.corte_eq)")}

    -- 1) Asignacion por mes.
    SELECT c.periodo, ISNULL(cs.casos, 0) AS casos, ISNULL(op.operaciones, 0) AS operaciones, op.saldo
    FROM #cortes c
    LEFT JOIN (
        SELECT periodo, COUNT(*) AS casos FROM (SELECT DISTINCT periodo, mandante, rut FROM #asig_rut) x GROUP BY periodo
    ) cs ON cs.periodo = c.periodo
    LEFT JOIN (
        SELECT periodo, COUNT(rut) AS operaciones, SUM(saldo) AS saldo FROM #asig GROUP BY periodo
    ) op ON op.periodo = c.periodo;

    -- 2) Contacto al cierre y al corte equivalente (_eq) por mes (mejor contacto por mandante + RUT asignado).
    ;WITH casos AS (
        SELECT periodo, COUNT(*) AS n FROM (SELECT DISTINCT periodo, mandante, rut FROM #asig_rut) x GROUP BY periodo
    ),
    -- Sin corte equivalente: meses cerrados completos, mes actual hasta hoy.
    alcance AS (
        SELECT h.periodo, COUNT(*) AS contactables,
               SUM(CASE WHEN g.f_dir <= c.corte THEN 1 ELSE 0 END) AS contactables_ok
        FROM #hist h
        INNER JOIN #cortes c ON c.periodo = h.periodo
        LEFT JOIN #gest g ON g.periodo = h.periodo AND g.mandante = h.mandante AND g.rut = h.rut
        GROUP BY h.periodo
    ),
    -- Meses de historia disponibles (de los 3 anteriores) en kpi_gestiones_rut.
    historia AS (
        SELECT c.periodo, COUNT(m.periodo) AS meses_historia
        FROM #cortes c
        LEFT JOIN (SELECT DISTINCT periodo FROM dbo.kpi_gestiones_rut) m
            ON m.periodo < c.periodo
           AND m.periodo >= CONVERT(char(7), DATEADD(month, -3, CAST(c.periodo + '-01' AS date)), 120)
        GROUP BY c.periodo
    )
    SELECT c.periodo, ISNULL(MAX(cs.n), 0) AS asignados,
           MAX(al.contactables) AS contactables, MAX(al.contactables_ok) AS contactables_ok,
           MAX(hi.meses_historia) AS meses_historia,
           SUM(CASE WHEN g.f_gest <= c.corte THEN 1 ELSE 0 END) AS gestionados,
           SUM(CASE WHEN g.f_dir <= c.corte THEN 1 ELSE 0 END) AS directo,
           SUM(CASE WHEN (g.f_dir IS NULL OR g.f_dir > c.corte) AND g.f_ind <= c.corte THEN 1 ELSE 0 END) AS indirecto,
           SUM(CASE WHEN g.f_gest <= c.corte AND (g.f_dir IS NULL OR g.f_dir > c.corte)
                         AND (g.f_ind IS NULL OR g.f_ind > c.corte) THEN 1 ELSE 0 END) AS sin_contacto,
           -- Gestiones del mes de cualquier tipo/canal (sin las EXCLUIR). Mes actual: hasta la ultima carga del CRM.
           SUM(CASE WHEN g.f_gest <= c.corte THEN g.n_gestiones ELSE 0 END) AS gestiones,
           SUM(CASE WHEN g.f_gest <= ISNULL(cm.eq_gest, c.corte_eq) THEN 1 ELSE 0 END) AS gestionados_eq,
           SUM(CASE WHEN g.f_dir <= ISNULL(cm.eq_gest, c.corte_eq) THEN 1 ELSE 0 END) AS directo_eq,
           SUM(CASE WHEN (g.f_dir IS NULL OR g.f_dir > ISNULL(cm.eq_gest, c.corte_eq)) AND g.f_ind <= ISNULL(cm.eq_gest, c.corte_eq) THEN 1 ELSE 0 END) AS indirecto_eq,
           SUM(CASE WHEN g.f_gest <= ISNULL(cm.eq_gest, c.corte_eq) AND (g.f_dir IS NULL OR g.f_dir > ISNULL(cm.eq_gest, c.corte_eq))
                         AND (g.f_ind IS NULL OR g.f_ind > ISNULL(cm.eq_gest, c.corte_eq)) THEN 1 ELSE 0 END) AS sin_contacto_eq,
           -- n_gestiones es el total del mes por RUT: en meses cerrados, al corte equivalente queda sobreestimado.
           SUM(CASE WHEN g.f_gest <= ISNULL(cm.eq_gest, c.corte_eq) THEN g.n_gestiones ELSE 0 END) AS gestiones_eq
    FROM #cortes c
    LEFT JOIN casos cs ON cs.periodo = c.periodo
    LEFT JOIN alcance al ON al.periodo = c.periodo
    LEFT JOIN historia hi ON hi.periodo = c.periodo
    LEFT JOIN #gest g ON g.periodo = c.periodo
    LEFT JOIN #cortes_m cm ON cm.periodo = g.periodo AND cm.mandante = g.mandante
    GROUP BY c.periodo;

    -- 3) Pagos al cierre y al corte equivalente (_eq) por mes.
    SELECT c.periodo, x.pagos, x.pagos_fuera, x.aprox, x.foto,
           e.pagos AS pagos_eq, e.pagos_fuera AS pagos_fuera_eq, e.aprox AS aprox_eq, e.foto AS foto_eq
    FROM #cortes c
    LEFT JOIN {pagos_por_mes("#pagos")} x ON x.periodo = c.periodo
    LEFT JOIN {pagos_por_mes("#pagos_eq")} e ON e.periodo = c.periodo;

    -- Santander: el monto del compromiso es la deuda asignada de las operaciones comprometidas (las que trae
    -- el CRM en NroOperacion), no el monto que escribe la ejecutiva. Una operacion fuera de la asignacion no suma.
    -- Santander y Santander Especialista comparten la cartera CRM 530: la deuda va por mandante.
    SELECT c.id, a.mandante, SUM(a.saldo) AS deuda
    INTO #comp_deuda_sth
    FROM dbo.kpi_compromisos c
    INNER JOIN #cortes ct ON ct.periodo = c.periodo
    INNER JOIN (
        SELECT DISTINCT TRY_CAST(f.RutCliente AS bigint) AS rut, f.FechaGestion, f.FechaCompromiso,
               TRY_CAST(LTRIM(RTRIM(f.NroOperacion)) AS decimal(20, 0)) AS op_num
        FROM dbo.tmp_FECHA_COMPROMISO_CRM f
        WHERE f.cartera = 530
          AND f.FechaGestion >= (SELECT CAST(MIN(periodo) + '-01' AS date) FROM #cortes)
          AND f.FechaGestion < (SELECT DATEADD(day, 1, MAX(corte)) FROM #cortes)
    ) f ON f.rut = c.rut AND f.FechaGestion = c.fecha_gestion AND f.FechaCompromiso = c.fecha_compromiso
    INNER JOIN #asig a
        ON a.periodo = c.periodo AND a.mandante IN ({MANDANTES_DEUDA_SQL}) AND a.rut = c.rut AND a.op_num = f.op_num
    WHERE c.crm_cartera = 530
    GROUP BY c.id, a.mandante;

    -- 4) Compromisos generados hasta el corte (cierre y equivalente), por mes y estado, con su monto.
    --    en_mes = vence hasta fin de mes (los pendientes que vencen en el mes forman el tubo).
    --    Monto: en Santander la deuda de las operaciones comprometidas (#comp_deuda_sth); en el resto el
    --    que trae el CRM (kpi_compromisos.monto_compromiso), sin ajustes.
    --    Un compromiso por mandante aunque el RUT este en dos carteras que comparten la cartera CRM.
    ;WITH comp AS (
        SELECT DISTINCT c.id, c.periodo, k.mandante, c.crm_cartera, c.rut,
               CAST(c.fecha_gestion AS date) AS f_gest, c.fecha_compromiso, ct.corte,
               ISNULL(cm.eq_gest, ct.corte_eq) AS eq_gest,
               -- Estado (vigente o roto) al corte: en el mes en curso, al de la contencion si corresponde.
               CASE WHEN ce.fecha IS NOT NULL AND ct.periodo = ? THEN ce.fecha ELSE ct.corte END AS est_cierre,
               CASE WHEN ce.fecha IS NOT NULL AND ct.periodo = ? THEN ce.fecha
                    ELSE ISNULL(cm.eq_pag, ct.corte_eq) END AS eq_pag,
               CASE WHEN k.mandante IN ({MANDANTES_DEUDA_SQL}) THEN ISNULL(d.deuda, 0)
                    ELSE CAST(ISNULL(c.monto_compromiso, 0) AS float) END AS monto
        FROM dbo.kpi_compromisos c
        INNER JOIN #cortes ct ON ct.periodo = c.periodo
        INNER JOIN dbo.kpi_crm_cartera k ON k.crm_cartera = c.crm_cartera
        LEFT JOIN #comp_deuda_sth d ON d.id = c.id AND d.mandante = k.mandante
        LEFT JOIN #cortes_m cm ON cm.periodo = c.periodo AND cm.mandante = k.mandante
        LEFT JOIN #corte_estado ce ON ce.mandante = k.mandante
        INNER JOIN #asig_rut s
            ON s.periodo = c.periodo AND s.mandante = k.mandante AND s.rut = c.rut
           AND (k.cartera IS NULL OR k.cartera = s.cartera)
        WHERE CAST(c.fecha_gestion AS date) <= ct.corte
    )
    SELECT x.*
    INTO #comp_x
    FROM (
        SELECT c.periodo, c.mandante, c.rut, c.monto, v.corte_tipo,
               CASE WHEN c.fecha_compromiso <= EOMONTH(c.corte) THEN 1 ELSE 0 END AS en_mes,
               CASE
                   WHEN v.corte_tipo = 'cierre' AND {cumplido("#pagos")} THEN 'CUMPLIDO'
                   WHEN v.corte_tipo = 'eq' AND {cumplido("#pagos_eq")} THEN 'CUMPLIDO'
                   WHEN c.fecha_compromiso < v.corte_est THEN 'INCUMPLIDO'
                   ELSE 'PENDIENTE'
               END AS estado
        FROM comp c
        -- Al corte equivalente: generados hasta el corte de gestiones del mandante; vencidos al de sus pagos.
        CROSS APPLY (VALUES ('cierre', c.corte, c.est_cierre), ('eq', c.eq_gest, c.eq_pag)) v(corte_tipo, corte_gen, corte_est)
        WHERE c.f_gest <= v.corte_gen
    ) x;

    SELECT x.periodo, x.corte_tipo, x.estado, x.en_mes, COUNT(*) AS n, SUM(x.monto) AS monto
    FROM #comp_x x
    GROUP BY x.periodo, x.corte_tipo, x.estado, x.en_mes;

    -- 4b) Clientes (mandante + RUT) con promesa y con al menos una promesa cumplida (como el panel de
    --     Contactabilidad: se cuentan clientes, no compromisos).
    SELECT y.periodo, y.corte_tipo, COUNT(*) AS clientes, SUM(y.cumplida) AS clientes_cumplida
    FROM (
        SELECT periodo, corte_tipo, mandante, rut, MAX(CASE WHEN estado = 'CUMPLIDO' THEN 1 ELSE 0 END) AS cumplida
        FROM #comp_x
        GROUP BY periodo, corte_tipo, mandante, rut
    ) y
    GROUP BY y.periodo, y.corte_tipo;

    -- 5) Segmentos por mes (el mandante es parte del segmento: casos = RUT distintos).
    SELECT a.periodo, {seg_cols_a}, COUNT(DISTINCT a.rut) AS casos, SUM(a.saldo) AS saldo
    FROM #asig a
    GROUP BY a.periodo, {seg_cols_a};

    SELECT 'cierre' AS corte_tipo, p.periodo, {seg_cols_p}, SUM(p.monto) AS pagos
    FROM #pagos p
    WHERE p.tramo <> N'{SIN_ASIGNACION}'{dim_p_sql}{pagos_medible}
    GROUP BY p.periodo, {seg_cols_p}
    UNION ALL
    SELECT 'eq' AS corte_tipo, p.periodo, {seg_cols_p}, SUM(p.monto) AS pagos
    FROM #pagos_eq p
    WHERE p.tramo <> N'{SIN_ASIGNACION}'{dim_p_sql}{pagos_medible}
    GROUP BY p.periodo, {seg_cols_p};

    -- 6) Mandantes con pagos aproximados por mes (sin foto diaria anterior al corte).
    SELECT DISTINCT 'cierre' AS corte_tipo, p.periodo, p.mandante
    FROM #pagos p
    WHERE p.aprox = 1{dim_p_sql}
    UNION
    SELECT DISTINCT 'eq' AS corte_tipo, p.periodo, p.mandante
    FROM #pagos_eq p
    WHERE p.aprox = 1{dim_p_sql};
    """
    # Mes que se trata como "en curso" en las fotos de pagos; con mes_anterior todos los meses estan cerrados.
    periodo_abierto = "" if mes_anterior else periodo_en_curso
    params = [
        *cortes_params, *cortes_m_params, *corte_estado_params, *medible_params, *dim_a_params,
        *mand_params, periodo_abierto, periodo_abierto,  # #pf, #fotos
        *mand_params, *mand_params,  # #pagos, #pagos_eq
        *dim_p_params, *dim_p_params,  # 3) pagos por mes
        periodo_abierto, periodo_abierto,  # 4) compromisos: corte de estado del mes en curso
        *(dim_p_params if dim_p_sql else []), *(dim_p_params if dim_p_sql else []),  # 4) cumplido (#pagos, #pagos_eq)
        *dim_p_params, *dim_p_params,  # 5) pagos por segmento
        *dim_p_params, *dim_p_params,  # 6) aproximados
    ]
    asig, contacto, pagos, compromisos, comp_clientes, seg_asig, seg_pagos, aprox = run_query_sets(sql, tuple(params))
    response = _build_response(referencia, cortes, filters, asig, contacto, pagos, compromisos, seg_asig, seg_pagos,
                               comp_clientes)
    for mes in response["meses"]:
        for tipo, sufijo in CORTES_TIPO.items():
            mes[f"aproximado_mandantes{sufijo}"] = sorted(
                {r["mandante"] for r in aprox if r["periodo"] == mes["periodo"] and r["corte_tipo"] == tipo}
            )
    _cortes_por_mandante(response, datos_al, cortes_m, filters)
    response["hoy"] = hoy.isoformat()
    response["mes_anterior"] = mes_anterior
    response["periodo_en_curso"] = periodo_en_curso
    if mes_anterior:
        # El mes mostrado ya cerro: no hay cierre que proyectar.
        response["proyeccion"] = None
    return response


def _cortes_por_mandante(response: dict, datos_al: dict, cortes_m: list, filters: dict) -> None:
    """Agrega a la respuesta hasta que dia llegan los datos de cada mandante del informe y contra que dia del mes
    anterior se compara. Si todos los mandantes coinciden, corte_equivalente del mes es ese dia; si no, se marca
    corte_equivalente_varios (cada mandante con el suyo en cortes_mandante)."""
    if not datos_al:
        response["datos_al"] = {}
        return
    actual = response["meses"][0]["periodo"]
    elegidos = filters.get("mandante") or [
        s["mandante"] for s in response.get("segmentos") or [] if (s["meses"].get(actual) or {}).get("casos")
    ]
    visibles = [m for m in dict.fromkeys(elegidos) if m in datos_al]
    response["datos_al"] = {
        m: {k: (f.isoformat() if f else None) for k, f in datos_al[m].items()} for m in visibles
    }
    for mes in response["meses"][1:]:
        propios = {m: (ep, eg) for periodo, m, ep, eg in cortes_m if periodo == mes["periodo"] and m in visibles}
        if not propios:
            continue
        mes["cortes_mandante"] = {m: {"pagos": ep.isoformat(), "gestiones": eg.isoformat()} for m, (ep, eg) in propios.items()}
        fechas = {ep for ep, _ in propios.values()}
        mes["corte_equivalente_varios"] = len(fechas) > 1
        if len(fechas) == 1:
            eq = fechas.pop()
            mes["corte_equivalente"] = eq.isoformat()
            mes["dias_habiles_restantes"] = _habiles_restantes(eq)


def _delta(actual, anterior, delta_tipo: str) -> float | None:
    if actual is None or anterior is None:
        return None
    return actual - anterior if delta_tipo == "pp" else _safe_div(actual - anterior, anterior)


def _kpi(nombre: str, valores: list, valores_cierre: list) -> dict:
    """valores/delta al corte equivalente (comparable con hoy); valores_cierre/delta_cierre al cierre de cada mes."""
    tipo, delta_tipo = TIPO_KPI[nombre]
    return {
        "tipo": tipo,
        "valores": valores,
        "delta": _delta(valores[0], valores[1], delta_tipo),
        "valores_cierre": valores_cierre,
        "delta_cierre": _delta(valores_cierre[0], valores_cierre[1], delta_tipo),
        "delta_tipo": delta_tipo,
    }


def _segment_order(mandante: str):
    config = SEGMENTACION.get(mandante, {})
    carteras = config.get("carteras", [])
    tramos = _union([config.get("tramos", []), *config.get("tramos_por_cartera", {}).values()])
    mandantes = list(SEGMENTACION)

    def key(item: dict):
        def idx(lista, valor):
            return lista.index(valor) if valor in lista else len(lista)
        return (idx(mandantes, item["mandante"]), idx(carteras, item.get("cartera")), idx(tramos, item.get("tramo")),
                item.get("cartera") or "", item.get("tramo") or "")

    return key


def _valores_mes(a: dict, c: dict, p: dict, cp: dict, mp: dict, sufijo: str, cc: dict | None = None) -> dict:
    """KPIs de un mes a un corte; sufijo '' = cierre, '_eq' = corte equivalente (asignacion igual en ambos)."""
    saldo = float(a.get("saldo") or 0)
    asignados = int(c.get("asignados") or 0)
    gestionados = int(c.get(f"gestionados{sufijo}") or 0)
    directo = int(c.get(f"directo{sufijo}") or 0)
    monto = float(p.get(f"pagos{sufijo}") or 0)
    total_comp = sum(cp.values())
    # Alcance de contacto: sin sufijo a proposito (meses anteriores completos, mes actual hasta hoy).
    contactables = int(c.get("contactables") or 0)
    logrados = int(c.get("contactables_ok") or 0)
    return {
        "casos": int(a.get("casos") or 0),
        # Operaciones asignadas (un RUT puede tener varias).
        "operaciones": int(a.get("operaciones") or 0),
        "saldo": saldo,
        "contactabilidad": _safe_div(directo, gestionados),
        "cobertura": _safe_div(gestionados, asignados),
        "pagos": monto,
        "recuperacion": _safe_div(monto, saldo),
        "gestionados": gestionados,
        "contacto_directo": directo,
        "contacto_indirecto": int(c.get(f"indirecto{sufijo}") or 0),
        "sin_contacto": int(c.get(f"sin_contacto{sufijo}") or 0),
        "compromisos": total_comp,
        "cumplidos": cp["CUMPLIDO"],
        "incumplidos": cp["INCUMPLIDO"],
        "pendientes": cp["PENDIENTE"],
        # Sobre el total de compromisos generados (cumplidos + incumplidos + pendientes = 100%).
        "pct_cumplidos": _safe_div(cp["CUMPLIDO"], total_comp),
        "pct_incumplidos": _safe_div(cp["INCUMPLIDO"], total_comp),
        # Intensidad = gestiones (cualquier tipo) / casos asignados.
        "intensidad": _safe_div(int(c.get(f"gestiones{sufijo}") or 0), asignados),
        # Clientes asignados sin ninguna gestion al corte.
        "sin_gestion": _safe_div(asignados - gestionados, asignados),
        "no_gestionados": max(asignados - gestionados, 0),
        "monto_comprometido": sum(mp.values()),
        # Contactables = asignados con contacto titular en los 3 meses anteriores (en cualquier cartera CRM).
        "contactables": contactables,
        "alcance_contacto": _safe_div(contactables, asignados),
        "contactables_logrados": logrados,
        "contactables_pendientes": max(contactables - logrados, 0),
        "avance_alcance": _safe_div(logrados, contactables),
        # Clientes con promesa (al menos un compromiso) y con al menos una promesa cumplida.
        "clientes_promesa": int((cc or {}).get("clientes") or 0),
        "pct_clientes_promesa": _safe_div(int((cc or {}).get("clientes") or 0), asignados),
        "clientes_promesa_cumplida": int((cc or {}).get("clientes_cumplida") or 0),
        "pct_clientes_promesa_cumplida": _safe_div(int((cc or {}).get("clientes_cumplida") or 0),
                                                   int((cc or {}).get("clientes") or 0)),
    }


def _build_response(hoy, cortes, filters, asig, contacto, pagos, compromisos, seg_asig, seg_pagos,
                    comp_clientes=()) -> dict:
    periodos = [periodo for periodo, _, _ in cortes]
    by = lambda rows: {row["periodo"]: row for row in rows}  # noqa: E731
    asig_p, cont_p, pagos_p = by(asig), by(contacto), by(pagos)

    # Compromisos por (periodo, corte_tipo).
    claves = [(p, t) for p in periodos for t in CORTES_TIPO]
    comp_p: dict[tuple, dict] = {k: {"CUMPLIDO": 0, "INCUMPLIDO": 0, "PENDIENTE": 0} for k in claves}
    monto_p: dict[tuple, dict] = {k: {"CUMPLIDO": 0.0, "INCUMPLIDO": 0.0, "PENDIENTE": 0.0} for k in claves}
    tubo_p: dict[tuple, dict] = {k: {"n": 0, "monto": 0.0} for k in claves}
    for row in compromisos:
        key, estado = (row["periodo"], row["corte_tipo"]), row["estado"]
        n, monto_c = int(row.get("n") or 0), float(row.get("monto") or 0)
        comp_p[key][estado] += n
        monto_p[key][estado] += monto_c
        # Tubo: pendientes (sin pago, aun no vencen) que vencen hasta fin de mes.
        if estado == "PENDIENTE" and row.get("en_mes"):
            tubo_p[key]["n"] += n
            tubo_p[key]["monto"] += monto_c

    clientes_p = {(row["periodo"], row["corte_tipo"]): row for row in comp_clientes}
    series: dict[str, dict[str, list]] = {t: {name: [] for name in TIPO_KPI} for t in CORTES_TIPO}
    meses = []
    tipos_contacto = []
    for periodo, corte, corte_eq in cortes:
        a, c, p = asig_p.get(periodo, {}), cont_p.get(periodo, {}), pagos_p.get(periodo, {})
        con_datos = int(a.get("casos") or 0) > 0
        for tipo, sufijo in CORTES_TIPO.items():
            valores = _valores_mes(a, c, p, comp_p[(periodo, tipo)], monto_p[(periodo, tipo)], sufijo,
                                   clientes_p.get((periodo, tipo), {}))
            for name, value in valores.items():
                # Mes sin asignacion cargada: sin dato (no cero), para no mostrar caidas falsas.
                series[tipo][name].append(value if con_datos else None)

        meses.append({
            "periodo": periodo,
            "corte": corte.isoformat(),
            "corte_equivalente": corte_eq.isoformat(),
            "dias_habiles_restantes": _habiles_restantes(corte_eq),
            "con_datos": con_datos,
            "aproximado": bool(p.get("aprox")),
            "aproximado_eq": bool(p.get("aprox_eq")),
            "foto_pagos": _iso(p.get("foto")),
            "foto_pagos_eq": _iso(p.get("foto_eq")),
            "pagos_fuera_asignacion": float(p.get("pagos_fuera") or 0),
            "pagos_fuera_asignacion_eq": float(p.get("pagos_fuera_eq") or 0),
            # Meses (de los 3 anteriores) con gestiones cargadas para el alcance de contacto.
            "meses_historia": int(c.get("meses_historia") or 0),
        })
        # Tipos de contacto al corte equivalente (comparable con hoy).
        tipos_contacto.append({
            "periodo": periodo,
            "gestionados": int(c.get("gestionados_eq") or 0),
            "directo": int(c.get("directo_eq") or 0),
            "indirecto": int(c.get("indirecto_eq") or 0),
            "sin_contacto": int(c.get("sin_contacto_eq") or 0),
        })

    # Segmentos: una fila por segmento con los 4 meses. pagos/recuperacion al corte equivalente; *_cierre al cierre.
    segmentos: dict[tuple, dict] = {}
    keys = ("mandante", "cartera", "tramo") if _unico(filters, "mandante") else ("mandante",)
    vacio = lambda: {"casos": 0, "saldo": 0.0, "pagos": 0.0, "pagos_cierre": 0.0}  # noqa: E731
    for row in seg_asig:
        key = tuple(row.get(k) for k in keys)
        item = segmentos.setdefault(key, {**dict(zip(keys, key)), "meses": {}})
        item["meses"][row["periodo"]] = {**vacio(), "casos": int(row.get("casos") or 0), "saldo": float(row.get("saldo") or 0)}
    for row in seg_pagos:
        key = tuple(row.get(k) for k in keys)
        if key not in segmentos:
            continue
        mes = segmentos[key]["meses"].setdefault(row["periodo"], vacio())
        mes["pagos" if row["corte_tipo"] == "eq" else "pagos_cierre"] = float(row.get("pagos") or 0)
    seg_rows = []
    for item in segmentos.values():
        for mes in item["meses"].values():
            mes["recuperacion"] = _safe_div(mes["pagos"], mes["saldo"])
            mes["recuperacion_cierre"] = _safe_div(mes["pagos_cierre"], mes["saldo"])
        seg_rows.append(item)
    seg_rows.sort(key=_segment_order(_unico(filters, "mandante")))

    # Proyeccion de cierre: pagos a hoy + tubo del mes x cumplimiento en monto de los 3 meses cerrados (al cierre).
    cierre, eq = series["cierre"], series["eq"]
    cerrados = [p for p, m in zip(periodos[1:], meses[1:]) if m["con_datos"]]
    cumplido_3m = sum(monto_p[(p, "cierre")]["CUMPLIDO"] for p in cerrados)
    vencido_3m = sum(monto_p[(p, "cierre")]["CUMPLIDO"] + monto_p[(p, "cierre")]["INCUMPLIDO"] for p in cerrados)
    tasa = _safe_div(cumplido_3m, vencido_3m)
    tubo = tubo_p[(periodos[0], "cierre")]
    pagos_hoy = cierre["pagos"][0]
    aporte = tubo["monto"] * tasa if tasa is not None else None
    proyeccion = (pagos_hoy or 0) + aporte if pagos_hoy is not None and aporte is not None else None
    cierre_anterior = cierre["pagos"][1]
    saldo_actual = cierre["saldo"][0]

    return {
        "hoy": hoy.isoformat(),
        "filtros": filters,
        "dias_habiles_restantes": _habiles_restantes(hoy),
        "meses": meses,
        "kpis": {name: _kpi(name, eq[name], cierre[name]) for name in TIPO_KPI},
        "proyeccion": {
            "pagos_hoy": pagos_hoy,
            "tubo_n": tubo["n"],
            "tubo_monto": tubo["monto"],
            "tasa": tasa,
            "tasa_meses": cerrados,
            "aporte_tubo": aporte,
            "proyeccion": proyeccion,
            "recuperacion_proyectada": _safe_div(proyeccion, saldo_actual) if proyeccion is not None else None,
            "cierre_anterior": cierre_anterior,
            # Pagos del mes anterior al corte equivalente (mismos dias habiles restantes que hoy).
            "pagos_mismo_dia_anterior": eq["pagos"][1],
            "delta_vs_cierre_anterior": _safe_div(proyeccion - cierre_anterior, cierre_anterior)
            if proyeccion is not None and cierre_anterior else None,
            "fin_mes": _cortes(hoy)[0][1].replace(day=calendar.monthrange(hoy.year, hoy.month)[1]).isoformat(),
        },
        "tipos_contacto": tipos_contacto,
        "segmentos": seg_rows,
        "vacio": not any(m["con_datos"] for m in meses),
    }

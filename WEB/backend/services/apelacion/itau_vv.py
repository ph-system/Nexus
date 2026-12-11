"""Apelacion de la factura Itau Vigente/Vencida (Excel "Vigente_Vencida PHOENIX <MES>", hoja Detalle).

Se guarda la hoja Detalle del mes elegido y se cruza con el CRM (dbo.tmp_GEST_CRM, cartera 523) y con la
contencion diaria (dbo.contencion_itau_vencida) para encontrar lo que se puede apelar:

- honorario_vacio: el banco dejo el HONORARIO vacio (o en 0 con saldo contenido 0, aunque la marca gestionada) y la
  operacion aparece contenida en alguna foto del mes de nuestra contencion (el saldo contenido sale de ahi: la
  factura lo trae vacio). Solo si tenemos gestion hasta la FECHA_PAGO.
- sin_gestion: GLOSA_HONORARIO 'SIN GESTION' y tenemos gestion hasta la FECHA_PAGO.
- post_recupero: 'GESTIONADO POST RECUPERO' (el banco tomo una gestion posterior al pago) y tenemos gestion
  hasta la FECHA_PAGO.
- telefonico_terreno: se pago con % TELEFONICO y tenemos visita en TERRENO hasta la FECHA_PAGO.
- digital_telefonico: se pago con % DIGITAL y tenemos llamada (o terreno) hasta la FECHA_PAGO: siempre se
  apela el canal que mas paga (terreno > telefonico > digital), aunque tambien haya mail.
- no_facturado: operacion contenida en la ultima foto del mes (al cierre) que no viene en la factura.

Gestion valida = TERRENO, LLAMADA (kpi_accion_canal) o MAIL (digital, como la "GESTION DIGITAL MAIL" del banco)
con fecha del mes y <= FECHA_PAGO: en la factura el banco acepta la gestion del mismo dia del pago. El SMS no
cuenta como gestion digital.

Cruce de operaciones: RUT + ultimos 7 digitos. En el Excel las operaciones de 16 digitos (tarjetas) pierden
precision al guardarse como numero; KEY_RUT_OPER_7 (RUT + 7 digitos) viene bien.

Honorario estimado (referencial): % de la misma factura para el grupo (cartera, producto, fase, tipo, canal)
x base (Vencida: GASTO_COBRANZA; Vigente: SALDO_CONTENIDO), con el TOPE que la factura usa en ese canal.
Cuando el banco no trae el gasto de cobranza (SIN GESTION, honorario vacio, no facturadas) se calcula con los
tramos legales (9% hasta 10 UF, 6% de 10 a 50 UF, 3% sobre 50 UF) y la UF que se deduce de la misma factura.
"""
from __future__ import annotations

import logging
import statistics
from collections import defaultdict
from datetime import date
from io import BytesIO

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import cache
from database import get_connection, run_query, run_query_sets
from services._comunes import in_list
from services.apelacion.comun import (
    MAX_BYTES,
    ArchivoInvalido,
    fecha,
    fin_de_mes,
    norm_header,
    numero,
    parse_periodo,
    periodo_txt,
    texto,
)
from services.itau_vigente_service import RESPUESTAS_COMPROMISO


logger = logging.getLogger(__name__)

NEGOCIO = "itau-vv"
TITULO = "Itaú Vigente/Vencida"
TABLA = "dbo.apelacion_itau_vv_detalle"
CRM_CARTERA = 523
GESTOR = "PHOENIX"
CACHE_TTL = 600

TIPOS = (
    ("honorario_vacio", "Honorario vacío o en 0"),
    ("sin_gestion", "Sin gestión"),
    ("post_recupero", "Post recupero"),
    ("telefonico_terreno", "Telefónico → Terreno"),
    ("digital_telefonico", "Digital → Telefónico"),
    ("no_facturado", "Pagos no facturados"),
)
NOMBRE_TIPO = dict(TIPOS)

# Canales de pago del banco, del que mas paga al que menos.
RANGO_CANAL = {"TERRENO": 0, "TELEFONICO": 1, "DIGITAL": 2}
ACCIONES_DIGITALES = ("MAIL", "EMAIL")

# campo -> encabezados aceptados (normalizados con norm_header)
COLUMNAS = {
    "rut": ("RUT",),
    "dv": ("DV",),
    "operacion": ("NUMERO_OPERACION", "OPERACION", "NRO_OPERACION"),
    "key7": ("KEY_RUT_OPER_7",),
    "cartera": ("CARTERA",),
    "producto": ("PRODUCTO",),
    "tipo": ("TIPO",),
    "fase": ("FASE_MAX_ASIGNACION", "FASE"),
    "canal": ("CANAL",),
    "fecha_asignacion": ("FECHA_ASIGNACION",),
    "fecha_pago": ("FECHA_PAGO",),
    "fecha_gestion": ("FECHA_GESTION",),
    "glosa_gestion": ("GLOSA_GESTION",),
    "canal_pago": ("CANAL_DE_PAGO",),
    "observacion": ("OBSERVACION",),
    "flag_normalizado": ("FLAG_NORMALIZADO",),
    "saldo_contenido": ("SALDO_CONTENIDO",),
    "saldo_normalizado": ("SALDO_NORMALIZADO",),
    "gasto_cobranza": ("GASTO_COBRANZA",),
    "porcentaje": ("PORCENTAJE_APLICADO",),
    "honorario": ("HONORARIO",),  # HONORARIO_2023 u otro año: basta que empiece con HONORARIO
    "tope": ("TOPE",),
    "glosa_honorario": ("GLOSA_HONORARIO",),
}
OBLIGATORIAS = ("rut", "operacion", "cartera", "fecha_pago", "porcentaje", "honorario", "glosa_honorario")

CAMPOS_TABLA = (
    "fila", "rut", "dv", "operacion", "oper7", "cartera", "producto", "tipo", "fase", "canal",
    "fecha_asignacion", "fecha_pago", "fecha_gestion", "glosa_gestion", "canal_pago", "observacion",
    "flag_normalizado", "saldo_contenido", "saldo_normalizado", "gasto_cobranza", "porcentaje", "honorario",
    "tope", "glosa_honorario",
)


# ---------------------------------------------------------------- lectura del Excel

def _mapa_encabezados(fila: tuple) -> dict[str, int]:
    nombres = [norm_header(v) for v in fila]
    mapa: dict[str, int] = {}
    for campo, aceptados in COLUMNAS.items():
        for i, nombre in enumerate(nombres):
            if nombre in aceptados or (campo == "honorario" and nombre.startswith("HONORARIO")):
                mapa[campo] = i
                break
    return mapa


def _buscar_hoja(wb):
    """(hoja, fila de encabezado, mapa): la hoja Detalle o la primera con los encabezados de la factura."""
    hojas = sorted(wb.worksheets, key=lambda ws: norm_header(ws.title) != "DETALLE")
    for ws in hojas:
        for n, fila in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
            mapa = _mapa_encabezados(fila)
            if "rut" in mapa and "glosa_honorario" in mapa:
                faltan = [c for c in OBLIGATORIAS if c not in mapa]
                if faltan:
                    raise ArchivoInvalido(
                        f"A la hoja '{ws.title}' le faltan columnas: "
                        + ", ".join(COLUMNAS[c][0] for c in faltan)
                    )
                return ws, n, mapa
    raise ArchivoInvalido(
        "No se encontró la hoja Detalle de la factura (columnas RUT, NUMERO_OPERACION, GLOSA_HONORARIO...)"
    )


def _oper7(rut: int, key7, operacion: str | None) -> str:
    clave = texto(key7)
    r = str(rut)
    if clave and clave.isdigit() and clave.startswith(r) and len(clave) - len(r) == 7:
        return clave[len(r):]
    digitos = "".join(ch for ch in (operacion or "") if ch.isdigit())
    return digitos[-7:].zfill(7)


def leer(contenido: bytes) -> list[dict]:
    if len(contenido) > MAX_BYTES:
        raise ArchivoInvalido(f"El archivo supera {MAX_BYTES // (1024 * 1024)} MB")
    try:
        wb = load_workbook(BytesIO(contenido), read_only=True, data_only=True)
    except Exception as exc:
        raise ArchivoInvalido("No se pudo leer el archivo: debe ser un Excel .xlsx") from exc
    try:
        ws, fila_encabezado, mapa = _buscar_hoja(wb)
        filas = []
        for n, fila in enumerate(ws.iter_rows(min_row=fila_encabezado + 1, values_only=True), start=fila_encabezado + 1):
            def v(campo):
                i = mapa.get(campo)
                return fila[i] if i is not None and i < len(fila) else None

            rut = numero(v("rut"))
            if not rut:
                continue  # filas vacias o de totales
            rut = int(rut)
            operacion = texto(v("operacion"))
            fase = numero(v("fase"))
            flag = numero(v("flag_normalizado"))
            filas.append({
                "fila": n,
                "rut": rut,
                "dv": (texto(v("dv")) or "")[:2] or None,
                "operacion": (operacion or "")[:30] or None,
                "oper7": _oper7(rut, v("key7"), operacion),
                "cartera": (texto(v("cartera")) or "").upper()[:20] or None,
                "producto": (texto(v("producto")) or "")[:10] or None,
                "tipo": (texto(v("tipo")) or "")[:10] or None,
                "fase": int(fase) if fase is not None else None,
                "canal": (texto(v("canal")) or "")[:60] or None,
                "fecha_asignacion": fecha(v("fecha_asignacion")),
                "fecha_pago": fecha(v("fecha_pago")),
                "fecha_gestion": fecha(v("fecha_gestion")),
                "glosa_gestion": (texto(v("glosa_gestion")) or "")[:80] or None,
                "canal_pago": (texto(v("canal_pago")) or "").upper()[:20] or None,
                "observacion": (texto(v("observacion")) or "")[:80] or None,
                "flag_normalizado": int(flag) if flag is not None else None,
                "saldo_contenido": numero(v("saldo_contenido")),
                "saldo_normalizado": numero(v("saldo_normalizado")),
                "gasto_cobranza": numero(v("gasto_cobranza")),
                "porcentaje": numero(v("porcentaje")),
                "honorario": numero(v("honorario")),
                "tope": (texto(v("tope")) or "")[:30] or None,
                "glosa_honorario": (texto(v("glosa_honorario")) or "").upper()[:60] or None,
            })
    finally:
        wb.close()
    if not filas:
        raise ArchivoInvalido("La hoja Detalle no tiene operaciones")
    return filas


# ---------------------------------------------------------------- carga

def periodos() -> list[dict]:
    rows = run_query(
        "SELECT periodo, archivo, filas, usuario, ts_carga FROM dbo.apelacion_cargas "
        "WHERE negocio = ? ORDER BY periodo DESC",
        (NEGOCIO,),
    )
    return [
        {
            "periodo": periodo_txt(r["periodo"]),
            "archivo": r["archivo"],
            "filas": r["filas"],
            "usuario": r["usuario"],
            "ts_carga": r["ts_carga"].isoformat(sep=" ") if r["ts_carga"] else None,
        }
        for r in rows
    ]


def _aviso_mes(periodo: date, filas: list[dict]) -> str | None:
    meses = defaultdict(int)
    for f in filas:
        if f["fecha_asignacion"]:
            meses[f["fecha_asignacion"].replace(day=1)] += 1
    if not meses:
        return None
    mes_archivo = max(meses, key=meses.get)
    if mes_archivo == periodo:
        return None
    return (
        f"La FECHA_ASIGNACION del archivo es de {periodo_txt(mes_archivo)}, pero se cargó en "
        f"{periodo_txt(periodo)}, el mes elegido. Si no corresponde, vuelva a subirlo en el mes correcto."
    )


def cargar(periodo_valor: str, nombre_archivo: str, contenido: bytes, usuario: str) -> dict:
    """Reemplaza la factura del mes elegido y devuelve el analisis."""
    periodo = parse_periodo(periodo_valor)
    filas = leer(contenido)
    columnas = ", ".join(("periodo",) + CAMPOS_TABLA)
    marcas = ", ".join("?" for _ in range(len(CAMPOS_TABLA) + 1))
    valores = [(periodo,) + tuple(f[c] for c in CAMPOS_TABLA) for f in filas]
    with get_connection() as cn:
        cur = cn.cursor()
        cur.fast_executemany = True
        cur.execute(f"DELETE FROM {TABLA} WHERE periodo = ?", (periodo,))
        cur.executemany(f"INSERT INTO {TABLA} ({columnas}) VALUES ({marcas})", valores)
        cur.execute("DELETE FROM dbo.apelacion_cargas WHERE negocio = ? AND periodo = ?", (NEGOCIO, periodo))
        cur.execute(
            "INSERT INTO dbo.apelacion_cargas (negocio, periodo, archivo, filas, usuario) VALUES (?, ?, ?, ?, ?)",
            (NEGOCIO, periodo, (nombre_archivo or "")[:260], len(filas), (usuario or "")[:200]),
        )
        cn.commit()
    logger.info("Factura %s %s cargada por %s: archivo=%s filas=%s", NEGOCIO, periodo, usuario, nombre_archivo, len(filas))
    resultado = dict(analizar(periodo_txt(periodo)))
    resultado["aviso"] = _aviso_mes(periodo, filas)
    return resultado


# ---------------------------------------------------------------- cruce con CRM y contencion

def _sql_cruce() -> str:
    return f"""
    SET NOCOUNT ON;
    DECLARE @ini date = ?, @fin date = ?;
    DECLARE @ult date = (
        SELECT MAX(fecha_carga) FROM dbo.contencion_itau_vencida
        WHERE fecha_carga >= @ini AND fecha_carga <= @fin AND GESTOR = '{GESTOR}'
    );

    -- Operaciones del mes en la contencion: operacion completa y primera foto con saldo contenido (pago aprox.).
    SELECT CAST(c.RUT AS bigint) AS rut, RIGHT(c.OPER, 7) AS oper7, MAX(c.OPER) AS oper,
           MIN(CASE WHEN COALESCE(c.SALDO_CONT, 0) > 0 THEN c.fecha_carga END) AS fecha_pago,
           MAX(CASE WHEN COALESCE(c.SALDO_CONT, 0) > 0 THEN c.fecha_carga END) AS ultima_cont,
           MAX(COALESCE(CAST(c.SALDO_CONT AS float), 0)) AS saldo_cont_max
    INTO #opsmes
    FROM dbo.contencion_itau_vencida c
    WHERE c.fecha_carga >= @ini AND c.fecha_carga <= @fin AND c.GESTOR = '{GESTOR}'
    GROUP BY CAST(c.RUT AS bigint), RIGHT(c.OPER, 7);

    -- Archivo de contencion de cada foto del mes.
    SELECT fecha_carga, MAX(source_file) AS archivo
    INTO #archivos
    FROM dbo.contencion_itau_vencida
    WHERE fecha_carga >= @ini AND fecha_carga <= @fin AND GESTOR = '{GESTOR}'
    GROUP BY fecha_carga;

    -- Fotos del mes en que cada operacion viene contenida, con su archivo y saldo.
    SELECT CAST(c.RUT AS bigint) AS rut, RIGHT(c.OPER, 7) AS oper7, c.fecha_carga,
           MAX(CAST(c.SALDO_CONT AS float)) AS saldo, MAX(c.source_file) AS archivo
    INTO #contfotos
    FROM dbo.contencion_itau_vencida c
    WHERE c.fecha_carga >= @ini AND c.fecha_carga <= @fin AND c.GESTOR = '{GESTOR}' AND COALESCE(c.SALDO_CONT, 0) > 0
    GROUP BY CAST(c.RUT AS bigint), RIGHT(c.OPER, 7), c.fecha_carga;
    CREATE CLUSTERED INDEX IX_contfotos ON #contfotos (rut, oper7, fecha_carga);

    -- Datos de cada operacion en la ultima foto del mes en que viene contenida (para el archivo de apelacion).
    SELECT rut, oper7, oper, dv, tipo_cartera, fase, saldo_ini, saldo_cont, saldo_norm, efect_recuperado, canal
    INTO #ultfoto
    FROM (
        SELECT om.rut, om.oper7, c.OPER AS oper, LTRIM(RTRIM(c.DV1)) AS dv,
               LTRIM(RTRIM(c.GLOSA_TIPO_CARTERA)) AS tipo_cartera, CAST(c.FASE_PROY_MAX AS int) AS fase,
               CAST(c.SALDO_INI AS float) AS saldo_ini, CAST(c.SALDO_CONT AS float) AS saldo_cont,
               CAST(c.SALDO_NORMALIZADO_COPIA AS float) AS saldo_norm,
               CAST(c.EFECT_RECUPERADO AS float) AS efect_recuperado,
               UPPER(LTRIM(RTRIM(c.CANAL))) AS canal,
               ROW_NUMBER() OVER (PARTITION BY om.rut, om.oper7 ORDER BY c.SALDO_CONT DESC) AS rn
        FROM dbo.contencion_itau_vencida c
        INNER JOIN #opsmes om
            ON om.ultima_cont = c.fecha_carga AND om.rut = CAST(c.RUT AS bigint) AND om.oper7 = RIGHT(c.OPER, 7)
        WHERE c.fecha_carga >= @ini AND c.fecha_carga <= @fin AND c.GESTOR = '{GESTOR}'
          AND COALESCE(c.SALDO_CONT, 0) > 0
    ) x
    WHERE rn = 1;
    CREATE CLUSTERED INDEX IX_ultfoto ON #ultfoto (rut, oper7);

    -- Contenidas al cierre (ultima foto del mes): una fila por operacion.
    SELECT rut, oper7, oper, nombre, canal, fase, tipo_cartera, saldo_ini, saldo_cont
    INTO #cont
    FROM (
        SELECT CAST(c.RUT AS bigint) AS rut, RIGHT(c.OPER, 7) AS oper7, c.OPER AS oper, c.NOMBRE AS nombre,
               UPPER(LTRIM(RTRIM(c.CANAL))) AS canal, CAST(c.FASE_PROY_MAX AS int) AS fase,
               UPPER(LTRIM(RTRIM(c.GLOSA_TIPO_CARTERA))) AS tipo_cartera,
               CAST(c.SALDO_INI AS float) AS saldo_ini, CAST(c.SALDO_CONT AS float) AS saldo_cont, c.fecha_carga,
               ROW_NUMBER() OVER (PARTITION BY CAST(c.RUT AS bigint), RIGHT(c.OPER, 7)
                                  ORDER BY c.fecha_carga DESC, c.SALDO_CONT DESC) AS rn
        FROM dbo.contencion_itau_vencida c
        WHERE c.fecha_carga >= @ini AND c.fecha_carga <= @fin AND c.GESTOR = '{GESTOR}'
          AND COALESCE(c.SALDO_CONT, 0) > 0
    ) x
    WHERE rn = 1 AND fecha_carga = @ult;

    CREATE TABLE #ops (origen char(1) NOT NULL, fila int NULL, rut bigint NOT NULL, oper7 char(7) NOT NULL,
                       limite date NOT NULL);
    INSERT INTO #ops (origen, fila, rut, oper7, limite)
    SELECT 'F', d.fila, d.rut, d.oper7, COALESCE(d.fecha_pago, @fin)
    FROM {TABLA} d
    WHERE d.periodo = @ini;

    INSERT INTO #ops (origen, fila, rut, oper7, limite)
    SELECT 'C', NULL, c.rut, c.oper7, COALESCE(m.fecha_pago, @fin)
    FROM #cont c
    LEFT JOIN #opsmes m ON m.rut = c.rut AND m.oper7 = c.oper7
    WHERE NOT EXISTS (
        SELECT 1 FROM {TABLA} d WHERE d.periodo = @ini AND d.rut = c.rut AND d.oper7 = c.oper7
    );

    SELECT DISTINCT rut INTO #ruts FROM #ops;
    CREATE CLUSTERED INDEX IX_ruts ON #ruts (rut);

    SELECT TRY_CAST(g.rut AS bigint) AS rut,
           g.GestionFecha AS fecha,
           g.GestionHora AS hora,
           UPPER(LTRIM(RTRIM(g.UsuarioGestion))) AS usuario,
           CASE ac.canal WHEN 'TERRENO' THEN 'TERRENO' WHEN 'LLAMADA' THEN 'TELEFONICO' ELSE 'DIGITAL' END AS canal,
           CASE ac.canal WHEN 'TERRENO' THEN 0 WHEN 'LLAMADA' THEN 1 ELSE 2 END AS rango,
           LTRIM(RTRIM(g.AccionGestion)) AS accion,
           LTRIM(RTRIM(g.ContactoGestion)) AS contacto,
           LTRIM(RTRIM(g.RespuestaGestion)) AS respuesta,
           LEFT(LTRIM(RTRIM(g.observaciones)), 300) AS obs,
           CASE
               WHEN UPPER(LTRIM(RTRIM(g.RespuestaGestion))) IN ({in_list(RESPUESTAS_COMPROMISO)}) THEN 1
               WHEN UPPER(LTRIM(RTRIM(g.ContactoGestion))) = 'TITULAR' THEN 2
               WHEN UPPER(LTRIM(RTRIM(g.ContactoGestion))) IN ('TERCERO', 'TERCEROS', 'CONTACTO TERCERO') THEN 3
               ELSE 4
           END AS peso,
           CASE WHEN UPPER(LTRIM(RTRIM(g.UsuarioGestion))) = 'VDAD' THEN 1 ELSE 0 END AS discador
    INTO #gest
    FROM dbo.tmp_GEST_CRM g
    INNER JOIN dbo.kpi_accion_canal ac
        ON ac.valor = UPPER(LTRIM(RTRIM(g.AccionGestion)))
       AND (ac.canal IN ('LLAMADA', 'TERRENO') OR ac.valor IN ({in_list(ACCIONES_DIGITALES)}))
    INNER JOIN #ruts r
        ON r.rut = TRY_CAST(g.rut AS bigint)
    WHERE g.cartera = {CRM_CARTERA}
      AND g.GestionFecha >= @ini
      AND g.GestionFecha <= @fin
    OPTION (HASH JOIN);
    CREATE CLUSTERED INDEX IX_gest ON #gest (rut, fecha);

    -- 1) Por operacion: cuantas gestiones hasta el pago (por canal), la mejor (compromiso, titular, tercero; ejecutivo
    --    antes que discador; terreno, llamada, mail; la mas reciente) y la mejor en terreno y en llamada.
    SELECT o.origen, o.fila, o.rut, o.oper7, o.limite, om.oper AS oper_crm,
           om.fecha_pago AS cont_primera, om.saldo_cont_max AS cont_saldo,
           ap.archivo AS cont_archivo_primera, au.archivo AS cont_archivo_ultima,
           COALESCE(fp.fecha_carga, fa.fecha_carga) AS pago_cont_fecha, COALESCE(fp.archivo, fa.archivo) AS pago_cont_archivo,
           COALESCE(fp.saldo, fa.saldo) AS pago_cont_saldo,
           x.n_gestiones, x.n_terreno, x.n_telefonico, x.n_digital, x.primera,
           m.fecha AS m_fecha, m.hora AS m_hora, m.usuario AS m_usuario, m.canal AS m_canal, m.accion AS m_accion,
           m.contacto AS m_contacto, m.respuesta AS m_respuesta, m.obs AS m_obs,
           t.fecha AS t_fecha, t.hora AS t_hora, t.usuario AS t_usuario, t.contacto AS t_contacto,
           t.respuesta AS t_respuesta, t.obs AS t_obs,
           l.fecha AS l_fecha, l.hora AS l_hora, l.usuario AS l_usuario, l.contacto AS l_contacto,
           l.respuesta AS l_respuesta,
           dg.fecha AS g_fecha, dg.accion AS g_accion,
           uf.oper AS u_oper, uf.dv AS u_dv, uf.tipo_cartera AS u_tipo_cartera, uf.fase AS u_fase,
           uf.saldo_ini AS u_saldo_ini, uf.saldo_cont AS u_saldo_cont, uf.saldo_norm AS u_saldo_norm,
           uf.efect_recuperado AS u_efect_recuperado, uf.canal AS u_canal
    FROM #ops o
    LEFT JOIN #ultfoto uf ON uf.rut = o.rut AND uf.oper7 = o.oper7
    LEFT JOIN #opsmes om ON om.rut = o.rut AND om.oper7 = o.oper7
    LEFT JOIN #archivos ap ON ap.fecha_carga = om.fecha_pago
    LEFT JOIN #archivos au ON au.fecha_carga = om.ultima_cont
    -- Archivo de contencion a la fecha de pago del banco: la primera foto contenida desde esa fecha
    -- (o, si no hay, la ultima contenida antes).
    OUTER APPLY (
        SELECT TOP 1 f.fecha_carga, f.archivo, f.saldo FROM #contfotos f
        WHERE f.rut = o.rut AND f.oper7 = o.oper7 AND f.fecha_carga >= o.limite
        ORDER BY f.fecha_carga
    ) fp
    OUTER APPLY (
        SELECT TOP 1 f.fecha_carga, f.archivo, f.saldo FROM #contfotos f
        WHERE f.rut = o.rut AND f.oper7 = o.oper7 AND f.fecha_carga < o.limite
        ORDER BY f.fecha_carga DESC
    ) fa
    OUTER APPLY (
        SELECT COUNT(*) AS n_gestiones,
               SUM(CASE WHEN g.canal = 'TERRENO' THEN 1 ELSE 0 END) AS n_terreno,
               SUM(CASE WHEN g.canal = 'TELEFONICO' THEN 1 ELSE 0 END) AS n_telefonico,
               SUM(CASE WHEN g.canal = 'DIGITAL' THEN 1 ELSE 0 END) AS n_digital,
               MIN(g.fecha) AS primera
        FROM #gest g WHERE g.rut = o.rut AND g.fecha <= o.limite
    ) x
    OUTER APPLY (
        SELECT TOP 1 g.* FROM #gest g
        WHERE g.rut = o.rut AND g.fecha <= o.limite
        ORDER BY g.peso, g.discador, g.rango, g.fecha DESC, g.hora DESC
    ) m
    OUTER APPLY (
        SELECT TOP 1 g.* FROM #gest g
        WHERE g.rut = o.rut AND g.fecha <= o.limite AND g.canal = 'TERRENO'
        ORDER BY g.peso, g.fecha DESC, g.hora DESC
    ) t
    OUTER APPLY (
        SELECT TOP 1 g.* FROM #gest g
        WHERE g.rut = o.rut AND g.fecha <= o.limite AND g.canal = 'TELEFONICO'
        ORDER BY g.peso, g.discador, g.fecha DESC, g.hora DESC
    ) l
    OUTER APPLY (
        SELECT TOP 1 g.* FROM #gest g
        WHERE g.rut = o.rut AND g.fecha <= o.limite AND g.canal = 'DIGITAL'
        ORDER BY g.peso, g.discador, g.fecha DESC, g.hora DESC
    ) dg;

    -- 2) Contenidas en la ultima foto que no vienen en la factura.
    SELECT c.*, m.fecha_pago
    FROM #cont c
    INNER JOIN #ops o ON o.origen = 'C' AND o.rut = c.rut AND o.oper7 = c.oper7
    LEFT JOIN #opsmes m ON m.rut = c.rut AND m.oper7 = c.oper7;

    -- 3) Control del cruce.
    SELECT @ult AS ultima_foto,
           (SELECT COUNT(*) FROM #ops o WHERE o.origen = 'F'
               AND EXISTS (SELECT 1 FROM #opsmes m WHERE m.rut = o.rut AND m.oper7 = o.oper7)) AS factura_en_contencion,
           (SELECT COUNT(*) FROM #cont) AS contenidas_ultima_foto;
    """


def _carga(periodo: date) -> dict | None:
    rows = run_query(
        "SELECT archivo, filas, usuario, ts_carga FROM dbo.apelacion_cargas WHERE negocio = ? AND periodo = ?",
        (NEGOCIO, periodo),
    )
    return rows[0] if rows else None


def analizar(periodo_valor: str) -> dict:
    periodo = parse_periodo(periodo_valor)
    carga = _carga(periodo)
    if carga is None:
        raise ValueError(f"No hay factura cargada para {periodo_txt(periodo)}")
    clave = ("apelacion", NEGOCIO, periodo.isoformat(), str(carga["ts_carga"]))
    return cache.cached(clave, lambda: _analizar(periodo, carga), ttl=CACHE_TTL)


def _f(valor) -> float | None:
    return float(valor) if valor is not None else None


def _dmy(valor) -> str:
    return valor.strftime("%d-%m") if valor else ""


def _hora(valor) -> str | None:
    return valor.strftime("%H:%M") if valor else None


def _gasto_tramos(saldo: float, uf: float) -> float:
    """Gasto de cobranza: 9% hasta 10 UF, 6% entre 10 y 50 UF, 3% sobre 50 UF."""
    return 0.09 * min(saldo, 10 * uf) + 0.06 * min(max(saldo - 10 * uf, 0), 40 * uf) + 0.03 * max(saldo - 50 * uf, 0)


def _uf_implicita(filas: list[dict]) -> float | None:
    """UF que usa el banco: se despeja de las filas de Vencida con gasto y saldo sobre 10 UF."""
    valores = []
    for f in filas:
        saldo, gasto = f["saldo_contenido"], f["gasto_cobranza"]
        if f["cartera"] != "VENCIDA" or not saldo or not gasto or gasto >= 0.09 * saldo - 1:
            continue  # bajo 10 UF el gasto es 9% parejo y no dice nada de la UF
        uf = (gasto - 0.06 * saldo) / 0.3  # tramo 10-50 UF
        if not 10 * uf < saldo <= 50 * uf:
            uf = (gasto - 0.03 * saldo) / 1.8  # tramo sobre 50 UF
            if not saldo > 50 * uf:
                continue
        valores.append(uf)
    return statistics.median(valores) if valores else None


class _Tarifas:
    """% y topes que la misma factura aplica, para estimar lo que deberia haber pagado."""

    def __init__(self, filas: list[dict]):
        grupos: dict[tuple, list[float]] = defaultdict(list)
        self.topes: dict[tuple, float] = {}
        self.uf = _uf_implicita(filas)
        for f in filas:
            pct, hon, canal = f["porcentaje"], f["honorario"], f["canal_pago"]
            if not pct or pct <= 0 or not hon or hon <= 0 or not canal:
                continue
            if f["tope"]:
                clave_tope = (f["cartera"], canal)
                self.topes[clave_tope] = max(self.topes.get(clave_tope, 0), hon)
            for clave in self._claves(f["cartera"], f["producto"], f["fase"], f["tipo"], canal):
                grupos[clave].append(pct)
        self.pcts = {clave: statistics.median(valores) for clave, valores in grupos.items()}

    @staticmethod
    def _claves(cartera, producto, fase, tipo, canal) -> list[tuple]:
        return [
            ("t", cartera, producto, fase, tipo, canal),
            ("p", cartera, producto, fase, canal),
            ("f", cartera, fase, canal),
            ("c", cartera, canal),
        ]

    def pct(self, cartera, producto, fase, tipo, canal) -> float | None:
        for clave in self._claves(cartera, producto, fase, tipo, canal):
            if clave in self.pcts:
                return self.pcts[clave]
        return None

    def honorario(self, cartera, base, pct, canal) -> float | None:
        if base is None or pct is None:
            return None
        monto = base * pct
        tope = self.topes.get((cartera, canal))
        return min(monto, tope) if tope else monto


    def base(self, cartera: str | None, gasto: float | None, saldo: float | None) -> float | None:
        """Sobre que se calcula el honorario: Vencida sobre GASTO_COBRANZA (si no viene, por tramos sobre el
        saldo), Vigente sobre SALDO_CONTENIDO."""
        if cartera != "VENCIDA":
            return saldo
        if gasto:
            return gasto
        return _gasto_tramos(saldo, self.uf) if saldo and self.uf else None


def _evidencia(c: dict) -> dict:
    return {
        "n_gestiones": int(c.get("n_gestiones") or 0),
        # Nuestra contencion del mes: primera foto con saldo contenido y el mayor saldo contenido.
        "contencion_primera": c.get("cont_primera"),
        "contencion_saldo": float(c["cont_saldo"]) if c.get("cont_saldo") else 0.0,
        "contencion_archivo_primera": c.get("cont_archivo_primera"),
        "contencion_archivo_ultima": c.get("cont_archivo_ultima"),
        # Contencion a la fecha de pago del banco (FECHA_PAGO de la factura).
        "pago_cont_fecha": c.get("pago_cont_fecha"),
        "pago_cont_archivo": c.get("pago_cont_archivo"),
        "pago_cont_saldo": float(c["pago_cont_saldo"]) if c.get("pago_cont_saldo") else 0.0,
        "n_terreno": int(c.get("n_terreno") or 0),
        "n_telefonico": int(c.get("n_telefonico") or 0),
        "n_digital": int(c.get("n_digital") or 0),
        "primera_gestion": c.get("primera"),
        "gest_fecha": c.get("m_fecha"),
        "gest_hora": _hora(c.get("m_hora")),
        "gest_usuario": c.get("m_usuario"),
        "gest_canal": c.get("m_canal"),
        "gest_accion": c.get("m_accion"),
        "gest_contacto": c.get("m_contacto"),
        "gest_respuesta": c.get("m_respuesta"),
        "gest_obs": c.get("m_obs"),
        "terreno_fecha": c.get("t_fecha"),
        "terreno_hora": _hora(c.get("t_hora")),
        "terreno_usuario": c.get("t_usuario"),
        "terreno_contacto": c.get("t_contacto"),
        "terreno_respuesta": c.get("t_respuesta"),
        "telefonico_fecha": c.get("l_fecha"),
        "telefonico_hora": _hora(c.get("l_hora")),
        "telefonico_usuario": c.get("l_usuario"),
        "telefonico_contacto": c.get("l_contacto"),
        "telefonico_respuesta": c.get("l_respuesta"),
        "digital_fecha": c.get("g_fecha"),
        "digital_accion": c.get("g_accion"),
        # Ultima foto del mes en que viene contenida (columnas del archivo de apelacion del banco).
        "foto": {
            "oper": c.get("u_oper"),
            "dv": c.get("u_dv"),
            "tipo_cartera": c.get("u_tipo_cartera"),
            "fase": c.get("u_fase"),
            "saldo_ini": _f(c.get("u_saldo_ini")),
            "saldo_cont": _f(c.get("u_saldo_cont")),
            "saldo_norm": _f(c.get("u_saldo_norm")),
            "efect_recuperado": _f(c.get("u_efect_recuperado")),
            "canal": c.get("u_canal"),
        },
    }


def _mejor_canal(ev: dict) -> str | None:
    """Canal que mas paga entre nuestras gestiones hasta el pago."""
    if ev["n_terreno"]:
        return "TERRENO"
    if ev["n_telefonico"]:
        return "TELEFONICO"
    if ev["n_digital"]:
        return "DIGITAL"
    return None


def _motivo(tipo: str, ev: dict, fecha_pago: date | None, apelable: bool) -> str:
    """Motivo breve: el detalle de la gestion va en sus propias columnas."""
    antes = f" (pago {_dmy(fecha_pago)})" if fecha_pago else ""

    def canal_fecha(canal: str | None, fecha) -> str:
        return f"{(canal or 'gestión').lower()} el {_dmy(fecha)}"

    if tipo == "honorario_vacio":
        if not ev["contencion_saldo"]:
            return "No aparece contenida en el consolidado de contenciones."
        if not apelable:
            return "Sin gestión nuestra antes del pago."
        archivo = (ev["pago_cont_archivo"] or "").removesuffix(".xlsx")
        ultimo = (ev["contencion_archivo_ultima"] or "").removesuffix(".xlsx").removeprefix("Contenciones ")
        hasta = f" a {ultimo}" if ultimo and not archivo.endswith(ultimo) else ""
        saldo_txt = f"{ev['pago_cont_saldo']:,.0f}".replace(",", ".")
        valor = ev.get("valor_factura") or "NULL"
        return f"Factura en {valor}, pero contenida en el consolidado con ${saldo_txt} ({archivo}{hasta})."
    if tipo == "telefonico_terreno":
        return f"Pagado como telefónico, pero hubo terreno el {_dmy(ev['terreno_fecha'])}{antes}."
    if tipo == "digital_telefonico":
        if ev["n_terreno"]:
            return f"Pagado como mail, pero hubo terreno el {_dmy(ev['terreno_fecha'])}{antes}."
        return f"Pagado como mail, pero hubo llamada el {_dmy(ev['telefonico_fecha'])}{antes}."
    if not apelable or not ev["n_gestiones"]:
        return "Sin gestión nuestra antes del pago."
    mejor = canal_fecha(ev["gest_canal"], ev["gest_fecha"])
    if tipo == "sin_gestion":
        return f"Banco indica sin gestión, pero gestionamos desde el {_dmy(ev['primera_gestion'])}. Mejor: {mejor}."
    if tipo == "post_recupero":
        return f"Banco tomó una gestión posterior al pago; tenemos {mejor}{antes}."
    archivo = (ev["contencion_archivo_ultima"] or "consolidado de contenciones").removesuffix(".xlsx")
    return f"Contenida en {archivo} y no viene en la factura."


def _analizar(periodo: date, carga: dict) -> dict:
    fin = fin_de_mes(periodo)
    filas = run_query(f"SELECT * FROM {TABLA} WHERE periodo = ? ORDER BY fila", (periodo,))
    for f in filas:
        for campo in ("saldo_contenido", "saldo_normalizado", "gasto_cobranza", "porcentaje", "honorario"):
            f[campo] = _f(f[campo])
    cruce, no_facturadas, control = run_query_sets(_sql_cruce(), (periodo, fin))
    por_fila = {c["fila"]: c for c in cruce if c["origen"] == "F"}
    por_op = {(c["rut"], c["oper7"]): c for c in cruce if c["origen"] == "C"}
    tarifas = _Tarifas(filas)

    casos: list[dict] = []
    for f in filas:
        c = por_fila.get(f["fila"], {})
        ev = _evidencia(c)
        glosa = (f["glosa_honorario"] or "").upper()
        canal_ev = _mejor_canal(ev) or "TELEFONICO"
        canal_pago = f["canal_pago"] or ""
        tipo = None
        honorario_estimado = None
        # Saldo sobre el que se cobra: si el banco dejo vacio el contenido, el de nuestra contencion del mes.
        saldo = f["saldo_contenido"] if f["saldo_contenido"] else (ev["contencion_saldo"] or None)
        base = tarifas.base(f["cartera"], f["gasto_cobranza"], saldo)
        sin_gestion_banco = glosa == "SIN GESTION" or glosa.startswith("GESTIONADO POST RECUPERO")
        # Honorario vacio, o en 0 con saldo contenido 0 aunque el banco la marca gestionada.
        vacio = f["honorario"] is None or (not f["honorario"] and not f["saldo_contenido"] and not sin_gestion_banco)
        if vacio:
            ev["valor_factura"] = "NULL" if f["honorario"] is None else "0"
            # Se apela solo si esta contenida en el consolidado y tuvimos gestion antes del pago
            # (las gestiones posteriores al pago no se consideran).
            tipo = "honorario_vacio"
            apelable = ev["contencion_saldo"] > 0 and ev["n_gestiones"] > 0 and glosa != "SIN GESTION"
            pct = f["porcentaje"] if f["porcentaje"] else tarifas.pct(
                f["cartera"], f["producto"], f["fase"], f["tipo"], f["canal_pago"] or canal_ev)
            honorario_estimado = tarifas.honorario(f["cartera"], base, pct, f["canal_pago"] or canal_ev)
        elif sin_gestion_banco:
            tipo = "sin_gestion" if glosa == "SIN GESTION" else "post_recupero"
            apelable = ev["n_gestiones"] > 0
            pct = tarifas.pct(f["cartera"], f["producto"], f["fase"], f["tipo"], canal_ev)
            honorario_estimado = tarifas.honorario(f["cartera"], base, pct, canal_ev)
        elif canal_pago in RANGO_CANAL and RANGO_CANAL[canal_ev] < RANGO_CANAL[canal_pago] and _mejor_canal(ev):
            # Se apela el canal que mas paga (terreno > telefonico > digital).
            tipo, apelable = ("digital_telefonico" if canal_pago == "DIGITAL" else "telefonico_terreno"), True
            pct = tarifas.pct(f["cartera"], f["producto"], f["fase"], f["tipo"], canal_ev)
            honorario_estimado = tarifas.honorario(f["cartera"], base, pct, canal_ev)
        if tipo is None:
            continue
        pagado = f["honorario"] or 0.0
        monto = None if honorario_estimado is None else max(honorario_estimado - pagado, 0.0)
        if tipo in ("telefonico_terreno", "digital_telefonico") and not monto:
            continue  # el canal mejor no paga mas (tope) o no hay saldo: no hay nada que apelar
        casos.append({
            "tipo": tipo,
            "tipo_label": NOMBRE_TIPO[tipo],
            "apelable": apelable,
            "fila": f["fila"],
            "cartera": f["cartera"],
            "rut": f["rut"],
            "dv": f["dv"],
            "tope": f["tope"],
            "operacion": c.get("oper_crm") and c["oper_crm"].lstrip("0") or f["operacion"],
            "producto": f["producto"],
            "fase": f["fase"],
            "canal": f["canal"],
            "canal_pago": f["canal_pago"],
            "fecha_pago": f["fecha_pago"],
            "fecha_gestion_banco": f["fecha_gestion"],
            "glosa_gestion": f["glosa_gestion"],
            "glosa_honorario": f["glosa_honorario"],
            "saldo_contenido": f["saldo_contenido"],
            "saldo_normalizado": f["saldo_normalizado"],
            "gasto_cobranza": f["gasto_cobranza"],
            "porcentaje": f["porcentaje"],
            "honorario": f["honorario"],
            "honorario_estimado": honorario_estimado,
            "monto_apelar": monto if apelable else None,
            "motivo": _motivo(tipo, ev, f["fecha_pago"], apelable),
            **ev,
        })

    for n in no_facturadas:
        c = por_op.get((n["rut"], n["oper7"]), {})
        ev = _evidencia(c)
        apelable = ev["n_gestiones"] > 0
        cartera = "VENCIDA" if (n["fase"] or 0) >= 4 else "VIGENTE"
        canal_ev = _mejor_canal(ev) or "TELEFONICO"
        pct = tarifas.pct(cartera, None, n["fase"], None, canal_ev)
        honorario_estimado = tarifas.honorario(cartera, tarifas.base(cartera, None, n["saldo_cont"]), pct, canal_ev)
        casos.append({
            "tipo": "no_facturado",
            "tipo_label": NOMBRE_TIPO["no_facturado"],
            "apelable": apelable,
            "fila": None,
            "cartera": cartera,
            "rut": n["rut"],
            "dv": None,
            "operacion": (n["oper"] or "").lstrip("0"),
            "producto": n["tipo_cartera"],
            "fase": n["fase"],
            "canal": n["canal"],
            "canal_pago": None,
            "fecha_pago": n["fecha_pago"],
            "fecha_gestion_banco": None,
            "glosa_gestion": None,
            "glosa_honorario": None,
            "saldo_contenido": _f(n["saldo_cont"]),
            "saldo_normalizado": None,
            "gasto_cobranza": None,
            "porcentaje": None,
            "honorario": None,
            "honorario_estimado": honorario_estimado,
            "monto_apelar": honorario_estimado if apelable else None,
            "motivo": _motivo("no_facturado", ev, n["fecha_pago"], apelable),
            "nombre": n["nombre"],
            **ev,
        })

    tipos = []
    for codigo, label in TIPOS:
        del_tipo = [x for x in casos if x["tipo"] == codigo]
        apelables = [x for x in del_tipo if x["apelable"]]
        tipos.append({
            "codigo": codigo,
            "label": label,
            "revisados": len(del_tipo),
            "apelables": len(apelables),
            "saldo_contenido": sum(x["saldo_contenido"] or x.get("pago_cont_saldo") or x.get("contencion_saldo") or 0 for x in apelables),
            "monto_estimado": sum(x["monto_apelar"] or 0 for x in apelables),
            "por_estimar": sum(1 for x in apelables if x["monto_apelar"] is None),
        })

    factura = defaultdict(lambda: {"ops": 0, "honorario": 0.0, "saldo_contenido": 0.0})
    for f in filas:
        for clave in (f["cartera"] or "SIN CARTERA", "TOTAL"):
            factura[clave]["ops"] += 1
            factura[clave]["honorario"] += f["honorario"] or 0
            factura[clave]["saldo_contenido"] += f["saldo_contenido"] or 0
    ctrl = control[0] if control else {}
    return {
        "negocio": NEGOCIO,
        "titulo": TITULO,
        "periodo": periodo_txt(periodo),
        "carga": {
            "archivo": carga["archivo"],
            "filas": carga["filas"],
            "usuario": carga["usuario"],
            "ts_carga": carga["ts_carga"].isoformat(sep=" ") if carga["ts_carga"] else None,
        },
        "factura": [{"cartera": k, **v} for k, v in sorted(factura.items(), key=lambda kv: kv[0] == "TOTAL")],
        "control": {
            "ultima_foto": ctrl.get("ultima_foto").isoformat() if ctrl.get("ultima_foto") else None,
            "factura_en_contencion": ctrl.get("factura_en_contencion"),
            "contenidas_ultima_foto": ctrl.get("contenidas_ultima_foto"),
        },
        "tipos": tipos,
        "total_apelable": sum(t["monto_estimado"] for t in tipos),
        "uf_implicita": tarifas.uf,
        "casos": casos,
    }


# ---------------------------------------------------------------- Excel

# Formato del archivo de apelacion que se envia al banco (ARCHIVO APELACION ITAU.xlsx): una sola hoja APELACION con
# encabezado de dos filas; lo que no tiene dato queda vacio.
NARANJO = PatternFill("solid", fgColor="FF6200")
FUENTE_ENCABEZADO = Font(name="Itau Display Black", size=12, color="FFFFFF")
FUENTE_DATOS = Font(name="Aptos Narrow", size=11)
BORDE = Border(*(Side(style="medium"),) * 4)
CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=True)
MILES = "#,##0"
PESOS = '_ "$"* #,##0_ ;_ "$"* \\-#,##0_ ;_ "$"* "-"_ ;_ @_ '
DIA = "mm-dd-yy"
# (encabezado fila 1, encabezado fila 2 o None si se combina, ancho, formato)
COLUMNAS_APELACION = (
    ("Rut", None, 11, None),
    ("Dv", None, 5, None),
    ("Operación", None, 27, None),
    ("Producto", None, 12, None),
    ("Fase", None, 6, None),
    ("SALDO_INI", None, 15, MILES),
    ("Saldo Contenido ", None, 15, MILES),
    ("Saldo Normalizado", None, 15, MILES),
    ("Efectivo Recuperado (Efectivo pagado, Valor Cuota x Q de cuotas pagadas)", None, 21, MILES),
    ("Gasto Cobranza", None, 14, PESOS),
    ("Tipo Gestion", None, 13, None),
    ("Detalle marca(canal de Gestion)", None, 20, None),
    ("FECHA PAGO", None, 11, DIA),
    ("TERRENO", "FECHA GESTIÓN", 11, DIA),
    (None, "TIPO GESTIÓN", 13, None),
    ("TELEFONIA", "FECHA GESTIÓN", 11, DIA),
    (None, "TIPO GESTIÓN", 13, None),
    ("DIGITAL", "FECHA GESTIÓN", 11, DIA),
    (None, "TIPO GESTIÓN", 13, None),
    ("Canal de Gestion", None, 12, None),
    ("Tope ", None, 12, None),
    ("Honorario pagado", None, 13, PESOS),
    ("Apelacion Honorario", None, 13, PESOS),
)
CANAL_BANCO = {"TERRENO": "TERRENO", "TELEFONICO": "TELEFONIA", "DIGITAL": "DIGITAL"}


def _encabezado_apelacion(ws) -> None:
    for i, (arriba, abajo, ancho, _) in enumerate(COLUMNAS_APELACION, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ancho
        for fila, valor in ((1, arriba), (2, abajo)):
            celda = ws.cell(row=fila, column=i, value=valor)
            celda.font, celda.fill, celda.border, celda.alignment = FUENTE_ENCABEZADO, NARANJO, BORDE, CENTRO
        if abajo is None:
            ws.merge_cells(start_row=1, start_column=i, end_row=2, end_column=i)
        elif arriba is not None:
            ws.merge_cells(start_row=1, start_column=i, end_row=1, end_column=i + 1)
    ws.row_dimensions[1].height = 75.75
    ws.row_dimensions[2].height = 30.75


def _fila_apelacion(c: dict, fila: int, uf: float | None) -> list:
    foto = c.get("foto") or {}
    tipo_terreno = c["terreno_contacto"] if c["n_terreno"] else None
    tipo_telefono = c["telefonico_contacto"] if c["n_telefonico"] else None
    tipo_digital = "MAIL" if c["n_digital"] else None
    canal = _mejor_canal(c)
    saldo_cont = c["saldo_contenido"] or c.get("pago_cont_saldo") or foto.get("saldo_cont")
    normalizado = c["saldo_normalizado"] if c["saldo_normalizado"] else foto.get("saldo_norm")
    # Gasto de cobranza como en el formato del banco: % segun el tramo del efectivo recuperado (10 y 50 UF).
    tramo1, tramo2 = (round(10 * uf), round(50 * uf)) if uf else (398420, 1993200)
    gasto = f"=IF(I{fila}<{tramo1},I{fila}*9%,IF(I{fila}<={tramo2},I{fila}*6%,I{fila}*3%))"
    oper = foto.get("oper") or (c["operacion"] or "").zfill(24)
    return [
        c["rut"],
        c.get("dv") or foto.get("dv"),
        oper,
        foto.get("tipo_cartera"),
        str(c["fase"] if c["fase"] is not None else foto.get("fase") or ""),
        foto.get("saldo_ini"),
        saldo_cont,
        normalizado,
        foto.get("efect_recuperado"),
        gasto,
        c["gest_contacto"],
        c["canal"] or foto.get("canal"),
        c["fecha_pago"],
        c["terreno_fecha"] if c["n_terreno"] else None,
        tipo_terreno,
        c["telefonico_fecha"] if c["n_telefonico"] else None,
        tipo_telefono,
        c["digital_fecha"] if c["n_digital"] else None,
        tipo_digital,
        CANAL_BANCO.get(canal) if canal else None,
        c.get("tope"),
        c["honorario"],
        None,
    ]


def excel(periodo_valor: str) -> tuple[BytesIO, str]:
    datos = analizar(periodo_valor)
    orden = {codigo: i for i, (codigo, _) in enumerate(TIPOS)}
    casos = sorted((c for c in datos["casos"] if c["apelable"]), key=lambda c: (orden[c["tipo"]], c["rut"]))
    wb = Workbook()
    ws = wb.active
    ws.title = "APELACION"
    _encabezado_apelacion(ws)
    for fila, caso in enumerate(casos, start=3):
        for col, valor in enumerate(_fila_apelacion(caso, fila, datos["uf_implicita"]), start=1):
            celda = ws.cell(row=fila, column=col, value=valor)
            celda.font = FUENTE_DATOS
            fmt = COLUMNAS_APELACION[col - 1][3]
            if fmt:
                celda.number_format = fmt
    salida = BytesIO()
    wb.save(salida)
    salida.seek(0)
    return salida, f"apelacion_itau_vigente_vencida_{datos['periodo']}.xlsx"

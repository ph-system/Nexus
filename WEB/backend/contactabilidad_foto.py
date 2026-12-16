"""Foto de Contactabilidad Itau Vencida: se calcula una vez por contencion y la pagina solo agrega sobre ella.

Lo que viene del CRM (gestiones) y de las promesas depende solo del RUT, no de los filtros de la pagina. Por eso
se calcula una sola vez para toda la contencion PHOENIX del periodo y se guarda en tablas chicas:

- dbo.ctb_iv_operacion: una fila por operacion de la contencion, con las columnas de los filtros ya limpias.
- dbo.ctb_iv_cliente: por RUT, sus gestiones del mes, la mejor gestion y la ultima promesa.
- dbo.ctb_iv_cliente_dia: por RUT y dia, gestiones, si hubo llamado/terreno y si hubo contacto titular.
- dbo.ctb_iv_foto: que contencion (fecha_carga) y que medibles tiene la foto de cada periodo.

La foto se rehace solo cuando cambia la contencion del periodo (una nueva fecha_carga): una carga del CRM o de
promesas no la cambia. Si cambian los casos medibles del mes, solo se recalcula la columna medible.
Un hilo revisa cada INTERVALO segundos el mes actual y el anterior para tenerla lista antes de que alguien la pida;
si alguien la pide antes, se construye en ese momento. Se apaga el hilo con CTB_FOTO=0.
"""
from __future__ import annotations

import hashlib
import json
import logging
import os
import threading
import time
from datetime import date

import cache
from database import get_connection, run_query


logger = logging.getLogger("uvicorn.error")

INTERVALO = 60  # segundos entre revisiones del hilo
# Sube cuando cambian las columnas de la foto: las fotos de un esquema anterior se reconstruyen.
ESQUEMA = 4  # 4: sin las gestiones EXCLUIR del catalogo del KPI (kpi_tipo_contacto), como el KPI Operacional
TIPOS_CALL_TERRENO = "('TELEFONICA', 'TERRENO')"
TIPOS_TERCERO = "('TERCERO', 'TERCEROS', 'CONTACTO TERCERO')"

_TABLAS_SQL = """
IF OBJECT_ID('dbo.ctb_iv_foto', 'U') IS NULL
    CREATE TABLE dbo.ctb_iv_foto (
        periodo CHAR(7) NOT NULL PRIMARY KEY,
        fecha_carga DATE NOT NULL,
        firma_medible CHAR(40) NOT NULL,
        construida_en DATETIME2(3) NOT NULL
    );
IF OBJECT_ID('dbo.ctb_iv_operacion', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ctb_iv_operacion (
        periodo CHAR(7) NOT NULL,
        rut DECIMAL(38, 0) NULL,
        operacion NVARCHAR(255) NULL,
        segmento NVARCHAR(255) NULL,
        canal NVARCHAR(255) NULL,
        fase_cliente NVARCHAR(255) NULL,
        glosa_tipo_cartera NVARCHAR(255) NULL,
        producto NVARCHAR(255) NULL,
        tipo_campana NVARCHAR(255) NULL,
        detalle_marca NVARCHAR(255) NULL,
        dv NVARCHAR(255) NULL,
        nombre NVARCHAR(255) NULL,
        contencion FLOAT NULL,
        contuvo BIT NOT NULL,
        medible CHAR(2) NOT NULL
    );
    CREATE CLUSTERED INDEX IX_ctb_iv_operacion ON dbo.ctb_iv_operacion (periodo, rut, operacion);
END
IF OBJECT_ID('dbo.ctb_iv_cliente', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ctb_iv_cliente (
        periodo CHAR(7) NOT NULL,
        rut DECIMAL(38, 0) NOT NULL,
        total_eventos INT NOT NULL,
        total_call_terreno INT NOT NULL,
        tiene_titular INT NOT NULL,
        tiene_tercero INT NOT NULL,
        tiene_call_terreno INT NOT NULL,
        tiene_otra INT NOT NULL,
        ultima_gestion DATE NULL,
        mg_fecha DATE NULL,
        mg_accion NVARCHAR(255) NULL,
        mg_contacto NVARCHAR(255) NULL,
        tiene_promesa INT NOT NULL,
        fecha_promesa DATE NULL,
        ultima_gestion_promesa DATETIME2 NULL
    );
    CREATE UNIQUE CLUSTERED INDEX IX_ctb_iv_cliente ON dbo.ctb_iv_cliente (periodo, rut);
END
IF OBJECT_ID('dbo.ctb_iv_cliente_dia', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ctb_iv_cliente_dia (
        periodo CHAR(7) NOT NULL,
        rut DECIMAL(38, 0) NOT NULL,
        fecha DATE NOT NULL,
        gestiones INT NOT NULL,
        call_terreno INT NOT NULL,
        titular INT NOT NULL
    );
    CREATE UNIQUE CLUSTERED INDEX IX_ctb_iv_cliente_dia ON dbo.ctb_iv_cliente_dia (periodo, rut, fecha);
END
IF COL_LENGTH('dbo.ctb_iv_foto', 'esquema') IS NULL
    ALTER TABLE dbo.ctb_iv_foto ADD esquema INT NOT NULL CONSTRAINT DF_ctb_iv_foto_esquema DEFAULT 1;
IF COL_LENGTH('dbo.ctb_iv_cliente', 'total_call') IS NULL
    ALTER TABLE dbo.ctb_iv_cliente ADD
        total_call INT NOT NULL CONSTRAINT DF_ctb_iv_cliente_total_call DEFAULT 0,
        total_terreno INT NOT NULL CONSTRAINT DF_ctb_iv_cliente_total_terreno DEFAULT 0,
        tiene_call INT NOT NULL CONSTRAINT DF_ctb_iv_cliente_tiene_call DEFAULT 0,
        tiene_terreno INT NOT NULL CONSTRAINT DF_ctb_iv_cliente_tiene_terreno DEFAULT 0;
"""

_tablas_listas = False
_tablas_lock = threading.Lock()
_construyendo: dict[str, threading.Lock] = {}
_construyendo_guard = threading.Lock()


def _svc():
    # Import tardio: el servicio importa este modulo.
    from services import contactabilidad_itau_vencida_service as svc

    return svc


def asegurar_tablas() -> None:
    global _tablas_listas
    if _tablas_listas:
        return
    with _tablas_lock:
        if _tablas_listas:
            return
        with get_connection() as cn:
            cn.cursor().execute(_TABLAS_SQL)
            cn.commit()
        _tablas_listas = True


def _firma_medible(periodo: str) -> str:
    """Huella de la regla de medibles del mes: si cambia, hay que recalcular la columna medible."""
    expr, params = _svc()._medible_expr(periodo, "c")
    texto = json.dumps([expr, params], default=str, ensure_ascii=False)
    return hashlib.sha1(texto.encode("utf-8")).hexdigest()


def _vigente_sin_cache(periodo: str) -> tuple[str | None, str]:
    """(ultima fecha_carga de contencion del periodo, firma de medibles). fecha None si el mes no tiene contencion."""
    svc = _svc()
    inicio, fin = svc._period_bounds(periodo)
    rows = run_query(
        "SELECT CONVERT(char(10), MAX([fecha_carga]), 126) AS fecha "
        "FROM [dbo].[contencion_itau_vencida] WHERE [fecha_carga] >= ? AND [fecha_carga] < ?",
        (inicio.isoformat(), fin.isoformat()),
    )
    fecha = svc._text(rows[0].get("fecha") if rows else "") or None
    return fecha, (_firma_medible(periodo) if fecha else "")


def vigente(periodo: str) -> tuple[str | None, str]:
    """Lo mismo, guardado en la cache comun (se limpia cuando la base cambia: nueva contencion o medibles)."""
    return cache.cached(("contactabilidad_foto", "vigente", periodo), lambda: _vigente_sin_cache(periodo))


def estado(periodo: str) -> dict | None:
    """Fila de control de la foto del periodo, o None si no hay foto."""
    asegurar_tablas()
    rows = run_query(
        "SELECT CONVERT(char(10), fecha_carga, 126) AS fecha_carga, firma_medible, "
        "CONVERT(varchar(23), construida_en, 121) AS construida_en, esquema "
        "FROM dbo.ctb_iv_foto WHERE periodo = ?",
        (periodo,),
    )
    return rows[0] if rows else None


def _candado(periodo: str) -> threading.Lock:
    with _construyendo_guard:
        return _construyendo.setdefault(periodo, threading.Lock())


def asegurar(periodo: str, objetivo: tuple[str | None, str] | None = None) -> dict | None:
    """Deja la foto del periodo al dia con la contencion y los medibles vigentes y devuelve su fila de control.
    None si el periodo no tiene contencion. Si hay que construir, corre una sola vez aunque la pidan varios."""
    fecha, firma = objetivo or vigente(periodo)
    if not fecha:
        return None
    actual = estado(periodo)
    if actual and actual["fecha_carga"] == fecha and actual["firma_medible"] == firma and actual["esquema"] == ESQUEMA:
        return actual
    with _candado(periodo):
        actual = estado(periodo)
        if not actual or actual["fecha_carga"] != fecha or actual["esquema"] != ESQUEMA:
            construir(periodo, fecha, firma)
        elif actual["firma_medible"] != firma:
            actualizar_medible(periodo, fecha, firma)
        return estado(periodo)


def _ejecutar(sql: str, params: list) -> None:
    with get_connection() as cn:
        cn.autocommit = True
        cur = cn.cursor()
        cur.execute(sql, tuple(params))
        while cur.nextset():
            pass


def construir(periodo: str, fecha: str, firma: str) -> None:
    """Calcula la foto del periodo con la contencion de `fecha` y reemplaza la anterior en una transaccion corta."""
    asegurar_tablas()
    svc = _svc()
    inicio_t = time.perf_counter()
    cols = svc._resolved()
    q = svc._quote
    inicio, fin = svc._period_bounds(periodo)
    medible_expr, medible_params = svc._medible_expr(periodo, "c")

    def texto(clave: str) -> str:
        columna = cols.get(clave)
        if not columna:
            return "CAST(NULL AS nvarchar(255))"
        return f"MAX(LTRIM(RTRIM(CONVERT(nvarchar(255), c.{q(columna)}))))"

    g_rut = f"g.{q(cols['g_rut'])}"
    g_fecha = f"g.{q(cols['g_fecha'])}"
    p_rut = f"p.{q(cols['p_rut'])}"
    p_gestion = f"p.{q(cols['p_fecha_gestion'])}"
    if cols["p_fecha_compromiso"]:
        p_compromiso = f"MAX(p.{q(cols['p_fecha_compromiso'])})"
        compromiso_not_null = f"AND p.{q(cols['p_fecha_compromiso'])} IS NOT NULL"
    else:
        p_compromiso, compromiso_not_null = "CAST(NULL AS date)", ""
    contencion = f"TRY_CAST(c.{q(cols['c_contencion'])} AS float)"

    sql = f"""
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @periodo char(7) = ?, @fecha date = ?, @gestor nvarchar(50) = ?, @cartera int = ?,
            @inicio date = ?, @fin date = ?, @firma char(40) = ?, @esquema int = ?;
    -- Gestiones y promesas del dia 1 del mes hasta la fecha de la contencion (inclusive).
    DECLARE @hasta date = CASE WHEN DATEADD(DAY, 1, @fecha) < @fin THEN DATEADD(DAY, 1, @fecha) ELSE @fin END;

    SELECT c.{q(cols['c_rut'])} AS rut,
           c.{q(cols['c_operacion'])} AS operacion,
           {texto('c_segmento')} AS segmento,
           {texto('c_canal')} AS canal,
           {texto('c_fase')} AS fase_cliente,
           {texto('c_glosa_tipo_cartera')} AS glosa_tipo_cartera,
           {texto('c_producto')} AS producto,
           {texto('c_campana')} AS tipo_campana,
           {texto('c_marca')} AS detalle_marca,
           {texto('c_dv')} AS dv,
           {texto('c_nombre')} AS nombre,
           MAX({contencion}) AS contencion,
           MAX(CASE WHEN ISNULL({contencion}, 0) > 0 THEN 1 ELSE 0 END) AS contuvo,
           MAX({medible_expr}) AS medible
    INTO #op
    FROM [dbo].[{svc.TABLES['contencion']}] c
    WHERE c.{q(cols['c_fecha'])} = @fecha
      AND c.{q(cols['c_gestor'])} = @gestor
    GROUP BY c.{q(cols['c_rut'])}, c.{q(cols['c_operacion'])};

    SELECT DISTINCT rut INTO #rut FROM #op WHERE rut IS NOT NULL;
    CREATE UNIQUE CLUSTERED INDEX IX_tmp_rut ON #rut(rut);

    SELECT u.rut,
           {g_fecha} AS gestion_fecha,
           UPPER(LTRIM(RTRIM(g.{q(cols['g_accion'])}))) AS accion,
           UPPER(LTRIM(RTRIM(g.{q(cols['g_contacto'])}))) AS contacto
    INTO #crm
    FROM [dbo].[{svc.TABLES['crm']}] g
    INNER JOIN #rut u ON u.rut = {g_rut}
    WHERE g.{q(cols['g_cartera'])} = @cartera
      AND {g_fecha} >= @inicio
      AND {g_fecha} < @hasta
      AND {g_rut} IS NOT NULL
      AND CONVERT(nvarchar(255), {g_rut}) <> ''
      -- Misma regla que el KPI Operacional: los valores EXCLUIR del catalogo (envios masivos, etc.) no son gestion.
      AND NOT EXISTS (
          SELECT 1 FROM dbo.kpi_tipo_contacto t
          WHERE t.tipo = 'EXCLUIR'
            AND t.valor = ISNULL(NULLIF(UPPER(LTRIM(RTRIM(g.{q(cols['g_contacto'])}))), ''), '(VACIO)')
      );
    CREATE CLUSTERED INDEX IX_tmp_crm ON #crm(rut, gestion_fecha);

    SELECT u.rut,
           COUNT(crm.rut) AS total_eventos,
           SUM(CASE WHEN crm.accion IN {TIPOS_CALL_TERRENO} THEN 1 ELSE 0 END) AS total_call_terreno,
           SUM(CASE WHEN crm.accion = 'TELEFONICA' THEN 1 ELSE 0 END) AS total_call,
           SUM(CASE WHEN crm.accion = 'TERRENO' THEN 1 ELSE 0 END) AS total_terreno,
           MAX(CASE WHEN crm.accion = 'TELEFONICA' THEN 1 ELSE 0 END) AS tiene_call,
           MAX(CASE WHEN crm.accion = 'TERRENO' THEN 1 ELSE 0 END) AS tiene_terreno,
           MAX(CASE WHEN crm.contacto = 'TITULAR' THEN 1 ELSE 0 END) AS tiene_titular,
           MAX(CASE WHEN crm.contacto IN {TIPOS_TERCERO} THEN 1 ELSE 0 END) AS tiene_tercero,
           MAX(CASE WHEN crm.accion IN {TIPOS_CALL_TERRENO} THEN 1 ELSE 0 END) AS tiene_call_terreno,
           MAX(CASE WHEN crm.accion NOT IN {TIPOS_CALL_TERRENO} THEN 1 ELSE 0 END) AS tiene_otra,
           MAX(crm.gestion_fecha) AS ultima_gestion
    INTO #ev
    FROM #rut u
    LEFT JOIN #crm crm ON crm.rut = u.rut
    GROUP BY u.rut;

    -- Gestion que representa al cliente: la de mejor contacto del periodo
    -- (Titular > Tercero > resto), desempatando por la mas reciente.
    SELECT rut, gestion_fecha, accion, contacto
    INTO #mg
    FROM (
        SELECT rut, gestion_fecha, accion, contacto,
               ROW_NUMBER() OVER (
                   PARTITION BY rut
                   ORDER BY CASE
                              WHEN contacto = 'TITULAR' THEN 1
                              WHEN contacto IN {TIPOS_TERCERO} THEN 2
                              ELSE 3
                            END,
                            gestion_fecha DESC,
                            accion,
                            contacto
               ) AS rn
        FROM #crm
    ) ranked
    WHERE rn = 1;

    SELECT u.rut,
           MAX({p_gestion}) AS ultima_gestion_promesa,
           {p_compromiso} AS fecha_promesa
    INTO #pr
    FROM [dbo].[{svc.TABLES['promesas']}] p
    INNER JOIN #rut u ON u.rut = TRY_CAST({p_rut} AS decimal(38, 0))
    WHERE p.{q(cols['p_cartera'])} = @cartera
      AND {p_gestion} >= @inicio
      AND {p_gestion} < @hasta
      {compromiso_not_null}
    GROUP BY u.rut;

    SELECT rut,
           gestion_fecha AS fecha,
           COUNT(*) AS gestiones,
           MAX(CASE WHEN accion IN {TIPOS_CALL_TERRENO} THEN 1 ELSE 0 END) AS call_terreno,
           MAX(CASE WHEN contacto = 'TITULAR' THEN 1 ELSE 0 END) AS titular
    INTO #dia
    FROM #crm
    GROUP BY rut, gestion_fecha;

    BEGIN TRANSACTION;
    DELETE FROM dbo.ctb_iv_operacion WHERE periodo = @periodo;
    DELETE FROM dbo.ctb_iv_cliente WHERE periodo = @periodo;
    DELETE FROM dbo.ctb_iv_cliente_dia WHERE periodo = @periodo;
    DELETE FROM dbo.ctb_iv_foto WHERE periodo = @periodo;

    INSERT INTO dbo.ctb_iv_operacion (periodo, rut, operacion, segmento, canal, fase_cliente, glosa_tipo_cartera,
                                      producto, tipo_campana, detalle_marca, dv, nombre, contencion, contuvo, medible)
    SELECT @periodo, rut, operacion, segmento, canal, fase_cliente, glosa_tipo_cartera,
           producto, tipo_campana, detalle_marca, dv, nombre, contencion, contuvo, medible
    FROM #op;

    INSERT INTO dbo.ctb_iv_cliente (periodo, rut, total_eventos, total_call_terreno, tiene_titular, tiene_tercero,
                                    tiene_call_terreno, tiene_otra, ultima_gestion, mg_fecha, mg_accion, mg_contacto,
                                    tiene_promesa, fecha_promesa, ultima_gestion_promesa,
                                    total_call, total_terreno, tiene_call, tiene_terreno)
    SELECT @periodo, e.rut, e.total_eventos, e.total_call_terreno, e.tiene_titular, e.tiene_tercero,
           e.tiene_call_terreno, e.tiene_otra, e.ultima_gestion, mg.gestion_fecha, mg.accion, mg.contacto,
           CASE WHEN pr.rut IS NOT NULL THEN 1 ELSE 0 END, pr.fecha_promesa, pr.ultima_gestion_promesa,
           e.total_call, e.total_terreno, e.tiene_call, e.tiene_terreno
    FROM #ev e
    LEFT JOIN #mg mg ON mg.rut = e.rut
    LEFT JOIN #pr pr ON pr.rut = e.rut;

    INSERT INTO dbo.ctb_iv_cliente_dia (periodo, rut, fecha, gestiones, call_terreno, titular)
    SELECT @periodo, rut, fecha, gestiones, call_terreno, titular FROM #dia;

    INSERT INTO dbo.ctb_iv_foto (periodo, fecha_carga, firma_medible, construida_en, esquema)
    VALUES (@periodo, @fecha, @firma, SYSDATETIME(), @esquema);
    COMMIT TRANSACTION;
    """
    params = [
        periodo, fecha, svc.DEFAULT_GESTOR, svc.CRM_CARTERA, inicio.isoformat(), fin.isoformat(), firma, ESQUEMA,
        *medible_params,
    ]
    _ejecutar(sql, params)
    logger.info(
        "Foto Contactabilidad Itau Vencida %s (contencion %s) construida en %.1fs",
        periodo, fecha, time.perf_counter() - inicio_t,
    )


def actualizar_medible(periodo: str, fecha: str, firma: str) -> None:
    """Cambiaron los casos medibles del mes: recalcula solo la columna medible de la foto."""
    svc = _svc()
    cols = svc._resolved()
    q = svc._quote
    medible_expr, medible_params = svc._medible_expr(periodo, "c")
    sql = f"""
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @periodo char(7) = ?, @fecha date = ?, @gestor nvarchar(50) = ?, @firma char(40) = ?;

    SELECT c.{q(cols['c_rut'])} AS rut, c.{q(cols['c_operacion'])} AS operacion, MAX({medible_expr}) AS medible
    INTO #med
    FROM [dbo].[{svc.TABLES['contencion']}] c
    WHERE c.{q(cols['c_fecha'])} = @fecha
      AND c.{q(cols['c_gestor'])} = @gestor
    GROUP BY c.{q(cols['c_rut'])}, c.{q(cols['c_operacion'])};

    BEGIN TRANSACTION;
    UPDATE o SET medible = m.medible
    FROM dbo.ctb_iv_operacion o
    INNER JOIN #med m ON m.rut = o.rut AND m.operacion = o.operacion
    WHERE o.periodo = @periodo;
    UPDATE dbo.ctb_iv_foto SET firma_medible = @firma, construida_en = SYSDATETIME() WHERE periodo = @periodo;
    COMMIT TRANSACTION;
    """
    _ejecutar(sql, [periodo, fecha, svc.DEFAULT_GESTOR, firma, *medible_params])
    logger.info("Foto Contactabilidad Itau Vencida %s: medibles actualizados", periodo)


def recalcular(periodo: str) -> dict | None:
    """Rehace la foto del periodo aunque este al dia (por ejemplo, para tomar una carga nueva del CRM)."""
    fecha, firma = _vigente_sin_cache(periodo)
    if not fecha:
        return None
    with _candado(periodo):
        construir(periodo, fecha, firma)
    _avisar_paginas()
    return estado(periodo)


def recalcular_en_segundo_plano(periodo: str) -> None:
    threading.Thread(target=recalcular, args=(periodo,), name="ctb_foto_recalcular", daemon=True).start()


def _avisar_paginas() -> None:
    """Las paginas abiertas consultan la version de datos y vuelven a pedir."""
    import datos_version

    datos_version.VERSION += 1


def _periodos_a_vigilar(hoy: date) -> list[str]:
    actual = hoy.strftime("%Y-%m")
    return [actual, _svc()._previous_period(actual)]


def _ciclo() -> None:
    while True:
        for periodo in _periodos_a_vigilar(date.today()):
            try:
                objetivo = _vigente_sin_cache(periodo)
                antes = estado(periodo)
                despues = asegurar(periodo, objetivo)
                if despues and (not antes or antes["construida_en"] != despues["construida_en"]):
                    _avisar_paginas()
            except Exception as exc:  # un periodo que falla no detiene al otro
                logger.warning("Foto Contactabilidad Itau Vencida %s: %s", periodo, exc)
        time.sleep(INTERVALO)


def iniciar() -> None:
    if os.getenv("CTB_FOTO", "1").strip().lower() in ("0", "false", "no"):
        return
    threading.Thread(target=_ciclo, name="ctb_foto", daemon=True).start()

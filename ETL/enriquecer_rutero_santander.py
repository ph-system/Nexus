"""Agrega a un rutero Santander (rut, numero_operacion) la informacion util para priorizar la ruta.

Contacto directo (CD), telefonos, compromisos, pagos y recurrencia, deuda, direccion y alertas. Los contactos y los
pagos se buscan en TODAS las carteras, no solo en Santander. Solo lee las bases; escribe sobre el mismo Excel y deja
el original en <archivo>_original.xlsx.

Pagos: el bench STH solo dice si la operacion quedo contenida en el mes (no trae fecha ni monto), por eso se informa
el mes. Una operacion sin meses cerrados en el bench queda SIN HISTORIA, que no es lo mismo que no pagar.

Uso:
    python ETL/enriquecer_rutero_santander.py
    python ETL/enriquecer_rutero_santander.py --archivo "otro rutero.xlsx"
"""
import argparse
import re
import shutil
import unicodedata
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from estrategia_asignacion_santander import cargar_ruts, query_df
from etl_comun import sqlserver
from recarga_gest_crm_mes import crm

CRM_SANTANDER = 530
MANDANTE_SANTANDER = 39
ESTADO_LISTA_NEGRA = 12  # estadodatocliente del CRM
FONO_ERRONEO = {"TELEFONO ERRONEO", "EQUIVOCADO"}
INICIO_HISTORIA = "2026-05-01"
DIAS_CD_RECIENTE = 60
SIN_HISTORIA = "SIN HISTORIA"
ILEGALES = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
BLOQUE_RUT = 2000

FECHA, MONTO, PCT, ENTERO = "dd-mm-yyyy", "#,##0", "0%", "0"
# (grupo, color del encabezado, [(columna, formato, ancho)])
GRUPOS = [
    ("Rutero", "404040", [("rut", None, 11), ("numero_operacion", None, 17)]),
    ("Prioridad", "C00000", [("PRIORIDAD", None, 11), ("RECURRENCIA_PAGO", None, 17)]),
    ("Cliente y deuda", "1F4E78", [
        ("DV", None, 5), ("NOMBRE", None, 34), ("PRODUCTO", None, 20), ("CICLO", ENTERO, 7), ("DIAS_MORA", ENTERO, 10),
        ("MONTO_MORA", MONTO, 14), ("DEUDA_TOTAL", MONTO, 15), ("FECHA_VENCIMIENTO", FECHA, 13), ("PERFIL", None, 11),
        ("EJECUTIVO_CARTERIZADO", None, 22), ("ESTADO_CRM", None, 10)]),
    ("Contacto directo", "548235", [
        ("TIENE_CD", None, 9), ("N_CD", ENTERO, 7), ("MESES_CON_CD", ENTERO, 10), ("FECHA_ULTIMO_CD", FECHA, 13),
        ("DIAS_DESDE_CD", ENTERO, 10), ("CARTERA_ULTIMO_CD", None, 24), ("RESPUESTA_ULTIMO_CD", None, 30),
        ("OBSERVACION_ULTIMO_CD", None, 45), ("USUARIO_ULTIMO_CD", None, 16), ("CARTERAS_CON_CD", None, 30)]),
    ("Telefonos CD", "7F6000", [
        ("TELEFONO_CD_1", None, 13), ("FECHA_TELEFONO_CD_1", FECHA, 13), ("TELEFONO_CD_2", None, 13),
        ("TELEFONO_CD_3", None, 13), ("TELEFONOS_CD", None, 32)]),
    ("Compromisos", "7030A0", [
        ("N_COMPROMISOS", ENTERO, 13), ("FECHA_ULTIMO_COMPROMISO", FECHA, 15), ("MONTO_ULTIMO_COMPROMISO", MONTO, 15)]),
    ("Pagos", "C55A11", [
        ("PAGO_MES_ACTUAL", None, 11), ("N_MESES_PAGO", ENTERO, 9), ("N_MESES_EN_CARTERA", ENTERO, 11),
        ("PCT_RECURRENCIA", PCT, 13), ("ULTIMO_MES_PAGO", None, 11), ("MESES_PAGO", None, 30),
        ("MESES_PAGO_RUT", None, 30), ("PAGOS_OTRAS_CARTERAS", None, 34)]),
    ("Ubicacion", "2F75B5", [
        ("DIRECCION", None, 48), ("COMUNA", None, 18), ("CIUDAD", None, 18), ("REGION", None, 22), ("EMAIL", None, 30)]),
    ("Alertas", "C00000", [("BLOQUEO_LEY_COBRANZA", None, 17), ("TELEFONOS_LISTA_NEGRA", None, 26),
                            ("TELEFONO_CD_1_ERRONEO", None, 18)]),
]


def parse_args() -> argparse.Namespace:
    raiz = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--archivo", default=str(raiz / "RUTERO_SANTANDER.xlsx"))
    return parser.parse_args()


def clave_op(s: pd.Series) -> pd.Series:
    """Operacion como texto sin ceros a la izquierda (las hay con letras: 00000F249500)."""
    return s.fillna("").astype(str).str.strip().str.upper().str.lstrip("0")


def limpiar_fono(s: pd.Series) -> pd.Series:
    """Telefono de 9 digitos; lo demas (0, 2147483647, 999999999) no es un telefono."""
    t = s.fillna("").astype(str).str.replace(r"\D", "", regex=True)
    return t.where(t.str.fullmatch(r"[2-9]\d{8}") & ~t.str.fullmatch(r"(\d)\1{8}"), "")


def texto(s: pd.Series) -> pd.Series:
    return s.fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip()


def sin_tildes(v: str) -> str:
    """MAIPÚ -> MAIPU, ÑUÑOA -> NUNOA: las direcciones vienen escritas de ambas formas."""
    return unicodedata.normalize("NFKD", str(v)).encode("ascii", "ignore").decode().strip().upper()


def unir(s) -> str:
    return ", ".join(dict.fromkeys(x for x in s if x))


def crm_df(cn, sql: str, ruts: list[int], params: tuple = ()) -> pd.DataFrame:
    """Consulta del CRM por bloques de RUT; {ruts} se reemplaza por la lista."""
    filas = []
    with cn.cursor() as cur:
        for i in range(0, len(ruts), BLOQUE_RUT):
            lista = ",".join(map(str, ruts[i : i + BLOQUE_RUT]))
            cur.execute(sql.replace("{ruts}", lista), params)
            filas.extend(cur.fetchall())
        columnas = [c[0] for c in cur.description]
    return pd.DataFrame(filas, columns=columnas)


def leer_cd(cur, cn_crm, ruts: list[int]) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Contactos directos en todas las carteras (historia cargada en SQL Server mas lo que hoy tiene el CRM) y, aparte,
    la ultima vez que cada telefono del RUT se tipifico como erroneo."""
    historia = query_df(
        cur,
        """
        SELECT TRY_CAST(g.rut AS bigint) AS rut, g.GestionFecha AS fecha, g.GestionHora AS hora, g.cartera,
               g.telefono, g.ContactoGestion AS contacto, g.RespuestaGestion AS respuesta, g.observaciones AS observacion,
               g.UsuarioGestion AS usuario
        FROM dbo.tmp_GEST_CRM g
        INNER JOIN #ruts r ON r.rut = TRY_CAST(g.rut AS bigint)
        """,
    )
    actual = crm_df(
        cn_crm,
        """
        SELECT g.rut, DATE(g.fechaInsert) AS fecha, TIME(g.fechaInsert) AS hora, g.idCartera AS cartera,
               IF(t.telefono IS NULL, g.fono, t.telefono) AS telefono, td.nombre AS contacto, r.nombre AS respuesta,
               g.observaciones AS observacion, UPPER(g.username) AS usuario
        FROM gestion g
        LEFT JOIN tipodeudor td ON g.idTipoDeudor = td.idTipoDeudor
        LEFT JOIN respuesta r ON g.idRespuesta = r.idRespuesta
        LEFT JOIN telefono t ON g.idTelefono = t.idTelefono
        WHERE g.rut IN ({ruts}) AND g.fechaInsert >= %s AND g.observaciones NOT IN ('__INTENTO_LLAMADA__')
        """,
        ruts,
        (INICIO_HISTORIA,),
    )
    directos = set(query_df(cur, "SELECT valor FROM dbo.kpi_tipo_contacto WHERE tipo = 'DIRECTO'")["valor"])
    g = pd.concat([historia, actual], ignore_index=True)
    g["contacto"] = texto(g["contacto"])
    g["fecha"] = pd.to_datetime(g["fecha"])
    malos = g[g["contacto"].str.upper().isin(FONO_ERRONEO)]
    malos = malos.assign(telefono=limpiar_fono(malos["telefono"])).groupby(["rut", "telefono"])["fecha"].max().reset_index()
    g = g[g["contacto"].str.upper().isin(directos)].copy()
    # La hora llega como time (SQL Server) o timedelta (CRM): ambas a HH:MM:SS.
    g["hora"] = g["hora"].map(lambda h: str(h).split(" ")[-1].split(".")[0].zfill(8))
    g["telefono"] = limpiar_fono(g["telefono"])
    for col in ("respuesta", "observacion", "usuario"):
        g[col] = texto(g[col])
    g["usuario"] = g["usuario"].str.upper()
    g = g.sort_values(["rut", "fecha", "hora"], ascending=[True, False, False], kind="stable")
    # La misma gestion viene en ambas fuentes y, a veces, repetida por cada operacion del RUT.
    return g.drop_duplicates(["rut", "fecha", "hora", "cartera"]).reset_index(drop=True), malos


def resumir_cd(cd: pd.DataFrame, negros: pd.DataFrame, hoy: pd.Timestamp) -> pd.DataFrame:
    res = cd.groupby("rut").agg(
        N_CD=("fecha", "size"),
        MESES_CON_CD=("fecha", lambda s: s.dt.to_period("M").nunique()),
        FECHA_ULTIMO_CD=("fecha", "first"),
        CARTERA_ULTIMO_CD=("cartera_nombre", "first"),
        RESPUESTA_ULTIMO_CD=("respuesta", "first"),
        OBSERVACION_ULTIMO_CD=("observacion", "first"),
        USUARIO_ULTIMO_CD=("usuario", "first"),
        CARTERAS_CON_CD=("cartera_nombre", unir),
    )
    res["DIAS_DESDE_CD"] = (hoy - res["FECHA_ULTIMO_CD"]).dt.days
    # Telefonos del mas reciente al mas antiguo, sin los que estan en lista negra para ese RUT.
    vetados = set(zip(negros["rut"], negros["telefono"]))
    f = cd[cd["telefono"] != ""].drop_duplicates(["rut", "telefono"])
    f = f[[(r, t) not in vetados for r, t in zip(f["rut"], f["telefono"])]].copy()
    f["n"] = f.groupby("rut").cumcount() + 1
    for n in (1, 2, 3):
        res[f"TELEFONO_CD_{n}"] = f[f["n"] == n].set_index("rut")["telefono"]
    res["FECHA_TELEFONO_CD_1"] = f[f["n"] == 1].set_index("rut")["fecha"]
    res["TELEFONOS_CD"] = f.groupby("rut")["telefono"].agg(", ".join)
    return res


def leer_bench(cur) -> pd.DataFrame:
    """Una fila por operacion y mes con su ultima foto del mes. No se toma la ultima foto general: algunas traen
    solo operaciones contenidas (29-07) y dejarian fuera a las que no pagaron."""
    b = query_df(
        cur,
        """
        SELECT TRY_CAST(b.fld_Rut AS bigint) AS rut, b.fld_Operaciones AS op, b.fecha_carga,
               b.id_bench_sth AS id, TRY_CAST(b.fld_Contenido AS int) AS contenido, TRY_CAST(b.fld_Ciclo AS int) AS ciclo,
               b.fld_Perfil AS perfil, b.[fld_Producto cliente] AS producto, b.[fld_MM$ Monto] AS monto
        FROM dbo.tmp_bench_STH b
        INNER JOIN #ruts r ON r.rut = TRY_CAST(b.fld_Rut AS bigint)
        WHERE b.fecha_carga >= ?
        """,
        (INICIO_HISTORIA,),
    )
    b["_op"] = clave_op(b["op"])
    b["mes"] = pd.to_datetime(b["fecha_carga"]).dt.strftime("%Y-%m")
    b["contenido"] = b["contenido"].fillna(0).astype(int)
    return b.sort_values(["fecha_carga", "id"]).drop_duplicates(["rut", "_op", "mes"], keep="last")


def recurrencia(pagados: int, total: int) -> str:
    if not total:
        return SIN_HISTORIA
    if not pagados:
        return "NO PAGA"
    if pagados == total and total >= 2:
        return "SIEMPRE PAGA"
    return "FRECUENTE" if pagados / total >= 0.5 else "OCASIONAL"


def resumir_pagos(b: pd.DataFrame, mes_actual: str) -> pd.DataFrame:
    """Por RUT y operacion. La recurrencia usa solo meses cerrados; el mes en curso va aparte."""
    cerrados = b[b["mes"] < mes_actual]
    res = b.groupby(["rut", "_op"]).agg(_n=("mes", "size"))
    res["N_MESES_EN_CARTERA"] = cerrados.groupby(["rut", "_op"]).size()
    res["N_MESES_PAGO"] = cerrados.groupby(["rut", "_op"])["contenido"].sum()
    for col in ("N_MESES_EN_CARTERA", "N_MESES_PAGO"):
        res[col] = res[col].fillna(0).astype(int)
    res["PCT_RECURRENCIA"] = res["N_MESES_PAGO"] / res["N_MESES_EN_CARTERA"].where(res["N_MESES_EN_CARTERA"] > 0)
    pagos = b[b["contenido"] == 1].sort_values("mes")
    res["MESES_PAGO"] = pagos.groupby(["rut", "_op"])["mes"].agg(", ".join)
    res["ULTIMO_MES_PAGO"] = pagos.groupby(["rut", "_op"])["mes"].last()
    actual = b[b["mes"] == mes_actual].set_index(["rut", "_op"])
    res["PAGO_MES_ACTUAL"] = actual["contenido"].map({1: "SI", 0: "NO"})
    res["_ciclo"], res["_monto"] = actual["ciclo"], actual["monto"]
    ultimo = b.sort_values("mes").groupby(["rut", "_op"]).last()
    res["PERFIL"], res["_producto"] = texto(ultimo["perfil"]).str.upper(), ultimo["producto"]
    return res.drop(columns="_n").reset_index()


def leer_otros_pagos(cur) -> pd.Series:
    """Pagos del RUT en carteras que no son Santander, ej: "SC TELEFONIA 2026-10, GM 2026-11"."""
    p = query_df(
        cur,
        """
        SELECT DISTINCT p.rut, p.mandante, p.periodo
        FROM dbo.kpi_pagos p
        INNER JOIN #ruts r ON r.rut = p.rut
        WHERE p.pago_efectivo = 1 AND p.mandante NOT LIKE 'SANTANDER%'
        """,
    ).sort_values(["rut", "mandante", "periodo"])
    p["t"] = p["mandante"] + " " + p["periodo"]
    return p.groupby("rut")["t"].agg(", ".join)


def leer_compromisos(cur) -> pd.DataFrame:
    """Compromisos de la cartera Santander; el monto suma las operaciones del ultimo compromiso."""
    c = query_df(
        cur,
        """
        SELECT TRY_CAST(c.RutCliente AS bigint) AS rut, c.FechaGestion, c.FechaCompromiso, c.MontoCompromiso, c.NroOperacion
        FROM dbo.tmp_FECHA_COMPROMISO_CRM c
        INNER JOIN #ruts r ON r.rut = TRY_CAST(c.RutCliente AS bigint)
        WHERE c.cartera = ? AND c.FechaCompromiso IS NOT NULL
        """,
        (CRM_SANTANDER,),
    ).drop_duplicates()
    c["MontoCompromiso"] = pd.to_numeric(c["MontoCompromiso"], errors="coerce")
    c["FechaCompromiso"] = pd.to_datetime(c["FechaCompromiso"])
    res = c.groupby("rut").agg(N_COMPROMISOS=("FechaGestion", "nunique"))
    ult = c[c["FechaGestion"] == c.groupby("rut")["FechaGestion"].transform("max")]
    ult = ult.groupby("rut").agg(FECHA_ULTIMO_COMPROMISO=("FechaCompromiso", "max"),
                                 MONTO_ULTIMO_COMPROMISO=("MontoCompromiso", "sum"))
    return res.join(ult)


def leer_documentos(cn_crm, ruts: list[int]) -> pd.DataFrame:
    """Una fila por RUT y operacion: la vigente (ALTA) y mas reciente."""
    d = crm_df(
        cn_crm,
        f"""SELECT idRegistro, rut, nroDocumento, nombreProducto, montoMora, deudaTotal, diasMora, fecVencimiento, ad1 AS ciclo,
                   estadoGestion, fechaActualizacionCarga
            FROM documento WHERE idCartera = {CRM_SANTANDER} AND rut IN ({{ruts}})""",
        ruts,
    )
    d["_op"] = clave_op(d["nroDocumento"])
    d["_alta"] = d["estadoGestion"].eq("ALTA")
    d["_act"] = pd.to_datetime(d["fechaActualizacionCarga"], errors="coerce")
    return d.sort_values(["_alta", "_act", "idRegistro"], ascending=False).drop_duplicates(["rut", "_op"])


def leer_direcciones(cn_crm, ruts: list[int]) -> pd.DataFrame:
    d = crm_df(
        cn_crm,
        """SELECT idDireccion, rut, direccion, numero, tipoDireccion, ciudad, region, comunacallejera, comuna, fechaInsert
           FROM direccion WHERE rut IN ({ruts}) AND COALESCE(direccion, '') <> ''""",
        ruts,
    )
    for col in ("direccion", "numero", "ciudad", "region", "comunacallejera", "comuna"):
        d[col] = texto(d[col])
    # La comuna suele ser el ultimo tramo de la direccion ("TOKIO, 80,VILLA JAPON,VALPARAISO"): se toma de ahi solo
    # si existe en el catalogo de comunas del CRM.
    catalogo = crm_df(cn_crm, "SELECT Nombre FROM comuna WHERE 0 IN (0, {ruts})", [0])["Nombre"]
    catalogo = {sin_tildes(c) for c in catalogo.dropna()} - {"S/C", ""}
    partes = (d["direccion"] + "," + d["numero"]).map(lambda s: [p.strip() for p in s.split(",") if p.strip()])
    ultima = partes.map(lambda p: sin_tildes(p[-1]) if len(p) > 1 else "")
    en_catalogo = ultima.isin(catalogo)
    campo = d["comuna"].where(d["comuna"] != "", d["comunacallejera"]).map(sin_tildes)
    d["COMUNA"] = ultima.where(en_catalogo, campo.where(campo.isin(catalogo), ""))
    d["DIRECCION"] = [", ".join(p[:-1] if c else p) for p, c in zip(partes, en_catalogo)]
    d["_part"] = d["tipoDireccion"].eq("PARTICULAR")
    d["_fecha"] = pd.to_datetime(d["fechaInsert"], errors="coerce")
    d = d.sort_values(["_part", "_fecha", "idDireccion"], ascending=False).drop_duplicates("rut")
    d["CIUDAD"], d["REGION"] = d["ciudad"].map(sin_tildes), d["region"].map(sin_tildes)
    for col in ("CIUDAD", "REGION"):
        d[col] = d[col].where(~d[col].str.contains("^SIN |SELECCIONE"), "")
    return d.set_index("rut")[["DIRECCION", "COMUNA", "CIUDAD", "REGION"]]


def armar(base: pd.DataFrame, cur, cn_crm, hoy: pd.Timestamp) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ruts = [int(r) for r in base["_rut"].dropna().unique()]
    cargar_ruts(cur, ruts)
    mes_actual = hoy.strftime("%Y-%m")

    carteras = crm_df(cn_crm, "SELECT idCartera, nombre FROM cartera WHERE 0 IN (0, {ruts})", [0])
    nombres = dict(zip(carteras["idCartera"], texto(carteras["nombre"]).str.upper()))
    negros = crm_df(
        cn_crm, f"SELECT rut, telefono FROM telefono WHERE rut IN ({{ruts}}) AND idEstadoDatoCliente = {ESTADO_LISTA_NEGRA}", ruts
    )
    negros["telefono"] = limpiar_fono(negros["telefono"])
    negros = negros[negros["telefono"] != ""].drop_duplicates()

    cd, malos = leer_cd(cur, cn_crm, ruts)
    cd["cartera_nombre"] = cd["cartera"].map(lambda c: nombres.get(c, f"CARTERA {c}"))
    bench = leer_bench(cur)
    pagos = resumir_pagos(bench, mes_actual)
    docs = leer_documentos(cn_crm, ruts)
    clientes = crm_df(cn_crm, "SELECT rut, dv, nombreCliente FROM cliente WHERE rut IN ({ruts})", ruts).drop_duplicates("rut").set_index("rut")
    emails = crm_df(cn_crm, "SELECT rut, email FROM email WHERE rut IN ({ruts}) AND email LIKE '%%@%%' ORDER BY fechaInsert DESC, idEmail DESC", ruts, ())
    ley = crm_df(
        cn_crm, f"SELECT rut, MAX(fechaInsert) AS f FROM rut_bloqueados_ley_cobranza WHERE idMandante = {MANDANTE_SANTANDER} AND rut IN ({{ruts}}) GROUP BY rut", ruts
    )
    carterizado = query_df(
        cur,
        """SELECT TRY_CAST(c.rut AS bigint) AS rut, c.ejecutivo FROM dbo.tmp_carterizado_STH c
           INNER JOIN #ruts r ON r.rut = TRY_CAST(c.rut AS bigint) WHERE c.mes_carterizado = ? ORDER BY c.id DESC""",
        (f"{mes_actual}-01",),
    ).drop_duplicates("rut").set_index("rut")["ejecutivo"]

    # Datos por RUT y operacion: los cruces son 1 a 1, no agregan filas.
    claves = ["_rut", "_op"]
    s = base.merge(docs.rename(columns={"rut": "_rut"}), on=claves, how="left", validate="m:1")
    s = s.merge(pagos.rename(columns={"rut": "_rut"}), on=claves, how="left", validate="m:1")
    s["PRODUCTO"] = texto(s["nombreProducto"]).where(s["nombreProducto"].notna(), texto(s["_producto"]))
    s["CICLO"] = pd.to_numeric(s["ciclo"], errors="coerce").fillna(pd.to_numeric(s["_ciclo"], errors="coerce"))
    s["DIAS_MORA"], s["MONTO_MORA"], s["DEUDA_TOTAL"] = s["diasMora"], s["montoMora"], s["deudaTotal"]
    s["FECHA_VENCIMIENTO"] = pd.to_datetime(s["fecVencimiento"], errors="coerce")
    s["ESTADO_CRM"] = s["estadoGestion"].fillna("NO ESTA")
    for col in ("N_MESES_EN_CARTERA", "N_MESES_PAGO"):
        s[col] = s[col].fillna(0).astype(int)
    s["PAGO_MES_ACTUAL"] = s["PAGO_MES_ACTUAL"].fillna("SIN DATO")
    s["RECURRENCIA_PAGO"] = [recurrencia(p, t) for p, t in zip(s["N_MESES_PAGO"], s["N_MESES_EN_CARTERA"])]

    # Datos por RUT.
    r = s["_rut"]
    s["DV"], s["NOMBRE"] = r.map(clientes["dv"]), r.map(texto(clientes["nombreCliente"]))
    s["EJECUTIVO_CARTERIZADO"] = r.map(carterizado)
    pagados = bench[bench["contenido"] == 1].sort_values("mes")
    s["MESES_PAGO_RUT"] = r.map(pagados.groupby("rut")["mes"].agg(unir))
    s["PAGOS_OTRAS_CARTERAS"] = r.map(leer_otros_pagos(cur))
    s["EMAIL"] = r.map(emails.drop_duplicates("rut").set_index("rut")["email"])
    # El bloqueo por ley de cobranza es temporal: se informa con la fecha en que el CRM lo registro.
    s["BLOQUEO_LEY_COBRANZA"] = r.map(pd.to_datetime(ley.set_index("rut")["f"]).dt.strftime("SI (%d-%m-%Y)"))
    s["TELEFONOS_LISTA_NEGRA"] = r.map(negros.groupby("rut")["telefono"].agg(", ".join))
    for tabla in (resumir_cd(cd, negros, hoy), leer_compromisos(cur), leer_direcciones(cn_crm, ruts)):
        for col in tabla.columns:
            s[col] = r.map(tabla[col])
    # El telefono principal se marco erroneo despues de su ultimo contacto directo.
    malo = pd.Series(malos["fecha"].values, index=pd.MultiIndex.from_frame(malos[["rut", "telefono"]]))
    fecha_malo = pd.Series(malo.reindex(pd.MultiIndex.from_arrays([r, s["TELEFONO_CD_1"].fillna("-")])).values, index=s.index)
    s["TELEFONO_CD_1_ERRONEO"] = fecha_malo.where(fecha_malo > s["FECHA_TELEFONO_CD_1"]).dt.strftime("SI (%d-%m-%Y)")
    s["TIENE_CD"] = s["N_CD"].gt(0).map({True: "SI", False: "NO"})
    s["N_CD"] = s["N_CD"].fillna(0).astype(int)

    puntos = (s["DIAS_DESDE_CD"] <= DIAS_CD_RECIENTE).astype(int) + (s["PCT_RECURRENCIA"] >= 0.5).astype(int)
    s["PRIORIDAD"] = puntos.map({2: "ALTA", 1: "MEDIA", 0: "BAJA"}).mask(s["PAGO_MES_ACTUAL"] == "SI", "YA PAGÓ")

    en_rutero = pd.MultiIndex.from_frame(bench[["rut", "_op"]]).isin(pd.MultiIndex.from_frame(base[claves]))
    meses = bench[en_rutero].pivot(index=["rut", "_op"], columns="mes", values="contenido").reset_index()
    meses = base.merge(meses.rename(columns={"rut": "_rut"}), on=claves, how="inner").drop(columns=claves)
    detalle = pd.DataFrame({
        "rut": cd["rut"].astype(str), "fecha": cd["fecha"], "hora": cd["hora"], "cartera": cd["cartera_nombre"],
        "telefono": cd["telefono"], "contacto": cd["contacto"], "respuesta": cd["respuesta"],
        "observacion": cd["observacion"], "usuario": cd["usuario"],
    })
    return s, detalle, meses


def celda(v):
    if v is None or v is pd.NaT or (isinstance(v, float) and pd.isna(v)) or v is pd.NA:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, str):
        v = ILEGALES.sub("", v)
        # Un texto del CRM que parte con "=" no debe quedar como formula.
        return (" " + v if v.startswith("=") else v) or None
    return v.item() if hasattr(v, "item") else v


def hoja(ws, df: pd.DataFrame, columnas: list[tuple], colores: list[str], fila_titulo: int = 1, congelar: str = "A2") -> None:
    for j, ((col, _, ancho), color) in enumerate(zip(columnas, colores), start=1):
        c = ws.cell(fila_titulo, j, col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = ancho
    for fila in df[[c for c, *_ in columnas]].itertuples(index=False, name=None):
        ws.append([celda(v) for v in fila])
    for j, (_, formato, _) in enumerate(columnas, start=1):
        if formato:
            for (c,) in ws.iter_rows(min_row=fila_titulo + 1, min_col=j, max_col=j):
                c.number_format = formato
    ws.row_dimensions[fila_titulo].height = 32
    ws.freeze_panes = congelar
    ws.auto_filter.ref = f"A{fila_titulo}:{get_column_letter(len(columnas))}{ws.max_row}"


def hoja_resumen(ws, s: pd.DataFrame, cd: pd.DataFrame) -> None:
    azul = PatternFill("solid", fgColor="1F4E78")
    cortes = [
        ("Prioridad", "PRIORIDAD", ["ALTA", "MEDIA", "BAJA", "YA PAGÓ"]),
        ("Recurrencia de pago", "RECURRENCIA_PAGO", ["SIEMPRE PAGA", "FRECUENTE", "OCASIONAL", "NO PAGA", SIN_HISTORIA]),
        ("Tiene contacto directo", "TIENE_CD", ["SI", "NO"]),
        ("Pagó en el mes", "PAGO_MES_ACTUAL", ["SI", "NO", "SIN DATO"]),
    ]

    def titulo(*valores) -> None:
        ws.append(list(valores))
        for c in ws[ws.max_row]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), azul

    for nombre, col, orden in cortes:
        titulo(nombre, "Operaciones", "RUT")
        for v in orden:
            g = s[s[col] == v]
            ws.append([v, len(g), int(g["rut"].nunique())])
        ws.append([])
    titulo("Cartera del contacto directo", "Contactos", "RUT")
    for v, g in sorted(cd.groupby("cartera"), key=lambda x: -len(x[1])):
        ws.append([v, len(g), int(g["rut"].nunique())])
    for fila in ws.iter_rows(min_col=2, max_col=3):
        for c in fila:
            c.number_format = MONTO
    for letra, ancho in (("A", 38), ("B", 14), ("C", 12)):
        ws.column_dimensions[letra].width = ancho


def escribir(destino: Path, nombre_hoja: str, s: pd.DataFrame, cd: pd.DataFrame, meses: pd.DataFrame) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = nombre_hoja
    columnas = [c for _, _, cols in GRUPOS for c in cols]
    colores = [color for _, color, cols in GRUPOS for _ in cols]
    hoja(ws, s, columnas, colores, congelar="C2")
    hoja_resumen(wb.create_sheet("Resumen"), s, cd)
    anchos = {"rut": 11, "fecha": 12, "hora": 10, "cartera": 32, "telefono": 12, "contacto": 26, "respuesta": 34, "observacion": 70, "usuario": 16}
    cols = [(c, FECHA if c == "fecha" else None, anchos[c]) for c in cd.columns]
    hoja(wb.create_sheet("Detalle CD"), cd, cols, ["548235"] * len(cols))
    cols = [(c, None, 17 if c == "numero_operacion" else 11) for c in meses.columns]
    hoja(wb.create_sheet("Pagos por mes"), meses, cols, ["C55A11"] * len(cols), congelar="C2")
    try:
        wb.save(destino)
    except PermissionError:
        # El Excel esta abierto: se guarda con la hora.
        destino = destino.with_name(f"{destino.stem}_{datetime.now():%H%M%S}{destino.suffix}")
        wb.save(destino)
    return destino


def main() -> None:
    archivo = Path(parse_args().archivo)
    respaldo = archivo.with_name(f"{archivo.stem}_original{archivo.suffix}")
    # Si ya se enriquecio antes, se parte siempre del original.
    origen = respaldo if respaldo.exists() else archivo
    libro = pd.ExcelFile(origen)
    nombre_hoja = libro.sheet_names[0]
    base = libro.parse(nombre_hoja, dtype=str)[["rut", "numero_operacion"]].dropna(how="all").reset_index(drop=True)
    libro.close()
    base["_rut"] = pd.to_numeric(base["rut"], errors="coerce").astype("int64")
    base["_op"] = clave_op(base["numero_operacion"])

    cn_crm, cn_sql = crm(), sqlserver()
    try:
        s, cd, meses = armar(base, cn_sql.cursor(), cn_crm, pd.Timestamp(date.today()))
    finally:
        cn_crm.close()
        cn_sql.close()
    if not (s["rut"].equals(base["rut"]) and s["numero_operacion"].equals(base["numero_operacion"])):
        raise RuntimeError("El resultado no conserva las filas del rutero")

    if not respaldo.exists():
        shutil.copy2(archivo, respaldo)
    for col in ("PRIORIDAD", "RECURRENCIA_PAGO", "TIENE_CD", "PAGO_MES_ACTUAL", "ESTADO_CRM"):
        print(s[col].value_counts().to_string(), "\n")
    print(f"{len(s)} operaciones | {s['rut'].nunique()} RUT | {len(cd)} contactos directos")
    print(f"Respaldo: {respaldo}")
    print(f"OK: {escribir(archivo, nombre_hoja, s, cd, meses)}")


if __name__ == "__main__":
    main()

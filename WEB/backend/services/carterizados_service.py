"""Carga de los carterizados: Excel de asignacion de clientes u operaciones a ejecutivos por mes.

Panel Carterizados > Carga de carterizados. Reemplaza al proyecto aparte `carterizados`
(CLI `python -m src.main --etl X --file Y`) con sus mismas reglas de validacion:

- Se lee la primera hoja. Los encabezados se comparan sin acentos, en minusculas y con simbolos -> '_',
  y se aceptan variantes (ALIAS_*).
- Cada cartera valida sus columnas obligatorias (las filas que fallan van a rechazos con su motivo)
  y descarta duplicados por su clave de negocio, conservando la ultima fila.
- Cada carga REEMPLAZA los meses que trae (DELETE + INSERT en una transaccion) y no toca los demas
  meses: el Excel de un mes debe venir completo.

Agregados del panel:
- El mes lo elige el panel (obligatorio): todas las filas van a ese mes. El Excel no trae columna de mes;
  si la trae (archivo antiguo) se ignora, y solo se informa si dice otro mes.
- La cartera se reconoce por el nombre del archivo (`detectar_cartera`).
- Nombres de ejecutivos corregidos segun la nomina antes de cargar (misma regla que
  ETL/corregir_nombres.py) y avisos antes de confirmar (carga parcial, ejecutivos nuevos).
- BIT se carga por separado: BIT Vigente y BIT Castigo comparten dbo.tmp_BIT_carterizado y cada una
  reemplaza solo sus filas (CARTERA = VIGENTE / CASTIGO) del mes.

Flujo sin estado: `previsualizar` valida y muestra que meses se reemplazan; al confirmar el navegador
reenvia el mismo archivo a `cargar`.
"""
from __future__ import annotations

import logging
import re
import unicodedata
import uuid
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from io import BytesIO
from typing import Callable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import cache
from database import get_connection, run_query


logger = logging.getLogger("uvicorn.error")

MAX_BYTES = 30 * 1024 * 1024
MUESTRA_RECHAZOS = 50
MESES_RESUMEN = 3
MOTIVO = "motivo_rechazo"
# Avisos de volumen: menos del 70% o mas del 150% de las filas de referencia.
UMBRAL_MENOS = 0.7
UMBRAL_MAS = 1.5

MESES_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]

# Encabezados aceptados, ya normalizados (ver _norm_header), en orden de preferencia.
ALIAS_MES = ["mes_del_carterizado", "mes_carterizado", "mes_de_carterizado", "mes", "periodo", "mes_carga"]
ALIAS_RUT = ["rut", "rut_cliente", "rut_deudor"]
ALIAS_EJECUTIVO = ["ejecutivo", "ejecutiva", "ejecutivo_asignado", "nombre_ejecutivo"]
ALIAS_OP = ["op", "operacion", "nro_operacion", "n_operacion", "numero_operacion", "num_operacion", "no_operacion"]


class ArchivoInvalido(ValueError):
    """Error del archivo subido: se muestra tal cual al usuario (HTTP 400)."""


@dataclass(frozen=True)
class Cartera:
    codigo: str
    nombre: str
    tabla: str
    # Columnas canonicas -> encabezados aceptados. Todas deben venir, salvo la del periodo si se elige el mes.
    aliases: dict[str, list[str]]
    # Encabezados de la plantilla, en el orden de `aliases` y sin la columna del periodo (el mes se elige en el panel).
    plantilla: list[str]
    transform: str
    # Columna de periodo: mes_carterizado (DATE dia 1) o periodo (CHAR(7) YYYY-MM).
    col_periodo: str
    col_ejecutivo: str
    # Columnas del INSERT, en orden, y su tipo en la tabla temporal.
    staging: list[tuple[str, str]]
    # Columnas de la tabla destino cuando difieren de las del staging (BIT: CARTERA).
    destino: list[str] | None = None
    # Recorte de texto al largo de la columna destino (SCT y SC MT Telefonia tienen columnas cortas).
    recortes: dict[str, int] | None = None
    aviso: str = ""
    # Varias carteras en una misma tabla (BIT VIGENTE / CASTIGO): (columna, valor). Cada carga lee,
    # reemplaza y compara solo las filas con ese valor.
    filtro: tuple[str, str] | None = None


_STG_TRAZA = [
    ("mes_carterizado", "DATE NOT NULL"),
    ("fecha_carga", "DATETIME2(0) NOT NULL"),
    ("archivo_origen", "NVARCHAR(260) NOT NULL"),
    ("lote_id", "UNIQUEIDENTIFIER NOT NULL"),
]
_STG_RUT_EJECUTIVO = [("rut", "NVARCHAR(100) NOT NULL"), ("ejecutivo", "NVARCHAR(200) NOT NULL"), *_STG_TRAZA]
_STG_SCT = [
    ("rut", "NVARCHAR(100) NOT NULL"),
    ("op", "NVARCHAR(100) NOT NULL"),
    ("ejecutivo", "NVARCHAR(200) NOT NULL"),
    *_STG_TRAZA,
]
_ALIAS_RUT_EJECUTIVO = {"rut": ALIAS_RUT, "ejecutivo": ALIAS_EJECUTIVO, "mes_carterizado": ALIAS_MES}
_ALIAS_SCT = {"rut": ALIAS_RUT, "op": ALIAS_OP, "ejecutivo": ALIAS_EJECUTIVO, "mes_carterizado": ALIAS_MES}
_RECORTE_SCT = {"ejecutivo": 50, "archivo_origen": 50}


def _cartera_rut_ejecutivo(codigo: str, nombre: str, tabla: str) -> Cartera:
    return Cartera(
        codigo=codigo,
        nombre=nombre,
        tabla=tabla,
        aliases=_ALIAS_RUT_EJECUTIVO,
        plantilla=["RUT", "EJECUTIVO"],
        transform="rut_ejecutivo",
        col_periodo="mes_carterizado",
        col_ejecutivo="ejecutivo",
        staging=_STG_RUT_EJECUTIVO,
    )


def _cartera_sct(codigo: str, nombre: str, tabla: str) -> Cartera:
    return Cartera(
        codigo=codigo,
        nombre=nombre,
        tabla=tabla,
        aliases=_ALIAS_SCT,
        plantilla=["RUT", "OP", "EJECUTIVO"],
        transform="sct",
        col_periodo="mes_carterizado",
        col_ejecutivo="ejecutivo",
        staging=_STG_SCT,
        recortes=_RECORTE_SCT,
    )


def _cartera_bit(codigo: str, nombre: str, valor: str, con_operacion: bool) -> Cartera:
    # CASTIGO no usa operacion (su productividad cruza solo por RUT): no se pide y se guarda ''.
    operacion = {"nro_operacion": ["nro_operacion", "operacion", "op", "n_operacion", "numero_operacion"]}
    return Cartera(
        codigo=codigo,
        nombre=nombre,
        tabla="dbo.tmp_BIT_carterizado",
        aliases={
            "rut": ALIAS_RUT,
            **(operacion if con_operacion else {}),
            "usuario": ["usuario", *ALIAS_EJECUTIVO],
            "cartera": ["cartera"],
            "periodo": ["periodo", "mes_carterizado", "mes_del_carterizado", "mes"],
        },
        plantilla=["RUT", *(["NRO_OPERACION"] if con_operacion else []), "USUARIO", "CARTERA"],
        transform="bit",
        col_periodo="periodo",
        col_ejecutivo="usuario",
        staging=[
            ("periodo", "CHAR(7) NOT NULL"),
            ("fecha_carga", "DATETIME2 NOT NULL"),
            ("rut", "NVARCHAR(20) NOT NULL"),
            ("nro_operacion", "NVARCHAR(50) NOT NULL"),
            ("usuario", "NVARCHAR(100) NOT NULL"),
            ("cartera", "NVARCHAR(100) NOT NULL"),
        ],
        destino=["periodo", "fecha_carga", "rut", "nro_operacion", "usuario", "CARTERA"],
        filtro=("CARTERA", valor),
    )


CARTERAS: dict[str, Cartera] = {
    c.codigo: c
    for c in [
        Cartera(
            codigo="gm",
            nombre="GM",
            tabla="dbo.tmp_carterizado_GM",
            aliases={
                "op": ALIAS_OP,
                "ejecutivo": ALIAS_EJECUTIVO,
                "mes_carterizado": ALIAS_MES,
            },
            plantilla=["OP", "EJECUTIVO"],
            transform="gm",
            col_periodo="mes_carterizado",
            col_ejecutivo="ejecutivo",
            staging=[
                ("op", "NVARCHAR(100) NOT NULL"),
                ("ejecutivo", "NVARCHAR(200) NULL"),
                # La productividad GM toma deuda y bucket de tmp_asig_GM: aqui no se piden y deuda se
                # guarda 0 (la columna no acepta NULL); bucket queda NULL.
                ("deuda", "DECIMAL(18,2) NOT NULL"),
                *_STG_TRAZA,
            ],
        ),
        _cartera_rut_ejecutivo("sth", "STH", "dbo.tmp_carterizado_STH"),
        _cartera_rut_ejecutivo("itau_castigo", "Itaú Castigo", "dbo.tmp_carterizado_ITAU_CASTIGO"),
        _cartera_rut_ejecutivo("itau_vencida", "Itaú Vencida", "dbo.tmp_carterizado_ITAU_VENCIDA"),
        _cartera_sct("sct", "SCT", "dbo.tmp_carterizado_SCT"),
        _cartera_sct("sc_mt_telefonia", "SC MT Telefonía", "dbo.tmp_carterizado_SC_MT_TELEFONIA"),
        _cartera_bit("bit_vigente", "BIT Vigente", "VIGENTE", con_operacion=True),
        _cartera_bit("bit_castigo", "BIT Castigo", "CASTIGO", con_operacion=False),
    ]
}


# ---------------------------------------------------------------- utilidades de texto y fechas


def _sin_acentos(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto) if not unicodedata.combining(c))


def _norm_header(valor) -> str:
    """'Mes del Carterizado' / 'MES_DEL_CARTERIZADO' / 'Nº Operación' -> 'mes_del_carterizado' / 'n_operacion'."""
    texto = _sin_acentos(str(valor if valor is not None else "")).strip().lower()
    return re.sub(r"[^a-z0-9]+", "_", texto).strip("_")


def _texto(valor) -> str:
    """Celda como texto, igual que pd.read_excel(dtype=str) + limpieza del ETL antiguo."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d %H:%M:%S")
    texto = str(valor).strip()
    return "" if texto in ("nan", "None") else texto


_FORMATOS_MES = [
    "%Y-%m",
    "%Y/%m",
    "%Y-%m-%d",
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%Y%m",
    # Los que antes resolvia pd.to_datetime(dayfirst=True).
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d",
    "%d-%m-%y",
    "%d/%m/%y",
    "%m-%Y",
    "%m/%Y",
]


def _parse_mes(valor) -> date | None:
    """Primer dia del mes, o None si no se reconoce."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date().replace(day=1)
    if isinstance(valor, date):
        return valor.replace(day=1)
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        if float(valor).is_integer() and 190001 <= int(valor) <= 299912:
            valor = str(int(valor))
        else:
            return None
    raw = str(valor).strip()
    if not raw:
        return None
    for fmt in _FORMATOS_MES:
        try:
            return datetime.strptime(raw, fmt).date().replace(day=1)
        except ValueError:
            continue
    return None


def _periodo_txt(valor) -> str:
    """'YYYY-MM' para DATE (mes_carterizado) o CHAR(7) (periodo)."""
    if isinstance(valor, (date, datetime)):
        return valor.strftime("%Y-%m")
    return str(valor or "").strip()[:7]


def _mes_humano(valor) -> str:
    texto = _periodo_txt(valor)
    try:
        anio, mes = texto.split("-")
        return f"{MESES_ES[int(mes) - 1]} {anio}"
    except (ValueError, IndexError):
        return texto


def _lista(nombres, maximo: int = 8) -> str:
    nombres = list(nombres)
    texto = ", ".join(nombres[:maximo])
    return texto + (f" y {len(nombres) - maximo} más" if len(nombres) > maximo else "")


# ---------------------------------------------------------------- cartera desde el nombre del archivo


def detectar_cartera(nombre_archivo: str) -> str | None:
    """Cartera segun el nombre del archivo (carterizado_sth.xlsx -> sth). None si no se reconoce."""
    base = re.sub(r"\.xlsx?$", "", _sin_acentos(str(nombre_archivo or "")).lower())
    texto = " " + re.sub(r"[^a-z0-9]+", " ", base).strip() + " "
    tokens = set(texto.split())
    if "telefonia" in tokens or "mt" in tokens:
        return "sc_mt_telefonia"
    if "itau" in tokens:
        if "castigo" in tokens:
            return "itau_castigo"
        if "vencida" in tokens:
            return "itau_vencida"
        return None
    if "bit" in tokens:
        if "castigo" in tokens:
            return "bit_castigo"
        if "vigente" in tokens:
            return "bit_vigente"
        return None
    if "sth" in tokens or "hipotecario" in tokens:
        return "sth"
    if "gm" in tokens or " general motors " in texto:
        return "gm"
    if "sct" in tokens or "tardia" in tokens:
        return "sct"
    return None


# ---------------------------------------------------------------- nomina: correccion de nombres


def _formas_nomina() -> dict[str, str]:
    """Forma escrita (MAYUSCULAS, espacios simples) -> nombre correcto. Misma fuente y regla que
    ETL/corregir_nombres.py: dbo.rrhh_colaboradores.nombre_panel, la primera forma es la correcta."""
    pares: dict[str, str] = {}
    rows = run_query(
        "SELECT nombre_panel FROM dbo.rrhh_colaboradores WHERE activo = 1 AND nombre_panel IS NOT NULL"
    )
    for r in rows:
        formas = [" ".join(f.split()) for f in str(r["nombre_panel"]).split(";")]
        formas = [f for f in formas if f]
        for forma in formas:
            pares[forma.upper()] = formas[0]
    return pares


def _corregir_nombre(nombre: str, formas: dict[str, str]) -> str:
    correcto = formas.get(" ".join(nombre.split()).upper())
    if not correcto:
        return nombre
    # Se respeta el estilo del archivo: si viene en mayusculas, el corregido tambien.
    return correcto.upper() if nombre == nombre.upper() else correcto


def _clave_nomina(nombre: str) -> str:
    return " ".join(_sin_acentos(str(nombre)).upper().split())


# ---------------------------------------------------------------- match de ejecutivos con los ya conocidos
#
# Los archivos a veces traen el nombre completo ("Maria Eliana Gomez Perez") y el sistema conoce otro
# ("Maria Gomez"). Cada nombre del archivo se busca, en este orden:
#   1. eleccion manual en el panel (y las equivalencias guardadas de cargas anteriores);
#   2. mismo nombre (sin acentos ni mayusculas) entre los ya cargados en la cartera: se usa su forma;
#   3. parecido: los nombres de uno estan todos dentro del otro (minimo 2 palabras), contra los ya
#      cargados en la cartera y la nomina. Solo se reemplaza si hay un unico candidato.

EQUIVALENCIAS = "dbo.carterizado_equivalencias"
_PARTICULAS = {"DE", "DEL", "LA", "LAS", "LOS", "Y"}

SQL_EQUIVALENCIAS = f"""
IF OBJECT_ID('{EQUIVALENCIAS}', 'U') IS NULL
BEGIN
    CREATE TABLE {EQUIVALENCIAS} (
        cartera     VARCHAR(30)    NOT NULL,
        forma       NVARCHAR(200)  NOT NULL,  -- nombre como viene en el archivo, normalizado (_clave_nomina)
        nombre      NVARCHAR(200)  NOT NULL,  -- nombre con que se carga
        creado_por  NVARCHAR(200)  NULL,
        fecha       DATETIME2(0)   NOT NULL CONSTRAINT DF_carterizado_equivalencias_fecha DEFAULT (SYSDATETIME()),
        CONSTRAINT PK_carterizado_equivalencias PRIMARY KEY (cartera, forma)
    );
END;
"""
_equivalencias_ok = False


def _ensure_equivalencias() -> None:
    global _equivalencias_ok
    if _equivalencias_ok:
        return
    with get_connection() as cn:
        cn.cursor().execute(SQL_EQUIVALENCIAS)
        cn.commit()
    _equivalencias_ok = True


def _equivalencias(cartera: str) -> dict[str, str]:
    # Solo lectura: la tabla se crea al guardar la primera eleccion (_guardar_equivalencias).
    rows = run_query(
        f"""
        IF OBJECT_ID('{EQUIVALENCIAS}', 'U') IS NOT NULL
            SELECT forma, nombre FROM {EQUIVALENCIAS} WHERE cartera = ?
        ELSE
            SELECT CAST(NULL AS NVARCHAR(200)) AS forma, CAST(NULL AS NVARCHAR(200)) AS nombre WHERE 1 = 0
        """,
        [cartera],
    )
    return {str(r["forma"]): str(r["nombre"]) for r in rows}


def _guardar_equivalencias(cartera: str, elegidas: dict[str, str], usuario: str) -> None:
    if not elegidas:
        return
    _ensure_equivalencias()
    with get_connection() as cn:
        cur = cn.cursor()
        for original, nombre in elegidas.items():
            forma = _clave_nomina(original)[:200]
            cur.execute(f"DELETE FROM {EQUIVALENCIAS} WHERE cartera = ? AND forma = ?", (cartera, forma))
            if nombre and _clave_nomina(nombre) != forma:
                cur.execute(
                    f"INSERT INTO {EQUIVALENCIAS} (cartera, forma, nombre, creado_por) VALUES (?, ?, ?, ?)",
                    (cartera, forma, nombre[:200], usuario[:200]),
                )
        cn.commit()


def _tokens(nombre: str) -> set[str]:
    return {t for t in _clave_nomina(nombre).split() if t not in _PARTICULAS}


def _parecido(a: set[str], b: set[str]) -> bool:
    menor, mayor = (a, b) if len(a) <= len(b) else (b, a)
    return len(menor) >= 2 and menor <= mayor


def _estilo(nombre: str, como: str) -> str:
    """Nombre de la nomina con el estilo del archivo (mayusculas si el archivo viene en mayusculas)."""
    return nombre.upper() if como == como.upper() else nombre


@dataclass
class Match:
    original: str
    nombre: str
    origen: str  # manual | guardada | tabla | nomina | parecido | ambiguo | sin_match
    candidatos: list[str]


def _resolver_ejecutivo(original: str, en_tabla: dict[str, str], nomina: dict[str, str]) -> Match:
    clave = _clave_nomina(original)
    if clave in en_tabla:
        return Match(original, en_tabla[clave], "tabla", [])
    tokens = _tokens(original)
    # Primero contra los ya cargados en la cartera: su forma es la que cruza en la productividad.
    candidatos = sorted({n for k, n in en_tabla.items() if _parecido(tokens, _tokens(k))})
    if len(candidatos) == 1:
        return Match(original, candidatos[0], "parecido", [])
    if len(candidatos) > 1:
        return Match(original, original, "ambiguo", candidatos)
    if clave in nomina:
        return Match(original, original, "nomina", [])
    candidatos = sorted({n for k, n in nomina.items() if _parecido(tokens, _tokens(k))})
    if len(candidatos) == 1:
        return Match(original, _estilo(candidatos[0], original), "parecido", [])
    if len(candidatos) > 1:
        return Match(original, original, "ambiguo", [_estilo(c, original) for c in candidatos])
    return Match(original, original, "sin_match", [])


# ---------------------------------------------------------------- lectura


def _leer_excel(cartera: Cartera, contenido: bytes, opcionales: set[str]) -> tuple[list[dict], set[str]]:
    """Filas de la primera hoja con las columnas canonicas (valores crudos) y su numero de fila, mas
    el conjunto de columnas canonicas que trae el archivo."""
    try:
        wb = load_workbook(BytesIO(contenido), read_only=True, data_only=True)
    except Exception as exc:
        raise ArchivoInvalido("No se pudo leer el archivo. Debe ser un Excel .xlsx") from exc
    try:
        ws = wb.worksheets[0]
        filas = ws.iter_rows(values_only=True)
        encabezado = next(filas, None)
        if encabezado is None:
            raise ArchivoInvalido("La primera hoja del archivo está vacía")
        posiciones: dict[str, int] = {}
        for i, valor in enumerate(encabezado):
            posiciones.setdefault(_norm_header(valor), i)

        indice: dict[str, int] = {}
        faltan: list[str] = []
        for canonica, aliases in cartera.aliases.items():
            encontrada = next((posiciones[a] for a in aliases if a in posiciones), None)
            if encontrada is not None:
                indice[canonica] = encontrada
            elif canonica not in opcionales:
                faltan.append(canonica)
        if faltan:
            nombres = dict(zip((k for k in cartera.aliases if k != cartera.col_periodo), cartera.plantilla))
            raise ArchivoInvalido(
                f"Faltan columnas en el Excel: {', '.join(nombres[c] for c in faltan)}. "
                f"Se esperan: {', '.join(cartera.plantilla)}"
            )

        salida = []
        for n, fila in enumerate(filas, start=2):
            if fila is None or all(v is None or str(v).strip() == "" for v in fila):
                continue  # filas totalmente vacias (bordes, formato): no son datos ni rechazos
            datos = {c: None for c in cartera.aliases}
            datos.update({c: (fila[i] if i < len(fila) else None) for c, i in indice.items()})
            datos["fila"] = n
            salida.append(datos)
        return salida, set(indice)
    finally:
        wb.close()


# ---------------------------------------------------------------- transformaciones (reglas del ETL antiguo)


@dataclass
class Resultado:
    validas: list[dict]
    rechazadas: list[dict]
    duplicadas: int
    leidas: int


def _rechazar(fila: dict, motivos: list[str], rechazadas: list[dict]) -> bool:
    if motivos:
        rechazadas.append({**fila, MOTIVO: "".join(motivos)})
        return True
    return False


def _dedupe(filas: list[dict], clave: Callable[[dict], tuple]) -> tuple[list[dict], int]:
    """drop_duplicates(keep='last'): conserva la ultima aparicion."""
    ultima = {clave(f): i for i, f in enumerate(filas)}
    quedan = [f for i, f in enumerate(filas) if ultima[clave(f)] == i]
    return quedan, len(filas) - len(quedan)


def _transform_gm(crudas: list[dict]) -> Resultado:
    validas, rechazadas = [], []
    for c in crudas:
        f = {
            "fila": c["fila"],
            "op": _texto(c["op"]),
            "ejecutivo": _texto(c["ejecutivo"]),
            "deuda": 0.0,
            "mes_carterizado": _parse_mes(c["mes_carterizado"]),
        }
        motivos = []
        if not f["op"]:
            motivos.append("op vacia;")
        if f["mes_carterizado"] is None:
            motivos.append("mes_carterizado invalido;")
        if not _rechazar(f, motivos, rechazadas):
            validas.append(f)
    validas, dup = _dedupe(validas, lambda f: (f["op"], f["mes_carterizado"]))
    return Resultado(validas, rechazadas, dup, len(crudas))


def _transform_rut_ejecutivo(crudas: list[dict]) -> Resultado:
    validas, rechazadas = [], []
    for c in crudas:
        f = {
            "fila": c["fila"],
            "rut": _texto(c["rut"]),
            "ejecutivo": _texto(c["ejecutivo"]),
            "mes_carterizado": _parse_mes(c["mes_carterizado"]),
        }
        motivos = []
        if not f["rut"]:
            motivos.append("rut vacio;")
        if not f["ejecutivo"]:
            motivos.append("ejecutivo vacio;")
        if f["mes_carterizado"] is None:
            motivos.append("mes_carterizado invalido;")
        if not _rechazar(f, motivos, rechazadas):
            validas.append(f)
    validas, dup = _dedupe(validas, lambda f: (f["rut"], f["ejecutivo"], f["mes_carterizado"]))
    return Resultado(validas, rechazadas, dup, len(crudas))


def _transform_sct(crudas: list[dict]) -> Resultado:
    validas, rechazadas = [], []
    for c in crudas:
        f = {
            "fila": c["fila"],
            "rut": _texto(c["rut"]),
            "op": _texto(c["op"]),
            "ejecutivo": _texto(c["ejecutivo"]),
            "mes_carterizado": _parse_mes(c["mes_carterizado"]),
        }
        motivos = []
        if not f["rut"]:
            motivos.append("rut vacio;")
        if not f["op"]:
            motivos.append("op vacia;")
        if not f["ejecutivo"]:
            motivos.append("ejecutivo vacio;")
        if f["mes_carterizado"] is None:
            motivos.append("mes_carterizado invalido;")
        if not _rechazar(f, motivos, rechazadas):
            validas.append(f)
    # El RUT puede repetirse (varias operaciones por cliente); lo que no se repite es la op en el mes.
    validas, dup = _dedupe(validas, lambda f: (f["op"], f["mes_carterizado"]))
    return Resultado(validas, rechazadas, dup, len(crudas))


def _transform_bit(crudas: list[dict]) -> Resultado:
    validas, rechazadas = [], []
    for c in crudas:
        mes = _parse_mes(c["periodo"])
        f = {
            "fila": c["fila"],
            "rut": _texto(c["rut"]),
            # BIT Castigo no lee la operacion: se guarda ''.
            "nro_operacion": _texto(c.get("nro_operacion")),
            "usuario": _texto(c["usuario"]),
            "cartera": _texto(c["cartera"]).upper(),
            "periodo": mes.strftime("%Y-%m") if mes else None,
        }
        motivos = []
        if not f["rut"]:
            motivos.append("rut vacio;")
        if not f["usuario"]:
            motivos.append("usuario vacio;")
        if not f["cartera"]:
            motivos.append("cartera vacia;")
        if f["periodo"] is None:
            motivos.append("periodo invalido;")
        if not _rechazar(f, motivos, rechazadas):
            validas.append(f)

    # Con operacion no se repite (periodo, operacion); sin operacion (CASTIGO) solo se descarta la misma
    # fila (periodo, rut, cartera). A diferencia de las otras carteras, estos duplicados van a rechazos.
    def clave(f: dict) -> tuple:
        if f["nro_operacion"]:
            return ("op", f["periodo"], f["nro_operacion"])
        return ("sin_op", f["periodo"], f["rut"], f["cartera"])

    ultima = {clave(f): i for i, f in enumerate(validas)}
    quedan = []
    for i, f in enumerate(validas):
        if ultima[clave(f)] == i:
            quedan.append(f)
        elif f["nro_operacion"]:
            rechazadas.append({**f, MOTIVO: "operacion duplicada en el periodo;"})
        else:
            rechazadas.append({**f, MOTIVO: "rut sin operacion duplicado en la misma cartera;"})
    return Resultado(quedan, rechazadas, 0, len(crudas))


TRANSFORMS: dict[str, Callable[[list[dict]], Resultado]] = {
    "gm": _transform_gm,
    "rut_ejecutivo": _transform_rut_ejecutivo,
    "sct": _transform_sct,
    "bit": _transform_bit,
}


# ---------------------------------------------------------------- proceso comun


@dataclass
class Proceso:
    cartera: Cartera
    res: Resultado
    mes_carga: date
    meses_archivo: list[str]  # meses de la columna del Excel ('YYYY-MM'), si la trae
    ejecutivos: list[dict]  # [{original, nombre, origen, candidatos, filas}], uno por nombre del archivo
    opciones: list[str]  # ejecutivos conocidos, para elegir a mano en el panel
    por_mes: dict  # periodo (date o 'YYYY-MM') -> filas validas
    otras: Counter = field(default_factory=Counter)  # filas de otra cartera de la misma tabla (BIT)


def _cartera(codigo: str) -> Cartera:
    cartera = CARTERAS.get(str(codigo or "").strip().lower())
    if cartera is None:
        raise ArchivoInvalido(f"Cartera no soportada: {codigo}")
    return cartera


def _mes_param(mes: str) -> date:
    texto = str(mes or "").strip()
    if not texto:
        raise ArchivoInvalido("Elige el mes de carga")
    try:
        return datetime.strptime(texto[:7], "%Y-%m").date()
    except ValueError as exc:
        raise ArchivoInvalido(f"Mes de carga inválido: {mes} (se espera YYYY-MM)") from exc


def _filtro_sql(cartera: Cartera) -> tuple[str, list]:
    """' AND CARTERA = ?' y su parametro para las carteras que comparten tabla; vacio para las demas."""
    if not cartera.filtro:
        return "", []
    return f" AND {cartera.filtro[0]} = ?", [cartera.filtro[1]]


def _periodo_col(cartera: Cartera, mes: date):
    """Valor del periodo como lo guarda la tabla: DATE o 'YYYY-MM' (BIT)."""
    return mes.strftime("%Y-%m") if cartera.col_periodo == "periodo" else mes


def _conocidos_tabla(cartera: Cartera, objetivo: date | None) -> dict[str, str]:
    """Ejecutivos (clave normalizada -> forma guardada) del mes que se carga, si ya existe, y del ultimo
    mes cargado antes. A igual clave gana la forma del mes mas reciente."""
    if objetivo is None:
        return {}
    p = _periodo_col(cartera, objetivo)
    anterior = _mes_anterior_cargado(cartera, p)
    periodos = [p] + ([anterior[0]] if anterior else [])
    filtro, params = _filtro_sql(cartera)
    # Dos consultas simples: con OR + subconsulta SQL Server elige un plan que recorre la tabla entera.
    rows = run_query(
        f"""
        SELECT DISTINCT {cartera.col_ejecutivo} AS nombre, {cartera.col_periodo} AS periodo
        FROM {cartera.tabla}
        WHERE {cartera.col_periodo} IN ({', '.join('?' for _ in periodos)}){filtro}
        ORDER BY periodo
        """,
        [*periodos, *params],
    )
    conocidos: dict[str, str] = {}
    for r in rows:
        nombre = str(r["nombre"] or "").strip()
        if nombre:
            conocidos[_clave_nomina(nombre)] = nombre
    return conocidos


def _procesar(
    codigo: str, nombre_archivo: str, contenido: bytes, mes: str = "", manual: dict[str, str] | None = None
) -> Proceso:
    cartera = _cartera(codigo)
    mes_carga = _mes_param(mes)
    if not str(nombre_archivo or "").lower().endswith(".xlsx"):
        raise ArchivoInvalido("El archivo debe ser un Excel .xlsx")
    if len(contenido) > MAX_BYTES:
        raise ArchivoInvalido(f"El archivo supera los {MAX_BYTES // (1024 * 1024)} MB")

    # El mes viene del panel: la columna del mes en el Excel no se pide.
    opcionales = {cartera.col_periodo}
    if cartera.filtro:
        opcionales.add(cartera.filtro[0].lower())
    crudas, presentes = _leer_excel(cartera, contenido, opcionales)
    if not crudas:
        raise ArchivoInvalido("El archivo no trae filas")

    # Cartera fija (BIT Vigente / Castigo): sin valor se asume la del panel; las de otra cartera no se cargan.
    otras: Counter = Counter()
    fuera: list[dict] = []
    if cartera.filtro:
        col, valor = cartera.filtro[0].lower(), cartera.filtro[1]
        propias = []
        for c in crudas:
            trae = _texto(c[col]).upper()
            if trae and trae != valor:
                otras[trae] += 1
                fuera.append({**c, MOTIVO: f"cartera {trae}: no es {valor};"})
            else:
                c[col] = valor
                propias.append(c)
        crudas = propias

    meses_archivo: list[str] = []
    if cartera.col_periodo in presentes:
        meses_archivo = sorted({_periodo_txt(m) for m in (_parse_mes(c[cartera.col_periodo]) for c in crudas) if m})
    # El mes elegido en el panel manda: todas las filas van a ese mes.
    for c in crudas:
        c[cartera.col_periodo] = mes_carga

    # Ejecutivos: cada nombre del archivo se lleva al ya conocido, antes de validar y deduplicar (la
    # clave de STH e Itau incluye al ejecutivo). Ver _resolver_ejecutivo.
    manual = manual or {}
    formas = _formas_nomina()
    nomina = {_clave_nomina(v): v for v in formas.values()}
    guardadas = _equivalencias(cartera.codigo)
    en_tabla = _conocidos_tabla(cartera, mes_carga)

    resueltos: dict[str, Match] = {}
    filas_por_nombre: Counter = Counter()
    for c in crudas:
        original = _texto(c[cartera.col_ejecutivo])
        if original and original not in resueltos:
            resueltos[original] = _resolver(original, manual, guardadas, formas, en_tabla, nomina)
        if original:
            filas_por_nombre[original] += 1
        c[cartera.col_ejecutivo] = resueltos[original].nombre if original else original

    res = TRANSFORMS[cartera.transform](crudas)
    if fuera:
        res.rechazadas.extend(fuera)
        res.leidas += len(fuera)
    por_mes: dict = {}
    for f in res.validas:
        por_mes[f[cartera.col_periodo]] = por_mes.get(f[cartera.col_periodo], 0) + 1
    ejecutivos = [
        {"original": m.original, "nombre": m.nombre, "origen": m.origen, "candidatos": m.candidatos, "filas": filas_por_nombre[o]}
        for o, m in sorted(resueltos.items(), key=lambda x: _clave_nomina(x[0]))
    ]
    opciones = sorted(set(en_tabla.values()) | set(nomina.values()), key=_clave_nomina)
    return Proceso(cartera, res, mes_carga, meses_archivo, ejecutivos, opciones, por_mes, otras)


def _resolver(
    original: str,
    manual: dict[str, str],
    guardadas: dict[str, str],
    formas: dict[str, str],
    en_tabla: dict[str, str],
    nomina: dict[str, str],
) -> Match:
    if original in manual:
        # "" = dejarlo como viene en el archivo.
        return Match(original, manual[original] or original, "manual", [])
    guardada = guardadas.get(_clave_nomina(original))
    if guardada:
        return Match(original, guardada, "guardada", [])
    # Formas mal escritas registradas en la nomina (misma regla que ETL/corregir_nombres.py).
    corregido = _corregir_nombre(original, formas)
    m = _resolver_ejecutivo(corregido, en_tabla, nomina)
    if corregido != original and m.origen in ("tabla", "nomina", "sin_match"):
        m.origen = "nomina"
    m.original = original
    return m


def _resumen(p: Proceso, nombre_archivo: str) -> dict:
    return {
        "cartera": p.cartera.codigo,
        "nombre": p.cartera.nombre,
        "tabla": p.cartera.tabla,
        "archivo": nombre_archivo,
        "mes_carga": _periodo_txt(p.mes_carga),
        "meses_archivo": p.meses_archivo,
        "leidas": p.res.leidas,
        "validas": len(p.res.validas),
        "rechazadas": len(p.res.rechazadas),
        "duplicadas": p.res.duplicadas,
        "ejecutivos": p.ejecutivos,
        "opciones_ejecutivo": p.opciones,
    }


def _jsonable(fila: dict) -> dict:
    return {k: (_periodo_txt(v) if isinstance(v, (date, datetime)) else v) for k, v in fila.items()}


# ---------------------------------------------------------------- avisos antes de confirmar


def _filas_por_mes(cartera: Cartera, periodos: list) -> dict[str, int]:
    if not periodos:
        return {}
    marcas = ", ".join("?" for _ in periodos)
    filtro, params = _filtro_sql(cartera)
    rows = run_query(
        f"""
        SELECT {cartera.col_periodo} AS periodo, COUNT(*) AS filas
        FROM {cartera.tabla}
        WHERE {cartera.col_periodo} IN ({marcas}){filtro}
        GROUP BY {cartera.col_periodo}
        """,
        [*periodos, *params],
    )
    return {_periodo_txt(r["periodo"]): int(r["filas"] or 0) for r in rows}


def _mes_anterior_cargado(cartera: Cartera, periodo) -> tuple[object, int] | None:
    filtro, params = _filtro_sql(cartera)
    rows = run_query(
        f"""
        SELECT TOP 1 {cartera.col_periodo} AS periodo, COUNT(*) AS filas
        FROM {cartera.tabla}
        WHERE {cartera.col_periodo} < ?{filtro}
        GROUP BY {cartera.col_periodo}
        ORDER BY {cartera.col_periodo} DESC
        """,
        [periodo, *params],
    )
    return (rows[0]["periodo"], int(rows[0]["filas"] or 0)) if rows else None


def _distintos(cartera: Cartera, columna: str, periodo) -> set[str]:
    filtro, params = _filtro_sql(cartera)
    rows = run_query(
        f"SELECT DISTINCT {columna} AS valor FROM {cartera.tabla} WHERE {cartera.col_periodo} = ?{filtro}",
        [periodo, *params],
    )
    return {str(r["valor"]).strip() for r in rows if r["valor"] is not None and str(r["valor"]).strip()}


def _avisos(p: Proceso, actuales: dict[str, int]) -> list[dict]:
    """[{nivel: 'warning' | 'info', texto}] para revisar antes de confirmar."""
    c = p.cartera
    avisos: list[dict] = []

    def aviso(nivel: str, texto: str) -> None:
        avisos.append({"nivel": nivel, "texto": texto})

    if p.meses_archivo and p.meses_archivo != [_periodo_txt(p.mes_carga)]:
        aviso(
            "info",
            f"El Excel trae una columna de mes que dice {_lista(_mes_humano(m) for m in p.meses_archivo)}; "
            f"no se usa: se carga en {_mes_humano(p.mes_carga)} (el mes elegido).",
        )
    if p.otras:
        detalle = ", ".join(f"{n:,} de {nombre}".replace(",", ".") for nombre, n in sorted(p.otras.items()))
        aviso(
            "warning",
            f"El archivo trae filas de otra cartera ({detalle}): aquí solo se carga {c.filtro[1]}. "
            "Súbelo también en la otra cartera si corresponde.",
        )
    if len(p.por_mes) > 1:
        aviso("info", f"El archivo trae {len(p.por_mes)} meses ({_lista(_mes_humano(m) for m in sorted(p.por_mes))}): se reemplazan todos.")
    cambiados = [e for e in p.ejecutivos if e["nombre"] != e["original"]]
    if cambiados:
        aviso("info", f"Se ajustan {len(cambiados)} nombres de ejecutivos a los ya conocidos (revisa la tabla de ejecutivos).")
    ambiguos = [e["original"] for e in p.ejecutivos if e["origen"] == "ambiguo"]
    if ambiguos:
        aviso("warning", f"Ejecutivos con más de un posible nombre: {_lista(ambiguos)}. Elige el correcto en la tabla de ejecutivos.")
    sin_match = [e["original"] for e in p.ejecutivos if e["origen"] == "sin_match"]
    if sin_match:
        aviso(
            "warning",
            f"Ejecutivos que no se encontraron entre los conocidos (cartera ni nómina): {_lista(sin_match)}. "
            "Si son personas que ya existen con otro nombre, elígelo en la tabla de ejecutivos.",
        )
    for periodo, filas in sorted(p.por_mes.items()):
        mes_txt = _mes_humano(periodo)
        hoy = actuales.get(_periodo_txt(periodo), 0)
        anterior = _mes_anterior_cargado(c, periodo)

        # Volumen: contra lo cargado hoy en ese mes (reemplazo) o, si es mes nuevo, contra el mes anterior.
        if hoy:
            referencia, ref_txt = hoy, f"las cargadas hoy en {mes_txt}"
        elif anterior:
            referencia, ref_txt = anterior[1], f"las de {_mes_humano(anterior[0])}"
        else:
            referencia = 0
        if referencia and filas < referencia * UMBRAL_MENOS:
            menos = round((1 - filas / referencia) * 100)
            aviso(
                "warning",
                f"{mes_txt}: trae {menos}% menos filas que {ref_txt} ({filas:,} contra {referencia:,}). "
                "Si es un archivo parcial, al cargar se pierden las demás filas del mes.".replace(",", "."),
            )
        elif referencia and filas > referencia * UMBRAL_MAS:
            mas = round((filas / referencia - 1) * 100)
            aviso("info", f"{mes_txt}: trae {mas}% más filas que {ref_txt} ({filas:,} contra {referencia:,}).".replace(",", "."))

        # Ejecutivos: contra el mes anterior cargado.
        if anterior:
            ant_txt = _mes_humano(anterior[0])
            del_archivo = {f[c.col_ejecutivo] for f in p.res.validas if f[c.col_periodo] == periodo and f[c.col_ejecutivo]}
            antes = _distintos(c, c.col_ejecutivo, anterior[0])
            antes_norm = {_clave_nomina(n) for n in antes}
            nuevos = sorted(n for n in del_archivo if _clave_nomina(n) not in antes_norm)
            if nuevos:
                aviso("info", f"{mes_txt}: ejecutivos nuevos respecto de {ant_txt}: {_lista(nuevos)}.")
            del_archivo_norm = {_clave_nomina(n) for n in del_archivo}
            salen = sorted(n for n in antes if _clave_nomina(n) not in del_archivo_norm)
            if salen:
                aviso("info", f"{mes_txt}: ya no vienen (estaban en {ant_txt}): {_lista(salen)}.")

    return avisos


# ---------------------------------------------------------------- operaciones del panel


def listar_carteras() -> list[dict]:
    return [
        {"codigo": c.codigo, "nombre": c.nombre, "tabla": c.tabla, "columnas": c.plantilla, "aviso": c.aviso}
        for c in CARTERAS.values()
    ]


def previsualizar(
    codigo: str, nombre_archivo: str, contenido: bytes, mes: str = "", manual: dict[str, str] | None = None
) -> dict:
    """Valida sin cargar. Sin cartera, se reconoce por el nombre del archivo; si no se puede, la
    respuesta trae cartera = None para que se elija en el panel."""
    codigo = codigo or detectar_cartera(nombre_archivo)
    if not codigo:
        return {
            "cartera": None,
            "archivo": nombre_archivo,
            "error": "No se reconoce la cartera por el nombre del archivo: elígela.",
        }
    p = _procesar(codigo, nombre_archivo, contenido, mes, manual)
    resumen = _resumen(p, nombre_archivo)
    actuales = _filas_por_mes(p.cartera, sorted(p.por_mes))
    resumen["meses"] = [
        {"periodo": _periodo_txt(per), "filas_archivo": n, "filas_actuales": actuales.get(_periodo_txt(per), 0)}
        for per, n in sorted(p.por_mes.items())
    ]
    resumen["avisos"] = _avisos(p, actuales)
    resumen["columnas_rechazos"] = [*p.cartera.aliases.keys(), MOTIVO]
    resumen["muestra_rechazos"] = [_jsonable(f) for f in p.res.rechazadas[:MUESTRA_RECHAZOS]]
    return resumen


def _fila_insert(cartera: Cartera, f: dict, fecha_carga: datetime, archivo: str, lote_id: str) -> tuple:
    extra = {"fecha_carga": fecha_carga, "archivo_origen": archivo, "lote_id": lote_id}
    recortes = cartera.recortes or {}
    valores = []
    for columna, _tipo in cartera.staging:
        valor = f[columna] if columna in f else extra[columna]
        if columna in recortes and isinstance(valor, str):
            valor = valor[: recortes[columna]]
        valores.append(valor)
    return tuple(valores)


def cargar(
    codigo: str,
    nombre_archivo: str,
    contenido: bytes,
    usuario: str,
    mes: str = "",
    manual: dict[str, str] | None = None,
) -> dict:
    """Reemplaza en la tabla de la cartera los meses que trae el archivo (o el mes elegido). Las
    elecciones manuales de ejecutivo quedan guardadas para las proximas cargas de la cartera."""
    p = _procesar(codigo, nombre_archivo, contenido, mes, manual)
    cartera, res = p.cartera, p.res
    resumen = _resumen(p, nombre_archivo)
    lote_id = str(uuid.uuid4())
    eliminadas = insertadas = 0

    if res.validas:
        fecha_carga = datetime.now().replace(microsecond=0)
        filas = [_fila_insert(cartera, f, fecha_carga, nombre_archivo, lote_id) for f in res.validas]
        columnas = [col for col, _ in cartera.staging]
        destino = cartera.destino or columnas
        stg = f"#stg_{cartera.codigo}"
        with get_connection() as cn:
            cur = cn.cursor()
            cur.fast_executemany = True
            cur.execute(f"CREATE TABLE {stg} ({', '.join(f'{col} {tipo}' for col, tipo in cartera.staging)});")
            cur.executemany(
                f"INSERT INTO {stg} ({', '.join(columnas)}) VALUES ({', '.join('?' for _ in columnas)})",
                filas,
            )
            # El periodo ya cargado se reemplaza completo (en BIT, solo su cartera), en la misma transaccion.
            filtro, params = _filtro_sql(cartera)
            cur.execute(
                f"DELETE FROM {cartera.tabla} "
                f"WHERE {cartera.col_periodo} IN (SELECT DISTINCT {cartera.col_periodo} FROM {stg}){filtro};",
                *params,
            )
            eliminadas = int(cur.rowcount or 0)
            cur.execute(
                f"INSERT INTO {cartera.tabla} ({', '.join(destino)}) SELECT {', '.join(columnas)} FROM {stg};"
            )
            insertadas = int(cur.rowcount or 0)
            cn.commit()
        cache.clear()
        _guardar_equivalencias(cartera.codigo, manual or {}, usuario)

    logger.info(
        "Carterizado %s cargado por %s: archivo=%s mes=%s lote=%s leidas=%s validas=%s rechazadas=%s "
        "duplicadas=%s nombres_ajustados=%s eliminadas=%s insertadas=%s",
        cartera.codigo, usuario, nombre_archivo, resumen["mes_carga"], lote_id, res.leidas,
        len(res.validas), len(res.rechazadas), res.duplicadas,
        sum(1 for e in p.ejecutivos if e["nombre"] != e["original"]), eliminadas, insertadas,
    )
    resumen.update(
        {
            "lote_id": lote_id,
            "eliminadas": eliminadas,
            "insertadas": insertadas,
            "meses": [{"periodo": _periodo_txt(per), "filas_archivo": n} for per, n in sorted(p.por_mes.items())],
        }
    )
    return resumen


def _xlsx(encabezados: list[str], filas: list[list]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.append(encabezados)
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for fila in filas:
        ws.append(fila)
    for i, encabezado in enumerate(encabezados, start=1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(encabezado) + 4)
    salida = BytesIO()
    wb.save(salida)
    return salida.getvalue()


def rechazos_excel(
    codigo: str, nombre_archivo: str, contenido: bytes, mes: str = "", manual: dict[str, str] | None = None
) -> tuple[str, bytes]:
    p = _procesar(codigo, nombre_archivo, contenido, mes, manual)
    columnas = ["fila", *p.cartera.aliases.keys(), MOTIVO]
    filas = [[_jsonable(f).get(col) for col in columnas] for f in p.res.rechazadas]
    return f"rechazos_{p.cartera.codigo}.xlsx", _xlsx(columnas, filas)


def plantilla(codigo: str) -> tuple[str, bytes]:
    cartera = _cartera(codigo)
    return f"plantilla_carterizado_{cartera.codigo}.xlsx", _xlsx(cartera.plantilla, [])


def resumen_carteras() -> list[dict]:
    """Ultimos meses cargados de cada cartera."""
    salida = []
    info = {x["codigo"]: x for x in listar_carteras()}
    for c in CARTERAS.values():
        filtro, params = _filtro_sql(c)
        rows = run_query(
            f"""
            SELECT TOP ({MESES_RESUMEN})
                {c.col_periodo} AS periodo, COUNT(*) AS filas, MAX(fecha_carga) AS ultima_carga
            FROM {c.tabla}
            WHERE 1 = 1{filtro}
            GROUP BY {c.col_periodo}
            ORDER BY {c.col_periodo} DESC
            """,
            params,
        )
        salida.append(
            {
                **info[c.codigo],
                "meses": [
                    {
                        "periodo": _periodo_txt(r["periodo"]),
                        "filas": int(r["filas"] or 0),
                        "ultima_carga": r["ultima_carga"].isoformat(timespec="minutes") if r.get("ultima_carga") else "",
                    }
                    for r in rows
                ],
            }
        )
    return salida

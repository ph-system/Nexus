"""Carga de los carterizados: Excel de asignacion de clientes u operaciones a ejecutivos por mes.

Panel Carterizados > Carga de carterizados. Reemplaza al proyecto aparte `carterizados`
(CLI `python -m src.main --etl X --file Y`) con sus mismas reglas de validacion:

- Se lee la primera hoja. Los encabezados se comparan sin acentos, en minusculas y con simbolos -> '_',
  y se aceptan variantes (ALIAS_*).
- Cada cartera valida sus columnas obligatorias (las filas que fallan van a rechazos con su motivo)
  y descarta duplicados por su clave de negocio, conservando la ultima fila.
- Modo "reemplazar" (por defecto): la carga REEMPLAZA el mes completo (DELETE + INSERT en una transaccion)
  y no toca los demas meses: el Excel de un mes debe venir completo.
- Modo "agregar": suma las filas al mes ya cargado sin borrar las demas. Un cliente que ya estaba en el mes
  (misma clave: RUT u operacion segun la cartera, ver Cartera.clave) se reemplaza por la fila nueva, asi un
  cliente no queda con dos ejecutivos.
- Ademas del Excel se acepta texto copiado de Excel y pegado en el panel (columnas separadas por tabulador;
  con o sin fila de encabezados: sin ella, las columnas van en el orden de la plantilla).

Agregados del panel:
- El mes lo elige el panel (obligatorio): todas las filas van a ese mes. El Excel no trae columna de mes;
  si la trae (archivo antiguo) se ignora, y solo se informa si dice otro mes.
- La cartera se reconoce por el nombre del archivo (`detectar_cartera`).
- Nombres de ejecutivos corregidos segun la nomina antes de cargar (misma regla que
  ETL/corregir_nombres.py) y avisos antes de confirmar (carga parcial, ejecutivos nuevos).
- BIT se carga por separado: BIT Vigente y BIT Castigo comparten dbo.tmp_BIT_carterizado y cada una
  reemplaza solo sus filas (CARTERA = VIGENTE / CASTIGO, que la fija el panel) del mes.

Flujo sin estado: `previsualizar` valida y muestra que meses se reemplazan; al confirmar el navegador
reenvia el mismo archivo a `cargar`.
"""
from __future__ import annotations

import logging
import os
import re
import unicodedata
import uuid
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO
from typing import Callable

import msoffcrypto
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import cache
from database import get_connection, load_env_files, run_query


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
ALIAS_EJECUTIVO = [
    "ejecutivo", "ejecutiva", "carterizado", "usuario", "usuaria", "ejecutivo_asignado", "nombre_ejecutivo"
]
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
    # Columna que identifica al cliente en el mes (modo agregar): la fila nueva reemplaza a la que ya estaba.
    clave: str = "rut"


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
        clave="op",
        col_periodo="mes_carterizado",
        col_ejecutivo="ejecutivo",
        staging=_STG_SCT,
        recortes=_RECORTE_SCT,
    )


def _cartera_bit(codigo: str, nombre: str, valor: str, clave: str) -> Cartera:
    """BIT Vigente / Castigo: misma tabla, CARTERA la fija el panel (el Excel no la trae). Cada una pide
    solo la columna con que cruza su productividad: Vigente la operacion (rut queda NULL) y Castigo el
    RUT (nro_operacion queda '')."""
    claves = {
        "rut": (ALIAS_RUT, "RUT"),
        "nro_operacion": (["nro_operacion", "operacion", "op", "n_operacion", "numero_operacion"], "NRO_OPERACION"),
    }
    return Cartera(
        codigo=codigo,
        nombre=nombre,
        tabla="dbo.tmp_BIT_carterizado",
        aliases={
            clave: claves[clave][0],
            "usuario": ALIAS_EJECUTIVO,
            "periodo": ["periodo", "mes_carterizado", "mes_del_carterizado", "mes"],
        },
        plantilla=[claves[clave][1], "USUARIO"],
        transform="bit",
        clave=clave,
        col_periodo="periodo",
        col_ejecutivo="usuario",
        staging=[
            ("periodo", "CHAR(7) NOT NULL"),
            ("fecha_carga", "DATETIME2 NOT NULL"),
            ("rut", "NVARCHAR(20) NULL"),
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
                "op": [*ALIAS_OP, "agreement_number", "fld_agreement_number"],
                "ejecutivo": ALIAS_EJECUTIVO,
                "mes_carterizado": ALIAS_MES,
            },
            plantilla=["OP", "EJECUTIVO"],
            transform="gm",
            clave="op",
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
        _cartera_bit("bit_vigente", "BIT Vigente", "VIGENTE", clave="nro_operacion"),
        _cartera_bit("bit_castigo", "BIT Castigo", "CASTIGO", clave="rut"),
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


def _motivo_rut(rut: str | None) -> str | None:
    """Motivo de rechazo del RUT, o None si es valido: solo digitos, sin puntos, guion ni DV (asi cruza con las
    productividades; ej. 'x|' se rechaza)."""
    if not rut:
        return "rut vacio;"
    if not rut.isdigit():
        return "rut no numerico (solo digitos, sin puntos ni DV);"
    return None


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


def _miles(n: int) -> str:
    return f"{n:,}".replace(",", ".")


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
#   Un solo nombre ("VERONICA") se busca solo entre los de la cartera (mes que se carga y el anterior):
#   si uno solo lo lleva ("Veronica Díaz"), se usa ese.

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
    tokens = _tokens(original)
    # Un solo nombre ("VERONICA"): se busca solo entre los de la cartera (mes que se carga y el anterior),
    # no en la nomina (hay demasiadas personas con el mismo nombre). Gana sobre un "VERONICA" ya cargado.
    if len(tokens) == 1:
        candidatos = sorted({n for k, n in en_tabla.items() if len(_tokens(k)) > 1 and tokens <= _tokens(k)})
        if len(candidatos) == 1:
            return Match(original, candidatos[0], "parecido", [])
        if len(candidatos) > 1:
            return Match(original, original, "ambiguo", candidatos)
    if clave in en_tabla:
        return Match(original, en_tabla[clave], "tabla", [])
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


# Excel protegidos con clave que se pueden abrir: cartera -> variable del .env con la clave. El carterizado de
# Itau Castigo llega cifrado (clave fija del banco).
CLAVES_EXCEL = {"itau_castigo": "CLAVE_EXCEL_ITAU_CASTIGO"}
FIRMA_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # contenedor de Office: Excel cifrado o .xls antiguo


def _descifrar(cartera: Cartera, contenido: bytes) -> bytes:
    """El .xlsx tal cual, o descifrado con la clave de la cartera si viene protegido."""
    if not contenido.startswith(FIRMA_OLE):
        return contenido
    try:
        archivo = msoffcrypto.OfficeFile(BytesIO(contenido))
        cifrado = archivo.is_encrypted()
    except Exception:
        cifrado = False
    if not cifrado:
        raise ArchivoInvalido("El archivo es un Excel antiguo (.xls): ábralo en Excel y guárdelo como .xlsx")
    variable = CLAVES_EXCEL.get(cartera.codigo)
    load_env_files()
    clave = os.getenv(variable) if variable else None
    if not clave:
        raise ArchivoInvalido(
            "El archivo está protegido con clave o etiqueta de confidencialidad: quite la protección en Excel "
            "y vuelva a subirlo"
        )
    salida = BytesIO()
    try:
        archivo.load_key(password=clave)
        archivo.decrypt(salida)
    except Exception as exc:
        raise ArchivoInvalido(
            f"El archivo está protegido y no se pudo abrir con la clave de {cartera.nombre}: quite la protección "
            "en Excel y vuelva a subirlo"
        ) from exc
    return salida.getvalue()


def _leer_excel(cartera: Cartera, contenido: bytes, opcionales: set[str]) -> tuple[list[dict], set[str]]:
    """Filas de la primera hoja con las columnas canonicas (valores crudos) y su numero de fila, mas
    el conjunto de columnas canonicas que trae el archivo. Si viene cifrado, se descifra (_descifrar)."""
    contenido = _descifrar(cartera, contenido)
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


# Texto copiado de Excel y pegado en el panel: el navegador lo envia como archivo con esta extension.
EXT_TEXTO = (".tsv", ".txt")


def _leer_texto(cartera: Cartera, contenido: bytes, opcionales: set[str]) -> tuple[list[dict], set[str]]:
    """Igual que _leer_excel, para texto pegado desde Excel (columnas separadas por tabulador). Si la primera
    linea trae encabezados conocidos se usan; si no, las columnas van en el orden de la plantilla."""
    try:
        texto = contenido.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = contenido.decode("cp1252", errors="replace")
    lineas = [ln.split("\t") for ln in texto.splitlines()]
    while lineas and all(not v.strip() for v in lineas[-1]):
        lineas.pop()
    if not lineas:
        raise ArchivoInvalido("No se pegó ningún dato")

    columnas = [c for c in cartera.aliases if c != cartera.col_periodo]
    posiciones: dict[str, int] = {}
    for i, valor in enumerate(lineas[0]):
        posiciones.setdefault(_norm_header(valor), i)
    indice = {
        c: next(posiciones[a] for a in cartera.aliases[c] if a in posiciones)
        for c in cartera.aliases
        if any(a in posiciones for a in cartera.aliases[c])
    }
    if any(c in indice for c in columnas):
        inicio = 1
        faltan = [c for c in cartera.aliases if c not in indice and c not in opcionales]
        if faltan:
            nombres = dict(zip(columnas, cartera.plantilla))
            raise ArchivoInvalido(
                f"Faltan columnas en lo pegado: {', '.join(nombres[c] for c in faltan)}. "
                f"Se esperan: {', '.join(cartera.plantilla)}"
            )
    else:
        # Sin encabezados: en el orden de la plantilla.
        inicio = 0
        indice = {c: i for i, c in enumerate(columnas)}
        if max(len(ln) for ln in lineas) < len(columnas):
            raise ArchivoInvalido(
                f"Lo pegado trae menos columnas que las esperadas: {', '.join(cartera.plantilla)} "
                "(cópialas desde Excel en ese orden, o incluye la fila de encabezados)"
            )

    salida = []
    for n, fila in enumerate(lineas[inicio:], start=inicio + 1):
        if all(not v.strip() for v in fila):
            continue
        datos = {c: None for c in cartera.aliases}
        datos.update({c: (fila[i].strip() if i < len(fila) else None) for c, i in indice.items()})
        datos["fila"] = n
        salida.append(datos)
    return salida, set(indice)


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
        if motivo := _motivo_rut(f["rut"]):
            motivos.append(motivo)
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
        if motivo := _motivo_rut(f["rut"]):
            motivos.append(motivo)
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
        # Vigente trae solo la operacion y Castigo solo el RUT (ver _cartera_bit).
        f = {
            "fila": c["fila"],
            "rut": _texto(c["rut"]) or None if "rut" in c else None,
            "nro_operacion": _texto(c["nro_operacion"]) if "nro_operacion" in c else "",
            "usuario": _texto(c["usuario"]),
            "cartera": c["cartera"],
            "periodo": mes.strftime("%Y-%m") if mes else None,
        }
        motivos = []
        if "rut" in c and (motivo := _motivo_rut(f["rut"])):
            motivos.append(motivo)
        if "nro_operacion" in c and not f["nro_operacion"]:
            motivos.append("operacion vacia;")
        if not f["usuario"]:
            motivos.append("usuario vacio;")
        if f["periodo"] is None:
            motivos.append("periodo invalido;")
        if not _rechazar(f, motivos, rechazadas):
            validas.append(f)

    # Vigente: no se repite (periodo, operacion); Castigo: no se repite (periodo, rut). A diferencia de
    # las otras carteras, estos duplicados van a rechazos.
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
    modo: str  # reemplazar | agregar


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


MODOS = ("reemplazar", "agregar")


def _modo_param(modo: str) -> str:
    modo = str(modo or "reemplazar").strip().lower()
    if modo not in MODOS:
        raise ArchivoInvalido(f"Modo de carga inválido: {modo}")
    return modo


def _procesar(
    codigo: str,
    nombre_archivo: str,
    contenido: bytes,
    mes: str = "",
    manual: dict[str, str] | None = None,
    modo: str = "reemplazar",
) -> Proceso:
    cartera = _cartera(codigo)
    mes_carga = _mes_param(mes)
    modo = _modo_param(modo)
    nombre = str(nombre_archivo or "").lower()
    es_texto = nombre.endswith(EXT_TEXTO)
    if not (es_texto or nombre.endswith(".xlsx")):
        raise ArchivoInvalido("El archivo debe ser un Excel .xlsx")
    if len(contenido) > MAX_BYTES:
        raise ArchivoInvalido(f"El archivo supera los {MAX_BYTES // (1024 * 1024)} MB")

    # El mes viene del panel: la columna del mes en el Excel no se pide.
    opcionales = {cartera.col_periodo}
    leer = _leer_texto if es_texto else _leer_excel
    crudas, presentes = leer(cartera, contenido, opcionales)
    if not crudas:
        raise ArchivoInvalido("No se pegaron filas de datos" if es_texto else "El archivo no trae filas")

    # BIT Vigente / Castigo: la cartera la fija el panel (el Excel no trae columna CARTERA).
    if cartera.filtro:
        for c in crudas:
            c[cartera.filtro[0].lower()] = cartera.filtro[1]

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
    por_mes: dict = {}
    for f in res.validas:
        por_mes[f[cartera.col_periodo]] = por_mes.get(f[cartera.col_periodo], 0) + 1
    ejecutivos = [
        {"original": m.original, "nombre": m.nombre, "origen": m.origen, "candidatos": m.candidatos, "filas": filas_por_nombre[o]}
        for o, m in sorted(resueltos.items(), key=lambda x: _clave_nomina(x[0]))
    ]
    opciones = sorted(set(en_tabla.values()) | set(nomina.values()), key=_clave_nomina)
    return Proceso(cartera, res, mes_carga, meses_archivo, ejecutivos, opciones, por_mes, modo)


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
        "modo": p.modo,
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


def _ya_cargados(p: Proceso) -> dict:
    """Modo agregar: de las filas nuevas, cuantas ya estaban en el mes (misma clave) y cuantas de esas
    cambian de ejecutivo, con ejemplos."""
    c = p.cartera
    claves = {}
    for f in p.res.validas:
        claves[str(f[c.clave])] = f[c.col_ejecutivo]
    if not claves:
        return {"ya_estaban": 0, "cambian": 0, "ejemplos": []}
    filtro, params = _filtro_sql(c)
    periodo = _periodo_col(c, p.mes_carga)
    actuales: dict[str, set[str]] = {}
    lista = list(claves)
    for i in range(0, len(lista), 1000):
        parte = lista[i : i + 1000]
        rows = run_query(
            f"""
            SELECT {c.clave} AS clave, {c.col_ejecutivo} AS ejecutivo
            FROM {c.tabla}
            WHERE {c.col_periodo} = ?{filtro} AND {c.clave} IN ({', '.join('?' for _ in parte)})
            """,
            [periodo, *params, *parte],
        )
        for r in rows:
            actuales.setdefault(str(r["clave"]), set()).add(str(r["ejecutivo"] or "").strip())
    cambian = [
        f"{k} ({', '.join(sorted(antes))} → {claves[k]})"
        for k, antes in sorted(actuales.items())
        if {_clave_nomina(a) for a in antes} != {_clave_nomina(claves[k])}
    ]
    return {"ya_estaban": len(actuales), "cambian": len(cambian), "ejemplos": cambian[:5]}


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
    if p.modo == "agregar":
        mes_txt = _mes_humano(p.mes_carga)
        hoy = actuales.get(_periodo_txt(p.mes_carga), 0)
        ya = _ya_cargados(p)
        nuevas = len(p.res.validas) - ya["ya_estaban"]
        texto = f"Modo agregar: {_miles(nuevas)} {'fila nueva' if nuevas == 1 else 'filas nuevas'} en {mes_txt}"
        texto += f" (hoy tiene {_miles(hoy)}); el resto del mes no se toca." if hoy else " (hoy el mes está vacío)."
        aviso("info", texto)
        if ya["ya_estaban"]:
            igual = ya["ya_estaban"] - ya["cambian"]
            if ya["cambian"]:
                aviso(
                    "warning",
                    f"{_miles(ya['cambian'])} {'ya estaba' if ya['cambian'] == 1 else 'ya estaban'} en {mes_txt} con otro ejecutivo y "
                    f"{'pasa' if ya['cambian'] == 1 else 'pasan'} al nuevo: "
                    f"{_lista(ya['ejemplos'], 5)}" + (" …" if ya["cambian"] > len(ya["ejemplos"]) else "") + ".",
                )
            if igual:
                aviso("info", f"{_miles(igual)} {'ya estaba' if igual == 1 else 'ya estaban'} en {mes_txt} con el mismo ejecutivo (sin cambio).")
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
        # En modo agregar no aplica (se esperan pocas filas).
        if p.modo == "agregar":
            referencia = 0
        elif hoy:
            referencia, ref_txt = hoy, f"las cargadas hoy en {mes_txt}"
        elif anterior:
            referencia, ref_txt = anterior[1], f"las de {_mes_humano(anterior[0])}"
        else:
            referencia = 0
        if referencia and filas < referencia * UMBRAL_MENOS:
            menos = round((1 - filas / referencia) * 100)
            aviso(
                "warning",
                f"{mes_txt}: trae {menos}% menos filas que {ref_txt} ({_miles(filas)} contra {_miles(referencia)}). "
                "Si es un archivo parcial, al cargar se pierden las demás filas del mes.",
            )
        elif referencia and filas > referencia * UMBRAL_MAS:
            mas = round((filas / referencia - 1) * 100)
            aviso("info", f"{mes_txt}: trae {mas}% más filas que {ref_txt} ({_miles(filas)} contra {_miles(referencia)}).")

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
            if salen and p.modo == "reemplazar":
                aviso("info", f"{mes_txt}: ya no vienen (estaban en {ant_txt}): {_lista(salen)}.")

    return avisos


# ---------------------------------------------------------------- operaciones del panel


def listar_carteras() -> list[dict]:
    return [
        {"codigo": c.codigo, "nombre": c.nombre, "tabla": c.tabla, "columnas": c.plantilla, "aviso": c.aviso}
        for c in CARTERAS.values()
    ]


def previsualizar(
    codigo: str,
    nombre_archivo: str,
    contenido: bytes,
    mes: str = "",
    manual: dict[str, str] | None = None,
    modo: str = "reemplazar",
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
    p = _procesar(codigo, nombre_archivo, contenido, mes, manual, modo)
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
    modo: str = "reemplazar",
) -> dict:
    """Reemplaza en la tabla de la cartera el mes elegido (modo reemplazar) o le suma las filas (modo
    agregar: solo se borran las filas de los clientes que vienen). Las elecciones manuales de ejecutivo
    quedan guardadas para las proximas cargas de la cartera."""
    p = _procesar(codigo, nombre_archivo, contenido, mes, manual, modo)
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
            # Reemplazar: el periodo ya cargado se borra completo (en BIT, solo su cartera). Agregar: solo las
            # filas de los clientes que vienen. En la misma transaccion que el INSERT.
            filtro, params = _filtro_sql(cartera)
            por_cliente = (
                f" AND {cartera.clave} IN (SELECT {cartera.clave} FROM {stg})" if p.modo == "agregar" else ""
            )
            cur.execute(
                f"DELETE FROM {cartera.tabla} "
                f"WHERE {cartera.col_periodo} IN (SELECT DISTINCT {cartera.col_periodo} FROM {stg}){filtro}"
                f"{por_cliente};",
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
        "Carterizado %s cargado por %s: archivo=%s mes=%s modo=%s lote=%s leidas=%s validas=%s rechazadas=%s "
        "duplicadas=%s nombres_ajustados=%s eliminadas=%s insertadas=%s",
        cartera.codigo, usuario, nombre_archivo, resumen["mes_carga"], p.modo, lote_id, res.leidas,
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

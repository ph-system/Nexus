"""Asignacion Tanner (judicial: vigente y castigo) -> dbo.tmp_tanner_asignacion, acumulada por mes.

El archivo es 'Asignacion_Tanner_YYYY-MM-DD*.xlsx' (hoja Export, encabezados en la fila 1): una fila por credito,
con TIPO_CARTERA = VIGENTE o CASTIGO.

La tabla se creo a mano en 2026-09 (asignacion de septiembre) y se mantiene su forma: columnas de texto, las fechas
en DATETIME2, y dos nombres distintos al Excel: ID_CREDITO -> NRO_OPERACION y RAZON_SOCIAL -> NOMBRE. Este script
le agrega PERIODO (YYYYMM) y source_file; una columna nueva del Excel se agrega como texto.

Periodo = mes de la fecha del nombre del archivo (o el YYYYMM del argumento). No se usa FECHA_ASIGNACION: es la fecha
en que entro cada credito y el archivo trae varias, incluso de meses anteriores (el de 2026-12-01 trae 02-11, 04-11 y
11-11). Se reemplaza el periodo completo: queda solo la ultima asignacion del mes.

Uso:
  python ETL/etl_asignacion_tanner.py                       # el Asignacion_Tanner_*.xlsx mas reciente de Descargas
  python ETL/etl_asignacion_tanner.py "ruta\\archivo.xlsx"   # un archivo
  python ETL/etl_asignacion_tanner.py "ruta\\archivo.xlsx" 202612
"""

import os
import re
import sys
from io import BytesIO
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

sys.path.insert(0, str(Path(__file__).resolve().parent))
from etl_asignacion_forum import connect, sql_ident  # noqa: E402
from etl_asignacion_veritus import clean_date, clean_text, normalize_excel_col  # noqa: E402


ROOT_DIR = Path(__file__).resolve().parents[1]
load_dotenv(ROOT_DIR / ".env")
load_dotenv(ROOT_DIR / "ETL" / ".env")

# Carpeta y patron del Excel: se pueden definir en .env; por defecto la carpeta Descargas del usuario.
ASIGNACION_FOLDER = (os.getenv("ASIGNACION_TANNER_FOLDER") or "").strip() or str(Path.home() / "Downloads")
ASIGNACION_PATTERN = (os.getenv("ASIGNACION_TANNER_PATTERN") or "").strip() or "Asignacion_Tanner_*.xlsx"
SHEET_NAME = "Export"

TABLE = "dbo.tmp_tanner_asignacion"
BATCH_SIZE = 5000

RENOMBRES = {"ID_CREDITO": "NRO_OPERACION", "RAZON_SOCIAL": "NOMBRE"}  # Excel -> tabla
DATE_COLUMNS = {"FECHA_ASIGNACION", "FECHA_PROX_VCTO", "FECHA_FIRMA_PAGARE", "SUSP_FECHA"}
REQUIRED = ("NRO_OPERACION", "RUT", "DV", "TIPO_CARTERA", "GESTOR", "FECHA_ASIGNACION")


def sql_type_for(column: str) -> str:
    return "DATETIME2 NULL" if column in DATE_COLUMNS else "NVARCHAR(1000) NULL"


def resolve_excel(argv: list[str]) -> Path:
    if len(argv) > 1 and not re.fullmatch(r"\d{6}", argv[1].strip()):
        return Path(argv[1].strip().strip('"').lstrip("& ").strip("'"))
    files = [p for p in Path(ASIGNACION_FOLDER).glob(ASIGNACION_PATTERN) if not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError(f"No hay archivos {ASIGNACION_PATTERN} en {ASIGNACION_FOLDER}")
    return max(files, key=lambda p: p.stat().st_mtime)


def read_excel(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"No existe el Excel en: {path}")
    df = pd.read_excel(BytesIO(path.read_bytes()), sheet_name=SHEET_NAME, dtype=object, engine="openpyxl")
    df.columns = [RENOMBRES.get(c, c) for c in (normalize_excel_col(c) for c in df.columns)]
    df = df.loc[:, [bool(c) and not c.startswith("UNNAMED") for c in df.columns]]
    duplicated = df.columns[df.columns.duplicated()].tolist()
    if duplicated:
        raise RuntimeError(f"Columnas duplicadas en el Excel: {duplicated}")
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise RuntimeError(f"La hoja '{SHEET_NAME}' no tiene las columnas: {missing}")
    df = df.dropna(how="all")
    ids = df["NRO_OPERACION"].map(clean_text)
    if ids.isna().any():
        raise RuntimeError(f"{int(ids.isna().sum())} filas sin ID_CREDITO")
    repetidos = sorted(ids[ids.duplicated()].unique())
    if repetidos:
        raise RuntimeError(f"ID_CREDITO repetidos en el Excel: {repetidos[:10]}")
    return df


def resolve_periodo(argv: list[str], path: Path) -> str:
    explicito = next((a.strip() for a in argv[1:] if re.fullmatch(r"\d{6}", a.strip())), None)
    if explicito:
        periodo = explicito
    else:
        match = re.search(r"(\d{4})-(\d{2})-\d{2}", path.name)
        if not match:
            raise RuntimeError("El nombre del archivo no trae fecha YYYY-MM-DD: indica el periodo YYYYMM como argumento")
        periodo = match.group(1) + match.group(2)
    if not re.fullmatch(r"\d{4}(0[1-9]|1[0-2])", periodo):
        raise RuntimeError(f"PERIODO invalido: {periodo}. Se esperaba YYYYMM")
    return periodo


def ensure_table(cur, excel_columns: list[str]) -> list[str]:
    cur.execute(
        f"""
        IF OBJECT_ID('{TABLE}', 'U') IS NULL
            CREATE TABLE {TABLE} ([PERIODO] NVARCHAR(6) NULL, source_file NVARCHAR(260) NULL);
        """
    )
    schema, table_name = TABLE.split(".")
    cur.execute(
        """
        SELECT c.name FROM sys.columns c
        INNER JOIN sys.tables t ON c.object_id = t.object_id
        INNER JOIN sys.schemas s ON t.schema_id = s.schema_id
        WHERE s.name = ? AND t.name = ?
        """,
        (schema, table_name),
    )
    existing = {str(row[0]).upper() for row in cur.fetchall()}
    faltan = [("PERIODO", "NVARCHAR(6) NULL"), ("source_file", "NVARCHAR(260) NULL")]
    faltan += [(c, sql_type_for(c)) for c in excel_columns]
    added = []
    for column, sql_type in faltan:
        if column.upper() not in existing:
            cur.execute(f"ALTER TABLE {TABLE} ADD {sql_ident(column)} {sql_type};")
            added.append(column)
    cur.execute(
        f"""
        IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('{TABLE}')
                       AND name = 'IX_tmp_tanner_asignacion_periodo')
            EXEC('CREATE INDEX IX_tmp_tanner_asignacion_periodo ON {TABLE}([PERIODO])');
        """
    )
    return added


def main() -> None:
    excel_path = resolve_excel(sys.argv)
    source_file = excel_path.name
    print(f"Archivo asignacion Tanner: {excel_path}")

    df = read_excel(excel_path)
    periodo = resolve_periodo(sys.argv, excel_path)
    por_tipo = df["TIPO_CARTERA"].map(clean_text).value_counts(dropna=False).to_dict()
    print(f"Hoja: {SHEET_NAME} | Periodo: {periodo} | Filas: {len(df)} | Columnas: {len(df.columns)} | {por_tipo}")

    excel_columns = list(df.columns)
    cleaners = [clean_date if col in DATE_COLUMNS else clean_text for col in excel_columns]
    insert_cols = ["PERIODO", "source_file"] + excel_columns
    sql = (f"INSERT INTO {TABLE} ({','.join(map(sql_ident, insert_cols))}) "
           f"VALUES ({','.join(['?'] * len(insert_cols))})")
    rows = [
        tuple([periodo, source_file] + [clean(value) for clean, value in zip(cleaners, row)])
        for row in df.itertuples(index=False, name=None)
    ]

    with connect() as cn:
        cn.autocommit = False
        cur = cn.cursor()
        added = ensure_table(cur, excel_columns)
        cn.commit()
        if added:
            print(f"{TABLE}: columnas agregadas: {added}")

        # Se reemplaza el periodo completo: queda solo la ultima asignacion del mes.
        cur.execute(f"DELETE FROM {TABLE} WHERE [PERIODO] = ?", (periodo,))
        deleted = cur.rowcount
        for i in range(0, len(rows), BATCH_SIZE):
            cur.executemany(sql, rows[i : i + BATCH_SIZE])
        cn.commit()

    print(f"OK: periodo {periodo} reemplazado ({deleted} filas anteriores), insertadas {len(rows)} filas en {TABLE}")


if __name__ == "__main__":
    main()

"""Carga la base Anticipa de telefonia en dbo.tmp_bench_anticipa_tel.

    YYYYMMDD_BASE ANTICIPA (YYYYMM)_PHOENIX (TELEFONIA).XLSX  (visor SCT, se baja a diario)

Misma logica que etl_bench_stc_tel.py: columnas fld_ dinamicas, recarga y pre-cierre con
bench_recarga (la foto es la columna FECHA). La lee la simulacion de factura de SC Telefonia
(WEB/backend/services/factura/sc_telefonia.py): las operaciones con ASIG_FINAL = PHOENIX (TELEFONIA)
se pagan como Anticipa y no entran al vigente.
"""

import os
from pathlib import Path

import pandas as pd
import pyodbc

import bench_recarga
from etl_bench_stc import (
    clean_numeric_to_str,
    connect,
    get_bench_files,
    normalize_excel_col,
    read_excel,
    require_env,
    sql_ident,
)

BENCH_FOLDER = Path(require_env("BENCH_STC_FOLDER"))
BENCH_PATTERN = (
    os.getenv("BENCH_ANTICIPA_TEL_PATTERN", "").strip()
    or "*BASE ANTICIPA*PHOENIX (TELEFONIA)*.xlsx"
)
# Vacio = primera hoja del Excel.
SHEET_NAME = os.getenv("BENCH_ANTICIPA_TEL_SHEET_NAME", "").strip() or None

TABLE = "dbo.tmp_bench_anticipa_tel"
NUMERIC_COLS = {"DEUDA_INI", "DEUDA_ACT", "MORA_INI", "MORA_ACT", "CONTENIDO", "EXTINGUIDO"}
BATCH_SIZE = 200


def col_is_numeric(col: str) -> bool:
    return normalize_excel_col(col).upper() in NUMERIC_COLS


def sql_type_for(col: str) -> str:
    return "DECIMAL(38,0) NULL" if col_is_numeric(col) else "NVARCHAR(MAX) NULL"


def ensure_table_and_columns(df: pd.DataFrame) -> None:
    excel_cols = [normalize_excel_col(c) for c in df.columns]
    fld_cols = [f"fld_{c}" for c in excel_cols]

    with connect() as cn:
        cur = cn.cursor()
        cur.execute(f"""
        IF OBJECT_ID('{TABLE}', 'U') IS NULL
        BEGIN
            CREATE TABLE {TABLE} (
                id_bench_anticipa_tel BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
                fecha_carga  DATE        NOT NULL CONSTRAINT DF_tmp_bench_anticipa_tel_fecha_carga DEFAULT (CONVERT(date, GETDATE())),
                ts_carga     DATETIME2(0) NOT NULL CONSTRAINT DF_tmp_bench_anticipa_tel_ts_carga    DEFAULT (SYSDATETIME()),
                source_file  NVARCHAR(260) NULL
            );
            CREATE INDEX IX_tmp_bench_anticipa_tel_fecha_carga ON {TABLE}(fecha_carga);
        END
        """)
        cn.commit()

        schema, table_name = TABLE.split(".")
        cur.execute("""
            SELECT c.name
            FROM sys.columns c
            INNER JOIN sys.tables t ON c.object_id = t.object_id
            INNER JOIN sys.schemas s ON t.schema_id = s.schema_id
            WHERE s.name = ? AND t.name = ?
        """, (schema, table_name))
        existing = {row[0] for row in cur.fetchall()}

        alters = [
            f"ALTER TABLE {TABLE} ADD {sql_ident(fld)} {sql_type_for(original)};"
            for original, fld in zip(excel_cols, fld_cols)
            if fld not in existing
        ]
        if alters:
            print(f"Agregando {len(alters)} columnas nuevas a {TABLE}...")
            for stmt in alters:
                cur.execute(stmt)
            cn.commit()


def insert_append(df: pd.DataFrame, source_file: str) -> None:
    excel_cols = [normalize_excel_col(c) for c in df.columns]
    insert_cols = ["source_file"] + [f"fld_{c}" for c in excel_cols]
    placeholders = ",".join(["?"] * len(insert_cols))
    sql = f"INSERT INTO {TABLE} ({','.join(map(sql_ident, insert_cols))}) VALUES ({placeholders})"

    rows = []
    for row in df.itertuples(index=False, name=None):
        out = [source_file]
        for c, v in zip(excel_cols, row):
            if col_is_numeric(c):
                out.append(clean_numeric_to_str(v))
            elif v is None or v is pd.NA:
                out.append(None)
            else:
                vv = str(v)
                out.append(vv if vv.strip() != "" and vv.lower() != "nan" else None)
        rows.append(tuple(out))

    with connect() as cn:
        cn.autocommit = False
        cur = cn.cursor()
        inserted = 0
        for i in range(0, len(rows), BATCH_SIZE):
            batch = rows[i:i + BATCH_SIZE]
            try:
                cur.executemany(sql, batch)
                cn.commit()
                inserted += len(batch)
            except pyodbc.Error as e:
                cn.rollback()
                print(f"Error en batch {i + 1}-{i + len(batch)}: {e}")
                for j, r in enumerate(batch):
                    try:
                        cur.execute(sql, r)
                        cn.commit()
                        inserted += 1
                    except pyodbc.Error as e2:
                        cn.rollback()
                        print(f"Saltando fila Excel aprox {i + j + 2}: {e2}")
    print(f"OK: insertadas {inserted} filas")


def cargar_archivo(excel_path: str) -> None:
    df = read_excel(excel_path, SHEET_NAME)
    print(f"Archivo: {Path(excel_path).name} | Filas: {len(df)} | Columnas: {len(df.columns)}")

    ensure_table_and_columns(df)
    source_file = Path(excel_path).name
    fecha_visor = bench_recarga.fecha_visor_archivo(excel_path)
    with connect() as cn:
        cargar = bench_recarga.debe_cargar(
            cn.cursor(), TABLE, source_file, fecha_visor, conservar_precierre=True,
            fecha_foto=bench_recarga.fecha_foto_df(df),
        )
        cn.commit()
    if not cargar:
        return
    insert_append(df, source_file)
    with connect() as cn:
        bench_recarga.registrar_fecha_visor(cn.cursor(), TABLE, source_file, fecha_visor)
        cn.commit()


def main() -> None:
    for excel_file in get_bench_files(BENCH_FOLDER, BENCH_PATTERN):
        print(f"Archivo Anticipa encontrado: {excel_file}")
        cargar_archivo(str(excel_file))


if __name__ == "__main__":
    main()

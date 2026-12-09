"""Carga la marca Alto Impacto por operacion desde una factura real en dbo.factura_alto_impacto.

    python ETL\\etl_factura_alto_impacto.py --file "Copia de Telefonia - Phoenix.xlsx" --periodo 202610

El bench no trae la marca Alto Impacto, que cambia la tarifa que paga Santander. La simulacion de
factura (WEB/backend/services/factura/sc_telefonia.py) hereda la marca de la factura real mas
reciente anterior al mes simulado y, para las operaciones que no estan ahi, usa una regla.

Lee la columna Alto_Impacto de las hojas Vigente (operacion en la primera columna) y Anticipa
(columna Operacion). Vuelve a cargar el periodo completo si ya existia.
"""

import argparse
from pathlib import Path

import pandas as pd

from etl_bench_stc import connect

TABLE = "dbo.factura_alto_impacto"
# Hoja -> columna con la operacion (la de Vigente no trae nombre: 'Columna1' o 'Operacion').
HOJAS = {"Vigente": ("Columna1", "Operacion"), "Anticipa": ("Operacion",)}


def _operacion(valor) -> str:
    texto = str(valor).strip()
    return texto[:-2] if texto.endswith(".0") else texto


def leer_marcas(path: Path) -> pd.DataFrame:
    partes = []
    for hoja, columnas_op in HOJAS.items():
        df = pd.read_excel(path, sheet_name=hoja, dtype=str)
        col_op = next((c for c in columnas_op if c in df.columns), df.columns[0])
        if "Alto_Impacto" not in df.columns:
            raise RuntimeError(f"La hoja {hoja} no trae la columna Alto_Impacto")
        partes.append(pd.DataFrame({
            "operacion": df[col_op].map(_operacion),
            "marca": df["Alto_Impacto"].fillna("").astype(str).str.strip(),
            "hoja": hoja,
        }))
    marcas = pd.concat(partes)
    marcas = marcas[marcas.operacion.str.fullmatch(r"\d+")]
    # Una operacion puede estar en ambas hojas: manda Vigente.
    return marcas.drop_duplicates("operacion", keep="first")


def cargar(path: Path, periodo: str, negocio: str) -> None:
    marcas = leer_marcas(path)
    filas = [(negocio, periodo, r.operacion, r.marca, r.hoja) for r in marcas.itertuples()]
    with connect() as cn:
        cur = cn.cursor()
        cur.execute(f"DELETE FROM {TABLE} WHERE negocio = ? AND periodo = ?", (negocio, periodo))
        cur.fast_executemany = True
        cur.executemany(
            f"INSERT INTO {TABLE} (negocio, periodo, operacion, marca, hoja) VALUES (?, ?, ?, ?, ?)",
            filas,
        )
        cn.commit()
    altos = int((marcas.marca != "").sum())
    print(f"OK: {len(filas)} operaciones ({altos} Alto Impacto) de {path.name} -> {negocio} {periodo}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--file", required=True, help="Excel de la factura real")
    parser.add_argument("--periodo", required=True, help="Mes de la factura, YYYYMM")
    parser.add_argument("--negocio", default="sc-telefonia")
    args = parser.parse_args()
    if not (len(args.periodo) == 6 and args.periodo.isdigit()):
        raise SystemExit("--periodo debe ser YYYYMM")
    cargar(Path(args.file), args.periodo, args.negocio)


if __name__ == "__main__":
    main()

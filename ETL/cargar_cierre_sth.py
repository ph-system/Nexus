"""Aplica el cierre mensual de Santander (archivo de comision, hoja Base Total) al bench STH del mes.

El bench del mes (dbo.tmp_bench_STH, fecha_carga = primer dia del mes) queda con la ultima foto diaria cargada; el
cierre trae los pagos de los ultimos dias. Este script:
  1. Respalda las filas del mes en dbo.tmp_bench_STH_respaldo_cierre_<AAAAMM>_<fecha y hora>.
  2. Marca Contenido = 1 en las operaciones que el cierre trae con ind_contenido_global = 1.
  3. Saca del mes las operaciones del bench que no vienen en el cierre (el banco no las cuenta).
Las operaciones se cruzan por numero sin ceros a la izquierda. Sin --aplicar solo muestra lo que haria.
Los valores fijos de STH (sth_bench_foto, CUMPLIMIENTO_FIJO en sth_service.py) no se tocan.
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

from etl_asignacion_itau_castigo import connect

RESPALDO = "dbo.tmp_bench_STH_respaldo_cierre"


def parse_args() -> argparse.Namespace:
    raiz = Path(__file__).resolve().parent.parent
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--archivo", default=str(raiz / "Comision Phoenix - Noviembre 2026 1.xlsx"))
    p.add_argument("--hoja", default="Base Total")
    p.add_argument("--mes", default="2026-11-01", help="fecha_carga del bench (primer dia del mes)")
    p.add_argument("--aplicar", action="store_true", help="Escribe en la base (si no, solo simula)")
    return p.parse_args()


def norm_ope(s: pd.Series) -> pd.Series:
    return s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True).str.lstrip("0")


def resumen(b: pd.DataFrame) -> pd.DataFrame:
    r = b.groupby("empresa").agg(
        ops=("ope", "size"),
        deuda_mm=("monto", lambda s: s.sum() / 1e6),
        contenido_mm=("contenido_mm", "sum"),
    )
    r["pct_contencion"] = r["contenido_mm"] / r["deuda_mm"] * 100
    return r


def main() -> None:
    a = parse_args()
    cierre = pd.read_excel(a.archivo, sheet_name=a.hoja, usecols=["RUT", "OPE", "DEUDA", "ind_contenido_global"])
    cierre["_ope"] = norm_ope(cierre["OPE"])
    if cierre["_ope"].duplicated().any():
        raise RuntimeError(f"El cierre trae {int(cierre['_ope'].duplicated().sum())} operaciones repetidas")
    contenidas = set(cierre.loc[cierre["ind_contenido_global"] == 1, "_ope"])

    with connect() as cn:
        cur = cn.cursor()
        cur.execute(
            """SELECT id_bench_sth, fld_Operaciones, fld_Empresa, CAST(fld_Contenido AS INT),
                      CAST([fld_MM$ Monto] AS FLOAT), source_file
               FROM dbo.tmp_bench_STH WHERE fecha_carga = ?""",
            (a.mes,),
        )
        b = pd.DataFrame([tuple(r) for r in cur.fetchall()],
                         columns=["id", "ope", "empresa", "contenido", "monto", "archivo"])
        if b.empty:
            raise RuntimeError(f"No hay bench STH con fecha_carga {a.mes}")
        b["_ope"] = norm_ope(b["ope"])
        en_cierre = b["_ope"].isin(set(cierre["_ope"]))
        marcar = b[en_cierre & (b["contenido"] != 1) & b["_ope"].isin(contenidas)]
        sacar = b[~en_cierre]
        # Un contenido del bench que el cierre trae como no contenido se informa, pero no se desmarca.
        dudosos = b[en_cierre & (b["contenido"] == 1) & ~b["_ope"].isin(contenidas)]
        faltan = cierre[~cierre["_ope"].isin(set(b["_ope"]))]

        print(f"Bench {a.mes}: {len(b)} operaciones ({', '.join(b['archivo'].unique())})")
        print(f"Cierre: {len(cierre)} operaciones, {len(contenidas)} contenidas | no estan en el bench: {len(faltan)}")
        print(f"A marcar contenidas: {len(marcar)} ({marcar['monto'].sum() / 1e6:,.1f} MM$)")
        print(f"A sacar (no vienen en el cierre): {len(sacar)} ({sacar['monto'].sum() / 1e6:,.1f} MM$, "
              f"contenidas {int((sacar['contenido'] == 1).sum())})")
        print(f"Contenidas en el bench y no en el cierre (no se tocan): {len(dudosos)}")

        antes = b.assign(contenido_mm=lambda d: d["monto"].where(d["contenido"] == 1, 0) / 1e6)
        despues = antes[en_cierre].copy()
        despues.loc[despues["id"].isin(marcar["id"]), "contenido"] = 1
        despues["contenido_mm"] = despues["monto"].where(despues["contenido"] == 1, 0) / 1e6
        comp = resumen(antes).join(resumen(despues), lsuffix="_antes", rsuffix="_cierre")
        pd.set_option("display.width", 250)
        print(comp[["ops_antes", "ops_cierre", "pct_contencion_antes", "pct_contencion_cierre"]]
              .to_string(float_format=lambda v: f"{v:,.2f}"))

        if not a.aplicar:
            print("Simulacion: no se escribio nada. Use --aplicar para cargar.")
            return

        cn.autocommit = False
        respaldo = f"{RESPALDO}_{a.mes[:7].replace('-', '')}_{datetime.now():%Y%m%d_%H%M%S}"
        cur.execute(f"SELECT * INTO {respaldo} FROM dbo.tmp_bench_STH WHERE fecha_carga = ?", (a.mes,))
        respaldadas = cur.rowcount
        cur.execute("CREATE TABLE #ids (id BIGINT PRIMARY KEY, accion CHAR(1))")
        filas = [(int(i), "M") for i in marcar["id"]] + [(int(i), "S") for i in sacar["id"]]
        cur.fast_executemany = True
        if filas:
            cur.executemany("INSERT INTO #ids (id, accion) VALUES (?, ?)", filas)
        cur.execute("""UPDATE b SET fld_Contenido = 1 FROM dbo.tmp_bench_STH b
                       JOIN #ids i ON i.id = b.id_bench_sth AND i.accion = 'M' WHERE b.fecha_carga = ?""", (a.mes,))
        marcadas = cur.rowcount
        cur.execute("""DELETE b FROM dbo.tmp_bench_STH b
                       JOIN #ids i ON i.id = b.id_bench_sth AND i.accion = 'S' WHERE b.fecha_carga = ?""", (a.mes,))
        sacadas = cur.rowcount
        if marcadas != len(marcar) or sacadas != len(sacar):
            cn.rollback()
            raise RuntimeError(f"No cuadra: marcadas {marcadas}/{len(marcar)}, sacadas {sacadas}/{len(sacar)}")
        cn.commit()
        print(f"OK: respaldadas {respaldadas} filas en {respaldo} | marcadas {marcadas} | sacadas {sacadas}")


if __name__ == "__main__":
    sys.exit(main())

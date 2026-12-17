"""Excel de Itau Vigente con el formato del de procuradores.

Hoja CUMPLIMIENTOS: tabla principal por ejecutivo sin columnas de % cumplimiento; desde octubre 2026, el % aporte
y la cobertura de gestion, y los negocios. Debajo, el DETALLE CUMPLIMIENTO: una tabla por producto con los saldos
de cada fase (META $ = saldo inicial x meta de la fase) y la del castigo (recupero y meta grupal), tambien sin
%CUMPL.
Luego una hoja por medible con su detalle. La fila grupal PHOENIX no va en el informe.
"""
from __future__ import annotations

from openpyxl import Workbook

from services.excel_formato import (
    ordenar_por_apellido, por_apellido,
    AZUL, BLANCA, CELESTE, ENTERO, FECHA, MONEDA, NARANJO, PCT, PCT2, TITULO,
    anchos_cumplimiento, celda, col, formula, guardar, hoja_detalle, ratio, sin_phoenix, tabla_cumplimiento, valor,
)
from services.itau_castigo_excel import _fecha
from services.itau_vigente_service import (
    CUMPLIMIENTO_MAX, PRODUCTOS, get_contencion_detalle, get_efectivo_detalle, get_general, get_negocios,
    get_recupero_castigo_detalle,
)


TOP = 3
CUMPL = "CUMPLIMIENTO"
CASTIGO = "CASTIGO"
NOMBRE_PRODUCTO = {"CONSUMO": "CONSUMO", "HIPOTECARIO": "HIPOTECARIO"}


def _total_producto(producto: str) -> str:
    return f"TOTAL {NOMBRE_PRODUCTO[producto]}"


def _metas_producto(metas: list[dict], producto: str) -> tuple[list[tuple[int, float]], float]:
    """([(fase, meta)], ponderacion) del producto en el mes."""
    propias = sorted((m for m in metas if m["producto"] == producto), key=lambda m: m["fase"])
    return [(m["fase"], m["meta_contencion"]) for m in propias], (propias[0]["ponderacion"] if propias else 0.0)


def _grupos_producto(producto: str, fases: list[tuple[int, float]], pond: float, con_cumpl: bool = True):
    """Cuadro del producto: saldos por fase y el total del producto. con_cumpl=False omite el %CUMPL (Itau
    Vigente); Itau Vencida lo usa con el %CUMPL, que lee su tabla principal."""
    key = producto.lower()
    grupos = [
        (f"FASE {fase} · META {round(meta * 100, 2):g}%", [
            valor("SALDO INI.", f"f{fase}_{key}_saldo_ini", MONEDA),
            valor("CONTENIDO", f"f{fase}_{key}_saldo_cont", MONEDA, NARANJO),
            valor("META $", f"f{fase}_{key}_meta_monto", MONEDA, CELESTE),
        ])
        for fase, meta in fases
    ]
    titulo = _total_producto(producto)
    grupos.append((titulo, [
        valor("SALDO INI.", f"{key}_saldo_ini", MONEDA),
        valor("CONTENIDO", f"{key}_saldo_cont", MONEDA, NARANJO),
        valor("META $", f"{key}_meta_monto", MONEDA, CELESTE),
        *([ratio("%CUMPL", 1, 2, PCT, tope=CUMPLIMIENTO_MAX)] if con_cumpl else []),
        valor("POND.", "pond", PCT, CELESTE, total=pond),
    ]))
    return grupos


def _grupos_castigo(castigo: dict):
    return [(CASTIGO, [
        valor("RECUPERO", "castigo_recupero", MONEDA, NARANJO),
        valor("META GRUPAL", "castigo_meta", MONEDA, CELESTE, total=castigo["meta"]),
        valor("POND.", "pond", PCT, CELESTE, total=castigo["ponderacion"]),
    ])]


def _filas_producto(rows: list[dict], producto: str, pond: float) -> list[dict]:
    key = producto.lower()
    filas = []
    for row in rows:
        fila = {
            "ejecutivo": row["ejecutivo"],
            "pond": pond,
            **{f"{key}_{campo}": row[f"{key}_{campo}"] for campo in ("saldo_ini", "saldo_cont", "meta_monto")},
        }
        for fase in row["fases"]:
            for campo in ("saldo_ini", "saldo_cont", "meta_monto"):
                fila[f"f{fase['fase']}_{key}_{campo}"] = fase[f"{key}_{campo}"]
        filas.append(fila)
    return filas


def _hoja_cumplimientos(ws, general: dict, negocios: dict) -> None:
    ws.title = "CUMPLIMIENTOS"
    ws.sheet_view.showGridLines = False
    ws.cell(row=1, column=2, value="ITAÚ VIGENTE").font = TITULO

    # Cantidad de negocios (renegociaciones) de cada ejecutivo: la misma consulta de la hoja NEGOCIOS.
    conteo = {r["ejecutivo"]: r["negocios"] for r in negocios["rows"]}
    rows = ordenar_por_apellido({**r, "negocios": conteo.get(r["ejecutivo"], 0)} for r in sin_phoenix(general["rows"]))
    n = len(rows)
    castigo = general.get("castigo")

    # Cuadros del detalle, debajo de la principal. Sin columnas de % cumplimiento (ni aqui ni en la principal).
    titulo_detalle = TOP + 2 + n + 3
    top = titulo_detalle + 1
    detalle = []  # (etiqueta, filas, grupos, top)
    for producto in PRODUCTOS:
        fases, pond = _metas_producto(general["metas"], producto)
        if fases:
            grupos = _grupos_producto(producto, fases, pond, con_cumpl=False)
            detalle.append((producto, _filas_producto(rows, producto, pond), grupos, top))
            top += 2 + n + 1 + 3
    if castigo:
        filas = [
            {"ejecutivo": r["ejecutivo"], "castigo_recupero": r.get("castigo_recupero") or 0,
             "castigo_meta": castigo["meta"], "pond": castigo["ponderacion"]}
            for r in rows
        ]
        detalle.append((CASTIGO, filas, _grupos_castigo(castigo), top))

    principal = []
    if general.get("con_aporte_cobertura"):
        cont_total = TOP + 2 + n

        def aporte(ref, r: int) -> str:
            c = ref("% APORTE", "CONTENIDO")
            return f"=IF(N({c}{cont_total})=0,0,{c}{r}/{c}{cont_total})"

        cobertura = (general.get("cobertura_gestion") or {}).get("pct")
        principal += [
            ("% APORTE", [valor("CONTENIDO", "saldo_cont", MONEDA, NARANJO), formula("%APORTE", PCT2, aporte)]),
            ("COBERTURA GESTIÓN", [valor("%COBERT. GRUPAL", "cobertura_gestion", PCT2, total=cobertura or 0)]),
        ]
    if general.get("efectivo_recuperado"):
        principal.append(("EFECTIVO RECUP. NO MEDIBLE", [valor("EFECTIVO", "recupero_nm_efectivo", MONEDA)]))
    principal.append(("NEGOCIOS", [valor("RENEGOCIACIONES", "negocios", ENTERO)]))

    tabla_cumplimiento(ws, TOP, "CARTERA", "ITAÚ VIGENTE", rows, principal)

    ancho = max([3 + sum(len(specs) for _, specs in grupos) for _, _, grupos, _ in detalle], default=0)
    if detalle:
        celda(ws, titulo_detalle, 2, "DETALLE CUMPLIMIENTO", font=BLANCA, fill=AZUL, hasta_col=ancho)
        for etiqueta, filas, grupos, t in detalle:
            tabla_cumplimiento(ws, t, "VARIABLE", etiqueta, filas, grupos)
    columnas = max(ancho + 2, 3 + sum(len(specs) for _, specs in principal) + 2)
    anchos_cumplimiento(ws, columnas)
    # Los saldos totales llegan a decenas de miles de millones: no caben en el ancho estandar.
    for c in range(4, columnas):
        ws.column_dimensions[col(c)].width = 19


def build_excel(fecha_carga: str | None) -> tuple:
    general = get_general({"fecha_carga": fecha_carga})
    filtros = {"fecha_carga": general["fecha_carga"]}

    wb = Workbook()
    negocios = get_negocios(filtros)
    # Con factura del banco del mes: contenido que no cuenta y RENE sumadas desde la factura.
    ajuste = general.get("ajuste_factura")
    _hoja_cumplimientos(wb.active, general, negocios)

    hoja_detalle(
        wb, "CONTENCION",
        [("EJECUTIVO", 28, None), ("RUT", 12, None), ("NOMBRE", 36, None), ("OPERACIÓN", 26, None),
         ("PRODUCTO", 14, None), ("FASE", 7, None), ("CANAL", 34, None), ("MARCA", 22, None),
         ("SALDO INICIAL", 16, MONEDA), ("SALDO CONTENIDO", 16, MONEDA), ("FECHA PAGO", 12, FECHA),
         ("META FASE", 11, PCT)] + ([("AJUSTE FACTURA", 26, None)] if ajuste else []),
        [
            [f["ejecutivo"], f["rut"], f["nombre"], f["operacion"], f["producto"], f["fase"], f["canal"], f["marca"],
             f["saldo_ini"], f["saldo_cont"], _fecha(f["fecha_pago"]), f["meta_pct"]]
            + ([f["ajuste_factura"]] if ajuste else [])
            for f in ordenar_por_apellido(sin_phoenix(get_contencion_detalle(filtros)))
        ],
    )
    if general.get("castigo"):
        hoja_detalle(
            wb, "RECUPERO CASTIGO",
            [("EJECUTIVO", 28, None), ("RUT", 13, None), ("NOMBRE", 36, None), ("DEUDA", 15, MONEDA),
             ("RECUPERO", 15, MONEDA), ("FECHA RECUPERO", 15, FECHA)],
            [
                [f["ejecutivo"], f["rut"], f["nombre"], f["deuda"], f["recupero"], _fecha(f["fecha_recupero"])]
                for f in ordenar_por_apellido(sin_phoenix(get_recupero_castigo_detalle(filtros)["filas"]))
            ],
        )
    if general.get("efectivo_recuperado"):
        hoja_detalle(
            wb, "EFECTIVO RECUPERADO",
            [("EJECUTIVO", 28, None), ("OPERACIÓN", 26, None), ("RUT", 12, None), ("NOMBRE", 36, None),
             ("CUOTAS", 9, None), ("EFECTIVO", 15, MONEDA)],
            [
                [f["ejecutivo"], f["operacion"], f["rut"], f["nombre"], f["cuotas"], f["efectivo"]]
                for f in ordenar_por_apellido(sin_phoenix(get_efectivo_detalle(filtros)))
            ],
        )
    hoja_detalle(
        wb, "NEGOCIOS",
        # Los negocios de Itau son las renegociaciones del mes (desde octubre 2026, solo con saldo contenido).
        [("TIPO NEGOCIO", 16, None), ("EJECUTIVO", 28, None), ("RUT", 12, None), ("NOMBRE", 36, None),
         ("OPERACIÓN", 26, None), ("PRODUCTO", 14, None), ("FASE", 7, None)]
        + ([("ORIGEN", 13, None)] if ajuste else []),
        [
            ["RENEGOCIACIÓN", f["ejecutivo"], f["rut"], f["nombre"], f["operacion"], f["producto"], f["fase"]]
            + ([f["origen"]] if ajuste else [])
            for f in ordenar_por_apellido(sin_phoenix(negocios["detalle"]))
        ],
    )
    return guardar(wb), f"Itau_Vigente_{general['fecha_carga']}.xlsx"

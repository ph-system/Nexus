"""Excel de procuradores con el formato de la planilla del concurso (CONCURSO PROCURADORES).

Hoja CUMPLIMIENTOS: resumen con el %CUMPL de cada gestion y el %CUMPL FINAL por procurador (fila total =
promedio) y, debajo, una tabla por cartera con META, AVANCE
y %CUMPL de cada variable. Los % son formulas, asi que se puede corregir un avance a mano en el Excel.
Luego una hoja por gestion del CRM con su detalle.
"""
from __future__ import annotations

from datetime import datetime
from io import BytesIO

from openpyxl import Workbook

from services.excel_formato import AZUL, BLANCA, CELESTE, NARANJO, NEGRITA, PCT
from services.excel_formato import celda as _celda
from services.excel_formato import guardar, ordenar_por_apellido, por_apellido
from services.excel_formato import col as _col
from services.excel_formato import semaforo as _semaforo
from services.procuradores_service import AUTOMATICAS, ETIQUETAS, MANUALES, TOPE_CUMPLIMIENTO, get_detalle, get_general


ORDEN = AUTOMATICAS + MANUALES
TITULOS = {
    "notificaciones": "NOTIFICACION",
    "embargos": "EMBARGOS",
    "oficios": "OFICIOS",
    "incautaciones": "INCAUTACIONES",
    "recupero": "RECUP. CASTIGO",
    "gestion_judicial": "GESTION JUDICIAL",
}
RESUMEN = {
    "notificaciones": "NOTIF.",
    "embargos": "EMBARGOS",
    "oficios": "OFICIOS",
    "incautaciones": "INCAUT.",
    "recupero": "RECUPERO",
    "gestion_judicial": "GEST. JUD",
}
# Recupero va como "$ 19,54 MM" (decimales solo si los tiene) y gestion judicial en %, como en la planilla.
RECUPERO_MM = '"$ "#,##0" MM"'
RECUPERO_MM_DECIMALES = '"$ "#,##0.00" MM"'
FORMATOS = {"gestion_judicial": 'General"%"'}


def _formato(variable: str, valor) -> str | None:
    if variable == "recupero":
        return RECUPERO_MM if float(valor or 0).is_integer() else RECUPERO_MM_DECIMALES
    return FORMATOS.get(variable)
HOJAS_DETALLE = ("notificaciones", "embargos", "oficios", "incautaciones")


def _bloques(cartera: dict) -> list[dict]:
    """Procuradores de la cartera agrupados por variables y pesos: cada grupo es una tabla.
    Solo entran las variables con meta (las demas no suman al cumplimiento)."""
    grupos: dict[tuple, list[dict]] = {}
    for fila in cartera["rows"]:
        firma = tuple(
            (v, fila["variables"][v]["peso"])
            for v in ORDEN
            if v in fila["variables"] and fila["variables"][v]["meta"] is not None
        )
        grupos.setdefault(firma, []).append(fila)
    return [{"pesos": dict(firma), "filas": filas} for firma, filas in grupos.items()]


def _tabla(ws, top: int, cartera: dict, bloque: dict, terminos: dict, pcts: dict) -> int:
    """Escribe una tabla de cartera desde la fila top. Devuelve su ultima fila."""
    filas = bloque["filas"]
    n = len(filas)
    cab, sub, datos = top, top + 1, top + 2
    ultima = datos + n - 1

    _celda(ws, sub, 3, "PROCURADOR", font=BLANCA, fill=AZUL)
    _celda(ws, datos, 2, cartera["cartera"], hasta_fila=ultima)
    for k, fila in enumerate(filas):
        _celda(ws, datos + k, 3, fila["ejecutivo"], font=NEGRITA)

    for i, (variable, peso) in enumerate(bloque["pesos"].items()):
        c = 4 + 3 * i  # META, AVANCE, %CUMPL
        _celda(ws, cab, c, TITULOS[variable], font=BLANCA, fill=AZUL, hasta_col=c + 1)
        _celda(ws, cab, c + 2, peso, font=BLANCA, fill=AZUL, fmt=PCT)
        for j, titulo in enumerate(("META", "AVANCE", "%CUMPL")):
            _celda(ws, sub, c + j, titulo, font=BLANCA, fill=AZUL)

        # Meta grupal: una sola celda para todos los procuradores de la tabla.
        grupal = n > 1 and all(f["variables"][variable]["grupal"] for f in filas)
        peso_ref = f"${_col(c + 2)}${cab}"
        for k, fila in enumerate(filas):
            r = datos + k
            if not (grupal and k):
                dato = fila["variables"][variable]
                hasta = ultima if grupal else None
                _celda(ws, r, c, dato["meta"], fill=CELESTE, fmt=_formato(variable, dato["meta"]), hasta_fila=hasta)
                _celda(ws, r, c + 1, dato["logro"], fill=NARANJO, fmt=_formato(variable, dato["logro"]), hasta_fila=hasta)
                formula = f"=IFERROR(MIN({_col(c + 1)}{r}/{_col(c)}{r},{TOPE_CUMPLIMIENTO}),0)"
                _celda(ws, r, c + 2, formula, font=NEGRITA, fmt=PCT, hasta_fila=hasta)
            pct_ref = f"{_col(c + 2)}{datos if grupal else r}"
            terminos[(cartera["cartera"], fila["ejecutivo"])].append(f"{pct_ref}*{peso_ref}")
            pcts[(cartera["cartera"], fila["ejecutivo"])][variable] = pct_ref
        ws.conditional_formatting.add(f"{_col(c + 2)}{datos}:{_col(c + 2)}{ultima}", _semaforo())
    return ultima


def _hoja_cumplimientos(ws, general: dict) -> None:
    ws.title = "CUMPLIMIENTOS"
    ws.sheet_view.showGridLines = False
    carteras = [{**c, "rows": ordenar_por_apellido(c["rows"])} for c in general["carteras"] if c["rows"]]
    claves = [(c["cartera"], f["ejecutivo"]) for c in carteras for f in c["rows"]]
    terminos = {k: [] for k in claves}
    pcts = {k: {} for k in claves}  # (cartera, procurador) -> variable -> celda %CUMPL

    # Tablas por cartera, debajo del resumen (encabezado + procuradores + fila total).
    fila = 2 + len(claves) + 1 + 4
    for cartera in carteras:
        for bloque in _bloques(cartera):
            if bloque["pesos"]:
                fila = _tabla(ws, fila, cartera, bloque, terminos, pcts) + 2
        fila += 1

    # Resumen: %CUMPL de cada gestion y cumplimiento total (suma de %CUMPL x peso) por procurador.
    # Gestion sin meta para el procurador = N/A. Solo la institucion va en celda combinada (los % no, para no confundir).
    variables = [v for v in ORDEN if any(v in p for p in pcts.values())]
    col_total = 4 + len(variables)
    _celda(ws, 2, 2, "INSTITUCIÓN", font=BLANCA, fill=AZUL)
    _celda(ws, 2, 3, "PROCURADOR", font=BLANCA, fill=AZUL)
    for i, variable in enumerate(variables):
        _celda(ws, 2, 4 + i, f"{RESUMEN[variable]} %CUMPL", font=BLANCA, fill=AZUL)
    _celda(ws, 2, col_total, "%CUMPL FINAL", font=BLANCA, fill=AZUL)

    r = 3
    promedios = {c: [] for c in range(4, col_total + 1)}  # celda de cada procurador con dato, para la fila total
    for cartera in carteras:
        filas = cartera["rows"]
        _celda(ws, r, 2, cartera["cartera"], hasta_fila=r + len(filas) - 1)
        for k, f in enumerate(filas):
            _celda(ws, r + k, 3, f["ejecutivo"], font=NEGRITA)
        for k, f in enumerate(filas):
            clave = (cartera["cartera"], f["ejecutivo"])
            refs = [pcts[clave].get(v) for v in variables]
            valores = ["=" + ref if ref else "N/A" for ref in refs] + ["=" + ("+".join(terminos[clave]) or "0")]
            for i, formula in enumerate(valores):
                c = 4 + i
                _celda(ws, r + k, c, formula, font=NEGRITA if c == col_total else None, fmt=PCT)
                if formula != "N/A":
                    promedios[c].append(f"{_col(c)}{r + k}")
        r += len(filas)

    # Fila total: promedio simple de los procuradores con dato.
    _celda(ws, r, 2, "TOTAL", font=BLANCA, fill=AZUL, hasta_col=3)
    for c, refs in promedios.items():
        formula = f"=AVERAGE({','.join(refs)})" if refs else "N/A"
        _celda(ws, r, c, formula, font=BLANCA, fill=AZUL, fmt=PCT)
    if r > 3:
        ws.conditional_formatting.add(f"D3:{_col(col_total)}{r - 1}", _semaforo())

    ws.column_dimensions["A"].width = 4.5
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 30
    for c in range(4, max(4 + 3 * len(ORDEN), col_total + 1)):
        ws.column_dimensions[_col(c)].width = 13


def _operacion(op):
    texto = str(op or "").strip()
    return int(texto) if texto.isdigit() and len(texto) <= 15 else texto


def _hoja_detalle(wb, variable: str, filas: list[dict]) -> None:
    ws = wb.create_sheet(ETIQUETAS[variable].upper())
    # USUARIO = procurador al que se acredita (en SC, segun tribunal).
    ws.append(["GESTION", "MANDANTE", "OP", "USUARIO", "TRIBUNAL", "FECHA GESTIÓN"])
    for fila in filas:
        ws.append([
            fila["gestion"],
            fila["cartera"],
            _operacion(fila["op"]),
            fila["usuario"],
            fila["tribunal"],
            datetime.fromisoformat(fila["fecha"]) if fila["fecha"] else None,
        ])
        ws.cell(row=ws.max_row, column=3).number_format = "0"
        ws.cell(row=ws.max_row, column=6).number_format = "dd-mm-yyyy"
    for cell in ws[1]:
        cell.font = NEGRITA
    ws.freeze_panes = "A2"

    for col, width in zip("ABCDEF", (14, 22, 16, 38, 34, 14)):
        ws.column_dimensions[col].width = width


def build_excel(periodo: str | None) -> tuple[BytesIO, str]:
    general = get_general({"periodo": periodo})
    detalle = get_detalle({"periodo": general["periodo"]})

    wb = Workbook()
    _hoja_cumplimientos(wb.active, general)
    for variable in HOJAS_DETALLE:
        _hoja_detalle(wb, variable, sorted((f for f in detalle if f["variable"] == variable), key=lambda f: por_apellido(f["usuario"])))

    return guardar(wb), f"Procuradores_{general['periodo']}.xlsx"

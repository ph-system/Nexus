"""Propuesta de metas de procuradores, con el formato de PROPUESTA_METAS.xlsx (planilla de noviembre).

Meta = casos de cada subestado x ponderador del subestado. Hojas: METAS (la tabla por cartera y procurador),
Base Total, Criterios SC / Tanner / Forum, asig forum, asig sc, PROCURADOR y asig tanner. Todo con formulas: se
pueden cambiar los ponderadores en el Excel.

Ponderadores (propuesta_metas_ponderadores.json): norma, no desempeno de los procuradores. Ponderador = probabilidad
de que una causa en ese estado/subestado llegue al hito (notificacion art 44 o personal, embargo vehiculo, encarga
incautacion = oficio) dentro del mes si cada etapa dura su plazo verde (JuicioEstadoSubestado_JUDICIAL.xlsx, juicio
EJECUTIVO; sin plazo en la tabla: 30 dias) y la causa sigue los caminos que siguen los juicios en el CRM (que etapa
viene despues de cual, 2025-2026, sin mirar cuanto se demoraron). Una causa ya notificada no suma notificacion, ya
embargada no suma embargo, y antes de la demanda no suma oficio. Son iguales para un mismo estado/subestado en las tres
carteras ("COMUNES" = subestados que solo aparecen en la asignacion). La exigencia ya esta en los plazos (EXIGENCIA =
1). Un subestado que no esta en los ponderadores no suma meta.

Fotos (lo ultimo cargado):
- SC: ultimo bench (dbo.tmp_bench_SC_judicial), la misma fuente con la que el mandante mide su avance. Quedan fuera
  las operaciones inactivas en el CRM (vw_maestro_asignacion) y las reactivadas. La procuradora sale del juzgado.
- Tanner: operaciones activas en vw_maestro_asignacion, con el estado de la ultima gestion del CRM judicial. No
  cuentan las que no tienen gestion judicial ni las REACTIVADO.
- Forum: plataforma judicial (BD_HOST, gestion_causa_actual del cliente Forum), estado actual de cada causa.
"""
from __future__ import annotations

import json
import unicodedata
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter as L

from database import run_query, run_query_forum, run_query_judicial
from services.procuradores_service import _MARIA_PAZ, _NATHALY, _YENIFER, FORUM_CLIENTE_ID, REPARTO_SC, SANTANDER


PONDERADORES = Path(__file__).with_name("propuesta_metas_ponderadores.json")
TANNER, FORUM = "TANNER", "FORUM"
# Exigencia extra sobre los ponderadores (1 = ninguna: la exigencia ya esta en los plazos verdes).
EXIGENCIA = {"notif": 1.0, "embargo": 1.0, "oficio": 1.0, "cheque": 1.0}
NOMBRE_SC = {_NATHALY: "NATHALY VILLANUEVA", _MARIA_PAZ: "MARIA PAZ PINTO", _YENIFER: "YENIFER POBLETE"}
PROCURADOR_CARTERA = {TANNER: "ROMINA HERNANDEZ", FORUM: "JIMENA MILLAR"}
MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
         "NOVIEMBRE", "DICIEMBRE"]  # el archivo lleva el mes en curso: PROPUESTA_META_DICIEMBRE.xlsx
FILAS = 10000  # alcance de las formulas sobre la asignacion (deja espacio para pegar mas filas)

# asig sc (bench) y asig tanner (vw_maestro_asignacion + ultima gestion del CRM).
ASIG_HEAD = ["OPERACION", "ESTADO", "SUBESTADO", "LLAVE", "MANDANTE", "CARTERA", "RUT", "ROL", "TRIBUNAL"]
SC_EXTRA = ["N° TRIBUNAL", "PROCURADOR"]
FO_HEAD = ["ORIGEN", "N° PAGARÉ (OP)", "NOMBRE DEUDOR", "RUT", "CUANTÍA ($)", "FECHA INGRESO", "ROL", "TRIBUNAL",
           "EXHORTO", "ESTADO PROCESAL", "SUB ESTADO", "OBSERVACIÓN JUDICIAL", "GESTIÓN ÚTIL", "FECHA / REVISIÓN",
           "ESTADO CRM", "SUB ESTADO CRM", "LLAVE"]

_CRM_SQL = """
SELECT MANDANTE AS cartera, [NUMERO OPERACION] AS op, ESTADO AS estado, SUBESTADO AS subestado, ROL AS rol,
       TRIBUNAL AS tribunal, [FECHA GESTIÓN] AS fecha, [FECHA REGISTRO EN CRM] AS registro
FROM vw_histo_juicio_Reporte
WHERE MANDANTE = 'TANNER'
"""
_BENCH_SQL = """
SELECT fld_OPERACION AS op, fld_ESTADO AS estado, fld_SUBESTADO AS subestado, fld_CARTERA AS cartera, fld_RUT AS rut,
       fld_ROL AS rol, fld_TRIBUNAL AS tribunal, fecha_archivo
FROM dbo.tmp_bench_SC_judicial
WHERE fecha_archivo = (SELECT MAX(fecha_archivo) FROM dbo.tmp_bench_SC_judicial)
"""
# Asignacion = operaciones activas en el CRM (FlagActivoDeudores = 1).
_ASIGNACION_SQL = """
SELECT DescripcionMandante AS cartera, NumeroOperacion AS op, MAX(DescripcionCartera) AS tipo, MAX(RutDeudor) AS rut,
       MAX(CAST(FlagActivoDeudores AS INT)) AS activo
FROM vw_maestro_asignacion
WHERE DescripcionMandante IN ('TANNER', 'SANTANDER CONSUMER')
GROUP BY DescripcionMandante, NumeroOperacion
"""
# Estados del CRM que no cuentan para la meta (ademas de las operaciones sin gestion judicial).
EXCLUIR_ESTADOS = {"REACTIVADO", "CAUSA REACTIVADA"}
SIN_ESTADO = "SIN ESTADO CRM"
_FORUM_SQL = """
SELECT TRIM(g.op) AS op, ea.estado, ea.subestado, COALESCE(c.rol, g.rol) AS rol, t.nombre AS tribunal,
       c.fecha_ingreso, c.estado_proc, c.caratulado, g.fecha_ultima_gestion
FROM gestion_causa_actual g
JOIN gestion_arbol_estado ea ON ea.id = g.arbol_estado_id
LEFT JOIN causa c ON c.id = g.causa_id
LEFT JOIN tribunal t ON t.id = COALESCE(c.tribunal_id, g.tribunal_id)
WHERE g.cliente_id = %(cliente)s
ORDER BY g.op
"""

# Estilos de la planilla original.
F = "Aptos Narrow"
NOR, BOLD = Font(name=F, size=11), Font(name=F, size=11, bold=True)
HEAD = Font(name=F, size=11, bold=True, color=Color(theme=0))
FH = PatternFill("solid", fgColor=Color(theme=4, tint=-0.249977111117893))
FPIV = PatternFill("solid", fgColor=Color(theme=4, tint=0.7999816888943144))
FIN = PatternFill("solid", fgColor="FFF2CC")  # celda para llenar a mano
FASIG = PatternFill("solid", fgColor="23A7D0")
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)


# ---------------------------------------------------------------- datos
def _texto(v) -> str:
    return " ".join(str(v).split()) if v is not None else ""


def _ascii(v) -> str:
    return unicodedata.normalize("NFKD", _texto(v)).encode("ascii", "ignore").decode().upper()


def _op(v) -> str:
    t = _texto(v).upper()
    return str(int(t)) if t.isdigit() else t


def _numero(v):
    if v is None or v == "":
        return None
    if isinstance(v, Decimal):
        v = float(v)
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else v
    try:
        f = float(str(v).replace(",", "."))
    except ValueError:
        return v
    return int(f) if f.is_integer() else f


def _celda(v):
    """Valor que openpyxl puede escribir: fechas sin zona horaria, Decimal a numero, textos sin espacios extra."""
    if isinstance(v, Decimal):
        return _numero(v)
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    if isinstance(v, str):
        return v.strip() or None
    return v


def _asignacion() -> dict[str, dict[str, dict]]:
    """Operaciones activas en el CRM por cartera: {op: datos de vw_maestro_asignacion}."""
    activas: dict[str, dict[str, dict]] = {TANNER: {}, SANTANDER: {}}
    for r in run_query_judicial(_ASIGNACION_SQL):
        if r["activo"] == 1:
            activas[r["cartera"]][_op(r["op"])] = {"MANDANTE": r["cartera"], "CARTERA": _texto(r["tipo"]),
                                                   "RUT": _numero(r["rut"])}
    return activas


def _estados_crm() -> dict[str, dict[str, tuple]]:
    """Ultima gestion del CRM judicial de cada operacion: (estado, subestado, rol, tribunal, fecha)."""
    ultimos: dict[str, dict[str, tuple]] = {TANNER: {}}
    for r in run_query_judicial(_CRM_SQL):
        op, d = _op(r["op"]), ultimos[r["cartera"]]
        clave = (r["fecha"] or date.min, r["registro"] or datetime.min)
        if op not in d or clave >= d[op][0]:
            d[op] = (clave, _texto(r["estado"]), _texto(r["subestado"]), _texto(r["rol"]), _texto(r["tribunal"]), r["fecha"])
    return {c: {op: v[1:] for op, v in d.items()} for c, d in ultimos.items()}


def _clave(e: str, s: str) -> str:
    return " ".join(_ascii(e + "|" + s).replace(" DEUDOR", "").split())


def _filas(activas: dict[str, dict], crm: dict[str, tuple]) -> list[dict]:
    """Una fila por operacion activa, con el estado de su ultima gestion en el CRM.
    No cuentan (no entran a la asignacion): las que no tienen gestion judicial en el CRM y las REACTIVADO."""
    filas = []
    for op, a in activas.items():
        if op not in crm or crm[op][0] in EXCLUIR_ESTADOS:
            continue
        estado, subestado, rol, tribunal, fecha = crm[op]
        filas.append({**a, "OPERACION": _numero(op), "ESTADO": estado, "SUBESTADO": subestado, "ROL": rol or None,
                      "TRIBUNAL": tribunal or None, "FECHA ULTIMA GESTION": fecha, "_op": op})
    filas.sort(key=lambda f: f["_op"])
    return filas


def _sc(activas: set[str]) -> tuple[list[dict], date | None]:
    """Ultimo bench de SC: una fila por operacion. Fuera las inactivas en el CRM y las reactivadas."""
    filas, vistas, fecha = [], set(), None
    for r in run_query(_BENCH_SQL):
        op, fecha = _op(r["op"]), r["fecha_archivo"]
        estado = _texto(r["estado"])
        if op in vistas or op not in activas or _ascii(estado) in EXCLUIR_ESTADOS:
            continue
        vistas.add(op)
        filas.append({"OPERACION": _numero(op), "ESTADO": estado, "SUBESTADO": _texto(r["subestado"]),
                      "MANDANTE": SANTANDER, "CARTERA": _celda(r["cartera"]), "RUT": _numero(r["rut"]),
                      "ROL": _celda(r["rol"]), "TRIBUNAL": _celda(r["tribunal"]), "_op": op})
    filas.sort(key=lambda f: f["_op"])
    return filas, fecha


def _forum() -> list[dict]:
    filas = []
    for r in run_query_forum(_FORUM_SQL, {"cliente": FORUM_CLIENTE_ID}):
        filas.append({
            "ORIGEN": "PLATAFORMA JUDICIAL", "N° PAGARÉ (OP)": _texto(r["op"]), "NOMBRE DEUDOR": _celda(r["caratulado"]),
            "FECHA INGRESO": _celda(r["fecha_ingreso"]), "ROL": _celda(r["rol"]), "TRIBUNAL": _celda(r["tribunal"]),
            "ESTADO PROCESAL": _celda(r["estado_proc"]), "FECHA / REVISIÓN": _celda(r["fecha_ultima_gestion"]),
            "ESTADO CRM": _texto(r["estado"]), "SUB ESTADO CRM": _texto(r["subestado"]),
        })
    return filas


_ABREVIA = {"PRI. ": "PRIMERA ", "SEG. ": "SEGUNDA ", "TER. ": "TERCERA ", "CUA. ": "CUARTA ", "NEGATICA": "NEGATIVA",
            "RETIRO FRUSTRADO BIENES EMBARGADOS": "RETIRO FRUSTRADO / OPOSICION"}


def _clave_unica(e: str, s: str) -> str:
    """El mismo estado/subestado aunque cada cartera lo escriba distinto (tildes, "DEUDOR", abreviaturas)."""
    t = _clave(e, s)
    for a, b in _ABREVIA.items():
        t = t.replace(a, b)
    return t


def _criterios(cartera: str, pares: list[tuple[str, str]]) -> list[dict]:
    """Ponderadores iguales para un mismo estado/subestado en las tres carteras, con la exigencia por hito incluida
    (tope 100%). Si la cartera trae un subestado con otro nombre que los ponderadores tienen en otra cartera, se
    agrega con ese mismo ponderador. Un subestado que no esta no suma meta (no se agrega a Criterios)."""
    todos = json.loads(PONDERADORES.read_text(encoding="utf-8"))
    pesos = {_clave_unica(f["estado"], f["subestado"]): f for filas in todos.values() for f in filas}
    filas = list(todos[cartera])
    vistas = {(f["estado"], f["subestado"]) for f in filas}
    for e, s in dict.fromkeys(pares):
        if (e, s) not in vistas and (f := pesos.get(_clave_unica(e, s))):
            vistas.add((e, s))
            filas.append({**f, "estado": e, "subestado": s})
    return [{**f, **{k: round(min(1.0, f[k] * x), 4) for k, x in EXIGENCIA.items()}} for f in filas]


# ---------------------------------------------------------------- Excel
def _put(ws, ref, v=None, font=NOR, fill=None, fmt=None, al=None):
    c = ws[ref]
    c.value, c.font = v, font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if al:
        c.alignment = al
    return c


def _encabezado(ws, titulos, fill=FASIG, font=HEAD):
    for j, t in enumerate(titulos, 1):
        c = ws.cell(1, j, t)
        c.font, c.fill = font, fill
    ws.freeze_panes = "A2"


def _escribir(ws, titulos, filas, formulas: dict | None = None):
    """filas: dicts por titulo; formulas: {titulo: fn(fila_excel) -> formula}."""
    _encabezado(ws, titulos)
    formulas = formulas or {}
    for i, f in enumerate(filas, 2):
        for j, t in enumerate(titulos, 1):
            v = formulas[t](i) if t in formulas else f.get(t)
            if v is None:
                continue
            c = ws.cell(i, j, v)
            c.font = NOR
            if isinstance(v, (datetime, date)):
                c.number_format = "dd-mm-yyyy"
            elif isinstance(v, int) and v > 99999:
                c.number_format = "0"
    ws.auto_filter.ref = f"A1:{L(len(titulos))}{len(filas) + 1}"


def build_excel() -> tuple[BytesIO, str]:
    hoy = datetime.now()
    activas = _asignacion()
    bench, fecha_bench = _sc(set(activas[SANTANDER]))
    tanner = _filas(activas[TANNER], _estados_crm()[TANNER])
    forum = _forum()

    pares = {SANTANDER: [(f["ESTADO"], f["SUBESTADO"]) for f in bench],
             TANNER: [(f["ESTADO"], f["SUBESTADO"]) for f in tanner],
             FORUM: [(f["ESTADO CRM"], f["SUB ESTADO CRM"]) for f in forum]}
    crit = {c: _criterios(c, pares[c]) for c in (SANTANDER, TANNER, FORUM)}

    wb = Workbook()
    M = wb.active
    M.title = "METAS"
    B = wb.create_sheet("Base Total")
    C = {SANTANDER: wb.create_sheet("Criterios SC"), TANNER: wb.create_sheet("Criterios Tanner"), FORUM: wb.create_sheet("Criterios Forum")}
    AF, AS, PR, AT = (wb.create_sheet(n) for n in ("asig forum", "asig sc", "PROCURADOR", "asig tanner"))

    # asig sc y asig tanner: OPERACION, ESTADO, SUBESTADO, LLAVE (como asig tanner de la planilla) y la asignacion.
    # En SC ademas N° TRIBUNAL y PROCURADOR (la procuradora sale del juzgado).
    sc_head = ASIG_HEAD + SC_EXTRA
    col = {t: L(j) for j, t in enumerate(sc_head, 1)}
    tr, nt = col["TRIBUNAL"], col["N° TRIBUNAL"]
    _escribir(AS, sc_head, bench, {
        "LLAVE": lambda i: f"=B{i}&C{i}",
        "PROCURADOR": lambda i: f'=IFERROR(VLOOKUP({nt}{i},PROCURADOR!A:B,2,0),"SIN TRIBUNAL ASIGNADO")',
        "N° TRIBUNAL": lambda i: (f'=IF(ISNUMBER(SEARCH("CIVIL DE SANTIAGO",{tr}{i})),IFERROR(VALUE(LEFT({tr}{i},'
                                  f'MIN(FIND("º",{tr}{i}&"º"),FIND("°",{tr}{i}&"°"),FIND(" ",{tr}{i}&" "))-1)),"SIN TRIBUNAL"),"SIN TRIBUNAL")'),
    })
    _escribir(AT, ASIG_HEAD, tanner, {"LLAVE": lambda i: f"=B{i}&C{i}"})
    for ws in (AS, AT):
        for k, w in zip("ABCDEFGHI", (15, 26, 46, 56, 22, 11, 12, 15, 32)):
            ws.column_dimensions[k].width = w
    for k, w in zip("JK", (12, 24)):
        AS.column_dimensions[k].width = w

    # asig forum
    _escribir(AF, FO_HEAD, forum, {"LLAVE": lambda i: f"=O{i}&P{i}"})
    for k, w in (("B", 14), ("C", 38), ("G", 14), ("H", 30), ("O", 26), ("P", 44), ("Q", 50)):
        AF.column_dimensions[k].width = w

    # PROCURADOR: tribunal -> procuradora (SC) y procurador de Tanner y Forum.
    for ref, t in (("A1", "TRIBUNAL "), ("B1", "PROCURADOR "), ("D1", "CARTERA"), ("E1", "PROCURADOR")):
        _put(PR, ref, t, BOLD, PatternFill("solid", fgColor="FFFF00"))
    for i, n in enumerate(sorted(REPARTO_SC), 2):
        _put(PR, f"A{i}", n)
        _put(PR, f"B{i}", NOMBRE_SC.get(REPARTO_SC[n], REPARTO_SC[n]))
    for i, (c, p) in enumerate(PROCURADOR_CARTERA.items(), 2):
        _put(PR, f"D{i}", c)
        _put(PR, f"E{i}", p, NOR, FIN)
    PR.column_dimensions["B"].width = PR.column_dimensions["E"].width = 24

    # Criterios: ponderadores en amarillo (editables); Casos cuenta la llave en la asignacion.
    asig = {SANTANDER: ("'asig sc'", "D"), TANNER: ("'asig tanner'", "D"), FORUM: ("'asig forum'", "Q")}
    titc = ["ESTADO", "SUBESTADO", "ID", "Casos", "Pond Notif", "Meta Notif", "Pond Emb", "MetaEmbargo", "Pond Ofic",
            "Meta Oficio", "Pond Cheq", "Meta Cheque"]
    for cartera, ws in C.items():
        _encabezado(ws, titc, FH)
        hh, lc = asig[cartera]
        for i, f in enumerate(crit[cartera], 2):
            ws.cell(i, 1, f["estado"]).font = NOR
            ws.cell(i, 2, f["subestado"]).font = NOR
            ws.cell(i, 3, f'=IF(A{i}="","",A{i}&B{i})').font = NOR
            ws.cell(i, 4, f'=IF(C{i}="",0,COUNTIF({hh}!${lc}$2:${lc}${FILAS + 1},C{i}))').font = NOR
            for j, k in zip((5, 7, 9, 11), ("notif", "embargo", "oficio", "cheque")):
                c = ws.cell(i, j, f[k])
                c.number_format, c.fill, c.font = "0.0%", FIN, NOR
                m = ws.cell(i, j + 1, f"=D{i}*{L(j)}{i}")
                m.number_format, m.font = "0.0", NOR
        for k, w in zip("ABCDEFGHIJKL", (30, 56, 10, 8, 11, 11, 10, 12, 10, 11, 10, 12)):
            ws.column_dimensions[k].width = w
        ws.column_dimensions["C"].hidden = True
        ws.auto_filter.ref = f"A1:L{len(crit[cartera]) + 1}"

    # Base Total: criterios x tribunal en SC; todos en Tanner y Forum.
    tb = ["MANDANTE", "ESTADO", "SUBESTADO", "ID", "Casos", "Pond Notif", "Meta Notif", "Pond Emb", "MetaEmbargo",
          "Pond Ofic", "Meta Oficio", "Pond Cheq", "Meta Cheque", "PROCURADOR", "TRIBUNAL"]
    _encabezado(B, tb, FH)
    r = 2
    bloques = [(SANTANDER, t) for t in list(range(1, 31)) + ["SIN TRIBUNAL"]] + [(TANNER, "TODOS"), (FORUM, "TODOS")]
    hoja_c = {SANTANDER: "'Criterios SC'!", TANNER: "'Criterios Tanner'!", FORUM: "'Criterios Forum'!"}
    for cartera, t in bloques:
        hh, lc = asig[cartera]
        q = hoja_c[cartera]
        for i in range(2, len(crit[cartera]) + 2):
            if cartera == SANTANDER:
                casos = f'=IF(D{r}="",0,COUNTIFS({hh}!${lc}$2:${lc}${FILAS + 1},D{r},{hh}!${nt}$2:${nt}${FILAS + 1},O{r}))'
                proc = f'=IFERROR(VLOOKUP(O{r},PROCURADOR!A:B,2,0),"SIN TRIBUNAL ASIGNADO")'
            else:
                casos = f'=IF(D{r}="",0,COUNTIF({hh}!${lc}$2:${lc}${FILAS + 1},D{r}))'
                proc = f'=PROCURADOR!$E${2 if cartera == TANNER else 3}'
            fila = [cartera, f"={q}A{i}&\"\"", f"={q}B{i}&\"\"", f"={q}C{i}&\"\"", casos, f"=N({q}E{i})", f"=E{r}*F{r}",
                    f"=N({q}G{i})", f"=E{r}*H{r}", f"=N({q}I{i})", f"=E{r}*J{r}", f"=N({q}K{i})", f"=E{r}*L{r}", proc, t]
            for j, v in enumerate(fila, 1):
                c = B.cell(r, j, v)
                c.font = NOR
                if j in (6, 8, 10, 12):
                    c.number_format = "0.0%"
                elif j in (7, 9, 11, 13):
                    c.number_format = "0.0"
            r += 1
    ub = r - 1
    for k, w in zip("ABCDEFGHIJKLMNO", (22, 26, 52, 10, 7, 10, 11, 10, 12, 10, 11, 10, 12, 24, 14)):
        B.column_dimensions[k].width = w
    B.column_dimensions["D"].hidden = True
    B.auto_filter.ref = f"A1:O{ub}"

    # METAS: como la tabla dinamica de la planilla (Base Total por cartera y procurador). La exigencia ya viene en
    # los ponderadores. SIN TRIBUNAL ASIGNADO no va a ninguna procuradora.
    colm = dict(zip("CDE", "GIK"))  # columna de la tabla -> columna de Base Total
    for c_, t in zip("BCDE", ("Etiquetas de fila", " Meta Notif", " MetaEmbargo", " Meta Oficio")):
        _put(M, f"{c_}4", t, BOLD, FPIV)
    filas = [(FORUM, None), (FORUM, "=PROCURADOR!$E$3"),
             (SANTANDER, None), *[(SANTANDER, n) for n in sorted(NOMBRE_SC.values())],
             (TANNER, None), (TANNER, "=PROCURADOR!$E$2")]
    # Al lado, informativo: como se calculan los ponderadores y fuentes.
    _put(M, "G4", "Ponderadores", HEAD, FH)
    _put(M, "H4", None, HEAD, FH)
    _put(M, "G5", "Prob. de llegar al hito en el mes cumpliendo los plazos verdes")
    _put(M, "G6", "Caminos entre etapas: historia del CRM")
    _put(M, "G9", f"SC: bench {fecha_bench:%d-%m-%Y}" if fecha_bench else "SC: sin bench")
    _put(M, "G10", f"Tanner y Forum: CRM y plataforma al {hoy:%d-%m-%Y}")
    r, totales = 5, []
    for m, p in filas:
        if p is None:
            hijos = sum(1 for x, y in filas if x == m and y is not None)
            _put(M, f"B{r}", m, BOLD)
            for c_ in colm:
                _put(M, f"{c_}{r}", f"=SUM({c_}{r + 1}:{c_}{r + hijos})", BOLD, fmt="0.0")
            totales.append(r)
        else:
            _put(M, f"B{r}", p, al=Alignment(horizontal="left", indent=1))
            for c_, b_ in colm.items():
                _put(M, f"{c_}{r}", f"=SUMIFS('Base Total'!${b_}$2:${b_}${ub},'Base Total'!$A$2:$A${ub},\"{m}\",'Base Total'!$N$2:$N${ub},$B{r})", fmt="0.0")
        r += 1
    _put(M, f"B{r}", "Total general", BOLD, FPIV)
    for c_ in colm:
        _put(M, f"{c_}{r}", "=" + "+".join(f"{c_}{t}" for t in totales), BOLD, FPIV, "0.0")
    for k, w in zip("BCDEFGH", (26, 12, 13, 12, 3, 18, 8)):
        M.column_dimensions[k].width = w

    wb.calculation.fullCalcOnLoad = True
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output, f"PROPUESTA_META_{MESES[hoy.month - 1]}.xlsx"

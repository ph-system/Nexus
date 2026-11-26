"""Excel de diferencias PJUD vs CRM de procuradores.

PJUD = API de hitos (integrations/api_hitos.py): primer hito de cada pagare en el PJUD, por gestion.
Carteras: Tanner y Forum (Santander Consumer no va en este informe).
CRM = donde el procurador registra la gestion: CRM judicial para Tanner, plataforma judicial
(gestion_causa en BD_HOST) para Forum.

Cada hito del PJUD del mes se busca en el CRM (toda la historia, misma gestion, mismo pagare / causa / rol):
Solo vale un registro del CRM de hasta 30 dias antes de la diligencia del PJUD: uno mas antiguo es otra gestion
(por ejemplo, una notificacion de una demanda anterior).
- INGRESADA EN EL MES: el CRM la tiene con fecha de gestion dentro del mes.
- INGRESADA EN OTRO MES: el CRM la tiene, pero con fecha de otro mes (no suma a la productividad del mes).
- NO INGRESADA: el CRM no la tiene.
- OPERACION NO EXISTE EN CRM: el CRM no tiene la operacion (ni por pagare, ni por rol, ni por causa): no se
  considera en el informe, porque lo que falta es crear la operacion, no registrar la gestion.
Al reves, EN CRM SIN PJUD son las gestiones que la productividad cuenta en el mes y que no tienen hito en el PJUD.
"""
from __future__ import annotations

import unicodedata
from datetime import date, datetime, timedelta

from openpyxl import Workbook

from database import run_query_forum, run_query_judicial
from integrations import api_hitos
from services.excel_formato import AZUL, BLANCA, FECHA, TITULO, celda, guardar
from services.procuradores_service import AUTOMATICAS, CARTERAS, ETIQUETAS, FORUM, _gestiones, _guardado, _rango, _resolve_period


# Cartera -> cliente_id en la API de hitos (tabla cliente de la plataforma judicial).
CLIENTES_API = {"TANNER": 3, "FORUM": 5}
# Gestion -> endpoint de la API y filtros extra. Notificaciones: personal y art. 44 (sin las del art. 52).
ENDPOINTS_API = {
    "notificaciones": ("notificaciones", {"tipos": ["NOTIFICACION_PERSONAL", "NOTIFICACION_ART_44"]}),
    "embargos": ("embargos", {}),
    "oficios": ("oficios", {}),
    "incautaciones": ("incautaciones", {}),
}

TOLERANCIA_CRM = timedelta(days=30)  # el CRM puede registrar la gestion antes de que el PJUD la publique
INGRESADA_MES = "INGRESADA EN EL MES"
INGRESADA_OTRO_MES = "INGRESADA EN OTRO MES"
NO_INGRESADA = "NO INGRESADA"
SIN_OPERACION = "OPERACION NO EXISTE EN CRM"

# Gestiones del CRM que cuentan como "ingresada" para cada gestion del PJUD (cualquier estado del arbol).
_NOTIFICACIONES = {"NOTIFICACION ART 44 DEL CPC", "NOTIFICACION PERSONAL"}
_INCAUTACIONES = {"INCAUTA VEHICULO", "INCAUTADO", "RETIRO VEHICULO"}

_CRM_SQL = """
SELECT
    v.MANDANTE AS cartera, v.[NUMERO OPERACION] AS op, v.ROL AS rol, v.TRIBUNAL AS tribunal,
    v.SUBESTADO AS subestado, v.[FECHA GESTIÓN] AS fecha, v.[FECHA REGISTRO EN CRM] AS registro,
    v.[NOMBRE USUARIO] AS usuario
FROM vw_histo_juicio_Reporte v
WHERE v.MANDANTE = 'TANNER'
  AND (
        v.SUBESTADO LIKE 'NOTIFICACION%'
        OR v.SUBESTADO LIKE 'EMBARGO%'
        OR v.SUBESTADO = 'ENCARGA INCAUTACION RECEPTOR'
        OR v.SUBESTADO LIKE 'INCAUTA%'
  )
"""

_FORUM_SQL = """
SELECT
    gc.causa_id, TRIM(gc.op) AS op, c.rol, c.numero_pagare AS pagare, t.nombre AS tribunal,
    ea.subestado, gc.fecha_gestion AS fecha, gc.created_at AS registro,
    COALESCE(ua.nombre, up.nombre, '') AS usuario
FROM gestion_causa gc
JOIN gestion_arbol_estado ea ON ea.id = gc.arbol_estado_id
LEFT JOIN causa c ON c.id = gc.causa_id
LEFT JOIN tribunal t ON t.id = c.tribunal_id
LEFT JOIN usuario ua ON ua.id = gc.autor_id
LEFT JOIN usuario up ON up.id = COALESCE(gc.procurador_id, c.procurador_id)
WHERE gc.cliente_id = %(cliente)s
"""

# Operaciones que existen en el CRM, con o sin gestiones: ficha del deudor + historial de juicio (Tanner) y
# causas de la plataforma judicial con N° de operacion Forum (LBxxxxxx) en gestion_causa.
_OPERACIONES_CRM_SQL = """
SELECT DISTINCT CAST(OP AS varchar(50)) AS op, ROL AS rol
FROM dbo.vw_consulta_informacion_deudores_Reporte
WHERE MANDANTE = 'TANNER'
UNION
SELECT DISTINCT CAST([NUMERO OPERACION] AS varchar(50)), ROL
FROM vw_histo_juicio_Reporte
WHERE MANDANTE = 'TANNER'
"""

# Causa del PJUD -> operacion Forum. Un exhorto (E-) no tiene gestiones propias: toma la operacion y el ROL de su
# causa de origen (causa_origen_id), que es con la que figura en la plataforma.
_OPERACIONES_FORUM_SQL = """
WITH ops AS (
    SELECT causa_id, MIN(TRIM(op)) AS op
    FROM gestion_causa
    WHERE cliente_id = %(cliente)s AND COALESCE(TRIM(op), '') <> ''
    GROUP BY causa_id
)
SELECT c.id AS causa_id, COALESCE(o.op, oo.op) AS op, CASE WHEN o.op IS NOT NULL THEN c.rol ELSE co.rol END AS rol
FROM causa c
LEFT JOIN ops o ON o.causa_id = c.id
LEFT JOIN causa co ON co.id = c.causa_origen_id
LEFT JOIN ops oo ON oo.causa_id = co.id
WHERE c.cliente_id = %(cliente)s
  AND COALESCE(o.op, oo.op) IS NOT NULL
"""


def _texto(valor) -> str:
    """Mayusculas, sin tildes ni espacios de mas: los arboles de estados no escriben igual los acentos."""
    sin_tildes = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode()
    return " ".join(sin_tildes.upper().split())


def _pagare(valor) -> str:
    texto = str(valor or "").strip()
    return str(int(texto)) if texto.isdigit() else texto.upper()


def _fecha(valor) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or "").strip()[:10]
    try:
        return date.fromisoformat(texto) if texto else None
    except ValueError:
        return None


def _variable_crm(subestado) -> str | None:
    texto = _texto(subestado)
    if texto in _NOTIFICACIONES:
        return "notificaciones"
    if texto.startswith("EMBARGO ") and texto != "EMBARGO FRUSTRADO":
        return "embargos"
    if texto == "ENCARGA INCAUTACION RECEPTOR":
        return "oficios"
    if texto in _INCAUTACIONES:
        return "incautaciones"
    return None


def _hitos_api(cartera: str) -> list[dict]:
    """Primer hito de cada pagare en toda la historia del cliente (distinct), por gestion."""
    filas = []
    for variable, (endpoint, extra) in ENDPOINTS_API.items():
        for hito in api_hitos.hitos(endpoint, {"cliente_id": CLIENTES_API[cartera], "distinct": True, **extra}):
            filas.append({
                "cartera": cartera,
                "variable": variable,
                "causa_id": hito.get("causa_id"),
                "pagare": _pagare(hito.get("numero_pagare")),
                "rol": _texto(hito.get("rol")),
                "tribunal": hito.get("tribunal_nombre") or "",
                "procurador_id": hito.get("procurador_id"),
                "fecha": _fecha(hito.get("fecha_tramite_1")),
                "diligencia": _fecha(hito.get("fecha_tramite_2")),
                "tramite": hito.get("desc_tramite") or "",
            })
    return filas


def _crm() -> list[dict]:
    """Gestiones del CRM (toda la historia) que equivalen a una gestion del PJUD."""
    filas = []
    for row in run_query_judicial(_CRM_SQL):
        variable = _variable_crm(row["subestado"])
        if variable:
            filas.append({**row, "variable": variable, "causa_id": None, "pagare": _pagare(row["op"]), "rol": _texto(row["rol"])})
    for row in run_query_forum(_FORUM_SQL, {"cliente": CLIENTES_API[FORUM]}):
        variable = _variable_crm(row["subestado"])
        if variable:
            filas.append({**row, "cartera": FORUM, "variable": variable, "pagare": _pagare(row["pagare"]), "rol": _texto(row["rol"])})
    return filas


def _operaciones_crm() -> dict:
    """Operaciones que existen en el CRM (aunque no tengan gestiones), en el formato de _indice."""
    filas = [{"cartera": "TANNER", "variable": "operacion", "pagare": _pagare(r["op"]), "rol": _texto(r["rol"])}
             for r in run_query_judicial(_OPERACIONES_CRM_SQL)]
    filas += [{"cartera": FORUM, "variable": "operacion", "causa_id": r["causa_id"], "op": r["op"], "rol": _texto(r["rol"])}
              for r in run_query_forum(_OPERACIONES_FORUM_SQL, {"cliente": CLIENTES_API[FORUM]})]
    return _indice(filas)


def _procuradores(ids: set) -> dict:
    """procurador_id de la API -> nombre en la plataforma judicial."""
    ids = sorted(i for i in ids if i is not None)
    if not ids:
        return {}
    return {r["id"]: r["nombre"] for r in run_query_forum("SELECT id, nombre FROM usuario WHERE id = ANY(%(ids)s)", {"ids": ids})}


def _claves(fila: dict) -> tuple:
    """Causa, operacion Forum (solo Forum: en Tanner la operacion es el pagare), pagare y rol."""
    op = fila.get("op") if fila["cartera"] == FORUM else None
    return (("causa", fila.get("causa_id")), ("op", _texto(op)), ("pagare", fila.get("pagare")), ("rol", fila.get("rol")))


def _indice(filas: list[dict]) -> dict:
    """(cartera, gestion) -> {clave: [filas]} con clave = causa, operacion, pagare o rol."""
    indice: dict = {}
    for fila in filas:
        claves = indice.setdefault((fila["cartera"], fila["variable"]), {})
        for clave in _claves(fila):
            if clave[1]:
                claves.setdefault(clave, []).append(fila)
    return indice


def _buscar(indice: dict, fila: dict) -> list[dict]:
    """Coincidencias por causa; si no hay, por operacion; si no hay, por pagare; si no hay, por rol."""
    claves = indice.get((fila["cartera"], fila["variable"]), {})
    for clave in _claves(fila):
        if clave[1] and clave in claves:
            return claves[clave]
    return []


def get_diferencias(periodo: str | None) -> dict:
    periodo = _resolve_period(periodo)
    desde, hasta = (date.fromisoformat(d) for d in _rango(periodo))

    hitos = []
    for cartera in CLIENTES_API:
        hitos += _guardado(("api_diferencias", cartera), lambda cartera=cartera: _hitos_api(cartera))
    crm = _guardado(("crm_diferencias",), _crm)
    indice_crm = _indice(crm)
    indice_api = _indice(hitos)
    operaciones = _guardado(("operaciones_crm",), _operaciones_crm)
    nombres = _procuradores({h["procurador_id"] for h in hitos})

    pjud = []
    for hito in hitos:
        if not hito["fecha"] or not desde <= hito["fecha"] < hasta:
            continue
        en_crm = _buscar(operaciones, {**hito, "variable": "operacion"})
        # N° de operacion como figura en el CRM: en Forum es el LBxxxxxx de la plataforma; en Tanner, el pagare.
        hito = {**hito, "op": (en_crm[0].get("op") if en_crm and hito["cartera"] == FORUM else hito["pagare"])}
        desde_crm = min(d for d in (hito["fecha"], hito["diligencia"]) if d) - TOLERANCIA_CRM
        candidatas = [c for c in _buscar(indice_crm, hito) if _fecha(c["fecha"]) and _fecha(c["fecha"]) >= desde_crm]
        del_mes = [c for c in candidatas if desde <= _fecha(c["fecha"]) < hasta]
        if del_mes:
            estado, match = INGRESADA_MES, min(del_mes, key=lambda c: _fecha(c["fecha"]))
        elif candidatas:
            estado, match = INGRESADA_OTRO_MES, min(candidatas, key=lambda c: abs((_fecha(c["fecha"]) - hito["fecha"]).days))
        elif en_crm:
            estado, match = NO_INGRESADA, None
        else:
            estado, match = SIN_OPERACION, None
        # ROL con que figura la operacion en el CRM: puede no ser el del PJUD (exhorto E- en el PJUD, causa C- en el CRM).
        roles_crm = [match["rol"]] if match and match.get("rol") else [o["rol"] for o in en_crm if o.get("rol")]
        pjud.append({
            **hito,
            "procurador": nombres.get(hito["procurador_id"]) or (f"PROCURADOR {hito['procurador_id']}" if hito["procurador_id"] else "SIN PROCURADOR"),
            "estado": estado,
            "crm_rol": ", ".join(sorted(set(roles_crm))),
            "crm_fecha": _fecha(match["fecha"]) if match else None,
            "crm_registro": _fecha(match["registro"]) if match else None,
            "crm_usuario": (match["usuario"] or "") if match else "",
            "crm_subestado": (match["subestado"] or "") if match else "",
        })

    # Gestiones que la productividad cuenta en el mes y no tienen hito en el PJUD (en toda su historia).
    solo_crm = []
    for gestion in _gestiones(periodo)[0]:
        if gestion["cartera"] not in CLIENTES_API or gestion["variable"] not in ENDPOINTS_API:
            continue
        fila = {**gestion, "pagare": _pagare(gestion["op"]), "rol": _texto(gestion.get("rol"))}
        if not _buscar(indice_api, fila):
            solo_crm.append(fila)

    return {"periodo": periodo, "pjud": pjud, "solo_crm": solo_crm}


# ---------------------------------------------------------------- Excel
# Informe para cualquier lector: una hoja con las gestiones que aparecen en el PJUD en el mes y que no se
# ingresaron en el CRM, con un titulo que explica que es cada fila.

GESTION_SINGULAR = {"notificaciones": "Notificación", "embargos": "Embargo", "oficios": "Oficio", "incautaciones": "Incautación"}
MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
COLUMNAS = (("MANDANTE", 14), ("N° OPERACIÓN", 16), ("ROL EN PJUD", 16), ("ROL EN CRM", 16), ("TRIBUNAL", 38),
            ("GESTIÓN", 15), ("FECHA EN PJUD", 14), ("PROCURADOR", 34))
COL_FECHA = 7


def _no_ingresadas(datos: dict) -> list[dict]:
    return sorted(
        (f for f in datos["pjud"] if f["estado"] == NO_INGRESADA),
        key=lambda f: (list(CLIENTES_API).index(f["cartera"]), f["procurador"], AUTOMATICAS.index(f["variable"]), f["fecha"] or date.min),
    )


def build_excel(periodo: str | None) -> tuple:
    datos = get_diferencias(periodo)
    mes = date.fromisoformat(datos["periodo"] + "-01")
    filas = _no_ingresadas(datos)

    wb = Workbook()
    ws = wb.active
    ws.title = "NO INGRESADAS EN CRM"
    ws.sheet_view.showGridLines = False
    ws.cell(row=1, column=1, value=f"Gestiones no ingresadas en el CRM - {MESES[mes.month - 1]} {mes.year}").font = TITULO
    ws.cell(row=2, column=1, value=(
        "Cada fila es una gestión que ya aparece en el Poder Judicial (PJUD) y que el procurador no registró en el CRM. "
        "Solo operaciones que existen en el CRM; el ROL en CRM es el de la causa con que figura ahí."
    ))
    ws.cell(row=3, column=1, value=f"Total: {len(filas)} gestiones (Tanner y Forum).")

    encabezado = 5
    for c, (titulo, ancho) in enumerate(COLUMNAS, start=1):
        celda(ws, encabezado, c, titulo, font=BLANCA, fill=AZUL)
        ws.column_dimensions[chr(64 + c)].width = ancho
    for r, f in enumerate(filas, start=encabezado + 1):
        valores = (CARTERAS.get(f["cartera"], f["cartera"]), f["op"], f["rol"], f["crm_rol"], f["tribunal"],
                   GESTION_SINGULAR[f["variable"]], f["fecha"], f["procurador"])
        for c, valor in enumerate(valores, start=1):
            celda(ws, r, c, valor, fmt=FECHA if c == COL_FECHA else None)
    if filas:
        ws.auto_filter.ref = f"A{encabezado}:{chr(64 + len(COLUMNAS))}{encabezado + len(filas)}"
    else:
        ws.cell(row=encabezado + 1, column=1, value="No hay gestiones pendientes de ingresar en el CRM este mes.")
    ws.freeze_panes = f"A{encabezado + 1}"
    return guardar(wb), f"Gestiones_no_ingresadas_CRM_{datos['periodo']}.xlsx"

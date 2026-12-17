"""Informes PDF (texto real, A4 horizontal) del KPI Operacional y de Contactabilidad Itau Vencida.

Se arman con reportlab a partir de los mismos datos que muestra la pagina (el dashboard ya calculado), con graficos
(reporte_graficos.py) y tablas que nunca se cortan por la mitad, encabezado con titulo y filtros, y numero de pagina
en cada hoja.
"""
from __future__ import annotations

from datetime import date
from io import BytesIO

from reportlab.graphics.charts.legends import Legend
from reportlab.graphics.charts.linecharts import HorizontalLineChart
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate, CondPageBreak, Frame, KeepTogether, PageTemplate, Paragraph, Spacer, Table, TableStyle,
)

from services import reporte_graficos as graf

# ------------------------------------------------------------
# Estilo
# ------------------------------------------------------------
AZUL = colors.HexColor("#153b68")
GRIS = colors.HexColor("#6b7686")
LINEA = colors.HexColor("#dfe4ea")
FONDO_CAB = colors.HexColor("#eef2f7")
FONDO_ACTUAL = colors.HexColor("#f4f8fd")
VERDE = colors.HexColor("#1e7b45")
ROJO = colors.HexColor("#b3261e")
COLOR_ACTUAL = colors.HexColor("#1f5fae")
COLOR_ANTERIOR = colors.HexColor("#9aa7b6")

MESES = ("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre",
         "Noviembre", "Diciembre")

_base = getSampleStyleSheet()
TITULO = ParagraphStyle("titulo", parent=_base["Title"], fontSize=17, leading=21, textColor=AZUL, alignment=0, spaceAfter=2)
SUB = ParagraphStyle("sub", parent=_base["Normal"], fontSize=9, leading=12, textColor=GRIS)
SECCION = ParagraphStyle("seccion", parent=_base["Heading2"], fontSize=12, leading=15, textColor=AZUL, spaceBefore=8, spaceAfter=1)
DESC = ParagraphStyle("desc", parent=_base["Normal"], fontSize=8, leading=10, textColor=GRIS, spaceAfter=4)
CELDA = ParagraphStyle("celda", parent=_base["Normal"], fontSize=8, leading=10)
CELDA_DER = ParagraphStyle("celda_der", parent=CELDA, alignment=TA_RIGHT)
NOTA = ParagraphStyle("nota", parent=_base["Normal"], fontSize=8, leading=10, textColor=colors.HexColor("#7a5200"),
                      backColor=colors.HexColor("#fff6e0"), borderPadding=4, spaceBefore=9, spaceAfter=6, leftIndent=4, rightIndent=4)


# ------------------------------------------------------------
# Formato (igual que la pagina)
# ------------------------------------------------------------
def _nf(value: float, digits: int = 0) -> str:
    texto = f"{value:,.{digits}f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def f_int(v) -> str:
    return "-" if v is None else _nf(round(float(v)))


def f_mm(v) -> str:
    if v is None:
        return "-"
    millones = float(v) / 1e6
    return f"${_nf(millones, 0 if abs(millones) >= 1000 else 1)} MM"


def f_pct(v) -> str:
    return "-" if v is None else f"{_nf(float(v) * 100, 1)}%"


def f_dec(v) -> str:
    return "-" if v is None else _nf(float(v), 1)


FORMATO = {"int": f_int, "money": f_mm, "pct": f_pct, "dec": f_dec}


def f_delta(delta, tipo: str) -> str:
    if delta is None:
        return "-"
    valor = float(delta) * 100
    signo = "+" if valor >= 0.05 else "-" if valor <= -0.05 else ""
    return f"{signo}{_nf(abs(valor), 1)}{' pp' if tipo == 'pp' else '%'}"


def _color_delta(delta, tipo: str, sentido: int):
    """Verde si mejora, rojo si empeora (bajo 0,5 pp o 1% se considera estable)."""
    if delta is None or not sentido:
        return None
    if abs(delta) < (0.005 if tipo == "pp" else 0.01):
        return None
    return VERDE if delta * sentido > 0 else ROJO


def mes_nombre(periodo: str) -> str:
    return MESES[int(periodo[5:7]) - 1]


def mes_corto(periodo: str) -> str:
    return f"{mes_nombre(periodo)[:3]} {periodo[2:4]}"


def fecha_corta(iso: str | None) -> str:
    if not iso:
        return ""
    y, m, d = str(iso)[:10].split("-")
    return f"{d}/{m}/{y}"


def _p(texto, estilo=CELDA) -> Paragraph:
    return Paragraph(str(texto), estilo)


# ------------------------------------------------------------
# Documento
# ------------------------------------------------------------
def _documento(titulo: str, subtitulo: str, historia: list) -> bytes:
    buffer = BytesIO()
    ancho, alto = landscape(A4)
    margen = 12 * mm
    generado = date.today().strftime("%d/%m/%Y")

    def encabezado(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica-Bold", 9)
        canvas.setFillColor(AZUL)
        canvas.drawString(margen, alto - 8 * mm, titulo)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(GRIS)
        canvas.drawRightString(ancho - margen, alto - 8 * mm, f"Generado el {generado}")
        canvas.setStrokeColor(LINEA)
        canvas.line(margen, alto - 10 * mm, ancho - margen, alto - 10 * mm)
        canvas.drawString(margen, 7 * mm, subtitulo[:180])
        canvas.drawRightString(ancho - margen, 7 * mm, f"Página {doc.page}")
        canvas.restoreState()

    doc = BaseDocTemplate(
        buffer, pagesize=(ancho, alto), leftMargin=margen, rightMargin=margen, topMargin=14 * mm, bottomMargin=13 * mm,
        title=titulo, author="Nexus",
    )
    marco = Frame(margen, 13 * mm, ancho - 2 * margen, alto - 27 * mm, id="contenido", showBoundary=0,
                  leftPadding=0, rightPadding=0)
    doc.addPageTemplates([PageTemplate(id="hoja", frames=[marco], onPage=encabezado)])
    doc.build(historia)
    return buffer.getvalue()


def _tabla(filas: list[list], anchos: list[float], cabeceras: int = 1, estilos: list | None = None,
           columna_actual: int | None = None) -> Table:
    tabla = Table(filas, colWidths=anchos, repeatRows=cabeceras, hAlign="LEFT")
    estilo = [
        ("FONT", (0, 0), (-1, cabeceras - 1), "Helvetica-Bold", 8),
        ("FONT", (0, cabeceras), (-1, -1), "Helvetica", 8),
        ("BACKGROUND", (0, 0), (-1, cabeceras - 1), FONDO_CAB),
        ("TEXTCOLOR", (0, 0), (-1, cabeceras - 1), AZUL),
        ("LINEBELOW", (0, 0), (-1, -1), 0.4, LINEA),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    if columna_actual is not None:
        estilo += [
            ("BACKGROUND", (columna_actual, cabeceras), (columna_actual, -1), FONDO_ACTUAL),
            ("FONT", (columna_actual, cabeceras), (columna_actual, -1), "Helvetica-Bold", 8),
        ]
    tabla.setStyle(TableStyle(estilo + (estilos or [])))
    return tabla


def _bloque(titulo: str, descripcion: str, contenido: list) -> KeepTogether:
    """Titulo + tabla juntos en la misma hoja (si la tabla es mas alta que una hoja, se reparte por filas)."""
    return KeepTogether([Paragraph(titulo, SECCION), Paragraph(descripcion, DESC), *contenido])


# ------------------------------------------------------------
# KPI Operacional
# ------------------------------------------------------------
# Todas las cifras, en la tabla del final (los graficos muestran las principales).
# (clave, nombre, sentido: 1 subir es mejor, -1 bajar es mejor, 0 neutro)
SECCIONES_KPI = [
    ("Cartera asignada", [
        ("casos", "Casos asignados (RUT únicos)", 0),
        ("operaciones", "Operaciones asignadas", 0),
        ("saldo", "Saldo asignado", 0),
    ]),
    ("Gestión y contacto", [
        ("cobertura", "Cobertura de gestión", 1),
        ("gestionados", "Clientes gestionados", 1),
        ("sin_gestion", "% sin gestión", -1),
        ("no_gestionados", "Clientes sin gestión", -1),
        ("contactabilidad", "Contactabilidad (titular / gestionados)", 1),
        ("contacto_directo", "Contacto directo (titular)", 1),
        ("contacto_indirecto", "Contacto indirecto (tercero)", 0),
        ("sin_contacto", "Gestionados sin contacto", -1),
        ("avance_alcance", "Alcance de contacto", 1),
        ("contactables_pendientes", "Por contactar (con histórico titular)", -1),
        ("intensidad", "Intensidad de gestión (gestiones por cliente)", 1),
    ]),
    ("Recuperación", [
        ("pagos", "Pagos recuperados", 1),
        ("recuperacion", "% de recuperación", 1),
    ]),
    ("Compromisos de pago", [
        ("compromisos", "Compromisos generados", 1),
        ("monto_comprometido", "Monto comprometido", 1),
        ("cumplidos", "Cumplidos", 1),
        ("pendientes", "Pendientes (aún no vencen)", 0),
        ("incumplidos", "Incumplidos", -1),
        ("pct_cumplidos", "% cumplidos", 1),
        ("pct_incumplidos", "% incumplidos", -1),
        ("clientes_promesa", "Clientes con promesa", 1),
        ("clientes_promesa_cumplida", "Clientes con promesa cumplida", 1),
        ("pct_clientes_promesa_cumplida", "% clientes con promesa cumplida", 1),
    ]),
]
# Alcance de contacto: los meses anteriores van completos (no al corte equivalente).
SIN_CORTE = {"avance_alcance", "contactables_pendientes"}


def _ref_texto(mes: dict | None) -> str:
    if not mes:
        return "el mes anterior"
    nombre = mes_nombre(mes["periodo"])
    if mes.get("corte_equivalente_varios"):
        return f"{nombre} a la misma altura de los datos de cada mandante"
    if not mes.get("corte_equivalente") or mes["corte_equivalente"] == mes.get("corte"):
        return f"el cierre de {nombre}"
    return f"{nombre} a {mes['dias_habiles_restantes']} días hábiles del cierre ({fecha_corta(mes['corte_equivalente'])[:5]})"


def _ref_corta(mes: dict | None, al_cierre: bool = False) -> str:
    """Contra que se compara, para las tarjetas: 'noviembre al 16-11' o 'el cierre de noviembre'."""
    if not mes:
        return "el mes anterior"
    nombre = mes_nombre(mes["periodo"]).lower()
    if not al_cierre and mes.get("corte_equivalente_varios"):
        return f"{nombre} a la misma altura"
    if al_cierre or not mes.get("corte_equivalente") or mes["corte_equivalente"] == mes.get("corte"):
        return f"el cierre de {nombre}"
    return f"{nombre} al {fecha_corta(mes['corte_equivalente'])[:5].replace('/', '-')}"


def _variacion(delta, tipo: str, sentido: int, ref: str) -> graf.Variacion:
    """Direccion y lectura de la variacion, con los mismos umbrales que la pagina (trend y verdict)."""
    if delta is None:
        return graf.Variacion("", "none", "neutral", "sin mes anterior para comparar")
    texto = f_delta(delta, tipo)
    if abs(delta) < (0.005 if tipo == "pp" else 0.01):
        return graf.Variacion(texto, "flat", "neutral", f"igual que {ref}")
    direccion = "up" if delta > 0 else "down"
    if not sentido:
        return graf.Variacion(texto, direccion, "neutral", f"{'más' if delta > 0 else 'menos'} que {ref}")
    mejor = delta * sentido > 0
    return graf.Variacion(texto, direccion, "good" if mejor else "bad", f"{'mejor' if mejor else 'peor'} que {ref}")


def _corto(valor, tipo: str) -> str:
    """Valor sobre la columna: los montos van en MM$ sin simbolo, para que quepan."""
    return f_mm(valor).removeprefix("$").removesuffix(" MM") if tipo == "money" else FORMATO[tipo](valor)


def _tarjeta(data: dict, clave: str, titulo: str, ayuda: str, sentido: int = 1, nota: str = "", clave2: str = "",
             series: tuple[str, str] | None = None) -> graf.Tarjeta | None:
    kpi = data["kpis"].get(clave)
    if not kpi:
        return None
    kpi2 = data["kpis"].get(clave2) if clave2 else None
    meses, fmt, tipo = data["meses"], FORMATO[kpi["tipo"]], kpi["tipo"]
    anterior = meses[1] if len(meses) > 1 else None
    notas = []
    cierre = kpi["valores_cierre"][1] if anterior and len(kpi["valores_cierre"]) > 1 else None
    if cierre is not None and anterior.get("corte_equivalente") != anterior.get("corte") and cierre != kpi["valores"][1]:
        notas.append(f"Cierre de {mes_nombre(anterior['periodo']).lower()}: {fmt(cierre)}")
    if nota:
        notas.append(nota)
    columnas = [
        graf.Columna(mes_corto(meses[i]["periodo"]), kpi["valores"][i], _corto(kpi["valores"][i], tipo),
                     kpi2["valores"][i] if kpi2 else None, _corto(kpi2["valores"][i], kpi2["tipo"]) if kpi2 else "")
        for i in reversed(range(len(meses)))
    ]
    return graf.Tarjeta(titulo, ayuda + (" En millones de pesos." if tipo == "money" else ""), fmt(kpi["valores"][0]),
                        _variacion(kpi["delta"], kpi["delta_tipo"], sentido, _ref_corta(anterior, clave in SIN_CORTE)),
                        columnas, notas, series if kpi2 else None)


def _seccion(num: int, titulo: str, descripcion: str, tarjetas: list, por_fila: int = 3, extra=None) -> list:
    """Titulo y graficos de una seccion, juntos en la misma hoja: si no caben en lo que queda, empieza en otra."""
    tarjetas = [t for t in tarjetas if t]
    filas = [graf.FilaTarjetas(tarjetas[i:i + por_fila], por_fila) for i in range(0, len(tarjetas), por_fila)]
    bloques = filas + ([extra] if extra else [])
    piezas = [Paragraph(f"{num}. {titulo}", SECCION), Paragraph(descripcion, DESC)]
    for i, bloque in enumerate(bloques):
        piezas += ([Spacer(1, graf.SEPARACION)] if i else []) + [bloque]
    alto = sum(b.alto for b in bloques) + graf.SEPARACION * (len(bloques) - 1) + 16 * mm
    return [CondPageBreak(alto), KeepTogether(piezas)]


def _secciones_graficas(data: dict, detalle: list) -> list:
    """Las cuatro secciones. detalle (por mandante o tramo, son pagos y recuperacion) va despues de Recuperacion."""
    kpis = data["kpis"]
    v0 = lambda clave: (kpis.get(clave) or {}).get("valores", [None])[0]  # noqa: E731
    tarjeta = lambda *a, **k: _tarjeta(data, *a, **k)  # noqa: E731

    historia = _seccion(1, "Cartera asignada", "Cuántos clientes y cuánta deuda nos entregaron para gestionar en el mes.", [
        tarjeta("casos", "Casos asignados", "Clientes (RUT únicos) asignados y total de operaciones.", 0,
                clave2="operaciones", series=("RUT únicos", "Operaciones"),
                nota=f"{f_int(v0('operaciones'))} operaciones"),
        tarjeta("saldo", "Saldo asignado", "Deuda total asignada.", 0),
    ], por_fila=2)

    tipos = list(reversed(data.get("tipos_contacto") or []))
    historia += _seccion(2, "Gestión y contacto", "A cuántos clientes llegamos y con cuántos hablamos directamente.", [
        tarjeta("cobertura", "Cobertura de gestión", "De cada 100 clientes asignados, cuántos tuvieron al menos una gestión.",
                nota=f"{f_int(v0('gestionados'))} clientes gestionados"),
        tarjeta("sin_gestion", "% sin gestión", "De cada 100 clientes asignados, cuántos no tuvieron gestión en el mes.", -1,
                nota=f"{f_int(v0('no_gestionados'))} clientes sin gestión"),
        tarjeta("contactabilidad", "Contactabilidad", "De cada 100 clientes gestionados, con cuántos hablamos (titular).",
                nota=f"{f_int(v0('contacto_directo'))} clientes"),
        tarjeta("avance_alcance", "Alcance de contacto",
                "De los asignados que contestaron en los últimos 3 meses, cuántos ya contactamos este mes."),
        tarjeta("contactables_pendientes", "Por contactar (con histórico)",
                "Asignados que contestaron en los últimos 3 meses y aún no contactamos este mes.", -1,
                nota=f"de {f_int(v0('contactables'))} con contacto titular reciente" if v0("contactables") else ""),
        tarjeta("intensidad", "Intensidad de gestión", "Promedio de gestiones por cliente."),
    ], extra=graf.BarrasApiladas(
        "Tipos de contacto", "Mejor contacto logrado con cada cliente gestionado.",
        [("Directo (titular)", graf.CONTACTO[0], True), ("Indirecto (tercero)", graf.CONTACTO[1], True),
         ("Sin contacto", graf.CONTACTO[2], False)],
        [(mes_corto(t["periodo"]), [t.get("directo"), t.get("indirecto"), t.get("sin_contacto")]) for t in tipos
         if t.get("gestionados")],
        "gestionados", (f_int, f_pct)))

    historia += _seccion(3, "Recuperación", "Cuánto pagaron los clientes y qué parte de la deuda asignada representa.", [
        tarjeta("pagos", "Pagos recuperados", "Monto pagado o contenido por los clientes asignados."),
        tarjeta("recuperacion", "% de recuperación", "Pagos recuperados divididos por el saldo asignado."),
    ], por_fila=2, extra=_proyeccion(data))
    historia += detalle

    meses = data["meses"]
    estados = [kpis.get(k) or {"valores": [None] * len(meses)} for k in ("cumplidos", "pendientes", "incumplidos")]
    historia += _seccion(4, "Compromisos de pago", "Promesas de pago que hicieron los clientes y si las cumplieron.", [
        tarjeta("compromisos", "Compromisos generados", "Promesas de pago registradas en el mes.",
                nota=f"{f_int(v0('pendientes'))} aún no vencen"),
        tarjeta("monto_comprometido", "Monto comprometido", "Lo que los clientes prometieron pagar."),
        tarjeta("pct_cumplidos", "% cumplidos", "De los compromisos generados, cuántos se pagaron.",
                nota=f"{f_int(v0('cumplidos'))} cumplidos"),
        tarjeta("clientes_promesa", "Clientes con promesa", "Clientes con al menos una promesa de pago en el mes.",
                nota=f"{f_pct(v0('pct_clientes_promesa'))} de los asignados" if v0("pct_clientes_promesa") is not None else ""),
        tarjeta("pct_clientes_promesa_cumplida", "% clientes con promesa cumplida",
                "De los clientes con promesa, cuántos pagaron al menos una.",
                nota=f"{f_int(v0('clientes_promesa_cumplida'))} clientes"),
        tarjeta("pct_incumplidos", "% incumplidos", "De los compromisos generados, cuántos vencieron sin pago.", -1,
                nota=f"{f_int(v0('incumplidos'))} incumplidos"),
    ], extra=graf.BarrasApiladas(
        "Estado de los compromisos", "Cumplido: el cliente pagó. Incumplido: venció sin pago. Pendiente: aún no vence.",
        [("Cumplidos", graf.COMPROMISO[0], True), ("Pendientes", graf.COMPROMISO[1], False),
         ("Incumplidos", graf.COMPROMISO[2], True)],
        [(mes_corto(meses[i]["periodo"]), [e["valores"][i] for e in estados]) for i in reversed(range(len(meses)))
         if any(e["valores"][i] for e in estados)],
        "compromisos", (f_int, f_pct)))
    return historia


def _proyeccion(data: dict):
    """Grafico de la proyeccion de cierre; un parrafo si no hay (mes cerrado o sin historial)."""
    proy = data.get("proyeccion")
    if not proy or proy.get("proyeccion") is None:
        texto = ("Proyección de cierre: sin historial de compromisos para proyectar con estos filtros." if proy
                 else "El mes mostrado ya cerró: no hay proyección de cierre.")
        parrafo = Paragraph(texto, DESC)
        parrafo.alto = 6 * mm
        return parrafo
    anterior = mes_nombre(data["meses"][1]["periodo"]).lower() if len(data["meses"]) > 1 else "mes anterior"
    tasa = [mes_nombre(p)[:3].lower() for p in reversed(proy.get("tasa_meses") or [])]
    cierre = proy.get("cierre_anterior")
    return graf.Proyeccion(
        "Proyección de cierre de pagos",
        "Cuánto se espera cerrar a fin de mes si los compromisos pendientes se cumplen como en los últimos meses.",
        f_mm(proy["proyeccion"]),
        _variacion(proy.get("delta_vs_cierre_anterior"), "pct", 1, f"el cierre de {anterior}"),
        proy.get("pagos_hoy") or 0, proy.get("aporte_tubo") or 0, cierre,
        f"Cierre de {anterior}: {f_mm(cierre)}",
        [
            ("Pagos a hoy", "", f_mm(proy.get("pagos_hoy"))),
            ("Compromisos pendientes", f"{f_int(proy.get('tubo_n'))} que vencen hasta el {fecha_corta(proy.get('fin_mes'))}",
             f_mm(proy.get("tubo_monto"))),
            ("× Cumplimiento en monto",
             f"{'promedio ' + ', '.join(tasa) + ': ' if tasa else ''}de cada $100 comprometidos, cuánto se pagó", f_pct(proy.get("tasa"))),
            ("= Aporte esperado de los compromisos", "", f"+ {f_mm(proy.get('aporte_tubo'))}"),
            ("Proyección de cierre",
             f"{f_pct(proy['recuperacion_proyectada'])} del saldo asignado" if proy.get("recuperacion_proyectada") is not None else "",
             f_mm(proy["proyeccion"])),
        ],
        "En carteras de contención los pagos suman el saldo completo de la operación contenida y los compromisos, solo el "
        "monto prometido: por eso su aporte suele verse chico.",
    )


def _tabla_resumen(data: dict) -> Table:
    """Los indicadores que mejor cuentan como va el mes, con su lectura (igual que el resumen de la pagina)."""
    anterior = data["meses"][1] if len(data["meses"]) > 1 else None
    filas_r = [(nombre, FORMATO[kpi["tipo"]](kpi["valores"][0]),
                _variacion(kpi["delta"], kpi["delta_tipo"], 1, _ref_corta(anterior, clave in SIN_CORTE)))
               for clave, nombre in (("pagos", "Pagos recuperados"), ("recuperacion", "Recuperación"),
                                     ("contactabilidad", "Contactabilidad"), ("avance_alcance", "Alcance de contacto"),
                                     ("cobertura", "Cobertura de gestión"), ("pct_cumplidos", "Compromisos cumplidos"))
               if (kpi := data["kpis"].get(clave))]
    proy = data.get("proyeccion") or {}
    if proy.get("proyeccion") is not None:
        filas_r.insert(1, ("Proyección de cierre", f_mm(proy["proyeccion"]),
                           _variacion(proy.get("delta_vs_cierre_anterior"), "pct", 1, _ref_corta(anterior, True))))
    filas = [["Indicador", "Hoy", "", "Variación", "Lectura"]]
    estilos = [("ALIGN", (4, 0), (4, -1), "LEFT"), ("LEFTPADDING", (4, 0), (4, -1), 14), ("ALIGN", (2, 0), (2, -1), "RIGHT"),
               ("FONT", (1, 1), (1, -1), "Helvetica-Bold", 9), ("FONT", (3, 1), (3, -1), "Helvetica-Bold", 8)]
    for nombre, valor, v in filas_r:
        filas.append([nombre, valor, graf.Flecha(v.direccion, v.calidad) if v.direccion != "none" else "", v.texto or "-",
                      v.lectura[0].upper() + v.lectura[1:]])
        estilos.append(("TEXTCOLOR", (3, len(filas) - 1), (3, len(filas) - 1), graf.CALIDAD[v.calidad][0]))
    return _tabla(filas, [66 * mm, 40 * mm, 12 * mm, 26 * mm, 129 * mm], estilos=estilos)


def _tabla_cifras(data: dict) -> Table:
    """Todos los indicadores en una tabla, agrupados por seccion."""
    meses = data["meses"]
    orden = list(range(len(meses)))[::-1]  # del mas antiguo al actual
    anterior = mes_nombre(meses[1]["periodo"]).lower() if len(meses) > 1 else "mes anterior"
    cab = ["Indicador", *[mes_corto(meses[i]["periodo"]) + (" (en curso)" if i == 0 and not data.get("mes_anterior") else "") for i in orden],
           "Variación", f"Cierre {anterior}"]
    filas, estilos = [cab], [("TOPPADDING", (0, 1), (-1, -1), 1.6), ("BOTTOMPADDING", (0, 1), (-1, -1), 2.2)]
    for seccion, items in SECCIONES_KPI:
        filas.append([seccion, *[""] * (len(cab) - 1)])
        fila = len(filas) - 1
        estilos += [("FONT", (0, fila), (-1, fila), "Helvetica-Bold", 8), ("TEXTCOLOR", (0, fila), (-1, fila), AZUL),
                    ("BACKGROUND", (0, fila), (-1, fila), colors.white), ("TOPPADDING", (0, fila), (-1, fila), 4)]
        for clave, nombre, sentido in items:
            kpi = data["kpis"].get(clave)
            if not kpi:
                continue
            fmt = FORMATO[kpi["tipo"]]
            cierre = kpi["valores_cierre"][1] if len(kpi["valores_cierre"]) > 1 else None
            valores = [fmt(kpi["valores"][i]) for i in orden]
            if clave in ("contacto_directo", "contacto_indirecto", "sin_contacto"):
                # Con su % de los gestionados: en el grafico, los tramos muy chicos no alcanzan a llevarlo.
                gestionados = data["kpis"]["gestionados"]["valores"]
                valores = [f"{v} ({f_pct(kpi['valores'][i] / gestionados[i])})" if gestionados[i] and kpi["valores"][i] is not None
                           else v for v, i in zip(valores, orden)]
            filas.append([f"   {nombre}", *valores, f_delta(kpi["delta"], kpi["delta_tipo"]),
                          fmt(cierre)])
            color = _color_delta(kpi["delta"], kpi["delta_tipo"], sentido)
            if color is not None:
                estilos.append(("TEXTCOLOR", (len(cab) - 2, len(filas) - 1), (len(cab) - 2, len(filas) - 1), color))
    n_meses = len(orden)
    return _tabla(filas, [85 * mm, *[32 * mm] * n_meses, 28 * mm, 32 * mm], estilos=estilos, columna_actual=n_meses)


def _tabla_segmentos(data: dict, etiqueta: str, con_mandante: bool, pagos_hasta: dict | None) -> Table | Paragraph:
    segmentos = data.get("segmentos") or []
    meses = data["meses"]
    if not segmentos:
        return Paragraph("Sin asignación para los filtros seleccionados.", DESC)
    actual = meses[0]["periodo"]
    anterior = meses[1]["periodo"] if len(meses) > 1 else None
    corto = mes_corto(anterior).lower() if anterior else ""
    # Por mandante: hasta que dia llegan los pagos de cada uno (no todos los archivos llegan el mismo dia).
    con_fecha = bool(pagos_hasta) and not con_mandante
    filas = [[etiqueta, "Casos", "Saldo asignado", "Pagos", *(["Pagos al"] if con_fecha else []),
              f"Pagos vs {corto}", "% recuperación", f"Recup. vs {corto}"]]
    estilos = []
    for s in segmentos:
        cur = s["meses"].get(actual) or {}
        prev = s["meses"].get(anterior) or {} if anterior else {}
        d_pagos = (cur.get("pagos") or 0) / prev["pagos"] - 1 if prev.get("pagos") else None
        d_recup = (cur["recuperacion"] - prev["recuperacion"]
                   if cur.get("recuperacion") is not None and prev.get("recuperacion") is not None else None)
        nombre = (s.get("tramo") or s.get("cartera")) if con_mandante else s.get("mandante")
        if con_mandante and s.get("cartera") and s.get("tramo") and s["tramo"] != s["cartera"]:
            nombre = f"{nombre} <font color='#6b7686'>({s['cartera']})</font>"
        hasta = (pagos_hasta or {}).get(s.get("mandante"))
        filas.append([_p(nombre or "-"), f_int(cur.get("casos")), f_mm(cur.get("saldo")), f_mm(cur.get("pagos")),
                      *([fecha_corta(hasta.isoformat())[:5] if hasta else "-"] if con_fecha else []),
                      f_delta(d_pagos, "pct"), f_pct(cur.get("recuperacion")), f_delta(d_recup, "pp")])
        fila = len(filas) - 1
        extra = 1 if con_fecha else 0
        for col, delta, tipo in ((4 + extra, d_pagos, "pct"), (6 + extra, d_recup, "pp")):
            color = _color_delta(delta, tipo, 1)
            if color is not None:
                estilos.append(("TEXTCOLOR", (col, fila), (col, fila), color))
    anchos = [24 * mm, 36 * mm, 36 * mm, *([22 * mm] if con_fecha else []), 30 * mm, 30 * mm, 30 * mm]
    anchos.insert(0, 273 * mm - sum(anchos))  # ocupa todo el ancho, como los graficos
    return _tabla(filas, anchos, estilos=estilos)


def _texto_datos_al(datos_al: dict | None, con_mandante: bool) -> str:
    """' · pagos al 15/12/2026 · gestiones al 15/12/2026', con el rango si cada mandante llega a un dia distinto."""
    partes = []
    for clave in ("pagos", "gestiones"):
        fechas = sorted({d[clave] for d in (datos_al or {}).values() if d.get(clave)})
        if len(fechas) == 1:
            partes.append(f"{clave} al {fecha_corta(fechas[0])}")
        elif fechas:
            detalle = " (ver detalle por mandante)" if clave == "pagos" and not con_mandante else ""
            partes.append(f"{clave} del {fecha_corta(fechas[0])[:5]} al {fecha_corta(fechas[-1])[:5]} según mandante{detalle}")
    return "".join(f" · {p}" for p in partes)


def kpi_operacional_pdf(data: dict, alcance: str, etiqueta_tramo: str = "Tramo") -> bytes:
    """Informe del KPI Operacional a partir del dashboard (kpi_foto.get_dashboard). datos_al del dashboard: hasta
    que dia llegan los pagos y las gestiones de cada mandante en el mes en curso."""
    datos_al = data.get("datos_al") or {}
    pagos_hasta = {m: date.fromisoformat(d["pagos"]) for m, d in datos_al.items() if d.get("pagos")}
    meses = data.get("meses") or []
    mandante = data.get("filtros", {}).get("mandante") or []
    con_mandante = len(mandante) == 1
    titulo = f"KPI Operacional · {', '.join(mandante) or 'Todos los mandantes'}"
    historia: list = [Paragraph(titulo, TITULO)]
    if not meses or data.get("vacio"):
        historia.append(Paragraph(f"Filtros: {alcance}", SUB))
        historia.append(Paragraph("No hay datos cargados para estos filtros.", DESC))
        return _documento(titulo, alcance, historia)

    actual = meses[0]
    ref = _ref_texto(meses[1] if len(meses) > 1 else None)
    restantes = data.get("dias_habiles_restantes")
    historia += [
        Paragraph(f"<b>Filtros:</b> {alcance}", SUB),
        Paragraph(
            f"<b>{mes_nombre(actual['periodo'])} {actual['periodo'][:4]}</b>"
            + _texto_datos_al(datos_al, con_mandante)
            + (f" · quedan {restantes} días hábiles" if restantes is not None else "")
            + ".",
            SUB,
        ),
    ]
    if data.get("mes_anterior"):
        historia.append(Paragraph(
            f"Se muestra {mes_nombre(actual['periodo'])}: aún no hay asignación cargada de "
            f"{mes_nombre(data.get('periodo_en_curso', actual['periodo']))} para estos filtros.", NOTA))
    sin_datos = [mes_nombre(m["periodo"]).lower() for m in reversed(meses) if not m.get("con_datos")]
    if sin_datos:
        historia.append(Paragraph(f"Ojo al comparar: no hay asignación cargada en {', '.join(sin_datos)}.", NOTA))

    con_anterior = len(meses) > 1 and bool(meses[1].get("con_datos"))
    comparado = (f"Comparado con {ref[0].lower() + ref[1:]}. En los gráficos, los meses anteriores van a esa misma altura."
                 if con_anterior else "Sin datos del mes anterior para comparar.")
    historia.append(_bloque(f"Resumen de {mes_nombre(actual['periodo']).lower()}",
                            comparado, [_tabla_resumen(data)]))
    etiqueta = etiqueta_tramo if con_mandante else "Mandante"
    historia += _secciones_graficas(data, [_bloque(f"Detalle por {etiqueta.lower()}",
                            (f"{mes_nombre(actual['periodo'])}, comparado con {ref[0].lower() + ref[1:]}." if con_anterior
                             else f"{mes_nombre(actual['periodo'])}."),
                            [_tabla_segmentos(data, etiqueta, con_mandante, pagos_hasta)])])
    historia.append(_bloque(
        "Todas las cifras",
        "Meses anteriores a la misma altura que los datos de hoy; Alcance de contacto y Por contactar los comparan "
        "completos, hasta el cierre.", [_tabla_cifras(data)]))
    return _documento(titulo, f"Filtros: {alcance}", historia)


# ------------------------------------------------------------
# Contactabilidad Itau Vencida
# ------------------------------------------------------------
def _grafico_evolucion(evolucion: dict) -> Drawing | None:
    rows = [r for r in evolucion.get("rows") or [] if r.get("actual") or r.get("anterior")]
    if not rows:
        return None
    actual = [(r["actual"] or {}).get("porcentaje_titular") for r in rows]
    anterior = [(r["anterior"] or {}).get("porcentaje_titular") for r in rows]
    dibujo = Drawing(260 * mm, 62 * mm)
    grafico = HorizontalLineChart()
    grafico.x, grafico.y = 14 * mm, 10 * mm
    grafico.width, grafico.height = 205 * mm, 48 * mm
    # Las series con huecos (dias sin dato) se cortan en None.
    grafico.data = [[v * 100 if v is not None else None for v in anterior], [v * 100 if v is not None else None for v in actual]]
    grafico.categoryAxis.categoryNames = [str(r["dias_habiles_cierre"]) for r in rows]
    grafico.categoryAxis.labels.fontSize = 6
    grafico.valueAxis.labels.fontSize = 7
    grafico.valueAxis.labelTextFormat = "%.0f%%"
    grafico.valueAxis.valueMin = 0
    grafico.lines[0].strokeColor = COLOR_ANTERIOR
    grafico.lines[1].strokeColor = COLOR_ACTUAL
    grafico.lines[0].strokeWidth = 1.2
    grafico.lines[1].strokeWidth = 1.8
    dibujo.add(grafico)
    leyenda = Legend()
    leyenda.x, leyenda.y = 224 * mm, 50 * mm
    leyenda.fontSize = 7
    leyenda.colorNamePairs = [
        (COLOR_ACTUAL, (evolucion.get("periodo_actual") or {}).get("etiqueta", "Actual")),
        (COLOR_ANTERIOR, (evolucion.get("periodo_anterior") or {}).get("etiqueta", "Anterior")),
    ]
    dibujo.add(leyenda)
    return dibujo


def contactabilidad_pdf(data: dict, filtros_texto: str) -> bytes:
    """Informe de Contactabilidad Itau Vencida a partir del dashboard (contactabilidad_itau_vencida_service)."""
    r = data.get("resumen") or {}
    periodo = data.get("periodo") or r.get("periodo") or ""
    titulo = f"Contactabilidad Itaú Vencida · {mes_nombre(periodo)} {periodo[:4]}" if periodo else "Contactabilidad Itaú Vencida"
    historia: list = [
        Paragraph(titulo, TITULO),
        Paragraph(f"Contención al <b>{fecha_corta(data.get('fecha_contencion'))}</b>.", SUB),
        Paragraph(f"<b>Filtros:</b> {filtros_texto}", SUB),
    ]

    resumen = [
        ["Indicador", "Valor", "Detalle"],
        ["Total gestiones", f_int(r.get("total_gestiones")), "todas (llamadas, discador, terreno, SMS, mail)"],
        ["Gestiones call", f_int(r.get("gestiones_call")),
         f"{f_int(r.get('clientes_call'))} clientes · {f_dec(r.get('recurrencia_call'))} por RUT"],
        ["Gestiones terreno", f_int(r.get("gestiones_terreno")),
         f"{f_int(r.get('clientes_terreno'))} clientes · {f_dec(r.get('recurrencia_terreno'))} por RUT"],
        ["Total casos", f_int(r.get("total_clientes")), "RUT de contención"],
        ["Intensidad promedio", f_dec(r.get("recurrencia")), "gestiones por RUT"],
        ["% Gestionado", f_pct(r.get("porcentaje_gestionado")), f"{f_int(r.get('clientes_gestionados'))} clientes"],
        ["% Contacto titular", f_pct(r.get("porcentaje_contacto_titular")), f"{f_int(r.get('contacto_titular'))} clientes"],
        ["% Contacto tercero", f_pct(r.get("porcentaje_contacto_tercero")), f"{f_int(r.get('contacto_tercero'))} clientes"],
        ["% Sin contacto", f_pct(r.get("porcentaje_sin_contacto")), f"{f_int(r.get('sin_contacto'))} clientes"],
        ["Sin gestión", f_int(r.get("sin_gestion")), f"{f_pct(r.get('porcentaje_sin_gestion'))} del total"],
        ["Casos con promesa", f_int(r.get("casos_promesa")), f"{f_pct(r.get('porcentaje_promesa'))} del total"],
        ["Promesas cumplidas", f_int(r.get("promesas_cumplidas")), f"{f_pct(r.get('porcentaje_promesa_cumplida'))} de las promesas"],
    ]
    historia.append(_bloque("Resumen", "Indicadores del período con los filtros aplicados.", [
        _tabla(resumen, [70 * mm, 35 * mm, 60 * mm], estilos=[("ALIGN", (2, 0), (2, -1), "LEFT")]),
    ]))

    tubo = [["Gestor", "Total casos", "Contacto titular", "% Titular", "Casos con promesa", "% Promesa",
             "Promesas cumplidas", "% Promesa cumplida"]]
    for row in (data.get("tubo") or {}).get("rows") or []:
        tubo.append([row.get("gestor"), f_int(row.get("casos_asignados")), f_int(row.get("casos_contacto_titular")),
                     f_pct(row.get("porcentaje_contacto_titular")), f_int(row.get("casos_promesa")),
                     f_pct(row.get("porcentaje_promesa")), f_int(row.get("promesas_cumplidas")),
                     f_pct(row.get("porcentaje_promesa_cumplida"))])
    historia.append(_bloque("Tubo de contactabilidad", "Casos, contacto titular y promesas por gestor.", [
        _tabla(tubo, [45 * mm, *[30 * mm] * 7]),
    ]))

    evolucion = data.get("evolucion") or {}
    grafico = _grafico_evolucion(evolucion)
    contenido = [grafico] if grafico else [Paragraph("Sin datos de evolución.", DESC)]
    historia.append(_bloque(
        "Evolución diaria · % Contacto titular vs mes anterior",
        "Porcentaje de casos con contacto titular cada día, alineado por días hábiles al cierre (0 = último día hábil).",
        contenido,
    ))
    filas = [["Días hábiles al cierre", "Fecha actual", "% titular actual", "Fecha mes anterior", "% titular anterior", "Diferencia"]]
    estilos = []
    for row in evolucion.get("rows") or []:
        a, b = row.get("actual") or {}, row.get("anterior") or {}
        if not a and not b:
            continue
        filas.append([str(row["dias_habiles_cierre"]), fecha_corta(a.get("fecha")) or "-", f_pct(a.get("porcentaje_titular")),
                      fecha_corta(b.get("fecha")) or "-", f_pct(b.get("porcentaje_titular")),
                      "-" if row.get("diferencia_pp") is None else f"{_nf(row['diferencia_pp'], 2)} pp"])
        dif = row.get("diferencia_pp")
        if dif:
            estilos.append(("TEXTCOLOR", (5, len(filas) - 1), (5, len(filas) - 1), VERDE if dif > 0 else ROJO))
    if len(filas) > 1:
        historia.append(Spacer(1, 4))
        historia.append(_tabla(filas, [40 * mm, 35 * mm, 35 * mm, 38 * mm, 38 * mm, 30 * mm], estilos=estilos))
    return _documento(titulo, f"Filtros: {filtros_texto}", historia)

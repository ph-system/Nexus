"""Graficos del informe PDF del KPI Operacional, dibujados como vectores (nitidos al imprimir y al ampliar).

Son los mismos de la pagina (KpiOperacionalPage.jsx), con sus colores: tarjeta con las columnas de los 4 meses, barra
apilada por mes y proyeccion de cierre. Cada pieza es un bloque de alto fijo: nunca se corta entre dos hojas. Reciben
los textos ya formateados; los formatos y las reglas estan en reporte_pdf.py.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import Flowable


def _c(valor: str):
    return colors.HexColor(valor)


# Colores de kpiOperacional.css
ACTUAL, ANTERIOR, SEGUNDA = _c("#2a78d6"), _c("#86b6ef"), _c("#e8830c")
CONTACTO = (_c("#184f95"), _c("#3987e5"), _c("#86b6ef"))  # directo, indirecto, sin contacto
COMPROMISO = (_c("#2a78d6"), _c("#eda100"), _c("#e34948"))  # cumplidos, pendientes, incumplidos
TEXTO, TEXTO_2, TENUE = _c("#1b1c1e"), _c("#4d4e52"), _c("#6f7075")
BORDE, DIVISOR = _c("#dcdfe4"), _c("#e9ebee")
# calidad -> (texto, fondo)
CALIDAD = {
    "good": (_c("#006300"), _c("#e8f5e8")),
    "bad": (_c("#b02a2a"), _c("#fcebea")),
    "neutral": (TEXTO_2, _c("#eef0f3")),
}

NORMAL, NEGRITA = "Helvetica", "Helvetica-Bold"
SEPARACION = 4 * mm  # entre tarjetas
RELLENO = 3.5 * mm  # dentro de la tarjeta
ALTO_TARJETA = 51 * mm
HUECO = 0.5 * mm  # entre marcas que se tocan


@dataclass
class Variacion:
    """Cambio contra el mes anterior: texto ('+3,2 pp'), direccion (up, down, flat, none), calidad y su lectura."""
    texto: str
    direccion: str
    calidad: str
    lectura: str


@dataclass
class Columna:
    mes: str
    valor: float | None
    texto: str
    valor2: float | None = None
    texto2: str = ""


@dataclass
class Tarjeta:
    titulo: str
    ayuda: str
    valor: str
    variacion: Variacion
    columnas: list[Columna]  # del mas antiguo al actual (el ultimo)
    notas: list[str] = field(default_factory=list)
    series: tuple[str, str] | None = None  # nombres, si hay segunda serie


def _lineas(canvas, texto: str, x: float, y: float, ancho: float, fuente=NORMAL, cuerpo=7.0, interlinea=8.4, color=TENUE,
            maximo: int = 9) -> float:
    """Escribe el texto repartido en lineas y devuelve la y bajo la ultima."""
    canvas.setFont(fuente, cuerpo)
    canvas.setFillColor(color)
    for linea in simpleSplit(texto, fuente, cuerpo, ancho)[:maximo]:
        canvas.drawString(x, y, linea)
        y -= interlinea
    return y


def _marco(canvas, x: float, y: float, ancho: float, alto: float) -> None:
    canvas.setFillColor(colors.white)
    canvas.setStrokeColor(BORDE)
    canvas.setLineWidth(0.6)
    canvas.roundRect(x, y, ancho, alto, 1.8 * mm, stroke=1, fill=1)


def flecha(canvas, direccion: str, x: float, y: float, color, lado: float = 4.2) -> float:
    """Triangulo arriba/abajo o signo igual (las fuentes del PDF no traen esos simbolos). Devuelve el ancho usado."""
    canvas.setFillColor(color)
    if direccion == "flat":
        canvas.rect(x, y + 0.9, lado, 0.9, stroke=0, fill=1)
        canvas.rect(x, y + 2.9, lado, 0.9, stroke=0, fill=1)
        return lado
    if direccion not in ("up", "down"):
        return 0
    base, punta = (y, y + lado) if direccion == "up" else (y + lado, y)
    trazo = canvas.beginPath()
    trazo.moveTo(x, base)
    trazo.lineTo(x + lado, base)
    trazo.lineTo(x + lado / 2, punta)
    trazo.close()
    canvas.drawPath(trazo, stroke=0, fill=1)
    return lado


def _variacion(canvas, v: Variacion, x: float, y: float, ancho: float) -> float:
    """Etiqueta con la variacion y, debajo, su lectura. Devuelve la y bajo el texto."""
    if v.direccion != "none":
        tinta, fondo = CALIDAD[v.calidad]
        largo = stringWidth(v.texto, NEGRITA, 8) + 14
        canvas.setFillColor(fondo)
        canvas.roundRect(x, y - 2.8, largo, 11.4, 2.4, stroke=0, fill=1)
        flecha(canvas, v.direccion, x + 4, y + 0.8, tinta)
        canvas.setFont(NEGRITA, 8)
        canvas.setFillColor(tinta)
        canvas.drawString(x + 10.5, y, v.texto)
        y -= 12
    return _lineas(canvas, v.lectura, x, y, ancho, color=TEXTO_2, maximo=3)


def _columna(canvas, x: float, y: float, ancho: float, alto: float, color) -> None:
    """Columna con la punta redondeada y la base recta."""
    if alto <= 0:
        return
    r = min(1.1 * mm, alto, ancho / 2)
    k = r * 0.4477  # punto de control de un cuarto de circulo
    trazo = canvas.beginPath()
    trazo.moveTo(x, y)
    trazo.lineTo(x, y + alto - r)
    trazo.curveTo(x, y + alto - k, x + k, y + alto, x + r, y + alto)
    trazo.lineTo(x + ancho - r, y + alto)
    trazo.curveTo(x + ancho - k, y + alto, x + ancho, y + alto - k, x + ancho, y + alto - r)
    trazo.lineTo(x + ancho, y)
    trazo.close()
    canvas.setFillColor(color)
    canvas.drawPath(trazo, stroke=0, fill=1)


def _columnas(canvas, columnas: list[Columna], x: float, y: float, ancho: float, alto: float, doble: bool) -> None:
    """Columnas de los meses, todas en la misma escala desde cero, con su valor encima y el mes debajo."""
    maximo = max([float(v) for c in columnas for v in (c.valor, c.valor2) if v] or [0])
    base, techo = y + 10, alto - 10 - 9  # lugar para el mes (abajo) y el valor (arriba)
    if maximo <= 0:
        canvas.setFont(NORMAL, 7)
        canvas.setFillColor(TENUE)
        canvas.drawCentredString(x + ancho / 2, y + alto / 2, "Sin datos para comparar")
        return
    paso = ancho / len(columnas)
    grosor = min(8.4 * mm, paso * (0.4 if doble else 0.62))
    canvas.setStrokeColor(BORDE)
    canvas.setLineWidth(0.6)
    canvas.line(x, base, x + ancho, base)
    for i, c in enumerate(columnas):
        actual = i == len(columnas) - 1
        centro = x + paso * (i + 0.5)
        barras = [(c.valor, c.texto, ACTUAL if actual else ANTERIOR)]
        if doble:
            barras.append((c.valor2, c.texto2, SEGUNDA))
        izquierda = centro - (grosor * len(barras) + HUECO * (len(barras) - 1)) / 2
        for valor, texto, color in barras:
            alto_barra = max(techo * float(valor) / maximo, 1.2) if valor else 0
            _columna(canvas, izquierda, base, grosor, alto_barra, color)
            canvas.setFont(NEGRITA if actual else NORMAL, 6.8)
            canvas.setFillColor(TEXTO if actual else TEXTO_2)
            canvas.drawCentredString(izquierda + grosor / 2, base + alto_barra + 2.4, texto)
            izquierda += grosor + HUECO
        canvas.setFont(NEGRITA if actual else NORMAL, 7)
        canvas.setFillColor(TEXTO if actual else TENUE)
        canvas.drawCentredString(centro, y + 1, c.mes)


def _leyenda(canvas, items: list[tuple], x: float, y: float) -> None:
    """Cuadros de color con su nombre; con color None, una marca de linea vertical."""
    for color, nombre in items:
        if color is None:
            canvas.setStrokeColor(TEXTO)
            canvas.setLineWidth(1.1)
            canvas.line(x + 2.5, y - 1, x + 2.5, y + 6)
        else:
            canvas.setFillColor(color)
            canvas.roundRect(x, y, 5, 5, 1, stroke=0, fill=1)
        canvas.setFont(NORMAL, 7)
        canvas.setFillColor(TEXTO_2)
        canvas.drawString(x + 8, y, nombre)
        x += 8 + stringWidth(nombre, NORMAL, 7) + 12


class FilaTarjetas(Flowable):
    """Hasta 'por_fila' tarjetas del mismo tamaño, lado a lado en todo el ancho de la hoja."""

    def __init__(self, tarjetas: list[Tarjeta], por_fila: int = 3, alto: float = ALTO_TARJETA):
        super().__init__()
        self.tarjetas, self.por_fila, self.alto = tarjetas, por_fila, alto

    def wrap(self, ancho, _alto):
        self.ancho = ancho
        return ancho, self.alto

    def draw(self):
        ancho = (self.ancho - SEPARACION * (self.por_fila - 1)) / self.por_fila
        for i, tarjeta in enumerate(self.tarjetas):
            self._tarjeta(tarjeta, i * (ancho + SEPARACION), ancho)

    def _tarjeta(self, t: Tarjeta, x0: float, ancho: float) -> None:
        c = self.canv
        _marco(c, x0, 0, ancho, self.alto)
        x, util = x0 + RELLENO, ancho - 2 * RELLENO
        y = self.alto - RELLENO - 7
        c.setFont(NEGRITA, 9)
        c.setFillColor(TEXTO)
        c.drawString(x, y, t.titulo)
        y = _lineas(c, t.ayuda, x, y - 9.5, util, cuerpo=6.8, interlinea=8, maximo=2)

        # Izquierda: valor, variacion y cierre anterior. Derecha: columnas de los meses.
        izquierda = util * 0.42
        yt = self.alto - RELLENO - 46
        c.setFont(NEGRITA, 16)
        c.setFillColor(TEXTO)
        c.drawString(x, yt, t.valor)
        yt = _variacion(c, t.variacion, x, yt - 14, izquierda - 2 * mm)
        for nota in t.notas:
            yt = _lineas(c, nota, x, yt - 1.5, izquierda - 2 * mm, cuerpo=6.6, interlinea=7.8, maximo=3)

        x_graf, pie = x + izquierda + 1 * mm, RELLENO - 2
        ancho_graf = util - izquierda - 1 * mm
        if t.series:
            _leyenda(c, [(ACTUAL, t.series[0]), (SEGUNDA, t.series[1])], x_graf, pie)
            pie += 11
        _columnas(c, t.columnas, x_graf, pie, ancho_graf, self.alto - RELLENO - 30 - pie, bool(t.series))


class BarrasApiladas(Flowable):
    """Barra 100% por mes: cada tramo con su porcentaje (si cabe) y el total a la derecha."""

    ALTO_FILA, SEP_FILA = 5.4 * mm, 2 * mm

    def __init__(self, titulo: str, ayuda: str, series: list[tuple], filas: list[tuple], total: str, textos):
        """series: (nombre, color, texto claro). filas: (mes, [valores]). textos: (formato de enteros, formato de %)."""
        super().__init__()
        self.titulo, self.ayuda, self.series, self.filas, self.total = titulo, ayuda, series, filas, total
        self.f_int, self.f_pct = textos
        self.alto = RELLENO * 2 + 26 + len(filas) * self.ALTO_FILA + (len(filas) - 1) * self.SEP_FILA

    def wrap(self, ancho, _alto):
        self.ancho = ancho
        return ancho, self.alto

    def draw(self):
        c = self.canv
        _marco(c, 0, 0, self.ancho, self.alto)
        x, y = RELLENO, self.alto - RELLENO - 7
        c.setFont(NEGRITA, 9)
        c.setFillColor(TEXTO)
        c.drawString(x, y, self.titulo)
        c.setFont(NORMAL, 6.8)
        c.setFillColor(TENUE)
        c.drawString(x + stringWidth(self.titulo, NEGRITA, 9) + 8, y, self.ayuda)
        _leyenda(c, [(color, nombre) for nombre, color, _ in self.series], x, y - 13)

        x_barra = x + 12 * mm
        ancho_total = 34 * mm
        util = self.ancho - RELLENO - ancho_total - x_barra
        y = self.alto - RELLENO - 26 - self.ALTO_FILA
        for i, (mes, valores) in enumerate(self.filas):
            actual = i == len(self.filas) - 1
            medio = y + self.ALTO_FILA / 2 - 2.6
            c.setFont(NEGRITA if actual else NORMAL, 7.5)
            c.setFillColor(TEXTO if actual else TEXTO_2)
            c.drawString(x, medio, mes)
            total = sum(v or 0 for v in valores)
            if total:
                visibles = [(v, color, claro) for v, (_, color, claro) in zip(valores, self.series) if v]
                ancho_util = util - HUECO * (len(visibles) - 1)
                xs = x_barra
                for v, color, claro in visibles:
                    largo = ancho_util * v / total
                    c.setFillColor(color)
                    c.roundRect(xs, y, largo, self.ALTO_FILA, min(1 * mm, largo / 2), stroke=0, fill=1)
                    texto = self.f_pct(v / total)
                    if largo > stringWidth(texto, NEGRITA, 7.2) + 8:
                        c.setFont(NEGRITA, 7.2)
                        c.setFillColor(colors.white if claro else TEXTO)
                        c.drawCentredString(xs + largo / 2, medio, texto)
                    xs += largo + HUECO
                c.setFont(NEGRITA if actual else NORMAL, 7.5)
                c.setFillColor(TEXTO if actual else TEXTO_2)
                c.drawRightString(self.ancho - RELLENO, medio, f"{self.f_int(total)} {self.total}")
            else:
                c.setFont(NORMAL, 7)
                c.setFillColor(TENUE)
                c.drawString(x_barra, medio, "Sin datos")
            y -= self.ALTO_FILA + self.SEP_FILA


class Proyeccion(Flowable):
    """Proyeccion de cierre: valor y barra (pagos a hoy + aporte esperado, con la marca del cierre anterior) a la
    izquierda; a la derecha, la cuenta paso a paso."""

    def __init__(self, titulo: str, ayuda: str, valor: str, variacion: Variacion, hoy: float, aporte: float,
                 cierre: float | None, texto_cierre: str, pasos: list[tuple[str, str, str]], nota: str = ""):
        """pasos: (concepto, detalle, monto); el ultimo es el total."""
        super().__init__()
        self.titulo, self.ayuda, self.valor, self.variacion = titulo, ayuda, valor, variacion
        self.hoy, self.aporte, self.cierre, self.texto_cierre = hoy, aporte, cierre, texto_cierre
        self.pasos, self.nota = pasos, nota
        self.alto = 64 * mm

    def wrap(self, ancho, _alto):
        self.ancho = ancho
        return ancho, self.alto

    def draw(self):
        c = self.canv
        _marco(c, 0, 0, self.ancho, self.alto)
        x, y = RELLENO, self.alto - RELLENO - 7
        izquierda = self.ancho * 0.5 - 2 * RELLENO
        c.setFont(NEGRITA, 9)
        c.setFillColor(TEXTO)
        c.drawString(x, y, self.titulo)
        y = _lineas(c, self.ayuda, x, y - 9.5, izquierda, cuerpo=6.8, interlinea=8, maximo=2)
        c.setFont(NEGRITA, 20)
        c.setFillColor(TEXTO)
        c.drawString(x, y - 18, self.valor)
        _variacion(c, self.variacion, x, y - 34, izquierda)

        # Barra: ancho proporcional a la escala comun de proyeccion y cierre anterior.
        escala = max(self.hoy + self.aporte, self.cierre or 0) * 1.04 or 1
        y_barra, alto_barra = 19 * mm, 7 * mm
        largo_hoy = izquierda * self.hoy / escala
        c.setFillColor(_c("#f0f2f5"))
        c.roundRect(x, y_barra, izquierda, alto_barra, 1 * mm, stroke=0, fill=1)
        if self.hoy > 0:
            c.setFillColor(ACTUAL)
            c.roundRect(x, y_barra, largo_hoy, alto_barra, min(1 * mm, largo_hoy / 2), stroke=0, fill=1)
        if self.aporte > 0:
            largo = max(izquierda * self.aporte / escala, 1.2)
            c.setFillColor(ANTERIOR)
            c.roundRect(x + largo_hoy + (HUECO if self.hoy > 0 else 0), y_barra, largo, alto_barra, min(1 * mm, largo / 2),
                        stroke=0, fill=1)
        items = [(ACTUAL, "Pagos a hoy"), (ANTERIOR, "Aporte esperado de los compromisos")]
        if self.cierre:
            xc = x + izquierda * self.cierre / escala
            c.setStrokeColor(TEXTO)
            c.setLineWidth(1.1)
            c.line(xc, y_barra - 1.5 * mm, xc, y_barra + alto_barra + 1.5 * mm)
            c.setFont(NEGRITA, 7)
            c.setFillColor(TEXTO)
            medio = stringWidth(self.texto_cierre, NEGRITA, 7) / 2
            c.drawCentredString(min(max(xc, x + medio), x + izquierda - medio), y_barra + alto_barra + 2.6 * mm, self.texto_cierre)
            items.append((None, "Cierre anterior"))
        _leyenda(c, items, x, y_barra - 5.5 * mm)
        if self.nota:
            _lineas(c, self.nota, x, 8 * mm, izquierda, cuerpo=6.4, interlinea=7.4, maximo=3)

        # La cuenta, en filas de igual alto.
        xd, fin = self.ancho * 0.5 + RELLENO, self.ancho - RELLENO
        alto_fila = (self.alto - 2 * RELLENO) / len(self.pasos)
        for i, (concepto, detalle, monto) in enumerate(self.pasos):
            ultimo = i == len(self.pasos) - 1
            arriba = self.alto - RELLENO - i * alto_fila
            if ultimo:
                c.setFillColor(_c("#eef4fc"))
                c.roundRect(xd - 2 * mm, arriba - alto_fila, fin - xd + 4 * mm, alto_fila, 1.2 * mm, stroke=0, fill=1)
            elif i < len(self.pasos) - 2:
                c.setStrokeColor(DIVISOR)
                c.setLineWidth(0.6)
                c.line(xd, arriba - alto_fila, fin, arriba - alto_fila)
            medio = arriba - alto_fila / 2 + (1.6 if detalle else -2.8)
            c.setFont(NEGRITA if ultimo else NORMAL, 8.5)
            c.setFillColor(TEXTO)
            c.drawString(xd, medio, concepto)
            c.setFont(NEGRITA, 10 if ultimo else 9)
            c.drawRightString(fin, arriba - alto_fila / 2 - 3, monto)
            if detalle:
                c.setFont(NORMAL, 6.8)
                c.setFillColor(TENUE)
                c.drawString(xd, medio - 9, detalle)


class Flecha(Flowable):
    """Flecha de la variacion para una celda de tabla."""

    def __init__(self, direccion: str, calidad: str):
        super().__init__()
        self.direccion, self.color = direccion, CALIDAD[calidad][0]

    def wrap(self, _ancho, _alto):
        return 5, 5

    def draw(self):
        flecha(self.canv, self.direccion, 0, 0, self.color, lado=5)

import { toPng } from "html-to-image";
import { jsPDF } from "jspdf";
import { saveDownload } from "./download";

// Ancho (px) con que se arma la pagina para el PDF: igual en cualquier pantalla y legible en A4 horizontal.
const ANCHO_PX = 1300;
const MARGEN = 10; // mm
const ALTO_ENCABEZADO = 12; // mm
const ALTO_PIE = 7; // mm
const ESCALA = 2; // resolucion de la captura

// Elementos que no se cortan entre hojas (tarjetas, filas, graficos, textos).
const ATOMICOS = [
  "tr", "svg", "p", "h1", "h2", "h3", "li", "img",
  ".kpo-kpi", ".kpo-stacked", ".kpo-banner", ".kpo-note", ".kpo-summary-head", ".kpo-section-head", ".kpo-proj",
  ".contact-kpi-grid", ".contact-chart-wrap", ".contact-section-heading",
].join(",");
// Bordes de bloques grandes: buenos lugares para pasar a la hoja siguiente.
const BLOQUES = "section, .card, .kpo-card, .kpo-section, .kpo-section-grid > *, .row > *, table, thead, tr";

function cargarImagen(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = reject;
    img.src = src;
  });
}

// Copia del nodo fuera de la pantalla, con ancho fijo y el estilo de exportacion (sin filtros ni botones).
function copiaParaExportar(nodo) {
  const caja = document.createElement("div");
  caja.style.cssText = `position:fixed;left:-${ANCHO_PX * 3}px;top:0;width:${ANCHO_PX}px;background:#fff;z-index:-1;`;
  const copia = nodo.cloneNode(true);
  copia.classList.add("exportando-pdf");
  copia.style.width = `${ANCHO_PX}px`;
  copia.style.maxWidth = "none";
  copia.style.margin = "0";
  caja.appendChild(copia);
  document.body.appendChild(caja);
  return { caja, copia };
}

// Posiciones (px de la copia) donde se puede cortar sin partir un elemento atomico.
function puntosDeCorte(copia) {
  const base = copia.getBoundingClientRect().top;
  const atomicos = [...copia.querySelectorAll(ATOMICOS)]
    .map((el) => el.getBoundingClientRect())
    .filter((r) => r.height > 0)
    .map((r) => [r.top - base, r.bottom - base]);
  const candidatos = new Set();
  copia.querySelectorAll(`${BLOQUES}, ${ATOMICOS}`).forEach((el) => {
    const r = el.getBoundingClientRect();
    if (r.height <= 0) return;
    candidatos.add(Math.round(r.top - base));
    candidatos.add(Math.round(r.bottom - base));
  });
  return [...candidatos]
    .filter((y) => !atomicos.some(([top, bottom]) => y > top + 1 && y < bottom - 1))
    .sort((a, b) => a - b);
}

/**
 * Descarga `nodo` como PDF A4 horizontal, sin pasar por la ventana de impresion.
 * - No entra lo marcado no-print; lo marcado print-only aparece solo en el PDF (styles.css, .exportando-pdf).
 * - Las hojas se cortan entre bloques (tarjetas, filas, graficos), nunca por la mitad de uno.
 * - Cada hoja lleva titulo, subtitulo (p. ej. filtros) y numero de pagina.
 */
export async function descargarPdf(nodo, nombre, { titulo = nombre, subtitulo = "" } = {}) {
  if (!nodo) return;
  const { caja, copia } = copiaParaExportar(nodo);
  let png;
  let cortes;
  let altoCopia;
  try {
    await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    altoCopia = copia.scrollHeight;
    cortes = puntosDeCorte(copia);
    png = await toPng(copia, {
      pixelRatio: ESCALA,
      cacheBust: true,
      backgroundColor: "#ffffff",
      width: ANCHO_PX,
      height: altoCopia,
      filter: (el) => !el.classList?.contains("no-print"),
    });
  } finally {
    caja.remove();
  }
  const imagen = await cargarImagen(png);

  const pdf = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const anchoHoja = pdf.internal.pageSize.getWidth();
  const altoHoja = pdf.internal.pageSize.getHeight();
  const anchoUtil = anchoHoja - MARGEN * 2;
  const altoUtil = altoHoja - MARGEN * 2 - ALTO_ENCABEZADO - ALTO_PIE;
  const mmPorPx = anchoUtil / ANCHO_PX;
  const pxPorHoja = altoUtil / mmPorPx; // alto disponible por hoja, en px de la copia

  // Tramos [desde, hasta] de cada hoja: se corta en el ultimo punto seguro que cabe; si ninguno deja al menos
  // un tercio de hoja con contenido (un bloque mas alto que una hoja), se corta al limite.
  const tramos = [];
  for (let desde = 0; desde < altoCopia - 1; ) {
    const limite = desde + pxPorHoja;
    if (limite >= altoCopia) {
      tramos.push([desde, altoCopia]);
      break;
    }
    const seguro = cortes.filter((y) => y > desde + pxPorHoja / 3 && y <= limite).pop();
    const hasta = seguro ?? limite;
    tramos.push([desde, hasta]);
    desde = hasta;
  }

  const canvas = document.createElement("canvas");
  const ctx = canvas.getContext("2d");
  const fecha = new Date().toLocaleString("es-CL", { dateStyle: "short", timeStyle: "short" });
  tramos.forEach(([desde, hasta], i) => {
    if (i > 0) pdf.addPage();
    // Encabezado
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(11);
    pdf.setTextColor(20, 40, 70);
    pdf.text(titulo, MARGEN, MARGEN + 4);
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(8);
    pdf.setTextColor(100, 110, 125);
    if (subtitulo) pdf.text(pdf.splitTextToSize(subtitulo, anchoUtil - 40)[0], MARGEN, MARGEN + 9);
    pdf.text(`Generado ${fecha}`, anchoHoja - MARGEN, MARGEN + 4, { align: "right" });
    pdf.setDrawColor(220, 225, 232);
    pdf.line(MARGEN, MARGEN + ALTO_ENCABEZADO - 1.5, anchoHoja - MARGEN, MARGEN + ALTO_ENCABEZADO - 1.5);
    // Contenido de la hoja
    const y0 = Math.round(desde * ESCALA);
    const alto = Math.max(1, Math.min(Math.round(hasta * ESCALA), imagen.height) - y0);
    canvas.width = imagen.width;
    canvas.height = alto;
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, alto);
    ctx.drawImage(imagen, 0, y0, imagen.width, alto, 0, 0, imagen.width, alto);
    pdf.addImage(canvas.toDataURL("image/jpeg", 0.92), "JPEG", MARGEN, MARGEN + ALTO_ENCABEZADO, anchoUtil, (alto / ESCALA) * mmPorPx);
    // Pie
    pdf.setFontSize(8);
    pdf.setTextColor(130, 138, 150);
    pdf.text(`Página ${i + 1} de ${tramos.length}`, anchoHoja - MARGEN, altoHoja - MARGEN + 2, { align: "right" });
  });
  saveDownload(pdf.output("blob"), `${nombre}.pdf`);
}

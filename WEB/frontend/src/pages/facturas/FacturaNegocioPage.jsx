import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";

import { downloadFacturaExcel, fetchFactura, fetchFacturaFechas, fetchFacturaSerie } from "../../api";
import { useAuth } from "../../auth/AuthContext";
import { EmptyRow, Field, FilterBar, LoadingState, PageHeader, SectionCard } from "../../components/productividad/ui";
import useDataVersion, { fechaVigente, ultimaDelMes } from "../../hooks/useDataVersion";
import useExcelDownload from "../../hooks/useExcelDownload";
import { formatMoney } from "../../utils/format";

// Bloques de la factura, en el orden fijo del grafico (el color sigue al bloque, nunca a su posicion).
const BLOQUES = [
  { key: "vigente", label: "Vigente C1–C8" },
  { key: "anticipa", label: "Anticipa" },
  { key: "castigo", label: "Castigo F1–F4" },
  { key: "negocios", label: "Negocios" },
];

const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

function formatFecha(iso) {
  const [y, m, d] = String(iso || "").split("-");
  return y && m && d ? `${d}-${m}-${y}` : iso || "";
}

function formatMes(periodo) {
  const p = String(periodo || "");
  return p.length === 6 ? `${MESES[Number(p.slice(4)) - 1]} ${p.slice(0, 4)}` : p;
}

function formatPct(value, decimales = 1) {
  if (value === null || value === undefined) {
    return "—";
  }
  return `${(Number(value) * 100).toFixed(decimales).replace(".", ",")}%`;
}

function formatM(value) {
  const m = Number(value || 0) / 1e6;
  return `${m.toFixed(m >= 10 ? 0 : 1).replace(".", ",")} M`;
}

// ---------------------------------------------------------------- tarjetas

function Resumen({ data }) {
  const total = Number(data.total || 0);
  return (
    <section className="fx-kpis" aria-label="Resumen de la factura">
      <div className="fx-kpi fx-kpi-total">
        <span className="fx-kpi-label">Total simulado al {formatFecha(data.fecha)}</span>
        <span className="fx-kpi-value">${formatMoney(total)}</span>
        <span className="fx-kpi-sub">Factura de {formatMes(data.periodo)}</span>
      </div>
      {BLOQUES.map((b) => {
        const bloque = (data.bloques || []).find((x) => x.key === b.key) || { monto: 0, casos: 0 };
        return (
          <div key={b.key} className="fx-kpi">
            <span className="fx-kpi-label">
              <span className={`fx-swatch fx-serie-${b.key}`} aria-hidden="true" />
              {b.label}
            </span>
            <span className="fx-kpi-value fx-kpi-value-sm">${formatMoney(bloque.monto)}</span>
            <span className="fx-kpi-sub">
              {formatMoney(bloque.casos)} casos · {total ? formatPct(bloque.monto / total, 0) : "—"} del total
            </span>
          </div>
        );
      })}
    </section>
  );
}

// ---------------------------------------------------------------- evolucion diaria

const ALTO = 260;
const MARGEN = { top: 12, right: 12, bottom: 28, left: 56 };

function pasoEje(max) {
  const bruto = max / 4;
  const base = 10 ** Math.floor(Math.log10(bruto || 1));
  const paso = [1, 2, 2.5, 5, 10].map((f) => f * base).find((v) => v >= bruto) || base * 10;
  return paso;
}

function Evolucion({ serie }) {
  const contenedor = useRef(null);
  const [ancho, setAncho] = useState(640);
  const [activo, setActivo] = useState(null);

  useLayoutEffect(() => {
    const nodo = contenedor.current;
    if (!nodo) {
      return undefined;
    }
    const medir = () => setAncho(Math.max(320, nodo.clientWidth));
    medir();
    const observador = new ResizeObserver(medir);
    observador.observe(nodo);
    return () => observador.disconnect();
  }, []);

  if (!serie.length) {
    return <p className="pd-muted fx-vacio">Sin fotos del bench en el mes.</p>;
  }

  const max = Math.max(...serie.map((d) => Number(d.total || 0)), 1);
  const paso = pasoEje(max);
  const tope = Math.ceil(max / paso) * paso;
  const ticks = Array.from({ length: Math.round(tope / paso) + 1 }, (_, i) => i * paso);
  const plotW = ancho - MARGEN.left - MARGEN.right;
  const plotH = ALTO - MARGEN.top - MARGEN.bottom;
  const banda = plotW / serie.length;
  const barra = Math.min(24, Math.max(6, banda * 0.6));
  const y = (v) => MARGEN.top + plotH - (v / tope) * plotH;
  const GAP = 2;
  // Etiquetas del eje X sin chocar: una cada tantas barras.
  const cadaX = Math.max(1, Math.ceil(40 / banda));
  const punto = activo !== null ? serie[activo] : null;
  const xActivo = activo !== null ? MARGEN.left + banda * activo + banda / 2 : 0;

  return (
    <div className="fx-chart" ref={contenedor} onMouseLeave={() => setActivo(null)}>
      <svg width={ancho} height={ALTO} role="img" aria-label="Total simulado por día, apilado por bloque">
        {ticks.map((t) => (
          <g key={t}>
            <line x1={MARGEN.left} x2={ancho - MARGEN.right} y1={y(t)} y2={y(t)} className={t === 0 ? "fx-eje" : "fx-grid"} />
            <text x={MARGEN.left - 8} y={y(t)} className="fx-tick" textAnchor="end" dominantBaseline="middle">
              {t === 0 ? "0" : formatM(t)}
            </text>
          </g>
        ))}
        {serie.map((d, i) => {
          const cx = MARGEN.left + banda * i + banda / 2;
          let acumulado = 0;
          const tramos = BLOQUES.map((b) => {
            const v = Number(d[b.key] || 0);
            const desde = acumulado;
            acumulado += v;
            return { key: b.key, desde, hasta: acumulado, v };
          }).filter((t) => t.v > 0);
          const ultimo = tramos[tramos.length - 1]?.key;
          return (
            <g key={d.fecha} className={activo !== null && activo !== i ? "fx-atenuado" : undefined}>
              {tramos.map((t) => {
                const y0 = y(t.desde);
                const y1 = y(t.hasta);
                // Separacion de 2px entre segmentos (color de la superficie), sin borde.
                const alto = Math.max(0, y0 - y1 - (t.desde > 0 ? GAP : 0));
                const yTop = y1;
                const r = t.key === ultimo ? Math.min(4, alto / 2, barra / 2) : 0;
                const x0 = cx - barra / 2;
                const path = r
                  ? `M${x0},${yTop + alto} V${yTop + r} Q${x0},${yTop} ${x0 + r},${yTop} H${x0 + barra - r} Q${x0 + barra},${yTop} ${x0 + barra},${yTop + r} V${yTop + alto} Z`
                  : `M${x0},${yTop + alto} V${yTop} H${x0 + barra} V${yTop + alto} Z`;
                return <path key={t.key} d={path} className={`fx-serie-${t.key}`} />;
              })}
              {i % cadaX === 0 && (
                <text x={cx} y={ALTO - 8} className="fx-tick" textAnchor="middle">
                  {d.fecha.slice(8, 10)}
                </text>
              )}
              {/* Zona de hover: toda la banda, mas grande que la barra. */}
              <rect
                x={MARGEN.left + banda * i}
                y={MARGEN.top}
                width={banda}
                height={plotH}
                fill="transparent"
                onMouseEnter={() => setActivo(i)}
                onFocus={() => setActivo(i)}
                tabIndex={0}
                aria-label={`${formatFecha(d.fecha)}: $${formatMoney(d.total)}`}
              />
            </g>
          );
        })}
        {/* Etiqueta directa solo en la ultima barra: el total a la fecha. */}
        {serie.length > 0 && activo === null && (
          <text
            x={MARGEN.left + banda * (serie.length - 1) + banda / 2}
            y={y(Number(serie[serie.length - 1].total || 0)) - 6}
            className="fx-etiqueta"
            textAnchor={serie.length > 1 ? "end" : "middle"}
          >
            {formatM(serie[serie.length - 1].total)}
          </text>
        )}
      </svg>
      {punto && (
        <div
          className="fx-tooltip"
          style={{ left: Math.min(Math.max(xActivo, 110), ancho - 110), top: 4 }}
          role="status"
        >
          <strong>{formatFecha(punto.fecha)}</strong>
          {BLOQUES.slice().reverse().map((b) => (
            <span key={b.key} className="fx-tooltip-fila">
              <span className={`fx-swatch fx-serie-${b.key}`} aria-hidden="true" />
              {b.label}
              <span className="fx-tooltip-valor">${formatMoney(punto[b.key])}</span>
            </span>
          ))}
          <span className="fx-tooltip-fila fx-tooltip-total">
            Total<span className="fx-tooltip-valor">${formatMoney(punto.total)}</span>
          </span>
        </div>
      )}
    </div>
  );
}

function Leyenda() {
  return (
    <div className="fx-leyenda">
      {BLOQUES.map((b) => (
        <span key={b.key} className="fx-leyenda-item">
          <span className={`fx-swatch fx-serie-${b.key}`} aria-hidden="true" />
          {b.label}
        </span>
      ))}
    </div>
  );
}

function TablaSerie({ serie }) {
  return (
    <details className="fx-detalle-serie">
      <summary>Ver como tabla</summary>
      <div className="pd-table-scroll">
        <table className="pd-table pd-table-compact pd-table-plain">
          <thead>
            <tr>
              <th>Fecha</th>
              {BLOQUES.map((b) => <th key={b.key} className="pd-num">{b.label}</th>)}
              <th className="pd-num">Total</th>
            </tr>
          </thead>
          <tbody>
            {serie.map((d) => (
              <tr key={d.fecha}>
                <td>{formatFecha(d.fecha)}</td>
                {BLOQUES.map((b) => <td key={b.key} className="pd-num">${formatMoney(d[b.key])}</td>)}
                <td className="pd-num pd-cell-strong">${formatMoney(d.total)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </details>
  );
}

// ---------------------------------------------------------------- tablas por bloque

function TablaVigente({ filas }) {
  const total = filas.reduce(
    (acc, f) => ({
      casos: acc.casos + f.casos,
      alto: acc.alto + f.casos_alto,
      comision: acc.comision + f.comision,
    }),
    { casos: 0, alto: 0, comision: 0 }
  );
  return (
    <div className="pd-table-scroll">
      <table className="pd-table pd-table-compact">
        <thead>
          <tr>
            <th>Ciclo</th>
            <th>Estado</th>
            <th className="pd-num">Casos</th>
            <th className="pd-num">Alto impacto</th>
            <th className="pd-num">Deuda inicial</th>
            <th className="pd-num">Monto</th>
            <th className="pd-num" title="Contención (o normalización en C2 y C3) por monto del ciclo">Tasa</th>
            <th className="pd-num" title="Meta deducida de la factura de octubre">Meta</th>
            <th className="pd-num">% Cumpl</th>
            <th className="pd-num">Nivel</th>
            <th className="pd-num">Comisión</th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f) => (
            <tr key={`${f.ciclo}-${f.estado}`} className={f.estado === "Sin pago" ? "fx-fila-tenue" : undefined}>
              <td>{f.ciclo}</td>
              <td>{f.estado}</td>
              <td className="pd-num">{formatMoney(f.casos)}</td>
              <td className="pd-num">{f.estado === "Sin pago" ? "—" : formatMoney(f.casos_alto)}</td>
              <td className="pd-num">${formatMoney(f.deuda_ini)}</td>
              <td className="pd-num">{f.estado === "Sin pago" ? "—" : `$${formatMoney(f.monto)}`}</td>
              <td className="pd-num">{formatPct(f.tasa)}</td>
              <td className="pd-num">{f.ciclo === "C8" && f.estado !== "Sin pago" ? "Sin meta" : formatPct(f.meta)}</td>
              <td className="pd-num">{formatPct(f.cumplimiento)}</td>
              <td className="pd-num">{f.nivel ?? "—"}</td>
              <td className="pd-num pd-cell-strong">${formatMoney(f.comision)}</td>
            </tr>
          ))}
          {!filas.length && <EmptyRow colSpan={11} text="Sin operaciones vigentes en la foto." />}
          {filas.length > 0 && (
            <tr className="pd-row-total">
              <td colSpan={2}>Total</td>
              <td className="pd-num">{formatMoney(total.casos)}</td>
              <td className="pd-num">{formatMoney(total.alto)}</td>
              <td colSpan={6} />
              <td className="pd-num">${formatMoney(total.comision)}</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

function TablaAnticipa({ anticipa }) {
  const filas = [
    { impacto: "Alto impacto", casos: anticipa.casos_alto, tarifa: anticipa.tarifa_alto },
    { impacto: "Normal", casos: anticipa.casos_normal, tarifa: anticipa.tarifa_normal },
  ];
  return (
    <table className="pd-table pd-table-compact">
      <thead>
        <tr>
          <th>Impacto</th>
          <th className="pd-num">Casos</th>
          <th className="pd-num">Por operación</th>
          <th className="pd-num">Comisión</th>
        </tr>
      </thead>
      <tbody>
        {filas.map((f) => (
          <tr key={f.impacto}>
            <td>{f.impacto}</td>
            <td className="pd-num">{formatMoney(f.casos)}</td>
            <td className="pd-num">${formatMoney(f.tarifa)}</td>
            <td className="pd-num pd-cell-strong">${formatMoney(f.casos * f.tarifa)}</td>
          </tr>
        ))}
        <tr className="pd-row-total">
          <td>Total</td>
          <td className="pd-num">{formatMoney(anticipa.casos_alto + anticipa.casos_normal)}</td>
          <td />
          <td className="pd-num">${formatMoney(anticipa.monto)}</td>
        </tr>
      </tbody>
    </table>
  );
}

function TablaCastigo({ filas }) {
  const total = filas.reduce((acc, f) => ({ casos: acc.casos + f.casos, comision: acc.comision + f.comision }), { casos: 0, comision: 0 });
  return (
    <div className="pd-table-scroll">
      <table className="pd-table pd-table-compact">
        <thead>
          <tr>
            <th>Zona</th>
            <th>Tramo</th>
            <th>Salida</th>
            <th className="pd-num">Casos</th>
            <th className="pd-num" title="Recupero; en dación, la deuda inicial">Base</th>
            <th className="pd-num">Comisión</th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f) => (
            <tr key={`${f.zona}-${f.tramo}-${f.salida}`}>
              <td>{f.zona}</td>
              <td>{f.tramo}</td>
              <td>{f.salida}</td>
              <td className="pd-num">{formatMoney(f.casos)}</td>
              <td className="pd-num">${formatMoney(f.base)}</td>
              <td className="pd-num pd-cell-strong">${formatMoney(f.comision)}</td>
            </tr>
          ))}
          {!filas.length && <EmptyRow colSpan={6} text="Sin abonos, extintos ni daciones en la foto." />}
          {filas.length > 0 && (
            <tr className="pd-row-total">
              <td colSpan={3}>Total</td>
              <td className="pd-num">{formatMoney(total.casos)}</td>
              <td />
              <td className="pd-num">${formatMoney(total.comision)}</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

function TablaNegocios({ filas }) {
  const total = filas.reduce((acc, f) => ({ casos: acc.casos + f.casos, monto: acc.monto + f.monto }), { casos: 0, monto: 0 });
  return (
    <table className="pd-table pd-table-compact">
      <thead>
        <tr>
          <th>Producto</th>
          <th className="pd-num">Casos</th>
          <th className="pd-num">Por negocio</th>
          <th className="pd-num">Monto</th>
        </tr>
      </thead>
      <tbody>
        {filas.map((f) => (
          <tr key={f.producto}>
            <td>{f.producto}</td>
            <td className="pd-num">{formatMoney(f.casos)}</td>
            <td className="pd-num">${formatMoney(f.tarifa)}</td>
            <td className="pd-num pd-cell-strong">${formatMoney(f.monto)}</td>
          </tr>
        ))}
        {!filas.length && <EmptyRow colSpan={4} text="Aún no hay negocios cargados para el mes." />}
        {filas.length > 0 && (
          <tr className="pd-row-total">
            <td>Total</td>
            <td className="pd-num">{formatMoney(total.casos)}</td>
            <td />
            <td className="pd-num">${formatMoney(total.monto)}</td>
          </tr>
        )}
      </tbody>
    </table>
  );
}

function Supuestos({ items }) {
  return (
    <ul className="fx-supuestos">
      {items.map((s) => (
        <li key={s.tema} className={s.alerta ? "fx-supuesto-alerta" : undefined}>
          {s.alerta && <i className="bi bi-exclamation-triangle-fill" aria-label="Atención" />}
          <strong>{s.tema}:</strong> {s.detalle}
        </li>
      ))}
    </ul>
  );
}

// ---------------------------------------------------------------- pagina

export default function FacturaNegocioPage({ negocio }) {
  const dataVersion = useDataVersion();
  const { user } = useAuth();
  const esSuperAdmin = user?.role === "super_admin";
  const [descargando, descargar] = useExcelDownload();

  const [titulo, setTitulo] = useState("");
  const [fechas, setFechas] = useState([]);
  const [fecha, setFecha] = useState("");
  const [data, setData] = useState(null);
  const [serie, setSerie] = useState([]);
  const [loading, setLoading] = useState(false);
  const [serieLoading, setSerieLoading] = useState(false);
  const [error, setError] = useState("");

  // Una fecha por mes (la ultima foto); la evolucion diaria muestra cada foto del mes.
  const opciones = useMemo(() => ultimaDelMes(fechas), [fechas]);

  useEffect(() => {
    let vigente = true;
    fetchFacturaFechas(negocio)
      .then((res) => {
        if (!vigente) return;
        const nuevas = ultimaDelMes(res.fechas || []);
        setTitulo(res.titulo || negocio);
        setFecha((prev) => fechaVigente(prev, opciones, nuevas));
        setFechas(res.fechas || []);
      })
      .catch((err) => vigente && setError(err.message));
    return () => {
      vigente = false;
    };
    // opciones solo se usa para saber si estaba en la mas reciente.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [negocio, dataVersion]);

  useEffect(() => {
    if (!fecha) return undefined;
    let vigente = true;
    setLoading(true);
    setError("");
    fetchFactura(negocio, fecha)
      .then((res) => vigente && setData(res))
      .catch((err) => vigente && setError(err.message))
      .finally(() => vigente && setLoading(false));
    setSerieLoading(true);
    fetchFacturaSerie(negocio, fecha)
      .then((res) => vigente && setSerie(res.serie || []))
      .catch((err) => vigente && setError(err.message))
      .finally(() => vigente && setSerieLoading(false));
    return () => {
      vigente = false;
    };
  }, [negocio, fecha, dataVersion]);

  const nombre = titulo || negocio;

  return (
    <div className="pd-page fx-page">
      <PageHeader
        title={`Factura ${nombre}`}
        subtitle="Simulación de la factura con los pagos que trae el bench, foto a foto. No incluye premios, aceleradores, horas extras ni apelaciones."
        breadcrumb={[{ label: "Facturas", to: "/facturas" }]}
        actions={
          esSuperAdmin && (
            <button
              type="button"
              className="pd-btn pd-btn-secondary"
              disabled={!fecha || descargando}
              onClick={() => descargar(() => downloadFacturaExcel(negocio, fecha), setError)}
            >
              <i className="bi bi-file-earmark-excel" aria-hidden="true" /> {descargando ? "Descargando..." : "Excel con detalle"}
            </button>
          )
        }
      />

      <FilterBar note={data && `Foto del bench del ${formatFecha(data.fecha)}. En el mes en curso se muestra la última foto cargada.`}>
        <Field label="Fecha">
          <select className="form-select" value={fecha} onChange={(e) => setFecha(e.target.value)}>
            {opciones.map((f) => (
              <option key={f} value={f}>{formatFecha(f)}</option>
            ))}
          </select>
        </Field>
      </FilterBar>

      {error && <div className="alert alert-danger">{error}</div>}
      {loading && !data && <LoadingState text="Calculando la factura..." />}

      {data && (
        <div className={loading ? "fx-cargando" : undefined}>
          <Resumen data={data} />

          <SectionCard
            title={`Evolución en ${formatMes(data.periodo)}`}
            description="Total simulado con cada foto del bench del mes, por bloque."
            actions={<Leyenda />}
          >
            {serieLoading && !serie.length ? <LoadingState text="Cargando evolución..." /> : <Evolucion serie={serie} />}
            {serie.length > 0 && <TablaSerie serie={serie} />}
          </SectionCard>

          <SectionCard
            title="Vigente C1–C8"
            description="Pago por operación según estado (normalizado sobre contenido), impacto y nivel del ciclo. El nivel sale del % de cumplimiento."
            exportName={`factura_${negocio}_vigente_${data.fecha}`}
          >
            <TablaVigente filas={data.vigente || []} />
          </SectionCard>

          <div className="fx-grid-2">
            {data.anticipa && (
              <SectionCard title="Anticipa" description={data.anticipa.fuente}>
                <TablaAnticipa anticipa={data.anticipa} />
              </SectionCard>
            )}
            <SectionCard title="Negocios" description="Cargados en Negocios para productividad.">
              <TablaNegocios filas={data.negocios || []} />
            </SectionCard>
          </div>

          <SectionCard
            title="Castigo F1–F4"
            description="Abono, extinto o dación: porcentaje del recupero (en dación, de la deuda inicial) con topes por tramo."
            exportName={`factura_${negocio}_castigo_${data.fecha}`}
          >
            <TablaCastigo filas={data.castigo || []} />
          </SectionCard>

          <SectionCard title="Supuestos de la simulación">
            <Supuestos items={data.supuestos || []} />
          </SectionCard>
        </div>
      )}
    </div>
  );
}

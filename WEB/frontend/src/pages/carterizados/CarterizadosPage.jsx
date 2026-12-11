import { Fragment, useEffect, useRef, useState } from "react";
import {
  cargarCarterizado,
  downloadCarterizadoPlantilla,
  downloadCarterizadoRechazos,
  fetchCarterizadosResumen,
  previsualizarCarterizado,
} from "../../api";
import { PageHeader, SectionCard } from "../../components/productividad/ui";
import { saveDownload } from "../../utils/download";
import useDataVersion from "../../hooks/useDataVersion";

// Carga de carterizados (services/carterizados_service.py en el backend).
// 1. Se elige el mes de carga (o "el que dice el archivo").
// 2. Se sueltan uno o varios Excel: cada uno se valida solo y su cartera se reconoce por el nombre.
// 3. Se revisan avisos y ejecutivos (los nombres se llevan a los ya conocidos; se puede elegir a mano).
// 4. "Cargar" reenvia cada archivo y reemplaza sus meses en la tabla de su cartera.

const BREADCRUMB = [
  { label: "Inicio", to: "/" },
  { label: "Carterizados", to: "/carterizados" },
];

const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const MES_DEL_ARCHIVO = "";

const ORIGEN = {
  tabla: { texto: "Igual al ya cargado", clase: "text-success" },
  parecido: { texto: "Parecido a uno conocido", clase: "text-primary" },
  nomina: { texto: "Según la nómina", clase: "text-primary" },
  guardada: { texto: "Elección guardada", clase: "text-primary" },
  manual: { texto: "Elegido a mano", clase: "text-primary" },
  ambiguo: { texto: "Varios posibles: elige", clase: "text-warning" },
  sin_match: { texto: "No se encontró", clase: "text-danger" },
};

function formatPeriodo(periodo) {
  const [anio, mes] = String(periodo || "").split("-");
  return anio && mes ? `${MESES[Number(mes) - 1]} ${anio}` : String(periodo || "");
}

function formatFecha(value) {
  const fecha = new Date(value);
  return Number.isNaN(fecha.getTime()) ? "" : fecha.toLocaleString("es-CL", { dateStyle: "short", timeStyle: "short" });
}

const formatNum = (n) => Number(n || 0).toLocaleString("es-CL");

function mesClave(fecha) {
  return `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, "0")}`;
}

// Mes siguiente, el actual y los 12 anteriores.
function opcionesMes() {
  const hoy = new Date();
  return Array.from({ length: 14 }, (_, i) => mesClave(new Date(hoy.getFullYear(), hoy.getMonth() + 1 - i, 1)));
}

let siguienteId = 1;

// Ejecutivos que conviene mirar: los que cambian de nombre o no calzan con uno conocido.
const revisar = (e) => e.origen !== "tabla" || e.nombre !== e.original;

function Estado({ item }) {
  if (item.estado === "validando") return <span className="pd-muted">Validando…</span>;
  if (item.estado === "cargando") return <span className="pd-muted">Cargando…</span>;
  if (item.estado === "error") return <span className="text-danger">{item.error}</span>;
  if (item.estado === "cargado") {
    const r = item.resultado;
    return (
      <span className="text-success">
        <i className="bi bi-check-circle-fill" aria-hidden="true" /> Cargado: {formatNum(r.insertadas)} filas
        {r.eliminadas > 0 && ` (reemplazó ${formatNum(r.eliminadas)})`}
      </span>
    );
  }
  if (!item.previa?.cartera) return <span className="text-warning">Elige la cartera</span>;
  const avisos = (item.previa.avisos || []).filter((a) => a.nivel === "warning").length + (item.lote ? 1 : 0);
  if (!item.previa.validas) return <span className="text-danger">Sin filas válidas</span>;
  return avisos ? (
    <span className="text-warning">
      <i className="bi bi-exclamation-triangle-fill" aria-hidden="true" /> {avisos} {avisos === 1 ? "aviso" : "avisos"}
    </span>
  ) : (
    <span className="text-success">
      <i className="bi bi-check-circle" aria-hidden="true" /> Listo
    </span>
  );
}

function Detalle({ item, onEjecutivo, onRechazos, busy }) {
  const [todos, setTodos] = useState(false);
  const p = item.previa;
  const avisos = [...(item.lote ? [{ nivel: "warning", texto: item.lote }] : []), ...(p.avisos || [])];
  const ejecutivos = todos ? p.ejecutivos : p.ejecutivos.filter(revisar);
  return (
    <div className="ct-detalle">
      {avisos.map((a, i) => (
        <div key={i} className={`alert py-2 mb-2 ${a.nivel === "warning" ? "alert-warning" : "alert-light border"}`}>
          <i className={`bi ${a.nivel === "warning" ? "bi-exclamation-triangle" : "bi-info-circle"} me-1`} aria-hidden="true" />
          {a.texto}
        </div>
      ))}

      <div className="d-flex flex-wrap align-items-baseline justify-content-between gap-2 mt-3">
        <h3 className="pd-section-title mb-0">Ejecutivos del archivo</h3>
        <label className="pd-muted small">
          <input type="checkbox" className="form-check-input me-1" checked={todos} onChange={(e) => setTodos(e.target.checked)} />
          Ver todos ({p.ejecutivos.length})
        </label>
      </div>
      <p className="pd-muted small mb-2">
        Cada nombre se lleva al ejecutivo ya conocido (cargado en la cartera o en la nómina). Lo que elijas a mano se guarda al cargar y se usa
        en las próximas cargas.
      </p>
      <div className="pd-table-scroll">
        <table className="pd-table pd-table-plain pd-table-compact">
          <thead>
            <tr>
              <th>En el archivo</th>
              <th className="pd-num">Filas</th>
              <th>Se carga como</th>
              <th>Origen</th>
            </tr>
          </thead>
          <tbody>
            {ejecutivos.map((e) => {
              const opciones = [...new Set([...(e.candidatos || []), e.nombre, ...p.opciones_ejecutivo])].filter((n) => n && n !== e.original);
              return (
                <tr key={e.original}>
                  <td>{e.original}</td>
                  <td className="pd-num">{formatNum(e.filas)}</td>
                  <td>
                    <select
                      className="form-select form-select-sm"
                      value={e.nombre}
                      onChange={(ev) => onEjecutivo(e.original, ev.target.value)}
                      disabled={Boolean(busy) || item.estado === "cargado"}
                    >
                      <option value={e.original}>Como viene: {e.original}</option>
                      {opciones.map((n) => (
                        <option key={n} value={n}>
                          {n}
                        </option>
                      ))}
                    </select>
                  </td>
                  <td className={ORIGEN[e.origen]?.clase}>
                    {ORIGEN[e.origen]?.texto || e.origen}
                    {e.origen === "ambiguo" && `: ${e.candidatos.join(" / ")}`}
                  </td>
                </tr>
              );
            })}
            {!ejecutivos.length && (
              <tr>
                <td colSpan={4} className="pd-muted">Todos los ejecutivos calzan con los ya cargados en la cartera.</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {p.muestra_rechazos.length > 0 && (
        <>
          <div className="d-flex flex-wrap align-items-baseline justify-content-between gap-2 mt-3">
            <h3 className="pd-section-title mb-0">
              Rechazos{p.rechazadas > p.muestra_rechazos.length && ` (primeros ${p.muestra_rechazos.length} de ${formatNum(p.rechazadas)})`}
            </h3>
            <button type="button" className="pd-btn pd-btn-ghost pd-btn-sm" onClick={onRechazos} disabled={Boolean(busy)}>
              <i className="bi bi-file-earmark-excel" aria-hidden="true" /> Descargar rechazos
            </button>
          </div>
          <div className="pd-table-scroll">
            <table className="pd-table pd-table-plain pd-table-compact">
              <thead>
                <tr>
                  <th className="pd-num">Fila</th>
                  {p.columnas_rechazos.map((c) => (
                    <th key={c}>{c}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {p.muestra_rechazos.map((r, i) => (
                  <tr key={`${r.fila}-${i}`}>
                    <td className="pd-num">{r.fila}</td>
                    {p.columnas_rechazos.map((c) => (
                      <td key={c}>{r[c] ?? ""}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </div>
  );
}

export default function CarterizadosPage() {
  const dataVersion = useDataVersion();
  const [resumen, setResumen] = useState([]);
  const [mes, setMes] = useState(() => mesClave(new Date()));
  const [items, setItems] = useState([]);
  const [abierto, setAbierto] = useState(null);
  const [arrastrando, setArrastrando] = useState(false);
  const [busy, setBusy] = useState("");
  const [error, setError] = useState("");
  const inputRef = useRef(null);
  const mesRef = useRef(mes);
  mesRef.current = mes;

  async function loadResumen() {
    try {
      setResumen(await fetchCarterizadosResumen());
    } catch (err) {
      setError(err.message);
    }
  }

  useEffect(() => {
    loadResumen();
  }, [dataVersion]);

  const actualizar = (id, cambios) => setItems((prev) => prev.map((it) => (it.id === id ? { ...it, ...cambios } : it)));

  async function validar(item, cambios = {}) {
    const next = { ...item, ...cambios };
    actualizar(item.id, { ...cambios, estado: "validando", error: "" });
    try {
      const previa = await previsualizarCarterizado({ archivo: next.file, cartera: next.cartera, mes: mesRef.current, ejecutivos: next.manual });
      actualizar(item.id, { estado: "listo", previa, cartera: previa.cartera || next.cartera });
    } catch (err) {
      actualizar(item.id, { estado: "error", error: err.message, previa: null });
    }
  }

  function agregarArchivos(lista) {
    const nuevos = [...lista]
      .filter((f) => /\.xlsx$/i.test(f.name))
      .map((file) => ({ id: siguienteId++, file, cartera: "", manual: {}, estado: "validando", previa: null, incluir: true }));
    if (nuevos.length < lista.length) {
      setError("Solo se aceptan archivos Excel .xlsx");
    } else {
      setError("");
    }
    setItems((prev) => [...prev.filter((it) => it.estado !== "cargado"), ...nuevos]);
    nuevos.forEach((item) => validar(item));
  }

  function onDrop(event) {
    event.preventDefault();
    setArrastrando(false);
    agregarArchivos(event.dataTransfer.files || []);
  }

  function cambiarMes(valor) {
    setMes(valor);
    mesRef.current = valor;
    items.filter((it) => it.estado !== "cargado").forEach((it) => validar(it));
  }

  function onEjecutivo(item, original, nombre) {
    validar(item, { manual: { ...item.manual, [original]: nombre === original ? "" : nombre } });
  }

  function quitar(id) {
    setItems((prev) => prev.filter((it) => it.id !== id));
  }

  // Dos archivos del lote que cargan la misma cartera y mes: el ultimo reemplaza al anterior.
  const conLote = items.map((it, i) => {
    const meses = (it.previa?.meses || []).map((m) => m.periodo);
    const choca = items.slice(0, i).find(
      (otro) =>
        otro.incluir &&
        otro.estado === "listo" &&
        otro.previa?.cartera &&
        otro.previa.cartera === it.previa?.cartera &&
        (otro.previa.meses || []).some((m) => meses.includes(m.periodo))
    );
    return choca && it.estado === "listo"
      ? { ...it, lote: `Otro archivo del lote (${choca.file.name}) también carga ${it.previa.nombre} en ese mes: este lo reemplazará.` }
      : it;
  });

  const cargables = conLote.filter((it) => it.incluir && it.estado === "listo" && it.previa?.cartera && it.previa.validas > 0);
  const conAvisos = cargables.filter((it) => it.lote || (it.previa.avisos || []).some((a) => a.nivel === "warning"));

  async function cargarTodo() {
    if (!cargables.length) return;
    if (
      conAvisos.length &&
      !window.confirm(`${conAvisos.length} de ${cargables.length} archivos tienen avisos (${conAvisos.map((it) => it.file.name).join(", ")}). ¿Cargar igual?`)
    ) {
      return;
    }
    setBusy("cargar");
    setError("");
    for (const it of cargables) {
      actualizar(it.id, { estado: "cargando" });
      try {
        const resultado = await cargarCarterizado({ archivo: it.file, cartera: it.previa.cartera, mes: mesRef.current, ejecutivos: it.manual });
        actualizar(it.id, { estado: "cargado", resultado });
      } catch (err) {
        actualizar(it.id, { estado: "error", error: err.message });
      }
    }
    setBusy("");
    await loadResumen();
  }

  async function descargar(key, accion) {
    setBusy(key);
    setError("");
    try {
      const file = await accion();
      saveDownload(file.blob, file.filename);
    } catch (err) {
      setError(err.message);
    } finally {
      setBusy("");
    }
  }

  const validando = items.some((it) => it.estado === "validando" || it.estado === "cargando");

  return (
    <div className="pd-page">
      <PageHeader
        title="Carga de carterizados"
        subtitle="Suelta los Excel del mes: se reconoce la cartera, se validan y se ajustan los nombres de ejecutivos. Cada carga reemplaza completo el mes en la tabla de su cartera."
        breadcrumb={BREADCRUMB}
      />

      {error && <div className="alert alert-danger">{error}</div>}

      <SectionCard
        title="Archivos"
        actions={
          <label className="d-flex align-items-center gap-2 mb-0">
            <span className="pd-label mb-0">Mes de carga</span>
            <select className="form-select form-select-sm" value={mes} onChange={(e) => cambiarMes(e.target.value)} disabled={Boolean(busy)}>
              {opcionesMes().map((m) => (
                <option key={m} value={m}>
                  {formatPeriodo(m)}
                </option>
              ))}
              <option value={MES_DEL_ARCHIVO}>El que dice el archivo</option>
            </select>
          </label>
        }
      >
        <div
          className={`ct-drop${arrastrando ? " is-over" : ""}`}
          onDragOver={(e) => {
            e.preventDefault();
            setArrastrando(true);
          }}
          onDragLeave={() => setArrastrando(false)}
          onDrop={onDrop}
          onClick={() => inputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => (e.key === "Enter" || e.key === " ") && inputRef.current?.click()}
        >
          <i className="bi bi-cloud-arrow-up" aria-hidden="true" />
          <strong>Arrastra aquí los Excel de carterizado</strong>
          <span className="pd-muted">
            o haz clic para elegirlos. Uno o varios a la vez.{" "}
            {mes ? `Todas las filas se cargan en ${formatPeriodo(mes)}.` : "Cada fila se carga en el mes que indica su columna de mes."}
          </span>
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx"
            multiple
            hidden
            onChange={(e) => {
              agregarArchivos(e.target.files || []);
              e.target.value = "";
            }}
          />
        </div>

        {items.length > 0 && (
          <>
            <div className="pd-table-scroll mt-3">
              <table className="pd-table pd-table-plain pd-table-compact">
                <thead>
                  <tr>
                    <th aria-label="Incluir" />
                    <th>Archivo</th>
                    <th>Cartera</th>
                    <th>Mes</th>
                    <th className="pd-num">Válidas</th>
                    <th className="pd-num">Hoy en la tabla</th>
                    <th className="pd-num">Rechazadas</th>
                    <th>Estado</th>
                    <th />
                  </tr>
                </thead>
                <tbody>
                  {conLote.map((it) => {
                    const p = it.previa;
                    const hoy = (p?.meses || []).reduce((t, m) => t + (m.filas_actuales || 0), 0);
                    const puedeAbrir = Boolean(p?.cartera) && it.estado !== "error";
                    return (
                      <Fragment key={it.id}>
                        <tr>
                          <td>
                            <input
                              type="checkbox"
                              className="form-check-input"
                              checked={it.incluir}
                              disabled={it.estado === "cargado" || Boolean(busy)}
                              onChange={(e) => actualizar(it.id, { incluir: e.target.checked })}
                              aria-label={`Incluir ${it.file.name}`}
                            />
                          </td>
                          <td>{it.file.name}</td>
                          <td>
                            <select
                              className="form-select form-select-sm"
                              value={it.cartera}
                              onChange={(e) => validar(it, { cartera: e.target.value, manual: {} })}
                              disabled={it.estado === "cargado" || it.estado === "cargando" || Boolean(busy)}
                            >
                              <option value="">Elegir…</option>
                              {resumen.map((c) => (
                                <option key={c.codigo} value={c.codigo}>
                                  {c.nombre}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td>{(p?.meses || []).map((m) => formatPeriodo(m.periodo)).join(", ")}</td>
                          <td className="pd-num">{p?.cartera ? formatNum(p.validas) : ""}</td>
                          <td className="pd-num">{p?.cartera ? formatNum(hoy) : ""}</td>
                          <td className="pd-num">{p?.cartera ? formatNum(p.rechazadas) : ""}</td>
                          <td>
                            <Estado item={it} />
                          </td>
                          <td className="pd-num text-nowrap">
                            {puedeAbrir && (
                              <button type="button" className="pd-btn pd-btn-ghost pd-btn-sm" onClick={() => setAbierto(abierto === it.id ? null : it.id)}>
                                <i className={`bi ${abierto === it.id ? "bi-chevron-up" : "bi-chevron-down"}`} aria-hidden="true" /> Detalle
                              </button>
                            )}
                            {it.estado !== "cargando" && (
                              <button
                                type="button"
                                className="pd-btn pd-btn-ghost pd-btn-sm pd-btn-danger-text"
                                onClick={() => quitar(it.id)}
                                disabled={Boolean(busy)}
                                aria-label={`Quitar ${it.file.name}`}
                              >
                                <i className="bi bi-x-lg" aria-hidden="true" />
                              </button>
                            )}
                          </td>
                        </tr>
                        {abierto === it.id && puedeAbrir && (
                          <tr>
                            <td colSpan={9}>
                              <Detalle
                                item={it}
                                busy={busy}
                                onEjecutivo={(original, nombre) => onEjecutivo(it, original, nombre)}
                                onRechazos={() =>
                                  descargar(`rech-${it.id}`, () =>
                                    downloadCarterizadoRechazos({ archivo: it.file, cartera: p.cartera, mes, ejecutivos: it.manual })
                                  )
                                }
                              />
                            </td>
                          </tr>
                        )}
                      </Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="d-flex flex-wrap align-items-center gap-3 mt-3">
              <button type="button" className="pd-btn pd-btn-primary" onClick={cargarTodo} disabled={!cargables.length || validando || Boolean(busy)}>
                <i className="bi bi-cloud-upload" aria-hidden="true" />{" "}
                {busy === "cargar" ? "Cargando..." : `Cargar ${cargables.length} ${cargables.length === 1 ? "archivo" : "archivos"}`}
              </button>
              {cargables.length > 0 && (
                <span className="pd-muted">
                  Se reemplazan los meses indicados en {[...new Set(cargables.map((it) => it.previa.nombre))].join(", ")}.
                  {conAvisos.length > 0 && ` Revisa los avisos de ${conAvisos.length} ${conAvisos.length === 1 ? "archivo" : "archivos"}.`}
                </span>
              )}
            </div>
          </>
        )}
      </SectionCard>

      <SectionCard title="Estado por cartera" description="Últimos meses cargados en cada tabla y columnas que debe traer su Excel." bodyClassName="">
        <div className="pd-table-scroll">
          <table className="pd-table pd-table-plain pd-table-compact">
            <thead>
              <tr>
                <th>Cartera</th>
                <th>Últimos meses (filas)</th>
                <th>Última carga</th>
                <th>Columnas del Excel</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {resumen.map((c) => (
                <tr key={c.codigo}>
                  <td>
                    <strong>{c.nombre}</strong>
                    <div className="pd-muted small">{c.tabla}</div>
                  </td>
                  <td>{c.meses.map((m) => `${formatPeriodo(m.periodo)}: ${formatNum(m.filas)}`).join(" · ") || "—"}</td>
                  <td>{formatFecha(c.meses[0]?.ultima_carga)}</td>
                  <td className="small">
                    {c.columnas.join(", ")}
                    {c.aviso && <div className="pd-muted">{c.aviso}</div>}
                  </td>
                  <td className="pd-num">
                    <button
                      type="button"
                      className="pd-btn pd-btn-ghost pd-btn-sm"
                      onClick={() => descargar(`plantilla-${c.codigo}`, () => downloadCarterizadoPlantilla(c.codigo))}
                      disabled={Boolean(busy)}
                    >
                      <i className="bi bi-download" aria-hidden="true" /> Plantilla
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </SectionCard>
    </div>
  );
}

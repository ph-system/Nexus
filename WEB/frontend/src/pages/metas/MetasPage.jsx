import { useEffect, useRef, useState } from "react";
import { fetchMetas, fetchMetasEstado, guardarMetas } from "../../api";
import { PageHeader, SectionCard } from "../../components/productividad/ui";
import useDataVersion from "../../hooks/useDataVersion";

// Ingreso de metas por negocio (services/metas_service.py en el backend).
// 1. Se elige el mes: cada negocio muestra si ya tiene metas.
// 2. Se elige el negocio. Si el mes no tiene metas, la tabla viene con las del ultimo mes ingresado, sin guardar.
// 3. "Guardar" reemplaza las metas del mes. Los avisos del backend piden confirmar.
// Las columnas las describe el backend; los valores viajan como texto, tal como se escriben.

const BREADCRUMB = [{ label: "Inicio", to: "/" }];

const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const SALIR = "Tienes cambios sin guardar. ¿Descartarlos?";

function mesTexto(periodo) {
  const [anio, mes] = String(periodo || "").split("-");
  return anio && mes ? `${MESES[Number(mes) - 1]} ${anio}` : "";
}

const mesClave = (fecha) => `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, "0")}`;

// Mes siguiente, el actual y los 12 anteriores.
function opcionesMes() {
  const hoy = new Date();
  return Array.from({ length: 14 }, (_, i) => mesClave(new Date(hoy.getFullYear(), hoy.getMonth() + 1 - i, 1)));
}

const ESTADO = {
  cargado: { clase: "is-ok", icono: "bi-check-circle-fill", texto: () => "Ingresadas" },
  hereda: { clase: "is-hereda", icono: "bi-arrow-return-right", texto: (n) => `Rigen las de ${mesTexto(n.desde)}` },
  falta: { clase: "is-falta", icono: "bi-exclamation-circle-fill", texto: () => "Sin metas" },
};

let siguienteId = 1;
const conId = (fila, nueva = false) => ({ id: siguienteId++, nueva, valores: fila });

// Separa los miles de un monto escrito sin puntos; si no es un numero entero, lo deja igual.
function conMiles(texto) {
  const limpio = String(texto || "").replace(/[.\s$]/g, "");
  return /^\d+$/.test(limpio) ? limpio.replace(/\B(?=(\d{3})+(?!\d))/g, ".") : texto;
}

function etiqueta(col, valor) {
  return col.opciones.find((o) => o.value.toLowerCase() === String(valor || "").toLowerCase())?.label || valor;
}

function Celda({ col, fila, onChange, disabled, listId, etiquetaFila }) {
  const valor = fila.valores[col.campo] ?? "";
  if (col.derivado) {
    return <span className="pd-muted">{etiqueta(col, valor)}</span>;
  }
  if (col.clave && !fila.nueva) {
    return valor ? etiqueta(col, valor) : <span className="pd-muted">Todos</span>;
  }
  const nombre = `${col.titulo}${etiquetaFila ? `, ${etiquetaFila}` : ""}`;
  if (col.tipo === "opcion") {
    return (
      <select className="form-select form-select-sm" value={valor} onChange={(e) => onChange(e.target.value)} disabled={disabled} aria-label={nombre}>
        <option value="">{col.opcional ? "Todos" : "Elegir…"}</option>
        {col.opciones.map((o) => (
          <option key={o.value} value={o.value}>
            {o.label}
          </option>
        ))}
      </select>
    );
  }
  const numero = col.tipo !== "texto";
  return (
    <input
      type="text"
      inputMode={numero ? "decimal" : undefined}
      className={`form-control form-control-sm${numero ? " metas-numero" : " metas-texto"}${col.tipo === "monto" ? " metas-monto" : ""}`}
      value={valor}
      list={numero ? undefined : listId}
      onChange={(e) => onChange(e.target.value)}
      onFocus={numero ? (e) => e.target.select() : undefined}
      onBlur={col.tipo === "monto" ? () => conMiles(valor) !== valor && onChange(conMiles(valor)) : undefined}
      disabled={disabled}
      aria-label={nombre}
    />
  );
}

function Seccion({ seccion, sugerencias, mes, onFilas, disabled }) {
  const { columnas, filas } = seccion;
  const claves = columnas.filter((c) => c.clave);
  const puedeAgregar = !seccion.unica || !filas.length;
  const listId = (col) => (sugerencias[col.campo] ? `metas-${seccion.codigo}-${col.campo}` : undefined);

  function cambiar(id, col, valor) {
    const actual = filas.find((f) => f.id === id);
    const valores = { ...actual.valores, [col.campo]: valor };
    columnas.forEach((c) => {
      if (c.derivado?.de === col.campo) valores[c.campo] = c.derivado.valores[valor] || "";
    });
    onFilas(
      filas.map((f) => {
        if (f.id === id) return { ...f, valores };
        // Un peso compartido (ej. el del producto) se escribe una vez y cambia en todas sus filas.
        const mismoGrupo = col.compartido && valores[col.compartido] && f.valores[col.compartido] === valores[col.compartido];
        return mismoGrupo ? { ...f, valores: { ...f.valores, [col.campo]: valor } } : f;
      })
    );
  }

  const agregar = () => onFilas([...filas, conId(Object.fromEntries(columnas.map((c) => [c.campo, ""])), true)]);

  return (
    <div className="metas-seccion">
      <h3 className="pd-section-title mb-1">{seccion.titulo}</h3>
      {seccion.descripcion && <p className="pd-muted small mb-2">{seccion.descripcion}</p>}
      {seccion.origen && (
        <div className="alert alert-info py-2 mb-2">
          <i className="bi bi-info-circle me-1" aria-hidden="true" />
          En {mesTexto(mes)} aún no hay metas ingresadas. Se muestran las de {mesTexto(seccion.origen)} para partir de ellas; no quedan ingresadas hasta que guardes.
        </div>
      )}
      {filas.length > 0 && (
        <div className="pd-table-scroll">
          <table className="pd-table pd-table-plain pd-table-compact metas-tabla">
            <thead>
              <tr>
                {columnas.map((c) => (
                  <th key={c.campo} title={c.ayuda || undefined}>
                    {c.titulo}
                    {c.ayuda && <i className="bi bi-question-circle ms-1" aria-hidden="true" />}
                  </th>
                ))}
                <th aria-label="Quitar" />
              </tr>
            </thead>
            <tbody>
              {filas.map((fila) => {
                const nombre = claves.map((c) => etiqueta(c, fila.valores[c.campo])).filter(Boolean).join(" · ");
                return (
                  <tr key={fila.id}>
                    {columnas.map((c) => (
                      <td key={c.campo}>
                        <Celda col={c} fila={fila} etiquetaFila={nombre} listId={listId(c)} onChange={(v) => cambiar(fila.id, c, v)} disabled={disabled} />
                      </td>
                    ))}
                    <td>
                      <button
                        type="button"
                        className="pd-btn pd-btn-ghost pd-btn-sm pd-btn-danger-text"
                        onClick={() => onFilas(filas.filter((f) => f.id !== fila.id))}
                        disabled={disabled}
                        title="Quitar la fila"
                        aria-label={`Quitar ${nombre || seccion.titulo}`}
                      >
                        <i className="bi bi-x-lg" aria-hidden="true" />
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      {puedeAgregar && (
        <button type="button" className="pd-btn pd-btn-ghost pd-btn-sm mt-2" onClick={agregar} disabled={disabled}>
          <i className="bi bi-plus-lg" aria-hidden="true" /> {seccion.unica ? "Agregar meta" : "Agregar fila"}
        </button>
      )}
      {Object.entries(sugerencias).map(
        ([campo, valores]) =>
          columnas.some((c) => c.campo === campo) && (
            <datalist key={campo} id={`metas-${seccion.codigo}-${campo}`}>
              {valores.map((v) => (
                <option key={v} value={v} />
              ))}
            </datalist>
          )
      )}
    </div>
  );
}

// Solo los valores, para saber si algo cambio respecto de lo que trajo el backend.
const contenido = (secciones) => JSON.stringify((secciones || []).map((s) => s.filas.map((f) => f.valores)));

export default function MetasPage() {
  const dataVersion = useDataVersion();
  const [mes, setMes] = useState(() => mesClave(new Date()));
  const [negocio, setNegocio] = useState("");
  const [estados, setEstados] = useState([]);
  const [metas, setMetas] = useState(null);
  const [original, setOriginal] = useState("");
  const [cargando, setCargando] = useState(false);
  const [guardando, setGuardando] = useState(false);
  const [error, setError] = useState("");
  const [avisos, setAvisos] = useState([]);
  const [mensaje, setMensaje] = useState("");
  const pedido = useRef(0);

  const conCambios = Boolean(metas) && contenido(metas.secciones) !== original;
  const propuesta = Boolean(metas) && metas.secciones.some((s) => s.origen);

  useEffect(() => {
    let vigente = true;
    fetchMetasEstado(mes)
      .then((datos) => vigente && setEstados(datos))
      .catch((err) => vigente && setError(err.message));
    return () => {
      vigente = false;
    };
  }, [mes, dataVersion]);

  async function abrir(codigo, periodo) {
    const n = ++pedido.current;
    setCargando(true);
    setError("");
    setAvisos([]);
    setMensaje("");
    try {
      const datos = await fetchMetas(codigo, periodo);
      if (n !== pedido.current) return;
      const secciones = datos.secciones.map((s) => ({ ...s, filas: s.filas.map((f) => conId(f)) }));
      setMetas({ ...datos, secciones });
      setOriginal(contenido(secciones));
    } catch (err) {
      if (n !== pedido.current) return;
      setMetas(null);
      setError(err.message);
    } finally {
      if (n === pedido.current) setCargando(false);
    }
  }

  // Cerrar o recargar la pestaña con cambios pide confirmacion del navegador.
  useEffect(() => {
    if (!conCambios) return undefined;
    const avisar = (e) => e.preventDefault();
    window.addEventListener("beforeunload", avisar);
    return () => window.removeEventListener("beforeunload", avisar);
  }, [conCambios]);

  const puedeSalir = () => !conCambios || window.confirm(SALIR);

  function elegirNegocio(codigo) {
    if (codigo === negocio || !puedeSalir()) return;
    setNegocio(codigo);
    setMetas(null);
    abrir(codigo, mes);
  }

  function elegirMes(valor) {
    if (!puedeSalir()) return;
    setMes(valor);
    setMetas(null);
    if (negocio) abrir(negocio, valor);
  }

  function cambiarFilas(codigo, filas) {
    setAvisos([]);
    setMensaje("");
    setMetas((prev) => ({ ...prev, secciones: prev.secciones.map((s) => (s.codigo === codigo ? { ...s, filas } : s)) }));
  }

  async function guardar(confirmar) {
    setGuardando(true);
    setError("");
    setMensaje("");
    try {
      const secciones = Object.fromEntries(metas.secciones.map((s) => [s.codigo, s.filas.map((f) => f.valores)]));
      const res = await guardarMetas(metas.codigo, metas.periodo, { version: metas.version, secciones, confirmar });
      if (!res.guardado) {
        setAvisos(res.avisos);
        return;
      }
      await abrir(metas.codigo, metas.periodo);
      setEstados(await fetchMetasEstado(metas.periodo));
      const { agregadas, modificadas, quitadas } = res.cambios;
      const partes = [
        [agregadas, "agregada", "agregadas"],
        [modificadas, "modificada", "modificadas"],
        [quitadas, "quitada", "quitadas"],
      ].filter(([n]) => n > 0);
      const detalle = partes.map(([n, una, varias]) => `${n} ${n === 1 ? una : varias}`).join(", ");
      setMensaje(`Metas de ${metas.titulo}, ${mesTexto(metas.periodo)}, guardadas${detalle ? `: ${detalle}` : " sin cambios"}.`);
    } catch (err) {
      setAvisos([]);
      setError(err.message);
    } finally {
      setGuardando(false);
    }
  }

  return (
    <div className="pd-page">
      <PageHeader
        title="Ingreso de metas"
        subtitle="Metas y pesos mensuales de cada negocio. Las productividades las usan apenas se guardan."
        breadcrumb={BREADCRUMB}
      />

      <SectionCard
        title="Negocios"
        description={`Estado de las metas de ${mesTexto(mes)}. Elige un negocio para ingresarlas o corregirlas.`}
        actions={
          <label className="d-flex align-items-center gap-2 mb-0">
            <span className="pd-label mb-0">Mes</span>
            <select className="form-select form-select-sm" value={mes} onChange={(e) => elegirMes(e.target.value)} disabled={guardando}>
              {opcionesMes().map((m) => (
                <option key={m} value={m}>
                  {mesTexto(m)}
                </option>
              ))}
            </select>
          </label>
        }
      >
        <div className="metas-negocios">
          {estados.map((n) => {
            const estado = ESTADO[n.estado];
            return (
              <button
                key={n.codigo}
                type="button"
                className={`metas-negocio ${estado.clase}${negocio === n.codigo ? " is-activo" : ""}`}
                aria-pressed={negocio === n.codigo}
                onClick={() => elegirNegocio(n.codigo)}
                disabled={guardando}
              >
                <strong>{n.titulo}</strong>
                <span>
                  <i className={`bi ${estado.icono}`} aria-hidden="true" /> {estado.texto(n)}
                </span>
              </button>
            );
          })}
        </div>
      </SectionCard>

      {error && <div className="alert alert-danger metas-mensaje">{error}</div>}
      {mensaje && (
        <div className="alert alert-success" role="status">
          {mensaje}
        </div>
      )}
      {cargando && !metas && <p className="pd-muted">Cargando metas…</p>}

      {metas && (
        <SectionCard title={`${metas.titulo} · ${mesTexto(metas.periodo)}`}>
          {metas.hereda && (
            <p className="pd-muted small">Estas metas siguen rigiendo en los meses siguientes hasta que se ingresen otras.</p>
          )}
          {metas.secciones.map((s) => (
            <Seccion
              key={s.codigo}
              seccion={s}
              sugerencias={metas.sugerencias}
              mes={metas.periodo}
              onFilas={(filas) => cambiarFilas(s.codigo, filas)}
              disabled={guardando || cargando}
            />
          ))}

          {avisos.length > 0 && (
            <div className="alert alert-warning mt-3 mb-0" role="alert">
              <strong>Aún no se guarda. Revisa antes de confirmar:</strong>
              <ul className="mb-0 mt-1">
                {avisos.map((a) => (
                  <li key={a}>{a}</li>
                ))}
              </ul>
            </div>
          )}

          <div className="d-flex flex-wrap align-items-center gap-3 mt-3">
            <button
              type="button"
              className="pd-btn pd-btn-primary"
              onClick={() => guardar(avisos.length > 0)}
              disabled={guardando || cargando || (!conCambios && !propuesta)}
            >
              <i className="bi bi-check-lg" aria-hidden="true" />{" "}
              {guardando ? "Guardando…" : avisos.length ? "Guardar de todas formas" : `Guardar metas de ${mesTexto(metas.periodo)}`}
            </button>
            {conCambios && (
              <button type="button" className="pd-btn pd-btn-ghost" onClick={() => abrir(metas.codigo, metas.periodo)} disabled={guardando || cargando}>
                Descartar cambios
              </button>
            )}
            {conCambios && !avisos.length && <span className="pd-muted">Hay cambios sin guardar.</span>}
          </div>
        </SectionCard>
      )}
    </div>
  );
}

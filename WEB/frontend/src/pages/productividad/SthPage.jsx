import { Fragment, useEffect, useMemo, useState } from "react";
import { downloadSthExcel, fetchSthDetail, fetchSthFilters, fetchSthGeneral, fetchSthMetas, fetchSthOperationsDetail } from "../../api";
import { useAuth } from "../../auth/AuthContext";
import NegociosCard from "../../components/productividad/NegociosCard";
import NegociosDetalleCard from "../../components/productividad/NegociosDetalleCard";
import { EmptyRow, Field, FilterBar, LoadingState, MetasBlock, MetasButton, MetasDrawer, PageHeader, Pagination, SectionCard, StatusLegend, ViewTabs, cumplimientoClass, cumplimientoLegendItems, phoenixGrupalAlFinal, exportFileName } from "../../components/productividad/ui";
import useDataVersion, { fechaVigente, conCambios } from "../../hooks/useDataVersion";
import useExcelDownload from "../../hooks/useExcelDownload";

const initialFilters = {
  periodo: "",
  ejecutivo: "",
};

const initialOperationsFilters = {
  operacion: "",
  producto: "",
  ciclo: "",
  contenido: "",
  ultima_gestion: "",
  mejor_gestion: "",
};

const productLabel = {
  hipotecario: "Hipotecario",
  consumo: "Consumo",
  pyme: "Pyme",
  tarjeta: "TC",
  hipotecario_digital: "Hipoteca Digital",
  consumo_digital: "Consumo Digital",
  multiproducto: "Multiproducto",
};

function formatPct(value) {
  if (value === null || value === undefined) {
    return "-";
  }
  return `${Number(value || 0).toFixed(1)}%`;
}


// Los cumplimientos de meta se muestran sin decimales.
function formatCumpl(value) {
  if (value === null || value === undefined) {
    return "-";
  }
  return `${Number(value || 0).toFixed(0)}%`;
}

function formatMoney(value) {
  return new Intl.NumberFormat("es-CL", {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Number(value || 0));
}

function formatMM(value) {
  return formatMoney(Number(value || 0) / 1000000);
}

// Fecha ISO (yyyy-mm-dd) como dd-mm-yyyy; vacia se muestra como guion suave.
function formatFecha(value) {
  const texto = String(value || "").slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(texto)) {
    return <span className="pd-cell-muted">—</span>;
  }
  return `${texto.slice(8, 10)}-${texto.slice(5, 7)}-${texto.slice(0, 4)}`;
}

// Fecha ISO como dd-mm-yyyy en texto plano (para copiar a Excel); vacia queda vacia.
function fechaPlana(value) {
  const texto = String(value || "").slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(texto) ? `${texto.slice(8, 10)}-${texto.slice(5, 7)}-${texto.slice(0, 4)}` : "";
}

function escaparHtml(value) {
  return String(value ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// Copia filas al portapapeles como tabla plana: un encabezado, sin colores ni celdas combinadas.
// Excel toma la version HTML; las columnas "texto" van con formato texto para que la operacion
// y los telefonos no se pasen a notacion cientifica. El texto con tabulaciones queda de respaldo.
async function copiarTablaPlana(columnas, filas) {
  const valores = filas.map((fila) => columnas.map((col) => String(col.valor(fila) ?? "")));
  const tsv = [columnas.map((col) => col.titulo), ...valores].map((linea) => linea.join("\t")).join("\r\n");
  const html =
    "<table><thead><tr>" +
    columnas.map((col) => `<th>${escaparHtml(col.titulo)}</th>`).join("") +
    "</tr></thead><tbody>" +
    valores
      .map(
        (linea) =>
          "<tr>" +
          linea
            .map((valor, idx) => (columnas[idx].texto ? `<td style="mso-number-format:'\\@'">${escaparHtml(valor)}</td>` : `<td>${escaparHtml(valor)}</td>`))
            .join("") +
          "</tr>"
      )
      .join("") +
    "</tbody></table>";
  if (window.ClipboardItem && navigator.clipboard?.write) {
    await navigator.clipboard.write([
      new window.ClipboardItem({
        "text/html": new Blob([html], { type: "text/html" }),
        "text/plain": new Blob([tsv], { type: "text/plain" }),
      }),
    ]);
  } else {
    await navigator.clipboard.writeText(tsv);
  }
}

function textoOGuion(value) {
  return value ? value : <span className="pd-cell-muted">—</span>;
}

function gestionOSin(value) {
  return value ? value : <span className="pd-cell-muted">Sin gestión</span>;
}

// El periodo se muestra como yyyy-mm; el valor que va al backend no cambia.
function formatPeriodo(value) {
  return String(value || "").slice(0, 7);
}

export default function SthPage() {
  const dataVersion = useDataVersion();
  const [view, setView] = useState("general");
  const [filters, setFilters] = useState(initialFilters);
  const [operationsFilters, setOperationsFilters] = useState(initialOperationsFilters);
  const [operationSearch, setOperationSearch] = useState("");
  const [options, setOptions] = useState({ periodos: [], ejecutivos: [], productos_detalle: [], ciclos: [], ultimas_gestiones: [], mejores_gestiones: [] });
  const [generalRows, setGeneralRows] = useState([]);
  const [detailBlocks, setDetailBlocks] = useState([]);
  const [operationsRows, setOperationsRows] = useState([]);
  const [operationsTotal, setOperationsTotal] = useState(0);
  const [operationsPage, setOperationsPage] = useState(1);
  const [operationsPageSize, setOperationsPageSize] = useState(100);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [metasOpen, setMetasOpen] = useState(false);
  const [metas, setMetas] = useState([]);
  const { user } = useAuth();
  const esSuperAdmin = user?.role === "super_admin";
  // El RUT del detalle no se muestra a los ejecutivos (el backend tampoco lo envia).
  const verRut = user?.role !== "ejecutivo";
  const [copiado, setCopiado] = useState(false);

  // Copia la pagina del detalle que se esta viendo, plana, para pegar en Excel.
  async function copiarDetalle() {
    const columnas = [
      { titulo: "Ejecutivo", valor: (r) => r.ejecutivo },
      ...(verRut ? [{ titulo: "RUT", valor: (r) => r.rut, texto: true }] : []),
      { titulo: "Operación", valor: (r) => r.operacion, texto: true },
      { titulo: "Producto", valor: (r) => r.producto },
      { titulo: "Ciclo", valor: (r) => r.ciclo },
      { titulo: "Deuda", valor: (r) => Math.round(Number(r.deuda || 0)) },
      { titulo: "Contenido", valor: (r) => (Number(r.contenido || 0) === 1 ? "Sí" : "No") },
      { titulo: "Mejor gestión", valor: (r) => r.mejor_gestion || "SIN GESTION" },
      { titulo: "Usuario mejor gestión", valor: (r) => r.usuario_gestion },
      { titulo: "Fecha mejor gestión", valor: (r) => fechaPlana(r.gestion_fecha) },
      { titulo: "Teléfono mejor gestión", valor: (r) => r.telefono_gestion, texto: true },
      { titulo: "Fecha compromiso", valor: (r) => fechaPlana(r.fecha_compromiso) },
      { titulo: "Última gestión", valor: (r) => r.ultima_gestion || "SIN GESTION" },
      { titulo: "Fecha última gestión", valor: (r) => fechaPlana(r.ultima_gestion_fecha) },
      { titulo: "Teléfono última gestión", valor: (r) => r.ultima_gestion_telefono, texto: true },
    ];
    try {
      await copiarTablaPlana(columnas, operationsRows);
      setCopiado(true);
      window.setTimeout(() => setCopiado(false), 2000);
    } catch (err) {
      setError("No se pudo copiar la tabla.");
    }
  }
  const [descargando, descargar] = useExcelDownload();

  // Excel con los cumplimientos y el detalle de lo medible, solo para super admin.
  async function descargarExcel() {
    if (!filters.periodo) {
      return;
    }
    await descargar(() => downloadSthExcel(filters.periodo), setError);
  }

  useEffect(() => {
    async function loadFilters() {
      try {
        const data = await fetchSthFilters();
        setOptions(data);
        setFilters((prev) => conCambios(prev, {
          periodo: fechaVigente(prev.periodo, options.periodos, data.periodos),
        }));
      } catch (err) {
        setError(err.message);
      }
    }
    loadFilters();
  }, [dataVersion]);

  // Al cambiar el periodo, el filtro de ejecutivo solo ofrece los carterizados ese mes.
  useEffect(() => {
    if (!filters.periodo) {
      return;
    }
    fetchSthFilters(filters.periodo)
      .then((data) => {
        const disponibles = data.ejecutivos || [];
        const ultimas = data.ultimas_gestiones || [];
        const mejores = data.mejores_gestiones || [];
        setOptions((prev) => ({ ...prev, ejecutivos: disponibles, ultimas_gestiones: ultimas, mejores_gestiones: mejores }));
        setFilters((prev) => (prev.ejecutivo && !disponibles.includes(prev.ejecutivo) ? { ...prev, ejecutivo: "" } : prev));
        setOperationsFilters((prev) => {
          const cambios = {};
          if (prev.ultima_gestion && !ultimas.includes(prev.ultima_gestion)) cambios.ultima_gestion = "";
          if (prev.mejor_gestion && !mejores.includes(prev.mejor_gestion)) cambios.mejor_gestion = "";
          return Object.keys(cambios).length ? { ...prev, ...cambios } : prev;
        });
      })
      .catch((err) => setError(err.message));
  }, [filters.periodo, dataVersion]);

  useEffect(() => {
    const timer = window.setTimeout(() => {
      setOperationsFilters((prev) => ({ ...prev, operacion: operationSearch.trim() }));
      setOperationsPage(1);
    }, 450);

    return () => window.clearTimeout(timer);
  }, [operationSearch]);

  useEffect(() => {
    let vigente = true;
    async function loadData() {
      // Las pestañas de negocios cargan sus propios datos (NegociosCard y NegociosDetalleCard).
      if (!filters.periodo || view === "negocios" || view === "negocios-detalle") {
        return;
      }
      setLoading(true);
      setError("");
      try {
        if (view === "detalle") {
          const detail = await fetchSthOperationsDetail({
            ...filters,
            ...operationsFilters,
            page: operationsPage,
            page_size: operationsPageSize,
          });
          if (!vigente) return;
          setOperationsRows(detail.data || []);
          setOperationsTotal(Number(detail.total || 0));
        } else {
          const [general, detail] = await Promise.all([fetchSthGeneral(filters), fetchSthDetail(filters)]);
          if (!vigente) return;
          setGeneralRows(general);
          setDetailBlocks(detail);
        }
      } catch (err) {
        if (vigente) setError(err.message);
      } finally {
        if (vigente) setLoading(false);
      }
    }
    loadData();
    return () => {
      vigente = false;
    };
  }, [filters, operationsFilters, operationsPage, operationsPageSize, view, dataVersion]);

  // La columna Grupal solo existe en los periodos con bloque multiproducto (desde 2026-10).
  const conMultiproducto = useMemo(() => detailBlocks.some((block) => block.producto === "multiproducto"), [detailBlocks]);

  const generalHeaders = useMemo(
    () => [
      { key: "hipotecario", label: "Cump Hip" },
      { key: "consumo", label: "Cump Cons" },
      { key: "pyme", label: "Cump Pyme" },
      { key: "tarjeta", label: "Cump TC" },
      ...(conMultiproducto ? [{ key: "multiproducto", label: "Cump Multiproducto" }] : []),
    ],
    [conMultiproducto]
  );

  // La vista general no muestra la fila "Total general" que envia el backend.
  const generalDataRows = useMemo(() => generalRows.filter((row) => row.ejecutivo !== "Total general"), [generalRows]);

    // Las metas se cargan al abrir el panel, para el periodo seleccionado.
  useEffect(() => {
    if (!metasOpen || !filters.periodo) {
      return;
    }
    fetchSthMetas(filters)
      .then(setMetas)
      .catch((err) => setError(err.message));
  }, [metasOpen, filters.periodo, dataVersion]);

  function renderMetasDrawer() {
    const productos = Array.from(new Set(metas.map((meta) => meta.producto)));
    return (
      <MetasDrawer open={metasOpen} onClose={() => setMetasOpen(false)} subtitle={`Vigentes para ${formatPeriodo(filters.periodo) || "N/D"}`}>
        {productos.length ? (
          <div className="iv-drawer-grid">
            {productos.map((producto, idx) => (
              <MetasBlock key={producto} title={producto} accent={idx % 2 === 0 ? "consumo" : "hipot"}>
                <table className="pd-table pd-table-plain pd-table-compact pd-table-static">
                  <thead>
                    <tr>
                      <th>Tramo</th>
                      <th className="pd-num">Meta</th>
                      <th className="pd-num">Pondera</th>
                    </tr>
                  </thead>
                  <tbody>
                    {metas
                      .filter((meta) => meta.producto === producto)
                      .map((meta) => (
                        <tr key={`${producto}-${meta.tramo}`}>
                          <td>{meta.tramo}</td>
                          <td className="pd-num pd-cell-strong">{formatPct(meta.meta_contenido_pct)}</td>
                          <td className="pd-num">{formatPct(meta.ponderador_nivel_1_pct)}</td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </MetasBlock>
            ))}
          </div>
        ) : (
          <div className="alert alert-light border">No hay metas cargadas para este mes.</div>
        )}
      </MetasDrawer>
    );
  }

  function onChange(name, value) {
    setFilters((prev) => ({ ...prev, [name]: value }));
    setOperationsPage(1);
  }

  function onOperationsChange(name, value) {
    setOperationsFilters((prev) => ({ ...prev, [name]: value }));
    setOperationsPage(1);
  }

  function clearOperationsFilters() {
    setFilters((prev) => ({ ...prev, ejecutivo: "" }));
    setOperationsFilters(initialOperationsFilters);
    setOperationSearch("");
    setOperationsPage(1);
  }

  const operationsTotalPages = Math.max(1, Math.ceil(operationsTotal / operationsPageSize));
  const operationsFrom = operationsTotal ? (operationsPage - 1) * operationsPageSize + 1 : 0;
  const operationsTo = operationsTotal ? Math.min(operationsPage * operationsPageSize, operationsTotal) : 0;
  const hasOperationsFilters = filters.ejecutivo || operationSearch || Object.values(operationsFilters).some(Boolean);

  return (
    <div className="pd-page">
      <PageHeader title="Santander Hipotecario" subtitle="KPI hipotecario y productos asociados por ejecutivo y ciclo." />

      <FilterBar
        actions={
          <>
            {view === "detalle" && (
              <button type="button" className="pd-btn pd-btn-ghost" onClick={clearOperationsFilters} disabled={!hasOperationsFilters || loading}>
                <i className="bi bi-x-circle" aria-hidden="true" /> Limpiar filtros
              </button>
            )}
            {esSuperAdmin && (
              <button type="button" className="pd-btn pd-btn-secondary" onClick={descargarExcel} disabled={!filters.periodo || descargando}>
                <i className="bi bi-download" aria-hidden="true" /> {descargando ? "Descargando..." : "Descargar Excel"}
              </button>
            )}
            <MetasButton onClick={() => setMetasOpen(true)} />
          </>
        }
      >
        <Field label="Fecha">
          <select className="form-select" value={filters.periodo} onChange={(e) => onChange("periodo", e.target.value)}>
            {options.periodos.map((v) => (
              <option key={v} value={v}>
                {formatPeriodo(v)}
              </option>
            ))}
          </select>
        </Field>
        <Field label="Ejecutivo">
          <select className="form-select" value={filters.ejecutivo} onChange={(e) => onChange("ejecutivo", e.target.value)}>
            <option value="">Todos</option>
            {options.ejecutivos.map((v) => (
              <option key={v} value={v}>
                {String(v).toUpperCase()}
              </option>
            ))}
          </select>
        </Field>
        {view === "detalle" && (
          <>
            <Field label="Operación">
              <input className="form-control" value={operationSearch} onChange={(e) => setOperationSearch(e.target.value)} placeholder="Buscar operación" />
            </Field>
            <Field label="Producto">
              <select className="form-select" value={operationsFilters.producto} onChange={(e) => onOperationsChange("producto", e.target.value)}>
                <option value="">Todos</option>
                {options.productos_detalle.map((v) => (
                  <option key={v} value={v}>{v}</option>
                ))}
              </select>
            </Field>
            <Field label="Ciclo">
              <select className="form-select" value={operationsFilters.ciclo} onChange={(e) => onOperationsChange("ciclo", e.target.value)}>
                <option value="">Todos</option>
                {options.ciclos.map((v) => (
                  <option key={v} value={v}>{v}</option>
                ))}
              </select>
            </Field>
            <Field label="Contenido">
              <select className="form-select" value={operationsFilters.contenido} onChange={(e) => onOperationsChange("contenido", e.target.value)}>
                <option value="">Todos</option>
                <option value="1">Si</option>
                <option value="0">No</option>
              </select>
            </Field>
            <Field label="Mejor gestión">
              <select className="form-select" value={operationsFilters.mejor_gestion} onChange={(e) => onOperationsChange("mejor_gestion", e.target.value)}>
                <option value="">Todas</option>
                {options.mejores_gestiones.map((v) => (
                  <option key={v} value={v}>{v}</option>
                ))}
              </select>
            </Field>
            <Field label="Última gestión">
              <select className="form-select" value={operationsFilters.ultima_gestion} onChange={(e) => onOperationsChange("ultima_gestion", e.target.value)}>
                <option value="">Todas</option>
                {options.ultimas_gestiones.map((v) => (
                  <option key={v} value={v}>{v}</option>
                ))}
              </select>
            </Field>
          </>
        )}
      </FilterBar>

      {error && <div className="alert alert-danger">{error}</div>}

      {renderMetasDrawer()}

      <div className="pd-tabbed">
        <ViewTabs
          value={view}
          onChange={setView}
          options={[
            { value: "general", label: "Vista General", icon: "bi-grid" },
            { value: "desglosada", label: "Vista Desglosada", icon: "bi-layers" },
            { value: "detalle", label: "Detalle", icon: "bi-table" },
            { value: "negocios", label: "Negocios", icon: "bi-briefcase" },
            { value: "negocios-detalle", label: "Detalle negocios", icon: "bi-list-ul" },
          ]}
        />
        {view === "negocios" ? (
          <NegociosCard modulo="sth" periodo={filters.periodo} ejecutivo={filters.ejecutivo} exportName={exportFileName("STH", "negocios", formatPeriodo(filters.periodo))} />
        ) : view === "negocios-detalle" ? (
          <NegociosDetalleCard modulo="sth" periodo={filters.periodo} ejecutivo={filters.ejecutivo} exportName={exportFileName("STH", "negocios-detalle", formatPeriodo(filters.periodo))} />
        ) : (
        <SectionCard
          exportName={exportFileName("STH", view, formatPeriodo(filters.periodo))}
          actions={
            // Copiar para Excel: para todos menos ejecutivos (igual que el RUT).
            view === "detalle" && verRut ? (
              <button type="button" className="pd-btn pd-btn-ghost pd-btn-sm" onClick={copiarDetalle} disabled={loading || !operationsRows.length}>
                <i className={`bi ${copiado ? "bi-check2" : "bi-table"}`} aria-hidden="true" /> {copiado ? "Copiado" : "Copiar para Excel"}
              </button>
            ) : null
          }
          bodyClassName=""
          footer={
            loading ? null : view === "detalle" ? (
              <Pagination
                summary={
                  <span className="d-inline-flex align-items-center gap-3 flex-wrap">
                    <span>{`Mostrando ${operationsFrom}-${operationsTo} de ${operationsTotal} operaciones. Página ${operationsPage} de ${operationsTotalPages}.`}</span>
                    {/* Filas por pagina junto a la paginacion, donde se usa. */}
                    <label className="d-inline-flex align-items-center gap-2 mb-0">
                      <span className="pd-label">Filas por página</span>
                      <select
                        className="form-select form-select-sm w-auto"
                        value={operationsPageSize}
                        onChange={(e) => {
                          setOperationsPageSize(Number(e.target.value));
                          setOperationsPage(1);
                        }}
                      >
                        <option value={100}>100</option>
                        <option value={250}>250</option>
                        <option value={500}>500</option>
                      </select>
                    </label>
                  </span>
                }
                onPrev={() => setOperationsPage((prev) => Math.max(1, prev - 1))}
                onNext={() => setOperationsPage((prev) => Math.min(operationsTotalPages, prev + 1))}
                prevDisabled={operationsPage <= 1 || loading}
                nextDisabled={operationsPage >= operationsTotalPages || loading}
              />
            ) : (
              <StatusLegend items={cumplimientoLegendItems} />
            )
          }
        >
          {loading ? (
            <LoadingState />
          ) : view === "general" ? (
            <div className="pd-table-scroll">
              <table className="pd-table">
                <thead>
                  <tr>
                    <th rowSpan={2}>Ejecutivo</th>
                    <th colSpan={generalHeaders.length} className="pd-th-group-1 pd-group-start">Cumplimiento por producto</th>
                    <th colSpan={2} className="pd-th-group-2 pd-group-start">Producto trabajado</th>
                    <th rowSpan={2} className="pd-num pd-th-key pd-group-start">Cumplimiento Final</th>
                  </tr>
                  <tr>
                    {generalHeaders.map((h, idx) => (
                      <th key={h.key} className={`pd-num pd-th-sub-1${idx === 0 ? " pd-group-start" : ""}`}>{h.short || productLabel[h.key]}</th>
                    ))}
                    <th className="pd-th-sub-2 pd-group-start">Producto</th>
                    <th className="pd-th-sub-2">Tramo</th>
                  </tr>
                </thead>
                <tbody>
                  {phoenixGrupalAlFinal(generalDataRows).map((row, idx) => {
                    return (
                      <tr key={`${row.ejecutivo}-${idx}`}>
                        <td className="pd-cell-ejecutivo">{row.ejecutivo}</td>
                        {generalHeaders.map((h, hIdx) => (
                          <td key={`${row.ejecutivo}-${h.key}`} className={`pd-num${hIdx === 0 ? " pd-group-start" : ""}`}>
                            {row[h.key] === null || row[h.key] === undefined ? (
                              <span className="pd-cell-muted">—</span>
                            ) : (
                              <span className={cumplimientoClass(row[h.key])}>{formatCumpl(row[h.key])}</span>
                            )}
                          </td>
                        ))}
                        <td className="pd-group-start">{row.producto_trabajado ? productLabel[row.producto_trabajado] || row.producto_trabajado : "-"}</td>
                        <td>{row.tramo_trabajado || "-"}</td>
                        <td className="pd-num pd-group-start">
                          <span className={cumplimientoClass(row.cumplimiento_final)}>{formatCumpl(row.cumplimiento_final)}</span>
                        </td>
                      </tr>
                    );
                  })}
                  {!generalDataRows.length && <EmptyRow colSpan={generalHeaders.length + 4} />}
                </tbody>
              </table>
            </div>
          ) : view === "desglosada" ? (
            <div>
              {detailBlocks.map((block) => (
                <section className="pd-subsection" key={block.producto}>
                  <div className="pd-subsection-head">
                    <h2 className="pd-section-title">{productLabel[block.producto] || block.producto}</h2>
                    <span className="pd-small pd-muted">
                      {/* Carteras digitales: solo contencion, sin meta. */}
                      {block.totales_por_ciclo.every((tot) => tot.meta_contenido_pct === null || tot.meta_contenido_pct === undefined)
                        ? "Sin meta"
                        : `Meta: ${block.totales_por_ciclo.map((tot) => `${tot.tramo} ${formatPct(tot.meta_contenido_pct)}`).join(" · ")}`}
                    </span>
                  </div>
                  <div className="pd-table-scroll">
                    <table className="pd-table pd-table-compact pd-table-fit">
                      <thead>
                        <tr>
                          <th rowSpan={2}>Ejecutivo</th>
                          {block.ciclos.map((ciclo, cIdx) => (
                            <th key={`${block.producto}-h-${ciclo}`} colSpan={3} className={`pd-th-group-${(cIdx % 2) + 1} pd-group-start`}>
                              {block.totales_por_ciclo.find((tot) => tot.ciclo === ciclo)?.tramo || `Ciclo ${ciclo}`}
                            </th>
                          ))}
                          <th rowSpan={2} className="pd-num pd-th-key pd-group-start">Cumplimiento Final</th>
                        </tr>
                        <tr>
                          {block.ciclos.map((ciclo, cIdx) => (
                            <Fragment key={`${block.producto}-sub-${ciclo}`}>
                              <th className={`pd-num pd-th-sub-${(cIdx % 2) + 1} pd-group-start`}>Deuda Asignada</th>
                              <th className={`pd-num pd-th-sub-${(cIdx % 2) + 1}`}>% Contenido</th>
                              <th className={`pd-num pd-th-sub-${(cIdx % 2) + 1}`}>Cump Meta</th>
                            </Fragment>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {phoenixGrupalAlFinal(block.pivot_rows).map((row) => (
                          <tr key={`${block.producto}-${row.ejecutivo}`}>
                            <td className="pd-cell-ejecutivo">{row.ejecutivo}</td>
                            {block.ciclos.map((ciclo) => {
                              const item = row.ciclos?.[String(ciclo)];
                              return (
                                <Fragment key={`${block.producto}-${row.ejecutivo}-cset-${ciclo}`}>
                                  <td className="pd-num pd-group-start">{item ? `$${formatMM(item.deuda_asignada)} MM` : ""}</td>
                                  <td className="pd-num">
                                    {item ? formatPct(item.porcentaje_contenido) : ""}
                                    {item && <span className="pd-cell-sub">${formatMM(item.saldo_contenido)} MM cont.</span>}
                                  </td>
                                  <td className="pd-num">
                                    {item ? <span className={cumplimientoClass(item.cumplimiento_meta)}>{formatCumpl(item.cumplimiento_meta)}</span> : ""}
                                  </td>
                                </Fragment>
                              );
                            })}
                            <td className="pd-num pd-group-start">
                              <span className={cumplimientoClass(row.cumplimiento_final)}>{formatCumpl(row.cumplimiento_final)}</span>
                            </td>
                          </tr>
                        ))}
                        <tr className="pd-row-total">
                          <td>Total general</td>
                          {block.ciclos.map((ciclo) => {
                            const tot = block.totales_por_ciclo.find((x) => x.ciclo === ciclo);
                            return (
                              <Fragment key={`${block.producto}-tot-set-${ciclo}`}>
                                <td className="pd-num pd-group-start">{tot ? `$${formatMM(tot.deuda_asignada)} MM` : ""}</td>
                                <td className="pd-num">
                                  {tot ? formatPct(tot.porcentaje_contenido) : ""}
                                  {tot && <span className="pd-cell-sub">${formatMM(tot.saldo_contenido)} MM cont.</span>}
                                </td>
                                <td className="pd-num">
                                  {tot ? <span className={cumplimientoClass(tot.cumplimiento_meta)}>{formatCumpl(tot.cumplimiento_meta)}</span> : ""}
                                </td>
                              </Fragment>
                            );
                          })}
                          <td className="pd-num pd-group-start">
                            <span className={cumplimientoClass(block.cumplimiento_final_bloque)}>{formatCumpl(block.cumplimiento_final_bloque)}</span>
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </section>
              ))}
            </div>
          ) : (
            <div className="pd-table-scroll">
              <table className="pd-table pd-table-compact pd-table-detalle-sth">
                <thead>
                  <tr>
                    <th rowSpan={2}>Ejecutivo</th>
                    <th colSpan={verRut ? 6 : 5} className="pd-th-group-1 pd-group-start">Operación</th>
                    <th colSpan={5} className="pd-th-group-2 pd-group-start">Mejor gestión</th>
                    <th colSpan={3} className="pd-th-group-1 pd-group-start">Última gestión</th>
                  </tr>
                  <tr>
                    {verRut && <th className="pd-th-sub-1 pd-group-start">RUT</th>}
                    <th className={`pd-th-sub-1${verRut ? "" : " pd-group-start"}`}>Operación</th>
                    <th className="pd-th-sub-1">Producto</th>
                    <th className="pd-th-sub-1">Ciclo</th>
                    <th className="pd-num pd-th-sub-1">Deuda</th>
                    <th className="pd-th-sub-1">Contenido</th>
                    <th className="pd-th-sub-2 pd-group-start">Respuesta</th>
                    <th className="pd-th-sub-2">Usuario</th>
                    <th className="pd-th-sub-2">Fecha</th>
                    <th className="pd-th-sub-2">Teléfono</th>
                    <th className="pd-th-sub-2">Compromiso</th>
                    <th className="pd-th-sub-1 pd-group-start">Respuesta</th>
                    <th className="pd-th-sub-1">Fecha</th>
                    <th className="pd-th-sub-1">Teléfono</th>
                  </tr>
                </thead>
                <tbody>
                  {operationsRows.map((row, idx) => (
                    <tr key={`${row.operacion}-${idx}`}>
                      <td className="pd-cell-ejecutivo">{row.ejecutivo}</td>
                      {verRut && <td className="pd-group-start">{textoOGuion(row.rut)}</td>}
                      <td className={verRut ? "" : "pd-group-start"}>{row.operacion}</td>
                      <td>{textoOGuion(row.producto)}</td>
                      <td>{row.ciclo ?? <span className="pd-cell-muted">—</span>}</td>
                      <td className="pd-num">${formatMoney(row.deuda)}</td>
                      <td>
                        <span className={`pd-status ${Number(row.contenido || 0) === 1 ? "pd-status-success" : "pd-status-neutral"}`}>
                          {Number(row.contenido || 0) === 1 ? "Sí" : "No"}
                        </span>
                      </td>
                      <td className="pd-group-start pd-cell-gestion">{gestionOSin(row.mejor_gestion)}</td>
                      <td>{textoOGuion(row.usuario_gestion)}</td>
                      <td>{formatFecha(row.gestion_fecha)}</td>
                      <td>{textoOGuion(row.telefono_gestion)}</td>
                      <td>{formatFecha(row.fecha_compromiso)}</td>
                      <td className="pd-group-start pd-cell-gestion">{gestionOSin(row.ultima_gestion)}</td>
                      <td>{formatFecha(row.ultima_gestion_fecha)}</td>
                      <td>{textoOGuion(row.ultima_gestion_telefono)}</td>
                    </tr>
                  ))}
                  {!operationsRows.length && <EmptyRow colSpan={verRut ? 15 : 14} />}
                </tbody>
              </table>
            </div>
          )}
        </SectionCard>
        )}
      </div>
    </div>
  );
}

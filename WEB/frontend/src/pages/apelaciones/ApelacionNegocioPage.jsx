import { useEffect, useMemo, useRef, useState } from "react";

import { cargarApelacionFactura, downloadApelacionExcel, fetchApelacion, fetchApelacionPeriodos } from "../../api";
import { EmptyRow, Field, FilterBar, LoadingState, PageHeader, SectionCard } from "../../components/productividad/ui";
import useExcelDownload from "../../hooks/useExcelDownload";
import { formatMoney } from "../../utils/format";
import "./apelaciones.css";

// Panel Apelación de Facturas (services/apelacion/ en el backend).
// 1. Se elige el mes de la factura (el nombre del archivo no siempre lo trae) y se sube el Excel del banco.
// 2. El backend lo guarda (reemplaza el del mes) y lo cruza con el CRM y la contención del mes.
// 3. Se ven los casos a apelar por tipo y se descarga el Excel con la evidencia.

const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const TODOS = "";
const LIMITE_FILAS = 300;

function formatPeriodo(periodo) {
  const [anio, mes] = String(periodo || "").split("-");
  return anio && mes ? `${MESES[Number(mes) - 1]} ${anio}` : String(periodo || "");
}

function formatFecha(iso) {
  const [y, m, d] = String(iso || "").slice(0, 10).split("-");
  return y && m && d ? `${d}-${m}-${y}` : "";
}

function formatTs(value) {
  const fecha = new Date(String(value || "").replace(" ", "T"));
  return Number.isNaN(fecha.getTime()) ? "" : fecha.toLocaleString("es-CL", { dateStyle: "short", timeStyle: "short" });
}

const formatNum = (n) => Number(n || 0).toLocaleString("es-CL");
const pesos = (n) => (n === null || n === undefined ? "—" : `$${formatMoney(n)}`);

function mesClave(fecha) {
  return `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, "0")}`;
}

// Mes actual y los 12 anteriores; por defecto el mes pasado (la factura llega al mes siguiente).
function opcionesMes() {
  const hoy = new Date();
  return Array.from({ length: 13 }, (_, i) => mesClave(new Date(hoy.getFullYear(), hoy.getMonth() - i, 1)));
}

// ---------------------------------------------------------------- carga

function SubirFactura({ negocio, periodos, onCargada }) {
  const meses = useMemo(opcionesMes, []);
  const [mes, setMes] = useState(meses[1]);
  const [archivo, setArchivo] = useState(null);
  const [arrastrando, setArrastrando] = useState(false);
  const [cargando, setCargando] = useState(false);
  const [error, setError] = useState("");
  const inputRef = useRef(null);
  const yaCargado = periodos.find((p) => p.periodo === mes);

  function elegir(lista) {
    const file = [...(lista || [])][0];
    if (!file) return;
    if (!/\.xlsx$/i.test(file.name)) {
      setError("Solo se aceptan archivos Excel .xlsx");
      return;
    }
    setError("");
    setArchivo(file);
  }

  async function subir() {
    if (!archivo || !mes) return;
    setCargando(true);
    setError("");
    try {
      const res = await cargarApelacionFactura(negocio, mes, archivo);
      setArchivo(null);
      onCargada(res);
    } catch (err) {
      setError(err.message);
    } finally {
      setCargando(false);
    }
  }

  return (
    <SectionCard
      title="Subir factura"
      description="Elige el mes al que corresponde la factura y sube el Excel que manda el banco (hoja Detalle)."
    >
      <div className="ap-subir">
        <Field label="Mes de la factura">
          <select className="form-select" value={mes} onChange={(e) => setMes(e.target.value)} disabled={cargando}>
            {meses.map((m) => (
              <option key={m} value={m}>
                {formatPeriodo(m)}
              </option>
            ))}
          </select>
        </Field>

        <div
          className={`ap-drop${arrastrando ? " is-over" : ""}`}
          onDragOver={(e) => {
            e.preventDefault();
            setArrastrando(true);
          }}
          onDragLeave={() => setArrastrando(false)}
          onDrop={(e) => {
            e.preventDefault();
            setArrastrando(false);
            elegir(e.dataTransfer.files);
          }}
          onClick={() => inputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => (e.key === "Enter" || e.key === " ") && inputRef.current?.click()}
        >
          <i className="bi bi-cloud-arrow-up" aria-hidden="true" />
          {archivo ? <strong>{archivo.name}</strong> : <strong>Arrastra aquí la factura</strong>}
          <span className="pd-muted">{archivo ? "Haz clic para cambiarla." : "o haz clic para elegirla (.xlsx)."}</span>
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx"
            hidden
            onChange={(e) => {
              elegir(e.target.files);
              e.target.value = "";
            }}
          />
        </div>

        <div className="ap-subir-accion">
          <button type="button" className="pd-btn pd-btn-primary" disabled={!archivo || !mes || cargando} onClick={subir}>
            <i className="bi bi-upload" aria-hidden="true" /> {cargando ? "Cargando y cruzando con el CRM..." : `Cargar en ${formatPeriodo(mes)}`}
          </button>
          {yaCargado && (
            <span className="pd-muted small">
              Ya hay una factura en {formatPeriodo(mes)} ({yaCargado.archivo}, {formatTs(yaCargado.ts_carga)}): se reemplazará.
            </span>
          )}
        </div>
      </div>
      {error && <div className="alert alert-danger mt-3 mb-0">{error}</div>}
    </SectionCard>
  );
}

// ---------------------------------------------------------------- resumen

function Tarjetas({ data, tipo, onTipo }) {
  return (
    <section className="ap-kpis" aria-label="Casos a apelar por tipo">
      <div className="ap-kpi ap-kpi-total">
        <span className="ap-kpi-label">Monto estimado a apelar</span>
        <span className="ap-kpi-value">{pesos(data.total_apelable)}</span>
        <span className="ap-kpi-sub">
          {formatNum(data.tipos.reduce((a, t) => a + t.apelables, 0))} casos con evidencia · referencial
        </span>
      </div>
      {data.tipos.map((t) => (
        <button
          type="button"
          key={t.codigo}
          className={`ap-kpi${tipo === t.codigo ? " is-activo" : ""}`}
          onClick={() => onTipo(tipo === t.codigo ? TODOS : t.codigo)}
          aria-pressed={tipo === t.codigo}
        >
          <span className="ap-kpi-label">{t.label}</span>
          <span className="ap-kpi-value ap-kpi-value-sm">{formatNum(t.apelables)} casos</span>
          <span className="ap-kpi-sub">
            {pesos(t.monto_estimado)}
            {t.por_estimar > 0 && ` · ${t.por_estimar} sin estimar`}
          </span>
          <span className="ap-kpi-sub">de {formatNum(t.revisados)} revisados</span>
        </button>
      ))}
    </section>
  );
}

function Factura({ data }) {
  const c = data.control || {};
  return (
    <div className="ap-factura">
      <table className="pd-table pd-table-compact">
        <thead>
          <tr>
            <th>Cartera</th>
            <th className="pd-num">Operaciones</th>
            <th className="pd-num">Saldo contenido</th>
            <th className="pd-num">Honorario facturado</th>
          </tr>
        </thead>
        <tbody>
          {data.factura.map((f) => (
            <tr key={f.cartera} className={f.cartera === "TOTAL" ? "pd-row-total" : undefined}>
              <td>{f.cartera === "TOTAL" ? "Total" : f.cartera}</td>
              <td className="pd-num">{formatNum(f.ops)}</td>
              <td className="pd-num">{pesos(f.saldo_contenido)}</td>
              <td className="pd-num">{pesos(f.honorario)}</td>
            </tr>
          ))}
        </tbody>
      </table>
      <p className="pd-muted small mb-0 mt-2">
        Cruce con la contención: {formatNum(c.factura_en_contencion)} de {formatNum(data.carga?.filas)} operaciones de la factura están en la
        contención del mes; la última foto ({formatFecha(c.ultima_foto)}) tiene {formatNum(c.contenidas_ultima_foto)} contenidas.
        {data.uf_implicita && ` UF deducida de la factura para el gasto de cobranza: $${formatMoney(data.uf_implicita)}.`}
      </p>
    </div>
  );
}

function Casos({ casos, tipos, tipo, onTipo }) {
  const [soloApelables, setSoloApelables] = useState(true);
  const filas = casos.filter((c) => (!tipo || c.tipo === tipo) && (!soloApelables || c.apelable));
  const visibles = filas.slice(0, LIMITE_FILAS);
  return (
    <>
      <div className="ap-filtros">
        <select className="form-select form-select-sm" value={tipo} onChange={(e) => onTipo(e.target.value)} aria-label="Tipo de apelación">
          <option value={TODOS}>Todos los tipos</option>
          {tipos.map((t) => (
            <option key={t.codigo} value={t.codigo}>
              {t.label}
            </option>
          ))}
        </select>
        <label className="pd-muted small">
          <input type="checkbox" className="form-check-input me-1" checked={soloApelables} onChange={(e) => setSoloApelables(e.target.checked)} />
          Solo con evidencia en el CRM
        </label>
        <span className="pd-muted small ms-auto">
          {formatNum(filas.length)} casos{filas.length > LIMITE_FILAS && ` (se muestran ${LIMITE_FILAS}; el Excel trae todos)`}
        </span>
      </div>
      <div className="pd-table-scroll">
        <table className="pd-table pd-table-compact ap-tabla">
          <thead>
            <tr>
              <th>Tipo</th>
              <th>Cartera</th>
              <th>RUT</th>
              <th>Operación</th>
              <th>Fecha pago</th>
              <th>Glosa del banco</th>
              <th className="pd-num">Saldo contenido</th>
              <th className="pd-num">Pagado</th>
              <th className="pd-num" title="Referencial: % de la misma factura para el grupo, con su tope">Estimado</th>
              <th className="pd-num">A apelar</th>
              <th>Evidencia</th>
            </tr>
          </thead>
          <tbody>
            {visibles.map((c, i) => (
              <tr key={`${c.tipo}-${c.fila ?? `${c.rut}-${c.operacion}`}-${i}`} className={c.apelable ? undefined : "ap-fila-tenue"}>
                <td className="ap-nowrap">{c.tipo_label}</td>
                <td>{c.cartera}</td>
                <td className="ap-nowrap">{c.dv ? `${c.rut}-${c.dv}` : c.rut}</td>
                <td>{c.operacion}</td>
                <td className="ap-nowrap">{formatFecha(c.fecha_pago) || "—"}</td>
                <td>{c.glosa_honorario || "No facturada"}</td>
                <td className="pd-num">{pesos(c.saldo_contenido)}</td>
                <td className="pd-num">{pesos(c.honorario)}</td>
                <td className="pd-num">{pesos(c.honorario_estimado)}</td>
                <td className="pd-num pd-cell-strong">{pesos(c.monto_apelar)}</td>
                <td className="ap-motivo">{c.motivo}</td>
              </tr>
            ))}
            {!visibles.length && <EmptyRow colSpan={11} text="Sin casos para este filtro." />}
          </tbody>
        </table>
      </div>
    </>
  );
}

// ---------------------------------------------------------------- pagina

export default function ApelacionNegocioPage({ negocio }) {
  const [descargando, descargar] = useExcelDownload();
  const [titulo, setTitulo] = useState("");
  const [periodos, setPeriodos] = useState([]);
  const [periodo, setPeriodo] = useState("");
  const [data, setData] = useState(null);
  const [aviso, setAviso] = useState("");
  const [tipo, setTipo] = useState(TODOS);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  function cargarPeriodos(elegido) {
    return fetchApelacionPeriodos(negocio)
      .then((res) => {
        setTitulo(res.titulo || negocio);
        setPeriodos(res.periodos || []);
        setPeriodo((prev) => elegido || prev || res.periodos?.[0]?.periodo || "");
      })
      .catch((err) => setError(err.message));
  }

  useEffect(() => {
    cargarPeriodos();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [negocio]);

  useEffect(() => {
    if (!periodo || data?.periodo === periodo) return undefined;
    let vigente = true;
    setLoading(true);
    setError("");
    setAviso("");
    fetchApelacion(negocio, periodo)
      .then((res) => vigente && setData(res))
      .catch((err) => vigente && setError(err.message))
      .finally(() => vigente && setLoading(false));
    return () => {
      vigente = false;
    };
  }, [negocio, periodo, data?.periodo]);

  function onCargada(res) {
    setData(res);
    setAviso(res.aviso || "");
    setTipo(TODOS);
    cargarPeriodos(res.periodo);
  }

  const nombre = titulo || negocio;

  return (
    <div className="pd-page ap-page">
      <PageHeader
        title={`Apelación ${nombre}`}
        subtitle="Cruza la factura del banco con las gestiones del CRM y la contención del mes para encontrar lo que se puede apelar."
        breadcrumb={[{ label: "Apelación de Facturas", to: "/apelaciones" }]}
        actions={
          <button
            type="button"
            className="pd-btn pd-btn-secondary"
            disabled={!data || descargando}
            onClick={() => descargar(() => downloadApelacionExcel(negocio, data.periodo), setError)}
          >
            <i className="bi bi-file-earmark-excel" aria-hidden="true" /> {descargando ? "Descargando..." : "Excel de apelación"}
          </button>
        }
      />

      <SubirFactura negocio={negocio} periodos={periodos} onCargada={onCargada} />

      {periodos.length > 0 && (
        <FilterBar
          note={data?.carga && `Archivo ${data.carga.archivo}, subido por ${data.carga.usuario || "—"} el ${formatTs(data.carga.ts_carga)}.`}
        >
          <Field label="Mes cargado">
            <select className="form-select" value={periodo} onChange={(e) => setPeriodo(e.target.value)}>
              {periodos.map((p) => (
                <option key={p.periodo} value={p.periodo}>
                  {formatPeriodo(p.periodo)}
                </option>
              ))}
            </select>
          </Field>
        </FilterBar>
      )}

      {aviso && (
        <div className="alert alert-warning">
          <i className="bi bi-exclamation-triangle me-1" aria-hidden="true" />
          {aviso}
        </div>
      )}
      {error && <div className="alert alert-danger">{error}</div>}
      {loading && <LoadingState text="Cruzando la factura con el CRM..." />}
      {!loading && !periodos.length && !error && <p className="pd-muted">Aún no hay facturas cargadas: sube la primera arriba.</p>}

      {data && !loading && (
        <>
          <Tarjetas data={data} tipo={tipo} onTipo={setTipo} />

          <SectionCard
            title={`Casos de ${formatPeriodo(data.periodo)}`}
            description="Gestión válida: terreno, llamada o mail del mes, hasta la fecha de pago (el banco acepta la del mismo día). Siempre se apela el canal que más paga: terreno, luego telefónico, luego digital. Los montos estimados son referenciales."
          >
            <Casos casos={data.casos} tipos={data.tipos} tipo={tipo} onTipo={setTipo} />
          </SectionCard>

          <SectionCard title="Factura cargada" description="Totales de la hoja Detalle, por cartera.">
            <Factura data={data} />
          </SectionCard>
        </>
      )}
    </div>
  );
}

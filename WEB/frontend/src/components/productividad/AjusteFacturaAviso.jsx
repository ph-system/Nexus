// Aviso de Itaú Vigente/Vencida cuando el mes tiene factura del banco cargada en Apelación (ajuste_factura del backend).
export default function AjusteFacturaAviso({ ajuste }) {
  if (!ajuste) {
    return null;
  }
  return (
    <div className="alert alert-info py-2 pd-small">
      <i className="bi bi-receipt me-1" aria-hidden="true" />
      Ajustado con la factura del banco ({ajuste.archivo || ajuste.periodo})
    </div>
  );
}

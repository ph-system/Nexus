const numero = new Intl.NumberFormat("es-CL");

// Aviso de Itaú Vigente/Vencida cuando el mes tiene factura del banco cargada en Apelación (ajuste_factura del backend).
export default function AjusteFacturaAviso({ ajuste }) {
  if (!ajuste) {
    return null;
  }
  const partes = [];
  if (ajuste.honorario_0) {
    partes.push(`${numero.format(ajuste.honorario_0)} con honorario 0`);
  }
  if (ajuste.no_facturadas) {
    partes.push(`${numero.format(ajuste.no_facturadas)} contenidas que no vienen en la factura`);
  }
  return (
    <div className="alert alert-info py-2 pd-small">
      <i className="bi bi-receipt me-1" aria-hidden="true" />
      Ajustado con la factura del banco ({ajuste.archivo || ajuste.periodo}).
      {partes.length > 0 && <> No cuentan como contenido las operaciones que no se pueden apelar: {partes.join(" y ")}.</>}
      {ajuste.rene_factura > 0 && <> Negocios suma las renegociaciones de la factura ({numero.format(ajuste.rene_factura)} en total, Vigente y Vencida).</>}
    </div>
  );
}

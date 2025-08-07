// Helper para armar filas para las hojas, asegurando orden correcto y evitando datos corridos
function makeRowRegistroEventosGuardia(data) {
  return [
    data.timestamp || new Date(),
    data.guardia || "",
    data.tipoEvento || "",
    data.puntoFisico || "",
    data.codigoQR || "",
    data.pdfVisualizado || "",
    data.loteDestino || "",
    data.resultado || "",
    data.observaciones || ""
  ];
}

// Ejemplo de validación QR duplicado (por guardia y día)
function isQRDuplicado(guardia, codigoQR) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('accesos_qr_activos');
  const datos = hoja.getDataRange().getValues();
  const hoy = Utilities.formatDate(new Date(), "GMT-3", "dd/MM/yyyy");
  for (let i = 1; i < datos.length; i++) {
    if (
      String(datos[i][0]).trim() === guardia &&
      String(datos[i][2]).trim() === codigoQR &&
      Utilities.formatDate(new Date(datos[i][1]), "GMT-3", "dd/MM/yyyy") === hoy
    ) {
      return true;
    }
  }
  return false;
}

// Ejemplo de registro de visualización de PDF
function registrarPDFVisualizado(guardia, codigoQR) {
  guardarEventoGuardia({
    guardia: guardia,
    tipoEvento: "PDF visualizado",
    puntoFisico: "",
    codigoQR: codigoQR,
    pdfVisualizado: "Sí",
    loteDestino: "",
    resultado: "PDF visualizado",
    observaciones: "El guardia abrió el PDF del seguro."
  });
}
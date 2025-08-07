// =======================
// Guardia Miramar - Versión Mejorada
// =======================

function doGet(e) {
  const page = (e && e.parameter && e.parameter.v) ? e.parameter.v : 'login';
  return HtmlService.createTemplateFromFile(page).evaluate()
    .setTitle("Guardia Miramar Links")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// IDs de las hojas
const ID_SS_APP = '1Zt74nWH6qOlzQAwX_-N10LY1PQvCyMFpnacHLGoYL4Q';
const ID_SS_QR  = '18UXe8YPOVF0NRFvBH7fbTY9basJl2lp4jp-sWCJit8o';

// Utilidades
function getWeekNumber(d) {
  d = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay()||7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(),0,1));
  return Math.ceil((((d - yearStart) / 86400000) + 1)/7);
}

// Parseo robusto de fechas
function parseFecha(fechaStr) {
  if (!fechaStr) return new Date(0);
  // Intenta formato ISO yyyy-MM-dd HH:mm
  let match = fechaStr.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}))?$/);
  if (match) {
    return new Date(match[1], match[2]-1, match[3], match[4]||0, match[5]||0);
  }
  // Intenta dd/MM/yyyy HH:mm
  const partes = fechaStr.split(" ");
  const fecha = partes[0].split("/");
  if (fecha.length === 3) {
    let horas = 0, minutos = 0;
    if (partes[1]) {
      const tiempo = partes[1].split(":");
      horas = parseInt(tiempo[0],10);
      minutos = parseInt(tiempo[1],10);
    }
    return new Date(fecha[2], fecha[1]-1, fecha[0], horas, minutos);
  }
  return new Date(0);
}

// Validación del link PDF
function getDirectPDFViewLink(url) {
  if (!url) return "";
  var match = url.match(/[-\w]{25,}/);
  if (match) {
    return 'https://drive.google.com/file/d/' + match[0] + '/view?usp=sharing';
  }
  return "";
}

// ========== SESIÓN / USUARIO ==========
function setSessionData(data) {
  PropertiesService.getUserProperties().setProperty("sessionData", JSON.stringify(data));
}
function getSessionData() {
  const session = PropertiesService.getUserProperties().getProperty("sessionData");
  return session ? JSON.parse(session) : {};
}
function cerrarSesion() {
  PropertiesService.getUserProperties().deleteProperty("sessionData");
  return true;
}

// ========== LOGIN ==========
function validarUsuario(usuarioIngresado, contraseñaIngresada) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('usuarios_guardia');
  const datos = hoja.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    const usuario = String(datos[i][0]).trim();
    const nombre = String(datos[i][1]).trim();
    const claveGuardada = String(datos[i][2]).trim();
    const ubicacionAsignada = String(datos[i][3]).trim();
    const estado = String(datos[i][4]).trim();
    if (usuarioIngresado === usuario && estado === "Activo") {
      if (contraseñaIngresada === claveGuardada) {
        const fechaIngreso = Utilities.formatDate(new Date(), "GMT-3", "yyyy-MM-dd HH:mm");
        setSessionData({
          usuario: usuario,
          nombre: nombre,
          ubicacionAsignada: ubicacionAsignada,
          fechaIngreso: fechaIngreso,
          ubicacionEnTurno: ""
        });
        hoja.getRange(i + 1, 6).setValue(fechaIngreso);
        return { acceso: true, nombre: nombre, ubicacion: ubicacionAsignada };
      } else {
        return { acceso: false, error: "Contraseña incorrecta" };
      }
    }
  }
  return { acceso: false, error: "Usuario incorrecto o inactivo" };
}
function guardarUbicacion(ubicacion) {
  const session = getSessionData();
  if (!session.usuario) return false;
  session.ubicacionEnTurno = String(ubicacion).trim();
  setSessionData(session);
  return true;
}

// ========== BÚSQUEDA Y VALIDACIÓN QR ==========
function buscarQR(codigoQR) {
  const hoja = SpreadsheetApp.openById(ID_SS_QR).getSheetByName('base limpia');
  const datos = hoja.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][13]).trim() === codigoQR) {
      let linkPDF = getDirectPDFViewLink(datos[i][9]);
      // Validación estricta de link
      if (linkPDF && linkPDF.startsWith("https://")) {
        // ok
      } else {
        linkPDF = "";
      }
      return {
        encontrado: true,
        nombre: datos[i][10],
        dni: datos[i][11],
        tipo_permiso: datos[i][2],
        fecha_inicio: datos[i][3],
        fecha_vencimiento: datos[i][4],
        frecuencia: datos[i][5],
        recurrente: datos[i][6],
        lote: datos[i][7],
        telefono: datos[i][8],
        archivo_adjunto: linkPDF,
        patente: datos[i][12],
        estado: "Activo",
        codigoQR: datos[i][13]
      };
    }
  }
  return { encontrado: false };
}

// Duplicado de QR GLOBAL (por día, no por guardia)
function isQRDuplicadoGlobal(codigoQR) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('accesos_qr_activos');
  const datos = hoja.getDataRange().getValues();
  const hoy = Utilities.formatDate(new Date(), "GMT-3", "yyyy-MM-dd");
  for (let i = 1; i < datos.length; i++) {
    if (
      String(datos[i][2]).trim() === codigoQR &&
      Utilities.formatDate(new Date(datos[i][1]), "GMT-3", "yyyy-MM-dd") === hoy
    ) {
      return true;
    }
  }
  return false;
}

// ========== FLUJO DE ESCANEO QR ==========
// Wrapper robusto, registra en todas las hojas o loguea error si alguna falla
function procesarEscaneo(codigoQR) {
  const session = getSessionData();
  if (!session.usuario || !session.ubicacionEnTurno) {
    return { success: false, error: "Sesión expirada, vuelva a iniciar sesión." };
  }
  const infoQR = buscarQR(codigoQR);
  const fechaHora = new Date();
  const fechaEscaneo = new Date(fechaHora);
  const nombreGuardia = session.nombre;

  let resultado = "";
  let observaciones = "";
  let motivoEvento = "";

  // Función de logging de errores
  function logError(tipoEvento, detalleError, infoExtra) {
    const hojaError = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('errores_app');
    hojaError.appendRow([
      Utilities.formatDate(new Date(), "GMT-3", "yyyy-MM-dd HH:mm:ss"),
      nombreGuardia,
      tipoEvento,
      codigoQR,
      detalleError,
      JSON.stringify(infoExtra),
      ""
    ]);
  }

  // Si el QR no existe, registra como "No registrado"
  if (!infoQR.encontrado) {
    resultado = "No registrado";
    observaciones = "QR no encontrado en base";
    motivoEvento = "No registrado";
    try {
      registrarEvento(nombreGuardia, fechaHora, "Escaneo QR", session.ubicacionEnTurno, codigoQR, "", "", resultado, observaciones);
      registrarAccesoQRActivo(nombreGuardia, fechaHora, codigoQR, "", "", "", "", "", "", "", "", "", "No", motivoEvento, "");
      registrarResumenDiario(nombreGuardia, fechaHora, resultado, observaciones);
      registrarVisitaUI(fechaHora, nombreGuardia, codigoQR, "", "", "", "", "", "", "", "", "", "", "", motivoEvento, observaciones, "");
    } catch (e) {
      logError("Escaneo QR - No registrado", e.toString(), {codigoQR, infoQR});
      return { success: false, error: "Error al registrar el evento. Por favor, intente de nuevo.", motivo: motivoEvento };
    }
    return { success: false, error: "QR no registrado en la base de datos.", motivo: motivoEvento };
  }

  // Validación de fechas
  const fechaInicio = parseFecha(infoQR.fecha_inicio);
  const fechaVencimiento = parseFecha(infoQR.fecha_vencimiento);

  // Duplicado global (por QR)
  if (fechaEscaneo >= fechaInicio && fechaEscaneo <= fechaVencimiento) {
    if (isQRDuplicadoGlobal(codigoQR)) {
      resultado = "QR duplicado";
      observaciones = "QR ya escaneado hoy";
      motivoEvento = "QR duplicado";
      const docAdjunto = infoQR.archivo_adjunto ? "Sí" : "No";
      try {
        registrarEvento(nombreGuardia, fechaHora, "Escaneo QR", session.ubicacionEnTurno, codigoQR, "No", infoQR.lote || "", resultado, observaciones);
        registrarAccesoQRActivo(nombreGuardia, fechaHora, codigoQR, infoQR.dni, infoQR.nombre, infoQR.patente, infoQR.lote, infoQR.tipo_permiso, infoQR.fecha_inicio, infoQR.fecha_vencimiento, infoQR.frecuencia, infoQR.recurrente, docAdjunto, motivoEvento, infoQR.lote || "");
        registrarResumenDiario(nombreGuardia, fechaHora, resultado, observaciones);
        registrarVisitaUI(fechaHora, nombreGuardia, codigoQR, infoQR.nombre, infoQR.dni, infoQR.tipo_permiso, infoQR.fecha_inicio, infoQR.fecha_vencimiento, infoQR.patente, infoQR.lote, infoQR.telefono, infoQR.recurrente, infoQR.frecuencia, infoQR.archivo_adjunto, motivoEvento, observaciones, "");
      } catch (e) {
        logError("Escaneo QR - Duplicado", e.toString(), {codigoQR, infoQR});
        return { success: false, error: "Error al registrar el evento. Por favor, intente de nuevo.", motivo: motivoEvento };
      }
      return { success: false, error: "QR ya escaneado hoy (duplicado).", motivo: motivoEvento };
    }
  }

  // Validación de fechas de vigencia
  if (fechaEscaneo < fechaInicio) {
    resultado = "Antes de vigencia";
    observaciones = "Intento antes de la vigencia";
    motivoEvento = "Antes de vigencia";
  } else if (fechaEscaneo > fechaVencimiento) {
    resultado = "Fuera de vigencia";
    observaciones = "QR vencido por fecha";
    motivoEvento = "Fuera de vigencia";
  } else {
    resultado = "Validado";
    observaciones = "";
    motivoEvento = "Validado";
  }

  const docAdjunto = infoQR.archivo_adjunto ? "Sí" : "No";

  try {
    registrarEvento(nombreGuardia, fechaHora, "Escaneo QR", session.ubicacionEnTurno, codigoQR, "No", infoQR.lote || "", resultado, observaciones);
    registrarAccesoQRActivo(nombreGuardia, fechaHora, codigoQR, infoQR.dni, infoQR.nombre, infoQR.patente, infoQR.lote, infoQR.tipo_permiso, infoQR.fecha_inicio, infoQR.fecha_vencimiento, infoQR.frecuencia, infoQR.recurrente, docAdjunto, motivoEvento, infoQR.lote || "");
    registrarResumenDiario(nombreGuardia, fechaHora, resultado, observaciones);
    registrarVisitaUI(fechaHora, nombreGuardia, codigoQR, infoQR.nombre, infoQR.dni, infoQR.tipo_permiso, infoQR.fecha_inicio, infoQR.fecha_vencimiento, infoQR.patente, infoQR.lote, infoQR.telefono, infoQR.recurrente, infoQR.frecuencia, infoQR.archivo_adjunto, motivoEvento, observaciones, "");
  } catch (e) {
    logError("Escaneo QR", e.toString(), {codigoQR, infoQR});
    return { success: false, error: "Error al registrar el evento. Por favor, intente de nuevo.", motivo: motivoEvento };
  }

  let msg = "";
  if (motivoEvento === "Validado") {
    msg = "Ingreso permitido. QR válido y vigente.";
  } else if (motivoEvento === "Antes de vigencia") {
    msg = "QR fuera de término: intento antes de la fecha de inicio.";
  } else if (motivoEvento === "Fuera de vigencia") {
    msg = "QR vencido: fuera de término.";
  }

  return {
    success: motivoEvento === "Validado",
    resultado: motivoEvento,
    infoQR: infoQR,
    observaciones: observaciones,
    msg: msg
  };
}

// ========== HELPERS REGISTRO EN HOJAS ==========
function registrarEvento(nombreGuardia, timestamp, tipoEvento, ubicacion, codigoQR, pdfVisualizado, loteDestino, resultado, observaciones) {
  let hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('registro_eventos_guardia');
  hoja.appendRow([
    timestamp,
    nombreGuardia,
    tipoEvento,
    ubicacion,
    codigoQR,
    pdfVisualizado,
    loteDestino,
    resultado,
    observaciones
  ]);
}
function registrarAccesoQRActivo(nombreGuardia, fechaHora, codigoQR, dni, nombre, patente, lote, tipoPermiso, fechaInicio, fechaVenc, frecuencia, recurrente, docAdjunto, estado, permisoPDF) {
  let hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('accesos_qr_activos');
  hoja.appendRow([
    nombreGuardia,
    fechaHora,
    codigoQR,
    dni,
    nombre,
    patente,
    lote,
    tipoPermiso,
    fechaInicio,
    fechaVenc,
    frecuencia,
    recurrente,
    docAdjunto,
    estado,
    permisoPDF
  ]);
}
function registrarResumenDiario(nombreGuardia, fecha, resultado, observaciones) {
  let fechaStr = Utilities.formatDate(new Date(fecha), "GMT-3", "yyyy-MM-dd");
  let semana = getWeekNumber(new Date(fecha));
  let anio = new Date(fecha).getFullYear();
  let hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('resumen_diario');
  hoja.appendRow([
    fechaStr,
    1,
    (resultado === "Validado" ? 1 : 0),
    (resultado === "Fuera de vigencia" || resultado === "Antes de vigencia" ? 1 : 0),
    (resultado === "No registrado" || resultado === "QR duplicado" || resultado === "Rechazado" ? 1 : 0),
    nombreGuardia,
    semana,
    anio,
    (resultado === "Error" ? 1 : 0),
    observaciones
  ]);
}
function registrarVisitaUI(fechaHora, nombreGuardia, codigoQR, nombre, dni, tipoPermiso, fechaInicio, fechaVenc, patente, lote, telefono, recurrente, frecuencia, archivoAdjunto, estado, observaciones, permisoPDF) {
  let hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('registro_visita_ui');
  hoja.appendRow([
    fechaHora,
    nombreGuardia,
    codigoQR,
    nombre,
    dni,
    tipoPermiso,
    fechaInicio,
    fechaVenc,
    patente,
    lote,
    telefono,
    recurrente,
    frecuencia,
    archivoAdjunto || "",
    estado,
    observaciones,
    permisoPDF || ""
  ]);
}

// ========== PDF VISUALIZADO ==========
function registrarPDFVisualizado(codigoQR) {
  const session = getSessionData();
  if (!session.usuario) return false;
  try {
    registrarEvento(session.nombre, new Date(), "Visualización PDF", session.ubicacionEnTurno, codigoQR, "Sí", "", "PDF visualizado", "El guardia abrió el PDF del seguro.");
    return true;
  } catch (e) {
    let hojaError = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('errores_app');
    hojaError.appendRow([
      Utilities.formatDate(new Date(), "GMT-3", "yyyy-MM-dd HH:mm:ss"),
      session.nombre,
      "Visualización PDF",
      codigoQR,
      e.toString(),
      "",
      ""
    ]);
    return false;
  }
}

// ========== FINALIZAR EVENTO ==========
function finalizarIngreso(codigoQR, pdfVisto) {
  const session = getSessionData();
  if (!session.usuario) {
    return { success: false, error: "Sesión expirada." };
  }
  let resultado = "Finalizado";
  let observaciones = "Ingreso finalizado manualmente";
  if (!pdfVisto) {
    resultado = "PDF no visualizado";
    observaciones = "El guardia finalizó sin abrir el PDF";
  }
  try {
    registrarEvento(session.nombre, new Date(), "Finalizar evento", session.ubicacionEnTurno, codigoQR || "", pdfVisto ? "Sí" : "No", "", resultado, observaciones);
    return { success: true };
  } catch (e) {
    let hojaError = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('errores_app');
    hojaError.appendRow([
      Utilities.formatDate(new Date(), "GMT-3", "yyyy-MM-dd HH:mm:ss"),
      session.nombre,
      "Finalizar evento",
      codigoQR,
      e.toString(),
      "",
      ""
    ]);
    return { success: false, error: "Error al finalizar el evento." };
  }
}
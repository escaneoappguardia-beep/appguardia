function doGet(e) {
  const page = (e && e.parameter && e.parameter.v) ? e.parameter.v : 'login';
  return HtmlService.createTemplateFromFile(page).evaluate()
    .setTitle("Guardia Miramar Links")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ======================= CONFIGURACIÓN ==============================
const ID_SS_APP = '1Zt74nWH6qOlzQAwX_-N10LY1PQvCyMFpnacHLGoYL4Q'; // Spreadsheet datos de la app
const ID_SS_QR  = '18UXe8YPOVF0NRFvBH7fbTY9basJl2lp4jp-sWCJit8o'; // Spreadsheet con "base limpia"

// ================== UTILIDADES ==============================
function getWeekNumber(d) {
  d = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay()||7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(),0,1));
  return Math.ceil((((d - yearStart) / 86400000) + 1)/7);
}
function parseFecha(fechaStr) {
  if (!fechaStr) return new Date(0);
  const partes = fechaStr.split(" ");
  const fecha = partes[0].split("/");
  const dia = parseInt(fecha[0],10);
  const mes = parseInt(fecha[1],10) - 1;
  const anio = parseInt(fecha[2],10);
  let horas = 0, minutos = 0;
  if (partes[1]) {
    const tiempo = partes[1].split(":");
    horas = parseInt(tiempo[0],10);
    minutos = parseInt(tiempo[1],10);
  }
  return new Date(anio, mes, dia, horas, minutos);
}
function getDirectPDFViewLink(url) {
  if (!url) return "";
  var match = url.match(/[-\w]{25,}/);
  if (match) {
    return 'https://drive.google.com/file/d/' + match[0] + '/view?usp=sharing';
  }
  return url;
}

// ================== SESIÓN ==============================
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

// ================== LOGIN Y UBICACIÓN ==============================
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
        const fechaIngreso = Utilities.formatDate(new Date(), "GMT-3", "dd/MM/yyyy HH:mm");
        setSessionData({
          usuario: usuario,
          nombre: nombre,
          ubicacionAsignada: ubicacionAsignada,
          fechaIngreso: fechaIngreso,
          ubicacionEnTurno: ""
        });
        hoja.getRange(i + 1, 6).setValue(fechaIngreso);
        // Auditar login
        guardarEventoGuardia(makeRowRegistroEventosGuardia({
          timestamp: new Date(),
          guardia: usuario,
          tipoEvento: "Login",
          puntoFisico: "",
          codigoQR: "",
          pdfVisualizado: "",
          loteDestino: "",
          resultado: "Login",
          observaciones: "Inicio de sesión"
        }));
        return { acceso: true, nombre: nombre };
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

// ================== QR Y PDF ==============================
function buscarQR(codigoQR) {
  const hoja = SpreadsheetApp.openById(ID_SS_QR).getSheetByName('base limpia');
  const datos = hoja.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][13]).trim() === codigoQR) {
      var linkPDF = getDirectPDFViewLink(datos[i][9]);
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

// ================== DUPLICADO QR ==============================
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

// ================== PROCESO DE ESCANEO QR ==============================
function procesarEscaneo(codigoQR) {
  const session = getSessionData();
  if (!session.usuario || !session.ubicacionEnTurno) {
    return { success: false, error: "Sesión expirada, vuelva a iniciar sesión." };
  }
  const infoQR = buscarQR(codigoQR);
  const fechaHora = new Date();
  const fechaEscaneo = new Date(fechaHora);

  let resultado = "";
  let observaciones = "";
  let motivoEvento = "";

  if (!infoQR.encontrado) {
    resultado = "Rechazado";
    observaciones = "QR no encontrado en base";
    motivoEvento = "No registrado";
    // Guardar registros
    guardarEventoGuardia(makeRowRegistroEventosGuardia({
      timestamp: fechaHora,
      guardia: session.usuario,
      tipoEvento: "Escaneo QR",
      puntoFisico: session.ubicacionEnTurno,
      codigoQR: codigoQR,
      pdfVisualizado: "",
      loteDestino: "",
      resultado: resultado,
      observaciones: observaciones
    }));
    guardarAccesoQRActivo(makeRowAccesoQRActivo({
      guardia: session.usuario,
      fechaHora: fechaHora,
      codigoQR: codigoQR,
      estado: motivoEvento
    }));
    guardarResumenDiario(makeRowResumenDiario({
      guardia: session.usuario,
      resultado: motivoEvento,
      observaciones: observaciones
    }));
    guardarRegistroVisita(makeRowRegistroVisita({
      fechaHora: fechaHora,
      guardia: session.usuario,
      codigoQR: codigoQR,
      estado: motivoEvento,
      observaciones: observaciones
    }));
    return { success: false, error: "QR no registrado en la base de datos.", motivo: motivoEvento };
  }

  // Validación de fechas
  const fechaInicio = parseFecha(infoQR.fecha_inicio);
  const fechaVencimiento = parseFecha(infoQR.fecha_vencimiento);

  // Duplicado antes de seguir (sólo si vigente)
  if (fechaEscaneo >= fechaInicio && fechaEscaneo <= fechaVencimiento) {
    if (isQRDuplicado(session.usuario, codigoQR)) {
      resultado = "QR duplicado";
      observaciones = "QR ya escaneado hoy por este guardia";
      motivoEvento = "QR duplicado";
      guardarEventoGuardia(makeRowRegistroEventosGuardia({
        timestamp: fechaHora,
        guardia: session.usuario,
        tipoEvento: "Escaneo QR",
        puntoFisico: session.ubicacionEnTurno,
        codigoQR: codigoQR,
        pdfVisualizado: infoQR.archivo_adjunto || "",
        loteDestino: infoQR.lote || "",
        resultado: resultado,
        observaciones: observaciones
      }));
      guardarAccesoQRActivo(makeRowAccesoQRActivo({
        guardia: session.usuario,
        fechaHora: fechaHora,
        codigoQR: codigoQR,
        dni: infoQR.dni,
        nombreVisitante: infoQR.nombre,
        patente: infoQR.patente,
        loteDestino: infoQR.lote,
        tipoPermiso: infoQR.tipo_permiso,
        vigenciaDesde: infoQR.fecha_inicio,
        vigenciaHasta: infoQR.fecha_vencimiento,
        frecuencia: infoQR.frecuencia,
        recurrente: infoQR.recurrente,
        pdfVisto: infoQR.archivo_adjunto,
        estado: resultado,
        permisoPDF: infoQR.archivo_adjunto
      }));
      guardarResumenDiario(makeRowResumenDiario({
        guardia: session.usuario,
        resultado: motivoEvento,
        observaciones: observaciones
      }));
      guardarRegistroVisita(makeRowRegistroVisita({
        fechaHora: fechaHora,
        guardia: session.usuario,
        codigoQR: codigoQR,
        nombreVisitante: infoQR.nombre,
        dni: infoQR.dni,
        tipoPermiso: infoQR.tipo_permiso,
        vigenciaDesde: infoQR.fecha_inicio,
        vigenciaHasta: infoQR.fecha_vencimiento,
        patente: infoQR.patente,
        loteDestino: infoQR.lote,
        telefono: infoQR.telefono,
        recurrente: infoQR.recurrente,
        frecuencia: infoQR.frecuencia,
        pdfVisto: infoQR.archivo_adjunto,
        estado: resultado,
        observaciones: observaciones,
        permisoPDF: infoQR.archivo_adjunto
      }));
      return { success: false, error: "QR ya escaneado por este guardia hoy (duplicado).", motivo: motivoEvento };
    }
  }

  // Validación de fechas
  if (fechaEscaneo < fechaInicio) {
    resultado = "Rechazado";
    observaciones = "Intento antes de la vigencia";
    motivoEvento = "Antes de vigencia";
  } else if (fechaEscaneo > fechaVencimiento) {
    resultado = "Rechazado";
    observaciones = "QR vencido por fecha";
    motivoEvento = "Fuera de vigencia";
  } else {
    resultado = "Validado";
    observaciones = "";
    motivoEvento = "Validado";
  }

  guardarEventoGuardia(makeRowRegistroEventosGuardia({
    timestamp: fechaHora,
    guardia: session.usuario,
    tipoEvento: "Escaneo QR",
    puntoFisico: session.ubicacionEnTurno,
    codigoQR: codigoQR,
    pdfVisualizado: infoQR.archivo_adjunto || "",
    loteDestino: infoQR.lote || "",
    resultado: motivoEvento,
    observaciones: observaciones
  }));
  guardarAccesoQRActivo(makeRowAccesoQRActivo({
    guardia: session.usuario,
    fechaHora: fechaHora,
    codigoQR: codigoQR,
    dni: infoQR.dni,
    nombreVisitante: infoQR.nombre,
    patente: infoQR.patente,
    loteDestino: infoQR.lote,
    tipoPermiso: infoQR.tipo_permiso,
    vigenciaDesde: infoQR.fecha_inicio,
    vigenciaHasta: infoQR.fecha_vencimiento,
    frecuencia: infoQR.frecuencia,
    recurrente: infoQR.recurrente,
    pdfVisto: infoQR.archivo_adjunto,
    estado: motivoEvento,
    permisoPDF: infoQR.archivo_adjunto
  }));
  guardarResumenDiario(makeRowResumenDiario({
    guardia: session.usuario,
    resultado: motivoEvento,
    observaciones: observaciones
  }));
  guardarRegistroVisita(makeRowRegistroVisita({
    fechaHora: fechaHora,
    guardia: session.usuario,
    codigoQR: codigoQR,
    nombreVisitante: infoQR.nombre,
    dni: infoQR.dni,
    tipoPermiso: infoQR.tipo_permiso,
    vigenciaDesde: infoQR.fecha_inicio,
    vigenciaHasta: infoQR.fecha_vencimiento,
    patente: infoQR.patente,
    loteDestino: infoQR.lote,
    telefono: infoQR.telefono,
    recurrente: infoQR.recurrente,
    frecuencia: infoQR.frecuencia,
    pdfVisto: infoQR.archivo_adjunto,
    estado: motivoEvento,
    observaciones: observaciones,
    permisoPDF: infoQR.archivo_adjunto
  }));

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

// ================== REGISTRO EN HOJAS - HELPERS ==============================

function makeRowRegistroEventosGuardia(data) {
  // registro_eventos_guardia: Timestamp escaneo, Guardia logueado, Tipo de evento, Punto físico, Código QR leído, PDF visualizado, Lote destino, Resultado, Observaciones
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
function guardarEventoGuardia(row) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('registro_eventos_guardia');
  hoja.appendRow(row);
}
function makeRowAccesoQRActivo(data) {
  // accesos_qr_activos: Guardia, Fecha/Hora escaneo, Código QR escaneado, DNI, Nombre, Patente, Lote, Tipo de permiso, Fecha inicio, Fecha vencimiento, Frecuencia, Recurrente, Documento adjunto, Estado, Permiso PDF generado
  return [
    data.guardia || "",
    data.fechaHora || new Date(),
    data.codigoQR || "",
    data.dni || "",
    data.nombreVisitante || "",
    data.patente || "",
    data.loteDestino || "",
    data.tipoPermiso || "",
    data.vigenciaDesde || "",
    data.vigenciaHasta || "",
    data.frecuencia || "",
    data.recurrente || "",
    data.pdfVisto || "",
    data.estado || "",
    data.permisoPDF || ""
  ];
}
function guardarAccesoQRActivo(row) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('accesos_qr_activos');
  hoja.appendRow(row);
}
function makeRowResumenDiario(data) {
  // resumen_diario: Fecha, Total escaneos, Permitidos, Vencidos, No registrados, Usuario operativo, Semana, Año, Errores totales, Observación automática
  const fecha = Utilities.formatDate(new Date(), "GMT-3", "dd/MM/yyyy");
  return [
    fecha,
    1,
    (data.resultado === "Validado" ? 1 : 0),
    (data.resultado === "Fuera de vigencia" || data.resultado === "Antes de vigencia" ? 1 : 0),
    (data.resultado === "No registrado" || data.resultado === "QR duplicado" || data.resultado === "Rechazado" ? 1 : 0),
    data.guardia || "",
    getWeekNumber(new Date()),
    new Date().getFullYear(),
    (data.resultado === "Error" ? 1 : 0),
    data.observaciones || ""
  ];
}
function guardarResumenDiario(row) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('resumen_diario');
  hoja.appendRow(row);
}
function makeRowRegistroVisita(data) {
  // registro_visita_ui: Fecha/Hora escaneo, Guardia, Código QR escaneado, Nombre, DNI, Tipo de permiso, Fecha inicio, Fecha vencimiento, Patente, Lote, Teléfono, Recurrente, Frecuencia, Documento adjunto, Estado, Observación automática, Permiso PDF generado
  return [
    data.fechaHora || new Date(),
    data.guardia || "",
    data.codigoQR || "",
    data.nombreVisitante || "",
    data.dni || "",
    data.tipoPermiso || "",
    data.vigenciaDesde || "",
    data.vigenciaHasta || "",
    data.patente || "",
    data.loteDestino || "",
    data.telefono || "",
    data.recurrente || "",
    data.frecuencia || "",
    data.pdfVisto || "",
    data.estado || "",
    data.observaciones || "",
    data.permisoPDF || ""
  ];
}
function guardarRegistroVisita(row) {
  const hoja = SpreadsheetApp.openById(ID_SS_APP).getSheetByName('registro_visita_ui');
  hoja.appendRow(row);
}

// ================== REGISTRO VISUALIZACIÓN PDF ==============================
function registrarPDFVisualizado(codigoQR) {
  const session = getSessionData();
  if (!session.usuario) return false;
  guardarEventoGuardia(makeRowRegistroEventosGuardia({
    timestamp: new Date(),
    guardia: session.usuario,
    tipoEvento: "Visualización PDF",
    puntoFisico: session.ubicacionEnTurno,
    codigoQR: codigoQR,
    pdfVisualizado: "Sí",
    loteDestino: "",
    resultado: "PDF visualizado",
    observaciones: "El guardia abrió el PDF del seguro."
  }));
  return true;
}

// ================== FINALIZAR EVENTO ==============================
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
  guardarEventoGuardia(makeRowRegistroEventosGuardia({
    timestamp: new Date(),
    guardia: session.usuario,
    tipoEvento: "Finalizar evento",
    puntoFisico: session.ubicacionEnTurno,
    codigoQR: codigoQR || "",
    pdfVisualizado: pdfVisto ? "Sí" : "No",
    loteDestino: "",
    resultado: resultado,
    observaciones: observaciones
  }));
  return { success: true };
}
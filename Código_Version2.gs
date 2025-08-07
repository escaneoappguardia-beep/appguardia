function onFormSubmit(e) {
  try {
    const r = e.values;

    // 📥 Datos del formulario
    const email = r[1];              // Columna B
    const tipoPermiso = r[2];        // Columna C
    const fechaInicio = r[3];        // Columna D
    const fechaFin = r[4];           // Columna E
    const frecuencia = r[5];         // Columna F
    const esRecurrente = r[6];       // Columna G
    const lote = r[7];               // Columna H
    const telefono = r[8];           // Columna I
    const archivo_adjunto = r[9];    // Columna J
    const nombre = r[10];            // Columna K
    const dni = r[11];               // Columna L
    const patente = r[12];           // Columna M

    if (!email || !email.includes("@")) {
      throw new Error("Email inválido o ausente. No se puede enviar.");
    }

    // =========================
    // NUEVO: Generar UUID único
    // =========================
    var uuid = Utilities.getUuid();

    // =========================
    // JSON QR con UUID
    // =========================
    const jsonQR = {
      codigoQR: uuid, // <-- Identificador ÚNICO
      dni: dni,
      nombre: nombre,
      tipo: tipoPermiso,
      vigencia: {
        desde: fechaInicio,
        hasta: fechaFin
      },
      acceso: {
        patente: patente,
        lote: lote,
        telefono: telefono
      },
      pdfUrl: "" // Se completará luego
    };

    const doc = DocumentApp.create("Permiso de acceso - " + nombre);
    const body = doc.getBody();

    // 📌 Logo
    try {
      const logo = DriveApp.getFileById("1UwGHKnKsSrqdWQE9DtgzBwWZR8fuZAso").getBlob();
      const logoPar = body.appendParagraph("");
      logoPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      logoPar.appendInlineImage(logo).setWidth(100).setHeight(100);
      body.appendParagraph("\n");
    } catch (errLogo) {
      Logger.log("Error al insertar logo: " + errLogo.message);
    }

    // 🧾 Encabezado
    body.appendParagraph("PERMISO DE ACCESO")
        .setHeading(DocumentApp.ParagraphHeading.HEADING1)
        .setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    body.appendParagraph("Miramar Links")
        .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
        .setFontSize(10).setBold(true);

    // 📋 Datos
    body.appendParagraph("\nNombre: " + nombre);
    body.appendParagraph("DNI: " + dni);
    body.appendParagraph("Tipo de permiso: " + tipoPermiso);
    body.appendParagraph("Fecha: " + fechaInicio + " a " + fechaFin);
    body.appendParagraph("Patente: " + patente);
    body.appendParagraph("Lote: " + lote);
    body.appendParagraph("Teléfono: " + telefono);

    // ⏸️ Guardar documento antes de generar PDF
    doc.saveAndClose();
    Utilities.sleep(1000);
    const pdfFile = DriveApp.getFileById(doc.getId());
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const pdf = pdfFile.getBlob().getAs(MimeType.PDF);
    const pdfUrl = "https://drive.google.com/uc?id=" + pdfFile.getId();

    // 🧠 JSON → QR
    jsonQR.pdfUrl = pdfUrl;
    const textoFinal = JSON.stringify(jsonQR).replace(/[^\x20-\x7E]/g, '').slice(0, 1000);
    const qrUrl = "https://quickchart.io/qr?text=" + encodeURIComponent(textoFinal) + "&size=200";

    // 🖼️ Insertar QR en documento (nuevo doc para poder editarlo)
    const docFinal = DocumentApp.openById(pdfFile.getId());
    const bodyFinal = docFinal.getBody();

    try {
      const qrBlob = UrlFetchApp.fetch(qrUrl).getBlob().copyBlob();
      const qrPar = bodyFinal.appendParagraph("\n\n");
      qrPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      qrPar.appendInlineImage(qrBlob).setWidth(180).setHeight(180);
      bodyFinal.appendParagraph("Escaneá el código QR para validar")
          .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
          .setFontSize(9);
      docFinal.saveAndClose(); // ✅ Ahora sí se cierra después del QR
    } catch (errQR) {
      Logger.log("Error al generar QR: " + errQR.message);
    }

    // 📤 Envío por correo
    try {
      let archivoSeguro;
      if (archivo_adjunto && archivo_adjunto.includes("https://")) {
        const match = archivo_adjunto.match(/[-\w]{25,}/);
        if (match) {
          const idArchivo = match[0];
          archivoSeguro = DriveApp.getFileById(idArchivo).getBlob();
        }
      }

      const adjuntos = archivoSeguro ? [pdf, archivoSeguro] : [pdf];

      GmailApp.sendEmail(email, "Permiso de acceso Miramar Links",
        "Hola " + nombre + ",\n\nAdjunto encontrás tu permiso digital y el archivo de seguro (si corresponde).\nMostralo al ingreso junto a tu DNI.\n\nSaludos,\nSeguridad Miramar Links",
        { attachments: adjuntos });

      Logger.log("✅ Correo enviado a: " + email);
    } catch (errEmail) {
      Logger.log("⚠️ Error al enviar correo: " + errEmail.message);
    }

    // ================================================
    // NUEVO: Insertar el UUID en la columna 14 (N)
    // ================================================
    // e.range.getRow() te da la fila real de la hoja (1-indexed)
    const hoja = SpreadsheetApp.getActiveSheet();
    const fila = e.range.getRow();
    hoja.getRange(fila, 14).setValue(uuid);

  } catch (errGeneral) {
    Logger.log("❌ Error general en onFormSubmit: " + errGeneral.message);
  }
}
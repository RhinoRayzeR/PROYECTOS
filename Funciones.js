function GenerarDocumento() {
  const TEMPLATE_ID    = "19i8CXEH6ysSUQH-YinXeWTpDCA3aAJeNqP49OOOh0zI";
  const DEST_FOLDER_ID = "16OQcf6w6OI9BTHA0uxfIPpst3g0vi2bY";
  const SS_ID          = "1GL5x-IoPZz4ZtQu8dIJgQ_5o5CRf2DIHqelUgkm7Q8E";
  const SHEET_NAME     = "INFORMES";

  const ss = SpreadsheetApp.openById(SS_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
//HOLAAAAAAAAAA COMO ESTAS
  if (!sheet) {
    const hojas = ss.getSheets().map(s => s.getName()).join(" | ");
    throw new Error("No se encontró la hoja '" + SHEET_NAME + "'. Hojas disponibles: " + hojas);
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return;

  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0];
  const rows = data.slice(1);

  const idx = getHeaderIndexes_(headers);

  // Verificar cuántos correos quedan disponibles antes de empezar
  const emailQuotaRestante = MailApp.getRemainingDailyQuota();
  Logger.log(`Cuota de correos restante: ${emailQuotaRestante}`);

  const templateFile = DriveApp.getFileById(TEMPLATE_ID);
  const destFolder = DriveApp.getFolderById(DEST_FOLDER_ID);

  // Rastrear errores para reportar al final
  const erroresCorreo = [];

  rows.forEach((row, i) => {
    const rowNumber = i + 2;

    const checked = row[idx.generar];
    const serie = safe_(row[idx.serie]);

    if (!checked || !serie) return;

    const cliente = safe_(row[idx.cliente]);
    const fecha = formatDate_(row[idx.fecha]);
    const modelo = safe_(row[idx.modelo]);
    const lampara = safe_(row[idx.lampara]);
    const tecnico = safe_(row[idx.tecnico]);
    const sede = safe_(row[idx.sede]);
    const correos = normalizeEmails_(safe_(row[idx.correo]));

    // ── Crear documento ──────────────────────────────────────────────────
    let copy, doc;
    try {
      const fileName = `Informe Técnico - ${cliente || "SIN CLIENTE"} - ${serie}`;
      copy = templateFile.makeCopy(fileName, destFolder);
      doc = DocumentApp.openById(copy.getId());
    } catch (e) {
      Logger.log(`Fila ${rowNumber}: error al crear el documento. ${e.message}`);
      registrarEstado_(sheet, rowNumber, idx, `❌ Error al crear doc: ${e.message}`);
      return; // Saltar esta fila, continuar con la siguiente
    }

    // ── Reemplazar marcadores de texto ───────────────────────────────────
    const body = doc.getBody();

    const replacements = {
      "{{cliente}}": cliente,
      "{{sede}}": sede,
      "{{direccion}}": safe_(row[idx.direccion]),
      "{{modelo}}": modelo,
      "{{lampara}}": lampara ? ` / ${lampara}` : "",
      "{{serie}}": serie,
      "{{tecnico}}": tecnico,
      "{{fecha}}": fecha,
      "{{fecha_generacion}}": formatFechaGeneracionLarga_(),
      "{{procedimiento}}": safe_(row[idx.procedimiento]),
      "{{cloro}}": safe_(row[idx.cloro]),
      "{{ubicacion}}": safe_(row[idx.ubicacion]),
      "{{conclusiones}}": safe_(row[idx.conclusiones])
    };

    Object.keys(replacements).forEach(key => {
      body.replaceText(escapeRegex_(key), replacements[key]);
    });

    // ── Insertar imágenes ────────────────────────────────────────────────
    insertImageAtMarker_(body, "{{foto_cloro}}", safe_(row[idx.fotoCloro]), {
      width: 320,
      center: true
    }, rowNumber);

    insertImageAtMarker_(body, "{{foto_11}}", safe_(row[idx.etiqueta]), {
      width: 150,
      center: true
    }, rowNumber);

    for (let n = 1; n <= 10; n++) {
      const colIndex = idx[`foto${n}`];
      const marker = `{{foto_${n}}}`;
      insertImageAtMarker_(body, marker, safe_(row[colIndex]), {
        width: 150,
        center: true
      }, rowNumber);
    }

    doc.saveAndClose();

    // ── Guardar link en columna "Link Word" ──────────────────────────────
    sheet.getRange(rowNumber, idx.linkWord + 1)
      .setFormula(`=HYPERLINK("${copy.getUrl()}","Abrir Word")`);

    // ── Enviar correo (con manejo de errores) ────────────────────────────
    let estadoCorreo = "✅ Sin correo";

    if (correos) {
      const asunto = `Informe técnico - ${cliente} - ${serie}`;
      const detalle = safe_(row[idx.conclusiones]);
      const textoLampara = lampara ? lampara : "No cuenta con lámpara UV";

      const cuerpo =
        `Buenas tardes,\n\n` +
        `Adjunto el informe técnico correspondiente al servicio realizado.\n\n` +
        `Fecha: ${fecha}\n` +
        `Cliente: ${cliente}\n` +
        `Sede: ${sede}\n` +
        `Modelo: ${modelo}\n` +
        `Lámpara: ${textoLampara}\n` +
        `Serie: ${serie}\n` +
        `Técnico: ${tecnico}\n` +
        `Detalle: ${detalle}\n\n` +
        `URL del Word:\n${copy.getUrl()}\n` +
        `Asimismo, comparto el enlace de la carpeta del Drive:\n${destFolder.getUrl()}\n\n` +
        `Saludos cordiales.\n` +
        `Jean Pierre Morales Alejos\n` +
        `Analista de Calidad y Gestión Operativa`;

      try {
        // Verificar cuota antes de cada envío
        if (MailApp.getRemainingDailyQuota() < 1) {
          throw new Error("Cuota diaria de correos agotada");
        }

        MailApp.sendEmail({
          to: correos,
          subject: asunto,
          body: cuerpo
        });

        estadoCorreo = "✅ Correo enviado";
        Logger.log(`Fila ${rowNumber}: correo enviado a ${correos}`);

      } catch (e) {
        estadoCorreo = `⚠️ Doc OK - Correo falló: ${e.message}`;
        Logger.log(`Fila ${rowNumber}: ERROR al enviar correo. ${e.message}`);
        erroresCorreo.push({ fila: rowNumber, serie, correos, error: e.message });
        // NO relanzar el error → el documento ya está creado, seguimos
      }
    }

    // ── Registrar estado en la hoja ──────────────────────────────────────
    registrarEstado_(sheet, rowNumber, idx, estadoCorreo);

    // ── Desmarcar checkbox ───────────────────────────────────────────────
    sheet.getRange(rowNumber, idx.generar + 1).setValue(false);
  });

  // ── Resumen final en el log ──────────────────────────────────────────
  if (erroresCorreo.length > 0) {
    Logger.log("══════════ CORREOS CON ERROR ══════════");
    erroresCorreo.forEach(e => {
      Logger.log(`Fila ${e.fila} | Serie: ${e.serie} | Destinatario: ${e.correos} | Error: ${e.error}`);
    });
    Logger.log(`Cuota restante al finalizar: ${MailApp.getRemainingDailyQuota()}`);
  }
}

// ── Helper: registrar estado en una columna "Estado" ──────────────────────────
// Si la columna no existe, escribe directamente en la celda sin romper nada.
function registrarEstado_(sheet, rowNumber, idx, mensaje) {
  try {
    if (idx.estado !== undefined && idx.estado !== null) {
      sheet.getRange(rowNumber, idx.estado + 1).setValue(mensaje);
    }
  } catch (e) {
    Logger.log(`No se pudo registrar estado en fila ${rowNumber}: ${e.message}`);
  }
}

// ── getHeaderIndexes_ ─────────────────────────────────────────────────────────
function getHeaderIndexes_(headers) {
  const norm = headers.map(h => normalizeHeader_(h));

  const find = (...names) => {
    for (const name of names) {
      const pos = norm.indexOf(normalizeHeader_(name));
      if (pos !== -1) return pos;
    }
    throw new Error(`No se encontró la columna: ${names.join(" / ")}`);
  };

  // findOptional: no lanza error si no existe, devuelve null
  const findOptional = (...names) => {
    for (const name of names) {
      const pos = norm.indexOf(normalizeHeader_(name));
      if (pos !== -1) return pos;
    }
    return null;
  };

  return {
    generar:     find("Generar informe"),
    linkWord:    find("Link Word"),
    correo:      find("Correo"),
    fecha:       find("Fecha"),
    cliente:     find("Cliente"),
    sede:        find("Sede"),
    direccion:   find("Direccion", "Dirección"),
    modelo:      find("Modelo"),
    serie:       find("Serie"),
    lampara:     find("Lampara UV", "Lámpara UV"),
    tecnico:     find("Tecnico Responsable", "Técnico Responsable"),
    etiqueta:    find("Etiqueta técnica del equipo"),
    cloro:       find(
      "Medicion de cloro inical",
      "Medicion de cloro inicial",
      "Medición de cloro inical",
      "Medición de cloro inicial"
    ),
    fotoCloro:   find("Foto de cloro", "Foto cloro"),
    ubicacion:   find("Ubicacion", "Ubicación"),
    procedimiento: find("Procedimiento"),
    conclusiones:  find("Conclusiones"),
    foto1:  find("Foto 1"),
    foto2:  find("Foto 2"),
    foto3:  find("Foto 3"),
    foto4:  find("Foto 4"),
    foto5:  find("Foto 5"),
    foto6:  find("Foto 6"),
    foto7:  find("Foto 7"),
    foto8:  find("Foto 8"),
    foto9:  find("Foto 9"),
    foto10: find("Foto 10"),
    // Columna opcional para registrar el estado del proceso
    estado: findOptional("Estado", "Estado correo", "Resultado")
  };
}

// ── Utilidades (sin cambios) ──────────────────────────────────────────────────
function normalizeHeader_(text) {
  return String(text || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function safe_(value) {
  return value == null ? "" : String(value).trim();
}

function formatDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "dd/MM/yyyy");
  }
  return safe_(value);
}

function formatFechaGeneracionLarga_() {
  const tz = Session.getScriptTimeZone();
  const hoy = new Date();
  const dia = Utilities.formatDate(hoy, tz, "d");
  const anio = Utilities.formatDate(hoy, tz, "yyyy");
  const meses = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
  ];
  const mes = meses[parseInt(Utilities.formatDate(hoy, tz, "M"), 10) - 1];
  return `${dia} de ${mes} ${anio}`;
}

function normalizeEmails_(emails) {
  if (!emails) return "";
  return emails
    .split(",")
    .map(e => e.trim())
    .filter(e => e)
    .join(",");
}

function escapeRegex_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function getDriveIdFromLink_(link) {
  if (!link) return null;
  const txt = String(link).trim();

  let m = txt.match(/\/d\/([A-Za-z0-9_-]{25,})/);
  if (m && m[1]) return m[1];

  m = txt.match(/[?&]id=([A-Za-z0-9_-]{25,})/);
  if (m && m[1]) return m[1];

  m = txt.match(/([A-Za-z0-9_-]{25,})/);
  return m ? m[1] : null;
}

function insertImageAtMarker_(body, marker, fileIdOrLink, opts = {}, rowNumForLog) {
  if (!fileIdOrLink) {
    body.replaceText(escapeRegex_(marker), "");
    return false;
  }

  const raw = String(fileIdOrLink).trim();
  const id = /^[A-Za-z0-9_-]{25,}$/.test(raw) ? raw : getDriveIdFromLink_(raw);

  if (!id) {
    Logger.log(`Fila ${rowNumForLog}: no se pudo obtener ID para ${marker}`);
    body.replaceText(escapeRegex_(marker), "");
    return false;
  }

  let blob;
  try {
    blob = DriveApp.getFileById(id).getBlob();
  } catch (e) {
    Logger.log(`Fila ${rowNumForLog}: no se pudo abrir imagen ${id}. Error: ${e.message}`);
    body.replaceText(escapeRegex_(marker), "");
    return false;
  }

  const found = body.findText(escapeRegex_(marker));
  if (!found) {
    Logger.log(`Fila ${rowNumForLog}: no se encontró marcador ${marker}`);
    return false;
  }

  const el = found.getElement();
  const start = found.getStartOffset();
  const end = found.getEndOffsetInclusive();
  const text = el.asText();
  text.deleteText(start, end);

  const paragraph = el.getParent();
  const img = paragraph.asParagraph().appendInlineImage(blob);

  const width = opts.width || 150;
  const ratio = img.getHeight() / img.getWidth();
  img.setWidth(width).setHeight(Math.round(width * ratio));

  if (opts.center) {
    paragraph.asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }

  return true;
}
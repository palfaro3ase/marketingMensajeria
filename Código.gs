// === NOMBRES DE HOJAS ===
const SHEET_CONTACTOS = 'Contactos';
const SHEET_CAMPAÑAS = 'Campañas';

// === UTILS ===
function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getConfigValue(key) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Config');
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  for (let row of data) {
    if (String(row[0]).trim() === key) return String(row[1] || '').trim();
  }
  return null;
}

// === TWILIO ===
function enviarWhatsApp(to, body) {
  const TWILIO_SID = getConfigValue('TWILIO_SID');
  const TWILIO_TOKEN = getConfigValue('TWILIO_TOKEN');
  const TWILIO_FROM = getConfigValue('TWILIO_WHATSAPP_FROM');

  if (!TWILIO_SID || !TWILIO_TOKEN || !TWILIO_FROM) {
    console.warn('Twilio no configurado. Verifica hoja "Config".');
    return;
  }

  const url = `https://api.twilio.com/2010-04-01/Accounts/${TWILIO_SID}/Messages.json`;
  const cleanTo = to.replace(/\D/g, '');
  let toNumber = cleanTo;
  if (/^[9]\d{8}$/.test(cleanTo)) {
    toNumber = '51' + cleanTo;
  } else if (!/^51[9]\d{8}$/.test(cleanTo)) {
    throw new Error('Número no válido para WhatsApp (debe ser 9 dígitos peruanos)');
  }

  const payload = {
    'To': 'whatsapp:+' + toNumber,
    'From': TWILIO_FROM,
    'Body': body
  };

  const options = {
    'method': 'post',
    'payload': payload,
    'headers': {
      'Authorization': 'Basic ' + Utilities.base64Encode(TWILIO_SID + ':' + TWILIO_TOKEN)
    }
  };

  try {
    UrlFetchApp.fetch(url, options);
  } catch (e) {
    console.error('Error WhatsApp:', e);
  }
}

// === CONTACTOS ===
function listarContactos() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CONTACTOS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  return data.length > 1 ? data.slice(1).map((r, index) => ({
    id: index + 1, // fila relativa (1 = primera fila de datos)
    Nombre: r[0] || '',
    Telefono: r[1] || '',
    Consentimiento: r[2] || ''
  })) : [];
}

function guardarContacto(datos) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CONTACTOS);
  
  let tel = String(datos.Telefono).replace(/\D/g, '');
  if (tel.length === 9 && /^[9]/.test(tel)) {
    tel = "'+51" + tel; // ✅ Apóstrofe incluido: "'+519..."
  } else if (tel.startsWith('51') && tel.length === 11 && /^[5]1[9]/.test(tel)) {
    tel = "'+51" + tel.substring(2);
  } else {
    throw new Error('Teléfono debe ser 9 dígitos peruanos (ej: 987654321)');
  }

  sheet.appendRow([datos.Nombre, tel, datos.Consentimiento]);
  return { ok: true };
}

function actualizarContacto(id, datos) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CONTACTOS);
  const data = sheet.getDataRange().getValues();
  if (id < 1 || id >= data.length) throw new Error('Contacto no encontrado');

  let tel = String(datos.Telefono).replace(/\D/g, '');
  if (tel.length === 9 && /^[9]/.test(tel)) {
    tel = "'+51" + tel;
  } else if (tel.startsWith('51') && tel.length === 11 && /^[5]1[9]/.test(tel)) {
    tel = "'+51" + tel.substring(2);
  } else {
    throw new Error('Teléfono debe ser 9 dígitos peruanos');
  }

  const row = id + 1;
  sheet.getRange(row, 1).setValue(datos.Nombre);
  sheet.getRange(row, 2).setValue(tel); // ✅ Esto ahora incluye el apóstrofe
  sheet.getRange(row, 3).setValue(datos.Consentimiento);
  return { ok: true };
}

function eliminarContacto(id) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CONTACTOS);
  const data = sheet.getDataRange().getValues();
  if (id < 1 || id >= data.length) {
    throw new Error('Contacto no encontrado');
  }
  sheet.deleteRow(id + 1);
  return { ok: true };
}

// === CAMPAÑAS ===
function listarCampanas() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CAMPAÑAS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  // Ahora esperamos 6 columnas: Nombre, Fecha, Video, Imagen, Estado, Plantilla
  return data.length > 1 ? data.slice(1).map((r, idx) => ({
    id: idx + 1,
    NombreCampaña: r[0] || '',
    FechaEnvio: r[1] instanceof Date ? r[1].toISOString().split('T')[0] : r[1] || '',
    UrlVideo: r[2] || '',
    UrlImagen: r[3] || '',
    Estado: r[4] || '',
    Plantilla: r[5] || '' // ✅ Nueva columna
  })) : [];
}

function guardarCampana(datos) {
  const ss = getSpreadsheet();
  const sheetCampanas = ss.getSheetByName(SHEET_CAMPAÑAS);
  const sheetContactos = ss.getSheetByName(SHEET_CONTACTOS);

  let fechaTexto = datos.FechaEnvio
    ? new Date(datos.FechaEnvio).toISOString().split("T")[0]
    : new Date().toISOString().split("T")[0];

  const plantilla = (datos.Plantilla || "").trim();

  sheetCampanas.appendRow([
    datos.NombreCampaña,
    fechaTexto,
    datos.UrlVideo || "",
    datos.UrlImagen || "",
    "Pendiente",
    plantilla
  ]);

  // generar links
  const lastCol = sheetContactos.getLastColumn() + 1;
  sheetContactos.getRange(1, lastCol).setValue(datos.NombreCampaña);

  const nombres = sheetContactos.getRange(2, 1, sheetContactos.getLastRow() - 1).getValues();
  const telefonos = sheetContactos.getRange(2, 2, sheetContactos.getLastRow() - 1).getValues();

  const rich = [];

  for (let i = 0; i < nombres.length; i++) {
    const nombre = (nombres[i][0] || "").trim();
    let telefono = (telefonos[i][0] || "").trim().replace(/['+]/g, "");

    if (!/^51[9]\d{8}$/.test(telefono)) {
      rich.push([SpreadsheetApp.newRichTextValue().setText("Número inválido").build()]);
      continue;
    }

    // reemplazar @usuario por nombre — sin tocar emojis
    let mensaje = plantilla.replace(/@usuario/g, nombre);

    const url = "https://api.whatsapp.com/send?phone=" +
      telefono +
      "&text=" +
      encodeWhatsAppText(mensaje);  // ← USAMOS encodeWhatsAppText

    const display = "Enviar promoción a " + nombre;

    rich.push([
      SpreadsheetApp.newRichTextValue()
        .setText(display)
        .setLinkUrl(url)
        .build()
    ]);
  }

  sheetContactos.getRange(2, lastCol, rich.length, 1).setRichTextValues(rich);

  return { ok: true };
}


function eliminarCampana(nombre) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_CAMPAÑAS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === nombre) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error('No encontrado');
}

function actualizarEstadoCampana(nombreCampaña, nuevoEstado) {
  if (!['Pendiente', 'Enviado'].includes(nuevoEstado)) {
    throw new Error('Estado inválido');
  }

  const sheet = getSpreadsheet().getSheetByName(SHEET_CAMPAÑAS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === nombreCampaña) {
      sheet.getRange(i + 1, 5).setValue(nuevoEstado);
      return { ok: true };
    }
  }
  throw new Error('Campaña no encontrada');
}

// === WEB APP: RUTEO SIN MENÚ ===
function doGet(e) {
  const path = e?.parameter?.path;

  if (path === '/contactos') {
    return HtmlService.createTemplateFromFile('Contactos').evaluate()
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (path === '/campanas') {
    return HtmlService.createTemplateFromFile('Campanas').evaluate()
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (path === '/enviar') { // ✅ Nueva ruta
    return HtmlService.createTemplateFromFile('Enviar').evaluate()
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else {
    return HtmlService.createHtmlOutput(`
      <h2>⚠️ Ruta no especificada</h2>
      <p>Usa: <code>?path=/contactos</code>, <code>?path=/campanas</code> o <code>?path=/enviar</code></p>
    `);
  }
}

function eliminarCampana(id) {
  const ss = getSpreadsheet();
  const sheetCampanas = ss.getSheetByName(SHEET_CAMPAÑAS);
  const sheetContactos = ss.getSheetByName(SHEET_CONTACTOS);
  const dataCampanas = sheetCampanas.getDataRange().getValues();

  if (id < 1 || id >= dataCampanas.length) throw new Error('Campaña no encontrada');

  const nombreCampaña = String(dataCampanas[id][0]).trim();

  // 1. Eliminar de hoja Campañas
  sheetCampanas.deleteRow(id + 1);

  // 2. Si existe hoja Contactos, eliminar la columna con ese nombre
  if (sheetContactos) {
    const lastCol = sheetContactos.getLastColumn();
    if (lastCol >= 1) {
      const headers = sheetContactos.getRange(1, 1, 1, lastCol).getValues()[0];
      // Buscar de derecha a izquierda para evitar problemas si hay nombres repetidos
      for (let c = lastCol - 1; c >= 0; c--) {
        if (String(headers[c]).trim() === nombreCampaña) {
          sheetContactos.deleteColumn(c + 1); // +1 porque las columnas en getRange son 1-based
          break; // eliminar solo la primera coincidencia (de izquierda a derecha sería la primera, pero borramos la última encontrada para mayor seguridad)
        }
      }
    }
  }

  return { ok: true };
}

function actualizarCampana(id, datos) {
  const ss = getSpreadsheet();
  const sheetCampanas = ss.getSheetByName(SHEET_CAMPAÑAS);
  const sheetContactos = ss.getSheetByName(SHEET_CONTACTOS);

  const dataCampanas = sheetCampanas.getDataRange().getValues();
  if (id < 1 || id >= dataCampanas.length) throw new Error('Campaña no encontrada');

  const nombreAntiguo = String(dataCampanas[id][0] || '').trim();
  const nombreNuevo = String(datos.NombreCampaña || '').trim();
  const plantillaNueva = String(datos.Plantilla || '').trim();
  if (!nombreNuevo) throw new Error('Nombre de campaña requerido');

  let fechaTexto = '';
  if (datos.FechaEnvio) {
    const d = new Date(datos.FechaEnvio);
    if (isNaN(d)) throw new Error('Fecha inválida');
    fechaTexto = d.toISOString().split('T')[0];
  } else {
    fechaTexto = dataCampanas[id][1] || new Date().toISOString().split('T')[0];
  }

  const estado = datos.Estado || dataCampanas[id][4] || 'Pendiente';

  // Si el nombre NO cambia: solo actualizamos y regeneramos enlaces si es necesario
  if (nombreAntiguo === nombreNuevo) {
    const row = id + 1;
    sheetCampanas.getRange(row, 1, 1, 6).setValues([[
      nombreNuevo,
      fechaTexto,
      datos.UrlVideo || dataCampanas[id][2] || '',
      datos.UrlImagen || dataCampanas[id][3] || '',
      estado,
      plantillaNueva
    ]]);

    // Regenerar enlaces en Contactos con nueva plantilla
    if (sheetContactos) {
      const lastCol = sheetContactos.getLastColumn();
      const headers = sheetContactos.getRange(1, 1, 1, lastCol).getValues()[0];
      const colIndex = headers.indexOf(nombreNuevo);
      if (colIndex !== -1) {
        const colNum = colIndex + 1;
        const numRows = Math.max(sheetContactos.getLastRow(), 2);
        const nombresRango = sheetContactos.getRange(2, 1, numRows - 1, 1).getValues();
        const telefonosRango = sheetContactos.getRange(2, 2, numRows - 1, 1).getValues();

        const richTextValues = [];
        for (let i = 0; i < nombresRango.length; i++) {
          const nombre = String(nombresRango[i][0] || '').trim();
          let telefono = String(telefonosRango[i][0] || '').trim();

          if (!nombre || !telefono) {
            richTextValues.push([SpreadsheetApp.newRichTextValue().setText('').build()]);
            continue;
          }

          telefono = telefono.replace(/['+]/g, '');
          if (!/^51[9]\d{8}$/.test(telefono)) {
            richTextValues.push([SpreadsheetApp.newRichTextValue().setText('Número inválido').build()]);
            continue;
          }

          let mensaje = plantillaNueva || 'Hola @usuario, mira nuestra nueva promoción.';
          mensaje = mensaje.replace(/@usuario/g, nombre);
          const mensajeCodificado = encodeWhatsAppText(mensaje);
          const url = `https://wa.me/${telefono}?text=${mensajeCodificado}&app_absent=0`;
          const textoVisible = `Enviar promoción a ${nombre}`;

          const richText = SpreadsheetApp.newRichTextValue()
            .setText(textoVisible)
            .setLinkUrl(url)
            .build();

          richTextValues.push([richText]);
        }

        if (richTextValues.length > 0) {
          sheetContactos.getRange(2, colNum, richTextValues.length, 1).setRichTextValues(richTextValues);
        }
      }
    }

    return { ok: true };
  }

  // === Nombre cambió: eliminar columna antigua y crear nueva ===
  if (sheetContactos) {
    const lastCol = sheetContactos.getLastColumn();
    const headers = sheetContactos.getRange(1, 1, 1, lastCol).getValues()[0];
    for (let c = lastCol - 1; c >= 0; c--) {
      if (String(headers[c]).trim() === nombreAntiguo) {
        sheetContactos.deleteColumn(c + 1);
        break;
      }
    }
  }

  // Actualizar fila
  const row = id + 1;
  sheetCampanas.getRange(row, 1, 1, 6).setValues([[
    nombreNuevo,
    fechaTexto,
    datos.UrlVideo || dataCampanas[id][2] || '',
    datos.UrlImagen || dataCampanas[id][3] || '',
    estado,
    plantillaNueva
  ]]);

  // Crear nueva columna
  if (sheetContactos) {
    const lastCol = sheetContactos.getLastColumn();
    const newCol = lastCol + 1;
    const numRows = Math.max(sheetContactos.getLastRow(), 2);
    sheetContactos.getRange(1, newCol).setValue(nombreNuevo);

    const nombresRango = sheetContactos.getRange(2, 1, numRows - 1, 1).getValues();
    const telefonosRango = sheetContactos.getRange(2, 2, numRows - 1, 1).getValues();

    const richTextValues = [];
    for (let i = 0; i < nombresRango.length; i++) {
      const nombre = String(nombresRango[i][0] || '').trim();
      let telefono = String(telefonosRango[i][0] || '').trim();

      if (!nombre || !telefono) {
        richTextValues.push([SpreadsheetApp.newRichTextValue().setText('').build()]);
        continue;
      }

      telefono = telefono.replace(/['+]/g, '');
      if (!/^51[9]\d{8}$/.test(telefono)) {
        richTextValues.push([SpreadsheetApp.newRichTextValue().setText('Número inválido').build()]);
        continue;
      }

      let mensaje = plantillaNueva || 'Hola @usuario, mira nuestra nueva promoción.';
      mensaje = mensaje.replace(/@usuario/g, nombre);
      const mensajeCodificado = encodeWhatsAppText(mensaje);
      const url = `https://wa.me/${telefono}?text=${mensajeCodificado}&app_absent=0`;
      const textoVisible = `Enviar promoción a ${nombre}`;

      const richText = SpreadsheetApp.newRichTextValue()
        .setText(textoVisible)
        .setLinkUrl(url)
        .build();

      richTextValues.push([richText]);
    }

    if (richTextValues.length > 0) {
      sheetContactos.getRange(2, newCol, richTextValues.length, 1).setRichTextValues(richTextValues);
    }
  }

  return { ok: true };
}

// === ENVIAR (nueva sección) ===
function listarNombresCampanasParaDropdown() {
  const ss = getSpreadsheet();
  const sheetCampanas = ss.getSheetByName(SHEET_CAMPAÑAS);
  if (!sheetCampanas) return [];
  const data = sheetCampanas.getDataRange().getValues();
  return data.length > 1 ? data.slice(1).map(r => String(r[0]).trim()).filter(n => n) : [];
}

function obtenerContactosConEnlace(nombreCampaña, pagina = 1, limite = 20) {
  const sheetContactos = getSpreadsheet().getSheetByName(SHEET_CONTACTOS);
  if (!sheetContactos) return { contactos: [], total: 0 };

  const headers = sheetContactos.getRange(1, 1, 1, sheetContactos.getLastColumn()).getValues()[0];
  const colIndex = headers.findIndex(h => String(h).trim() === nombreCampaña);
  if (colIndex === -1) return { contactos: [], total: 0 };

  const nombreCol = 1; // Columna A
  const enlaceCol = colIndex + 1; // columna de la campaña

  const totalRows = sheetContactos.getLastRow();
  const totalDatos = Math.max(0, totalRows - 1); // -1 por encabezado

  const offset = (pagina - 1) * limite;
  const numRows = Math.min(limite, totalDatos - offset);
  if (numRows <= 0) return { contactos: [], total: totalDatos };

  // Leer solo el rango necesario
  const nombres = sheetContactos.getRange(2 + offset, nombreCol, numRows, 1).getValues();
  const enlacesRich = sheetContactos.getRange(2 + offset, enlaceCol, numRows, 1).getRichTextValues();

  const contactos = [];
  for (let i = 0; i < nombres.length; i++) {
    const nombre = String(nombres[i][0] || '').trim();
    const rich = enlacesRich[i][0];
    const texto = rich.getText().trim();
    const url = rich.getLinkUrl();

    // Si no hay enlace, intentamos detectar si es un mensaje de error
    const esValido = url && texto && !texto.includes('inválido') && texto !== '';

    contactos.push({
      nombre: nombre || '—',
      textoEnlace: texto || '—',
      urlEnlace: esValido ? url : null
    });
  }

  return { contactos, total: totalDatos };
}

/**
 * Codifica textos para WhatsApp sin usar TextEncoder (porque no existe
 * en Apps Script). Soporta emojis y full Unicode.
 */
function encodeWhatsAppText(text) {
  if (!text) return "";
  
  text = String(text).normalize("NFC");
  text = text.replace(/\r/g, "");     
  text = text.replace(/\uFFFD/g, ""); 
  
  return encodeURIComponent(text);
}

function debugUnicode(text) {
  let out = [];
  for (let c of Array.from(text)) {
    out.push(c + ' U+' + c.codePointAt(0).toString(16).toUpperCase());
  }
  Logger.log(out.join('\n'));
}

function probarEmoji() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Campañas");
  const raw = sh.getRange("F5").getValue(); // o la celda donde está el mensaje
  
  Logger.log(raw);
  Logger.log(JSON.stringify(raw)); 
}

function pruebaEncode() {
  const texto = "👋 🦷 👍🏻";
  Logger.log( encodeWhatsAppText(texto) );
}

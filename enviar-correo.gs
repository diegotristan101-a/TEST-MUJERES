/**
 * TEST — VINCULACIÓN · CAPACITACIÓN · ATRACCIÓN
 * Comité de Mujeres Emprendedoras · Hecho por Diego Muñoz
 *
 * Recibe las respuestas del formulario y hace dos cosas:
 *   1. Manda el reporte completo al correo del comité.
 *   2. Guarda una fila en la hoja de registro.
 *
 * La participante NO recibe copia y NO ve sus resultados.
 *
 * ┌──────────────────────────────────────────────────────────────────┐
 * │ IMPORTANTE                                                       │
 * │ Este script va en un PROYECTO NUEVO de Apps Script, no encima    │
 * │ del que ya tienes. Ese otro sigue sirviendo al diagnóstico       │
 * │ CARAN y si lo reemplazas, lo rompes.                             │
 * └──────────────────────────────────────────────────────────────────┘
 */

// ══════════ LO ÚNICO QUE NORMALMENTE VAS A QUERER CAMBIAR ══════════

var DESTINO          = "comitemujerescluster@gmail.com";
var COPIA_A          = "";   // opcional: otra dirección que reciba copia. Déjalo vacío si no la quieres.
var REMITENTE        = "Comité de Mujeres Emprendedoras";
var NOMBRE_DEL_LIBRO = "Registro · Test Comité de Mujeres Emprendedoras";
var GUARDAR_EN_HOJA  = true;

// ═══════════════════════════════════════════════════════════════════

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);

    var correo = {
      to: DESTINO,                        // fijo: el formulario nunca manda una dirección
      subject: d.asunto || "Nueva respuesta del test",
      htmlBody: d.html,
      name: d.remitente || REMITENTE,
      inlineImages: { logofamo: logoBlob() }
    };
    if (COPIA_A) correo.cc = COPIA_A;
    MailApp.sendEmail(correo);

    if (GUARDAR_EN_HOJA) guardar(d);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

/** Guarda una fila con los encabezados y valores que manda el formulario. */
function guardar(d) {
  if (!d.encabezados || !d.valores) return;

  var sh = hoja(d.hoja || "Mujeres");
  if (sh.getLastRow() === 0) {
    var cab = ["Recibido"].concat(d.encabezados);
    sh.appendRow(cab);
    sh.getRange(1, 1, 1, cab.length).setFontWeight("bold").setBackground("#E4EAF2");
    sh.setFrozenRows(1);
  }
  sh.appendRow([new Date()].concat(d.valores));
}

/** El libro de registro. Lo crea la primera vez y recuerda su id. */
function libro() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("HOJA_ID"), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(NOMBRE_DEL_LIBRO);
    props.setProperty("HOJA_ID", ss.getId());
  }
  return ss;
}

/** Abre, o crea, la pestaña que se pidió */
function hoja(nombre) {
  var ss = libro();
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function logoBlob() {
  return Utilities.newBlob(Utilities.base64Decode(LOGO_B64), "image/png", "famo.png");
}

/**
 * ▶ EJECUTA ESTA FUNCIÓN para probar. Nunca ejecutes doPost a mano.
 * Manda un correo de prueba y deja en el registro la liga del libro.
 */
function prueba() {
  var c = {
    to: DESTINO,
    subject: "Prueba · Test Comité de Mujeres Emprendedoras",
    htmlBody: '<div style="font-family:Arial;background:#EFEDE6;padding:22px">' +
              '<img src="cid:logofamo" height="52"><p style="color:#2A2823;font-size:15px">' +
              'Si ves este mensaje y el logo de arriba, el servicio quedó listo.</p></div>',
    name: REMITENTE,
    inlineImages: { logofamo: logoBlob() }
  };
  if (COPIA_A) c.cc = COPIA_A;
  MailApp.sendEmail(c);
  Logger.log("Enviado a: " + DESTINO + (COPIA_A ? "  ·  con copia a: " + COPIA_A : "  ·  sin copia"));
  Logger.log("Libro de registro: " + libro().getUrl());
  Logger.log("Correos que te quedan hoy: " + MailApp.getRemainingDailyQuota());
}

function diagnostico() {
  Logger.log("Cuenta que ejecuta: " + Session.getEffectiveUser().getEmail());
  Logger.log("Correos disponibles hoy: " + MailApp.getRemainingDailyQuota());
  Logger.log("Destino configurado: " + DESTINO);
  Logger.log("Copia a: " + (COPIA_A || "(ninguna)"));
  Logger.log("Filas registradas: " + Math.max(0, hoja("Mujeres").getLastRow() - 1));
  Logger.log("Libro de registro: " + libro().getUrl());
}

// Logo de Famo Alimentos. No lo edites.
var LOGO_B64 = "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";

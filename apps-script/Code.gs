/**
 * THE LAST RAVE — sistema de registro (Google Apps Script, gratis)
 * Guarda cada registro en esta hoja y manda la entrada por correo con PDF + evento de calendario.
 *
 * CÓMO INSTALARLO (una sola vez):
 * 1. Crea una hoja nueva en Google Sheets (ej. "The Last Rave - Guestlist").
 * 2. Menú Extensiones > Apps Script. Borra lo que haya y pega TODO este código. Guarda.
 * 3. Arriba elige la función "setup" y dale Ejecutar. Acepta los permisos (hoja + enviar correo).
 * 4. Implementar > Nueva implementación > tipo "Aplicación web".
 *      Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier persona
 *    Copia la URL que termina en /exec y pásamela.
 */

const CFG = {
  CAPACITY: 300,               // cupo máximo de PERSONAS (cámbialo)
  ADMIN_PIN: "CAMBIA-ESTE-PIN", // PIN para ver la lista en /puerta (cámbialo)
  SHEET: "Guestlist",
  EVENT_TITLE: "THE LAST RAVE",
  DATE_LABEL: "Sábado 19 de diciembre 2026",
  TIME_LABEL: "9:00 PM",
  PLACE: "Santana Pacueco, San Diego de la Unión, Guanajuato",
  START_UTC: "20261220T030000Z", // 19 dic 9:00 PM hora centro (UTC-6)
  END_UTC:   "20261220T110000Z", // 20 dic 5:00 AM
  MAP_URL: "https://maps.app.goo.gl/tHj5ZcHh2KVTDGVH9",
  SENDER_NAME: "THE LAST RAVE"
};

const HEADERS = ["Fecha registro", "Código", "Nombre", "Correo", "Personas", "Llegó", "Hora llegada"];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CFG.SHEET);
  if (!sh) sh = ss.insertSheet(CFG.SHEET);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight("bold").setBackground("#1e1e23").setFontColor("#ffffff");
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, HEADERS.length, 140);
  sh.setColumnWidth(3, 220); sh.setColumnWidth(4, 220);
  // Resumen a la derecha
  sh.getRange("I1:J4").setValues([
    ["Resumen", ""],
    ["Personas registradas", "=SUM(E2:E)"],
    ["Personas que llegaron", "=SUMIF(F2:F,TRUE,E2:E)"],
    ["Lugares libres", "=" + CFG.CAPACITY + "-J2"]
  ]);
  sh.getRange("I1:J1").setFontWeight("bold");
  ss.toast("Listo. Ahora implementa como Aplicación web.");
}

/* Marca la hora de llegada automáticamente cuando palomeas "Llegó" */
function onEdit(e) {
  const r = e.range, sh = r.getSheet();
  if (sh.getName() !== CFG.SHEET || r.getColumn() !== 6 || r.getRow() < 2) return;
  sh.getRange(r.getRow(), 7).setValue(r.getValue() === true ? new Date() : "");
}

function doGet(e) {
  const sh = getSheet_();
  const registered = countPeople_(sh);
  return json_({ capacity: CFG.CAPACITY, registered: registered, remaining: Math.max(0, CFG.CAPACITY - registered) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents || "{}");
    if (d.action === "list") {
      if (String(d.pin || "") !== CFG.ADMIN_PIN || CFG.ADMIN_PIN === "CAMBIA-ESTE-PIN") return json_({ ok: false, error: "PIN incorrecto" });
      const shL = getSheet_(), lastL = shL.getLastRow();
      const rowsL = lastL >= 2 ? shL.getRange(2, 1, lastL - 1, 5).getValues() : [];
      return json_({ ok: true, people: countPeople_(shL), list: rowsL.map(r => ({ code: r[1], name: r[2], guests: Number(r[4]) || 1 })) });
    }
    const name = String(d.name || "").trim().slice(0, 80);
    const email = String(d.email || "").trim().toLowerCase().slice(0, 120);
    let guests = parseInt(d.guests, 10); if (!(guests >= 1 && guests <= 4)) guests = 1;

    if (name.length < 3) return json_({ ok: false, error: "Escribe tu nombre completo." });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ ok: false, error: "Revisa tu correo." });

    const sh = getSheet_();
    const last = sh.getLastRow();
    if (last >= 2) {
      const rows = sh.getRange(2, 1, last - 1, 5).getValues();
      const found = rows.find(r => String(r[3]).toLowerCase() === email);
      if (found) return json_({ ok: true, existing: true, code: found[1], name: found[2], guests: Number(found[4]) || 1 });
    }

    const registered = countPeople_(sh);
    if (registered + guests > CFG.CAPACITY) {
      const left = Math.max(0, CFG.CAPACITY - registered);
      return json_({ ok: false, error: left > 0 ? "Solo quedan " + left + " lugares." : "Lo sentimos, el cupo está lleno." });
    }

    const code = newCode_(sh);
    sh.appendRow([new Date(), code, name, email, guests, false, ""]);
    sh.getRange(sh.getLastRow(), 6).insertCheckboxes();
    SpreadsheetApp.flush();

    try { sendTicket_(name, email, code, guests); } catch (err) { console.error(err); }

    return json_({ ok: true, code: code, name: name, guests: guests });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "Error al registrar, intenta de nuevo." });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function sendTicket_(name, email, code, guests) {
  const safe = s => String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const people = guests > 1 ? guests + " (tú +" + (guests - 1) + ")" : "1";
  const gcal = "https://calendar.google.com/calendar/render?action=TEMPLATE"
    + "&text=" + encodeURIComponent(CFG.EVENT_TITLE)
    + "&dates=" + CFG.START_UTC + "/" + CFG.END_UTC
    + "&details=" + encodeURIComponent("Código: " + code + " · " + name + " · " + guests + " persona(s)")
    + "&location=" + encodeURIComponent(CFG.PLACE);

  const ticketHtml =
    '<div style="max-width:520px;margin:0 auto;background:#2a2a31;border:2px solid #ff4d3d;border-radius:18px;overflow:hidden;font-family:Arial,Helvetica,sans-serif;color:#f4f0ff">' +
      '<div style="padding:24px">' +
        '<div style="font-size:11px;letter-spacing:4px;color:#ff4d3d">ENTRADA · ACCESO GRATIS</div>' +
        '<div style="font-size:40px;font-weight:900;line-height:1;margin:10px 0 18px;color:#ffffff">THE LAST RAVE</div>' +
        '<table width="100%" cellpadding="0" cellspacing="0" style="color:#f4f0ff;font-size:14px">' +
          '<tr><td style="padding-bottom:12px"><div style="font-size:10px;color:#9a8fb8;letter-spacing:2px">NOMBRE</div><b>' + safe(name) + '</b></td>' +
              '<td style="padding-bottom:12px"><div style="font-size:10px;color:#9a8fb8;letter-spacing:2px">PERSONAS</div><b>' + people + '</b></td></tr>' +
          '<tr><td><div style="font-size:10px;color:#9a8fb8;letter-spacing:2px">FECHA</div><b>' + CFG.DATE_LABEL + '</b></td>' +
              '<td><div style="font-size:10px;color:#9a8fb8;letter-spacing:2px">HORA</div><b>' + CFG.TIME_LABEL + '</b></td></tr>' +
          '<tr><td colspan="2" style="padding-top:12px"><div style="font-size:10px;color:#9a8fb8;letter-spacing:2px">LUGAR</div><b>' + CFG.PLACE + '</b><br><a href="' + CFG.MAP_URL + '" style="color:#ff4d3d;font-size:13px">Ver en Google Maps</a></td></tr>' +
        '</table>' +
      '</div>' +
      '<div style="border-top:2px dashed #4a4a55;margin:0 16px"></div>' +
      '<div style="padding:22px;text-align:center">' +
        '<div style="font-size:10px;letter-spacing:4px;color:#9a8fb8">CÓDIGO DE ENTRADA</div>' +
        '<div style="font-family:Courier New,monospace;font-size:38px;font-weight:bold;letter-spacing:5px;color:#ffffff;margin-top:6px">' + code + '</div>' +
        '<div style="font-size:12px;color:#9a8fb8;margin-top:8px">Enséñalo en la puerta</div>' +
      '</div>' +
    '</div>';

  const body =
    '<div style="background:#1e1e23;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;color:#f4f0ff">' +
      '<p style="text-align:center;font-size:16px;margin:0 0 18px">¡Hola ' + safe(name.split(" ")[0]) + '! Ya estás en la lista 🔊</p>' +
      ticketHtml +
      '<p style="text-align:center;margin:22px 0 8px"><a href="' + gcal + '" style="background:#ff4d3d;color:#fff;text-decoration:none;padding:12px 18px;border-radius:10px;font-weight:bold;display:inline-block">📅 Agregar a Google Calendar</a></p>' +
      '<p style="text-align:center;font-size:12px;color:#9a8fb8;margin:6px 0 0">¿Usas iPhone u Outlook? Abre el archivo <b>the-last-rave.ics</b> adjunto.<br>Tu entrada también va adjunta en PDF.</p>' +
      '<p style="text-align:center;font-size:12px;color:#cfcfd6;margin:18px 0 0">🎁 Sube una historia etiquetando a Future Dance y entra gratis al After Party Vol.5.</p>' +
      '<p style="text-align:center;font-size:12px;color:#9a8fb8;margin:14px 0 0">Acceso gratis · Trae tu bebida</p>' +
    '</div>';

  const pdfHtml = '<html><body style="background:#1e1e23;margin:0;padding:30px">' + ticketHtml + '</body></html>';
  const pdf = Utilities.newBlob(pdfHtml, "text/html", "entrada.html").getAs("application/pdf").setName("Entrada-" + code + ".pdf");

  const ics = [
    "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//THE LAST RAVE//ES", "METHOD:PUBLISH", "BEGIN:VEVENT",
    "UID:" + code + "@thelastrave", "DTSTAMP:" + Utilities.formatDate(new Date(), "UTC", "yyyyMMdd'T'HHmmss'Z'"),
    "DTSTART:" + CFG.START_UTC, "DTEND:" + CFG.END_UTC,
    "SUMMARY:" + CFG.EVENT_TITLE, "LOCATION:" + CFG.PLACE.replace(/,/g, "\\,"),
    "DESCRIPTION:Código: " + code + " · " + guests + " persona(s)",
    "BEGIN:VALARM", "TRIGGER:-PT3H", "ACTION:DISPLAY", "DESCRIPTION:THE LAST RAVE hoy", "END:VALARM",
    "END:VEVENT", "END:VCALENDAR"
  ].join("\r\n");
  const icsBlob = Utilities.newBlob(ics, "text/calendar", "the-last-rave.ics");

  MailApp.sendEmail({
    to: email,
    subject: "🎟️ Tu entrada · THE LAST RAVE · " + code,
    htmlBody: body,
    name: CFG.SENDER_NAME,
    attachments: [pdf, icsBlob]
  });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CFG.SHEET);
  if (!sh) { setup(); sh = ss.getSheetByName(CFG.SHEET); }
  return sh;
}

function countPeople_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  return sh.getRange(2, 5, last - 1, 1).getValues().reduce((a, r) => a + (Number(r[0]) || 0), 0);
}

function newCode_(sh) {
  const abc = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const last = sh.getLastRow();
  const used = last >= 2 ? new Set(sh.getRange(2, 2, last - 1, 1).getValues().map(r => r[0])) : new Set();
  let code;
  do {
    code = "TLR-";
    for (let i = 0; i < 5; i++) code += abc.charAt(Math.floor(Math.random() * abc.length));
  } while (used.has(code));
  return code;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* Prueba: ejecútala para mandarte una entrada de ejemplo a tu propio correo */
function probarCorreo() {
  sendTicket_("Prueba DJ", Session.getActiveUser().getEmail(), "TLR-TEST1", 2);
}

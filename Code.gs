/**
 * Inventario de Piso · Q. Roo — Backend en Google Apps Script
 * Guarda cada reporte en la hoja "Historial" (una fila por CEDIS por viernes)
 * y arma la hoja "Reporte" con el formato del archivo Inventario_Pisos_Viernes.
 */

const TOKEN = "piso-qroo-adrian-2026";          // igual que CONFIG.TOKEN en index.html
const HOJA = "Historial";
const CEDIS = ["CANCUN", "CHETUMAL", "COZUMEL", "PLAYA DEL CARMEN", "VALLADOLID"];
const SECC = ["NUE", "REP", "ENR", "CHA"];
const TIPOS = ["1P", "2P", "3P", "MM", "ME"];
const CAMPOS = SECC.flatMap(s => TIPOS.map(t => s + "_" + t));
const ENCABEZADOS = ["viernes", "cedis", "nombre", "fecha_envio", ...CAMPOS, "observaciones", "firma"];
const CARPETA_FIRMAS = "Firmas Inventario Piso";   // carpeta en tu Drive donde se guardan las firmas

const ADMIN_PIN = "2580";                     // igual que CONFIG.ADMIN_PIN en index.html
const APP_URL = "";                           // ej. https://TU-USUARIO.github.io/piso-qroo/

/* ---- Recordatorios: llena solo los canales que vayas a usar ---- */
// 1) Notificación de la app: pega en Propiedades del script la clave FCM_CUENTA (ver LEEME).
// 2) Correo
const CORREOS = { "CANCUN": "", "CHETUMAL": "", "COZUMEL": "", "PLAYA DEL CARMEN": "", "VALLADOLID": "" };
const CORREO_ADMIN = "";   // te llega el resumen de quién falta
// 3) WhatsApp automático vía CallMeBot (cada encargado activa su apikey una vez). Teléfono con lada: "+529981234567"
const WHATSAPP = {
  "CANCUN":           { tel: "", apikey: "" },
  "CHETUMAL":         { tel: "", apikey: "" },
  "COZUMEL":          { tel: "", apikey: "" },
  "PLAYA DEL CARMEN": { tel: "", apikey: "" },
  "VALLADOLID":       { tel: "", apikey: "" }
};
const WHATSAPP_ADMIN = { tel: "", apikey: "" };   // opcional: resumen a tu WhatsApp

/* ------------------------- API ------------------------- */
function doGet(e) {
  const p = e.parameter || {};
  if (p.token !== TOKEN) return json({ ok: false, error: "Clave inválida" });
  const filas = leer();
  if (p.accion === "semana") return json({ ok: true, registros: filas.filter(r => r.viernes === p.viernes) });
  if (p.accion === "anterior") {
    const deCedis = filas.filter(r => r.cedis === p.cedis);
    const actual = deCedis.find(r => r.viernes === p.viernes) || null;
    const anterior = deCedis.filter(r => r.viernes < p.viernes).sort((a, b) => a.viernes < b.viernes ? 1 : -1)[0] || null;
    return json({ ok: true, actual, anterior });
  }
  return json({ ok: true, mensaje: "API activa" });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: "Datos inválidos" }); }
  if (b.token !== TOKEN) return json({ ok: false, error: "Clave inválida" });
  if (b.accion === "token") return guardarToken(b);
  if (b.accion === "recordar") {
    if (b.pin !== ADMIN_PIN) return json({ ok: false, error: "PIN inválido" });
    return json({ ok: true, ...enviarRecordatorios(b.viernes) });
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(b.viernes) || CEDIS.indexOf(b.cedis) < 0) return json({ ok: false, error: "CEDIS o fecha inválidos" });
  if (!claveValida(b.cedis, b.clave)) return json({ ok: false, error: "Clave del CEDIS incorrecta", clave: false });
  if (!/^data:image\/png;base64,/.test(b.firma || "") || b.firma.length > 400000) return json({ ok: false, error: "Falta la firma" });
  const urlFirma = guardarFirma(b);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja();
    const fila = ENCABEZADOS.map(h => {
      if (h === "fecha_envio") return new Date();
      if (h === "firma") return urlFirma;
      if (CAMPOS.indexOf(h) >= 0) return Math.max(0, parseInt(b[h], 10) || 0);
      return String(b[h] == null ? "" : b[h]).slice(0, 500);
    });
    // Si ya existe el reporte de ese viernes y CEDIS, se reemplaza
    const datos = sh.getDataRange().getDisplayValues();
    let n = -1;
    for (let i = 1; i < datos.length; i++) if (datos[i][0] === b.viernes && datos[i][1] === b.cedis) { n = i + 1; break; }
    if (n > 0) sh.getRange(n, 1, 1, fila.length).setValues([fila]);
    else sh.appendRow(fila);
  } finally { lock.releaseLock(); }
  return json({ ok: true });
}

/* ------------------------- Datos ------------------------- */
function hoja() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.getRange(1, 1, 1, ENCABEZADOS.length).setValues([ENCABEZADOS]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("@");   // fecha como texto yyyy-mm-dd
  } else if (sh.getLastColumn() < ENCABEZADOS.length) {
    // La hoja se creó con una versión anterior: agrega los encabezados nuevos (ej. "firma")
    sh.getRange(1, 1, 1, ENCABEZADOS.length).setValues([ENCABEZADOS]).setFontWeight("bold");
  }
  return sh;
}

function leer() {
  const v = hoja().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const o = {};
    ENCABEZADOS.forEach((h, j) => {
      let x = v[i][j];
      if (h === "viernes" && x instanceof Date) x = Utilities.formatDate(x, Session.getScriptTimeZone(), "yyyy-MM-dd");
      if (h === "fecha_envio" && x instanceof Date) x = x.toISOString();
      o[h] = x;
    });
    out.push(o);
  }
  return out;
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ------------------------- Menú y reporte ------------------------- */
// También pide el permiso de Drive (para las firmas) la primera vez que se ejecuta
function inicializar() { hoja(); hojaTokens(); hojaClaves(); DriveApp.getFoldersByName(CARPETA_FIRMAS); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Inventario Piso")
    .addItem("Generar reporte de un viernes", "menuReporte")
    .addItem("Enviar recordatorio ahora a pendientes", "recordatorioAutomatico")
    .addItem("Programar recordatorios automáticos", "programarRecordatorios")
    .addItem("Inicializar hojas", "inicializar")
    .addToUi();
}

function menuReporte() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt("Reporte", "Fecha del viernes (aaaa-mm-dd):", ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  generarReporte(r.getResponseText().trim());
}

/** Arma la hoja "Reporte" con el mismo orden de columnas que el Excel de Inventario de Pisos. */
function generarReporte(viernes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const regs = leer().filter(r => r.viernes === viernes);
  let sh = ss.getSheetByName("Reporte"); if (sh) sh.clear(); else sh = ss.insertSheet("Reporte");

  const titulos = { NUE: "NUEVOS", REP: "REPARADOS", ENR: "EN REPARACIÓN", CHA: "CHATARRA" };
  const fila1 = ["REPORTE DE ENFRIADORES EN PISO AL " + viernes + " · ZONA 2 Q. ROO"];
  const fila2 = ["", ""], fila3 = ["Territorio", "Cedis"];
  SECC.forEach(s => { fila2.push(titulos[s], "", "", "", "", "", ""); fila3.push("1", "2", "3", "MM", "Modelo Especiales", "Total", ""); });
  sh.getRange(1, 1).setValue(fila1[0]).setFontWeight("bold").setFontSize(12);
  sh.getRange(3, 1, 1, fila2.length).setValues([fila2]).setFontWeight("bold");
  sh.getRange(4, 1, 1, fila3.length).setValues([fila3]).setFontWeight("bold").setBackground("#e8f0f8");

  CEDIS.forEach((c, i) => {
    const r = regs.find(x => x.cedis === c) || {};
    const fila = [i === 0 ? "Q. ROO" : "", c];
    SECC.forEach(s => { TIPOS.forEach(t => fila.push(r.cedis ? Number(r[s + "_" + t]) || 0 : "")); fila.push(""); fila.push(""); });
    sh.getRange(5 + i, 1, 1, fila.length).setValues([fila]);
    SECC.forEach((s, k) => {             // fórmula de total por recuadro
      const col = 3 + k * 7;
      sh.getRange(5 + i, col + 5).setFormulaR1C1("=SUM(RC[-5]:RC[-1])").setFontWeight("bold");
    });
  });
  const ft = 5 + CEDIS.length;
  sh.getRange(ft, 1).setValue("Total ZONA 2").setFontWeight("bold");
  for (let col = 3; col < 3 + SECC.length * 7; col++) {
    if ((col - 3) % 7 === 6) continue;
    sh.getRange(ft, col).setFormulaR1C1("=SUM(R5C:R" + (ft - 1) + "C)").setFontWeight("bold");
  }
  const faltan = CEDIS.filter(c => !regs.some(r => r.cedis === c));
  sh.getRange(ft + 2, 1).setValue(faltan.length ? "Pendientes: " + faltan.join(", ") : "Todos los CEDIS enviaron.");
  sh.autoResizeColumns(1, 2);
  ss.setActiveSheet(sh);
}

/* ------------------------- Firmas ------------------------- */
// Guarda la firma como PNG en la carpeta CARPETA_FIRMAS de tu Drive (privada) y regresa su enlace.
function guardarFirma(b) {
  const it = DriveApp.getFoldersByName(CARPETA_FIRMAS);
  const carpeta = it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_FIRMAS);
  const datos = Utilities.base64Decode(b.firma.split(",")[1]);
  const nombre = `${b.viernes}_${b.cedis}_${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HHmmss")}.png`;
  return carpeta.createFile(Utilities.newBlob(datos, "image/png", nombre)).getUrl();
}

/* ------------------------- Claves por CEDIS ------------------------- */
// La hoja "Claves" se crea con una clave aleatoria de 6 dígitos por CEDIS.
// Para cambiar una clave, edítala directo en la hoja; no hace falta volver a implementar.
function hojaClaves() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Claves");
  if (!sh) {
    sh = ss.insertSheet("Claves");
    sh.getRange("B:B").setNumberFormat("@");   // texto, para no perder ceros a la izquierda
    sh.appendRow(["cedis", "clave"]);
    sh.setFrozenRows(1);
    CEDIS.forEach(c => sh.appendRow([c, String(Math.floor(100000 + Math.random() * 900000))]));
  }
  return sh;
}
function claveValida(cedis, clave) {
  if (!clave) return false;
  const v = hojaClaves().getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === cedis) return v[i][1] !== "" && v[i][1].trim() === String(clave).trim();
  return false;
}

/* ------------------------- Teléfonos registrados para notificaciones ------------------------- */
function guardarToken(b) {
  if (!b.token || CEDIS.indexOf(b.cedis) < 0) return json({ ok: false, error: "Datos inválidos" });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = hojaTokens(), v = sh.getDataRange().getValues();
    const fila = [b.token, b.cedis, String(b.nombre || "").slice(0, 100), new Date()];
    for (let i = 1; i < v.length; i++) if (v[i][0] === b.token) { sh.getRange(i + 1, 1, 1, 4).setValues([fila]); return json({ ok: true }); }
    sh.appendRow(fila);
  } finally { lock.releaseLock(); }
  return json({ ok: true });
}
function hojaTokens() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Telefonos");
  if (!sh) { sh = ss.insertSheet("Telefonos"); sh.appendRow(["token", "cedis", "nombre", "actualizado"]); sh.setFrozenRows(1); }
  return sh;
}

/* ------------------------- Recordatorios ------------------------- */
function viernesReciente() {
  const tz = Session.getScriptTimeZone(), d = new Date();
  const dia = Number(Utilities.formatDate(d, tz, "u")) % 7;   // 0 dom … 5 vie … 6 sáb
  d.setDate(d.getDate() - ((dia - 5 + 7) % 7));
  return Utilities.formatDate(d, tz, "yyyy-MM-dd");
}

/** La ejecutan los activadores automáticos (ver programarRecordatorios). */
function recordatorioAutomatico() { enviarRecordatorios(viernesReciente()); }

/** Avisa SOLO a los CEDIS que no han enviado el reporte de ese viernes, por todos los canales configurados. */
function enviarRecordatorios(viernes) {
  viernes = viernes || viernesReciente();
  const enviados = leer().filter(r => r.viernes === viernes).map(r => r.cedis);
  const pendientes = CEDIS.filter(c => enviados.indexOf(c) < 0);
  if (!pendientes.length) return { pendientes, avisos: 0 };

  const nombre = c => c.charAt(0) + c.slice(1).toLowerCase();
  const fecha = viernes.split("-").reverse().join("/");
  let avisos = 0;
  const tokens = hojaTokens().getDataRange().getValues().slice(1);

  pendientes.forEach(c => {
    const texto = "Falta capturar el inventario de piso de " + nombre(c) + " del viernes " + fecha + ". Ábrelo y envíalo, por favor.";
    // 1) Notificación de la app
    tokens.filter(t => t[1] === c).forEach(t => { if (enviarPush(t[0], "Inventario de piso pendiente", texto)) avisos++; });
    // 2) Correo
    if (CORREOS[c]) { MailApp.sendEmail(CORREOS[c], "Recordatorio: inventario de piso " + fecha, texto + (APP_URL ? "\n\n" + APP_URL : "")); avisos++; }
    // 3) WhatsApp (CallMeBot)
    const w = WHATSAPP[c];
    if (w && w.tel && w.apikey && enviarWhatsApp(w, "⚠ " + texto + (APP_URL ? "\n" + APP_URL : ""))) avisos++;
  });

  const resumen = "Inventario de piso " + fecha + " — faltan: " + pendientes.map(nombre).join(", ");
  if (CORREO_ADMIN) MailApp.sendEmail(CORREO_ADMIN, "Pendientes inventario de piso " + fecha, resumen);
  if (WHATSAPP_ADMIN.tel && WHATSAPP_ADMIN.apikey) enviarWhatsApp(WHATSAPP_ADMIN, resumen);
  bitacora(viernes, pendientes, avisos);
  return { pendientes, avisos };
}

function bitacora(viernes, pendientes, avisos) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Recordatorios");
  if (!sh) { sh = ss.insertSheet("Recordatorios"); sh.appendRow(["fecha", "viernes", "pendientes", "avisos enviados"]); sh.setFrozenRows(1); }
  sh.appendRow([new Date(), viernes, pendientes.join(", "), avisos]);
}

/** Crea los activadores: viernes 1 p.m. y 5 p.m., y sábado 9 a.m. Ejecútala una sola vez. Cambia las horas si quieres. */
function programarRecordatorios() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "recordatorioAutomatico").forEach(t => ScriptApp.deleteTrigger(t));
  [[ScriptApp.WeekDay.FRIDAY, 13], [ScriptApp.WeekDay.FRIDAY, 17], [ScriptApp.WeekDay.SATURDAY, 9]].forEach(([dia, hora]) =>
    ScriptApp.newTrigger("recordatorioAutomatico").timeBased().onWeekDay(dia).atHour(hora).create());
}

/* ---- WhatsApp vía CallMeBot ---- */
function enviarWhatsApp(w, texto) {
  try {
    const url = "https://api.callmebot.com/whatsapp.php?phone=" + encodeURIComponent(w.tel) + "&apikey=" + encodeURIComponent(w.apikey) + "&text=" + encodeURIComponent(texto);
    const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    return r.getResponseCode() === 200;
  } catch (e) { return false; }
}

/* ---- Notificaciones push vía Firebase Cloud Messaging (HTTP v1) ---- */
function cuentaFCM() {
  const t = PropertiesService.getScriptProperties().getProperty("FCM_CUENTA");
  return t ? JSON.parse(t) : null;
}
function accesoFCM(sa) {
  const cache = CacheService.getScriptCache(), guardado = cache.get("fcm_token");
  if (guardado) return guardado;
  const b64 = o => Utilities.base64EncodeWebSafe(typeof o === "string" ? o : JSON.stringify(o)).replace(/=+$/, "");
  const ahora = Math.floor(Date.now() / 1000);
  const entrada = b64({ alg: "RS256", typ: "JWT" }) + "." + b64({
    iss: sa.client_email, scope: "https://www.googleapis.com/auth/firebase.messaging",
    aud: "https://oauth2.googleapis.com/token", iat: ahora, exp: ahora + 3600
  });
  const firma = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(entrada, sa.private_key)).replace(/=+$/, "");
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/token", {
    method: "post", payload: { grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer", assertion: entrada + "." + firma }
  });
  const tok = JSON.parse(r.getContentText()).access_token;
  cache.put("fcm_token", tok, 3300);
  return tok;
}
function enviarPush(token, titulo, cuerpo) {
  const sa = cuentaFCM(); if (!sa) return false;
  const r = UrlFetchApp.fetch("https://fcm.googleapis.com/v1/projects/" + sa.project_id + "/messages:send", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + accesoFCM(sa) },
    payload: JSON.stringify({ message: { token: token, webpush: { headers: { Urgency: "high", TTL: "86400" }, data: { title: titulo, body: cuerpo } } } })
  });
  if (r.getResponseCode() === 404) borrarToken(token);   // teléfono que ya no existe
  return r.getResponseCode() === 200;
}
function borrarToken(token) {
  const sh = hojaTokens(), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === token) sh.deleteRow(i + 1);
}

/** Prueba manual: manda un recordatorio a todos los teléfonos registrados. */
function probarNotificacion() {
  hojaTokens().getDataRange().getValues().slice(1).forEach(t => Logger.log(t[1] + ": " + enviarPush(t[0], "Prueba", "Las notificaciones funcionan ✔")));
}

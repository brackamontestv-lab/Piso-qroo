/**
 * Inventario de Piso · Q. Roo — Backend en Google Apps Script
 * Guarda cada reporte en la hoja "Historial" (una fila por CEDIS por viernes)
 * y arma la hoja "Reporte" con el formato del archivo Inventario_Pisos_Viernes.
 */

const TOKEN = "piso-qroo-adrian-2026";          // igual que CONFIG.TOKEN en index.html
const HOJA = "Historial";
const CEDIS = ["CANCUN", "CARRILLO PUERTO", "CHETUMAL", "COZUMEL", "PLAYA DEL CARMEN", "TIZIMIN", "VALLADOLID"];
const NOMBRE_CEDIS = { "CANCUN": "Cancún", "CARRILLO PUERTO": "Carrillo Puerto", "CHETUMAL": "Chetumal", "COZUMEL": "Cozumel",
                       "PLAYA DEL CARMEN": "Playa del Carmen", "TIZIMIN": "Tizimín", "VALLADOLID": "Valladolid" };
const SECC = ["NUE", "REP", "ENR", "CHA"];
const TIPOS = ["1P", "2P", "3P", "MM", "ME"];
const CAMPOS = SECC.flatMap(s => TIPOS.map(t => s + "_" + t));
const ENCABEZADOS = ["viernes", "cedis", "nombre", "fecha_envio", ...CAMPOS, "observaciones", "firma"];
const CARPETA_FIRMAS = "Firmas Inventario Piso";   // carpeta en tu Drive donde se guardan las firmas

// El PIN de administrador y los datos de Telegram NO van en el código (es público en GitHub):
// van en Apps Script → Configuración del proyecto → Propiedades del script:
//   ADMIN_PIN       → PIN para entrar a la vista Admin de la app
//   TELEGRAM_TOKEN  → token de tu bot de Telegram
//   TELEGRAM_CHAT   → chat o grupo donde te llega el aviso de quién falta
const prop = k => PropertiesService.getScriptProperties().getProperty(k) || "";
const APP_URL = "https://brackamontestv-lab.github.io/Piso-qroo/";   // va en los recordatorios

/* ---- Recordatorios: llena solo los canales que vayas a usar ---- */
// 1) Notificación de la app: pega en Propiedades del script la clave FCM_CUENTA (ver LEEME).
// 2) Correo
const CORREOS = { "CANCUN": "", "CARRILLO PUERTO": "", "CHETUMAL": "", "COZUMEL": "", "PLAYA DEL CARMEN": "", "TIZIMIN": "", "VALLADOLID": "" };
const CORREO_ADMIN = "";   // te llega el resumen de quién falta
// 3) WhatsApp automático vía CallMeBot (cada encargado activa su apikey una vez). Teléfono con lada: "+529981234567"
const WHATSAPP = {
  "CANCUN":           { tel: "", apikey: "" },
  "CARRILLO PUERTO":  { tel: "", apikey: "" },
  "CHETUMAL":         { tel: "", apikey: "" },
  "COZUMEL":          { tel: "", apikey: "" },
  "PLAYA DEL CARMEN": { tel: "", apikey: "" },
  "TIZIMIN":          { tel: "", apikey: "" },
  "VALLADOLID":       { tel: "", apikey: "" }
};
const WHATSAPP_ADMIN = { tel: "", apikey: "" };   // opcional: resumen a tu WhatsApp

/* ---- Reporte semanal por correo (para tu Outlook del trabajo) ---- */
const CORREO_REPORTE = "50462743@gepp.com";   // varios: separados por coma
const HORA_REPORTE = 19;     // hora del viernes en que sale el correo (19 = 7 p.m.)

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
  if (p.accion === "salud") return json({ ok: true, ...salud() });
  return json({ ok: true, mensaje: "API activa" });
}

/** Chequeo para el monitor semanal: activadores, configuración y cuota de correo (sin datos sensibles). */
function salud() {
  const trig = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bit = ss.getSheetByName("Recordatorios");
  const ultimo = bit && bit.getLastRow() > 1 ? bit.getRange(bit.getLastRow(), 1).getValue() : null;
  return {
    version: 2,
    zona: Session.getScriptTimeZone(),
    activadores: { reporteCorreo: trig.filter(t => t === "enviarReporteCorreo").length, recordatorios: trig.filter(t => t === "recordatorioAutomatico").length },
    config: { pin: !!prop("ADMIN_PIN"), telegram: !!(prop("TELEGRAM_TOKEN") && prop("TELEGRAM_CHAT")), correo: !!CORREO_REPORTE },
    hojas: ["Historial", "Claves", "Encargados", "Supervisores"].filter(n => !ss.getSheetByName(n)),
    encargadosSinTel: Object.entries(encargados()).filter(([, e]) => e.tel.length !== 10).map(([c]) => c),
    cuotaCorreo: MailApp.getRemainingDailyQuota(),
    ultimoRecordatorio: ultimo instanceof Date ? ultimo.toISOString() : null
  };
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: "Datos inválidos" }); }
  if (b.token !== TOKEN) return json({ ok: false, error: "Clave inválida" });
  if (b.accion === "token") return guardarToken(b);
  if (b.accion === "admin" || b.accion === "recordar") {
    // Entra Adrián con su PIN, o un supervisor con su propia clave (para ver quién falta)
    if (!esSupervisor(b.pin) && !pinValido(b.pin)) return json({ ok: false, error: "PIN incorrecto" });
    if (b.accion === "admin") return json({ ok: true, encargados: encargados() });
    return json({ ok: true, ...enviarRecordatorios(b.viernes) });
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(b.viernes) || CEDIS.indexOf(b.cedis) < 0) return json({ ok: false, error: "CEDIS o fecha inválidos" });
  if (!claveValida(b.cedis, b.clave)) {
    const sup = supervisorValido(b.cedis, b.clave);
    if (!sup) return json({ ok: false, error: "Clave del CEDIS incorrecta", clave: false });
    b.nombre = sup + " (supervisora, en lugar del CEDIS)";   // queda registrado quién capturó
  }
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
    SpreadsheetApp.flush();
    // El registro anual nunca debe impedir que se guarde el reporte
    try { actualizarRegistroAnual(b.viernes); } catch (err) { console.error("Registro anual: " + err); }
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
function inicializar() { hoja(); hojaTokens(); hojaClaves(); hojaEncargados(); hojaSupervisores(); DriveApp.getFoldersByName(CARPETA_FIRMAS); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Inventario Piso")
    .addItem("Generar reporte de un viernes", "menuReporte")
    .addItem("Enviar recordatorio ahora a pendientes", "recordatorioAutomatico")
    .addItem("Programar recordatorios automáticos", "programarRecordatorios")
    .addItem("Probar aviso por Telegram", "probarTelegram")
    .addItem("Armar mensajes de bienvenida para encargados", "mensajesBienvenida")
    .addItem("Reconstruir registro anual y tendencia", "menuReconstruir")
    .addItem("Enviar reporte por correo ahora", "enviarReporteCorreo")
    .addItem("Programar reporte por correo cada viernes", "programarReporteCorreo")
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

/* ------------------------- Registro anual (formato REPORTE · ZONA 2) ------------------------- */
// Una hoja por año ("Piso 2026") que crece hacia abajo: un bloque por viernes con el formato de la
// plantilla "Inventario Pisos Viernes", más la hoja "Tendencia 2026" con tabla y gráfica.
// En reparación y Chatarra siguen la plantilla (1, 2, 3, MM); su Modelo Especiales queda en Historial.
const ALTO_BLOQUE = CEDIS.length + 8;   // título, 4 de encabezado, CEDIS, total y 2 de separación
const MESES_TXT = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"];
// Columnas de la plantilla: [estado, primera columna, tipos]
const BLOQUES = [["NUE", 4, ["1P", "2P", "3P", "MM", "ME"]], ["REP", 10, ["1P", "2P", "3P", "MM", "ME"]],
                 ["ENR", 17, ["1P", "2P", "3P", "MM"]], ["CHA", 23, ["1P", "2P", "3P", "MM"]]];
const COL_INFO = 29;      // AC: capturó · enviado · firma

function fechaLarga(viernes) { const [y, m, d] = viernes.split("-").map(Number); return d + " DE " + MESES_TXT[m - 1] + " " + y; }
function total(r, s, tipos) { return tipos.reduce((a, t) => a + (Number(r[s + "_" + t]) || 0), 0); }

/** Escribe o actualiza el bloque de ese viernes y la tendencia de su año. */
function actualizarRegistroAnual(viernes) {
  const anio = viernes.slice(0, 4), regs = leer();
  const sh = hojaAnual(anio);
  const marcas = sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(f => f[0]) : [];
  const existe = marcas.indexOf(viernes);
  const anteriores = marcas.filter(m => /^\d{4}-\d{2}-\d{2}$/.test(m));
  if (existe >= 0) escribirBloque(sh, existe + 1, viernes, regs);
  else if (anteriores.every(m => m < viernes)) escribirBloque(sh, anteriores.length * ALTO_BLOQUE + 1, viernes, regs);
  else reconstruirAnio(anio, regs);   // llegó un viernes atrasado: se reordena todo el año
  actualizarTendencia(anio, regs);
}

function hojaAnual(anio) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), nombre = "Piso " + anio;
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.hideColumns(1);                                  // columna A: marca interna con la fecha del viernes
    sh.setColumnWidth(2, 90); sh.setColumnWidth(3, 140);
    for (let c = 4; c <= 27; c++) sh.setColumnWidth(c, 52);
    [8, 14].forEach(c => sh.setColumnWidth(c, 70));     // "Modelo Especiales"
    [16, 22, 28].forEach(c => sh.setColumnWidth(c, 14)); // separadores P, V, AB
    sh.setColumnWidth(COL_INFO, 150); sh.setColumnWidth(COL_INFO + 1, 120); sh.setColumnWidth(COL_INFO + 2, 70);
  }
  return sh;
}

function escribirBloque(sh, f, viernes, regs) {
  const deViernes = regs.filter(r => r.viernes === viernes);
  sh.getRange(f, 1, ALTO_BLOQUE, COL_INFO + 2).clear().breakApart();
  const azul = "#0b4f8a", claro = "#e8f0f8";

  sh.getRange(f, 1).setValue(viernes);
  sh.getRange(f, 2).setValue("REPORTE DE ENFRIADORES EN PISO AL " + fechaLarga(viernes)).setFontWeight("bold").setFontSize(12);
  sh.getRange(f + 1, 4, 1, 12).merge().setValue("ENFRIADORES DISPONIBLES AL " + fechaLarga(viernes));
  sh.getRange(f + 1, 17, 1, 5).merge().setValue("PISO NO DISPONIBLE");
  sh.getRange(f + 1, 23, 1, 5).merge().setValue("PISO NO DISPONIBLE");
  const titulos = { NUE: "NUEVOS", REP: "REPARADOS", ENR: "(EN REPARACIÓN)", CHA: "(CHATARRA)" };
  BLOQUES.forEach(([s, c, tipos]) => {
    sh.getRange(f + 2, c, 1, tipos.length + 1).merge().setValue(titulos[s]);
    sh.getRange(f + 3, c, 1, tipos.length + 1).merge().setValue("Numero de Puertas");
    sh.getRange(f + 4, c, 1, tipos.length + 1).setValues([tipos.map(t => ({ "1P": 1, "2P": 2, "3P": 3, MM: "MM", ME: "Mod. Esp." })[t]).concat("Total")]);
  });
  sh.getRange(f + 3, 2).setValue("Territorio");
  sh.getRange(f + 4, 3).setValue("Cedis");
  sh.getRange(f + 4, COL_INFO, 1, 3).setValues([["Capturó", "Enviado", "Firma"]]);
  sh.getRange(f + 1, 4, 4, 24).setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
  sh.getRange(f + 4, 2, 1, 30).setBackground(claro).setFontWeight("bold");
  sh.getRange(f + 1, 4, 2, 24).setBackground(azul).setFontColor("#fff");

  CEDIS.forEach((c, i) => {
    const fila = f + 5 + i, r = deViernes.find(x => x.cedis === c);
    sh.getRange(fila, 2, 1, 2).setValues([[i === 0 ? "ZONA 2" : i === 1 ? "Q. ROO" : "", c]]);
    BLOQUES.forEach(([s, col, tipos]) => {
      if (r) sh.getRange(fila, col, 1, tipos.length).setValues([tipos.map(t => Number(r[s + "_" + t]) || 0)]);
      sh.getRange(fila, col + tipos.length).setFormulaR1C1("=SUM(RC[-" + tipos.length + "]:RC[-1])").setFontWeight("bold");
    });
    if (r) {
      const env = r.fecha_envio ? Utilities.formatDate(new Date(r.fecha_envio), Session.getScriptTimeZone(), "dd/MM HH:mm") : "";
      sh.getRange(fila, COL_INFO, 1, 3).setValues([[r.nombre || "", env, r.firma ? '=HYPERLINK("' + r.firma + '","Ver firma")' : ""]]);
    } else {
      sh.getRange(fila, COL_INFO).setValue("PENDIENTE").setFontColor("#c0392b").setFontWeight("bold");
    }
  });
  const ft = f + 5 + CEDIS.length;
  sh.getRange(ft, 2, 1, 2).setValues([["Total ZONA 2", "Cedis"]]);
  BLOQUES.forEach(([s, col, tipos]) => {
    for (let k = 0; k <= tipos.length; k++) sh.getRange(ft, col + k).setFormulaR1C1("=SUM(R[-" + CEDIS.length + "]C:R[-1]C)");
  });
  sh.getRange(ft, 2, 1, 26).setFontWeight("bold").setBackground(claro);
  sh.getRange(f + 5, 4, CEDIS.length + 1, 24).setNumberFormat('0;-0;"-"').setHorizontalAlignment("center");
  sh.getRange(f + 3, 2, CEDIS.length + 3, 26).setBorder(true, true, true, true, true, true, "#9aa5b1", SpreadsheetApp.BorderStyle.SOLID);
  [16, 22].forEach(c => sh.getRange(f + 1, c, CEDIS.length + 5, 1).setBorder(false, false, false, false, false, false).setBackground(null));
}

function reconstruirAnio(anio, regs) {
  regs = regs || leer();
  const sh = hojaAnual(anio);
  if (sh.getMaxRows() > 1) sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clear().breakApart();
  const viernes = [...new Set(regs.filter(r => String(r.viernes).slice(0, 4) === anio).map(r => r.viernes))].sort();
  viernes.forEach((v, i) => escribirBloque(sh, i * ALTO_BLOQUE + 1, v, regs));
}

/** Una fila por viernes con los totales de la plantilla y la diferencia contra el viernes anterior, más la gráfica. */
function actualizarTendencia(anio, regs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), nombre = "Tendencia " + anio;
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  const viernes = [...new Set(regs.filter(r => String(r.viernes).slice(0, 4) === anio).map(r => r.viernes))].sort();
  const enc = ["Viernes", "Nuevos", "Reparados", "Disponible", "En reparación", "Chatarra", "No disponible", "Total piso", "vs viernes anterior", "CEDIS reportados"];
  const filas = viernes.map(v => {
    const rs = regs.filter(r => r.viernes === v);
    const t = BLOQUES.map(([s, , tipos]) => rs.reduce((a, r) => a + total(r, s, tipos), 0));
    const [nue, rep, enr, cha] = t;
    return [v, nue, rep, nue + rep, enr, cha, enr + cha, nue + rep + enr + cha, null, rs.length + " / " + CEDIS.length];
  });
  filas.forEach((f, i) => { f[8] = i ? f[7] - filas[i - 1][7] : ""; });

  sh.clear();
  sh.getRange(1, 1).setValue("TENDENCIA DE ENFRIADORES EN PISO · ZONA 2 Q. ROO · " + anio).setFontWeight("bold").setFontSize(12);
  sh.getRange(3, 1, 1, enc.length).setValues([enc]).setFontWeight("bold").setBackground("#0b4f8a").setFontColor("#fff").setWrap(true).setHorizontalAlignment("center");
  if (filas.length) {
    sh.getRange(4, 1, filas.length, enc.length).setValues(filas).setHorizontalAlignment("center");
    sh.getRange(4, 9, filas.length, 1).setNumberFormat('+0 "▲";-0 "▼";0');
  }
  sh.setFrozenRows(3); sh.setColumnWidth(1, 95);

  // Gráfica de líneas: Nuevos, Reparados, En reparación, Chatarra y Total por viernes
  sh.getCharts().forEach(c => sh.removeChart(c));
  if (filas.length) {
    const n = filas.length + 1;
    sh.insertChart(sh.newChart().setChartType(Charts.ChartType.LINE)
      .addRange(sh.getRange(3, 1, n, 3)).addRange(sh.getRange(3, 5, n, 2)).addRange(sh.getRange(3, 8, n, 1))
      .setMergeStrategy(Charts.ChartMergeStrategy.MERGE_COLUMNS).setNumHeaders(1)
      .setOption("title", "Enfriadores en piso por viernes · " + anio)
      .setOption("legend", { position: "bottom" }).setOption("pointSize", 5)
      .setPosition(4, enc.length + 2, 0, 0).setOption("width", 720).setOption("height", 360).build());
  }
}

function menuReconstruir() {
  const regs = leer();
  // Incluye los años que ya tienen hoja aunque se hayan borrado sus registros, para limpiarlos
  const conHoja = SpreadsheetApp.getActive().getSheets().map(s => (s.getName().match(/^Piso (\d{4})$/) || [])[1]).filter(Boolean);
  const anios = [...new Set(regs.map(r => String(r.viernes).slice(0, 4)).concat(conHoja))];
  anios.forEach(a => { reconstruirAnio(a, regs); actualizarTendencia(a, regs); });
  SpreadsheetApp.getActive().toast("Registro anual y tendencia actualizados: " + anios.join(", "));
}

/* ------------------------- Reporte semanal por correo ------------------------- */
// Manda a CORREO_REPORTE la tabla del viernes (lista para copiar y pegar en Excel desde Outlook)
// y un Excel adjunto solo con las hojas "Piso AAAA" y "Tendencia AAAA" (sin Claves ni Historial).
function enviarReporteCorreo() {
  if (!CORREO_REPORTE) throw new Error("Falta poner tu correo en CORREO_REPORTE (al inicio del código).");
  const viernes = viernesReciente(), anio = viernes.slice(0, 4), regs = leer();
  const deViernes = regs.filter(r => r.viernes === viernes);
  actualizarRegistroAnual(viernes);   // asegura que el bloque y la tendencia estén al día

  const td = (v, x) => `<td style="border:1px solid #9aa5b1;padding:3px 6px;text-align:center;${x || ""}">${v}</td>`;
  const num = n => n ? n : "-";
  const azul = "background:#0b4f8a;color:#fff;font-weight:bold;", claro = "background:#e8f0f8;font-weight:bold;";
  let h = `<p>Buenas tardes, comparto el reporte de enfriadores en piso al ${fechaLarga(viernes).toLowerCase()}.</p>`;
  h += `<table style="border-collapse:collapse;font-family:Arial;font-size:12px"><tr>${td("Territorio", claro)}${td("Cedis", claro)}`;
  const titulos = { NUE: "NUEVOS", REP: "REPARADOS", ENR: "EN REPARACIÓN", CHA: "CHATARRA" };
  BLOQUES.forEach(([s, , tipos]) => { h += `<td colspan="${tipos.length + 1}" style="border:1px solid #9aa5b1;text-align:center;${azul}">${titulos[s]}</td>`; });
  h += `</tr><tr>${td("", claro)}${td("", claro)}`;
  BLOQUES.forEach(([, , tipos]) => { tipos.forEach(t => { h += td(({ "1P": 1, "2P": 2, "3P": 3, MM: "MM", ME: "Mod. Esp." })[t], claro); }); h += td("Total", claro); });
  h += `</tr>`;
  const sum = {};
  CEDIS.forEach((c, i) => {
    const r = deViernes.find(x => x.cedis === c);
    h += `<tr>${td(i === 0 ? "ZONA 2" : i === 1 ? "Q. ROO" : "")}${td(c, "text-align:left;")}`;
    BLOQUES.forEach(([s, , tipos]) => {
      let t = 0;
      tipos.forEach(x => { const v = r ? Number(r[s + "_" + x]) || 0 : 0; t += v; sum[s + x] = (sum[s + x] || 0) + v; h += td(r ? num(v) : ""); });
      h += td(r ? num(t) : "", "font-weight:bold;");
    });
    h += `</tr>`;
  });
  h += `<tr>${td("Total ZONA 2", claro)}${td("", claro)}`;
  BLOQUES.forEach(([s, , tipos]) => { let t = 0; tipos.forEach(x => { t += sum[s + x]; h += td(num(sum[s + x]), claro); }); h += td(num(t), claro); });
  h += `</tr></table>`;
  const faltan = CEDIS.filter(c => !deViernes.some(r => r.cedis === c));
  h += faltan.length ? `<p style="color:#c0392b"><b>Pendientes de reportar:</b> ${faltan.join(", ")}</p>` : `<p>Todos los CEDIS enviaron su reporte.</p>`;
  h += `<p style="color:#6b7280;font-size:11px">Para pegar en Excel: selecciona la tabla, Ctrl+C y pégala en tu reporte. El Excel adjunto trae el registro del año y la tendencia.</p>`;

  MailApp.sendEmail({
    to: CORREO_REPORTE,
    subject: "Reporte de enfriadores en piso al " + fechaLarga(viernes) + (faltan.length ? " (faltan " + faltan.length + ")" : ""),
    htmlBody: h,
    attachments: [excelDelAnio(anio, viernes)]
  });
  try { SpreadsheetApp.getActive().toast("Reporte enviado a " + CORREO_REPORTE); } catch (e) {}
}

/** Copia temporal con solo las hojas del año, exportada a .xlsx; la copia se manda a la papelera. */
function excelDelAnio(anio, viernes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tmp = SpreadsheetApp.create("Piso ZONA 2 " + viernes);
  ["Piso " + anio, "Tendencia " + anio].forEach(n => { const s = ss.getSheetByName(n); if (s) s.copyTo(tmp).setName(n); });
  tmp.deleteSheet(tmp.getSheets()[0]);
  SpreadsheetApp.flush();
  const url = "https://docs.google.com/spreadsheets/d/" + tmp.getId() + "/export?format=xlsx";
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } })
    .getBlob().setName("Inventario Piso ZONA 2 " + viernes + ".xlsx");
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
  return blob;
}

/** Crea el envío automático de cada viernes a la HORA_REPORTE. Ejecútala una sola vez. */
function programarReporteCorreo() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "enviarReporteCorreo").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("enviarReporteCorreo").timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(HORA_REPORTE).create();
  try { SpreadsheetApp.getActive().toast("Listo: cada viernes a las " + HORA_REPORTE + ":00 se envía el reporte a " + CORREO_REPORTE); } catch (e) {}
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
  }
  // Da de alta con clave nueva cualquier CEDIS que todavía no esté en la hoja (ej. al agregar CEDIS)
  const ya = sh.getDataRange().getDisplayValues().map(f => f[0]);
  CEDIS.filter(c => ya.indexOf(c) < 0).forEach(c => sh.appendRow([c, String(Math.floor(100000 + Math.random() * 900000))]));
  return sh;
}
function claveValida(cedis, clave) {
  if (!clave) return false;
  const v = hojaClaves().getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === cedis) return v[i][1] !== "" && v[i][1].trim() === String(clave).trim();
  return false;
}

/* ------------------------- Supervisores ------------------------- */
// Un supervisor tiene UNA clave propia que sirve para capturar en lugar de los CEDIS que tenga permitidos
// (para emergencias). La hoja "Supervisores" se edita a mano: nombre, clave y CEDIS separados por coma.
const SUPERVISORES_INICIALES = [
  ["Xochitl", ["CARRILLO PUERTO", "CHETUMAL", "COZUMEL", "TIZIMIN", "VALLADOLID"]]   // sin Cancún ni Playa del Carmen
];
function hojaSupervisores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Supervisores");
  if (!sh) {
    sh = ss.insertSheet("Supervisores");
    sh.getRange("B:B").setNumberFormat("@");
    sh.appendRow(["nombre", "clave", "CEDIS permitidos (separados por coma)"]);
    sh.getRange(1, 1, 1, 3).setFontWeight("bold");
    sh.setFrozenRows(1); sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 90); sh.setColumnWidth(3, 420);
  }
  if (sh.getRange(1, 4).getDisplayValue() === "") {   // columna de teléfono (agregada después)
    sh.getRange("D:D").setNumberFormat("@");
    sh.getRange(1, 4).setValue("telefono (10 dígitos)").setFontWeight("bold"); sh.setColumnWidth(4, 170);
  }
  const ya = sh.getDataRange().getDisplayValues().map(f => f[0]);
  const usadas = hojaClaves().getDataRange().getDisplayValues().map(f => f[1]).concat(sh.getDataRange().getDisplayValues().map(f => f[1]));
  SUPERVISORES_INICIALES.filter(([n]) => ya.indexOf(n) < 0).forEach(([n, cs]) => {
    let clave; do { clave = String(Math.floor(100000 + Math.random() * 900000)); } while (usadas.indexOf(clave) >= 0);
    sh.appendRow([n, clave, cs.join(", ")]); usadas.push(clave);
  });
  return sh;
}
function esSupervisor(clave) {
  if (!clave) return false;
  return hojaSupervisores().getDataRange().getDisplayValues().slice(1).some(f => f[1].trim() !== "" && f[1].trim() === String(clave).trim());
}
/** Si la clave es de un supervisor con permiso para ese CEDIS, regresa su nombre; si no, "". */
function supervisorValido(cedis, clave) {
  if (!clave) return "";
  const v = hojaSupervisores().getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) {
    const permitidos = String(v[i][2]).split(",").map(s => s.trim().toUpperCase());
    if (v[i][1].trim() !== "" && v[i][1].trim() === String(clave).trim() && permitidos.indexOf(cedis) >= 0) return v[i][0];
  }
  return "";
}

/* ------------------------- Admin y encargados ------------------------- */
// Tras 10 intentos fallidos se bloquea la entrada Admin por 1 hora (evita que adivinen el PIN).
function pinValido(pin) {
  const cache = CacheService.getScriptCache(), fallos = Number(cache.get("pin_fallos") || 0);
  if (fallos >= 10) return false;
  const p = prop("ADMIN_PIN");
  const ok = p !== "" && String(pin || "").trim() === p.trim();
  if (!ok) cache.put("pin_fallos", String(fallos + 1), 3600);
  return ok;
}

// Hoja "Encargados": nombre y teléfono (10 dígitos) de cada CEDIS. Solo la ve la vista Admin con PIN.
function hojaEncargados() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Encargados");
  if (!sh) {
    sh = ss.insertSheet("Encargados");
    sh.getRange("C:C").setNumberFormat("@");   // teléfono como texto
    sh.appendRow(["cedis", "nombre", "telefono (10 dígitos)"]);
    sh.getRange(1, 1, 1, 3).setFontWeight("bold");
    sh.setFrozenRows(1); sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 200); sh.setColumnWidth(3, 170);
  }
  const ya = sh.getDataRange().getDisplayValues().map(f => f[0]);
  CEDIS.filter(c => ya.indexOf(c) < 0).forEach(c => sh.appendRow([c, "", ""]));
  return sh;
}
function encargados() {
  const out = {};
  hojaEncargados().getDataRange().getDisplayValues().slice(1).forEach(f => {
    if (CEDIS.indexOf(f[0]) >= 0) out[f[0]] = { nombre: String(f[1]).trim(), tel: String(f[2]).replace(/\D/g, "").slice(-10) };
  });
  return out;
}

/** Arma en la hoja "Encargados" el mensaje de bienvenida de cada CEDIS (con su nombre y su clave)
 *  y un link que abre WhatsApp al número del encargado con el mensaje ya escrito. */
function mensajesBienvenida() {
  const sh = hojaEncargados(), enc = encargados(), claves = {};
  hojaClaves().getDataRange().getDisplayValues().slice(1).forEach(f => claves[f[0]] = f[1]);
  const nombreCedis = c => NOMBRE_CEDIS[c] || c;
  sh.getRange(1, 4, 1, 2).setValues([["mensaje de bienvenida", "enviar"]]).setFontWeight("bold");
  const filas = sh.getDataRange().getDisplayValues();
  let listos = 0;
  for (let i = 1; i < filas.length; i++) {
    const c = filas[i][0]; if (CEDIS.indexOf(c) < 0) continue;
    const e = enc[c], clave = claves[c] || "";
    const msg =
      "Buenos días" + (e.nombre ? " " + e.nombre : "") + ", a partir de esta semana el inventario de piso del CEDIS " + nombreCedis(c) +
      " se captura en la nueva aplicación de Inventario de Piso Q. Roo.\n\n" +
      "*Link de la aplicación:*\n" + APP_URL + "\n\n" +
      "*Tu clave del CEDIS " + nombreCedis(c) + ":* " + clave + "\n" +
      "(Es personal, no la compartas. El teléfono la recuerda después del primer envío.)\n\n" +
      "*Cómo instalarla en tu teléfono:*\n" +
      "• Android: abre el link en Chrome → menú ⋮ → \"Instalar aplicación\" o \"Agregar a pantalla de inicio\".\n" +
      "• iPhone: abre el link en Safari → botón Compartir → \"Agregar a pantalla de inicio\".\n\n" +
      "*Cómo capturar:*\n" +
      "1. Selecciona " + nombreCedis(c) + ", escribe tu nombre y la clave.\n" +
      "2. Captura las cantidades de Nuevos, Reparados, En reparación y Chatarra por número de puertas.\n" +
      "3. Firma en el recuadro y presiona \"Revisar y enviar\".\n\n" +
      "*Fecha límite:* puedes capturar cualquier día de la semana; el *viernes es el último día*. Si te falta, te llegará un recordatorio. " +
      "Si necesitas corregir, vuelve a enviarlo y se reemplaza.\n\n" +
      "Cualquier duda quedo atento. Saludos.";
    sh.getRange(i + 1, 4).setValue(msg).setWrap(false);
    if (e.tel.length === 10 && clave) {
      // Directo a WhatsApp Web (en algunas redes api.whatsapp.com, el puente de wa.me, está bloqueado)
      sh.getRange(i + 1, 5).setFormula('=HYPERLINK("https://web.whatsapp.com/send?phone=52' + e.tel + '&text=' + encodeURIComponent(msg) + '","Enviar a ' + nombreCedis(c) + '")');
      listos++;
    } else {
      sh.getRange(i + 1, 5).setValue(!clave ? "Falta la clave" : "Falta el teléfono").setFontColor("#c0392b");
    }
  }
  sh.setColumnWidth(4, 260); sh.setColumnWidth(5, 170);
  const sup = mensajesSupervisores(nombreCedis);
  SpreadsheetApp.getActive().setActiveSheet(sh);
  try { SpreadsheetApp.getActive().toast(listos + " de " + CEDIS.length + " encargados y " + sup + " supervisor(es) listos. Toca \"Enviar a…\" (Encargados col. E, Supervisores col. F)."); } catch (err) {}
}

/** Mensaje de bienvenida de cada supervisor en la hoja "Supervisores" (col. E mensaje, col. F link). */
function mensajesSupervisores(nombreCedis) {
  const sh = hojaSupervisores(), filas = sh.getDataRange().getDisplayValues();
  sh.getRange(1, 5, 1, 2).setValues([["mensaje de bienvenida", "enviar"]]).setFontWeight("bold");
  let listos = 0;
  for (let i = 1; i < filas.length; i++) {
    const [nombre, clave, cedisTxt, telTxt] = filas[i];
    if (!nombre) continue;
    const permitidos = String(cedisTxt).split(",").map(s => s.trim().toUpperCase()).filter(c => CEDIS.indexOf(c) >= 0);
    const no = CEDIS.filter(c => permitidos.indexOf(c) < 0);
    const lista = arr => arr.map(nombreCedis).join(", ").replace(/, ([^,]*)$/, " y $1");
    const msg =
      "Buenos días " + nombre + ", te comparto el acceso a la nueva aplicación de Inventario de Piso Q. Roo. Te di de alta como *supervisora*.\n\n" +
      "*Link de la aplicación:*\n" + APP_URL + "\n\n" +
      "*Tu clave de supervisora:* " + clave + "\n(Es personal, no la compartas.)\n\n" +
      "*Cómo instalarla en tu teléfono:*\n" +
      "• Android: abre el link en Chrome → menú ⋮ → \"Instalar aplicación\" o \"Agregar a pantalla de inicio\".\n" +
      "• iPhone: abre el link en Safari → botón Compartir → \"Agregar a pantalla de inicio\".\n\n" +
      "*1. Ver quién ya envió su reporte*\n" +
      "• Toca el botón *Admin* (arriba a la derecha).\n" +
      "• Escribe tu clave y toca *Entrar*.\n" +
      "• En \"¿Quién ya envió?\" aparece cada CEDIS como *Enviado* o *Pendiente*, y abajo la tabla con las cantidades de la semana.\n" +
      "• Si alguno está pendiente, toca *Recordar* junto a su CEDIS: se abre WhatsApp con el mensaje listo para el encargado.\n\n" +
      "*2. Capturar en lugar de un CEDIS (solo en emergencia)*\n" +
      "Puedes capturar por " + lista(permitidos) + "." + (no.length ? " " + lista(no) + " no." : "") + "\n" +
      "• Toca *Capturar* (arriba a la derecha) y selecciona el CEDIS.\n" +
      "• En el campo de clave escribe *tu clave de supervisora*.\n" +
      "• Captura las cantidades de Nuevos, Reparados, En reparación y Chatarra por número de puertas.\n" +
      "• Si te equivocas, el botón *🗑 Limpiar captura* deja todo en cero.\n" +
      "• Firma en el recuadro y toca *Revisar y enviar*.\n" +
      "El reporte queda registrado a tu nombre como supervisora. Si el encargado lo envía después, el suyo reemplaza al tuyo.\n\n" +
      "*Fecha límite:* los CEDIS pueden capturar cualquier día de la semana; el *viernes es el último día*.\n\n" +
      "Cualquier duda quedo atento. Saludos.";
    sh.getRange(i + 1, 5).setValue(msg).setWrap(false);
    const tel = String(telTxt || "").replace(/\D/g, "").slice(-10);
    if (tel.length === 10 && clave) {
      sh.getRange(i + 1, 6).setFormula('=HYPERLINK("https://web.whatsapp.com/send?phone=52' + tel + '&text=' + encodeURIComponent(msg) + '","Enviar a ' + nombre + '")').setFontColor(null);
      listos++;
    } else {
      sh.getRange(i + 1, 6).setValue(!clave ? "Falta la clave" : "Falta el teléfono").setFontColor("#c0392b");
    }
  }
  sh.setColumnWidth(5, 260); sh.setColumnWidth(6, 150);
  return listos;
}

/* ---- Aviso a Adrián por Telegram ---- */
function avisoTelegram(texto) {
  const token = prop("TELEGRAM_TOKEN"), chat = prop("TELEGRAM_CHAT");
  if (!token || !chat) return false;
  try {
    const r = UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ chat_id: chat, text: texto, disable_web_page_preview: true })
    });
    return r.getResponseCode() === 200;
  } catch (e) { return false; }
}

/** Prueba manual: manda un mensaje a tu Telegram para confirmar que quedó bien configurado. */
function probarTelegram() {
  const ok = avisoTelegram("✅ Inventario de Piso: el aviso por Telegram quedó configurado.");
  if (!ok) throw new Error("No se pudo enviar. Revisa TELEGRAM_TOKEN y TELEGRAM_CHAT en Propiedades del script.");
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

// Viernes de corte de la semana en curso: de domingo a viernes es el viernes de esta semana;
// el sábado sigue siendo el de ayer (capturas atrasadas). Igual que viernesCorte() en index.html.
function viernesCorte() {
  const tz = Session.getScriptTimeZone(), d = new Date();
  const dia = Number(Utilities.formatDate(d, tz, "u")) % 7;   // 0 dom … 5 vie … 6 sáb
  d.setDate(d.getDate() + (dia === 6 ? -1 : 5 - dia));
  return Utilities.formatDate(d, tz, "yyyy-MM-dd");
}

/** La ejecutan los activadores automáticos (ver programarRecordatorios). */
function recordatorioAutomatico() { enviarRecordatorios(viernesCorte()); }

/** Avisa SOLO a los CEDIS que no han enviado el reporte de ese viernes, por todos los canales configurados. */
function enviarRecordatorios(viernes) {
  viernes = viernes || viernesCorte();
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
  const enviadosTxt = enviados.length + " de " + CEDIS.length + " CEDIS ya enviaron. Fecha límite: viernes " + fecha + ".";
  if (avisoTelegram("🔔 " + resumen + "\n" + enviadosTxt + "\n\nRecuérdales desde la app (Admin → Recordar):\n" + APP_URL)) avisos++;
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

// Horarios del aviso de quién falta (el reporte por correo sale el viernes a HORA_REPORTE).
// Para cambiarlos: edita esta lista, guarda y vuelve a correr "Programar recordatorios automáticos".
const HORARIOS_AVISO = [["THURSDAY", 12], ["FRIDAY", 13], ["FRIDAY", 17]];

/** Crea los activadores según HORARIOS_AVISO. Ejecútala una sola vez (o al cambiar los horarios). */
function programarRecordatorios() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "recordatorioAutomatico").forEach(t => ScriptApp.deleteTrigger(t));
  HORARIOS_AVISO.forEach(([dia, hora]) => ScriptApp.newTrigger("recordatorioAutomatico").timeBased().onWeekDay(ScriptApp.WeekDay[dia]).atHour(hora).create());
  const dias = { MONDAY: "lunes", TUESDAY: "martes", WEDNESDAY: "miércoles", THURSDAY: "jueves", FRIDAY: "viernes", SATURDAY: "sábado", SUNDAY: "domingo" };
  try { SpreadsheetApp.getActive().toast("Listo, avisos: " + HORARIOS_AVISO.map(([d, h]) => dias[d] + " " + h + ":00").join(", ")); } catch (e) {}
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

/* =====================================================================
   PANEL DE EVENTOS · Código para Google Sheets (Apps Script)
   ---------------------------------------------------------------------
   Este código recibe las respuestas de la invitación (confirmaciones,
   mensajes y fotos) y las guarda en esta hoja de Google. El panel lo
   usa para leer todo y guardar tu organización (invitados, pendientes,
   mesas, asistencia y agradecimientos) y el contenido de la
   invitación (textos, fotos de Recuerdos, video, programa...).

   ÚNICO CAMBIO QUE DEBES HACER: escribe tu propia clave entre comillas.
   Es la contraseña que pondrás en el panel. No la compartas con
   invitados, solo con quien te ayude a organizar.
   ===================================================================== */
const CLAVE = "CAMBIA-ESTA-CLAVE";


/* ---------- No necesitas cambiar nada debajo de esta línea ---------- */

const HOJAS = {
  Respuestas: ["Fecha", "Evento", "Invitado (id)", "Nombre", "¿Asiste?", "Personas", "Alergias o necesidades", "Teléfono", "Mensaje"],
  Mensajes:   ["Fecha", "Evento", "Nombre", "Mensaje"],
  Fotos:      ["Fecha", "Evento", "Nombre", "Archivo (id)", "Enlace", "Comentario"]
};
const CARPETA = "Panel de eventos (no borrar)";

function doGet(e)  { return responder(manejar((e && e.parameter) || {})); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = (e && e.parameter) || {}; }
  return responder(manejar(p));
}
function responder(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function manejar(p) {
  try {
    const accion = String(p.accion || "");
    const evento = texto(p.evento || "principal", 60);
    // Acciones públicas (las usa la invitación)
    if (accion === "hola")    return { ok: true, app: "panel-eventos", version: 1 };
    if (accion === "rsvp")    return guardarRsvp(evento, p);
    if (accion === "mensaje") return guardarMensaje(evento, p);
    if (accion === "foto")    return guardarFoto(evento, p);
    if (accion === "invitacion") {           // contenido editable de la invitación
      const d = (leerEstado().datos || {})[evento] || {};
      return { ok: true, inv: d.inv || null };
    }
    // Acciones del panel (piden la clave)
    if (CLAVE === "CAMBIA-ESTA-CLAVE") return { ok: false, error: "clave-sin-cambiar" };
    if (String(p.clave || "") !== CLAVE) return { ok: false, error: "clave" };
    if (accion === "datos")   return leerTodo();
    if (accion === "guardar") return guardarEstado(p.estado, p.base);
    if (accion === "borrar")  return borrarFila(p.hoja, p.fila, p.marca);
    if (accion === "subir")   return subirArchivo(p);
    return { ok: false, error: "accion" };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

/* ---------- Ayudantes ---------- */
function texto(v, max) {
  let s = String(v == null ? "" : v).trim().slice(0, max || 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // evita fórmulas en la hoja
  return s;
}
function libro() { return SpreadsheetApp.getActiveSpreadsheet(); }
function hoja(nombre) {
  let h = libro().getSheetByName(nombre);
  if (!h) {
    h = libro().insertSheet(nombre);
    h.appendRow(HOJAS[nombre]);
    h.setFrozenRows(1);
    h.getRange(1, 1, 1, HOJAS[nombre].length).setFontWeight("bold").setBackground("#f3e7d4");
  }
  return h;
}
function carpeta() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("carpeta");
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const c = DriveApp.createFolder(CARPETA);
  props.setProperty("carpeta", c.getId());
  return c;
}
function subcarpeta(nombre) {
  const c = carpeta(), it = c.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : c.createFolder(nombre);
}
function filas(nombre) {
  const h = hoja(nombre), datos = h.getDataRange().getValues(), cab = HOJAS[nombre], out = [];
  for (let i = 1; i < datos.length; i++) {
    const r = datos[i], o = { fila: i + 1 };
    if (!r.join("")) continue;
    cab.forEach((c, j) => o[j] = r[j] instanceof Date ? r[j].toISOString() : String(r[j]).replace(/^'/, ""));
    out.push(o);
  }
  return out;
}
function normal(s) {
  return String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-z0-9]+/g, " ").trim();
}

/* ---------- Respuestas de la invitación ---------- */
function guardarRsvp(evento, p) {
  const nombre = texto(p.nombre, 120);
  if (!nombre) return { ok: false, error: "nombre" };
  const asiste = p.asiste === "no" ? "No" : "Sí";
  const personas = asiste === "Sí" ? Math.max(1, Math.min(30, parseInt(p.personas, 10) || 1)) : 0;
  const fila = [new Date(), evento, texto(p.gid, 40), nombre, asiste, personas,
                texto(p.alergias, 300), texto(p.telefono, 30), texto(p.mensaje, 2000)];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const h = hoja("Respuestas"), datos = h.getDataRange().getValues();
    for (let i = datos.length - 1; i >= 1; i--) {   // si ya respondió, se actualiza su respuesta
      const mismo = String(datos[i][1]) === evento &&
        (fila[2] ? String(datos[i][2]) === fila[2] : normal(datos[i][3]) === normal(nombre));
      if (mismo) { h.getRange(i + 1, 1, 1, fila.length).setValues([fila]); return { ok: true, actualizada: true }; }
    }
    h.appendRow(fila);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function guardarMensaje(evento, p) {
  const msg = texto(p.mensaje, 2000);
  if (!msg) return { ok: false, error: "mensaje" };
  hoja("Mensajes").appendRow([new Date(), evento, texto(p.nombre, 120), msg]);
  return { ok: true };
}
function guardarFoto(evento, p) {
  const datos = String(p.datos || "");
  if (!datos || datos.length > 12000000) return { ok: false, error: "foto" };
  const tipo = /^image\/(jpeg|png|webp|gif)$/.test(p.tipo) ? p.tipo : "image/jpeg";
  const nombre = texto(p.nombre, 80) || "Invitado";
  const blob = Utilities.newBlob(Utilities.base64Decode(datos), tipo,
    evento + " - " + nombre.replace(/[^\w áéíóúñÁÉÍÓÚÑ.-]/g, "") + " - " + Date.now() + ".jpg");
  const archivo = subcarpeta("Fotos de invitados").createFile(blob);
  try { archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  hoja("Fotos").appendRow([new Date(), evento, nombre, archivo.getId(), archivo.getUrl(), texto(p.comentario, 300)]);
  return { ok: true };
}

/* ---------- Panel ---------- */
function archivoEstado() {
  const c = carpeta(), it = c.getFilesByName("panel-datos.json");
  return it.hasNext() ? it.next() : c.createFile("panel-datos.json", JSON.stringify({ version: 0, eventos: [], datos: {} }), "application/json");
}
function leerEstado() {
  try { return JSON.parse(archivoEstado().getBlob().getDataAsString()); } catch (e) { return { version: 0, eventos: [], datos: {} }; }
}
function leerTodo() {
  const estado = leerEstado();
  return {
    ok: true, estado: estado,
    respuestas: filas("Respuestas"), mensajes: filas("Mensajes"), fotos: filas("Fotos"),
    carpetaFotos: subcarpeta("Fotos de invitados").getUrl(), hojaUrl: libro().getUrl()
  };
}
function guardarEstado(estado, base) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const f = archivoEstado();
    let actual = {};
    try { actual = JSON.parse(f.getBlob().getDataAsString()); } catch (e) {}
    if ((actual.version || 0) !== (parseInt(base, 10) || 0)) return { ok: false, error: "conflicto", estado: actual };
    const nuevo = typeof estado === "string" ? JSON.parse(estado) : estado;
    nuevo.version = (actual.version || 0) + 1;
    f.setContent(JSON.stringify(nuevo));
    return { ok: true, version: nuevo.version };
  } finally { lock.releaseLock(); }
}
/* Fotos y videos que el organizador agrega a la invitación desde el panel */
function subirArchivo(p) {
  const datos = String(p.datos || "");
  if (!datos || datos.length > 36000000) return { ok: false, error: "grande" };
  const tipo = /^(image|video|audio)\/[\w.+-]+$/.test(p.tipo) ? p.tipo : "application/octet-stream";
  const nombre = String(p.nombre || "archivo").replace(/[^\w áéíóúñÁÉÍÓÚÑ.()-]/g, "").slice(0, 80) || "archivo";
  const blob = Utilities.newBlob(Utilities.base64Decode(datos), tipo, Date.now() + " - " + nombre);
  const f = subcarpeta("Archivos de la invitación").createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return { ok: true, id: f.getId(), url: f.getUrl() };
}
function borrarFila(nombreHoja, fila, marca) {
  if (!HOJAS[nombreHoja]) return { ok: false, error: "hoja" };
  const h = hoja(nombreHoja), n = parseInt(fila, 10);
  if (!(n > 1) || n > h.getLastRow()) return { ok: false, error: "fila" };
  const r = h.getRange(n, 1, 1, HOJAS[nombreHoja].length).getValues()[0];
  const f = r[0] instanceof Date ? r[0].toISOString() : String(r[0]);
  if (marca && f !== marca) return { ok: false, error: "cambio" }; // la fila cambió, no se borra
  h.deleteRow(n);
  return { ok: true };
}

/* Ejecuta esta función una vez (botón ▶ Ejecutar) para dar permisos y crear las hojas. */
function prepararTodo() {
  Object.keys(HOJAS).forEach(hoja);
  subcarpeta("Fotos de invitados");
  subcarpeta("Archivos de la invitación");
  archivoEstado();
  Logger.log("Listo. Ahora ve a Implementar > Nueva implementación.");
}

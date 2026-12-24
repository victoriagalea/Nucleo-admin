/**
 * Núcleo Admin · conexión entre la app y esta hoja.
 * Va pegado en Extensiones > Apps Script de la hoja "Núcleo Admin · datos" (un solo archivo, Código.gs).
 * La app solo puede leer o guardar si envía la clave secreta que crea este script.
 */

var APP_URL = 'https://victoriagalea.github.io/Nucleo-admin/';

var TABLAS = {
  ingresos: 'Ingresos',
  egresos: 'Egresos',
  alumnas: 'Alumnas',
  clases: 'Clases',
  pagosRecurrentes: 'Pagos recurrentes'
};
var HOJA_AJUSTES = 'Ajustes';
var CON_MES = { ingresos: true, egresos: true };

/* ── Menú dentro de la hoja ─────────────────────────────── */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Núcleo Admin')
    .addItem('Conectar mi celular', 'mostrarConexion')
    .addItem('Cambiar la clave (desconecta los celulares)', 'nuevaClave')
    .addToUi();
}

function obtenerClave_() {
  var props = PropertiesService.getScriptProperties();
  var k = props.getProperty('CLAVE');
  if (!k) {
    k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('CLAVE', k);
  }
  return k;
}

function nuevaClave() {
  PropertiesService.getScriptProperties().deleteProperty('CLAVE');
  obtenerClave_();
  SpreadsheetApp.getUi().alert('Listo. La clave cambió: vuelve a usar "Conectar mi celular".');
}

function mostrarConexion() {
  var url = ScriptApp.getService().getUrl() || '';
  var html;
  if (!url) {
    html = '<div style="font-family:Arial;color:#9B4A5E;background:#f6dede;padding:12px;border-radius:8px">' +
      'Primero publica el script: botón <b>Implementar</b> &gt; <b>Nueva implementación</b> &gt; tipo <b>Aplicación web</b>, ' +
      '"Ejecutar como: yo" y "Quién tiene acceso: cualquier persona". Luego vuelve a abrir este menú.</div>';
  } else {
    var datos = Utilities.base64Encode(JSON.stringify({ u: url, k: obtenerClave_() }), Utilities.Charset.UTF_8);
    var enlace = APP_URL + '#conectar=' + encodeURIComponent(datos);
    var js = JSON.stringify(enlace).replace(/</g, '\\u003c');
    html = '<div style="font-family:Arial;color:#555;background:#FAF6ED;padding:6px 10px">' +
      '<h3 style="color:#B77B54;margin:6px 0">Escanea con la cámara de tu celular</h3>' +
      '<div id="qr" style="display:flex;justify-content:center;background:#fff;padding:12px;border-radius:10px;margin:12px 0"></div>' +
      '<a id="abrir" target="_blank" style="display:block;text-align:center;background:#C89B6D;color:#fff;border-radius:8px;padding:11px;text-decoration:none;margin:8px 0">Abrir en este dispositivo</a>' +
      '<button id="copiar" style="display:block;width:100%;background:#C89B6D;color:#fff;border:0;border-radius:8px;padding:11px;font-size:15px;margin:8px 0;cursor:pointer">Copiar el enlace</button>' +
      '<small style="color:#8a8a8a">Este enlace lleva tu clave privada. No lo compartas con nadie.</small></div>' +
      '<script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>' +
      '<script>var enlace=' + js + ';document.getElementById("abrir").href=enlace;' +
      'new QRCode(document.getElementById("qr"),{text:enlace,width:260,height:260,correctLevel:QRCode.CorrectLevel.L});' +
      'document.getElementById("copiar").onclick=function(){var t=document.createElement("textarea");t.value=enlace;document.body.appendChild(t);t.select();document.execCommand("copy");t.remove();this.textContent="Copiado ✓";};</script>';
  }
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(420).setHeight(560), 'Conectar Núcleo Admin');
}

/* ── Servicio web ───────────────────────────────────────── */
function doGet() {
  return ContentService.createTextOutput('Núcleo Admin está activo.');
}

function doPost(e) {
  var res;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!body.clave || body.clave !== PropertiesService.getScriptProperties().getProperty('CLAVE')) {
      res = { ok: false, error: 'clave' };
    } else if (body.accion === 'leer') {
      res = { ok: true, data: leerTodo_() };
    } else if (body.accion === 'guardar') {
      var lock = LockService.getScriptLock();
      lock.waitLock(25000);
      try {
        aplicarCambios_(body);
        SpreadsheetApp.flush();
        res = { ok: true, data: leerTodo_() };
      } finally {
        lock.releaseLock();
      }
    } else {
      res = { ok: false, error: 'accion' };
    }
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* ── Lectura ────────────────────────────────────────────── */
function hoja_(nombre) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function aTexto_(v, tz) {
  if (v instanceof Date) {
    var h = Utilities.formatDate(v, tz, 'HH:mm:ss');
    return h === '00:00:00' ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm:ss");
  }
  return v;
}

function leerTabla_(clave) {
  var sh = hoja_(TABLAS[clave]);
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  var datos = sh.getDataRange().getValues();
  if (datos.length < 1) return [];
  var cab = datos[0].map(String);
  var colId = cab.indexOf('id');
  var filas = [];
  var nuevosIds = [];
  for (var r = 1; r < datos.length; r++) {
    var fila = datos[r];
    var vacia = fila.every(function (c) { return c === '' || c === null; });
    if (vacia) continue;
    var o = {};
    for (var c = 0; c < cab.length; c++) {
      var k = cab[c];
      if (!k) continue;
      var v = aTexto_(fila[c], tz);
      if (v === '' || v === null) continue;
      if (/_json$/.test(k)) {
        k = k.slice(0, -5);
        try { v = JSON.parse(v); } catch (x) { continue; }
      }
      o[k] = v;
    }
    if (o.monto !== undefined && typeof o.monto === 'string') {
      var n = Number(String(o.monto).replace(/[^\d\-]/g, ''));
      if (!isNaN(n)) o.monto = n;
    }
    if (!o.id && colId >= 0) {
      o.id = Utilities.getUuid();
      nuevosIds.push([r + 1, o.id]);
    }
    if (CON_MES[clave] && o.fecha) {
      o.fecha = String(o.fecha).slice(0, 10);
      o.mes = o.fecha.slice(0, 7);
      if (clave === 'ingresos' && !o.mes_periodo) o.mes_periodo = o.mes;
    }
    filas.push(o);
  }
  nuevosIds.forEach(function (p) { sh.getRange(p[0], colId + 1).setValue(p[1]); });
  return filas;
}

function leerAjustes_() {
  var sh = hoja_(HOJA_AJUSTES);
  var datos = sh.getDataRange().getValues();
  var out = {};
  for (var r = 1; r < datos.length; r++) {
    var k = String(datos[r][0] || '');
    if (!k) continue;
    try { out[k] = JSON.parse(datos[r][1]); } catch (x) { /* valor dañado: se ignora */ }
  }
  return out;
}

function leerTodo_() {
  var data = {};
  Object.keys(TABLAS).forEach(function (k) { if (k !== 'pagosRecurrentes') data[k] = leerTabla_(k); });
  var aj = leerAjustes_();
  var meta = aj.pagosRecurrentes_meta || {};
  delete aj.pagosRecurrentes_meta;
  Object.keys(aj).forEach(function (k) { data[k] = aj[k]; });
  meta.items = leerTabla_('pagosRecurrentes');
  data.pagosRecurrentes = meta;
  return data;
}

/* ── Escritura ──────────────────────────────────────────── */
function celda_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v === '' ? '' : "'" + v;
  return v;
}

function aplicarTabla_(clave, upsert, borrar) {
  var sh = hoja_(TABLAS[clave]);
  var datos = sh.getDataRange().getValues();
  var cab = (datos[0] || []).map(String);
  while (cab.length && cab[cab.length - 1] === '') cab.pop();
  if (!cab.length) { cab = ['id']; datos = [cab]; sh.getRange(1, 1, 1, 1).setValues([cab]); }
  var colId = cab.indexOf('id');
  var filaDe = {};
  for (var r = 1; r < datos.length; r++) { var id = String(datos[r][colId] || ''); if (id) filaDe[id] = r + 1; }

  // columnas nuevas
  var cambioCab = false;
  (upsert || []).forEach(function (o) {
    Object.keys(o).forEach(function (k) {
      if (k === 'mes') return;
      var v = o[k];
      var col = (v !== null && typeof v === 'object') ? k + '_json' : k;
      if (cab.indexOf(col) < 0 && cab.indexOf(k) < 0 && cab.indexOf(k + '_json') < 0) { cab.push(col); cambioCab = true; }
    });
  });
  if (cambioCab) sh.getRange(1, 1, 1, cab.length).setValues([cab]);

  var nuevas = [];
  (upsert || []).forEach(function (o) {
    var linea = cab.map(function (col) {
      var k = /_json$/.test(col) ? col.slice(0, -5) : col;
      var v = o[k];
      if (/_json$/.test(col)) return (v === undefined || v === null) ? '' : JSON.stringify(v);
      if (v !== null && typeof v === 'object') return JSON.stringify(v);
      return celda_(v);
    });
    var f = filaDe[String(o.id)];
    if (f) sh.getRange(f, 1, 1, cab.length).setValues([linea]);
    else nuevas.push(linea);
  });
  if (nuevas.length) sh.getRange(sh.getLastRow() + 1, 1, nuevas.length, cab.length).setValues(nuevas);

  var filasBorrar = (borrar || []).map(function (id) { return filaDe[String(id)]; }).filter(Boolean);
  filasBorrar.sort(function (a, b) { return b - a; }).forEach(function (f) { sh.deleteRow(f); });
}

function aplicarAjustes_(ajustes) {
  var sh = hoja_(HOJA_AJUSTES);
  var datos = sh.getDataRange().getValues();
  if (!datos.length || datos[0][0] !== 'clave') { sh.getRange(1, 1, 1, 2).setValues([['clave', 'valor_json']]); datos = [['clave', 'valor_json']]; }
  var filaDe = {};
  for (var r = 1; r < datos.length; r++) filaDe[String(datos[r][0])] = r + 1;
  Object.keys(ajustes).forEach(function (k) {
    var val = JSON.stringify(ajustes[k]);
    var f = filaDe[k];
    if (f) sh.getRange(f, 2).setValue(val);
    else { sh.appendRow([k, val]); filaDe[k] = sh.getLastRow(); }
  });
}

function aplicarCambios_(body) {
  (body.ops || []).forEach(function (op) {
    if (!TABLAS[op.tabla]) return;
    aplicarTabla_(op.tabla, op.upsert || [], op.borrar || []);
  });
  if (body.ajustes && typeof body.ajustes === 'object') aplicarAjustes_(body.ajustes);
}

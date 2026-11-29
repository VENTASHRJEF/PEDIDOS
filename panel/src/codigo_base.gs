/**
 * Panel de pedidos (Google Apps Script)
 * Pega TODO este archivo en Extensiones > Apps Script de tu hoja de Google.
 * - doPost: recibe cada pedido de la página pública y lo guarda como una fila.
 * - doGet: muestra tu panel privado (pedidos y clientes) o busca un cliente por RUC.
 * (Archivo generado: el panel se edita en panel/src/panel.html)
 */
var HOJA = 'Pedidos';
var COLUMNAS = ['Recibido', 'Pedido', 'Tipo', 'Nombre', 'Negocio', 'Teléfono', 'Ciudad', 'Dirección', 'Entrega', 'Productos', 'Notas', 'Estado',
  'Código cliente', 'RUC / Cédula', 'Razón social', 'Dirección factura', 'Correo factura'];
var ESTADOS = ['pendiente', 'proceso', 'atendido'];
var HOJA_CLIENTES = 'Clientes';
// Columnas de Clientes: A Código, B RUC, C Razón social, D Dir. factura, E Correo, F Teléfono, G Ciudad, H Creado, I Último pedido, J Crédito, K Dir. entrega
var COL_CLIENTES = ['Código cliente', 'RUC / Cédula', 'Razón social', 'Dirección factura', 'Correo factura', 'Teléfono', 'Ciudad', 'Creado', 'Último pedido', 'Crédito autorizado', 'Dirección entrega'];
var OPC_CREDITO = ['No', '8 días', '15 días', '30 días'];

function hoja_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(COLUMNAS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUMNAS.length).setFontWeight('bold');
  } else if (sh.getLastColumn() < COLUMNAS.length) {
    sh.getRange(1, 1, 1, COLUMNAS.length).setValues([COLUMNAS]).setFontWeight('bold');
  }
  return sh;
}

function hojaClientes_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_CLIENTES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_CLIENTES);
    sh.appendRow(COL_CLIENTES);
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
  }
  if (sh.getLastColumn() < COL_CLIENTES.length || String(sh.getRange(1, COL_CLIENTES.length).getValue()) !== COL_CLIENTES[COL_CLIENTES.length - 1]) {
    sh.getRange(1, 1, 1, COL_CLIENTES.length).setValues([COL_CLIENTES]).setFontWeight('bold');
    sh.getRange(2, 10, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(OPC_CREDITO, true).setAllowInvalid(false).build());
  }
  return sh;
}

/** Solo la dueña de la hoja puede ver el panel. */
function esDuena_() {
  var activo = Session.getActiveUser().getEmail();
  return !!activo && activo === Session.getEffectiveUser().getEmail();
}
function exigirDuena_() { if (!esDuena_()) throw new Error('Acceso restringido'); }

function txt_(v, max) { return String(v == null ? '' : v).trim().slice(0, max || 500); }
function soloNumeros_(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }

/** Días de crédito autorizados (0 = sin crédito). */
function diasCredito_(valor) {
  var m = String(valor || '').match(/\d+/);
  return m ? +m[0] : 0;
}

/** Lee todos los clientes y pone código a los que no tienen (por ejemplo, los pegados de un archivo). */
function leerClientes_() {
  var sh = hojaClientes_();
  var n = sh.getLastRow();
  if (n < 2) return { sh: sh, filas: [] };
  var filas = sh.getRange(2, 1, n - 1, COL_CLIENTES.length).getValues();
  var max = 0;
  filas.forEach(function (r) { var m = String(r[0]).match(/(\d+)$/); if (m) max = Math.max(max, +m[1]); });
  filas.forEach(function (r, i) {
    if (!String(r[0]).trim() && soloNumeros_(r[1])) {
      max++;
      r[0] = 'CLI-' + ('0000' + max).slice(-4);
      sh.getRange(i + 2, 1).setValue(r[0]);
    }
  });
  return { sh: sh, filas: filas };
}

function buscarFila_(datos, ruc) {
  for (var i = 0; i < datos.filas.length; i++) if (soloNumeros_(datos.filas[i][1]) === ruc) return i;
  return -1;
}

function siguienteCodigo_(datos) {
  var max = 0;
  datos.filas.forEach(function (r) { var m = String(r[0]).match(/(\d+)$/); if (m) max = Math.max(max, +m[1]); });
  return 'CLI-' + ('0000' + (max + 1)).slice(-4);
}

/**
 * Crea o actualiza un cliente. c = {ruc, razon, dirFactura, correo, telefono, ciudad, dirEntrega, credito?}
 * Los campos vacíos no borran lo que ya estaba guardado. Devuelve la fila guardada.
 */
function guardarCliente_(c, esPedido) {
  var ruc = soloNumeros_(c.ruc);
  if (ruc.length !== 10 && ruc.length !== 13) throw new Error('El RUC debe tener 13 números o la cédula 10.');
  var datos = leerClientes_();
  var sh = datos.sh;
  var i = buscarFila_(datos, ruc);
  var nuevos = { 2: txt_(c.razon, 200), 3: txt_(c.dirFactura, 250), 4: txt_(c.correo, 120), 5: txt_(c.telefono, 60), 6: txt_(c.ciudad, 80), 10: txt_(c.dirEntrega, 250) };
  if (c.credito != null && OPC_CREDITO.indexOf(c.credito) >= 0) nuevos[9] = c.credito;
  var fila;
  if (i >= 0) {
    fila = datos.filas[i];
    Object.keys(nuevos).forEach(function (k) { if (nuevos[k]) fila[k] = nuevos[k]; });
    if (esPedido) fila[8] = new Date();
    sh.getRange(i + 2, 1, 1, COL_CLIENTES.length).setValues([fila]);
  } else {
    fila = [siguienteCodigo_(datos), ruc, nuevos[2], nuevos[3], nuevos[4], nuevos[5], nuevos[6], new Date(), esPedido ? new Date() : '', nuevos[9] || 'No', nuevos[10]];
    sh.getRange(sh.getLastRow() + 1, 2).setNumberFormat('@');
    sh.appendRow(fila);
  }
  return fila;
}

/** Recibe un pedido de la página pública. */
function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!d['Pedido'] || !d['Productos']) throw new Error('Pedido incompleto');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    var cliente = '';
    try {
      var ruc = soloNumeros_(d['RUC / Cédula']);
      var credito = 0;
      if (ruc) {
        var fila = guardarCliente_({ ruc: ruc, razon: d['Razón social'], dirFactura: d['Dirección factura'], correo: d['Correo factura'],
          telefono: d['Teléfono'], ciudad: d['Ciudad'], dirEntrega: d['Dirección'] }, true);
        cliente = String(fila[0]);
        credito = diasCredito_(fila[9]);
        // Completa el pedido con los datos guardados del cliente
        d['Razón social'] = fila[2]; d['Dirección factura'] = fila[3]; d['Correo factura'] = fila[4];
        d['Negocio'] = d['Negocio'] || fila[2]; d['Teléfono'] = d['Teléfono'] || fila[5];
        d['Ciudad'] = d['Ciudad'] || fila[6]; d['Dirección'] = d['Dirección'] || fila[10];
      }
      var pago = String(d['Forma de pago'] || '');
      var pide = /cr[eé]dito/i.test(pago) ? diasCredito_(pago) : 0;
      if (pide && !/pendiente/i.test(pago) && pide > credito) {
        d['Notas'] = String(d['Notas'] || '').replace(pago, pago + ' (PENDIENTE DE CONFIRMAR)');
      }
      var sh = hoja_();
      sh.getRange(sh.getLastRow() + 1, 14).setNumberFormat('@');
      sh.appendRow([
        new Date(), txt_(d['Pedido'], 20), txt_(d['Tipo'], 20), txt_(d['Nombre'], 120), txt_(d['Negocio'], 200),
        txt_(d['Teléfono'], 60), txt_(d['Ciudad'], 80), txt_(d['Dirección'], 250), txt_(d['Fecha de entrega'], 20),
        txt_(d['Productos'], 5000), txt_(d['Notas'], 1000), 'pendiente',
        cliente, ruc, txt_(d['Razón social'], 200), txt_(d['Dirección factura'], 250), txt_(d['Correo factura'], 120)
      ]);
    } finally { lock.releaseLock(); }
    return ContentService.createTextOutput(JSON.stringify({ ok: true, cliente: cliente })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

/** Busca un cliente por RUC exacto para la página pública y devuelve sus datos para llenar el formulario. */
function buscarCliente_(rucTexto) {
  var ruc = soloNumeros_(rucTexto);
  if (ruc.length !== 10 && ruc.length !== 13) return { encontrado: false };
  var datos = leerClientes_();
  var i = buscarFila_(datos, ruc);
  if (i < 0) return { encontrado: false };
  var r = datos.filas[i];
  return { encontrado: true, cliente: String(r[0]), razon: String(r[2]), credito: diasCredito_(r[9]),
    dirFactura: String(r[3] || ''), correo: String(r[4] || ''), telefono: String(r[5] || ''),
    ciudad: String(r[6] || ''), entrega: String(r[10] || '') };
}

/** Sugerencias para la lista del campo RUC: hasta 8 clientes cuyo RUC empieza con lo escrito (mínimo 3 números). */
function sugerirClientes_(texto) {
  var q = soloNumeros_(texto);
  if (q.length < 3) return [];
  return leerClientes_().filas.filter(function (r) { return soloNumeros_(r[1]).indexOf(q) === 0; })
    .slice(0, 8).map(function (r) { return { ruc: soloNumeros_(r[1]), razon: String(r[2]) }; });
}
function ocultarCorreo_(c) {
  var m = c.match(/^(.)[^@]*(@.+)$/);
  return m ? m[1] + '***' + m[2] : '';
}
function ocultarTexto_(t) { return t ? t.slice(0, 12) + (t.length > 12 ? '…' : '') : ''; }

/** Muestra el panel privado, o responde la búsqueda de cliente por RUC. */
function doGet(e) {
  if (e && e.parameter && e.parameter.q) {
    return ContentService.createTextOutput(JSON.stringify(sugerirClientes_(e.parameter.q))).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.ruc) {
    Utilities.sleep(300);
    return ContentService.createTextOutput(JSON.stringify(buscarCliente_(e.parameter.ruc))).setMimeType(ContentService.MimeType.JSON);
  }
  if (!esDuena_()) return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Acceso restringido.</p>');
  hoja_(); hojaClientes_();
  return HtmlService.createHtmlOutput(PANEL_HTML)
    .setTitle('Panel de pedidos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Lista de pedidos para el panel (del más nuevo al más antiguo). */
function obtenerPedidos() {
  exigirDuena_();
  var sh = hoja_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  var vals = sh.getRange(2, 1, n - 1, COLUMNAS.length).getValues();
  return vals.map(function (r, i) {
    return {
      fila: i + 2,
      recibido: r[0] instanceof Date ? r[0].getTime() : null,
      pedido: String(r[1]), tipo: String(r[2]), nombre: String(r[3]), negocio: String(r[4]), telefono: String(r[5]), ciudad: String(r[6]),
      direccion: String(r[7]), entrega: r[8] instanceof Date ? Utilities.formatDate(r[8], Session.getScriptTimeZone(), 'dd/MM/yyyy') : String(r[8] || ''),
      productos: String(r[9] || ''), notas: String(r[10] || ''), estado: String(r[11] || 'pendiente'),
      cliente: String(r[12] || ''), ruc: String(r[13] || ''), razon: String(r[14] || ''), dirFactura: String(r[15] || ''), correoFactura: String(r[16] || '')
    };
  }).reverse();
}

/** Cambia el estado de un pedido. */
function cambiarEstado(fila, pedido, estado) {
  exigirDuena_();
  if (ESTADOS.indexOf(estado) < 0) throw new Error('Estado no válido');
  var sh = hoja_();
  if (String(sh.getRange(fila, 2).getValue()) !== String(pedido)) throw new Error('La lista cambió. Recarga el panel.');
  sh.getRange(fila, 12).setValue(estado);
  return true;
}

/** Lista de clientes para el panel. */
function obtenerClientes() {
  exigirDuena_();
  return leerClientes_().filas.filter(function (r) { return soloNumeros_(r[1]); }).map(function (r) {
    return { codigo: String(r[0]), ruc: soloNumeros_(r[1]), razon: String(r[2]), dirFactura: String(r[3]), correo: String(r[4]),
      telefono: String(r[5]), ciudad: String(r[6]), credito: String(r[9] || 'No'), dirEntrega: String(r[10] || '') };
  });
}

/** Crea o edita un cliente desde el panel. */
function guardarClientePanel(c) {
  exigirDuena_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var fila = guardarCliente_(c, false);
    return String(fila[0]);
  } finally { lock.releaseLock(); }
}

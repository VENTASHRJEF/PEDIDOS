/**
 * Panel de pedidos (Google Apps Script)
 * Pega TODO este archivo en Extensiones > Apps Script de tu hoja de Google.
 * - doPost: recibe cada pedido de la página pública y lo guarda como una fila.
 * - doGet: muestra tu panel privado (pedidos y clientes) o busca un cliente por RUC.
 * (Archivo generado: el panel se edita en panel/src/panel.html)
 */
var HOJA = 'Pedidos';
var COLUMNAS = ['Recibido', 'Pedido', 'Estado', 'Código cliente', 'RUC / Cédula', 'Razón social', 'Vendedor', 'Teléfono', 'Ciudad',
  'Dirección entrega', 'Productos', 'Forma de pago y notas', 'Correo factura'];
var C = {}; COLUMNAS.forEach(function (n, i) { C[n] = i + 1; });   // número de columna por nombre
// Nombres de la versión anterior de la hoja, para pasar los pedidos viejos al nuevo orden
var NOMBRES_VIEJOS = { 'Negocio': 'Razón social', 'Dirección': 'Dirección entrega', 'Notas': 'Forma de pago y notas' };
var ESTADOS = ['pendiente', 'proceso', 'atendido'];
var HOJA_CLIENTES = 'Clientes';
// Columnas de Clientes: A Código, B RUC, C Razón social, D Correo, E Teléfono, F Ciudad, G Creado, H Último pedido, I Crédito, J Dir. entrega
var COL_CLIENTES = ['Código cliente', 'RUC / Cédula', 'Razón social', 'Correo factura', 'Teléfono', 'Ciudad', 'Creado', 'Último pedido', 'Crédito autorizado', 'Dirección entrega'];
var K = { codigo: 0, ruc: 1, razon: 2, correo: 3, telefono: 4, ciudad: 5, creado: 6, ultimo: 7, credito: 8, entrega: 9 };   // posición de cada dato
var OPC_CREDITO = ['No', '8 días', '15 días', '30 días'];

function hoja_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(COLUMNAS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUMNAS.length).setFontWeight('bold');
  } else {
    var enc = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    if (enc.join('|') !== COLUMNAS.join('|')) reordenarPedidos_(sh, enc);
  }
  return sh;
}

/** Pasa la hoja Pedidos al nuevo orden de columnas y quita las que ya no se usan (Nombre, Entrega). */
function reordenarPedidos_(sh, enc) {
  var n = sh.getLastRow();
  var viejas = n > 1 ? sh.getRange(2, 1, n - 1, enc.length).getValues() : [];
  var nuevas = viejas.map(function (r) {
    var fila = COLUMNAS.map(function () { return ''; });
    enc.forEach(function (nombre, k) {
      var destino = C[nombre] ? nombre : NOMBRES_VIEJOS[nombre];
      if (destino && C[destino] && r[k] !== '' && (fila[C[destino] - 1] === '' || nombre === destino)) fila[C[destino] - 1] = r[k];
    });
    return fila;
  });
  sh.clear();
  sh.getRange(1, 1, 1, COLUMNAS.length).setValues([COLUMNAS]).setFontWeight('bold');
  sh.getRange(1, C['RUC / Cédula'], Math.max(nuevas.length + 1, 2), 1).setNumberFormat('@');
  if (nuevas.length) sh.getRange(2, 1, nuevas.length, COLUMNAS.length).setValues(nuevas);
  if (sh.getMaxColumns() > COLUMNAS.length) sh.deleteColumns(COLUMNAS.length + 1, sh.getMaxColumns() - COLUMNAS.length);
  sh.setFrozenRows(1);
  // Borra la hoja vacía que Google crea al inicio ("Hoja 1"), si no tiene nada
  var ss = sh.getParent();
  ['Hoja 1', 'Hoja1', 'Sheet1'].forEach(function (nom) {
    var h = ss.getSheetByName(nom);
    if (h && h.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(h);
  });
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
  // Quita la columna "Dirección factura" (ya no se usa), conservando los demás datos
  if (sh.getLastColumn() >= 4 && String(sh.getRange(1, 4).getValue()) === 'Dirección factura') {
    sh.showColumns(4); sh.deleteColumn(4);
  }
  if (sh.getLastColumn() < COL_CLIENTES.length || String(sh.getRange(1, COL_CLIENTES.length).getValue()) !== COL_CLIENTES[COL_CLIENTES.length - 1]) {
    sh.getRange(1, 1, 1, COL_CLIENTES.length).setValues([COL_CLIENTES]).setFontWeight('bold');
    sh.getRange(2, K.credito + 1, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(OPC_CREDITO, true).setAllowInvalid(false).build());
  }
  return sh;
}

/** Solo la dueña de la hoja puede ver el panel. */
function esDuena_() {
  var activo = Session.getActiveUser().getEmail();
  return !!activo && activo === Session.getEffectiveUser().getEmail();
}
var CLAVE_OK_ = false;   // true solo durante una llamada de la app que trajo la clave correcta
function exigirDuena_() { if (!CLAVE_OK_ && !esDuena_()) throw new Error('Acceso restringido'); }

function txt_(v, max) {
  var t = String(v == null ? '' : v).trim().slice(0, max || 500);
  return /^[=+\-@]/.test(t) ? "'" + t : t;   // "+593…" no debe tomarse como fórmula (#ERROR!)
}

/** Arregla celdas #ERROR! de teléfonos que empezaban con + (se habían guardado como fórmula). */
function repararFormulas_(sh, col) {
  var n = sh.getLastRow();
  if (n < 2) return;
  var rg = sh.getRange(2, col, n - 1, 1), f = rg.getFormulas();
  f.forEach(function (x, i) { if (x[0]) sh.getRange(i + 2, col).setValue("'" + x[0].replace(/^=/, '')); });
}
function soloNumeros_(v) {
  var d = String(v == null ? '' : v).replace(/\D/g, '');
  // La hoja guarda el RUC como número y se come el 0 inicial (ej. 0940654874001 → 940654874001): se lo devolvemos
  if (typeof v === 'number' && (d.length === 9 || d.length === 12)) d = '0' + d;
  return d;
}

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
  var max = PRIMER_CODIGO - 1;
  filas.forEach(function (r) { max = Math.max(max, numeroCodigo_(r[0])); });
  filas.forEach(function (r, i) {
    // Sin código, o con un código de formato anterior (CLI-0001, HRJ-001, HRJ0020, CLHRJ567-020): recibe uno nuevo CLHRJ567020…
    if (soloNumeros_(r[1]) && !numeroCodigo_(r[0])) {
      max++;
      r[0] = formatoCodigo_(max);
      sh.getRange(i + 2, 1).setValue(r[0]);
    }
  });
  return { sh: sh, filas: filas };
}

/** Código de cliente: CLHRJ567020, CLHRJ567021… (los números empiezan en 20). */
var PRIMER_CODIGO = 20;
function formatoCodigo_(n) { var t = String(Math.max(n, PRIMER_CODIGO)); return 'CLHRJ567' + (t.length < 3 ? ('000' + t).slice(-3) : t); }
function numeroCodigo_(c) { var m = String(c).match(/^CLHRJ567(\d{3,})$/); return m ? +m[1] : 0; }

function buscarFila_(datos, ruc) {
  for (var i = 0; i < datos.filas.length; i++) if (soloNumeros_(datos.filas[i][1]) === ruc) return i;
  return -1;
}

function siguienteCodigo_(datos) {
  var max = PRIMER_CODIGO - 1;
  datos.filas.forEach(function (r) { max = Math.max(max, numeroCodigo_(r[0])); });
  return formatoCodigo_(max + 1);
}

/**
 * Crea o actualiza un cliente. c = {ruc, razon, correo, telefono, ciudad, dirEntrega, credito?}
 * Los campos vacíos no borran lo que ya estaba guardado. Devuelve la fila guardada.
 */
function guardarCliente_(c, esPedido) {
  var ruc = soloNumeros_(c.ruc);
  if (ruc.length !== 10 && ruc.length !== 13) throw new Error('El RUC debe tener 13 números o la cédula 10.');
  var datos = leerClientes_();
  var sh = datos.sh;
  var i = buscarFila_(datos, ruc);
  var nuevos = {};
  nuevos[K.razon] = txt_(c.razon, 200); nuevos[K.correo] = txt_(c.correo, 120).toLowerCase(); nuevos[K.telefono] = txt_(c.telefono, 60);
  nuevos[K.ciudad] = txt_(c.ciudad, 80); nuevos[K.entrega] = txt_(c.dirEntrega, 250);
  if (c.credito != null && OPC_CREDITO.indexOf(c.credito) >= 0) nuevos[K.credito] = c.credito;
  var fila;
  if (i >= 0) {
    fila = datos.filas[i];
    Object.keys(nuevos).forEach(function (k) { if (nuevos[k]) fila[k] = nuevos[k]; });
    if (esPedido) fila[K.ultimo] = new Date();
    sh.getRange(i + 2, 1, 1, COL_CLIENTES.length).setValues([fila]);
  } else {
    fila = [siguienteCodigo_(datos), ruc, nuevos[K.razon], nuevos[K.correo], nuevos[K.telefono], nuevos[K.ciudad], new Date(), esPedido ? new Date() : '', nuevos[K.credito] || 'No', nuevos[K.entrega]];
    sh.getRange(sh.getLastRow() + 1, 2).setNumberFormat('@');
    sh.appendRow(fila);
  }
  return fila;
}

/** Recibe un pedido de la página pública. */
function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d._tipo === 'credito') return guardarSolicitudCredito(d);
    if (d._tipo === 'compras') return responderCompras_(d);
    if (!d['Pedido'] || !d['Productos']) throw new Error('Pedido incompleto');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    var cliente = '';
    try {
      var ruc = soloNumeros_(d['RUC / Cédula']);
      var credito = 0;
      if (ruc) {
        var fila = guardarCliente_({ ruc: ruc, razon: d['Razón social'], correo: d['Correo factura'],
          telefono: d['Teléfono'], ciudad: d['Ciudad'], dirEntrega: d['Dirección'] }, true);
        cliente = String(fila[0]);
        credito = diasCredito_(fila[K.credito]);
        // Completa el pedido con los datos guardados del cliente
        d['Razón social'] = fila[K.razon]; d['Correo factura'] = fila[K.correo];
        d['Negocio'] = d['Negocio'] || fila[K.razon]; d['Teléfono'] = d['Teléfono'] || fila[K.telefono];
        d['Ciudad'] = d['Ciudad'] || fila[K.ciudad]; d['Dirección'] = d['Dirección'] || fila[K.entrega];
      }
      var pago = String(d['Forma de pago'] || '');
      var pide = /cr[eé]dito/i.test(pago) ? diasCredito_(pago) : 0;
      if (pide && !/pendiente/i.test(pago) && pide > credito) {
        d['Notas'] = String(d['Notas'] || '').replace(pago, pago + ' (PENDIENTE DE CONFIRMAR)');
      }
      var sh = hoja_();
      sh.getRange(sh.getLastRow() + 1, C['RUC / Cédula']).setNumberFormat('@');
      sh.appendRow([
        new Date(), txt_(d['Pedido'], 20), 'pendiente', cliente, ruc, txt_(d['Razón social'] || d['Negocio'], 200), txt_(d['Vendedor'] || d['Tipo'], 40),
        txt_(d['Teléfono'], 60), txt_(d['Ciudad'], 80), txt_(d['Dirección'], 250), txt_(d['Productos'], 5000),
        txt_(d['Notas'], 1000), txt_(d['Correo factura'], 120)
      ]);
    } finally { lock.releaseLock(); }
    try { enviarCopiaCliente_(d, cliente); } catch (e) { console.error('No se pudo enviar la confirmación: ' + e); }   // el pedido igual queda guardado
    try { avisarWhatsApp_(d, cliente); } catch (e) {}
    return ContentService.createTextOutput(JSON.stringify({ ok: true, cliente: cliente })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

/** Envía al cliente una copia de su pedido (desde tu cuenta de Google; las respuestas llegan a ventas@). */
var CORREO_VENTAS = 'ventas@corporacionhrjef.org';
var SOLICITUD_CREDITO = 'https://ventashrjef.github.io/PEDIDOS/credito.html';
function enviarCopiaCliente_(d, cliente) {
  var para = String(d['Correo factura'] || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(para)) { console.warn('Pedido ' + d['Pedido'] + ' sin correo válido: "' + para + '"'); return; }
  console.log('Enviando confirmación de ' + d['Pedido'] + ' a ' + para);
  var prods = String(d['Productos'] || '').split(' | ');
  var cuerpo = 'Hola ' + (d['Razón social'] || '') + ',\n\nRecibimos tu pedido ' + d['Pedido'] + '. Estos son los detalles:\n\n' +
    prods.map(function (x) { return '  • ' + x; }).join('\n') + '\n\n' +
    'Forma de pago: ' + (d['Forma de pago'] || '') + '\n' + (d['Vendedor'] ? 'Vendedor: ' + d['Vendedor'] + '\n' : '') +
    (cliente ? 'Tu código de cliente: ' + cliente + '\n' : '') +
    (/PENDIENTE DE CONFIRMAR/.test(String(d['Forma de pago'] || '') + String(d['Notas'] || '')) ? '\nTu crédito aún no está autorizado. Para que su crédito sea aprobado, es indispensable completar el formulario de Solicitud de Crédito. Nuestro equipo revisará su información y le confirmará la aprobación.\nSolicitud de Crédito: ' + SOLICITUD_CREDITO + '\n' : '') +
    '\nTiempo de entrega: tu pedido será entregado en un plazo de 3 días.\nSi tienes alguna duda, responde a este correo.\n\nGracias por tu compra.\nCorporación HRJEF - Tú lo pides, nosotros te lo llevamos\n' + CORREO_VENTAS;
  MailApp.sendEmail({ to: para, subject: 'Confirmación de tu pedido ' + d['Pedido'] + ' - Corporación HRJEF', body: cuerpo, name: 'Corporación HRJEF', replyTo: CORREO_VENTAS });
}

/** Aviso automático a tu WhatsApp con CallMeBot (gratis). La clave se guarda con el menú Pedidos → Configurar aviso de WhatsApp. */
var WHATSAPP_AVISOS = '593963135874';
function avisarWhatsApp_(d, cliente) {
  var clave = PropertiesService.getScriptProperties().getProperty('CALLMEBOT_KEY');
  if (!clave) return;
  var texto = '🛒 Nuevo pedido ' + d['Pedido'] + '\n' + (d['Razón social'] || '') + (cliente ? ' (' + cliente + ')' : '') + '\n' +
    (d['Vendedor'] ? 'Vendedor: ' + d['Vendedor'] + '\n' : '') + 'Pago: ' + (d['Forma de pago'] || '') + '\n' +
    String(d['Productos'] || '').split(' | ').join('\n');
  UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + WHATSAPP_AVISOS + '&text=' + encodeURIComponent(texto.slice(0, 900)) +
    '&apikey=' + encodeURIComponent(clave), { muteHttpExceptions: true });
}
function menuConfigurarWhatsApp() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Aviso de WhatsApp', 'Pega aquí el apikey que te envió CallMeBot por WhatsApp (solo números):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var clave = String(r.getResponseText()).trim();
  if (!clave) { ui.alert('No escribiste nada.'); return; }
  PropertiesService.getScriptProperties().setProperty('CALLMEBOT_KEY', clave);
  avisarWhatsApp_({ 'Pedido': 'PRUEBA', 'Razón social': 'Prueba de avisos', 'Forma de pago': '-', 'Productos': 'Si te llegó este mensaje, los avisos funcionan ✅' }, '');
  ui.alert('Listo. Te enviamos un mensaje de prueba a tu WhatsApp. Desde ahora te llegará un aviso con cada pedido.');
}

/* ================= Órdenes de compra que llegan por correo ================= */
var OC_BUSQUEDA = 'subject:("orden de compra" OR "purchase order") has:attachment -label:OC-importada newer_than:60d';
var OC_ETIQUETA = 'OC-importada';
var OC_CARPETA = 'Órdenes de compra (pedidos)';

/** Revisa Gmail y agrega cada orden de compra nueva como pedido "pendiente". Devuelve cuántas agregó. */
function importarOrdenesCompra() {
  limpiarOCPropias_();
  var hilos = GmailApp.search(OC_BUSQUEDA, 0, 30);
  if (!hilos.length) return 0;
  var etiqueta = GmailApp.getUserLabelByName(OC_ETIQUETA) || GmailApp.createLabel(OC_ETIQUETA);
  var carpetas = DriveApp.getFoldersByName(OC_CARPETA);
  var carpeta = carpetas.hasNext() ? carpetas.next() : DriveApp.createFolder(OC_CARPETA);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var n = 0;
  // Solo se responde a las órdenes que llegan después de activar la importación (no a las viejas)
  var props = PropertiesService.getScriptProperties();
  var desde = Number(props.getProperty('OC_DESDE') || 0);
  if (!desde) { desde = Date.now(); props.setProperty('OC_DESDE', String(desde)); }
  try {
    var sh = hoja_();
    var ya = {};
    if (sh.getLastRow() > 1) sh.getRange(2, C['Pedido'], sh.getLastRow() - 1, 1).getValues().forEach(function (r) { ya[String(r[0])] = 1; });
    var clientes = leerClientes_().filas;
    hilos.forEach(function (hilo) {
      hilo.getMessages().forEach(function (m) {
        var texto = m.getPlainBody() || '';
        var asunto = m.getSubject() || '';
        var num = numeroOC_(m);
        if (ya[num]) return;
        if (/@corporacionhrjef\.org>?\s*$/i.test(String(m.getFrom()))) return;   // nuestras propias OC a proveedores no son pedidos
        var adj = m.getAttachments().filter(function (a) { return /pdf|image|sheet|excel|word/i.test(a.getContentType()) || /\.(pdf|xlsx?|docx?)$/i.test(a.getName()); });
        var enlaces = adj.map(function (a) { var f = carpeta.createFile(a.copyBlob()).setName(num + ' - ' + a.getName()); return f.getUrl(); });
        var de = String(m.getFrom());
        var correo = ((de.match(/<([^>]+)>/) || [])[1] || de).trim().toLowerCase();
        var cli = null;
        clientes.forEach(function (c) { if (!cli && String(c[K.correo]).toLowerCase().split(/[\s,;]+/).indexOf(correo) >= 0) cli = c; });
        if (!cli) {   // mismo dominio (ej. @sweets.ec)
          var dom = correo.split('@')[1] || '';
          if (/^(gmail|hotmail|outlook|yahoo|live|icloud)\./i.test(dom)) dom = '';
          clientes.forEach(function (c) { if (!cli && dom && String(c[K.correo]).toLowerCase().indexOf('@' + dom) >= 0) cli = c; });
        }
        sh.getRange(sh.getLastRow() + 1, C['RUC / Cédula']).setNumberFormat('@');
        sh.appendRow([
          m.getDate(), num, 'pendiente', cli ? String(cli[K.codigo]) : '', cli ? soloNumeros_(cli[K.ruc]) : '',
          txt_(cli ? cli[K.razon] : (de.replace(/<.*>/, '').trim() || correo), 200), 'Orden de compra (correo)',
          cli ? txt_(cli[K.telefono], 60) : '', cli ? txt_(cli[K.ciudad], 80) : '', cli ? txt_(cli[K.entrega], 250) : '',
          (enlaces.length ? enlaces.map(function (u) { return 'Ver orden de compra: ' + u; }).join(' | ') : 'Orden de compra sin adjunto: revisar el correo'),
          txt_('Orden de compra por correo · ' + asunto, 1000), correo
        ]);
        ya[num] = 1; n++;
        if (m.getDate().getTime() > desde && !/@corporacionhrjef\.org$/i.test(correo)) {
          try { m.reply(textoOC_('recibida', num), { name: 'Corporación HRJEF' }); }
          catch (e) { console.error('No se pudo responder la OC ' + num + ': ' + e); }   // se reintenta con "Responder órdenes de compra sin respuesta"
        }
      });
      hilo.addLabel(etiqueta);
    });
  } finally { lock.releaseLock(); }
  return n;
}
/** Quita de Pedidos las órdenes de compra que la empresa mandó a sus proveedores (se importaron por error). */
function limpiarOCPropias_() {
  var sh = hoja_(), n = sh.getLastRow();
  if (n < 2) return 0;
  var v = sh.getRange(2, 1, n - 1, COLUMNAS.length).getValues(), borradas = 0;
  for (var i = v.length - 1; i >= 0; i--) {
    if (String(v[i][C['Vendedor'] - 1]) === 'Orden de compra (correo)' && /@corporacionhrjef\.org$/i.test(String(v[i][C['Correo factura'] - 1]).trim())) { sh.deleteRow(i + 2); borradas++; }
  }
  return borradas;
}
function numeroOC_(m) {
  var texto = m.getPlainBody() || '', asunto = m.getSubject() || '';
  return (texto.match(/\bOC\d{4,}\b/) || asunto.match(/\bOC\d{4,}\b/) || [])[0] ||
    ((texto.match(/(?:orden de compra|purchase order)\s*(?:n[o°º.]*)?\s*[:#]?\s*([A-Z0-9-]{4,})/i) || [])[1]) ||
    ('OC-' + m.getId().slice(-6));
}
/** Responde (una vez) las órdenes de compra importadas de los últimos 7 días que todavía no tienen nuestra respuesta en el hilo. */
function responderOCPendientes() {
  var n = 0;
  GmailApp.search('label:' + OC_ETIQUETA + ' newer_than:7d', 0, 50).forEach(function (hilo) {
    var msgs = hilo.getMessages();
    var yaRespondida = msgs.some(function (m) { return /@corporacionhrjef\.org/i.test(String(m.getFrom())); });
    if (yaRespondida) return;
    var m = msgs[0], de = String(m.getFrom()), correo = ((de.match(/<([^>]+)>/) || [])[1] || de).trim().toLowerCase();
    if (/@corporacionhrjef\.org$/i.test(correo)) return;
    try { m.reply(textoOC_('recibida', numeroOC_(m)), { name: 'Corporación HRJEF' }); n++; }
    catch (e) { console.error('No se pudo responder: ' + e); throw e; }
  });
  return n;
}
function menuResponderOC() {
  var n = responderOCPendientes();
  SpreadsheetApp.getUi().alert(n ? 'Listo: se respondió ' + n + ' orden(es) de compra.' : 'Todas las órdenes de compra de los últimos 7 días ya tienen respuesta.');
}
function menuImportarOC() {
  var n = importarOrdenesCompra();
  SpreadsheetApp.getUi().alert(n ? 'Se agregaron ' + n + ' orden(es) de compra a Pedidos.' : 'No hay órdenes de compra nuevas en tu correo.');
}
function menuActivarOC() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['importarOrdenesCompra', 'revisarPendientes'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importarOrdenesCompra').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('revisarPendientes').timeBased().everyDays(1).atHour(8).create();
  var n = importarOrdenesCompra();
  revisarPendientes();
  SpreadsheetApp.getUi().alert('Listo: cada 15 minutos se revisan las órdenes de compra de tu correo, y cada mañana (8 a. m.) te llega un aviso si hay pedidos con más de 3 días pendientes.' + (n ? ' Ahora se agregaron ' + n + ' órdenes.' : ''));
}

/** Busca un cliente por RUC exacto para la página pública y devuelve sus datos para llenar el formulario. */
function buscarCliente_(rucTexto) {
  var ruc = soloNumeros_(rucTexto);
  if (ruc.length !== 10 && ruc.length !== 13) return { encontrado: false };
  var datos = leerClientes_();
  var i = buscarFila_(datos, ruc);
  if (i < 0) return { encontrado: false };
  var r = datos.filas[i];
  return { encontrado: true, cliente: String(r[0]), razon: String(r[2]), credito: diasCredito_(r[K.credito]),
    correo: String(r[K.correo] || ''), telefono: String(r[K.telefono] || ''),
    ciudad: String(r[K.ciudad] || ''), entrega: String(r[K.entrega] || '') };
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
  if (e && e.parameter && e.parameter.productos) {
    return ContentService.createTextOutput(JSON.stringify(productosPublicos_())).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.ruc) {
    Utilities.sleep(300);
    return ContentService.createTextOutput(JSON.stringify(buscarCliente_(e.parameter.ruc))).setMimeType(ContentService.MimeType.JSON);
  }
  if (!esDuena_()) return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Acceso restringido.</p>');
  hoja_(); hojaClientes_(); hojaProductos_();
  return HtmlService.createHtmlOutput(PANEL_HTML)
    .setTitle('Panel de pedidos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ================= Hoja Productos (disponible, foto, mínimo) ================= */
var HOJA_PRODUCTOS = 'Productos';
var RENOMBRAR_PRODUCTOS = {"FUNDA DE BASURA NEGRA 39 1/2 X 55": "FUNDA DE BASURA NEGRA 39 1/2 X 55 (PAQUETE DE 10)", "FUNDA DE BASURA NEGRA 39 1/2 X 55 (UNIDAD)": "FUNDA DE BASURA NEGRA 39 1/2 X 55 (PAQUETE DE 10)", "ESTROPAJO PLATA ESTRELLA (PRESENTACIÓN 18 X 50)": "ESTROPAJO PLATA ESTRELLA (UNIDAD)", "FIBRA LIMPIADORA MASTER": "FIBRA VERDE ESTRELLA 10 X 15 CM (UNIDAD)", "FIBRA VERDE ESTRELLA 10 X 15 CM": "FIBRA VERDE ESTRELLA 10 X 15 CM (UNIDAD)", "CERVEZA HEINEKEN LATA 269 ML": "CERVEZA HEINEKEN LATA 269 ML (SIX PACK)", "CERVEZA AMSTEL LATA 269 ML": "CERVEZA AMSTEL LATA 269 ML (SIX PACK)", "CERVEZA HEINEKEN LATA 355 ML": "CERVEZA HEINEKEN LATA 355 ML (SIX PACK)", "CERVEZA AMSTEL LATA 355 ML": "CERVEZA AMSTEL LATA 355 ML (SIX PACK)", "CERVEZA HEINEKEN BOTELLA 330 ML": "CERVEZA HEINEKEN BOTELLA 330 ML (SIX PACK)", "CERVEZA AMSTEL BOTELLA 330 ML": "CERVEZA AMSTEL BOTELLA 330 ML (SIX PACK)", "CERVEZA HEINEKEN BOTELLA 600 ML": "CERVEZA HEINEKEN BOTELLA 600 ML (JABA DE 12 UNIDADES)", "CERVEZA AMSTEL BOTELLA 600 ML": "CERVEZA AMSTEL BOTELLA 600 ML (JABA DE 12 UNIDADES)"};
var COL_NOMBRE_COMPRA = 'Nombre para compras (opcional)';
// Productos que se venden en una unidad y se compran en otra (nombre que sale en las OC)
var NOMBRE_COMPRA_INICIAL = { 'LIM006': 'FIBRA VERDE ESTRELLA 10 X 15 CM (PAQUETE 100 UNIDADES)', 'LIM020': 'ESTROPAJO PLATA ESTRELLA (PAQUETE 50 UNIDADES)' };
var COL_PRODUCTOS = ['Código', 'Categoría', 'Nombre', 'Disponible', 'Foto (enlace)', 'Mínimo (unidades)', 'IVA %'];
function ivaInicial_(p) { return p.i === 0 ? 0 : 15; }
// Correcciones de IVA según facturas (se aplican una sola vez por código; después manda lo que diga la hoja)
var IVA_CORRECCIONES = { 'OFI019': 0, 'OFI024': 0 };
function corregirIva_(sh) {
  var props = PropertiesService.getScriptProperties(), hechos = (props.getProperty('IVA_CORR_HECHOS') || '').split(',');
  var faltan = Object.keys(IVA_CORRECCIONES).filter(function (c) { return hechos.indexOf(c) < 0; });
  var n = sh.getLastRow();
  if (!faltan.length || n < 2) return;
  sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) {
    var c = String(r[0]).trim(); if (faltan.indexOf(c) >= 0) sh.getRange(i + 2, 7).setValue(IVA_CORRECCIONES[c]);
  });
  props.setProperty('IVA_CORR_HECHOS', hechos.concat(faltan).filter(String).join(','));
}
function hojaProductos_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PRODUCTOS);
  if (!sh) {
    sh = ss.insertSheet(HOJA_PRODUCTOS);
    sh.getRange(1, 1, 1, COL_PRODUCTOS.length).setValues([COL_PRODUCTOS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    var filas = CATALOGO_INICIAL.map(function (p) { return [p.c, p.g, p.n, 'SÍ', '', '', ivaInicial_(p)]; });
    if (filas.length) sh.getRange(2, 1, filas.length, COL_PRODUCTOS.length).setValues(filas);
    sh.getRange(2, 4, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['SÍ', 'NO'], true).build());
    sh.setColumnWidth(3, 420); sh.setColumnWidth(5, 260);
  } else if (sh.getLastRow() > 1) {
    // Cambios de nombre acordados con Jessica (solo si el nombre sigue igual al anterior)
    var rg = sh.getRange(2, 3, sh.getLastRow() - 1, 1), v = rg.getValues(), cambio = false;
    v.forEach(function (r) { var nuevo = RENOMBRAR_PRODUCTOS[String(r[0]).trim()]; if (nuevo) { r[0] = nuevo; cambio = true; } });
    if (cambio) rg.setValues(v);
  }
  var n = sh.getLastRow(), porCodigo = {};
  CATALOGO_INICIAL.forEach(function (p) { porCodigo[p.c] = p; });
  // Columna IVA % (se agregó después): se llena con 15, o 0 donde corresponde
  if (String(sh.getRange(1, 7).getValue()).trim() !== 'IVA %') {
    sh.getRange(1, 7).setValue('IVA %').setFontWeight('bold');
    if (n > 1) sh.getRange(2, 7, n - 1, 1).setValues(sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) {
      var p = porCodigo[String(r[0]).trim()]; return [p ? ivaInicial_(p) : 15]; }));
  }
  // Columna "Nombre para compras": si tiene algo, ese nombre (y su unidad) sale en las OC; ventas sigue con el nombre normal
  if (String(sh.getRange(1, 8).getValue()).trim() !== COL_NOMBRE_COMPRA) sh.getRange(1, 8).setValue(COL_NOMBRE_COMPRA).setFontWeight('bold');
  var propsNc = PropertiesService.getScriptProperties(), ncHechos = (propsNc.getProperty('NC_SEMBRADOS') || '').split(',');
  var ncFaltan = Object.keys(NOMBRE_COMPRA_INICIAL).filter(function (c) { return ncHechos.indexOf(c) < 0; });
  if (ncFaltan.length && n > 1) {
    var cods = sh.getRange(2, 1, n - 1, 1).getValues();
    cods.forEach(function (r, i) { var c = String(r[0]).trim(); if (ncFaltan.indexOf(c) >= 0 && !String(sh.getRange(i + 2, 8).getValue()).trim()) sh.getRange(i + 2, 8).setValue(NOMBRE_COMPRA_INICIAL[c]); });
    propsNc.setProperty('NC_SEMBRADOS', ncHechos.concat(ncFaltan).filter(String).join(','));
  }
  corregirIva_(sh);
  // Productos nuevos del catálogo: cada código se agrega una sola vez (si después lo borra, no vuelve)
  var props = PropertiesService.getScriptProperties();
  var hechos = (props.getProperty('PROD_SEMBRADOS') || '').split(',');
  var faltan = CATALOGO_INICIAL.filter(function (p) { return hechos.indexOf(p.c) < 0; });
  if (faltan.length) {
    var hay = {};
    if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { hay[String(r[0]).trim()] = 1; });
    var nuevos = faltan.filter(function (p) { return !hay[p.c]; }).map(function (p) { return [p.c, p.g, p.n, 'SÍ', '', '', ivaInicial_(p)]; });
    if (nuevos.length) sh.getRange(n + 1, 1, nuevos.length, COL_PRODUCTOS.length).setValues(nuevos);
    props.setProperty('PROD_SEMBRADOS', CATALOGO_INICIAL.map(function (p) { return p.c; }).concat(hechos).filter(function (c, i, a) { return c && a.indexOf(c) === i; }).join(','));
  }
  return sh;
}
/** Convierte un enlace de Google Drive en un enlace directo de imagen. */
function enlaceFoto_(u) {
  u = String(u || '').trim();
  var m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]{20,})/);
  if (m) return 'https://lh3.googleusercontent.com/d/' + m[1] + '=w400';
  return /^https:\/\//.test(u) ? u : '';
}
/** Lista pública de productos disponibles para la página (sin precios). */
function productosPublicos_() {
  var sh = hojaProductos_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COL_PRODUCTOS.length).getValues()
    .filter(function (r) { return String(r[2]).trim() && !/^no$/i.test(String(r[3]).trim()); })
    .map(function (r) { return { c: String(r[0]), g: String(r[1]), n: String(r[2]).trim().toUpperCase(), v: 0, f: enlaceFoto_(r[4]), m: Number(r[5]) || 0 }; });
}

/** Lista de pedidos para el panel (del más nuevo al más antiguo). */
/** Pone códigos nuevos a los clientes, copia el código actual a cada pedido y arregla teléfonos #ERROR!. */
function sincronizar_() {
  var sh = hoja_();
  var n = sh.getLastRow();
  var cli = leerClientes_();
  repararFormulas_(cli.sh, K.telefono + 1);
  if (n < 2) return;
  repararFormulas_(sh, C['Teléfono']);
  var vals = sh.getRange(2, 1, n - 1, COLUMNAS.length).getValues();
  var codigos = {};
  cli.filas.forEach(function (c) { if (soloNumeros_(c[1])) codigos[soloNumeros_(c[1])] = String(c[0]); });
  vals.forEach(function (r, i) {
    var cod = codigos[soloNumeros_(r[4])];
    if (cod && String(r[3]) !== cod) sh.getRange(i + 2, C['Código cliente']).setValue(cod);
  });
}

function obtenerPedidos() {
  exigirDuena_();
  var sh = hoja_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  sincronizar_();
  var vals = sh.getRange(2, 1, n - 1, COLUMNAS.length).getValues();
  return vals.map(function (r, i) {
    return {
      fila: i + 2,
      recibido: r[0] instanceof Date ? r[0].getTime() : null,
      pedido: String(r[1]), estado: String(r[2] || 'pendiente'), cliente: String(r[3] || ''), ruc: String(r[4] || ''),
      razon: String(r[5] || ''), negocio: String(r[5] || ''), tipo: String(r[6] || ''), telefono: String(r[7] || ''), ciudad: String(r[8] || ''),
      direccion: String(r[9] || ''), productos: String(r[10] || ''), notas: String(r[11] || ''),
      correoFactura: String(r[12] || '')
    };
  }).reverse();
}

/** Cambia el estado de un pedido. */
function cambiarEstado(fila, pedido, estado) {
  exigirDuena_();
  if (ESTADOS.indexOf(estado) < 0) throw new Error('Estado no válido');
  var sh = hoja_();
  if (String(sh.getRange(fila, 2).getValue()) !== String(pedido)) throw new Error('La lista cambió. Recarga el panel.');
  var antes = String(sh.getRange(fila, C['Estado']).getValue());
  sh.getRange(fila, C['Estado']).setValue(estado);
  if (antes !== estado && (estado === 'proceso' || estado === 'atendido')) {
    try { avisarEstadoCliente_(sh.getRange(fila, 1, 1, COLUMNAS.length).getValues()[0], estado); } catch (e) {}
  }
  return true;
}

/** Avisa al cliente por correo cuando su pedido pasa a "en proceso" (en camino) o "atendido" (entregado). */
function avisarEstadoCliente_(r, estado) {
  var pedido = String(r[C['Pedido'] - 1]), para = String(r[C['Correo factura'] - 1]).trim();
  var razon = String(r[C['Razón social'] - 1] || '');
  var texto = estado === 'proceso'
    ? 'Tu pedido ' + pedido + ' está en camino. Será entregado dentro del plazo de 3 días.'
    : 'Tu pedido ' + pedido + ' fue entregado. ¡Gracias por tu compra!';
  var cuerpo = 'Hola ' + razon + ',\n\n' + texto + '\n\nSi tienes alguna duda, responde a este correo.\n\nCorporación HRJEF - Tú lo pides, nosotros te lo llevamos\n' + CORREO_VENTAS;
  // Orden de compra que llegó por correo: se responde en el mismo hilo
  if (/orden de compra/i.test(String(r[C['Vendedor'] - 1]))) {
    var hilos = GmailApp.search('"' + pedido + '" label:' + OC_ETIQUETA, 0, 1);
    if (hilos.length) {
      var msgs = hilos[0].getMessages();
      msgs[msgs.length - 1].reply(textoOC_(estado, pedido),
        { name: 'Corporación HRJEF' });
      return;
    }
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(para)) return;
  MailApp.sendEmail({ to: para, subject: (estado === 'proceso' ? 'Tu pedido ' + pedido + ' está en camino' : 'Tu pedido ' + pedido + ' fue entregado') + ' - Corporación HRJEF',
    body: cuerpo, name: 'Corporación HRJEF', replyTo: CORREO_VENTAS });
}

/** Ejecútala una vez desde el editor (botón ▶ Ejecutar) para dar permiso de enviar correos; manda una prueba a ventas@. */
function probarCorreo() {
  MailApp.sendEmail({ to: CORREO_VENTAS, subject: 'Prueba de correo del panel de pedidos', body: 'Si te llegó este correo, los avisos a clientes ya funcionan. ✅\nCorreos que aún puedes enviar hoy: ' + MailApp.getRemainingDailyQuota(), name: 'Corporación HRJEF' });
}

/** Textos aprobados por Jessica para clientes que envían orden de compra por correo. */
function textoOC_(etapa, oc) {
  if (etapa === 'recibida') return 'Estimado cliente: confirmamos la recepción de su Orden de Compra N.º ' + oc + '. Su pedido ya está registrado y será despachado en un plazo máximo de 3 días hábiles. Agradecemos su confianza.\n\nCorporación HRJEF S.A.S. – Tú lo pides, nosotros te lo llevamos.';
  if (etapa === 'proceso') return 'Estimado cliente: su Orden de Compra N.º ' + oc + ' ya fue despachada y está en camino. Por favor tenga lista la recepción de la mercadería.\n\nCorporación HRJEF S.A.S.';
  return 'Estimado cliente: su Orden de Compra N.º ' + oc + ' fue entregada con éxito. Gracias por preferirnos, quedamos atentos a su próximo pedido.\n\nCorporación HRJEF S.A.S.';
}

/** Resumen diario a ventas@: pedidos con más de 3 días en "pendiente" (cada pedido se avisa una sola vez). */
function revisarPendientes() {
  var sh = hoja_(), n = sh.getLastRow();
  if (n < 2) return 0;
  var props = PropertiesService.getScriptProperties();
  var avisados = JSON.parse(props.getProperty('PENDIENTES_AVISADOS') || '{}');
  var limite = Date.now() - 3 * 24 * 3600 * 1000, nuevos = [], siguen = {};
  sh.getRange(2, 1, n - 1, COLUMNAS.length).getValues().forEach(function (r) {
    var ped = String(r[C['Pedido'] - 1]), fecha = r[0];
    if (String(r[C['Estado'] - 1] || 'pendiente') !== 'pendiente' || !(fecha instanceof Date) || fecha.getTime() > limite) return;
    siguen[ped] = 1;
    if (!avisados[ped]) nuevos.push('• ' + ped + ' · ' + (r[C['Razón social'] - 1] || '') + ' · recibido ' +
      Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'dd/MM/yyyy') + ' · ' + Math.floor((Date.now() - fecha.getTime()) / 86400000) + ' días');
  });
  props.setProperty('PENDIENTES_AVISADOS', JSON.stringify(siguen));
  if (nuevos.length) MailApp.sendEmail({ to: CORREO_VENTAS, subject: '⚠️ ' + nuevos.length + ' pedido(s) con más de 3 días pendientes',
    body: 'Estos pedidos siguen "pendiente" después de 3 días:\n\n' + nuevos.join('\n') + '\n\nRevísalos en tu panel de pedidos.', name: 'Panel de pedidos' });
  return nuevos.length;
}

/** Lista de clientes para el panel. */
function obtenerClientes() {
  exigirDuena_();
  return leerClientes_().filas.filter(function (r) { return soloNumeros_(r[1]); }).map(function (r) {
    return { codigo: String(r[0]), ruc: soloNumeros_(r[1]), razon: String(r[K.razon]), correo: String(r[K.correo]),
      telefono: String(r[K.telefono]), ciudad: String(r[K.ciudad]), credito: String(r[K.credito] || 'No'), dirEntrega: String(r[K.entrega] || '') };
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

/** Desde el panel: autoriza el crédito pedido en un pedido y lo guarda en el cliente para los próximos pedidos. */
function autorizarCredito(fila, pedido, ruc, credito) {
  exigirDuena_();
  if (OPC_CREDITO.indexOf(credito) < 1) throw new Error('Crédito no válido');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    guardarCliente_({ ruc: ruc, credito: credito }, false);
    var sh = hoja_();
    if (String(sh.getRange(fila, 2).getValue()) === String(pedido)) {
      var nota = String(sh.getRange(fila, C['Forma de pago y notas']).getValue());
      sh.getRange(fila, C['Forma de pago y notas']).setValue(nota.replace(/\(PENDIENTE DE CONFIRMAR\)/g, '(CRÉDITO AUTORIZADO)'));
    }
    return true;
  } finally { lock.releaseLock(); }
}

/** Menú "Pedidos" en la hoja de Google, para autorizar crédito desde la pestaña Clientes. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Pedidos')
    .addItem('Autorizar crédito al cliente seleccionado', 'menuAutorizarCredito')
    .addItem('Quitar crédito al cliente seleccionado', 'menuQuitarCredito')
    .addSeparator()
    .addItem('Actualizar códigos de clientes', 'menuActualizar')
    .addItem('Configurar aviso de WhatsApp', 'menuConfigurarWhatsApp')
    .addSeparator()
    .addItem('Importar órdenes de compra del correo ahora', 'menuImportarOC')
    .addItem('Responder órdenes de compra sin respuesta', 'menuResponderOC')
    .addItem('Activar automáticos (órdenes de compra y alertas)', 'menuActivarOC')
    .addSeparator()
    .addItem('Poner clave de Compras para la app', 'menuClaveCompras')
    .addToUi();
  try { hojaProductos_(); } catch (e) {}
  try { sincronizar_(); } catch (e) {}   // al abrir la hoja, pone al día códigos y teléfonos
}
function menuActualizar() {
  sincronizar_();
  SpreadsheetApp.getUi().alert('Listo: códigos de clientes y teléfonos actualizados.');
}
function menuAutorizarCredito() {
  var ui = SpreadsheetApp.getUi();
  var sh = SpreadsheetApp.getActiveSheet();
  var fila = sh.getActiveRange() ? sh.getActiveRange().getRow() : 0;
  if (sh.getName() !== HOJA_CLIENTES || fila < 2) { ui.alert('Ve a la pestaña Clientes y haz clic en la fila del cliente.'); return; }
  var nombre = sh.getRange(fila, 1).getValue() + ' · ' + sh.getRange(fila, 3).getValue();
  var r = ui.prompt('Autorizar crédito', nombre + '\n\n¿Cuántos días de crédito? Escribe 8, 15 o 30:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var dias = String(r.getResponseText()).replace(/\D/g, '');
  if (['8', '15', '30'].indexOf(dias) < 0) { ui.alert('Escribe solo 8, 15 o 30.'); return; }
  sh.getRange(fila, K.credito + 1).setValue(dias + ' días');
  ui.alert('Listo: ' + nombre + ' tiene crédito de ' + dias + ' días. Desde su próximo pedido podrá elegirlo sin aviso.');
}
function menuQuitarCredito() {
  var ui = SpreadsheetApp.getUi();
  var sh = SpreadsheetApp.getActiveSheet();
  var fila = sh.getActiveRange() ? sh.getActiveRange().getRow() : 0;
  if (sh.getName() !== HOJA_CLIENTES || fila < 2) { ui.alert('Ve a la pestaña Clientes y haz clic en la fila del cliente.'); return; }
  sh.getRange(fila, K.credito + 1).setValue('No');
  ui.alert('Listo: se quitó el crédito a ' + sh.getRange(fila, 1).getValue() + '.');
}


// ===== Solicitudes de crédito (formulario credito.html de la página) =====
var COL_CREDITO = ['Recibida', 'Solicitud', 'Estado', 'Tipo de persona', 'Tipo de identificación', 'RUC / Cédula', 'Razón social',
  'Nombre comercial', 'Actividad económica', 'Régimen tributario', 'Obligado a llevar contabilidad', 'Agente de retención',
  'Representante legal', 'Cédula representante', 'Cargo', 'Celular representante', 'Correo representante',
  'Provincia', 'Ciudad', 'Dirección', 'Teléfono', 'Correo facturación', 'Contacto de pagos', 'Celular de pagos',
  'Contacto de compras', 'Celular de compras', 'Banco', 'Tipo de cuenta', 'Antigüedad cuenta (años)',
  'Proveedor referencia', 'Contacto proveedor', 'Cupo proveedor (USD)', 'Plazo proveedor',
  'Tipo de negocio', 'Productos de interés', 'Compra mensual estimada (USD)', 'Crédito solicitado (USD)', 'Plazo solicitado',
  'Llenado por', 'Documentos (carpeta)'];

function hojaCredito_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Solicitudes de crédito');
  if (!sh) {
    sh = ss.insertSheet('Solicitudes de crédito');
    sh.getRange(1, 1, 1, COL_CREDITO.length).setValues([COL_CREDITO]).setFontWeight('bold').setBackground('#e8eefc');
    sh.setFrozenRows(1);
  }
  return sh;
}

function carpetaCredito_(nombre) {
  var raiz, it = DriveApp.getFoldersByName('Solicitudes de crédito');
  raiz = it.hasNext() ? it.next() : DriveApp.createFolder('Solicitudes de crédito');
  return raiz.createFolder(nombre);
}

function guardarSolicitudCredito(d) {
  var datos = d.datos || {}, archivos = d.archivos || {};
  var ruc = soloNumeros_(datos['RUC / Cédula']) || txt_(datos['RUC / Cédula'], 20);
  if (!ruc || !datos['Razón social']) throw new Error('Solicitud incompleta');
  // Guarda los documentos en Drive
  var enlaces = [], carpetaUrl = '', carpeta = null;
  var nombres = Object.keys(archivos);
  if (nombres.length) {
    carpeta = carpetaCredito_(ruc + ' - ' + String(datos['Razón social']).slice(0, 60));
    carpetaUrl = carpeta.getUrl();
    nombres.forEach(function (n) {
      var a = archivos[n];
      if (!a || !a.datos) return;
      var ext = /pdf/i.test(a.tipo) ? '.pdf' : '.jpg';
      var blob = Utilities.newBlob(Utilities.base64Decode(a.datos), a.tipo || 'application/octet-stream', n + ext);
      enlaces.push(n + ': ' + carpeta.createFile(blob).getUrl());
    });
  }
  var sh = hojaCredito_(), num;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    num = 'SC-' + String(Math.max(1, sh.getLastRow())).padStart(4, '0');
  var fila = COL_CREDITO.map(function (c) {
    if (c === 'Recibida') return new Date();
    if (c === 'Solicitud') return num;
    if (c === 'Estado') return 'Por revisar';
    if (c === 'RUC / Cédula') return "'" + ruc;
    if (c === 'Documentos (carpeta)') return carpetaUrl;
    return txt_(datos[c], 500);
  });
    sh.appendRow(fila);
  } finally { lock.releaseLock(); }
  if (carpeta) carpeta.setName(num + ' - ' + carpeta.getName());
  // Correo a ventas@ con el resumen
  var cuerpo = 'Nueva solicitud de crédito ' + num + '\n\n' +
    COL_CREDITO.slice(3, -1).filter(function (c) { return datos[c]; }).map(function (c) { return c + ': ' + datos[c]; }).join('\n') +
    '\n\nDocumentos:\n' + (enlaces.length ? enlaces.join('\n') : '(no adjuntó documentos)') +
    (carpetaUrl ? '\nCarpeta: ' + carpetaUrl : '') +
    '\n\nVer todas en la hoja, pestaña "Solicitudes de crédito".';
  try {
    MailApp.sendEmail({ to: CORREO_VENTAS, subject: 'SOLICITUD DE CRÉDITO ' + num + ' - ' + datos['Razón social'] + ' (' + ruc + ')',
      body: cuerpo, name: 'Solicitudes de crédito HRJEF', replyTo: datos['Correo facturación'] || CORREO_VENTAS });
  } catch (err) { console.error('Correo a ventas falló: ' + err); }
  // Confirmación al solicitante
  var correo = String(datos['Correo facturación'] || '').trim().toLowerCase();
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) {
    try {
      MailApp.sendEmail({ to: correo, subject: 'Recibimos su solicitud de crédito ' + num + ' - Corporación HRJEF',
        body: 'Estimados ' + datos['Razón social'] + ',\n\nRecibimos su solicitud de crédito N.º ' + num + '. Nuestro equipo revisará su información y le confirmará por escrito el cupo y el plazo aprobados.\n\nLe recordamos que las 3 primeras compras se realizan de contado; desde la 4.ª compra, previa aprobación, se puede otorgar crédito a 8, 15 o máximo 30 días.\n\nCorporación HRJEF - Tú lo pides, nosotros te lo llevamos\n' + CORREO_VENTAS,
        name: 'Corporación HRJEF', replyTo: CORREO_VENTAS });
    } catch (err) { console.error('Confirmación de crédito falló: ' + err); }
  }
  console.log('Solicitud de crédito guardada ' + num);
  return ContentService.createTextOutput(JSON.stringify({ ok: true, solicitud: num })).setMimeType(ContentService.MimeType.JSON);
}

// ===== Órdenes de compra a proveedores (pestañas "Compras" y "Proveedores" del panel) =====
var COL_PROV = ['Código', 'Razón social', 'RUC', 'Contacto', 'Correo', 'Teléfono', 'Dirección', 'Forma de pago', 'Creado'];
var COL_OCP = ['Fecha', 'OC', 'Estado', 'Código proveedor', 'Proveedor', 'RUC proveedor', 'Correo proveedor', 'Fecha de entrega',
  'Lugar de entrega', 'Forma de pago', 'Productos', 'Subtotal', 'IVA', 'Total', 'Observaciones', 'PDF', 'Enviada', 'Detalle (no editar)'];
var IVA_OC = 0.15;
var AVISO_PRECIOS_OC = 'Los precios de esta orden corresponden a los acordados en sus últimas facturas. Si existe un aumento de precio, por favor comuníquenoslo con 15 días de anticipación.';

function hojaSimple_(nombre, cols) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#e8eefc');
    sh.setFrozenRows(1);
  }
  return sh;
}
function filas_(sh, ncol) { var n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, ncol).getValues(); }

function provObj_(r) {
  return { codigo: String(r[0]), razon: String(r[1]), ruc: soloNumeros_(r[2]), contacto: String(r[3]), correo: String(r[4]),
    telefono: String(r[5]), direccion: String(r[6]), pago: String(r[7]) };
}
// Proveedores principales (tomados de sus facturas). Se cargan solos la primera vez, con códigos PRHRJ567020…
var PROVEEDORES_INICIALES = [
  ['THE TESALIA SPRINGS COMPANY S.A.', '1790005739001', 'Av. Maldonado S34-370 y Manglar Alto, frente a Confiteca, sector Guajaló, Quito'],
  ['ALIMENTOS DEL HUERTO S.A. HUERTOSA', '1791295161001', 'De los Arupos E9-50 y calle E9, barrio Cristianía (frente a Punto Química), Quito'],
  ['MEGA POPULAR S.C.C', '1793221037001', 'Av. La Prensa N52-27 y La Florida, Quito', 'facturacion@megalibreriapopular.com'],
  ['ECUAEMPAQUES S.A', '1791350529001', 'Isaac Albéniz E5-101 y El Morlán, Quito', 'rhidalgo@ecuaempaques.com'],
  ['CEVALLOS MYRIAM MAGDALENA', '1706515036001', 'Av. Carapungo OE9-20 y Calixto Muzo, Quito'],
  ['VALLEJO MOSCOSO ANDRES LEONARDO (DIST-DIAVMA)', '1721407987001', 'Calle OE7B N44-32 y Francisco de la Pita, Quito'],
  ['DISTRIBUIDORA PAUL CARRERA DISPC SAS', '1793201799001', 'Los Eucaliptos E4-60 y Av. Eloy Alfaro, Quito', '', 'Crédito 30 días'],
  ['TEXTILES PLANOS ANGOSTOS TEXPLAN', '1792041252001', 'Pasaje E3 N65-129 y Manuel Ambrosi, Quito', '', 'Crédito 8 días'],
  ['CORPORACION BUDAK S.A.', '1792348137001', 'Francisco de Orellana L-198 y Hernando de Magallanes, Conocoto, Quito', '', 'Contado (transferencia anticipada)']];
function cargarProveedoresIniciales_() {
  // Cada proveedor de la lista se carga una sola vez (si después lo borra, no vuelve a aparecer)
  var props = PropertiesService.getScriptProperties();
  var hechos = (props.getProperty('PROV_SEMBRADOS') || '').split(',');
  var faltan = PROVEEDORES_INICIALES.filter(function (p) { return hechos.indexOf(p[1]) < 0; });
  if (!faltan.length) return;
  var sh = hojaSimple_('Proveedores', COL_PROV), ya = {};
  filas_(sh, COL_PROV.length).forEach(function (r) { ya[soloNumeros_(r[2])] = 1; });
  faltan.forEach(function (p) {
    if (!ya[p[1]]) guardarProveedor({ razon: p[0], ruc: p[1], direccion: p[2], correo: p[3] || '', pago: p[4] || '' });
    hechos.push(p[1]);
  });
  props.setProperty('PROV_SEMBRADOS', hechos.filter(String).join(','));
}
function obtenerProveedores() {
  exigirDuena_();
  cargarProveedoresIniciales_();
  return filas_(hojaSimple_('Proveedores', COL_PROV), COL_PROV.length).filter(function (r) { return r[0]; }).map(provObj_);
}
var PRIMER_CODIGO_PROV = 20;
function formatoCodigoProv_(n) { return 'PRHRJ567' + String(n).padStart(3, '0'); }
/** Crea o actualiza un proveedor (lo encuentra por código o por RUC) y le asigna su código PRHRJ567… */
function guardarProveedor(p) {
  exigirDuena_();
  if (!String(p.razon || '').trim()) throw new Error('Escribe la razón social del proveedor.');
  var ruc = soloNumeros_(p.ruc);
  if (ruc.length !== 10 && ruc.length !== 13) throw new Error('El RUC del proveedor debe tener 13 números (o 10 si es cédula).');
  var sh = hojaSimple_('Proveedores', COL_PROV);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var fs = filas_(sh, COL_PROV.length), i = -1;
    fs.forEach(function (r, k) { if ((p.codigo && String(r[0]) === p.codigo) || soloNumeros_(r[2]) === ruc) { if (i < 0) i = k; } });
    var cod = i >= 0 ? String(fs[i][0]) : '';
    if (!/^PRHRJ567\d{3,}$/.test(cod)) {
      var max = PRIMER_CODIGO_PROV - 1;
      fs.forEach(function (r) { var m = String(r[0]).match(/^PRHRJ567(\d{3,})$/); if (m) max = Math.max(max, +m[1]); });
      cod = formatoCodigoProv_(max + 1);
    }
    var fila = [cod, txt_(p.razon, 150).toUpperCase(), "'" + ruc, txt_(p.contacto, 100),
      String(p.correo || '').trim().toLowerCase(), txt_(p.telefono, 40), txt_(p.direccion, 200), txt_(p.pago, 60), i < 0 ? new Date() : fs[i][8]];
    if (i < 0) sh.appendRow(fila); else sh.getRange(i + 2, 1, 1, fila.length).setValues([fila]);
    return cod;
  } finally { lock.releaseLock(); }
}

function datosEmpresa() {
  var p = PropertiesService.getScriptProperties();
  // Si aún no los guardó desde el panel, usa los datos que aparecen en sus facturas
  return { ruc: p.getProperty('EMPRESA_RUC') || '1793219165001', direccion: p.getProperty('EMPRESA_DIRECCION') || 'Leopoldo Arcos 3 y N54, Quito',
    telefono: p.getProperty('EMPRESA_TELEFONO') || '0963071265',
    firmaNombre: p.getProperty('EMPRESA_FIRMA_NOMBRE') || '', firmaCargo: p.getProperty('EMPRESA_FIRMA_CARGO') || 'Gerente General',
    tieneSello: !!p.getProperty('EMPRESA_SELLO_ID'), correoCompras: p.getProperty('EMPRESA_CORREO_COMPRAS') || '',
    aliasCompras: (function () { try { var c = (p.getProperty('EMPRESA_CORREO_COMPRAS') || '').toLowerCase(); return !!c && GmailApp.getAliases().map(function (x) { return String(x).toLowerCase(); }).indexOf(c) >= 0; } catch (e) { return false; } })() };
}
function guardarDatosEmpresa(d) {
  exigirDuena_();
  var p = PropertiesService.getScriptProperties();
  p.setProperty('EMPRESA_RUC', soloNumeros_(d.ruc)); p.setProperty('EMPRESA_DIRECCION', String(d.direccion || '').trim()); p.setProperty('EMPRESA_TELEFONO', String(d.telefono || '').trim());
  p.setProperty('EMPRESA_FIRMA_NOMBRE', String(d.firmaNombre || '').trim().toUpperCase()); p.setProperty('EMPRESA_FIRMA_CARGO', String(d.firmaCargo || '').trim());
  // Sello de la empresa: se guarda privado en su Drive (carpeta "OC a proveedores"), nunca en el código público
  if (d.sello && d.sello.datos) {
    var it = DriveApp.getFoldersByName('OC a proveedores'), carpeta = it.hasNext() ? it.next() : DriveApp.createFolder('OC a proveedores');
    var viejo = p.getProperty('EMPRESA_SELLO_ID');
    if (viejo) { try { DriveApp.getFileById(viejo).setTrashed(true); } catch (e) {} }
    var f = carpeta.createFile(Utilities.newBlob(Utilities.base64Decode(d.sello.datos), d.sello.tipo || 'image/jpeg', 'sello empresa.jpg'));
    p.setProperty('EMPRESA_SELLO_ID', f.getId());
  }
  if (d.quitarSello) p.deleteProperty('EMPRESA_SELLO_ID');
  if (d.correoCompras !== undefined) p.setProperty('EMPRESA_CORREO_COMPRAS', String(d.correoCompras || '').trim().toLowerCase());
  return datosEmpresa();
}

/** Todo lo que necesita la pestaña Compras: proveedores, productos, órdenes y últimos precios. */
function obtenerCompras() {
  exigirDuena_();
  var prods = filas_(hojaProductos_(), COL_PRODUCTOS.length + 1).filter(function (r) { return String(r[2]).trim(); })
    .map(function (r) { return { c: String(r[0]), g: String(r[1]), n: (String(r[7] || '').trim() || String(r[2]).trim()).toUpperCase(), i: String(r[6]).trim() === '' ? 15 : Number(r[6]) || 0 }; });
  var precios = {}, ocs = filas_(hojaSimple_('Órdenes de compra a proveedores', COL_OCP), COL_OCP.length).map(function (r, i) {
    var det = {}; try { det = JSON.parse(r[17] || '{}'); } catch (e) {}
    (det.lineas || []).forEach(function (l) { precios[l.c || l.n] = l.precio; precios[String(r[3]) + '|' + (l.c || l.n)] = l.precio; });   // queda el precio de la OC más reciente (general y por proveedor)
    return { fila: i + 2, fecha: r[0] instanceof Date ? r[0].getTime() : 0, oc: String(r[1]), estado: String(r[2]), codProv: String(r[3]), proveedor: String(r[4]),
      correo: String(r[6]), entrega: det.entrega || '', lugar: String(r[8]), pago: String(r[9]), productos: String(r[10]), total: Number(r[13]) || 0,
      obs: String(r[14]), pdf: String(r[15]), enviada: r[16] instanceof Date ? r[16].getTime() : 0, detalle: det };
  }).reverse();
  return { proveedores: obtenerProveedores(), productos: prods, ocs: ocs, precios: precios, preciosCompra: preciosCompra_(), empresa: datosEmpresa() };
}

function dinero_(n) { return '$' + (Math.round(n * 100) / 100).toFixed(2); }

/** Guarda (o actualiza si está en borrador) una OC y crea su PDF. */
function guardarOC(o) {
  exigirDuena_();
  if (o.proveedor) o.codProv = guardarProveedor(o.proveedor);   // crea o actualiza el proveedor desde la misma orden
  var prov = obtenerProveedores().filter(function (p) { return p.codigo === o.codProv; })[0];
  if (!prov) throw new Error('Elige un proveedor.');
  (o.lineas || []).forEach(function (l) { if (l.nuevo && String(l.nuevo.n || '').trim()) { var np = crearProductoCompra_(l.nuevo); l.c = np.c; l.n = np.n; l.iva = np.i; } });
  var lineas = (o.lineas || []).map(function (l) {
    var cant = Number(l.cant) || 0, precio = Math.round((Number(l.precio) || 0) * 10000) / 10000;
    return { c: String(l.c || ''), n: String(l.n || '').trim(), u: String(l.u || 'unidades'), cant: cant, precio: precio, total: Math.round(cant * precio * 100) / 100,
      iva: Number(l.iva) === 0 ? 0 : 15 };
  }).filter(function (l) { return l.n && l.cant > 0; });
  if (!lineas.length) throw new Error('Agrega al menos un producto con cantidad.');
  var subtotal = Math.round(lineas.reduce(function (s, l) { return s + l.total; }, 0) * 100) / 100;
  var sub0 = Math.round(lineas.reduce(function (s, l) { return s + (l.iva ? 0 : l.total); }, 0) * 100) / 100;
  var iva = Math.round((subtotal - sub0) * IVA_OC * 100) / 100, total = Math.round((subtotal + iva) * 100) / 100;
  var sh = hojaSimple_('Órdenes de compra a proveedores', COL_OCP);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  var filaN, num, fecha = new Date(), pdfViejo = '';
  try {
    var fs = filas_(sh, COL_OCP.length);
    if (o.oc) {
      fs.forEach(function (r, k) { if (String(r[1]) === o.oc) filaN = k + 2; });
      if (!filaN) throw new Error('No encontré la orden ' + o.oc);
      if (!/borrador/i.test(fs[filaN - 2][2])) throw new Error('La orden ' + o.oc + ' ya fue enviada; no se puede cambiar.');
      num = o.oc; fecha = fs[filaN - 2][0]; pdfViejo = String(fs[filaN - 2][15]);
    } else {
      var max = 0;
      fs.forEach(function (r) { var m = String(r[1]).match(/^OC-(\d+)$/); if (m) max = Math.max(max, +m[1]); });
      num = 'OC-' + String(max + 1).padStart(4, '0');
      sh.appendRow([fecha, num, 'Borrador']); filaN = sh.getLastRow();
    }
  } finally { lock.releaseLock(); }
  var det = { lineas: lineas, subtotal: subtotal, sub0: sub0, iva: iva, total: total, entrega: String(o.entrega || '') };
  var oc = { oc: num, fecha: fecha, prov: prov, entrega: String(o.entrega || ''), lugar: txt_(o.lugar, 200), pago: txt_(o.pago, 60), obs: txt_(o.obs, 500), det: det };
  var pdf = crearPdfOC_(oc);
  if (pdfViejo) { try { DriveApp.getFileById(idDrive_(pdfViejo)).setTrashed(true); } catch (e) {} }
  var fila = [fecha, num, 'Borrador', prov.codigo, prov.razon, prov.ruc ? "'" + prov.ruc : '', prov.correo, oc.entrega ? "'" + oc.entrega.split('-').reverse().join('/') : '', oc.lugar, oc.pago,
    lineas.map(function (l) { return l.cant + ' ' + l.u + ' - ' + l.n + (l.c ? ' [' + l.c + ']' : '') + ' a ' + dinero_(l.precio) + (l.iva === 0 ? ' (IVA 0%)' : ''); }).join(' | '),
    subtotal, iva, total, oc.obs, pdf.getUrl(), '', JSON.stringify(det)];
  sh.getRange(filaN, 1, 1, fila.length).setValues([fila]);
  return { oc: num, pdf: pdf.getUrl(), total: total };
}
function idDrive_(u) { var m = String(u).match(/[-\w]{25,}/); return m ? m[0] : ''; }

function crearPdfOC_(oc) {
  var e = datosEmpresa(), p = oc.prov, d = oc.det;
  var esc = function (v) { return String(v == null ? '' : v).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var logo = '';
  // Los logos van dentro del código (LOGOS_PDF) para no depender de internet; si faltan, se descargan de la página
  var img_ = function (f) {
    if (typeof LOGOS_PDF !== 'undefined' && LOGOS_PDF[f]) return LOGOS_PDF[f];
    try { return 'data:image/png;base64,' + Utilities.base64Encode(UrlFetchApp.fetch('https://ventashrjef.github.io/PEDIDOS/' + f).getContent()); }
    catch (err) { console.warn('No se pudo cargar ' + f + ': ' + err); return ''; } };
  logo = img_('logo.png');
  var marcas = ['heineken.png', 'amstel.png'].map(img_).filter(String).map(function (u) { return '<img src="' + u + '" style="height:42px;margin-left:8px">'; }).join('');
  var f = Utilities.formatDate(oc.fecha instanceof Date ? oc.fecha : new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
  var html = '<html><body style="font-family:Arial,sans-serif;font-size:11px;color:#18222f">' +
    '<table style="width:100%"><tr><td>' + (logo ? '<img src="' + logo + '" style="height:70px">' : '') + '</td>' +
    '<td style="text-align:right">' + (marcas ? '<div style="margin-bottom:6px">' + marcas + '</div>' : '') + '<div style="font-size:18px;font-weight:bold">ORDEN DE COMPRA</div><div style="font-size:15px">' + esc(oc.oc) + '</div><div>Fecha: ' + f + '</div></td></tr></table>' +
    '<p style="margin:8px 0"><b>CORPORACIÓN HRJEF S.A.S.</b>' + (e.ruc ? ' · RUC ' + esc(e.ruc) : '') + '<br>' + esc([e.direccion, e.telefono, e.correoCompras || CORREO_VENTAS].filter(String).join(' · ')) + '</p>' +
    '<table style="width:100%;border-collapse:collapse;margin:8px 0" cellpadding="5"><tr style="background:#e8eefc"><td colspan="2"><b>PROVEEDOR</b></td></tr>' +
    '<tr><td style="width:50%"><b>' + esc(p.razon) + '</b>' + (p.ruc ? '<br>RUC: ' + esc(p.ruc) : '') + (p.contacto ? '<br>Contacto: ' + esc(p.contacto) : '') + '</td>' +
    '<td>' + esc([p.telefono, p.correo].filter(String).join(' · ')) + (p.direccion ? '<br>' + esc(p.direccion) : '') + '</td></tr></table>' +
    '<table style="width:100%;border-collapse:collapse;margin:8px 0" cellpadding="5">' +
    '<tr><td><b>Fecha de entrega:</b> ' + esc(oc.entrega ? oc.entrega.split('-').reverse().join('/') : 'Por confirmar') + '</td><td><b>Forma de pago:</b> ' + esc(oc.pago || 'Por convenir') + '</td></tr>' +
    '<tr><td colspan="2"><b>Lugar de entrega:</b> ' + esc(oc.lugar || '') + '</td></tr></table>' +
    '<table style="width:100%;border-collapse:collapse" cellpadding="5" border="1" bordercolor="#d8dee7">' +
    '<tr style="background:#1f4fd1;color:#fff"><th>Código</th><th style="text-align:left">Descripción</th><th>Cantidad</th><th>Unidad</th><th>P. unitario</th><th>Total</th></tr>' +
    d.lineas.map(function (l) { return '<tr><td>' + esc(l.c) + '</td><td>' + esc(l.n) + '</td><td style="text-align:center">' + l.cant + '</td><td style="text-align:center">' + esc(l.u) +
      '</td><td style="text-align:right">' + dinero_(l.precio) + '</td><td style="text-align:right">' + dinero_(l.total) + (l.iva === 0 ? ' <small>(IVA 0%)</small>' : '') + '</td></tr>'; }).join('') +
    (d.sub0 ? '<tr><td colspan="5" style="text-align:right">Subtotal IVA 0%</td><td style="text-align:right">' + dinero_(d.sub0) + '</td></tr>' +
      '<tr><td colspan="5" style="text-align:right">Subtotal IVA 15%</td><td style="text-align:right">' + dinero_(d.subtotal - d.sub0) + '</td></tr>' : '') +
    '<tr><td colspan="5" style="text-align:right">Subtotal</td><td style="text-align:right">' + dinero_(d.subtotal) + '</td></tr>' +
    '<tr><td colspan="5" style="text-align:right">IVA ' + Math.round(IVA_OC * 100) + '%</td><td style="text-align:right">' + dinero_(d.iva) + '</td></tr>' +
    '<tr><td colspan="5" style="text-align:right"><b>TOTAL</b></td><td style="text-align:right"><b>' + dinero_(d.total) + '</b></td></tr></table>' +
    (oc.obs ? '<p><b>Observaciones:</b> ' + esc(oc.obs) + '</p>' : '') +
    '<p style="margin-top:14px;padding:8px 10px;border:1px solid #f0c36d;background:#fdf6e3"><b>Importante:</b> ' + AVISO_PRECIOS_OC + '</p>' +
    '<div style="margin-top:' + (selloPdf_() ? '16px' : '50px') + ';width:260px;text-align:center">' +
    (selloPdf_() ? '<img src="' + selloPdf_() + '" style="height:105px;display:block;margin:0 auto">' : '') +
    '_____________________________</div><p style="margin:2px 0 0">Autorizado por:' + (e.firmaNombre ? ' <b>' + esc(e.firmaNombre) + '</b>' : '') +
      (e.firmaCargo ? '<br>' + esc(e.firmaCargo) : '') + '<br>Corporación HRJEF S.A.S.</p>' +
    '<p style="color:#5d6b7c">Por favor, incluya el número ' + esc(oc.oc) + ' en su factura y guía de remisión.</p></body></html>';
  var it = DriveApp.getFoldersByName('OC a proveedores');
  var carpeta = it.hasNext() ? it.next() : DriveApp.createFolder('OC a proveedores');
  var blob = Utilities.newBlob(html, 'text/html', oc.oc + '.html').getAs('application/pdf').setName(oc.oc + ' - ' + p.razon + '.pdf');
  return carpeta.createFile(blob);
}

/** Envía la OC (ya revisada) al correo del proveedor con el PDF adjunto. */
function enviarOC(num) {
  exigirDuena_();
  var sh = hojaSimple_('Órdenes de compra a proveedores', COL_OCP), fs = filas_(sh, COL_OCP.length), k = -1;
  fs.forEach(function (r, i) { if (String(r[1]) === num) k = i; });
  if (k < 0) throw new Error('No encontré la orden ' + num);
  var r = fs[k], correo = String(r[6]).trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) throw new Error('El proveedor no tiene un correo válido. Edítalo en la pestaña Proveedores y vuelve a guardar la orden.');
  var pdf = DriveApp.getFileById(idDrive_(r[15])).getBlob();
  var entrega = r[7] instanceof Date ? Utilities.formatDate(r[7], Session.getScriptTimeZone(), 'dd/MM/yyyy') : (String(r[7]) || 'por confirmar');
  // Sale desde el correo de compras si está configurado como "Enviar como" en el Gmail de ventas@; si no, desde ventas@ con respuesta a compras
  var compras = datosEmpresa().correoCompras || CORREO_VENTAS;
  var cuerpo = 'Estimados ' + r[4] + ',\n\nAdjuntamos nuestra orden de compra ' + num + ' por un total de ' + dinero_(Number(r[13])) + ' (IVA incluido).\n' +
      'Fecha de entrega: ' + entrega + '\nLugar de entrega: ' + (r[8] || 'por confirmar') + '\nForma de pago: ' + (r[9] || 'por convenir') + '\n\n' +
      'Por favor, confírmenos la recepción de esta orden y la fecha de entrega, e incluya el número ' + num + ' en su factura.\n\nIMPORTANTE: ' + AVISO_PRECIOS_OC + '\n\nSaludos cordiales,\nCompras - Corporación HRJEF S.A.S.\n' + compras;
  var asunto = 'ORDEN DE COMPRA ' + num + ' - Corporación HRJEF S.A.S.';
  var alias = [];
  try { alias = GmailApp.getAliases().map(function (x) { return String(x).toLowerCase(); }); } catch (e) { console.warn('Alias: ' + e); }
  if (compras !== CORREO_VENTAS && alias.indexOf(compras.toLowerCase()) >= 0) {
    GmailApp.sendEmail(correo, asunto, cuerpo, { from: compras, name: 'Compras Corporación HRJEF', replyTo: compras, attachments: [pdf] });
  } else {
    MailApp.sendEmail({ to: correo, subject: asunto, body: cuerpo, attachments: [pdf], name: 'Compras Corporación HRJEF', replyTo: compras });
  }
  sh.getRange(k + 2, 3).setValue('Enviada');
  sh.getRange(k + 2, 17).setValue(new Date());
  return true;
}
function estadoOC(num, estado) {
  exigirDuena_();
  if (['Recibida', 'Anulada', 'Enviada'].indexOf(estado) < 0) throw new Error('Estado no válido');
  var sh = hojaSimple_('Órdenes de compra a proveedores', COL_OCP), fs = filas_(sh, COL_OCP.length);
  for (var i = 0; i < fs.length; i++) if (String(fs[i][1]) === num) { sh.getRange(i + 2, 3).setValue(estado); return true; }
  throw new Error('No encontré la orden ' + num);
}


// ===== Compras desde la app (compras.html): protegido con clave =====
function hashClave_(clave) {
  var p = PropertiesService.getScriptProperties(), sal = p.getProperty('CLAVE_SAL');
  if (!sal) { sal = Utilities.getUuid(); p.setProperty('CLAVE_SAL', sal); }
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + '|' + String(clave), Utilities.Charset.UTF_8));
}
function menuClaveCompras() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Clave de Compras', 'Escriba la clave para entrar a Compras y Proveedores desde la app (mínimo 8 caracteres, letras y números). No la comparta.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var c = r.getResponseText().trim();
  if (c.length < 8) { ui.alert('La clave debe tener al menos 8 caracteres. No se cambió.'); return; }
  PropertiesService.getScriptProperties().setProperty('CLAVE_COMPRAS', hashClave_(c));
  CacheService.getScriptCache().remove('clave_fallos');
  ui.alert('Listo. Esa es su clave para entrar a Compras desde la app. Si la olvida, póngala de nuevo desde este menú.');
}
var ACCIONES_COMPRAS = { obtenerCompras: obtenerCompras, guardarProveedor: guardarProveedor, guardarOC: guardarOC,
  enviarOC: enviarOC, estadoOC: estadoOC, guardarDatosEmpresa: guardarDatosEmpresa, pdfOC: pdfOC };
function responderCompras_(d) {
  var json = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  var cache = CacheService.getScriptCache(), fallos = Number(cache.get('clave_fallos')) || 0;
  if (fallos >= 5) return json({ ok: false, clave: true, error: 'Demasiados intentos con clave incorrecta. Espere 15 minutos.' });
  var guardada = PropertiesService.getScriptProperties().getProperty('CLAVE_COMPRAS');
  if (!guardada) return json({ ok: false, clave: true, error: 'Todavía no hay clave. Póngala en la hoja: menú Pedidos → Poner clave de Compras para la app.' });
  if (!d.clave || hashClave_(d.clave) !== guardada) {
    cache.put('clave_fallos', String(fallos + 1), 900);
    Utilities.sleep(800);
    return json({ ok: false, clave: true, error: 'Clave incorrecta.' });
  }
  var f = ACCIONES_COMPRAS.hasOwnProperty(d.accion) ? ACCIONES_COMPRAS[d.accion] : null;
  if (!f) return json({ ok: false, error: 'Acción no permitida' });
  CLAVE_OK_ = true;
  try { return json({ ok: true, v: f.apply(null, Array.isArray(d.args) ? d.args : []) }); }
  catch (err) { return json({ ok: false, error: String(err.message || err) }); }
  finally { CLAVE_OK_ = false; }
}
/** PDF de una OC en base64 (para verlo desde la app sin entrar a Drive). */
function pdfOC(num) {
  exigirDuena_();
  var fs = filas_(hojaSimple_('Órdenes de compra a proveedores', COL_OCP), COL_OCP.length);
  for (var i = 0; i < fs.length; i++) if (String(fs[i][1]) === num) {
    var b = DriveApp.getFileById(idDrive_(fs[i][15])).getBlob();
    return { nombre: num + ' - ' + fs[i][4] + '.pdf', datos: Utilities.base64Encode(b.getBytes()) };
  }
  throw new Error('No encontré la orden ' + num);
}


// ===== Precios de compra por proveedor (pestaña "Precios de compra", solo en su hoja; nunca en la página pública) =====
var COL_PRECIOS = ['RUC proveedor', 'Proveedor', 'Código producto', 'Producto', 'Precio de compra sin IVA', 'Factura / fecha'];
/** { RUC: { código: precio } } para sugerir el precio en la orden de compra. */
function preciosCompra_() {
  var out = {};
  filas_(hojaSimple_('Precios de compra', COL_PRECIOS), COL_PRECIOS.length).forEach(function (r) {
    var ruc = soloNumeros_(r[0]), c = String(r[2]).trim().toUpperCase(), v = Number(String(r[4]).replace(',', '.'));
    if (ruc && c && v > 0) (out[ruc] = out[ruc] || {})[c] = v;
  });
  return out;
}

var SELLO_CACHE_;
function selloPdf_() {
  if (SELLO_CACHE_ !== undefined) return SELLO_CACHE_;
  SELLO_CACHE_ = '';
  var id = PropertiesService.getScriptProperties().getProperty('EMPRESA_SELLO_ID');
  if (id) { try { var b = DriveApp.getFileById(id).getBlob(); SELLO_CACHE_ = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); } catch (e) { console.warn('Sello: ' + e); } }
  return SELLO_CACHE_;
}

/** Crea un producto desde una orden de compra (queda "Disponible: NO" para que no salga en la página de ventas). Si ya existe con ese nombre, usa ese. */
var PREFIJOS_CAT = { 'cervezas': 'CER', 'limpieza': 'LIM', 'suministros de oficina': 'OFI', 'alimentos': 'ALI', 'servicios': 'SER', 'bebidas': 'BEB' };
function crearProductoCompra_(p) {
  var nombre = String(p.n || '').trim().toUpperCase().slice(0, 150), cat = String(p.g || 'Otros').trim(), iva = Number(p.i) === 0 ? 0 : 15;
  var sh = hojaProductos_(), n = sh.getLastRow();
  var filas = n > 1 ? sh.getRange(2, 1, n - 1, COL_PRODUCTOS.length).getValues() : [];
  for (var i = 0; i < filas.length; i++) if (String(filas[i][2]).trim().toUpperCase() === nombre) return { c: String(filas[i][0]), n: nombre, i: String(filas[i][6]) === '0' ? 0 : 15 };
  var pre = PREFIJOS_CAT[cat.toLowerCase()] || cat.normalize('NFD').replace(/[^A-Za-z]/g, '').slice(0, 3).toUpperCase() || 'OTR';
  var max = 0;
  filas.forEach(function (r) { var m = String(r[0]).match(new RegExp('^' + pre + '(\\d+)$')); if (m) max = Math.max(max, +m[1]); });
  var codigo = pre + String(max + 1).padStart(3, '0');
  sh.appendRow([codigo, cat, txt_(nombre, 150), 'NO', '', '', iva]);
  return { c: codigo, n: nombre, i: iva };
}

// Logos para el PDF de las órdenes de compra
var LOGOS_PDF = {"logo.png": "data:image/jpeg;base64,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", "heineken.png": "data:image/jpeg;base64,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", "amstel.png": "data:image/jpeg;base64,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"};

// Lista inicial para crear la hoja Productos (solo se usa la primera vez)
var CATALOGO_INICIAL = [{"c": "CER001", "n": "CERVEZA HEINEKEN LATA 269 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER002", "n": "CERVEZA AMSTEL LATA 269 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER003", "n": "CERVEZA HEINEKEN LATA 355 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER004", "n": "CERVEZA AMSTEL LATA 355 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER005", "n": "CERVEZA HEINEKEN BOTELLA 330 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER006", "n": "CERVEZA AMSTEL BOTELLA 330 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER007", "n": "CERVEZA HEINEKEN BOTELLA 600 ML (JABA DE 12 UNIDADES)", "v": 0, "g": "Cervezas"}, {"c": "CER008", "n": "CERVEZA AMSTEL BOTELLA 600 ML (JABA DE 12 UNIDADES)", "v": 0, "g": "Cervezas"}, {"c": "BEB001", "n": "AGUA MINERAL GÜITIG 1500 ML PET (PAQUETE DE 12 UNIDADES)", "v": 0, "g": "Bebidas"}, {"c": "LIM001", "n": "CLORO DESINFECTANTE CHECK GALÓN", "v": 0, "g": "Limpieza"}, {"c": "LIM002", "n": "DESINFECTANTE LÍQUIDO ESTRELLA VARIAS FRAGANCIAS GALÓN", "v": 0, "g": "Limpieza"}, {"c": "LIM003", "n": "ESCOBA PLÁSTICA CERDA DURA", "v": 0, "g": "Limpieza"}, {"c": "LIM004", "n": "ESCOBA CERDA SUAVE", "v": 0, "g": "Limpieza"}, {"c": "LIM005", "n": "ESTROPAJO DE BRONCE", "v": 0, "g": "Limpieza"}, {"c": "LIM006", "n": "FIBRA VERDE ESTRELLA 10 X 15 CM (UNIDAD)", "v": 0, "g": "Limpieza"}, {"c": "LIM007", "n": "FUNDA DE BASURA NEGRA INDUSTRIAL 35\" X 47\"", "v": 0, "g": "Limpieza"}, {"c": "LIM008", "n": "FUNDA NATURAL EN ROLLO 9 X 14 (100 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM009", "n": "FUNDA DE BASURA NEGRA 23 X 20 ALTA DENSIDAD (PAQUETE 10 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM010", "n": "FUNDA DE BASURA NEGRA CEBRA EN ROLLO 23 X 20 ALTA DENSIDAD (20 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM011", "n": "FUNDA DE BASURA NEGRA 39 1/2 X 55 (PAQUETE DE 10)", "v": 0, "g": "Limpieza"}, {"c": "LIM012", "n": "GUANTE DOMÉSTICO TALLA 7 1/2", "v": 0, "g": "Limpieza"}, {"c": "LIM013", "n": "GUANTES DE LÁTEX (CAJA 100 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM014", "n": "JABÓN LÍQUIDO ANTIBACTERIAL CLEAN AROMA ALMENDRAS", "v": 0, "g": "Limpieza"}, {"c": "LIM015", "n": "MASCARILLAS DESECHABLES (CAJA 50 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM016", "n": "PAPEL HIGIÉNICO INDUSTRIAL ROLLO 250 M", "v": 0, "g": "Limpieza"}, {"c": "LIM017", "n": "PAÑITOS HÚMEDOS (PAQUETE)", "v": 0, "g": "Limpieza"}, {"c": "LIM018", "n": "LIMPIÓN INDUSTRIAL ROLLO 600 M", "v": 0, "g": "Limpieza"}, {"c": "LIM019", "n": "PAÑO WYPALL BLANCO (PAQUETE 80 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM020", "n": "ESTROPAJO PLATA ESTRELLA (UNIDAD)", "v": 0, "g": "Limpieza"}, {"c": "LIM021", "n": "JABÓN LÍQUIDO ANTIBACTERIAL 1000 ML", "v": 0, "g": "Limpieza"}, {"c": "LIM022", "n": "COFIAS DESECHABLES (PAQUETE)", "v": 0, "g": "Limpieza"}, {"c": "LIM023", "n": "LIMPIÓN INDUSTRIAL ROLLO 550 M COLOR KRAFT", "v": 0, "g": "Limpieza"}, {"c": "OFI001", "n": "ARCHIVADOR TAMAÑO OFICIO LOMO 8 CM COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI002", "n": "ARCHIVADOR TAMAÑO TELEGRAMA LOMO 8 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI003", "n": "CAJA ARCHIVADORA DE CARTÓN N.º 15 CON TAPA KRAFT", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI004", "n": "GRAPAS ESTÁNDAR (CAJA)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI005", "n": "CALCULADORA SUMADORA 12 DÍGITOS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI006", "n": "CINTA DECORATIVA 403 ROJA 3 CM X 45 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI007", "n": "CINTA DECORATIVA 408 ROSADA 3 CM X 45 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI008", "n": "CINTA DE EMBALAJE 48 MM X 80 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI009", "n": "CINTA DE RASO N.º 9 VERDE NAVIDAD 50 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI010", "n": "CINTA ADHESIVA TRANSPARENTE JEFF 18 MM X 36 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI011", "n": "PAPEL CONTAC TRANSPARENTE BESTER ROLLO 3 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI012", "n": "CUADERNO UNIVERSITARIO EXPERTO 100 HOJAS LÍNEAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI013", "n": "CUADERNO UNIVERSITARIO EXPERTO 100 HOJAS CUADROS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI014", "n": "ESFERO DE GEL AZUL", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI015", "n": "ESFERO DE GEL ROJO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI016", "n": "ESFERO DE GEL VARIOS COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI017", "n": "ETIQUETAS ADHESIVAS REDONDAS FÉNIX T-30 1,6 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI018", "n": "GRAPADORA METÁLICA MEDIANA", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI019", "n": "RESMA DE PAPEL BOND TAMAÑO A4 75 G (500 HOJAS)", "v": 0, "g": "Suministros de oficina", "i": 0}, {"c": "OFI020", "n": "MARCADOR CREATIVE TINTA LÍQUIDA NEGRO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI021", "n": "NOTAS ADHESIVAS MEMOTIP 2 X 2 VARIOS COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI022", "n": "MOUSE PAD CON APOYA MUÑECAS DE GEL", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI023", "n": "PAPEL ADHESIVO BLANCO TAMAÑO A4 (PAQUETE 10 HOJAS)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI024", "n": "PAPEL CONTINUO BOND 9 1/2 X 11 (CAJA 1400 HOJAS)", "v": 0, "g": "Suministros de oficina", "i": 0}, {"c": "OFI025", "n": "RESMA DE PAPEL PERIÓDICO 65 X 90 CM 48 G (500 HOJAS)", "v": 0, "g": "Suministros de oficina", "i": 0}, {"c": "OFI026", "n": "BANDEJA PAPELERA METÁLICA TIPO MALLA 2 NIVELES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI027", "n": "REGLA 20 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI028", "n": "ROLLO DE PAPEL TÉRMICO 75 G X 80 M (NÚCLEO 1,6)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI029", "n": "ROLLO DE PAPEL TÉRMICO 55 MM X 70 M 55 G", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI030", "n": "ROLLO DE PAPEL TÉRMICO 79 MM X 80 M 80 G", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI031", "n": "SACAPUNTAS METÁLICO PEQUEÑO 1 SERVICIO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI032", "n": "SEPARADORES PLÁSTICOS TAMAÑO A4 NUMERADOS 1-12 MULTICOLOR", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI033", "n": "SEPARADORES PLÁSTICOS TAMAÑO A4 12 MESES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI034", "n": "TABLET I7 PRO MAX 16 GB RAM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI035", "n": "TINTA EPSON 534 NEGRA", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI036", "n": "TINTA EPSON 664 NEGRA", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI037", "n": "ETIQUETAS ADHESIVAS PARA PRECIOS", "v": 0, "g": "Suministros de oficina"}, {"c": "ALI001", "n": "TORTAS", "v": 0, "g": "Alimentos"}, {"c": "ALI002", "n": "PULPA DE FRUTA NUOVA GUANÁBANA 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "ALI003", "n": "PULPA DE FRUTA NUOVA MANGO 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "ALI004", "n": "PULPA DE FRUTA NUOVA MARACUYÁ 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "ALI005", "n": "PULPA DE FRUTA NUOVA NARANJILLA 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "ALI006", "n": "PULPA DE FRUTA NUOVA PIÑA 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "ALI007", "n": "PULPA DE FRUTA NUOVA TOMATE DE ÁRBOL 100 G (FUNDA)", "v": 0, "g": "Alimentos"}, {"c": "SER001", "n": "SERVICIO DE TRANSPORTE", "v": 0, "g": "Servicios"}];

var PANEL_HTML = "<!doctype html><html lang=\"es\"><head><meta charset=\"utf-8\">\n<style>\n:root{--bg:#f3f5f8;--paper:#fff;--ink:#18222f;--muted:#5d6b7c;--line:#d8dee7;--accent:#1f4fd1;--accent-soft:#e6ecfb;--ok:#1d7a4a;--ok-soft:#e2f3ea;--warn:#a35c00;--warn-soft:#fdf0dc;--bad:#b42318}\n@media (prefers-color-scheme:dark){:root{--bg:#0f141b;--paper:#171e28;--ink:#e7ecf3;--muted:#97a3b3;--line:#2a3442;--accent:#7aa2ff;--accent-soft:#1c2a47;--ok:#5fd19a;--ok-soft:#173528;--warn:#f2b156;--warn-soft:#3a2a12;--bad:#ff8a80;color-scheme:dark}}\n*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,\"Segoe UI\",Roboto,sans-serif}\n[hidden]{display:none!important}\n.wrap{max-width:780px;margin:0 auto;padding:20px 16px 48px;display:flex;flex-direction:column;gap:14px}\nh1{margin:0;font-size:1.6rem}h2{margin:0;font-size:1.1rem}.sub{margin:0;color:var(--muted);font-size:.9rem}\n.tabs{display:flex;gap:6px;background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:4px}\n.tabs{flex-wrap:wrap}.tabs button{flex:1 1 22%;border:0;background:none;padding:10px 8px;border-radius:9px;font:600 .95rem system-ui,sans-serif;color:var(--muted);cursor:pointer}\n.tabs button[aria-selected=true]{background:var(--accent-soft);color:var(--accent)}\n.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}\n.chip{border:1px solid var(--line);background:var(--paper);color:var(--ink);border-radius:999px;padding:7px 13px;font:inherit;font-size:.88rem;cursor:pointer}\n.chip[aria-pressed=true]{background:var(--ink);color:var(--paper);border-color:var(--ink)}\ninput,select{font:inherit;font-size:16px;padding:9px 11px;border:1px solid var(--line);border-radius:9px;background:var(--paper);color:var(--ink);width:100%;min-width:0}\ninput[type=search]{flex:1;min-width:160px;width:auto}\n.btn{border:0;border-radius:10px;padding:10px 16px;font:600 .95rem system-ui,sans-serif;cursor:pointer;background:var(--accent);color:#fff}\n@media (prefers-color-scheme:dark){.btn{color:#0f141b}}\n.btn.sec{background:none;color:var(--accent);border:1px solid var(--accent)}\n.card,.order,.cli{background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;gap:6px}\n.order{border-left:5px solid var(--warn)}.order.proceso{border-left-color:var(--accent)}.order.atendido{border-left-color:var(--ok);opacity:.85}\n.top{display:flex;flex-wrap:wrap;justify-content:space-between;gap:6px;align-items:baseline}.who{font-weight:600}\n.meta{color:var(--muted);font-size:.86rem;display:flex;flex-wrap:wrap;gap:2px 14px}.code{font-family:ui-monospace,Menlo,monospace}\n.pill{font-size:.72rem;font-weight:700;letter-spacing:.05em;text-transform:uppercase;padding:3px 9px;border-radius:999px;background:var(--warn-soft);color:var(--warn)}\n.pill.proceso{background:var(--accent-soft);color:var(--accent)}.pill.atendido,.pill.cr{background:var(--ok-soft);color:var(--ok)}.pill.nocr{background:var(--bg);color:var(--muted)}\n.pend{color:var(--warn);font-weight:600}.okc{color:var(--ok);font-weight:600}\n.acts button.aut{background:var(--ok-soft);color:var(--ok);border-color:var(--ok);font-weight:600}\nul{margin:0;padding-left:18px}.acts{display:flex;flex-wrap:wrap;gap:6px}\n.acts button{border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:8px;padding:6px 10px;font:inherit;font-size:.85rem;cursor:pointer}\n.list{display:flex;flex-direction:column;gap:10px}\n.empty{color:var(--muted);text-align:center;padding:28px 12px;border:1px dashed var(--line);border-radius:12px}\n.err{color:var(--bad)}.okmsg{color:var(--ok)}\n.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}@media (max-width:560px){.grid{grid-template-columns:1fr}}\n.lin{display:grid;grid-template-columns:1fr 90px 110px 90px 34px;gap:6px;align-items:center;padding:8px 0;border-bottom:1px solid var(--line)}\n.lin .x{border:1px solid var(--line);background:var(--bg);border-radius:8px;height:38px;cursor:pointer;color:var(--bad)}\n.lin .nuevo{grid-column:1/-1;display:grid;grid-template-columns:1fr 170px 90px;gap:6px;background:var(--accent-soft);padding:8px;border-radius:9px}@media (max-width:560px){.lin .nuevo{grid-template-columns:1fr 1fr}.lin .nuevo .nn{grid-column:1/-1}}\n.lin .tt{text-align:right;font-variant-numeric:tabular-nums}.lin small{grid-column:1/-1;color:var(--muted);font-size:.78rem;margin-top:-4px}\n@media (max-width:560px){.lin{grid-template-columns:1fr 1fr 1fr 34px}.lin select{grid-column:1/-1}.lin .tt{grid-column:3}}\n.tot{display:grid;grid-template-columns:1fr auto;gap:2px 18px;justify-content:end;text-align:right;font-variant-numeric:tabular-nums}.tot b{font-size:1.05rem}\n.order.Borrador{border-left-color:var(--muted)}.order.Enviada{border-left-color:var(--accent)}.order.Recibida{border-left-color:var(--ok)}.order.Anulada{opacity:.6;border-left-color:var(--bad)}\n.pill.Borrador{background:var(--bg);color:var(--muted)}.pill.Enviada{background:var(--accent-soft);color:var(--accent)}.pill.Recibida{background:var(--ok-soft);color:var(--ok)}.pill.Anulada{background:var(--bg);color:var(--bad)}\n.acts a{border:1px solid var(--line);background:var(--bg);color:var(--accent);border-radius:8px;padding:6px 10px;font-size:.85rem;text-decoration:none}\n.acts button.send{background:var(--accent);color:#fff;border-color:var(--accent);font-weight:600}\ntextarea{font:inherit;font-size:16px;padding:9px 11px;border:1px solid var(--line);border-radius:9px;background:var(--paper);color:var(--ink);width:100%;min-height:60px}\nlabel{display:flex;flex-direction:column;gap:4px;font-weight:600;font-size:.85rem}\n</style></head><body><div class=\"wrap\">\n<div><h1>Panel de pedidos</h1><p class=\"sub\" id=\"upd\">Cargando…</p></div>\n<nav class=\"tabs\"><button id=\"t-ped\" aria-selected=\"true\">Pedidos</button><button id=\"t-cli\" aria-selected=\"false\">Clientes</button><button id=\"t-com\" aria-selected=\"false\">Compras</button><button id=\"t-prv\" aria-selected=\"false\">Proveedores</button></nav>\n\n<section id=\"v-ped\">\n  <div class=\"bar\" id=\"filtros\" style=\"margin-bottom:10px\"></div>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"q\" placeholder=\"Buscar cliente, RUC, producto o número\"><button class=\"chip\" id=\"recargar\">Actualizar</button></div>\n  <div class=\"list\" id=\"lista\"></div>\n</section>\n\n<section id=\"v-cli\" hidden>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"qc\" placeholder=\"Buscar por RUC, código o razón social\"><button class=\"btn\" id=\"nuevo-cli\">+ Nuevo cliente</button></div>\n  <form class=\"card\" id=\"f-cli\" hidden style=\"margin-bottom:12px\">\n    <h2 id=\"f-titulo\">Nuevo cliente</h2>\n    <div class=\"grid\">\n      <label>RUC o cédula<input id=\"c-ruc\" inputmode=\"numeric\" maxlength=\"13\" required></label>\n      <label>Razón social<input id=\"c-razon\" required></label>\n      <label>Teléfono / WhatsApp<input id=\"c-tel\" type=\"tel\"></label>\n      <label>Ciudad<input id=\"c-ciudad\"></label>\n      <label>Dirección de entrega<input id=\"c-entrega\"></label>\n      <label>Correo para la factura electrónica<input id=\"c-correo\" type=\"email\"></label>\n      <label>Crédito autorizado<select id=\"c-credito\"><option>No</option><option>8 días</option><option>15 días</option><option>30 días</option></select></label>\n    </div>\n    <p class=\"sub\" id=\"f-msg\"></p>\n    <div class=\"bar\"><button class=\"btn\" type=\"submit\" id=\"c-guardar\">Guardar cliente</button><button class=\"btn sec\" type=\"button\" id=\"c-cancelar\">Cancelar</button></div>\n  </form>\n  <div class=\"list\" id=\"lista-cli\"></div>\n</section>\n\n<section id=\"v-com\" hidden>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"qo\" placeholder=\"Buscar OC, proveedor o producto\"><button class=\"btn\" id=\"nueva-oc\">+ Nueva orden de compra</button></div>\n  <form class=\"card\" id=\"f-oc\" hidden style=\"margin-bottom:12px\" novalidate>\n    <h2 id=\"o-titulo\">Nueva orden de compra</h2><p class=\"sub\" style=\"margin:-4px 0 0\">Proveedor nuevo o existente: escriba su RUC.</p>\n    <div class=\"grid\">\n      <label style=\"grid-column:1/-1\">RUC del proveedor<input id=\"o-ruc\" inputmode=\"numeric\" maxlength=\"13\" list=\"o-rucs\" placeholder=\"Escriba el RUC (o elija de la lista)\" autocomplete=\"off\"><datalist id=\"o-rucs\"></datalist></label>\n      <p class=\"sub\" id=\"o-provinfo\" style=\"grid-column:1/-1;margin:-4px 0 0\"></p>\n      <label>Razón social del proveedor<input id=\"o-razon\"></label>\n      <label>Persona de contacto <small>(opcional)</small><input id=\"o-contacto\"></label>\n      <label>Correo (aquí se envía la OC)<input id=\"o-correo\" type=\"email\"></label>\n      <label>Teléfono <small>(opcional)</small><input id=\"o-tel\" type=\"tel\"></label>\n      <label style=\"grid-column:1/-1\">Dirección del proveedor <small>(opcional)</small><input id=\"o-dir\"></label>\n      <label>Forma de pago<select id=\"o-pago\"><option>Contado</option><option>Crédito 8 días</option><option>Crédito 15 días</option><option>Crédito 30 días</option><option>Crédito 45 días</option><option>Crédito 60 días</option><option>Transferencia anticipada</option></select></label>\n      <label>Fecha de entrega<input id=\"o-entrega\" type=\"date\"></label>\n      <label>Lugar de entrega<input id=\"o-lugar\" placeholder=\"Dirección de su bodega u oficina\"></label>\n    </div>\n    <div><h2 style=\"font-size:1rem;margin-top:6px\">Productos <small class=\"sub\">(precios sin IVA)</small></h2><div id=\"o-lineas\"></div>\n    <button type=\"button\" class=\"btn sec\" id=\"o-add\" style=\"margin-top:8px\">+ Agregar producto</button></div>\n    <div class=\"tot\"><span>Subtotal</span><span id=\"o-sub\">$0.00</span><span>IVA</span><span id=\"o-iva\">$0.00</span><b>Total</b><b id=\"o-tot\">$0.00</b></div>\n    <label>Observaciones <textarea id=\"o-obs\"></textarea></label>\n    <p class=\"sub\" id=\"o-msg\"></p>\n    <div class=\"bar\"><button class=\"btn\" type=\"submit\" id=\"o-guardar\">Guardar y ver PDF</button><button class=\"btn sec\" type=\"button\" id=\"o-cancelar\">Cancelar</button></div>\n  </form>\n  <details class=\"card\" id=\"empresa\" style=\"margin-bottom:12px\"><summary style=\"cursor:pointer;font-weight:600\">Datos de mi empresa y firma en el PDF</summary>\n    <div class=\"grid\" style=\"margin-top:8px\"><label>RUC de Corporación HRJEF<input id=\"e-ruc\" inputmode=\"numeric\" maxlength=\"13\"></label><label>Teléfono<input id=\"e-tel\"></label><label style=\"grid-column:1/-1\">Dirección<input id=\"e-dir\"></label><label>Autorizado por (nombre)<input id=\"e-fn\"></label><label>Cargo<input id=\"e-fc\" placeholder=\"Gerente General\"></label><label style=\"grid-column:1/-1\">Correo de compras (las OC salen de aquí) <small id=\"e-cc-st\"></small><input id=\"e-cc\" type=\"email\" placeholder=\"compras@corporacionhrjef.org\"></label><label style=\"grid-column:1/-1\">Sello de la empresa (imagen) <small id=\"e-sello-st\"></small><input id=\"e-sello\" type=\"file\" accept=\"image/*\"></label></div>\n    <div class=\"bar\" style=\"margin-top:8px\"><button class=\"btn sec\" type=\"button\" id=\"e-guardar\">Guardar datos</button><span class=\"sub\" id=\"e-msg\"></span></div></details>\n  <div class=\"list\" id=\"lista-oc\"></div>\n</section>\n\n<section id=\"v-prv\" hidden>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"qp\" placeholder=\"Buscar proveedor o RUC\"><button class=\"btn\" id=\"nuevo-prv\">+ Nuevo proveedor</button></div>\n  <form class=\"card\" id=\"f-prv\" hidden style=\"margin-bottom:12px\">\n    <h2 id=\"p-titulo\">Nuevo proveedor</h2>\n    <div class=\"grid\">\n      <label>Razón social<input id=\"p-razon\" required></label>\n      <label>RUC<input id=\"p-ruc\" inputmode=\"numeric\" maxlength=\"13\" required></label>\n      <label>Persona de contacto<input id=\"p-contacto\"></label>\n      <label>Correo (aquí se envían las OC)<input id=\"p-correo\" type=\"email\"></label>\n      <label>Teléfono<input id=\"p-tel\" type=\"tel\"></label>\n      <label>Forma de pago habitual<select id=\"p-pago\"><option>Contado</option><option>Crédito 8 días</option><option>Crédito 15 días</option><option>Crédito 30 días</option><option>Crédito 45 días</option><option>Crédito 60 días</option><option>Transferencia anticipada</option></select></label>\n      <label style=\"grid-column:1/-1\">Dirección<input id=\"p-dir\"></label>\n    </div>\n    <p class=\"sub\" id=\"p-msg\"></p>\n    <div class=\"bar\"><button class=\"btn\" type=\"submit\" id=\"p-guardar\">Guardar proveedor</button><button class=\"btn sec\" type=\"button\" id=\"p-cancelar\">Cancelar</button></div>\n  </form>\n  <div class=\"list\" id=\"lista-prv\"></div>\n</section>\n</div>\n<script>\nvar EST={pendiente:\"Pendiente\",proceso:\"En proceso\",atendido:\"Atendido\"};var datos=[],clientes=[],filtro=\"pendiente\";\nfunction $(s){return document.querySelector(s)}\nfunction esc(v){return String(v==null?\"\":v).replace(/[&<>\"']/g,function(c){return{\"&\":\"&amp;\",\"<\":\"&lt;\",\">\":\"&gt;\",'\"':\"&quot;\",\"'\":\"&#39;\"}[c]})}\nfunction fecha(ms){return ms?new Date(ms).toLocaleString(\"es\",{day:\"numeric\",month:\"short\",hour:\"2-digit\",minute:\"2-digit\"}):\"\"}\nfunction estado(t,cls){$(\"#upd\").innerHTML=cls?\"<span class=\"+cls+\">\"+esc(t)+\"</span>\":esc(t)}\nfunction vista(v){[\"ped\",\"cli\",\"com\",\"prv\"].forEach(function(k){$(\"#t-\"+k).setAttribute(\"aria-selected\",v===k);$(\"#v-\"+k).hidden=v!==k});if(v===\"cli\")cargarClientes();if(v===\"com\"||v===\"prv\")cargarCompras()}\n[\"ped\",\"cli\",\"com\",\"prv\"].forEach(function(k){$(\"#t-\"+k).onclick=function(){vista(k)}});\n\n/* ---------- Pedidos ---------- */\nfunction cargar(){estado(\"Actualizando…\");google.script.run.withSuccessHandler(function(d){datos=d;pintar();estado(\"Actualizado \"+new Date().toLocaleTimeString(\"es\",{hour:\"2-digit\",minute:\"2-digit\"})+\". Se actualiza solo cada minuto.\")}).withFailureHandler(function(e){estado(\"No se pudo cargar: \"+e.message,\"err\")}).obtenerPedidos()}\nfunction pintar(){var q=$(\"#q\").value.trim().toLowerCase();\n var cuenta=function(k){return datos.filter(function(o){return o.estado===k}).length};\n var f=[[\"pendiente\",\"Pendientes\"],[\"proceso\",\"En proceso\"],[\"atendido\",\"Atendidos\"],[\"todos\",\"Todos\"]];\n $(\"#filtros\").innerHTML=f.map(function(x){return '<button class=\"chip\" data-f=\"'+x[0]+'\" aria-pressed=\"'+(filtro===x[0])+'\">'+x[1]+' <b>'+(x[0]===\"todos\"?datos.length:cuenta(x[0]))+'</b></button>'}).join(\"\");\n var vis=datos.filter(function(o){return (filtro===\"todos\"||o.estado===filtro)&&(!q||[o.pedido,o.negocio,o.productos,o.ciudad,o.cliente,o.ruc,o.razon].join(\" \").toLowerCase().indexOf(q)>=0)});\n $(\"#lista\").innerHTML=vis.length?vis.map(function(o){\n  var items=o.productos.split(\" | \").map(function(p){return \"<li>\"+esc(p).replace(/https:\\/\\/[^\\s<\"]+/g,function(u){return '<a href=\"'+u+'\" target=\"_blank\" rel=\"noopener\">Abrir PDF</a>'})+\"</li>\"}).join(\"\");\n  var acts=Object.keys(EST).filter(function(k){return k!==o.estado}).map(function(k){return '<button data-fila=\"'+o.fila+'\" data-pedido=\"'+esc(o.pedido)+'\" data-st=\"'+k+'\">Marcar '+EST[k].toLowerCase()+'</button>'}).join(\"\");\n  var pc=o.notas.match(/Cr[eé]dito (\\d+) d[ií]as \\(PENDIENTE DE CONFIRMAR\\)/);\n  if(pc&&o.ruc)acts='<button class=\"aut\" data-aut=\"'+pc[1]+' días\" data-fila=\"'+o.fila+'\" data-pedido=\"'+esc(o.pedido)+'\" data-ruc=\"'+esc(o.ruc)+'\">✓ Autorizar crédito '+pc[1]+' días</button>'+acts;\n  var notas=esc(o.notas).replace(/\\(PENDIENTE DE CONFIRMAR\\)/g,'<span class=\"pend\">(PENDIENTE DE CONFIRMAR)</span>').replace(/\\(CRÉDITO AUTORIZADO\\)/g,'<span class=\"okc\">(CRÉDITO AUTORIZADO)</span>');\n  return '<article class=\"order '+esc(o.estado)+'\"><div class=\"top\"><div><span class=\"who\">'+esc(o.razon||o.negocio)+'</span> · '+esc(o.tipo)+'</div><span class=\"pill '+esc(o.estado)+'\">'+esc(EST[o.estado]||o.estado)+'</span></div>'+\n  '<div class=\"meta\"><span class=\"code\">'+esc(o.pedido)+'</span><span>'+fecha(o.recibido)+'</span>'+(o.cliente?'<span class=\"code\">'+esc(o.cliente)+'</span>':'')+(o.ruc?'<span>RUC '+esc(o.ruc)+'</span>':'')+'</div>'+\n  '<div class=\"meta\">'+(o.telefono?'<span>'+esc(o.telefono)+'</span>':'')+'<span>'+esc([o.direccion,o.ciudad].filter(Boolean).join(\", \"))+'</span>'+(o.correoFactura?'<span>'+esc(o.correoFactura)+'</span>':'')+'</div>'+\n  '<ul>'+items+'</ul>'+(o.notas?'<div class=\"meta\">'+notas+'</div>':'')+'<div class=\"acts\">'+acts+'</div></article>'}).join(\"\"):'<div class=\"empty\">'+(filtro===\"pendiente\"?\"No hay pedidos pendientes.\":\"No hay pedidos en esta lista.\")+'</div>'}\ndocument.addEventListener(\"click\",function(e){var c=e.target.closest(\".chip[data-f]\");if(c){filtro=c.getAttribute(\"data-f\");pintar();return}\n var b=e.target.closest(\"button[data-st]\");if(b){b.disabled=true;var st=b.getAttribute(\"data-st\"),fila=+b.getAttribute(\"data-fila\"),ped=b.getAttribute(\"data-pedido\");\n  google.script.run.withSuccessHandler(function(){datos.forEach(function(o){if(o.fila===fila)o.estado=st});pintar()}).withFailureHandler(function(err){b.disabled=false;estado(err.message,\"err\")}).cambiarEstado(fila,ped,st)}\n var au=e.target.closest(\"button[data-aut]\");if(au){au.disabled=true;var cr=au.getAttribute(\"data-aut\"),fa=+au.getAttribute(\"data-fila\");\n  google.script.run.withSuccessHandler(function(){datos.forEach(function(o){if(o.fila===fa)o.notas=o.notas.replace(/\\(PENDIENTE DE CONFIRMAR\\)/g,\"(CRÉDITO AUTORIZADO)\")});pintar();estado(\"Crédito de \"+cr+\" autorizado. En sus próximos pedidos el cliente lo podrá elegir sin aviso.\")})\n  .withFailureHandler(function(err){au.disabled=false;estado(err.message,\"err\")}).autorizarCredito(fa,au.getAttribute(\"data-pedido\"),au.getAttribute(\"data-ruc\"),cr);return}\n var ed=e.target.closest(\"button[data-edit]\");if(ed){var cl=clientes.filter(function(x){return x.ruc===ed.getAttribute(\"data-edit\")})[0];if(cl)abrirForm(cl)}});\n$(\"#q\").addEventListener(\"input\",pintar);$(\"#recargar\").onclick=cargar;\n\n/* ---------- Clientes ---------- */\nfunction cargarClientes(){$(\"#lista-cli\").innerHTML='<div class=\"empty\">Cargando clientes…</div>';\n google.script.run.withSuccessHandler(function(c){clientes=c;pintarClientes()}).withFailureHandler(function(e){$(\"#lista-cli\").innerHTML='<div class=\"empty err\">'+esc(e.message)+'</div>'}).obtenerClientes()}\nfunction pintarClientes(){var q=$(\"#qc\").value.trim().toLowerCase();\n var vis=clientes.filter(function(c){return !q||[c.codigo,c.ruc,c.razon,c.ciudad].join(\" \").toLowerCase().indexOf(q)>=0}).sort(function(a,b){return a.codigo<b.codigo?1:-1});\n $(\"#lista-cli\").innerHTML=vis.length?vis.map(function(c){var cr=c.credito&&c.credito!==\"No\";\n  return '<article class=\"cli\"><div class=\"top\"><div><span class=\"code\">'+esc(c.codigo)+'</span> · <span class=\"who\">'+esc(c.razon||\"(sin razón social)\")+'</span></div><span class=\"pill '+(cr?\"cr\":\"nocr\")+'\">'+(cr?\"Crédito \"+esc(c.credito):\"Sin crédito\")+'</span></div>'+\n  '<div class=\"meta\"><span>RUC '+esc(c.ruc)+'</span>'+(c.telefono?'<span>'+esc(c.telefono)+'</span>':'')+(c.ciudad?'<span>'+esc(c.ciudad)+'</span>':'')+(c.correo?'<span>'+esc(c.correo)+'</span>':'')+'</div>'+\n  '<div class=\"meta\">'+(c.dirEntrega?'<span>Entrega: '+esc(c.dirEntrega)+'</span>':'')+'</div>'+\n  '<div class=\"acts\"><button data-edit=\"'+esc(c.ruc)+'\">Editar</button></div></article>'}).join(\"\"):'<div class=\"empty\">'+(q?\"Ningún cliente coincide.\":\"Todavía no hay clientes. Presiona “+ Nuevo cliente” para agregar el primero.\")+'</div>'}\n$(\"#qc\").addEventListener(\"input\",pintarClientes);\nvar campos={ruc:\"#c-ruc\",razon:\"#c-razon\",telefono:\"#c-tel\",ciudad:\"#c-ciudad\",dirEntrega:\"#c-entrega\",correo:\"#c-correo\",credito:\"#c-credito\"};\nfunction abrirForm(c){c=c||{};Object.keys(campos).forEach(function(k){$(campos[k]).value=c[k]||(k===\"credito\"?\"No\":\"\")});\n $(\"#c-ruc\").readOnly=!!c.ruc;$(\"#f-titulo\").textContent=c.codigo?\"Editar cliente \"+c.codigo:\"Nuevo cliente\";$(\"#f-msg\").textContent=\"\";$(\"#f-cli\").hidden=false;$(\"#c-razon\").focus();window.scrollTo(0,$(\"#f-cli\").offsetTop-10)}\n$(\"#nuevo-cli\").onclick=function(){abrirForm(null);$(\"#c-ruc\").focus()};\n$(\"#c-cancelar\").onclick=function(){$(\"#f-cli\").hidden=true};\n$(\"#f-cli\").addEventListener(\"submit\",function(e){e.preventDefault();var c={};Object.keys(campos).forEach(function(k){c[k]=$(campos[k]).value.trim()});\n var n=c.ruc.replace(/\\D/g,\"\").length;if(n!==10&&n!==13){$(\"#f-msg\").innerHTML='<span class=\"err\">El RUC debe tener 13 números o la cédula 10.</span>';return}\n if(!c.razon){$(\"#f-msg\").innerHTML='<span class=\"err\">Escribe la razón social.</span>';return}\n var b=$(\"#c-guardar\");b.disabled=true;$(\"#f-msg\").textContent=\"Guardando…\";\n google.script.run.withSuccessHandler(function(cod){b.disabled=false;$(\"#f-msg\").innerHTML='<span class=\"okmsg\">Guardado como '+esc(cod)+'.</span>';setTimeout(function(){$(\"#f-cli\").hidden=true},1200);cargarClientes()})\n  .withFailureHandler(function(err){b.disabled=false;$(\"#f-msg\").innerHTML='<span class=\"err\">'+esc(err.message)+'</span>'}).guardarClientePanel(c)});\n\n/* ---------- Compras (órdenes de compra a proveedores) ---------- */\nvar C={proveedores:[],productos:[],ocs:[],precios:{},empresa:{}},editando=\"\";\nfunction plata(n){return \"$\"+(Math.round((+n||0)*100)/100).toFixed(2)}\nfunction unidad(n){return /SIX PACK/i.test(n)?\"six packs\":/JABA/i.test(n)?\"jabas\":/\\(PAQUETE/i.test(n)?\"paquetes\":/\\(CAJA/i.test(n)?\"cajas\":\"unidades\"}\nfunction cargarCompras(){$(\"#lista-oc\").innerHTML=$(\"#lista-prv\").innerHTML='<div class=\"empty\">Cargando…</div>';\n google.script.run.withSuccessHandler(function(d){C=d;pintarOC();pintarProv();$(\"#e-ruc\").value=d.empresa.ruc;$(\"#e-tel\").value=d.empresa.telefono;$(\"#e-dir\").value=d.empresa.direccion;$(\"#e-cc\").value=d.empresa.correoCompras||\"\";$(\"#e-cc-st\").textContent=d.empresa.correoCompras?(d.empresa.aliasCompras?\"✓ listo, las OC salen desde este correo\":\"⚠ falta agregarlo como “Enviar como” en el Gmail de ventas@; mientras tanto salen de ventas@ y las respuestas llegan a este correo\"):\"\";$(\"#e-fn\").value=d.empresa.firmaNombre||\"\";$(\"#e-fc\").value=d.empresa.firmaCargo||\"\";$(\"#e-sello-st\").textContent=d.empresa.tieneSello?\"✓ ya tiene sello guardado (suba otro solo si quiere cambiarlo)\":\"(opcional)\";if(!d.empresa.ruc)$(\"#empresa\").open=true})\n .withFailureHandler(function(e){$(\"#lista-oc\").innerHTML=$(\"#lista-prv\").innerHTML='<div class=\"empty err\">'+esc(e.message)+'</div>'}).obtenerCompras()}\nfunction verPdf(oc,b){if(b){b.disabled=true;b.textContent=\"Abriendo…\"}\n google.script.run.withSuccessHandler(function(r){var bin=atob(r.datos),u8=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)u8[i]=bin.charCodeAt(i);\n  var u=URL.createObjectURL(new Blob([u8],{type:\"application/pdf\"})),a=document.createElement(\"a\");a.href=u;a.download=r.nombre;a.target=\"_blank\";document.body.appendChild(a);a.click();a.remove();\n  if(b){b.disabled=false;b.textContent=\"Ver PDF\"}}).withFailureHandler(function(err){if(b){b.disabled=false;b.textContent=\"Ver PDF\"}estado(err.message,\"err\")}).pdfOC(oc)}\nfunction pintarOC(){var q=$(\"#qo\").value.trim().toLowerCase();\n var vis=C.ocs.filter(function(o){return !q||[o.oc,o.proveedor,o.productos].join(\" \").toLowerCase().indexOf(q)>=0});\n $(\"#lista-oc\").innerHTML=vis.length?vis.map(function(o){var a=window.MODO_APP?'<button data-ocpdf=\"'+esc(o.oc)+'\">Ver PDF</button>':'<a href=\"'+esc(o.pdf)+'\" target=\"_blank\" rel=\"noopener\">Ver PDF</a>';\n  if(o.estado===\"Borrador\")a+='<button data-oced=\"'+esc(o.oc)+'\">Editar</button><button class=\"send\" data-ocsend=\"'+esc(o.oc)+'\">Enviar al proveedor</button><button data-ocst=\"Anulada\" data-oc=\"'+esc(o.oc)+'\">Anular</button>';\n  else if(o.estado===\"Enviada\")a+='<button data-ocsend=\"'+esc(o.oc)+'\">Reenviar</button><button data-ocst=\"Recibida\" data-oc=\"'+esc(o.oc)+'\">Marcar recibida</button><button data-ocst=\"Anulada\" data-oc=\"'+esc(o.oc)+'\">Anular</button>';\n  return '<article class=\"order '+esc(o.estado)+'\"><div class=\"top\"><div><span class=\"code\">'+esc(o.oc)+'</span> · <span class=\"who\">'+esc(o.proveedor)+'</span></div><span class=\"pill '+esc(o.estado)+'\">'+esc(o.estado)+'</span></div>'+\n  '<div class=\"meta\"><span>'+fecha(o.fecha)+'</span><span><b>'+plata(o.total)+'</b> con IVA</span>'+(o.entrega?'<span>Entrega '+esc(o.entrega.split(\"-\").reverse().join(\"/\"))+'</span>':'')+'<span>'+esc(o.pago)+'</span>'+(o.enviada?'<span>Enviada '+fecha(o.enviada)+'</span>':'')+'</div>'+\n  '<ul>'+o.productos.split(\" | \").map(function(p){return \"<li>\"+esc(p)+\"</li>\"}).join(\"\")+'</ul>'+(o.obs?'<div class=\"meta\">'+esc(o.obs)+'</div>':'')+'<div class=\"acts\">'+a+'</div></article>'}).join(\"\")\n :'<div class=\"empty\">'+(q?\"Ninguna orden coincide.\":\"Todavía no hay órdenes de compra. \"+(C.proveedores.length?\"Presiona “+ Nueva orden de compra”.\":\"Primero crea un proveedor en la pestaña Proveedores.\"))+'</div>'}\nfunction opcionesProd(sel){var g={},h='<option value=\"\">Elige producto…</option><option value=\"__nuevo\">+ Producto nuevo (solo compras)…</option>';C.productos.forEach(function(p){(g[p.g]=g[p.g]||[]).push(p)});\n Object.keys(g).forEach(function(k){h+='<optgroup label=\"'+esc(k)+'\">'+g[k].map(function(p){return '<option value=\"'+esc(p.c)+'\"'+(p.c===sel?\" selected\":\"\")+'>'+esc(p.n)+'</option>'}).join(\"\")+'</optgroup>'});return h}\nfunction lineaHTML(l){l=l||{};return '<div class=\"lin\"><select class=\"lp\">'+opcionesProd(l.c)+'</select><input class=\"lc\" type=\"number\" min=\"0\" step=\"any\" inputmode=\"decimal\" placeholder=\"Cant.\" value=\"'+(l.cant||\"\")+'\">'+\n '<input class=\"lpr\" type=\"number\" min=\"0\" step=\"any\" inputmode=\"decimal\" placeholder=\"Precio $\" value=\"'+(l.precio!=null&&l.precio!==\"\"?l.precio:\"\")+'\"><span class=\"tt\">$0.00</span><button type=\"button\" class=\"x\" title=\"Quitar\">×</button>'+\n '<div class=\"nuevo\" hidden><input class=\"nn\" placeholder=\"Nombre del producto nuevo\" autocapitalize=\"characters\"><select class=\"ng\"><option value=\"\">Categoría…</option>'+categorias().map(function(g){return '<option>'+esc(g)+'</option>'}).join(\"\")+'</select><select class=\"ni\"><option value=\"15\">IVA 15%</option><option value=\"0\">IVA 0%</option></select></div><small class=\"lu\"></small></div>'}\nfunction categorias(){var g=[];C.productos.forEach(function(p){if(p.g&&g.indexOf(p.g)<0)g.push(p.g)});return g.length?g:[\"Limpieza\",\"Suministros de oficina\",\"Alimentos\",\"Bebidas\",\"Cervezas\",\"Servicios\"]}\nfunction recalcular(){var sub=0,grav=0;document.querySelectorAll(\"#o-lineas .lin\").forEach(function(r){var c=+r.querySelector(\".lc\").value||0,p=+r.querySelector(\".lpr\").value||0,t=Math.round(c*p*100)/100;sub+=t;r.querySelector(\".tt\").textContent=plata(t);\n  var nv=r.querySelector(\".lp\").value===\"__nuevo\";r.querySelector(\".nuevo\").hidden=!nv;\n  if(nv){if(r.querySelector(\".ni\").value!==\"0\")grav+=t;r.querySelector(\".lu\").textContent=\"Producto nuevo: se crea con su código al guardar. Solo para compras (no sale en la página de ventas).\";return}\n  var pr=C.productos.filter(function(x){return x.c===r.querySelector(\".lp\").value})[0];if(!pr||pr.i!==0)grav+=t;r.querySelector(\".lu\").textContent=pr?\"Cantidad en \"+unidad(pr.n)+(pr.c?\" · \"+pr.c:\"\")+(pr.i===0?\" · IVA 0%\":\"\"):\"\"});\n var iva=Math.round(grav*15)/100;$(\"#o-sub\").textContent=plata(sub);$(\"#o-iva\").textContent=plata(iva);$(\"#o-tot\").textContent=plata(sub+iva)}\n$(\"#o-lineas\").addEventListener(\"input\",recalcular);$(\"#o-lineas\").addEventListener(\"change\",function(e){if(e.target.classList.contains(\"ni\"))recalcular()});\n// Precio sugerido: última OC a este proveedor → precio de su factura (pestaña Precios de compra) → última OC a cualquiera\nfunction precioSugerido(c){var ruc=$(\"#o-ruc\").value.replace(/\\D/g,\"\"),pv=provActual,pc=(C.preciosCompra||{})[ruc]||{};\n if(pv&&C.precios[pv.codigo+\"|\"+c]!=null)return C.precios[pv.codigo+\"|\"+c];if(pc[c]!=null)return pc[c];return C.precios[c]}\nfunction llenarPrecios(){document.querySelectorAll(\"#o-lineas .lin\").forEach(function(r){var pr=r.querySelector(\".lpr\"),c=r.querySelector(\".lp\").value;if(c&&!pr.value){var v=precioSugerido(c);if(v!=null)pr.value=v}});recalcular()}\n$(\"#o-lineas\").addEventListener(\"change\",function(e){if(e.target.classList.contains(\"lp\")){var r=e.target.closest(\".lin\"),pr=r.querySelector(\".lpr\");pr.value=\"\";var v=e.target.value===\"__nuevo\"?null:precioSugerido(e.target.value);if(v!=null)pr.value=v;recalcular();if(e.target.value===\"__nuevo\")r.querySelector(\".nn\").focus()}});\n$(\"#o-lineas\").addEventListener(\"click\",function(e){if(e.target.classList.contains(\"x\")){e.target.closest(\".lin\").remove();if(!document.querySelector(\"#o-lineas .lin\"))$(\"#o-add\").click();recalcular()}});\n$(\"#o-add\").onclick=function(){$(\"#o-lineas\").insertAdjacentHTML(\"beforeend\",lineaHTML());recalcular()};\nfunction abrirOC(o){o=o||{};editando=o.oc||\"\";\n $(\"#o-rucs\").innerHTML=C.proveedores.map(function(p){return '<option value=\"'+esc(p.ruc)+'\">'+esc(p.razon)+' · '+esc(p.codigo)+'</option>'}).join(\"\");\n var pv=C.proveedores.filter(function(x){return x.codigo===o.codProv})[0];$(\"#o-ruc\").value=pv?pv.ruc:\"\";provDesdeRuc(true);$(\"#o-pago\").value=o.pago||\"Contado\";$(\"#o-entrega\").value=o.entrega||\"\";$(\"#o-obs\").value=o.obs||\"\";\n var lugar=\"\";try{lugar=localStorage.getItem(\"oc-lugar\")||\"\"}catch(e){}$(\"#o-lugar\").value=o.lugar||lugar;\n var ls=(o.detalle&&o.detalle.lineas)||[{}];$(\"#o-lineas\").innerHTML=ls.map(lineaHTML).join(\"\");recalcular();\n $(\"#o-titulo\").textContent=editando?\"Editar \"+editando:\"Nueva orden de compra\";$(\"#o-msg\").textContent=\"\";$(\"#f-oc\").hidden=false;window.scrollTo(0,$(\"#f-oc\").offsetTop-10)}\nvar OPC={razon:\"#o-razon\",contacto:\"#o-contacto\",correo:\"#o-correo\",telefono:\"#o-tel\",direccion:\"#o-dir\"},provActual=null;\nfunction provDesdeRuc(inicio){var r=$(\"#o-ruc\").value.replace(/\\D/g,\"\"),info=$(\"#o-provinfo\"),p=C.proveedores.filter(function(x){return x.ruc===r})[0];\n if(p){if(provActual!==p){Object.keys(OPC).forEach(function(k){$(OPC[k]).value=p[k]||\"\"});if(p.pago&&!inicio)$(\"#o-pago\").value=p.pago}provActual=p;info.innerHTML='<span class=\"okmsg\">✓ Proveedor '+esc(p.codigo)+' · '+esc(p.razon)+'</span> <small>(si cambia algún dato, se actualiza al guardar)</small>'}\n else{if(provActual){Object.keys(OPC).forEach(function(k){$(OPC[k]).value=\"\"})}provActual=null;\n  info.innerHTML=(r.length===10||r.length===13)?'<span class=\"pend\">Proveedor nuevo.</span> Llene sus datos; al guardar se le asigna su código de proveedor automáticamente.':'Escriba el RUC: si el proveedor ya existe, sus datos se llenan solos.'}}\n$(\"#o-ruc\").addEventListener(\"input\",function(){provDesdeRuc(false);llenarPrecios()});\n$(\"#nueva-oc\").onclick=function(){abrirOC(null)};$(\"#o-cancelar\").onclick=function(){$(\"#f-oc\").hidden=true};\n$(\"#f-oc\").addEventListener(\"submit\",function(e){e.preventDefault();var m=$(\"#o-msg\");\n var lineas=[].map.call(document.querySelectorAll(\"#o-lineas .lin\"),function(r){var pr=C.productos.filter(function(x){return x.c===r.querySelector(\".lp\").value})[0]||{};\n  if(r.querySelector(\".lp\").value===\"__nuevo\"){var nn=r.querySelector(\".nn\").value.trim().toUpperCase();return {c:\"\",n:nn,nuevo:{n:nn,g:r.querySelector(\".ng\").value,i:+r.querySelector(\".ni\").value},u:unidad(nn),iva:+r.querySelector(\".ni\").value,cant:r.querySelector(\".lc\").value,precio:r.querySelector(\".lpr\").value,falta:!nn,faltaCat:!r.querySelector(\".ng\").value}}\n  return {c:pr.c||\"\",n:pr.n||\"\",u:pr.n?unidad(pr.n):\"\",iva:pr.i===0?0:15,cant:r.querySelector(\".lc\").value,precio:r.querySelector(\".lpr\").value}}).filter(function(l){return l.n||l.falta});\n if(lineas.some(function(l){return l.falta})){m.innerHTML='<span class=\"err\">Escriba el nombre del producto nuevo.</span>';return}\n if(lineas.some(function(l){return l.faltaCat})){m.innerHTML='<span class=\"err\">Elija la categoría del producto nuevo.</span>';return}\n var rr=$(\"#o-ruc\").value.replace(/\\D/g,\"\");if(rr.length!==13&&rr.length!==10){m.innerHTML='<span class=\"err\">Escriba el RUC del proveedor (13 números).</span>';$(\"#o-ruc\").focus();return}\n if(!$(\"#o-razon\").value.trim()){m.innerHTML='<span class=\"err\">Escriba la razón social del proveedor.</span>';$(\"#o-razon\").focus();return}\n var ce=$(\"#o-correo\").value.trim();if(ce&&!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(ce)){m.innerHTML='<span class=\"err\">Revise el correo del proveedor.</span>';return}\n var prov={codigo:provActual?provActual.codigo:\"\",ruc:rr,pago:provActual&&provActual.pago?provActual.pago:$(\"#o-pago\").value};Object.keys(OPC).forEach(function(k){prov[k]=$(OPC[k]).value.trim()});\n if(!lineas.length||lineas.some(function(l){return !(+l.cant>0)})){m.innerHTML='<span class=\"err\">Cada producto necesita una cantidad.</span>';return}\n if(lineas.some(function(l){return !(+l.precio>0)})&&!confirm(\"Hay productos sin precio. ¿Guardar así?\"))return;\n try{localStorage.setItem(\"oc-lugar\",$(\"#o-lugar\").value.trim())}catch(err){}\n var b=$(\"#o-guardar\");b.disabled=true;m.textContent=\"Guardando y creando el PDF…\";\n google.script.run.withSuccessHandler(function(r){b.disabled=false;m.innerHTML='<span class=\"okmsg\">Guardada como '+esc(r.oc)+' (total '+plata(r.total)+'). Revísala con “Ver PDF” y luego presiona “Enviar al proveedor”.</span>';\n   setTimeout(function(){$(\"#f-oc\").hidden=true},2500);cargarCompras();if(!window.MODO_APP)window.open(r.pdf,\"_blank\")})\n  .withFailureHandler(function(err){b.disabled=false;m.innerHTML='<span class=\"err\">'+esc(err.message)+'</span>'})\n  .guardarOC({oc:editando,proveedor:prov,pago:$(\"#o-pago\").value,entrega:$(\"#o-entrega\").value,lugar:$(\"#o-lugar\").value,obs:$(\"#o-obs\").value,lineas:lineas})});\n$(\"#qo\").addEventListener(\"input\",pintarOC);\nfunction leerSello(cb){var f=$(\"#e-sello\").files[0];if(!f)return cb(null);var img=new Image(),u=URL.createObjectURL(f);img.onload=function(){var k=Math.min(1,400/Math.max(img.width,img.height)),c=document.createElement(\"canvas\");c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);\n var x=c.getContext(\"2d\");x.fillStyle=\"#fff\";x.fillRect(0,0,c.width,c.height);x.drawImage(img,0,0,c.width,c.height);URL.revokeObjectURL(u);\n // Recorta el sello: busca la parte de color (dorada) y la deja en un círculo sobre fondo blanco, sin el recuadro de la foto\n try{var d=x.getImageData(0,0,c.width,c.height).data,x0=1e9,y0=1e9,x1=-1,y1=-1;for(var yy=0;yy<c.height;yy++)for(var xx=0;xx<c.width;xx++){var i=(yy*c.width+xx)*4;if(d[i]-d[i+2]>40&&d[i]>90){if(xx<x0)x0=xx;if(xx>x1)x1=xx;if(yy<y0)y0=yy;if(yy>y1)y1=yy}}\n  if(x1>x0+20&&y1>y0+20){var R=Math.max(x1-x0,y1-y0)/2+2,cx=(x0+x1)/2,cy=(y0+y1)/2,S=Math.round(2*R),c2=document.createElement(\"canvas\");c2.width=c2.height=S;var x2=c2.getContext(\"2d\");\n   x2.fillStyle=\"#fff\";x2.fillRect(0,0,S,S);x2.save();x2.beginPath();x2.arc(S/2,S/2,S/2,0,2*Math.PI);x2.clip();x2.drawImage(c,cx-R,cy-R,S,S,0,0,S,S);x2.restore();c=c2}}catch(err){}\n cb({tipo:\"image/jpeg\",datos:c.toDataURL(\"image/jpeg\",.9).split(\",\")[1]})};img.onerror=function(){cb(null)};img.src=u}\n$(\"#e-guardar\").onclick=function(){$(\"#e-msg\").textContent=\"Guardando…\";leerSello(function(sello){google.script.run.withSuccessHandler(function(d){C.empresa=d;$(\"#e-msg\").textContent=\"Guardado. Saldrá en los próximos PDF.\";$(\"#e-cc-st\").textContent=d.correoCompras?(d.aliasCompras?\"✓ listo, las OC salen desde este correo\":\"⚠ falta agregarlo como “Enviar como” en el Gmail de ventas@; mientras tanto salen de ventas@ y las respuestas llegan a este correo\"):\"\";$(\"#e-sello\").value=\"\";$(\"#e-sello-st\").textContent=d.tieneSello?\"✓ ya tiene sello guardado (suba otro solo si quiere cambiarlo)\":\"(opcional)\"})\n .withFailureHandler(function(err){$(\"#e-msg\").textContent=err.message}).guardarDatosEmpresa({ruc:$(\"#e-ruc\").value,telefono:$(\"#e-tel\").value,direccion:$(\"#e-dir\").value,firmaNombre:$(\"#e-fn\").value,firmaCargo:$(\"#e-fc\").value,correoCompras:$(\"#e-cc\").value,sello:sello})})};\ndocument.addEventListener(\"click\",function(e){\n var vp=e.target.closest(\"button[data-ocpdf]\");if(vp){verPdf(vp.getAttribute(\"data-ocpdf\"),vp);return}\n var ed=e.target.closest(\"button[data-oced]\");if(ed){abrirOC(C.ocs.filter(function(o){return o.oc===ed.getAttribute(\"data-oced\")})[0]);return}\n var se=e.target.closest(\"button[data-ocsend]\");if(se){var n=se.getAttribute(\"data-ocsend\"),o=C.ocs.filter(function(x){return x.oc===n})[0];\n  if(!o.correo){alert(\"Este proveedor no tiene correo. Agrégalo en la pestaña Proveedores y vuelve a guardar la orden.\");return}\n  if(!confirm(\"¿Enviar la \"+n+\" a \"+o.proveedor+\" (\"+o.correo+\") por \"+plata(o.total)+\"?\"))return;se.disabled=true;se.textContent=\"Enviando…\";\n  google.script.run.withSuccessHandler(function(){estado(\"Orden \"+n+\" enviada a \"+o.correo+\".\");cargarCompras()}).withFailureHandler(function(err){se.disabled=false;se.textContent=\"Enviar al proveedor\";estado(err.message,\"err\")}).enviarOC(n);return}\n var st=e.target.closest(\"button[data-ocst]\");if(st){var s2=st.getAttribute(\"data-ocst\"),n2=st.getAttribute(\"data-oc\");if(s2===\"Anulada\"&&!confirm(\"¿Anular la \"+n2+\"?\"))return;st.disabled=true;\n  google.script.run.withSuccessHandler(function(){C.ocs.forEach(function(o){if(o.oc===n2)o.estado=s2});pintarOC()}).withFailureHandler(function(err){st.disabled=false;estado(err.message,\"err\")}).estadoOC(n2,s2);return}\n var pe=e.target.closest(\"button[data-prv]\");if(pe){abrirProv(C.proveedores.filter(function(p){return p.codigo===pe.getAttribute(\"data-prv\")})[0]);return}\n var po=e.target.closest(\"button[data-prvoc]\");if(po){vista(\"com\");abrirOC({codProv:po.getAttribute(\"data-prvoc\"),pago:(C.proveedores.filter(function(p){return p.codigo===po.getAttribute(\"data-prvoc\")})[0]||{}).pago})}});\n\n/* ---------- Proveedores ---------- */\nvar pcampos={razon:\"#p-razon\",ruc:\"#p-ruc\",contacto:\"#p-contacto\",correo:\"#p-correo\",telefono:\"#p-tel\",pago:\"#p-pago\",direccion:\"#p-dir\"},provEdit=\"\";\nfunction pintarProv(){var q=$(\"#qp\").value.trim().toLowerCase();\n var vis=C.proveedores.filter(function(p){return !q||[p.codigo,p.razon,p.ruc,p.contacto].join(\" \").toLowerCase().indexOf(q)>=0});\n $(\"#lista-prv\").innerHTML=vis.length?vis.map(function(p){return '<article class=\"cli\"><div class=\"top\"><div><span class=\"code\">'+esc(p.codigo)+'</span> · <span class=\"who\">'+esc(p.razon)+'</span></div>'+(p.pago?'<span class=\"pill nocr\">'+esc(p.pago)+'</span>':'')+'</div>'+\n  '<div class=\"meta\">'+(p.ruc?'<span>RUC '+esc(p.ruc)+'</span>':'')+(p.contacto?'<span>'+esc(p.contacto)+'</span>':'')+(p.telefono?'<span>'+esc(p.telefono)+'</span>':'')+(p.correo?'<span>'+esc(p.correo)+'</span>':'<span class=\"pend\">Sin correo</span>')+'</div>'+\n  (p.direccion?'<div class=\"meta\"><span>'+esc(p.direccion)+'</span></div>':'')+'<div class=\"acts\"><button data-prvoc=\"'+esc(p.codigo)+'\">Nueva orden de compra</button><button data-prv=\"'+esc(p.codigo)+'\">Editar</button></div></article>'}).join(\"\")\n :'<div class=\"empty\">'+(q?\"Ningún proveedor coincide.\":\"Todavía no hay proveedores. Presiona “+ Nuevo proveedor”.\")+'</div>'}\nfunction abrirProv(p){p=p||{};provEdit=p.codigo||\"\";Object.keys(pcampos).forEach(function(k){$(pcampos[k]).value=p[k]||(k===\"pago\"?\"Contado\":\"\")});\n $(\"#p-titulo\").textContent=provEdit?\"Editar \"+provEdit:\"Nuevo proveedor\";$(\"#p-msg\").textContent=provEdit?\"\":\"El código de proveedor se asigna automáticamente al guardar.\";$(\"#f-prv\").hidden=false;$(\"#p-razon\").focus();window.scrollTo(0,$(\"#f-prv\").offsetTop-10)}\n$(\"#nuevo-prv\").onclick=function(){abrirProv(null)};$(\"#p-cancelar\").onclick=function(){$(\"#f-prv\").hidden=true};$(\"#qp\").addEventListener(\"input\",pintarProv);\n$(\"#f-prv\").addEventListener(\"submit\",function(e){e.preventDefault();var p={codigo:provEdit};Object.keys(pcampos).forEach(function(k){p[k]=$(pcampos[k]).value.trim()});var m=$(\"#p-msg\");\n if(!p.razon){m.innerHTML='<span class=\"err\">Escribe la razón social.</span>';return}\n var n=p.ruc.replace(/\\D/g,\"\").length;if(n!==13&&n!==10){m.innerHTML='<span class=\"err\">El RUC debe tener 13 números.</span>';return}\n if(p.correo&&!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(p.correo)){m.innerHTML='<span class=\"err\">Revisa el correo.</span>';return}\n var b=$(\"#p-guardar\");b.disabled=true;m.textContent=\"Guardando…\";\n google.script.run.withSuccessHandler(function(cod){b.disabled=false;m.innerHTML='<span class=\"okmsg\">Guardado como '+esc(cod)+'.</span>';setTimeout(function(){$(\"#f-prv\").hidden=true},1200);cargarCompras()})\n  .withFailureHandler(function(err){b.disabled=false;m.innerHTML='<span class=\"err\">'+esc(err.message)+'</span>'}).guardarProveedor(p)});\n\nif(window.MODO_APP)window.iniciarApp();else{cargar();setInterval(function(){if(!$(\"#v-ped\").hidden)cargar()},60000)}\n</script></body></html>\n";

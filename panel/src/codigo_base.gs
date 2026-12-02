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

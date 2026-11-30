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
function exigirDuena_() { if (!esDuena_()) throw new Error('Acceso restringido'); }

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
        var num = (texto.match(/\bOC\d{4,}\b/) || asunto.match(/\bOC\d{4,}\b/) || [])[0] ||
          ((texto.match(/(?:orden de compra|purchase order)\s*(?:n[o°º.]*)?\s*[:#]?\s*([A-Z0-9-]{4,})/i) || [])[1]) ||
          ('OC-' + m.getId().slice(-6));
        if (ya[num]) return;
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
          try {
            m.reply(textoOC_('recibida', num),
              { name: 'Corporación HRJEF' });
          } catch (e) {}
        }
      });
      hilo.addLabel(etiqueta);
    });
  } finally { lock.releaseLock(); }
  return n;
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
var RENOMBRAR_PRODUCTOS = {"CERVEZA HEINEKEN LATA 269 ML": "CERVEZA HEINEKEN LATA 269 ML (SIX PACK)", "CERVEZA AMSTEL LATA 269 ML": "CERVEZA AMSTEL LATA 269 ML (SIX PACK)", "CERVEZA HEINEKEN LATA 355 ML": "CERVEZA HEINEKEN LATA 355 ML (SIX PACK)", "CERVEZA AMSTEL LATA 355 ML": "CERVEZA AMSTEL LATA 355 ML (SIX PACK)", "CERVEZA HEINEKEN BOTELLA 330 ML": "CERVEZA HEINEKEN BOTELLA 330 ML (SIX PACK)", "CERVEZA AMSTEL BOTELLA 330 ML": "CERVEZA AMSTEL BOTELLA 330 ML (SIX PACK)", "CERVEZA HEINEKEN BOTELLA 600 ML": "CERVEZA HEINEKEN BOTELLA 600 ML (JABA DE 12 UNIDADES)", "CERVEZA AMSTEL BOTELLA 600 ML": "CERVEZA AMSTEL BOTELLA 600 ML (JABA DE 12 UNIDADES)"};
var COL_PRODUCTOS = ['Código', 'Categoría', 'Nombre', 'Disponible', 'Foto (enlace)', 'Mínimo (unidades)'];
function hojaProductos_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PRODUCTOS);
  if (!sh) {
    sh = ss.insertSheet(HOJA_PRODUCTOS);
    sh.getRange(1, 1, 1, COL_PRODUCTOS.length).setValues([COL_PRODUCTOS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    var filas = CATALOGO_INICIAL.map(function (p) { return [p.c, p.g, p.n, 'SÍ', '', '']; });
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
    .addItem('Activar automáticos (órdenes de compra y alertas)', 'menuActivarOC')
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

// Lista inicial para crear la hoja Productos (solo se usa la primera vez)
var CATALOGO_INICIAL = [{"c": "CER001", "n": "CERVEZA HEINEKEN LATA 269 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER002", "n": "CERVEZA AMSTEL LATA 269 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER003", "n": "CERVEZA HEINEKEN LATA 355 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER004", "n": "CERVEZA AMSTEL LATA 355 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER005", "n": "CERVEZA HEINEKEN BOTELLA 330 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER006", "n": "CERVEZA AMSTEL BOTELLA 330 ML (SIX PACK)", "v": 0, "g": "Cervezas"}, {"c": "CER007", "n": "CERVEZA HEINEKEN BOTELLA 600 ML (JABA DE 12 UNIDADES)", "v": 0, "g": "Cervezas"}, {"c": "CER008", "n": "CERVEZA AMSTEL BOTELLA 600 ML (JABA DE 12 UNIDADES)", "v": 0, "g": "Cervezas"}, {"c": "LIM001", "n": "CLORO DESINFECTANTE CHECK GALÓN", "v": 0, "g": "Limpieza"}, {"c": "LIM002", "n": "DESINFECTANTE LÍQUIDO ESTRELLA VARIAS FRAGANCIAS GALÓN", "v": 0, "g": "Limpieza"}, {"c": "LIM003", "n": "ESCOBA PLÁSTICA CERDA DURA", "v": 0, "g": "Limpieza"}, {"c": "LIM004", "n": "ESCOBA CERDA SUAVE", "v": 0, "g": "Limpieza"}, {"c": "LIM005", "n": "ESTROPAJO DE BRONCE", "v": 0, "g": "Limpieza"}, {"c": "LIM006", "n": "FIBRA LIMPIADORA MASTER", "v": 0, "g": "Limpieza"}, {"c": "LIM007", "n": "FUNDA DE BASURA NEGRA INDUSTRIAL 35\" X 47\"", "v": 0, "g": "Limpieza"}, {"c": "LIM008", "n": "FUNDA NATURAL EN ROLLO 9 X 14 (100 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM009", "n": "FUNDA DE BASURA NEGRA 23 X 20 ALTA DENSIDAD (PAQUETE 10 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM010", "n": "FUNDA DE BASURA NEGRA CEBRA EN ROLLO 23 X 20 ALTA DENSIDAD (20 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM011", "n": "FUNDA DE BASURA NEGRA 39 1/2 X 55", "v": 0, "g": "Limpieza"}, {"c": "LIM012", "n": "GUANTE DOMÉSTICO TALLA 7 1/2", "v": 0, "g": "Limpieza"}, {"c": "LIM013", "n": "GUANTES DE LÁTEX (CAJA 100 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM014", "n": "JABÓN LÍQUIDO ANTIBACTERIAL CLEAN AROMA ALMENDRAS", "v": 0, "g": "Limpieza"}, {"c": "LIM015", "n": "MASCARILLAS DESECHABLES (CAJA 50 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "LIM016", "n": "PAPEL HIGIÉNICO INDUSTRIAL ROLLO 250 M", "v": 0, "g": "Limpieza"}, {"c": "LIM017", "n": "PAÑITOS HÚMEDOS (PAQUETE)", "v": 0, "g": "Limpieza"}, {"c": "LIM018", "n": "LIMPIÓN INDUSTRIAL ROLLO 600 M", "v": 0, "g": "Limpieza"}, {"c": "LIM019", "n": "PAÑO WYPALL BLANCO (PAQUETE 80 UNIDADES)", "v": 0, "g": "Limpieza"}, {"c": "OFI001", "n": "ARCHIVADOR TAMAÑO OFICIO LOMO 8 CM COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI002", "n": "ARCHIVADOR TAMAÑO TELEGRAMA LOMO 8 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI003", "n": "CAJA ARCHIVADORA DE CARTÓN N.º 15 CON TAPA KRAFT", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI004", "n": "GRAPAS ESTÁNDAR (CAJA)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI005", "n": "CALCULADORA SUMADORA 12 DÍGITOS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI006", "n": "CINTA DECORATIVA 403 ROJA 3 CM X 45 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI007", "n": "CINTA DECORATIVA 408 ROSADA 3 CM X 45 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI008", "n": "CINTA DE EMBALAJE 48 MM X 80 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI009", "n": "CINTA DE RASO N.º 9 VERDE NAVIDAD 50 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI010", "n": "CINTA ADHESIVA TRANSPARENTE JEFF 18 MM X 36 YARDAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI011", "n": "PAPEL CONTAC TRANSPARENTE BESTER ROLLO 3 M", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI012", "n": "CUADERNO UNIVERSITARIO EXPERTO 100 HOJAS LÍNEAS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI013", "n": "CUADERNO UNIVERSITARIO EXPERTO 100 HOJAS CUADROS", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI014", "n": "ESFERO DE GEL AZUL", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI015", "n": "ESFERO DE GEL ROJO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI016", "n": "ESFERO DE GEL VARIOS COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI017", "n": "ETIQUETAS ADHESIVAS REDONDAS FÉNIX T-30 1,6 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI018", "n": "GRAPADORA METÁLICA MEDIANA", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI019", "n": "RESMA DE PAPEL BOND TAMAÑO A4 75 G (500 HOJAS)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI020", "n": "MARCADOR CREATIVE TINTA LÍQUIDA NEGRO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI021", "n": "NOTAS ADHESIVAS MEMOTIP 2 X 2 VARIOS COLORES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI022", "n": "MOUSE PAD CON APOYA MUÑECAS DE GEL", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI023", "n": "PAPEL ADHESIVO BLANCO TAMAÑO A4 (PAQUETE 10 HOJAS)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI024", "n": "PAPEL CONTINUO BOND 9 1/2 X 11 (CAJA 1400 HOJAS)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI025", "n": "RESMA DE PAPEL PERIÓDICO 65 X 90 CM 48 G (500 HOJAS)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI026", "n": "BANDEJA PAPELERA METÁLICA TIPO MALLA 2 NIVELES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI027", "n": "REGLA 20 CM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI028", "n": "ROLLO DE PAPEL TÉRMICO 75 G X 80 M (NÚCLEO 1,6)", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI029", "n": "ROLLO DE PAPEL TÉRMICO 55 MM X 70 M 55 G", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI030", "n": "ROLLO DE PAPEL TÉRMICO 79 MM X 80 M 80 G", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI031", "n": "SACAPUNTAS METÁLICO PEQUEÑO 1 SERVICIO", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI032", "n": "SEPARADORES PLÁSTICOS TAMAÑO A4 NUMERADOS 1-12 MULTICOLOR", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI033", "n": "SEPARADORES PLÁSTICOS TAMAÑO A4 12 MESES", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI034", "n": "TABLET I7 PRO MAX 16 GB RAM", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI035", "n": "TINTA EPSON 534 NEGRA", "v": 0, "g": "Suministros de oficina"}, {"c": "OFI036", "n": "TINTA EPSON 664 NEGRA", "v": 0, "g": "Suministros de oficina"}, {"c": "ALI001", "n": "TORTAS", "v": 0, "g": "Alimentos"}, {"c": "SER001", "n": "SERVICIO DE TRANSPORTE", "v": 0, "g": "Servicios"}];

var PANEL_HTML = "<!doctype html><html lang=\"es\"><head><meta charset=\"utf-8\">\n<style>\n:root{--bg:#f3f5f8;--paper:#fff;--ink:#18222f;--muted:#5d6b7c;--line:#d8dee7;--accent:#1f4fd1;--accent-soft:#e6ecfb;--ok:#1d7a4a;--ok-soft:#e2f3ea;--warn:#a35c00;--warn-soft:#fdf0dc;--bad:#b42318}\n@media (prefers-color-scheme:dark){:root{--bg:#0f141b;--paper:#171e28;--ink:#e7ecf3;--muted:#97a3b3;--line:#2a3442;--accent:#7aa2ff;--accent-soft:#1c2a47;--ok:#5fd19a;--ok-soft:#173528;--warn:#f2b156;--warn-soft:#3a2a12;--bad:#ff8a80;color-scheme:dark}}\n*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,\"Segoe UI\",Roboto,sans-serif}\n[hidden]{display:none!important}\n.wrap{max-width:780px;margin:0 auto;padding:20px 16px 48px;display:flex;flex-direction:column;gap:14px}\nh1{margin:0;font-size:1.6rem}h2{margin:0;font-size:1.1rem}.sub{margin:0;color:var(--muted);font-size:.9rem}\n.tabs{display:flex;gap:6px;background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:4px}\n.tabs button{flex:1;border:0;background:none;padding:10px 8px;border-radius:9px;font:600 .95rem system-ui,sans-serif;color:var(--muted);cursor:pointer}\n.tabs button[aria-selected=true]{background:var(--accent-soft);color:var(--accent)}\n.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}\n.chip{border:1px solid var(--line);background:var(--paper);color:var(--ink);border-radius:999px;padding:7px 13px;font:inherit;font-size:.88rem;cursor:pointer}\n.chip[aria-pressed=true]{background:var(--ink);color:var(--paper);border-color:var(--ink)}\ninput,select{font:inherit;font-size:16px;padding:9px 11px;border:1px solid var(--line);border-radius:9px;background:var(--paper);color:var(--ink);width:100%;min-width:0}\ninput[type=search]{flex:1;min-width:160px;width:auto}\n.btn{border:0;border-radius:10px;padding:10px 16px;font:600 .95rem system-ui,sans-serif;cursor:pointer;background:var(--accent);color:#fff}\n@media (prefers-color-scheme:dark){.btn{color:#0f141b}}\n.btn.sec{background:none;color:var(--accent);border:1px solid var(--accent)}\n.card,.order,.cli{background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;gap:6px}\n.order{border-left:5px solid var(--warn)}.order.proceso{border-left-color:var(--accent)}.order.atendido{border-left-color:var(--ok);opacity:.85}\n.top{display:flex;flex-wrap:wrap;justify-content:space-between;gap:6px;align-items:baseline}.who{font-weight:600}\n.meta{color:var(--muted);font-size:.86rem;display:flex;flex-wrap:wrap;gap:2px 14px}.code{font-family:ui-monospace,Menlo,monospace}\n.pill{font-size:.72rem;font-weight:700;letter-spacing:.05em;text-transform:uppercase;padding:3px 9px;border-radius:999px;background:var(--warn-soft);color:var(--warn)}\n.pill.proceso{background:var(--accent-soft);color:var(--accent)}.pill.atendido,.pill.cr{background:var(--ok-soft);color:var(--ok)}.pill.nocr{background:var(--bg);color:var(--muted)}\n.pend{color:var(--warn);font-weight:600}.okc{color:var(--ok);font-weight:600}\n.acts button.aut{background:var(--ok-soft);color:var(--ok);border-color:var(--ok);font-weight:600}\nul{margin:0;padding-left:18px}.acts{display:flex;flex-wrap:wrap;gap:6px}\n.acts button{border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:8px;padding:6px 10px;font:inherit;font-size:.85rem;cursor:pointer}\n.list{display:flex;flex-direction:column;gap:10px}\n.empty{color:var(--muted);text-align:center;padding:28px 12px;border:1px dashed var(--line);border-radius:12px}\n.err{color:var(--bad)}.okmsg{color:var(--ok)}\n.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}@media (max-width:560px){.grid{grid-template-columns:1fr}}\nlabel{display:flex;flex-direction:column;gap:4px;font-weight:600;font-size:.85rem}\n</style></head><body><div class=\"wrap\">\n<div><h1>Panel de pedidos</h1><p class=\"sub\" id=\"upd\">Cargando…</p></div>\n<nav class=\"tabs\"><button id=\"t-ped\" aria-selected=\"true\">Pedidos</button><button id=\"t-cli\" aria-selected=\"false\">Clientes</button></nav>\n\n<section id=\"v-ped\">\n  <div class=\"bar\" id=\"filtros\" style=\"margin-bottom:10px\"></div>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"q\" placeholder=\"Buscar cliente, RUC, producto o número\"><button class=\"chip\" id=\"recargar\">Actualizar</button></div>\n  <div class=\"list\" id=\"lista\"></div>\n</section>\n\n<section id=\"v-cli\" hidden>\n  <div class=\"bar\" style=\"margin-bottom:12px\"><input type=\"search\" id=\"qc\" placeholder=\"Buscar por RUC, código o razón social\"><button class=\"btn\" id=\"nuevo-cli\">+ Nuevo cliente</button></div>\n  <form class=\"card\" id=\"f-cli\" hidden style=\"margin-bottom:12px\">\n    <h2 id=\"f-titulo\">Nuevo cliente</h2>\n    <div class=\"grid\">\n      <label>RUC o cédula<input id=\"c-ruc\" inputmode=\"numeric\" maxlength=\"13\" required></label>\n      <label>Razón social<input id=\"c-razon\" required></label>\n      <label>Teléfono / WhatsApp<input id=\"c-tel\" type=\"tel\"></label>\n      <label>Ciudad<input id=\"c-ciudad\"></label>\n      <label>Dirección de entrega<input id=\"c-entrega\"></label>\n      <label>Correo para la factura electrónica<input id=\"c-correo\" type=\"email\"></label>\n      <label>Crédito autorizado<select id=\"c-credito\"><option>No</option><option>8 días</option><option>15 días</option><option>30 días</option></select></label>\n    </div>\n    <p class=\"sub\" id=\"f-msg\"></p>\n    <div class=\"bar\"><button class=\"btn\" type=\"submit\" id=\"c-guardar\">Guardar cliente</button><button class=\"btn sec\" type=\"button\" id=\"c-cancelar\">Cancelar</button></div>\n  </form>\n  <div class=\"list\" id=\"lista-cli\"></div>\n</section>\n</div>\n<script>\nvar EST={pendiente:\"Pendiente\",proceso:\"En proceso\",atendido:\"Atendido\"};var datos=[],clientes=[],filtro=\"pendiente\";\nfunction $(s){return document.querySelector(s)}\nfunction esc(v){return String(v==null?\"\":v).replace(/[&<>\"']/g,function(c){return{\"&\":\"&amp;\",\"<\":\"&lt;\",\">\":\"&gt;\",'\"':\"&quot;\",\"'\":\"&#39;\"}[c]})}\nfunction fecha(ms){return ms?new Date(ms).toLocaleString(\"es\",{day:\"numeric\",month:\"short\",hour:\"2-digit\",minute:\"2-digit\"}):\"\"}\nfunction estado(t,cls){$(\"#upd\").innerHTML=cls?\"<span class=\"+cls+\">\"+esc(t)+\"</span>\":esc(t)}\nfunction vista(v){$(\"#t-ped\").setAttribute(\"aria-selected\",v===\"ped\");$(\"#t-cli\").setAttribute(\"aria-selected\",v===\"cli\");$(\"#v-ped\").hidden=v!==\"ped\";$(\"#v-cli\").hidden=v!==\"cli\";if(v===\"cli\")cargarClientes()}\n$(\"#t-ped\").onclick=function(){vista(\"ped\")};$(\"#t-cli\").onclick=function(){vista(\"cli\")};\n\n/* ---------- Pedidos ---------- */\nfunction cargar(){estado(\"Actualizando…\");google.script.run.withSuccessHandler(function(d){datos=d;pintar();estado(\"Actualizado \"+new Date().toLocaleTimeString(\"es\",{hour:\"2-digit\",minute:\"2-digit\"})+\". Se actualiza solo cada minuto.\")}).withFailureHandler(function(e){estado(\"No se pudo cargar: \"+e.message,\"err\")}).obtenerPedidos()}\nfunction pintar(){var q=$(\"#q\").value.trim().toLowerCase();\n var cuenta=function(k){return datos.filter(function(o){return o.estado===k}).length};\n var f=[[\"pendiente\",\"Pendientes\"],[\"proceso\",\"En proceso\"],[\"atendido\",\"Atendidos\"],[\"todos\",\"Todos\"]];\n $(\"#filtros\").innerHTML=f.map(function(x){return '<button class=\"chip\" data-f=\"'+x[0]+'\" aria-pressed=\"'+(filtro===x[0])+'\">'+x[1]+' <b>'+(x[0]===\"todos\"?datos.length:cuenta(x[0]))+'</b></button>'}).join(\"\");\n var vis=datos.filter(function(o){return (filtro===\"todos\"||o.estado===filtro)&&(!q||[o.pedido,o.negocio,o.productos,o.ciudad,o.cliente,o.ruc,o.razon].join(\" \").toLowerCase().indexOf(q)>=0)});\n $(\"#lista\").innerHTML=vis.length?vis.map(function(o){\n  var items=o.productos.split(\" | \").map(function(p){return \"<li>\"+esc(p).replace(/https:\\/\\/[^\\s<\"]+/g,function(u){return '<a href=\"'+u+'\" target=\"_blank\" rel=\"noopener\">Abrir PDF</a>'})+\"</li>\"}).join(\"\");\n  var acts=Object.keys(EST).filter(function(k){return k!==o.estado}).map(function(k){return '<button data-fila=\"'+o.fila+'\" data-pedido=\"'+esc(o.pedido)+'\" data-st=\"'+k+'\">Marcar '+EST[k].toLowerCase()+'</button>'}).join(\"\");\n  var pc=o.notas.match(/Cr[eé]dito (\\d+) d[ií]as \\(PENDIENTE DE CONFIRMAR\\)/);\n  if(pc&&o.ruc)acts='<button class=\"aut\" data-aut=\"'+pc[1]+' días\" data-fila=\"'+o.fila+'\" data-pedido=\"'+esc(o.pedido)+'\" data-ruc=\"'+esc(o.ruc)+'\">✓ Autorizar crédito '+pc[1]+' días</button>'+acts;\n  var notas=esc(o.notas).replace(/\\(PENDIENTE DE CONFIRMAR\\)/g,'<span class=\"pend\">(PENDIENTE DE CONFIRMAR)</span>').replace(/\\(CRÉDITO AUTORIZADO\\)/g,'<span class=\"okc\">(CRÉDITO AUTORIZADO)</span>');\n  return '<article class=\"order '+esc(o.estado)+'\"><div class=\"top\"><div><span class=\"who\">'+esc(o.razon||o.negocio)+'</span> · '+esc(o.tipo)+'</div><span class=\"pill '+esc(o.estado)+'\">'+esc(EST[o.estado]||o.estado)+'</span></div>'+\n  '<div class=\"meta\"><span class=\"code\">'+esc(o.pedido)+'</span><span>'+fecha(o.recibido)+'</span>'+(o.cliente?'<span class=\"code\">'+esc(o.cliente)+'</span>':'')+(o.ruc?'<span>RUC '+esc(o.ruc)+'</span>':'')+'</div>'+\n  '<div class=\"meta\">'+(o.telefono?'<span>'+esc(o.telefono)+'</span>':'')+'<span>'+esc([o.direccion,o.ciudad].filter(Boolean).join(\", \"))+'</span>'+(o.correoFactura?'<span>'+esc(o.correoFactura)+'</span>':'')+'</div>'+\n  '<ul>'+items+'</ul>'+(o.notas?'<div class=\"meta\">'+notas+'</div>':'')+'<div class=\"acts\">'+acts+'</div></article>'}).join(\"\"):'<div class=\"empty\">'+(filtro===\"pendiente\"?\"No hay pedidos pendientes.\":\"No hay pedidos en esta lista.\")+'</div>'}\ndocument.addEventListener(\"click\",function(e){var c=e.target.closest(\".chip[data-f]\");if(c){filtro=c.getAttribute(\"data-f\");pintar();return}\n var b=e.target.closest(\"button[data-st]\");if(b){b.disabled=true;var st=b.getAttribute(\"data-st\"),fila=+b.getAttribute(\"data-fila\"),ped=b.getAttribute(\"data-pedido\");\n  google.script.run.withSuccessHandler(function(){datos.forEach(function(o){if(o.fila===fila)o.estado=st});pintar()}).withFailureHandler(function(err){b.disabled=false;estado(err.message,\"err\")}).cambiarEstado(fila,ped,st)}\n var au=e.target.closest(\"button[data-aut]\");if(au){au.disabled=true;var cr=au.getAttribute(\"data-aut\"),fa=+au.getAttribute(\"data-fila\");\n  google.script.run.withSuccessHandler(function(){datos.forEach(function(o){if(o.fila===fa)o.notas=o.notas.replace(/\\(PENDIENTE DE CONFIRMAR\\)/g,\"(CRÉDITO AUTORIZADO)\")});pintar();estado(\"Crédito de \"+cr+\" autorizado. En sus próximos pedidos el cliente lo podrá elegir sin aviso.\")})\n  .withFailureHandler(function(err){au.disabled=false;estado(err.message,\"err\")}).autorizarCredito(fa,au.getAttribute(\"data-pedido\"),au.getAttribute(\"data-ruc\"),cr);return}\n var ed=e.target.closest(\"button[data-edit]\");if(ed){var cl=clientes.filter(function(x){return x.ruc===ed.getAttribute(\"data-edit\")})[0];if(cl)abrirForm(cl)}});\n$(\"#q\").addEventListener(\"input\",pintar);$(\"#recargar\").onclick=cargar;\n\n/* ---------- Clientes ---------- */\nfunction cargarClientes(){$(\"#lista-cli\").innerHTML='<div class=\"empty\">Cargando clientes…</div>';\n google.script.run.withSuccessHandler(function(c){clientes=c;pintarClientes()}).withFailureHandler(function(e){$(\"#lista-cli\").innerHTML='<div class=\"empty err\">'+esc(e.message)+'</div>'}).obtenerClientes()}\nfunction pintarClientes(){var q=$(\"#qc\").value.trim().toLowerCase();\n var vis=clientes.filter(function(c){return !q||[c.codigo,c.ruc,c.razon,c.ciudad].join(\" \").toLowerCase().indexOf(q)>=0}).sort(function(a,b){return a.codigo<b.codigo?1:-1});\n $(\"#lista-cli\").innerHTML=vis.length?vis.map(function(c){var cr=c.credito&&c.credito!==\"No\";\n  return '<article class=\"cli\"><div class=\"top\"><div><span class=\"code\">'+esc(c.codigo)+'</span> · <span class=\"who\">'+esc(c.razon||\"(sin razón social)\")+'</span></div><span class=\"pill '+(cr?\"cr\":\"nocr\")+'\">'+(cr?\"Crédito \"+esc(c.credito):\"Sin crédito\")+'</span></div>'+\n  '<div class=\"meta\"><span>RUC '+esc(c.ruc)+'</span>'+(c.telefono?'<span>'+esc(c.telefono)+'</span>':'')+(c.ciudad?'<span>'+esc(c.ciudad)+'</span>':'')+(c.correo?'<span>'+esc(c.correo)+'</span>':'')+'</div>'+\n  '<div class=\"meta\">'+(c.dirEntrega?'<span>Entrega: '+esc(c.dirEntrega)+'</span>':'')+'</div>'+\n  '<div class=\"acts\"><button data-edit=\"'+esc(c.ruc)+'\">Editar</button></div></article>'}).join(\"\"):'<div class=\"empty\">'+(q?\"Ningún cliente coincide.\":\"Todavía no hay clientes. Presiona “+ Nuevo cliente” para agregar el primero.\")+'</div>'}\n$(\"#qc\").addEventListener(\"input\",pintarClientes);\nvar campos={ruc:\"#c-ruc\",razon:\"#c-razon\",telefono:\"#c-tel\",ciudad:\"#c-ciudad\",dirEntrega:\"#c-entrega\",correo:\"#c-correo\",credito:\"#c-credito\"};\nfunction abrirForm(c){c=c||{};Object.keys(campos).forEach(function(k){$(campos[k]).value=c[k]||(k===\"credito\"?\"No\":\"\")});\n $(\"#c-ruc\").readOnly=!!c.ruc;$(\"#f-titulo\").textContent=c.codigo?\"Editar cliente \"+c.codigo:\"Nuevo cliente\";$(\"#f-msg\").textContent=\"\";$(\"#f-cli\").hidden=false;$(\"#c-razon\").focus();window.scrollTo(0,$(\"#f-cli\").offsetTop-10)}\n$(\"#nuevo-cli\").onclick=function(){abrirForm(null);$(\"#c-ruc\").focus()};\n$(\"#c-cancelar\").onclick=function(){$(\"#f-cli\").hidden=true};\n$(\"#f-cli\").addEventListener(\"submit\",function(e){e.preventDefault();var c={};Object.keys(campos).forEach(function(k){c[k]=$(campos[k]).value.trim()});\n var n=c.ruc.replace(/\\D/g,\"\").length;if(n!==10&&n!==13){$(\"#f-msg\").innerHTML='<span class=\"err\">El RUC debe tener 13 números o la cédula 10.</span>';return}\n if(!c.razon){$(\"#f-msg\").innerHTML='<span class=\"err\">Escribe la razón social.</span>';return}\n var b=$(\"#c-guardar\");b.disabled=true;$(\"#f-msg\").textContent=\"Guardando…\";\n google.script.run.withSuccessHandler(function(cod){b.disabled=false;$(\"#f-msg\").innerHTML='<span class=\"okmsg\">Guardado como '+esc(cod)+'.</span>';setTimeout(function(){$(\"#f-cli\").hidden=true},1200);cargarClientes()})\n  .withFailureHandler(function(err){b.disabled=false;$(\"#f-msg\").innerHTML='<span class=\"err\">'+esc(err.message)+'</span>'}).guardarClientePanel(c)});\n\ncargar();setInterval(function(){if(!$(\"#v-ped\").hidden)cargar()},60000);\n</script></body></html>\n";

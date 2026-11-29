/**
 * Panel de pedidos (Google Apps Script)
 * Pega TODO este archivo en Extensiones > Apps Script de tu hoja de Google.
 * - doPost: recibe cada pedido de la página pública y lo guarda como una fila.
 * - doGet: muestra tu panel privado para ver y marcar los pedidos.
 */
var HOJA = 'Pedidos';
var COLUMNAS = ['Recibido', 'Pedido', 'Tipo', 'Nombre', 'Negocio', 'Teléfono', 'Ciudad', 'Dirección', 'Entrega', 'Productos', 'Notas', 'Estado',
  'Código cliente', 'RUC / Cédula', 'Razón social', 'Dirección factura', 'Correo factura'];
var HOJA_CLIENTES = 'Clientes';
var COL_CLIENTES = ['Código cliente', 'RUC / Cédula', 'Razón social', 'Dirección factura', 'Correo factura', 'Teléfono', 'Ciudad', 'Creado', 'Último pedido', 'Crédito autorizado'];
var OPC_CREDITO = ['No', '8 días', '15 días', '30 días'];
var ESTADOS = ['pendiente', 'proceso', 'atendido'];

function hoja_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(COLUMNAS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUMNAS.length).setFontWeight('bold');
  } else if (sh.getLastColumn() < COLUMNAS.length) {
    // Hoja creada con la versión anterior: agrega las columnas nuevas al final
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
    sh.getRange(1, 1, 1, COL_CLIENTES.length).setFontWeight('bold');
    sh.getRange('B:B').setNumberFormat('@');
  }
  if (sh.getLastColumn() < COL_CLIENTES.length) {
    // Agrega la columna "Crédito autorizado" con una lista para elegir
    sh.getRange(1, 1, 1, COL_CLIENTES.length).setValues([COL_CLIENTES]).setFontWeight('bold');
    sh.getRange(2, 10, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(OPC_CREDITO, true).setAllowInvalid(false).build());
  }
  return sh;
}

/** Días de crédito autorizados para un cliente (0 = sin crédito). */
function diasCredito_(valor) {
  var m = String(valor || '').match(/\d+/);
  return m ? +m[0] : 0;
}

/** Busca el cliente por RUC/cédula; si no existe lo crea con el siguiente código (CLI-0001, CLI-0002…). */
function codigoCliente_(d) {
  var ruc = String(d['RUC / Cédula'] || '').replace(/\D/g, '');
  if (!ruc) return '';
  var sh = hojaClientes_();
  var n = sh.getLastRow();
  var datos = [txt_(d['Razón social'], 200), txt_(d['Dirección factura'], 250), txt_(d['Correo factura'], 120), txt_(d['Teléfono'], 60), txt_(d['Ciudad'], 80)];
  if (n > 1) {
    var filas = sh.getRange(2, 1, n - 1, 2).getValues();
    for (var i = 0; i < filas.length; i++) {
      if (String(filas[i][1]).replace(/\D/g, '') === ruc) {
        // Cliente existente: solo actualiza los datos que vinieron llenos
        var actuales = sh.getRange(i + 2, 3, 1, 5).getValues()[0];
        sh.getRange(i + 2, 3, 1, 5).setValues([datos.map(function (v, k) { return v ? v : actuales[k]; })]);
        sh.getRange(i + 2, 9).setValue(new Date());
        var guardado = sh.getRange(i + 2, 3, 1, 3).getValues()[0];
        d['Razón social'] = guardado[0]; d['Dirección factura'] = guardado[1]; d['Correo factura'] = guardado[2];
        return String(filas[i][0]);
      }
    }
  }
  var max = 0;
  if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) {
    var m = String(r[0]).match(/(\d+)$/); if (m) max = Math.max(max, +m[1]);
  });
  var codigo = 'CLI-' + ('0000' + (max + 1)).slice(-4);
  sh.appendRow([codigo, ruc].concat(datos).concat([new Date(), new Date()]));
  return codigo;
}

/** Solo la dueña de la hoja puede ver el panel. */
function esDuena_() {
  var activo = Session.getActiveUser().getEmail();
  return !!activo && activo === Session.getEffectiveUser().getEmail();
}
function exigirDuena_() { if (!esDuena_()) throw new Error('Acceso restringido'); }

function txt_(v, max) { return String(v == null ? '' : v).slice(0, max || 500); }

/** Recibe un pedido de la página pública. */
function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!d['Pedido'] || !d['Negocio'] || !d['Productos']) throw new Error('Pedido incompleto');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    var cliente = '';
    try {
      cliente = codigoCliente_(d);
      var pago = String(d['Forma de pago'] || '');
      var pide = /cr[eé]dito/i.test(pago) ? diasCredito_(pago) : 0;
      if (pide && !/pendiente/i.test(pago)) {
        var info = buscarCliente_(d['RUC / Cédula']);
        if (!info.encontrado || !info.credito || pide > info.credito) {
          d['Notas'] = String(d['Notas'] || '').replace(pago, pago + ' (PENDIENTE DE CONFIRMAR)');
        }
      }
      hoja_().getRange('N:N').setNumberFormat('@');
      hoja_().appendRow([
        new Date(), txt_(d['Pedido'], 20), txt_(d['Tipo'], 20), txt_(d['Nombre'], 120), txt_(d['Negocio'], 160),
        txt_(d['Teléfono'], 60), txt_(d['Ciudad'], 80), txt_(d['Dirección'], 200), txt_(d['Fecha de entrega'], 20),
        txt_(d['Productos'], 5000), txt_(d['Notas'], 1000), 'pendiente',
        cliente, String(d['RUC / Cédula'] || '').replace(/\D/g, ''), txt_(d['Razón social'], 200),
        txt_(d['Dirección factura'], 250), txt_(d['Correo factura'], 120)
      ]);
    } finally { lock.releaseLock(); }
    return ContentService.createTextOutput(JSON.stringify({ ok: true, cliente: cliente })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

/** Busca un cliente por RUC para la página pública (solo devuelve datos parciales). */
function buscarCliente_(rucTexto) {
  var ruc = String(rucTexto || '').replace(/\D/g, '');
  var res = { encontrado: false };
  if (ruc.length !== 10 && ruc.length !== 13) return res;
  var sh = hojaClientes_();
  var n = sh.getLastRow();
  if (n < 2) return res;
  var filas = sh.getRange(2, 1, n - 1, 5).getValues();
  for (var i = 0; i < filas.length; i++) {
    if (String(filas[i][1]).replace(/\D/g, '') === ruc) {
      return { encontrado: true, cliente: String(filas[i][0]), razon: String(filas[i][2]),
        credito: diasCredito_(sh.getRange(i + 2, 10).getValue()),
        correo: ocultarCorreo_(String(filas[i][4])), direccion: ocultarTexto_(String(filas[i][3])) };
    }
  }
  return res;
}
function ocultarCorreo_(c) {
  var m = c.match(/^(.)[^@]*(@.+)$/);
  return m ? m[1] + '***' + m[2] : '';
}
function ocultarTexto_(t) { return t ? t.slice(0, 12) + (t.length > 12 ? '…' : '') : ''; }

/** Muestra el panel privado, o responde la búsqueda de cliente por RUC. */
function doGet(e) {
  if (e && e.parameter && e.parameter.ruc) {
    Utilities.sleep(300);
    return ContentService.createTextOutput(JSON.stringify(buscarCliente_(e.parameter.ruc))).setMimeType(ContentService.MimeType.JSON);
  }
  if (!esDuena_()) return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Acceso restringido.</p>');
  hoja_();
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
      pedido: r[1], tipo: r[2], nombre: r[3], negocio: r[4], telefono: r[5], ciudad: r[6],
      direccion: r[7], entrega: r[8] instanceof Date ? Utilities.formatDate(r[8], Session.getScriptTimeZone(), 'dd/MM/yyyy') : String(r[8] || ''),
      productos: String(r[9] || ''), notas: r[10], estado: String(r[11] || 'pendiente'),
      cliente: r[12] || '', ruc: String(r[13] || ''), razon: r[14] || '', dirFactura: r[15] || '', correoFactura: r[16] || ''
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

var PANEL_HTML = '<!doctype html><html lang="es"><head><meta charset="utf-8">' +
'<style>' +
':root{--bg:#f3f5f8;--paper:#fff;--ink:#18222f;--muted:#5d6b7c;--line:#d8dee7;--accent:#1f4fd1;--accent-soft:#e6ecfb;--ok:#1d7a4a;--ok-soft:#e2f3ea;--warn:#a35c00;--warn-soft:#fdf0dc}' +
'@media (prefers-color-scheme:dark){:root{--bg:#0f141b;--paper:#171e28;--ink:#e7ecf3;--muted:#97a3b3;--line:#2a3442;--accent:#7aa2ff;--accent-soft:#1c2a47;--ok:#5fd19a;--ok-soft:#173528;--warn:#f2b156;--warn-soft:#3a2a12;color-scheme:dark}}' +
'*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}' +
'.wrap{max-width:760px;margin:0 auto;padding:20px 16px 48px;display:flex;flex-direction:column;gap:14px}' +
'h1{margin:0;font-size:1.6rem}.sub{margin:0;color:var(--muted);font-size:.9rem}' +
'.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}' +
'.chip{border:1px solid var(--line);background:var(--paper);color:var(--ink);border-radius:999px;padding:7px 13px;font:inherit;font-size:.88rem;cursor:pointer}' +
'.chip[aria-pressed=true]{background:var(--ink);color:var(--paper);border-color:var(--ink)}' +
'input[type=search]{flex:1;min-width:160px;font:inherit;font-size:16px;padding:8px 11px;border:1px solid var(--line);border-radius:9px;background:var(--paper);color:var(--ink)}' +
'.order{background:var(--paper);border:1px solid var(--line);border-left:5px solid var(--warn);border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;gap:6px}' +
'.order.proceso{border-left-color:var(--accent)}.order.atendido{border-left-color:var(--ok);opacity:.85}' +
'.top{display:flex;flex-wrap:wrap;justify-content:space-between;gap:6px}.who{font-weight:600}' +
'.meta{color:var(--muted);font-size:.86rem;display:flex;flex-wrap:wrap;gap:2px 14px}.code{font-family:ui-monospace,Menlo,monospace}' +
'.pill{font-size:.72rem;font-weight:700;letter-spacing:.05em;text-transform:uppercase;padding:3px 9px;border-radius:999px;background:var(--warn-soft);color:var(--warn)}' +
'.pill.proceso{background:var(--accent-soft);color:var(--accent)}.pill.atendido{background:var(--ok-soft);color:var(--ok)}' +
'ul{margin:0;padding-left:18px}.acts{display:flex;flex-wrap:wrap;gap:6px}' +
'.acts button{border:1px solid var(--line);background:var(--bg);color:var(--ink);border-radius:8px;padding:6px 10px;font:inherit;font-size:.85rem;cursor:pointer}' +
'.empty{color:var(--muted);text-align:center;padding:28px 12px;border:1px dashed var(--line);border-radius:12px}' +
'.err{color:#b42318}' +
'</style></head><body><div class="wrap">' +
'<div><h1>Panel de pedidos</h1><p class="sub" id="upd">Cargando…</p></div>' +
'<div class="bar" id="filtros"></div>' +
'<div class="bar"><input type="search" id="q" placeholder="Buscar cliente, RUC, producto o número"><button class="chip" id="recargar">Actualizar</button></div>' +
'<div id="lista"></div></div>' +
'<script>' +
'var EST={pendiente:"Pendiente",proceso:"En proceso",atendido:"Atendido"};var datos=[],filtro="pendiente";' +
'function esc(v){return String(v==null?"":v).replace(/[&<>"\']/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;","\'":"&#39;"}[c]})}' +
'function fecha(ms){return ms?new Date(ms).toLocaleString("es",{day:"numeric",month:"short",hour:"2-digit",minute:"2-digit"}):""}' +
'function cargar(){document.getElementById("upd").textContent="Actualizando…";google.script.run.withSuccessHandler(function(d){datos=d;pintar();document.getElementById("upd").textContent="Actualizado "+new Date().toLocaleTimeString("es",{hour:"2-digit",minute:"2-digit"})+". Se actualiza solo cada minuto."}).withFailureHandler(function(e){document.getElementById("upd").innerHTML="<span class=err>No se pudo cargar: "+esc(e.message)+"</span>"}).obtenerPedidos()}' +
'function pintar(){var q=document.getElementById("q").value.trim().toLowerCase();' +
'var cuenta=function(k){return datos.filter(function(o){return o.estado===k}).length};' +
'var f=[["pendiente","Pendientes"],["proceso","En proceso"],["atendido","Atendidos"],["todos","Todos"]];' +
'document.getElementById("filtros").innerHTML=f.map(function(x){return "<button class=chip data-f=\\""+x[0]+"\\" aria-pressed=\\""+(filtro===x[0])+"\\">"+x[1]+" <b>"+(x[0]==="todos"?datos.length:cuenta(x[0]))+"</b></button>"}).join("");' +
'var vis=datos.filter(function(o){return (filtro==="todos"||o.estado===filtro)&&(!q||[o.pedido,o.negocio,o.nombre,o.productos,o.ciudad,o.cliente,o.ruc,o.razon].join(" ").toLowerCase().indexOf(q)>=0)});' +
'document.getElementById("lista").innerHTML=vis.length?vis.map(function(o){var items=o.productos.split(" | ").map(function(p){return "<li>"+esc(p)+"</li>"}).join("");' +
'var acts=Object.keys(EST).filter(function(k){return k!==o.estado}).map(function(k){return "<button data-fila=\\""+o.fila+"\\" data-pedido=\\""+esc(o.pedido)+"\\" data-st=\\""+k+"\\">Marcar "+EST[k].toLowerCase()+"</button>"}).join("");' +
'return "<article class=\\"order "+esc(o.estado)+"\\"><div class=top><div><span class=who>"+esc(o.negocio)+"</span> · "+esc(o.tipo)+"</div><span class=\\"pill "+esc(o.estado)+"\\">"+esc(EST[o.estado]||o.estado)+"</span></div>"+' +
'"<div class=meta><span class=code>"+esc(o.pedido)+"</span><span>"+fecha(o.recibido)+"</span>"+(o.entrega?"<span>Entrega: "+esc(o.entrega)+"</span>":"")+"</div>"+' +
'"<div class=meta><span>"+esc(o.nombre)+"</span>"+(o.telefono?"<span>"+esc(o.telefono)+"</span>":"")+"<span>"+esc([o.direccion,o.ciudad].filter(Boolean).join(", "))+"</span></div>"+' +
'(o.cliente||o.ruc?"<div class=meta>"+(o.cliente?"<span class=code>"+esc(o.cliente)+"</span>":"")+(o.ruc?"<span>RUC "+esc(o.ruc)+"</span>":"")+(o.razon?"<span>"+esc(o.razon)+"</span>":"")+(o.correoFactura?"<span>"+esc(o.correoFactura)+"</span>":"")+(o.dirFactura?"<span>Factura: "+esc(o.dirFactura)+"</span>":"")+"</div>":"")+' +
'"<ul>"+items+"</ul>"+(o.notas?"<div class=meta>Notas: "+esc(o.notas)+"</div>":"")+"<div class=acts>"+acts+"</div></article>"}).join("<div style=height:10px></div>"):"<div class=empty>"+(filtro==="pendiente"?"No hay pedidos pendientes.":"No hay pedidos en esta lista.")+"</div>"}' +
'document.addEventListener("click",function(e){var c=e.target.closest(".chip[data-f]");if(c){filtro=c.getAttribute("data-f");pintar();return}' +
'var b=e.target.closest("button[data-st]");if(b){b.disabled=true;var st=b.getAttribute("data-st"),fila=+b.getAttribute("data-fila"),ped=b.getAttribute("data-pedido");' +
'google.script.run.withSuccessHandler(function(){datos.forEach(function(o){if(o.fila===fila)o.estado=st});pintar()}).withFailureHandler(function(err){b.disabled=false;document.getElementById("upd").innerHTML="<span class=err>"+esc(err.message)+"</span>"}).cambiarEstado(fila,ped,st)}});' +
'document.getElementById("q").addEventListener("input",pintar);document.getElementById("recargar").onclick=cargar;' +
'cargar();setInterval(cargar,60000);' +
'</script></body></html>';

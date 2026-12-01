# Genera panel/Codigo.gs (el archivo que se pega en Apps Script) desde panel/src/
import json, pathlib
here = pathlib.Path(__file__).parent
base = (here / 'src' / 'codigo_base.gs').read_text(encoding='utf-8')
html = (here / 'src' / 'panel.html').read_text(encoding='utf-8')
import re
idx = (here.parent / 'index.html').read_text(encoding='utf-8')
cat = re.search(r'(?:const|let) CATALOGO=(\[.*?\]);\n', idx).group(1)
(here / 'Codigo.gs').write_text(base.rstrip() + '\n\n// Lista inicial para crear la hoja Productos (solo se usa la primera vez)\nvar CATALOGO_INICIAL = ' + cat + ';\n\nvar PANEL_HTML = ' + json.dumps(html, ensure_ascii=False) + ';\n', encoding='utf-8')
print('ok')

# Página de la app (compras.html): el mismo panel de Compras/Proveedores, pero entra con clave y habla con el servidor por internet
sheet_url = re.search(r'const SHEET_URL="([^"]+)"', idx).group(1)
cat_demo = json.dumps([{'c':p['c'],'g':p.get('g',''),'n':p['n'],'i':(0 if p.get('i')==0 else 15)} for p in json.loads(cat)], ensure_ascii=False)
shim = '''<script>
var CAT_DEMO='''+cat_demo+''';
var MODO_APP=true,SHEET_URL=%s,CLAVE="";
var ACC=["obtenerCompras","guardarProveedor","guardarOC","enviarOC","estadoOC","guardarDatosEmpresa","pdfOC"];
function llamar(a,args){return fetch(SHEET_URL,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify({_tipo:"compras",clave:CLAVE,accion:a,args:args})}).then(function(r){return r.json()})}
function runner(s,f){var r={withSuccessHandler:function(x){return runner(x,f)},withFailureHandler:function(x){return runner(s,x)}};
 ACC.forEach(function(a){r[a]=function(){if(DEMO){var args=[].slice.call(arguments);setTimeout(function(){try{s&&s(demoRun(a,args))}catch(e){f&&f({message:e.message})}},150);return}llamar(a,[].slice.call(arguments)).then(function(j){if(j.ok)s&&s(j.v);else{if(j.clave)salir(j.error);f&&f({message:j.error})}})
  .catch(function(){f&&f({message:"No hay conexión. Revise su internet e intente de nuevo."})})}});return r}
var DEMO=false,DEMO_D={proveedores:[{codigo:"PRHRJ567020",razon:"DISTRIBUIDORA EJEMPLO S.A.",ruc:"1790000000001",contacto:"Juan Pérez",correo:"ventas@ejemplo.ec",telefono:"0990000000",direccion:"Av. Ejemplo y Calle 1, Quito",pago:"Crédito 30 días"},{codigo:"PRHRJ567021",razon:"PROVEEDOR DE MUESTRA CÍA. LTDA.",ruc:"0990000000001",contacto:"Ana Torres",correo:"",telefono:"0980000000",direccion:"Guayaquil",pago:"Contado"}],
 productos:CAT_DEMO,ocs:[],precios:{},empresa:{ruc:"",direccion:"",telefono:""}};
function demoRun(a,args){var d=DEMO_D,x=args[0];
 if(a==="obtenerCompras")return JSON.parse(JSON.stringify(d));
 if(a==="guardarProveedor"){x.ruc=String(x.ruc).replace(/\\D/g,"");x.razon=x.razon.toUpperCase();var ex=d.proveedores.filter(function(p){return p.codigo===x.codigo||p.ruc===x.ruc})[0];
  if(!ex){x.codigo="PRHRJ567"+String(20+d.proveedores.length).padStart(3,"0");d.proveedores.push(x)}else{x.codigo=ex.codigo;d.proveedores=d.proveedores.map(function(p){return p===ex?x:p})}return x.codigo}
 if(a==="guardarOC"){if(x.proveedor)x.codProv=demoRun("guardarProveedor",[x.proveedor]);var p=d.proveedores.filter(function(q){return q.codigo===x.codProv})[0];var ls=x.lineas.map(function(l){var t=Math.round(l.cant*l.precio*100)/100;d.precios[l.c]=+l.precio;return {c:l.c,n:l.n,u:l.u,cant:+l.cant,precio:+l.precio,total:t}});
  var sub=ls.reduce(function(s,l){return s+l.total},0),iva=Math.round(x.lineas.reduce(function(s,l,k){return s+(l.iva===0?0:ls[k].total)},0)*15)/100,num=x.oc||"OC-"+String(d.ocs.length+1).padStart(4,"0");
  var o={fila:0,fecha:Date.now(),oc:num,estado:"Borrador",codProv:p.codigo,proveedor:p.razon,correo:p.correo,entrega:x.entrega,lugar:x.lugar,pago:x.pago,obs:x.obs,pdf:"#",enviada:0,total:sub+iva,
   productos:ls.map(function(l){return l.cant+" "+l.u+" - "+l.n+" ["+l.c+"] a $"+l.precio.toFixed(2)}).join(" | "),detalle:{lineas:ls,entrega:x.entrega}};
  d.ocs=d.ocs.filter(function(q){return q.oc!==num});d.ocs.unshift(o);return {oc:num,pdf:"#",total:o.total}}
 if(a==="estadoOC"){d.ocs.forEach(function(o){if(o.oc===x)o.estado=args[1]});return true}
 if(a==="guardarDatosEmpresa"){d.empresa=x;return x}
 if(a==="enviarOC")throw new Error("Esto es un ejemplo: no se envió nada al proveedor.");
 if(a==="pdfOC")throw new Error("Esto es un ejemplo: el PDF se crea cuando use su clave.");}
var google={script:{run:runner()}};
function guardada(){try{return localStorage.getItem("compras-clave")||sessionStorage.getItem("compras-clave")||""}catch(e){return ""}}
function salir(m){if(DEMO){location.reload();return}CLAVE="";try{localStorage.removeItem("compras-clave");sessionStorage.removeItem("compras-clave")}catch(e){}
 document.getElementById("login").hidden=false;document.getElementById("app").hidden=true;document.getElementById("l-msg").textContent=m||"";document.getElementById("l-clave").value=""}
window.iniciarApp=function(){document.getElementById("t-ped").hidden=document.getElementById("t-cli").hidden=true;document.querySelector("h1").textContent="Administración";
 document.getElementById("upd").textContent="Solo administración";document.getElementById("upd").insertAdjacentHTML("beforebegin",'<p class="sub"><a href="./" style="color:var(--accent)">← Inicio</a> · <a href="#" id="salir" style="color:var(--accent)">Salir</a></p>');
 document.getElementById("salir").onclick=function(e){e.preventDefault();salir("Sesión cerrada.")};
 document.getElementById("l-demo").onclick=function(){DEMO=true;document.getElementById("upd").innerHTML='<span class="pend">EJEMPLO: datos de muestra, nada se guarda ni se envía.</span>';document.getElementById("login").hidden=true;document.getElementById("app").hidden=false;vista("com")};
 var entrar=function(c,rec){var b=document.getElementById("l-btn"),m=document.getElementById("l-msg");CLAVE=c;b.disabled=true;m.textContent="Revisando…";
  llamar("obtenerCompras",[]).then(function(j){b.disabled=false;if(!j.ok){CLAVE="";m.textContent=j.error;document.getElementById("login").hidden=false;return}
   try{(rec?localStorage:sessionStorage).setItem("compras-clave",c)}catch(e){}
   m.textContent="";document.getElementById("login").hidden=true;document.getElementById("app").hidden=false;vista("com")}).catch(function(){b.disabled=false;CLAVE="";m.textContent="No hay conexión. Intente de nuevo."})};
 document.getElementById("f-login").onsubmit=function(e){e.preventDefault();var c=document.getElementById("l-clave").value;if(c)entrar(c,document.getElementById("l-rec").checked)};
 var g=guardada();if(g)entrar(g,!!(function(){try{return localStorage.getItem("compras-clave")}catch(e){}})())};
</script>''' % json.dumps(sheet_url)
login = '''<div id="login" class="wrap" style="max-width:420px;padding-top:12vh"><form class="card" id="f-login">
<img src="logo.png?v=1" alt="Corporación HRJEF" style="height:64px;width:auto;align-self:flex-start;border-radius:10px">
<h2>Administración</h2><p class="sub">Escriba su clave.</p>
<label>Clave<input id="l-clave" type="password" autocomplete="current-password" required></label>
<label style="flex-direction:row;align-items:center;gap:8px;font-weight:500"><input type="checkbox" id="l-rec" style="width:auto"> Recordar en este teléfono</label>
<p class="sub err" id="l-msg"></p><button class="btn" id="l-btn" type="submit">Entrar</button>
<button class="btn sec" id="l-demo" type="button">Ver ejemplo sin clave</button>
<a href="./" class="sub" style="color:var(--accent)">← Volver al inicio</a></form></div>'''
page = html.replace('<head><meta charset="utf-8">', '<head><meta charset="utf-8">\n<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">\n<meta name="robots" content="noindex">\n<title>Administración HRJEF</title>\n<link rel="manifest" href="manifest.webmanifest">\n<link rel="icon" href="icon-192.png">', 1)
page = page.replace('<body><div class="wrap">', '<body>' + login + '\n<div class="wrap" id="app" hidden>', 1)
page = page.replace('</div>\n<script>', '</div>\n' + shim + '\n<script>', 1)
(here.parent / 'admin.html').write_text('<!-- Generado por panel/build.py desde panel/src/panel.html; no editar a mano -->\n' + page, encoding='utf-8')
print('admin.html ok')

/**
 * RÍO CUARTO HIELO - Backend para GitHub Pages + Google Sheets.
 * Configurar ADMIN_EMAIL y ADMIN_PASSWORD en Configuración del proyecto > Propiedades del script.
 */
const APP = {
  SHEETS: {CONFIG:'Config', PRODUCTS:'Productos', ORDERS:'Pedidos', CUSTOMERS:'Clientes', EXPENSES:'Gastos', MOVEMENTS:'Movimientos'},
  DEFAULTS: {
    ADMIN_EMAIL:'enzo.bossano8@gmail.com',
    ADMIN_PASSWORD:'',
    BANK_ALIAS:'Enzuna.usuario',
    BANK_HOLDER:'ENZO IVAN BOSSANO',
    BANK_CBU:'0000003100009748838625',
    COST_2:'0'
  }
};

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action;
    if (action === 'health') return json_({ok:true,data:{status:'online',app:'Rio Cuarto Hielo'}});
    if (action === 'mp_return') return json_({ok:true,data:{message:'Volvé a la tienda para consultar el estado del pago.'}});
    return json_({ok:true,data:{message:'API de Río Cuarto Hielo activa. Usá POST para operar.'}});
  } catch (err) { return json_({ok:false,error:err.message}); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '');
    // Webhook de Mercado Pago (Orders): se verifica consultando la order con el Access Token.
    if (req.type === 'order' || req.topic === 'order' || (req.data && req.data.id && !action)) {
      const mpId = String((req.data && req.data.id) || req.id || (e && e.parameter && e.parameter['data.id']) || '');
      if (mpId) processMercadoPagoOrder_(mpId);
      return json_({ok:true,received:true});
    }
    if (!action) throw new Error('Acción no especificada.');
    if (action === 'publicData') return json_({ok:true,data:publicData_()});
    if (action === 'createOrder') {
      lock.waitLock(20000);
      try { return json_({ok:true,data:createOrder_(req.order || {})}); }
      finally { lock.releaseLock(); }
    }
    if (action === 'createMpCheckout') return json_({ok:true,data:createMercadoPagoCheckout_(req.orderId,req.returnUrl)});
    if (action === 'verifyMpOrder') return json_({ok:true,data:verifyMercadoPagoOrderForClient_(req.orderId)});
    if (action === 'adminLogin') return json_({ok:true,data:adminLogin_(req.password)});
    if (action === 'adminLogout') return json_({ok:true,data:adminLogout_(req.token)});
    requireAdmin_(req.token);
    if (action === 'adminDashboard') return json_({ok:true,data:adminDashboard_()});
    if (action === 'updateOrder') {
      lock.waitLock(20000);
      try { return json_({ok:true,data:updateOrder_(req.id, req.status)}); }
      finally { lock.releaseLock(); }
    }
    if (action === 'markPaid') return json_({ok:true,data:markPaid_(req.id)});
    if (action === 'addStock') return json_({ok:true,data:addStock_(req.weight,req.qty,req.note)});
    if (action === 'addExpense') return json_({ok:true,data:addExpense_(req)});
    if (action === 'saveCosts') return json_({ok:true,data:saveCosts_(req)});
    if (action === 'savePrices') return json_({ok:true,data:savePrices_(req)});
    if (action === 'saveTransfer') return json_({ok:true,data:saveTransfer_(req)});
    if (action === 'exportData') return json_({ok:true,data:exportData_(req.kind)});
    throw new Error('Acción desconocida.');
  } catch (err) {
    return json_({ok:false,error:String(err && err.message ? err.message : err)});
  }
}


// ================= MERCADO PAGO CHECKOUT PRO (ORDERS API) =================
// Access Token privado: Configuración del proyecto > Propiedades del script > MP_ACCESS_TOKEN.
// No guardar credenciales en HTML, Sheets ni propiedades de usuario.
function mpToken_(){
  const token=PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN');
  if(!token)throw new Error('Falta configurar MP_ACCESS_TOKEN en las Propiedades del script.');
  return token.trim();
}
function orderColumns_(){
  const sh=getSheet_(APP.SHEETS.ORDERS);let h=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);
  ['MPOrderID','MPCheckoutURL','MPStatus','MPIdempotencyKey'].forEach(name=>{if(h.indexOf(name)<0){const col=sh.getLastColumn()+1;sh.getRange(1,col).setValue(name);h.push(name);}});
  return {sheet:sh,headers:h};
}
function findOrderRow_(orderId){
  const sh=getSheet_(APP.SHEETS.ORDERS),v=sh.getDataRange().getValues();
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(orderId))return {sheet:sh,row:i+1,values:v[i],headers:v[0].map(String)};
  throw new Error('No encontramos el pedido '+orderId+'.');
}
function mpApi_(method,path,body,idempotencyKey){
  const options={method:method,muteHttpExceptions:true,headers:{Authorization:'Bearer '+mpToken_(),Accept:'application/json','Content-Type':'application/json'}};
  if(idempotencyKey)options.headers['X-Idempotency-Key']=idempotencyKey;
  if(body)options.payload=JSON.stringify(body);
  const response=UrlFetchApp.fetch('https://api.mercadopago.com'+path,options);
  const code=response.getResponseCode(),txt=response.getContentText();let data={};try{data=txt?JSON.parse(txt):{}}catch(e){data={message:txt}}
  if(code<200||code>=300)throw new Error('Mercado Pago respondió '+code+': '+String(data.message||data.error||txt||'Error al procesar el pago.').slice(0,350));
  return data;
}
function createMercadoPagoCheckout_(orderId,returnUrl){
  const found=findOrderRow_(orderId),h=found.headers,r=found.values;
  const payCol=h.indexOf('Pago'),statusCol=h.indexOf('EstadoPago'),totalCol=h.indexOf('Total');
  if(payCol<0||String(r[payCol])!=='Mercado Pago')throw new Error('Este pedido no fue registrado para pagar con Mercado Pago.');
  if(statusCol>=0&&String(r[statusCol]).toLowerCase()==='recibido')throw new Error('Este pedido ya figura como pagado.');
  const cols=orderColumns_(),idCol=cols.headers.indexOf('MPOrderID'),urlCol=cols.headers.indexOf('MPCheckoutURL'),keyCol=cols.headers.indexOf('MPIdempotencyKey');
  if(r[idCol]&&r[urlCol])return {orderId:String(r[idCol]),checkoutUrl:String(r[urlCol]),reused:true};
  const q3=Number(r[3])||0,q5=Number(r[4])||0,total=Number(r[totalCol]);
  if(!Number.isFinite(total)||total<=0)throw new Error('El importe del pedido no es válido.');
  const p=products_(),p3=p.find(x=>x.weight===3),p5=p.find(x=>x.weight===5),items=[];
  if(q3)items.push({title:'Bolsa de hielo en cubos 3 kg',quantity:q3,unit_price:(q3>=5?2850:Number(p3.price)).toFixed(2)});
  if(q5)items.push({title:'Bolsa de hielo en cubos 5 kg',quantity:q5,unit_price:(q5>=5?4750:Number(p5.price)).toFixed(2)});
  const fee=Number(r[h.indexOf('CostoEnvío')])||0;if(fee>0)items.push({title:'Envío a domicilio',quantity:1,unit_price:fee.toFixed(2)});
  const calculated=items.reduce((sum,it)=>sum+Number(it.unit_price)*it.quantity,0);
  if(Math.abs(calculated-total)>0.01)throw new Error('El total del pedido no coincide con el detalle. No se creó el pago.');
  const base=String(returnUrl||'');
  if(!/^https:\/\//i.test(base)||base.length>500)throw new Error('La URL de regreso de la tienda no es válida.');
  const sep=base.indexOf('?')>=0?'&':'?';
  const returnBase=base+sep+'rch_order='+encodeURIComponent(String(orderId));
  const body={type:'online',total_amount:total.toFixed(2),external_reference:String(orderId),processing_mode:'manual',capture_mode:'automatic_async',description:'Pedido '+orderId+' - Río Cuarto Hielo',items:items,config:{online:{success_url:returnBase+'&mp_result=success',failure_url:returnBase+'&mp_result=failure',pending_url:returnBase+'&mp_result=pending',auto_return:'approved'}}};
  let idem=String(found.sheet.getRange(found.row,keyCol+1).getValue()||'');
  if(!idem){idem=Utilities.getUuid();found.sheet.getRange(found.row,keyCol+1).setValue(idem);}
  const created=mpApi_('post','/v1/orders',body,idem);
  if(!created.id||!created.checkout_url)throw new Error('Mercado Pago no devolvió el enlace de pago.');
  const row=found.row;cols.sheet.getRange(row,idCol+1).setValue(String(created.id));cols.sheet.getRange(row,urlCol+1).setValue(String(created.checkout_url));cols.sheet.getRange(row,cols.headers.indexOf('MPStatus')+1).setValue(String(created.status||'created'));
  return {orderId:String(created.id),checkoutUrl:String(created.checkout_url),status:String(created.status||'created')};
}
function verifyMercadoPagoOrderForClient_(localOrderId){
  const found=findOrderRow_(localOrderId),h=found.headers,mpCol=h.indexOf('MPOrderID');
  if(mpCol<0||!found.values[mpCol])return {verified:false,message:'Todavía no existe una orden de pago para este pedido.'};
  return processMercadoPagoOrder_(String(found.values[mpCol]));
}
function processMercadoPagoOrder_(mpOrderId){
  const remote=mpApi_('get','/v1/orders/'+encodeURIComponent(mpOrderId));
  const external=String(remote.external_reference||'');if(!external)throw new Error('La orden de Mercado Pago no tiene referencia externa.');
  const found=findOrderRow_(external),h=found.headers,r=found.values;
  const mpCol=h.indexOf('MPOrderID'),totalCol=h.indexOf('Total'),paidCol=h.indexOf('EstadoPago'),orderStatusCol=h.indexOf('Estado');
  if(mpCol<0||String(r[mpCol])!==String(mpOrderId))throw new Error('La orden de pago no coincide con el pedido local.');
  const expected=Number(r[totalCol]),remoteTotal=Number(remote.total_amount),paid=Number(remote.total_paid_amount||0);
  if(!Number.isFinite(expected)||Math.abs(expected-remoteTotal)>0.01)throw new Error('El importe de Mercado Pago no coincide con el pedido.');
  const status=String(remote.status||'').toLowerCase(),detail=String(remote.status_detail||'').toLowerCase();
  found.sheet.getRange(found.row,h.indexOf('MPStatus')+1).setValue(status+(detail?' / '+detail:''));
  // Sólo se marca pagado si la API oficial confirma la orden procesada y el total efectivamente acreditado.
  if(status==='processed'&&paid+0.001>=expected){
    if(String(r[paidCol]).toLowerCase()!=='recibido')found.sheet.getRange(found.row,paidCol+1).setValue('Recibido');
    if(String(r[orderStatusCol]).toLowerCase()==='pendiente')found.sheet.getRange(found.row,orderStatusCol+1).setValue('Confirmado');
    return {verified:true,paid:true,status:status,message:'Pago aprobado y verificado por Mercado Pago.'};
  }
  if(status==='failed'||status==='canceled'||status==='refunded'){
    found.sheet.getRange(found.row,paidCol+1).setValue(status==='refunded'?'Reembolsado':status==='canceled'?'Cancelado':'Rechazado');
    return {verified:true,paid:false,status:status,message:'Mercado Pago informa que el pago no fue aprobado.'};
  }
  return {verified:true,paid:false,status:status||'pending',message:'El pago todavía está pendiente de confirmación.'};
}
// ============================================================================

// Ejecutar una sola vez desde el editor para autorizar las consultas externas de mapas.
function authorizeDeliveryServices(){
  const response=UrlFetchApp.fetch('https://nominatim.openstreetmap.org/status.php',{muteHttpExceptions:true,headers:{'User-Agent':'RioCuartoHielo/1.0 (delivery quote)'}});
  return 'Permiso de consultas de mapas autorizado. Código: '+response.getResponseCode();
}

// Ejecutar manualmente una sola vez si Google solicita permisos para Maps.
function authorizeGoogleMaps(){
  const result=Maps.newGeocoder().setRegion('ar').setLanguage('es').geocode('Río Cuarto, Córdoba, Argentina');
  return 'Servicio de Google Maps autorizado. Estado: '+(result&&result.status?result.status:'sin respuesta');
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abrí Apps Script desde la planilla de Google Sheets y ejecutá setup().');
  ensureSheet_(APP.SHEETS.CONFIG,['Clave','Valor']);
  ensureSheet_(APP.SHEETS.PRODUCTS,['PesoKg','Nombre','Precio','Stock']);
  ensureSheet_(APP.SHEETS.ORDERS,['ID','Fecha','Nombre','Qty3','Qty5','Envío','Dirección','Pago','EstadoPago','Estado','Subtotal','CostoEnvío','Total']);
  ensureSheet_(APP.SHEETS.CUSTOMERS,['Nombre','Pedidos','TotalComprado','ÚltimaCompra']);
  ensureSheet_(APP.SHEETS.EXPENSES,['Fecha','Concepto','Importe']);
  ensureSheet_(APP.SHEETS.MOVEMENTS,['Fecha','Tipo','PesoKg','Cantidad','Referencia','Observación']);
  const cfg = readConfig_();
  Object.keys(APP.DEFAULTS).filter(k=>k!=='ADMIN_PASSWORD').forEach(k=>{if(cfg[k]===undefined || cfg[k]==='') setConfig_(k,APP.DEFAULTS[k]);});
  if (getSheet_(APP.SHEETS.PRODUCTS).getLastRow() < 2) {
    getSheet_(APP.SHEETS.PRODUCTS).getRange(2,1,1,4).setValues([[2,'Bolsa de hielo 2 kg',2700,0]]);
  }
  [APP.SHEETS.CONFIG,APP.SHEETS.PRODUCTS,APP.SHEETS.ORDERS,APP.SHEETS.CUSTOMERS,APP.SHEETS.EXPENSES,APP.SHEETS.MOVEMENTS].forEach(n=>{
    const sh=getSheet_(n); sh.setFrozenRows(1); sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#dff3ff');
  });
  SpreadsheetApp.flush();
  return 'Configuración inicial completada.';
}

function ensureSheet_(name,headers) {
  const ss=SpreadsheetApp.getActiveSpreadsheet(); let sh=ss.getSheetByName(name);
  if(!sh) sh=ss.insertSheet(name);
  if(sh.getLastRow()===0) sh.getRange(1,1,1,headers.length).setValues([headers]);
  return sh;
}
function getSheet_(name){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);if(!sh)throw new Error('Falta la hoja '+name+'. Ejecutá setup().');return sh;}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
function readConfig_(){const sh=getSheet_(APP.SHEETS.CONFIG), vals=sh.getDataRange().getValues(), out={};for(let i=1;i<vals.length;i++)if(vals[i][0])out[String(vals[i][0])]=String(vals[i][1]);return out;}
function setConfig_(key,value){const sh=getSheet_(APP.SHEETS.CONFIG), vals=sh.getDataRange().getValues();for(let i=1;i<vals.length;i++){if(String(vals[i][0])===key){sh.getRange(i+1,2).setValue(String(value));return;}}sh.appendRow([key,String(value)]);}
function config_(key){const c=readConfig_();return c[key]!==undefined?c[key]:(APP.DEFAULTS[key]||'');}
function products_(){const sh=getSheet_(APP.SHEETS.PRODUCTS),v=sh.getDataRange().getValues();return v.slice(1).filter(r=>Number(r[0])===2).map(r=>({weight:2,name:String(r[1]),price:Number(r[2]),stock:Number(r[3])}));}
function productRow_(weight){const sh=getSheet_(APP.SHEETS.PRODUCTS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(Number(v[i][0])===Number(weight))return i+1;throw new Error('Producto no encontrado: '+weight+' kg.');}
function publicData_(){return {products:products_(),deliveryFee:0,transfer:{alias:config_('BANK_ALIAS'),holder:config_('BANK_HOLDER'),cbu:config_('BANK_CBU')}};}
function createOrder_(o){
  const name=String(o.name||'').trim(),phone=String(o.phone||'').trim(),q2=integer_(o.qty2),payment=String(o.payment||'');
  if(!name||name.length>100)throw new Error('Ingresá un nombre válido.');
  if(phone.replace(/\\D/g,'').length<8||phone.length>25)throw new Error('Ingresá un teléfono de contacto válido.');
  if(q2<1||q2>100)throw new Error('Seleccioná entre 1 y 100 bolsas de 2 kg.');
  if(['Mercado Pago','Efectivo','Transferencia'].indexOf(payment)<0)throw new Error('Seleccioná una forma de pago válida.');
  const product=products_().find(p=>p.weight===2);
  if(!product)throw new Error('La bolsa de 2 kg todavía no está configurada en el inventario.');
  if(q2>product.stock)throw new Error('Stock insuficiente de bolsas de 2 kg. Disponibles: '+product.stock);
  const unitPrice=2700;
  const subtotal=q2*unitPrice,total=subtotal;
  const id='RCH-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyMMdd-HHmmss')+'-'+Math.floor(100+Math.random()*900);
  const now=new Date(),sh=getSheet_(APP.SHEETS.ORDERS);
  let headers=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);
  const ensureCol=name=>{let col=headers.indexOf(name)+1;if(!col){col=sh.getLastColumn()+1;sh.getRange(1,col).setValue(name);headers.push(name);}return col;};
  const phoneCol=ensureCol('Teléfono'),qty2Col=ensureCol('Qty2');
  const row=[id,now,name,0,0,'','',payment,'Pendiente','Pendiente',subtotal,0,total];
  while(row.length<Math.max(phoneCol,qty2Col)-1)row.push('');
  row[phoneCol-1]=phone;row[qty2Col-1]=q2;sh.appendRow(row);
  changeStock_(2,-q2,'Venta',id,'Compra web · bolsas de 2 kg');
  updateCustomer_(name,total,now);
  return {orderId:id,total:total,subtotal:subtotal,unitPrice:unitPrice,qty2:q2};
}

// Cotización de reparto: Río Cuarto queda fijado en el servidor.
// Primero usa el geocodificador/ruteador nativo de Google Apps Script; si no responde,
// prueba OpenStreetMap como alternativa. El cliente sólo informa calle y altura.
function quoteDelivery_(address,qty3,qty5,lat,lon){
  const street=normalizeStreetAddress_(address);
  if(!street)throw new Error('Ingresá calle y altura. Ejemplo: LINIERS 311.');
  const cache=CacheService.getScriptCache();
  const key='rch_route_v3_'+Utilities.base64EncodeWebSafe(street.toLowerCase()).slice(0,150);
  let route=null;const saved=cache.get(key);if(saved){try{route=JSON.parse(saved)}catch(e){route=null}}
  if(!route){
    const fullAddress=street+', Río Cuarto, Córdoba, Argentina';
    try{route=googleRoute_(fullAddress)}catch(googleError){
      try{route=osmRoute_(street)}catch(osmError){
        throw new Error('No pudimos ubicar esa calle y altura en Río Cuarto. Revisá que el nombre de la calle y el número estén bien escritos. Si sigue fallando, escribinos por WhatsApp.');
      }
    }
    cache.put(key,JSON.stringify(route),21600);
  }
  const km=Number(route.distanceKm),free=(Number(qty3)+Number(qty5)>=5);
  let fee=0,outOfArea=false;
  if(km<=3)fee=1200;else if(km<=5)fee=1800;else if(km<=8)fee=2800;else if(km<=10)fee=3500;else{fee=0;outOfArea=true;}
  if(free&&!outOfArea)fee=0;
  return {ok:true,distanceKm:km,fee:fee,freeDelivery:free,outOfArea:outOfArea,message:outOfArea?'La dirección supera los 10 km. Consultanos para coordinar el envío.':'',addressKey:street.toLowerCase()};
}
function normalizeStreetAddress_(value){
  let s=String(value||'').trim().toLocaleUpperCase('es-AR').replace(/\s+/g,' ');
  s=s.replace(/,?\s*(R[IÍ]O CUARTO|CORDOBA|C[ÓO]RDOBA|ARGENTINA).*$/i,'').trim();
  if(s.length<3||s.length>120)return '';
  // Requiere calle + altura, pero no barrio ni localidad.
  if(!/^[A-ZÁÉÍÓÚÜÑ0-9 .'-]+\s+\d+[A-Z]?$/i.test(s))return '';
  return s;
}
function googleRoute_(destination){
  const geocoder=Maps.newGeocoder().setRegion('ar').setLanguage('es');
  const originResult=geocoder.geocode('Lorenzo Suárez de Figueroa 1759, Río Cuarto, Córdoba, Argentina');
  const destResult=geocoder.geocode(destination);
  if(!originResult||originResult.status!=='OK'||!originResult.results||!originResult.results.length)throw new Error('No se encontró el origen.');
  if(!destResult||destResult.status!=='OK'||!destResult.results||!destResult.results.length)throw new Error('No se encontró el destino.');
  const dest=destResult.results[0];
  // Evita aceptar coincidencias de otra localidad.
  const formatted=String(dest.formatted_address||'').toLowerCase();
  if(formatted.indexOf('río cuarto')<0&&formatted.indexOf('rio cuarto')<0)throw new Error('La dirección no pertenece a Río Cuarto.');
  const originText=originResult.results[0].formatted_address;
  const destinationText=dest.formatted_address;
  const directions=Maps.newDirectionFinder().setOrigin(originText).setDestination(destinationText).setMode(Maps.DirectionFinder.Mode.DRIVING).getDirections();
  if(!directions||!directions.routes||!directions.routes.length)throw new Error('No hay ruta disponible.');
  let meters=0;directions.routes[0].legs.forEach(leg=>{meters+=Number(leg.distance&&leg.distance.value||0)});
  if(!meters)throw new Error('No se obtuvo distancia.');
  return {distanceKm:Math.round((meters/1000)*10)/10};
}
function osmRoute_(street){
  const origin=geocodeOsm_('Lorenzo Suárez de Figueroa 1759, Río Cuarto, Córdoba, Argentina');
  Utilities.sleep(1100);
  const dest=geocodeOsm_(street+', Río Cuarto, Córdoba, Argentina');
  const url='https://router.project-osrm.org/route/v1/driving/'+origin.lon+','+origin.lat+';'+dest.lon+','+dest.lat+'?overview=false&alternatives=false&steps=false';
  const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true,headers:{'User-Agent':'RioCuartoHielo/2.0 (delivery quote)'}});
  if(res.getResponseCode()!==200)throw new Error('No respondió el ruteador.');
  const data=JSON.parse(res.getContentText());if(data.code!=='Ok'||!data.routes||!data.routes.length)throw new Error('Sin ruta.');
  return {distanceKm:Math.round((Number(data.routes[0].distance)/1000)*10)/10};
}
function geocodeOsm_(address){
  const url='https://nominatim.openstreetmap.org/search?format=jsonv2&limit=5&countrycodes=ar&city='+encodeURIComponent('Río Cuarto')+'&state='+encodeURIComponent('Córdoba')+'&street='+encodeURIComponent(address.replace(/,\s*Río Cuarto.*$/i,''));
  const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true,headers:{'User-Agent':'RioCuartoHielo/2.0 (delivery quote)','Accept-Language':'es'}});
  if(res.getResponseCode()!==200)throw new Error('Geocodificador OSM no disponible.');
  const arr=JSON.parse(res.getContentText());if(!arr||!arr.length)throw new Error('No se encontró la calle.');
  const item=arr.find(x=>String(x.display_name||'').toLowerCase().includes('río cuarto')||String(x.display_name||'').toLowerCase().includes('rio cuarto'))||arr[0];
  return {lat:Number(item.lat),lon:Number(item.lon)};
}

function integer_(v){const n=Number(v||0);if(!Number.isFinite(n)||Math.floor(n)!==n)throw new Error('Ingresá cantidades enteras.');return n;}
function changeStock_(weight,delta,type,ref,note){const sh=getSheet_(APP.SHEETS.PRODUCTS),row=productRow_(weight),current=Number(sh.getRange(row,4).getValue())||0;if(current+delta<0)throw new Error('No hay stock suficiente para '+weight+' kg.');sh.getRange(row,4).setValue(current+delta);getSheet_(APP.SHEETS.MOVEMENTS).appendRow([new Date(),type,weight,delta,ref||'',note||'']);}
function updateCustomer_(name,total,date){const sh=getSheet_(APP.SHEETS.CUSTOMERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++){if(String(v[i][0]).toLowerCase()===name.toLowerCase()){sh.getRange(i+1,2).setValue(Number(v[i][1]||0)+1);sh.getRange(i+1,3).setValue(Number(v[i][2]||0)+total);sh.getRange(i+1,4).setValue(date);return;}}sh.appendRow([name,1,total,date]);}
function adminLogin_(password){const props=PropertiesService.getScriptProperties(),expected=props.getProperty('ADMIN_PASSWORD');if(!expected)throw new Error('Falta configurar ADMIN_PASSWORD en las Propiedades del script.');if(!password||String(password)!==expected)throw new Error('Contraseña incorrecta.');const token=Utilities.getUuid()+Utilities.getUuid();CacheService.getScriptCache().put('admin_'+token,'1',21600);return {token:token,expiresIn:21600};}
function requireAdmin_(token){if(!token||CacheService.getScriptCache().get('admin_'+token)!=='1')throw new Error('Sesión vencida. Iniciá sesión nuevamente.');}
function adminLogout_(token){if(token)CacheService.getScriptCache().remove('admin_'+token);return {loggedOut:true};}
function rowsAsObjects_(sheetName){const sh=getSheet_(sheetName),v=sh.getDataRange().getValues();if(v.length<2)return [];const headers=v[0].map(String);return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>{const o={};headers.forEach((h,i)=>o[h]=r[i]);return o;});}
function adminDashboard_(){
  const orders=rowsAsObjects_(APP.SHEETS.ORDERS).reverse().map(o=>({id:String(o.ID),date:formatDate_(o.Fecha),name:String(o.Nombre),phone:String(o.Teléfono||''),qty2:Number(o.Qty2||0),qty3:Number(o.Qty3||0),qty5:Number(o.Qty5||0),delivery:false,address:'',payment:String(o.Pago),paymentStatus:String(o.EstadoPago),status:String(o.Estado),subtotal:Number(o.Subtotal),deliveryFee:0,total:Number(o.Total)}));
  const active=orders.filter(o=>o.status==='Confirmado'||o.status==='Entregado');
  const sold2=active.reduce((s,o)=>s+o.qty2,0),sold3=active.reduce((s,o)=>s+o.qty3,0),sold5=active.reduce((s,o)=>s+o.qty5,0),revenue=active.reduce((s,o)=>s+o.total,0);
  const costs={cost2:Number(config_('COST_2')||0),cost3:Number(config_('COST_3')||0),cost5:Number(config_('COST_5')||0)};
  const cogs=sold2*costs.cost2+sold3*costs.cost3+sold5*costs.cost5,expenses=rowsAsObjects_(APP.SHEETS.EXPENSES).reduce((s,r)=>s+Number(r.Importe||0),0);
  const profit=revenue-cogs-expenses;
  const customers=rowsAsObjects_(APP.SHEETS.CUSTOMERS).map(c=>({name:String(c.Nombre),orders:Number(c.Pedidos),total:Number(c.TotalComprado),lastOrder:formatDate_(c['ÚltimaCompra'])})).reverse();
  const expensesRows=rowsAsObjects_(APP.SHEETS.EXPENSES).reverse().map(x=>({date:formatDate_(x.Fecha),concept:String(x.Concepto),amount:Number(x.Importe)}));
  return {orders:orders,products:products_(),customers:customers,expenses:expensesRows,costs:costs,deliveryFee:0,transfer:{alias:config_('BANK_ALIAS'),holder:config_('BANK_HOLDER'),cbu:config_('BANK_CBU')},metrics:{sold2:sold2,sold3:sold3,sold5:sold5,revenue:revenue,profit:profit}};
}
function formatDate_(v){if(!v)return '';const d=v instanceof Date?v:new Date(v);if(isNaN(d.getTime()))return String(v);return Utilities.formatDate(d,Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm');}
function updateOrder_(id,status){const allowed=['Pendiente','Confirmado','Entregado','Cancelado'];if(allowed.indexOf(status)<0)throw new Error('Estado no válido.');const sh=getSheet_(APP.SHEETS.ORDERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++){if(String(v[i][0])===String(id)){const old=String(v[i][9]);if(old==='Cancelado'&&status!=='Cancelado')throw new Error('Un pedido cancelado no puede reactivarse; generá un nuevo pedido.');if(old!=='Cancelado'&&status==='Cancelado'){const headers=v[0].map(String),q2Col=headers.indexOf('Qty2'),q2=q2Col>=0?Number(v[i][q2Col])||0:0;if(q2)changeStock_(2,q2,'Devolución por cancelación',id,'Stock reintegrado');if(Number(v[i][3]))changeStock_(3,Number(v[i][3]),'Devolución por cancelación',id,'Stock histórico reintegrado');if(Number(v[i][4]))changeStock_(5,Number(v[i][4]),'Devolución por cancelación',id,'Stock histórico reintegrado');}sh.getRange(i+1,10).setValue(status);return {updated:true};}}throw new Error('Pedido no encontrado.');}
function markPaid_(id){const sh=getSheet_(APP.SHEETS.ORDERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){sh.getRange(i+1,9).setValue('Recibido');if(String(v[i][9])==='Pendiente')sh.getRange(i+1,10).setValue('Confirmado');return {paid:true};}throw new Error('Pedido no encontrado.');}
function addStock_(weight,qty,note){weight=Number(weight);qty=integer_(qty);if(weight!==2||qty<1||qty>10000)throw new Error('Por el momento sólo se puede ingresar producción de bolsas de 2 kg.');changeStock_(2,qty,'Producción','',String(note||''));return {stock:products_()};}
function addExpense_(r){const concept=String(r.concept||'').trim(),amount=Number(r.amount),date=String(r.date||'');if(!concept||!Number.isFinite(amount)||amount<=0||!date)throw new Error('Completá concepto, importe y fecha.');getSheet_(APP.SHEETS.EXPENSES).appendRow([new Date(date+'T12:00:00'),concept,amount]);return {saved:true};}
function saveCosts_(r){const c2=Number(r.cost2);if(!Number.isFinite(c2)||c2<0)throw new Error('El costo de la bolsa de 2 kg debe ser un número igual o mayor a cero.');setConfig_('COST_2',c2);return {saved:true};}
function savePrices_(r){const p2=Number(r.price2);if(!Number.isFinite(p2)||p2<=0)throw new Error('Ingresá un precio válido para la bolsa de 2 kg.');const sh=getSheet_(APP.SHEETS.PRODUCTS);sh.getRange(productRow_(2),3).setValue(p2);return {saved:true};}
function saveTransfer_(r){const alias=String(r.alias||'').trim(),holder=String(r.holder||'').trim(),cbu=String(r.cbu||'').trim();if(!alias||!holder||!cbu)throw new Error('Completá alias, titular y CBU.');setConfig_('BANK_ALIAS',alias);setConfig_('BANK_HOLDER',holder);setConfig_('BANK_CBU',cbu);return {saved:true};}
/**
 * Ejecutar manualmente UNA sola vez desde Apps Script.
 * Agrega la bolsa de 2 kg con stock inicial 0, conserva los registros históricos
 * y prepara la columna Qty2. No ejecuta setup() ni modifica ventas anteriores.
 */
function migrateTo2kgProduct(){
  const sh=getSheet_(APP.SHEETS.PRODUCTS),values=sh.getDataRange().getValues();
  let row=0;
  for(let i=1;i<values.length;i++)if(Number(values[i][0])===2){row=i+1;break;}
  if(row){sh.getRange(row,2,1,2).setValues([['Bolsa de hielo 2 kg',2700]]);if(Number(sh.getRange(row,4).getValue())===0)sh.getRange(row,4).setValue(20);}
  else sh.appendRow([2,'Bolsa de hielo 2 kg',2700,20]);
  const orders=getSheet_(APP.SHEETS.ORDERS),headers=orders.getRange(1,1,1,Math.max(1,orders.getLastColumn())).getValues()[0].map(String);
  if(headers.indexOf('Qty2')<0)orders.getRange(1,orders.getLastColumn()+1).setValue('Qty2');
  if(config_('COST_2')==='')setConfig_('COST_2','0');
  SpreadsheetApp.flush();
  return 'Catálogo de 2 kg listo. Stock inicial configurado en 20 bolsas de 2 kg; actualizarlo según las existencias reales.';
}
function exportData_(kind){if(kind==='orders')return rowsAsObjects_(APP.SHEETS.ORDERS).map(o=>({ID:o.ID,Fecha:formatDate_(o.Fecha),Cliente:o.Nombre,Telefono:o.Teléfono||'',Bolsas2kg:o.Qty2||0,Bolsas3kg:o.Qty3||0,Bolsas5kg:o.Qty5||0,Pago:o.Pago,EstadoPago:o.EstadoPago,Estado:o.Estado,Subtotal:o.Subtotal,Total:o.Total}));if(kind==='customers')return rowsAsObjects_(APP.SHEETS.CUSTOMERS).map(o=>({Nombre:o.Nombre,Pedidos:o.Pedidos,TotalComprado:o.TotalComprado,UltimaCompra:formatDate_(o['ÚltimaCompra'])}));throw new Error('Tipo de exportación no válido.');}
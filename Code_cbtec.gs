// ===================================================
// GestFact Backend — CBTEC (Cristian Britos)
// Pegar en: Extensions > Apps Script > Code.gs
// Desplegar: Web App — Ejecutar como: Yo — Acceso: Cualquiera
// ===================================================

var SHEET_ID = '1ZeSfcvMaV7bWgbtPqxBDIsml3O5V-9kVxY-Gi6F4O2M';

// ── doGet ─────────────────────────────────────────────────────────────────────

function doGet(e) {
  var p  = e.parameter;
  var cb = p.callback || 'cb';

  if (p.action === 'syncExportOrdenes') {
    return ContentService.createTextOutput(buildCsvOrdenes()).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'syncExportDetalles') {
    return ContentService.createTextOutput(buildCsvDetalles()).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'syncPush') {
    return ContentService.createTextOutput(JSON.stringify(handleSyncPush(p))).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'syncPushCliente') {
    return ContentService.createTextOutput(JSON.stringify(handleSyncPushCliente(p))).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'saveOrdenAD') {
    return ContentService.createTextOutput(JSON.stringify(handleSaveOrdenAD(p))).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'saveEgresoAD') {
    return ContentService.createTextOutput(JSON.stringify(handleSaveEgresoAD(p))).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'deleteEgresoAD') {
    return ContentService.createTextOutput(JSON.stringify(handleDeleteEgresoAD(p))).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'getResumenAD') {
    return ContentService.createTextOutput(JSON.stringify(handleGetResumenAD(p))).setMimeType(ContentService.MimeType.TEXT);
  }

  // ── AnotDigi — Plan ──────────────────────────────────────────────────────
  if (p.action === 'setPlan') {
    if (p.adminKey !== 'ISASOFT2026') {
      return ContentService.createTextOutput(JSON.stringify({ok:false,error:'Unauthorized'})).setMimeType(ContentService.MimeType.TEXT);
    }
    PropertiesService.getScriptProperties().setProperties({
      'ANOTDIGI_PLAN':   p.plan   || '',
      'ANOTDIGI_EXPIRY': p.expiry || ''
    });
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.TEXT);
  }
  if (p.action === 'getPlan') {
    var props = PropertiesService.getScriptProperties().getProperties();
    return ContentService.createTextOutput(JSON.stringify({
      ok:     true,
      plan:   props['ANOTDIGI_PLAN']   || '',
      expiry: props['ANOTDIGI_EXPIRY'] || ''
    })).setMimeType(ContentService.MimeType.TEXT);
  }

  // ── Fallback JSONP (GestFact web) ────────────────────────────────────────
  var result;
  try {
    var bytes = Utilities.base64Decode(p.body);
    var str   = Utilities.newBlob(bytes).getDataAsString();
    var body  = JSON.parse(str);
    result    = handle(body);
  } catch(err) {
    result = { ok: false, error: err.message };
  }
  return ContentService
    .createTextOutput(cb + '(' + JSON.stringify(result) + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

// ── handle (GestFact web) ─────────────────────────────────────────────────────

function handle(body) {
  var ss     = SpreadsheetApp.openById(SHEET_ID);
  var action = body.action || 'loadAll';

  if (action === 'loadAll') {
    var clientes = getSheet(ss, 'Clientes');
    var ordenes  = getSheet(ss, 'Ordenes');
    var stock    = getSheet(ss, 'Stock');
    var egresos  = getSheet(ss, 'Egresos');
    return { ok: true, clientes: clientes, ordenes: ordenes, stock: stock, egresos: egresos,
             empty: clientes.length === 0 && ordenes.length === 0 };
  }
  if (action === 'saveOrden')    { upsertRow(ss, 'Ordenes',  body.data, 'id');           return { ok: true }; }
  if (action === 'updateOrden')  { updateFields(ss, 'Ordenes',  body.id, body.fields, 'id'); return { ok: true }; }
  if (action === 'deleteOrden')  { deleteRow(ss, 'Ordenes',  body.id, 'id');             return { ok: true }; }
  if (action === 'saveCliente')  { upsertRow(ss, 'Clientes', body.data, 'id');           return { ok: true }; }
  if (action === 'deleteCliente'){ deleteRow(ss, 'Clientes', body.id,   'id');           return { ok: true }; }
  if (action === 'saveStock')    { upsertRow(ss, 'Stock',    body.data, 'id');           return { ok: true }; }
  if (action === 'updateStock')  { updateFields(ss, 'Stock',    body.id, body.fields, 'id'); return { ok: true }; }
  if (action === 'saveEgreso')   { upsertRow(ss, 'Egresos',  body.data, 'id');           return { ok: true }; }
  if (action === 'deleteEgreso') { deleteRow(ss, 'Egresos',  body.id,   'id');           return { ok: true }; }

  if (action === 'checkLicense') {
    var sh = ss.getSheetByName('Licencias');
    if (!sh) return { ok: true, estado: 'activo', dias_restantes: 999 };
    var data     = sh.getDataRange().getValues();
    var headers  = data[0];
    var keyIdx   = headers.indexOf('client_key');
    var fechaIdx = headers.indexOf('fecha_vencimiento');
    var nomIdx   = headers.indexOf('nombre_cliente');
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][keyIdx]) === String(body.client_key)) {
        var fechaVenc = new Date(data[r][fechaIdx]);
        var hoy = new Date(); hoy.setHours(0,0,0,0);
        var dias   = Math.floor((fechaVenc - hoy) / 86400000);
        var estado = dias > 5 ? 'activo' : dias >= 0 ? 'aviso' : dias >= -15 ? 'vencido' : 'suspendido';
        return { ok: true, estado: estado, dias_restantes: dias,
                 fecha_vencimiento: data[r][fechaIdx], nombre_cliente: data[r][nomIdx] };
      }
    }
    return { ok: true, estado: 'activo', dias_restantes: 999 };
  }

  if (action === 'renewLicense') {
    upsertRow(ss, 'Licencias', { client_key: body.client_key, nombre_cliente: body.nombre_cliente,
                                  fecha_vencimiento: body.fecha_vencimiento }, 'client_key');
    return { ok: true };
  }

  return { ok: false, error: 'Accion desconocida: ' + action };
}

// ── AnotDigi endpoints ────────────────────────────────────────────────────────

function handleSaveOrdenAD(p) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var ts = new Date().getTime();
    var lineas   = (p.servicio || '').split(/[\n\r]+/).map(function(l){ return l.trim(); }).filter(Boolean);
    var itemsArr = lineas.map(function(l){ return _parsearLinea(l); });
    var montoTotal = itemsArr.reduce(function(acc, it){ return acc + it.monto; }, 0);
    if (montoTotal === 0) montoTotal = parseFloat(p.monto) || 0;
    if (itemsArr.length === 0) {
      itemsArr = [{ desc: p.servicio || '', cantidad: 1, precio: montoTotal, monto: montoTotal }];
    }
    var servicioLimpio = itemsArr.map(function(it){ return it.desc; }).join(' | ');
    var fechaNorm = (p.fecha || new Date().toISOString().split('T')[0]).substring(0, 10);
    if (_esDuplicadoAD(ss, p.cliente || '', p.patente || '', fechaNorm, servicioLimpio)) {
      return { ok: true, duplicado: true };
    }
    var orden = {
      id:          p.id || ('AD-' + ts),
      cliente:     p.cliente     || '',
      vehiculo:    p.vehiculo    || '',
      patente:     p.patente     || '',
      km:          '',
      anio:        '',
      servicio:    servicioLimpio,
      items:       JSON.stringify(itemsArr),
      monto:       montoTotal,
      estado:      'presupuesto',
      estado_pres: 'Pendiente',
      fecha:       fechaNorm,
      cobrado:     false,
      origen:      'anotdigi'
    };
    upsertRow(ss, 'Ordenes', orden, 'id');
    if (p.cliente) {
      upsertRow(ss, 'Clientes', {
        id:       'CLI-AD-' + ts,
        nombre:   p.cliente,
        tel:      '',
        ruc:      '',
        dir:      '',
        vehiculo: p.vehiculo || '',
        patente:  p.patente  || '',
        km:       '',
        codigo:   'CLI-AD-' + ts
      }, 'nombre');
    }
    return { ok: true };
  } catch(e) { return { ok: false, error: e.message }; }
}

function handleSaveEgresoAD(p) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    upsertRow(ss, 'Egresos', {
      id:          p.id          || ('EG-' + new Date().getTime()),
      descripcion: p.descripcion || '',
      categoria:   p.categoria   || 'Otros',
      monto:       parseFloat(p.monto) || 0,
      fecha:       p.fecha       || fmtFechaHoy()
    }, 'id');
    return { ok: true };
  } catch(e) { return { ok: false, error: e.message }; }
}

function handleDeleteEgresoAD(p) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    deleteRow(ss, 'Egresos', p.id, 'id');
    return { ok: true };
  } catch(e) { return { ok: false, error: e.message }; }
}

function handleGetResumenAD(p) {
  try {
    var ss  = SpreadsheetApp.openById(SHEET_ID);
    var mes = p.mes || fmtFechaHoy().substring(0, 7);

    var shO = ss.getSheetByName('Ordenes');
    var ingresos = 0;
    if (shO && shO.getLastRow() > 1) {
      var dO = shO.getDataRange().getValues();
      var colO = {}; dO[0].forEach(function(h, i){ colO[h] = i; });
      for (var r = 1; r < dO.length; r++) {
        if (fmtFecha(dO[r][colO['fecha']]).substring(0, 7) === mes &&
            String(dO[r][colO['origen']] || '') === 'anotdigi') {
          ingresos += parseFloat(dO[r][colO['monto']] || 0);
        }
      }
    }

    var shE = ss.getSheetByName('Egresos');
    var egresos = 0;
    if (shE && shE.getLastRow() > 1) {
      var dE = shE.getDataRange().getValues();
      var colE = {}; dE[0].forEach(function(h, i){ colE[h] = i; });
      for (var r = 1; r < dE.length; r++) {
        if (fmtFecha(dE[r][colE['fecha']]).substring(0, 7) === mes) {
          egresos += parseFloat(dE[r][colE['monto']] || 0);
        }
      }
    }

    return { ok: true, ingresos: ingresos, egresos: egresos, ganancia: ingresos - egresos };
  } catch(err) { return { ok: false, error: err.message }; }
}

// ── syncPush / syncPushCliente (Access ↔ Sheet) ───────────────────────────────

function handleSyncPush(p) {
  try {
    var ss   = SpreadsheetApp.openById(SHEET_ID);
    var gfId = p.gf_id || ('ACC-' + p.nropre);

    // ── Parsear items: formato "DESC~cant~precio~monto||DESC2~cant2~precio2~monto2"
    var itemsArr = [];
    (p.items || '').split('||').forEach(function(part) {
      var s    = part.trim().split('~');
      if (!s[0]) return;
      var cant  = parseFloat(s[1]) || 1;
      var prec  = parseFloat(s[2]) || 0;
      var mont  = parseFloat(s[3]) || 0;
      // Si precio=0 pero monto>0, calcular precio unitario
      if (prec === 0 && mont > 0) prec = mont / cant;
      itemsArr.push({ desc: s[0], cantidad: cant, precio: prec, monto: mont });
    });

    // Monto total: usar el del parámetro; si es 0, sumar items
    var montoCalc = itemsArr.reduce(function(acc, it){ return acc + (it.monto || 0); }, 0);
    var montoFinal = parseFloat(p.monto) || montoCalc;

    var isNew = true;
    var sh = ss.getSheetByName('Ordenes');
    if (sh && sh.getLastRow() > 1) {
      var existing = sh.getDataRange().getValues();
      var idCol = existing[0].indexOf('id');
      if (idCol >= 0) {
        for (var r = 1; r < existing.length; r++) {
          if (String(existing[r][idCol]) === String(gfId)) { isNew = false; break; }
        }
      }
    }

    var orden = {
      id:       gfId,
      cliente:  p.cliente  || '',
      vehiculo: p.vehiculo || '',
      patente:  p.patente  || '',
      km:       p.km       || '',
      anio:     p.anio     || '',
      dir:      p.dir      || '',
      servicio: itemsArr.map(function(it){ return it.desc; }).join(' | '),
      items:    JSON.stringify(itemsArr),
      monto:    montoFinal,
      fecha:    p.fecha || fmtFechaHoy()
    };
    if (isNew)      orden.estado      = 'presupuesto';
    orden.estado_pres  = p.estado_pres  || 'Pendiente';
    orden.cobrado      = String(p.cobrado) === '1' || String(p.cobrado).toLowerCase() === 'true';
    if (p.origen)       orden.origen       = p.origen;
    if (p.fe_requerida) orden.fe_requerida = p.fe_requerida;
    if (p.fe_ruc)       orden.fe_ruc       = p.fe_ruc;
    if (p.fe_email)     orden.fe_email     = p.fe_email;

    upsertRow(ss, 'Ordenes', orden, 'id');
    return { ok: true, gf_id: gfId };
  } catch(err) { return { ok: false, error: err.message }; }
}

function handleSyncPushCliente(p) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var nombre = p.nombre || '';
    if (!nombre) return { ok: false, error: 'nombre requerido' };
    upsertRow(ss, 'Clientes', {
      id:       'ACC-' + nombre.replace(/\s+/g, '').substring(0, 12),
      nombre:   nombre,
      tel:      p.tel      || '',
      ruc:      p.ruc      || '',
      dir:      p.dir      || '',
      vehiculo: p.vehiculo || '',
      patente:  p.patente  || '',
      km:       p.km       || ''
    }, 'nombre');
    return { ok: true };
  } catch(err) { return { ok: false, error: err.message }; }
}

// ── CSV export (Access ← Sheet) ───────────────────────────────────────────────

function buildCsvOrdenes() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('Ordenes');
  if (!sh || sh.getLastRow() < 2) return 'gf_id,cliente,vehiculo,chapa,fecpre,impfact,tel,ruc,dir,estado_pres,cobrado\n';

  var clientesMap = {};
  var shCli = ss.getSheetByName('Clientes');
  if (shCli && shCli.getLastRow() > 1) {
    var cliData = shCli.getDataRange().getValues();
    var cliCol  = {}; cliData[0].forEach(function(h,i){ cliCol[h]=i; });
    for (var r = 1; r < cliData.length; r++) {
      var nom = String(cliData[r][cliCol['nombre']]||'').toLowerCase();
      if (nom) clientesMap[nom] = { tel: String(cliData[r][cliCol['tel']]||''),
                                    ruc: String(cliData[r][cliCol['ruc']]||''),
                                    dir: String(cliData[r][cliCol['dir']]||'') };
    }
  }

  var data = sh.getDataRange().getValues();
  var col  = {}; data[0].forEach(function(h,i){ col[h]=i; });
  var lines = ['gf_id,cliente,vehiculo,chapa,fecpre,impfact,tel,ruc,dir,estado_pres,cobrado'];
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var cli = clientesMap[String(row[col['cliente']]||'').toLowerCase()] || {tel:'',ruc:'',dir:''};
    var veh = String(row[col['vehiculo']]||'');
    var anio = String(row[col['anio']]||''); if (anio) veh += ' AÑO ' + anio;
    var km   = String(row[col['km']]||'');   if (km)   veh += ' | ' + km + ' km';
    lines.push([
      csvQ(String(row[col['id']]      ||'')), csvQ(String(row[col['cliente']]||'')),
      csvQ(veh),                              csvQ(String(row[col['patente']]||'')),
      csvQ(fmtFecha(row[col['fecha']])),      String(row[col['monto']]||0),
      csvQ(cli.tel), csvQ(cli.ruc),
      csvQ(String(row[col['dir']]||'')||cli.dir),
      csvQ(String(row[col['estado_pres']]||'Pendiente')),
      csvQ(String(row[col['cobrado']]  ||'false'))
    ].join(','));
  }
  return lines.join('\n');
}

function buildCsvDetalles() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('Ordenes');
  if (!sh || sh.getLastRow() < 2) return 'gf_id,descservicio,cantidad,precio,costototal\n';
  var data = sh.getDataRange().getValues();
  var col  = {}; data[0].forEach(function(h,i){ col[h]=i; });
  var lines = ['gf_id,descservicio,cantidad,precio,costototal'];
  for (var r = 1; r < data.length; r++) {
    var row   = data[r];
    var id    = String(row[col['id']]   ||'');
    var items = String(row[col['items']]||'[]');
    var monto = parseFloat(row[col['monto']]||0);
    try {
      var parsed = JSON.parse(items);
      if (parsed.length === 0) throw new Error('empty');
      parsed.forEach(function(it) {
        if (!it.desc) return;
        var prec = parseFloat(it.precio || 0);
        var mont = parseFloat(it.monto  || 0);
        var cant = parseFloat(it.cantidad || 1);
        // Garantizar precio > 0 para validación Access
        if (prec === 0 && mont > 0) prec = mont / cant;
        if (prec === 0) prec = 1;
        lines.push([csvQ(id), csvQ(String(it.desc||'')), String(cant), String(prec), String(mont || prec * cant)].join(','));
      });
    } catch(e) {
      // Fallback: usar servicio como item único
      var serv = String(row[col['servicio']]||'');
      if (serv || monto > 0) {
        lines.push([csvQ(id), csvQ(serv || '(sin descripcion)'), '1', String(monto || 1), String(monto)].join(','));
      }
    }
  }
  return lines.join('\n');
}

// ── Parser helpers (saveOrdenAD) ──────────────────────────────────────────────

function _parsearLinea(linea) {
  var s      = linea.trim();
  var precio = _montoLinea(s);
  var sSinP  = precio > 0 ? _limpiarDesc(s) : s;
  var mCant  = sSinP.match(/^(.*?)\s+(\d{1,4})\s*$/);
  var cantidad = 1, desc = sSinP.trim();
  if (mCant && mCant[1].trim()) { cantidad = parseInt(mCant[2], 10); desc = mCant[1].trim(); }
  return { desc: desc, cantidad: cantidad, precio: precio, monto: cantidad * precio };
}

function _montoLinea(texto) {
  var conPuntos = (texto||'').match(/\b\d{1,3}(?:\.\d{3})+\b/g) || [];
  var sinPuntos = (texto||'').match(/\b\d{5,7}\b/g) || [];
  var todos = conPuntos.map(function(m){ return parseInt(m.replace(/\./g,''),10); })
              .concat(sinPuntos.map(function(m){ return parseInt(m,10); }));
  return todos.length ? Math.max.apply(null, todos) : 0;
}

function _limpiarDesc(linea) {
  var s = linea.trim()
    .replace(/\s+\d{1,3}(?:\.\d{3})+\s*$/, '').trim()
    .replace(/\s+\d{5,7}\s*$/, '').trim();
  return s || linea.trim();
}

function _esDuplicadoAD(ss, cliente, patente, fecha, servicio) {
  var sh = ss.getSheetByName('Ordenes');
  if (!sh || sh.getLastRow() < 2) return false;
  var data = sh.getDataRange().getValues();
  var col  = {}; data[0].forEach(function(v,i){ col[String(v).toLowerCase().trim()] = i; });
  var srvNorm = servicio.toLowerCase().trim();
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    if (col['origen']   >= 0 && String(row[col['origen']]  ||'') !== 'anotdigi') continue;
    if (col['cliente']  >= 0 && String(row[col['cliente']] ||'').toLowerCase() !== cliente.toLowerCase()) continue;
    if (col['patente']  >= 0 && String(row[col['patente']] ||'').toLowerCase() !== patente.toLowerCase()) continue;
    if (col['fecha']    >= 0 && fmtFecha(row[col['fecha']]).substring(0,10) !== fecha) continue;
    if (col['servicio'] >= 0 && String(row[col['servicio']]||'').toLowerCase().trim() !== srvNorm) continue;
    return true;
  }
  return false;
}

// ── Utilidades ────────────────────────────────────────────────────────────────

function getSheet(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) return [];
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {}; headers.forEach(function(h, i){ obj[h] = row[i]; }); return obj;
  });
}

function upsertRow(ss, name, data, keyField) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var existing = sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
  var headers  = existing.length > 0 ? existing[0].slice() : Object.keys(data);
  if (existing.length === 0) { sh.appendRow(headers); existing = [headers]; }
  else {
    var changed = false;
    Object.keys(data).forEach(function(k){ if (headers.indexOf(k) < 0) { headers.push(k); changed = true; } });
    if (changed) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  var keyIdx = headers.indexOf(keyField);
  for (var r = 1; r < existing.length; r++) {
    if (String(existing[r][keyIdx]) === String(data[keyField])) {
      var row = headers.map(function(h, i){ return data[h] !== undefined ? data[h] : (existing[r][i] !== undefined ? existing[r][i] : ''); });
      sh.getRange(r + 1, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(headers.map(function(h){ return data[h] !== undefined ? data[h] : ''; }));
}

function updateFields(ss, name, id, fields, keyField) {
  var sh = ss.getSheetByName(name); if (!sh) return;
  var data = sh.getDataRange().getValues(); var headers = data[0];
  var changed = false;
  Object.keys(fields).forEach(function(k){ if (headers.indexOf(k) < 0) { headers.push(k); changed = true; } });
  if (changed) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  var keyIdx = headers.indexOf(keyField);
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][keyIdx]) === String(id)) {
      Object.keys(fields).forEach(function(k){ var ci = headers.indexOf(k); if (ci >= 0) sh.getRange(r+1, ci+1).setValue(fields[k]); });
      return;
    }
  }
}

function deleteRow(ss, name, id, keyField) {
  var sh = ss.getSheetByName(name); if (!sh) return;
  var data = sh.getDataRange().getValues(); var keyIdx = data[0].indexOf(keyField);
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][keyIdx]) === String(id)) { sh.deleteRow(r + 1); return; }
  }
}

function fmtFechaHoy() {
  var d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
}

function fmtFecha(val) {
  if (!val) return '';
  var d = new Date(val);
  if (isNaN(d.getTime())) return String(val).substring(0, 10);
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
}

function csvQ(s) {
  s = String(s);
  if (s.indexOf(',') >= 0 || s.indexOf('"') >= 0 || s.indexOf('\n') >= 0)
    return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

// ── Setup inicial (ejecutar una sola vez) ─────────────────────────────────────

function setupSheetsCBTEC() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  ['Clientes','Ordenes','Stock','Egresos','Licencias'].forEach(function(n){
    if (!ss.getSheetByName(n)) ss.insertSheet(n);
  });
  var shC = ss.getSheetByName('Clientes');
  if (shC.getLastRow() === 0)
    shC.appendRow(['id','nombre','tel','ruc','dir','vehiculo','patente','km']);
  var shO = ss.getSheetByName('Ordenes');
  if (shO.getLastRow() === 0)
    shO.appendRow(['id','cliente','vehiculo','patente','km','anio','servicio','items','monto','estado','estado_pres','fecha','cobrado','enviado_en','origen','dir','fe_requerida','fe_ruc','fe_email']);
  var shE = ss.getSheetByName('Egresos');
  if (shE.getLastRow() === 0)
    shE.appendRow(['id','descripcion','categoria','monto','fecha']);
  var shS = ss.getSheetByName('Stock');
  if (shS.getLastRow() === 0)
    shS.appendRow(['id','descripcion','cantidad','precio','categoria']);
  var shL = ss.getSheetByName('Licencias');
  if (shL.getLastRow() === 0) {
    shL.appendRow(['client_key','nombre_cliente','fecha_vencimiento']);
    shL.appendRow(['CBTEC_001','CBTEC — Cristian Britos','2027-10-27']);
  }
  Logger.log('Sheets CBTEC configurados OK');
}

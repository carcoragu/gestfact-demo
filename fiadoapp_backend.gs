// FiadoApp Backend — Google Apps Script
// SETUP:
//   1. Crear nuevo Google Spreadsheet
//   2. Extensions → Apps Script → pegar este código
//   3. Deploy → New Deployment → Web App
//      - Execute as: Me
//      - Who has access: Anyone
//   4. Copiar la URL y pegarla en fiadoapp.html como API_URL
//   5. Las 4 hojas (Clientes, Transacciones, Movimientos, Cajas) se crean solas

function getSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function readSheet(name) {
  var sh = getSheet(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var data = sh.getRange(1, 1, last, sh.getLastColumn()).getValues();
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { if (h) obj[h] = row[i]; });
    return obj;
  });
}

var HEADERS = {
  Clientes:       ['id','nm','tel','cr'],
  Transacciones:  ['id','ts','cid','tipo','m','n'],
  Movimientos:    ['id','f','h','t','con','m','met'],
  Cajas:          ['f','ha','ini','cerr','hc','cnt']
};

function ensureHeaders(sh, headers) {
  if (sh.getLastRow() === 0) sh.appendRow(headers);
}

function appendRow(sheetName, obj) {
  var sh = getSheet(sheetName);
  var hdrs = HEADERS[sheetName];
  ensureHeaders(sh, hdrs);
  sh.appendRow(hdrs.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; }));
}

function upsertRow(sheetName, keyField, keyVal, obj) {
  var sh = getSheet(sheetName);
  var hdrs = HEADERS[sheetName];
  ensureHeaders(sh, hdrs);
  var last = sh.getLastRow();
  if (last >= 2) {
    var col = hdrs.indexOf(keyField) + 1;
    var col_data = sh.getRange(2, col, last - 1, 1).getValues();
    for (var i = 0; i < col_data.length; i++) {
      if (String(col_data[i][0]) === String(keyVal)) {
        hdrs.forEach(function(h, j) {
          if (obj[h] !== undefined) sh.getRange(i + 2, j + 1).setValue(obj[h]);
        });
        return;
      }
    }
  }
  sh.appendRow(hdrs.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; }));
}

function updateField(sheetName, keyField, keyVal, updateObj) {
  var sh = getSheet(sheetName);
  var hdrs = HEADERS[sheetName];
  var last = sh.getLastRow();
  if (last < 2) return;
  var col = hdrs.indexOf(keyField) + 1;
  var col_data = sh.getRange(2, col, last - 1, 1).getValues();
  for (var i = 0; i < col_data.length; i++) {
    if (String(col_data[i][0]) === String(keyVal)) {
      Object.keys(updateObj).forEach(function(key) {
        var c = hdrs.indexOf(key) + 1;
        if (c > 0) sh.getRange(i + 2, c).setValue(updateObj[key]);
      });
      return;
    }
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ok: true, msg: 'FiadoApp API activa'}))
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var action  = payload.action;
    var data    = payload.data || {};
    var result;

    if (action === 'getData') {
      result = {
        ok: true,
        data: {
          clis:  readSheet('Clientes'),
          txs:   readSheet('Transacciones'),
          movs:  readSheet('Movimientos'),
          cajas: readSheet('Cajas')
        }
      };
    } else if (action === 'newClient') {
      appendRow('Clientes', data);
      result = {ok: true};
    } else if (action === 'updateClient') {
      updateField('Clientes', 'id', data.id, data);
      result = {ok: true};
    } else if (action === 'newTx') {
      appendRow('Transacciones', data);
      result = {ok: true};
    } else if (action === 'newMov') {
      appendRow('Movimientos', data);
      result = {ok: true};
    } else if (action === 'saveCaja') {
      upsertRow('Cajas', 'f', data.f, data);
      result = {ok: true};
    } else {
      result = {ok: false, error: 'Acción desconocida: ' + action};
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.TEXT);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ok: false, error: err.message}))
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

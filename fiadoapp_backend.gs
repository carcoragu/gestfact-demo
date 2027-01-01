// FiadoApp Backend — Google Apps Script
// ← PEGAR tu Gemini API key (console.cloud.google.com → APIs → Gemini → Crear clave)
var GEMINI_API_KEY = 'TU_GEMINI_API_KEY';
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

function callGeminiOcr(imgB64, mime, mode) {
  if (!GEMINI_API_KEY || GEMINI_API_KEY === 'TU_GEMINI_API_KEY') {
    return {ok: false, error: 'Gemini API key no configurada'};
  }
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent?key=' + GEMINI_API_KEY;
  var prompt;
  if (mode === 'ticket') {
    prompt = 'Esta es la foto de un ticket o recibo impreso. ' +
      'Encontrá el monto TOTAL final (el número que aparece después de "TOTAL", "TOTAL A PAGAR", "IMPORTE", "A PAGAR" o similar). ' +
      'Respondé SOLO con un JSON: {"total":85000} ' +
      'El número debe ser entero en guaraníes sin punto de miles. ' +
      'Si no hay total visible, respondé: {"total":0}';
  } else {
    prompt = 'Esta es una foto de un cuaderno de fiados escrito a mano. ' +
      'Identificá todos los montos/importes numéricos que aparecen (en guaraníes, sin punto de miles). ' +
      'Respondé SOLO con un JSON válido con este formato exacto: {"items":[12000,5500,8000],"total":25500} ' +
      'donde items son los montos individuales y total es la suma. ' +
      'Si no encontrás montos, respondé: {"items":[],"total":0}';
  }
  var body = {
    contents: [{
      parts: [
        {text: prompt},
        {inlineData: {mimeType: mime, data: imgB64}}
      ]
    }],
    generationConfig: {temperature: 0, maxOutputTokens: 256}
  };
  try {
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    var json = JSON.parse(resp.getContentText());
    var text = json.candidates[0].content.parts[0].text;
    var match = text.match(/\{[\s\S]*\}/);
    if (!match) return {ok: false, error: 'Sin JSON en respuesta'};
    var parsed = JSON.parse(match[0]);
    return {ok: true, items: parsed.items || [], total: parsed.total || 0};
  } catch(e) {
    return {ok: false, error: e.message};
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
        geminiKey: GEMINI_API_KEY,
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
    } else if (action === 'ocr') {
      result = callGeminiOcr(payload.img, payload.mime || 'image/jpeg', payload.mode || 'cuaderno');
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

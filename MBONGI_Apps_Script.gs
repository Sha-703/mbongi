// ============================================================
//  MBONGI YA KONGO — Google Apps Script (backend Google Sheets)
//  Colle ce code dans : script.google.com → Nouveau projet
//  Puis : Déployer → Nouvelle déployement → Application Web
//         Accès : "Tout le monde"
//  Copie l'URL générée et colle-la dans index.html à la ligne :
//         var GS_URL = "COLLE_ICI_L_URL_DE_TON_APPS_SCRIPT";
// ============================================================

var SHEET_NAME = "Participants";
var SHEET_COUNTER = "Config";

// Colonnes dans le Google Sheet
var COLS = ["code","nom","postnom","prenom","tel","email","categorie","date"];

function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    // Entêtes
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    sh.getRange(1, 1, 1, COLS.length).setFontWeight("bold").setBackground("#C0392B").setFontColor("#FFFFFF");
    sh.setFrozenRows(1);
  }
  return sh;
}

function getConfigSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_COUNTER);
  if (!sh) {
    sh = ss.insertSheet(SHEET_COUNTER);
    sh.getRange("A1").setValue("counter");
    sh.getRange("B1").setValue(0);
  }
  return sh;
}

function getCounter() {
  var sh = getConfigSheet();
  return parseInt(sh.getRange("B1").getValue()) || 0;
}

function setCounter(val) {
  getConfigSheet().getRange("B1").setValue(val);
}

// ── GET : charger tous les participants ──────────────────────
function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === "getAll") {
    return ContentService
      .createTextOutput(JSON.stringify(getAllParticipants()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify({error:"unknown action"}))
    .setMimeType(ContentService.MimeType.JSON);
}

function getAllParticipants() {
  var sh = getSheet();
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return { participants: [], counter: getCounter() };

  var data = sh.getRange(2, 1, lastRow - 1, COLS.length).getValues();
  var participants = data
    .filter(function(row){ return row[0]; }) // skip empty rows
    .map(function(row){
      var obj = {};
      COLS.forEach(function(col, i){ obj[col] = row[i]; });
      return obj;
    });

  return { participants: participants, counter: getCounter() };
}

// ── POST : ajouter / modifier / supprimer ────────────────────
function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch(err) {
    return jsonResponse({success:false, error:"bad JSON"});
  }

  var action = body.action;

  if (action === "add") {
    return jsonResponse(addParticipant(body.participant));
  }
  if (action === "update") {
    return jsonResponse(updateParticipant(body.participant));
  }
  if (action === "delete") {
    return jsonResponse(deleteParticipant(body.code));
  }

  return jsonResponse({success:false, error:"unknown action"});
}

function addParticipant(p) {
  try {
    var sh = getSheet();
    var row = COLS.map(function(col){ return p[col] || ""; });
    sh.appendRow(row);

    // Mettre à jour le compteur
    var codeNum = parseInt((p.code || "").replace("MBYK-2026-","")) || 0;
    if (codeNum > getCounter()) setCounter(codeNum);

    return {success: true, code: p.code};
  } catch(e) {
    return {success: false, error: e.message};
  }
}

function updateParticipant(p) {
  try {
    var sh = getSheet();
    var data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == p.code) {
        var row = COLS.map(function(col){ return p[col] || ""; });
        sh.getRange(i + 1, 1, 1, COLS.length).setValues([row]);
        return {success: true};
      }
    }
    return {success: false, error: "not found"};
  } catch(e) {
    return {success: false, error: e.message};
  }
}

function deleteParticipant(code) {
  try {
    var sh = getSheet();
    var data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == code) {
        sh.deleteRow(i + 1);
        return {success: true};
      }
    }
    return {success: false, error: "not found"};
  } catch(e) {
    return {success: false, error: e.message};
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

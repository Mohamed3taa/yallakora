/* ============================================================
   HELPERS
============================================================ */
function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================
   ENTRY POINTS
============================================================ */
function doGet(e) {
  try {
    var action = e.parameter.action;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (action === "getPlayers") return respond(getPlayers(ss));
    if (action === "getAbsent")  return respond(getAbsent(ss));
    if (action === "getMatches") return respond(getMatches(ss));
    if (action === "getCurrentSplit") return respond(getCurrentSplit(ss));
    if (action === "saveCurrentSplit") return respond(saveCurrentSplit(ss, JSON.parse(decodeURIComponent(e.parameter.data||"{}"))));
    if (action === "clearCurrentSplit") return respond(clearCurrentSplit(ss));
    return respond({ error: "unknown action: " + action });
  } catch(err) {
    return respond({ error: err.toString() });
  }
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var action = data.action;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (action === "savePlayers")  return respond(savePlayers(ss, data.players));
    if (action === "saveAbsent")   return respond(saveAbsent(ss, data.absent));
    if (action === "saveMatch")    return respond(saveMatch(ss, data.match));
    if (action === "deleteMatch")  return respond(deleteMatch(ss, data.id));
    if (action === "clearMatches") return respond(clearMatches(ss));
    if (action === "updateMotm")   return respond(updateMotm(ss, data.matchId, data.votes, data.motm));
    if (action === "updateGoals")  return respond(updateGoals(ss, data.matchId, data.goals));
    if (action === "saveCurrentSplit")  return respond(saveCurrentSplit(ss, data.split));
    if (action === "clearCurrentSplit") return respond(clearCurrentSplit(ss));
    return respond({ error: "unknown action: " + action });
  } catch(err) {
    return respond({ error: err.toString() });
  }
}

/* ============================================================
   PLAYERS
============================================================ */
function getPlayers(ss) {
  var sheet = ss.getSheetByName("players");
  var lastRow = sheet.getLastRow();
  // السطر الأول هيدر — لو مفيش بيانات بعده نرجع فاضي
  if (lastRow <= 1) return { players: [] };
  var rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var players = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue; // سطر فاضي
    players.push({
      id:      String(r[0]),
      name:    String(r[1]),
      pos:     String(r[2]),
      rating:  parseFloat(r[3]) || 7,
      pos2:    String(r[4] || ""),
      rating2: (r[5] !== "" && r[5] !== null && r[5] !== undefined) ? parseFloat(r[5]) : null,
      note:    String(r[6] || ""),
      photo:   String(r[7] || "")
    });
  }
  return { players: players };
}

function savePlayers(ss, players) {
  var sheet = ss.getSheetByName("players");
  // احمِ الهيدر — امسح من السطر 2 فقط
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
  if (!players || !players.length) return { ok: true };
  var rows = players.map(function(p) {
    return [
      p.id,
      p.name,
      p.pos     || "all",
      p.rating  || 7,
      p.pos2    || "",
      (p.rating2 != null) ? p.rating2 : "",
      p.note    || "",
      p.photo   || ""
    ];
  });
  sheet.getRange(2, 1, rows.length, 8).setValues(rows);
  return { ok: true };
}

/* ============================================================
   ABSENT
============================================================ */
function getAbsent(ss) {
  var sheet = ss.getSheetByName("absent");
  var lastRow = sheet.getLastRow();
  if (!lastRow) return { absent: [] };
  var rows = sheet.getRange(1, 1, lastRow, 1).getValues();
  var ids = [];
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0]) ids.push(String(rows[i][0]));
  }
  return { absent: ids };
}

function saveAbsent(ss, absent) {
  var sheet = ss.getSheetByName("absent");
  sheet.clearContents();
  if (!absent || !absent.length) return { ok: true };
  var rows = absent.map(function(id) { return [id]; });
  sheet.getRange(1, 1, rows.length, 1).setValues(rows);
  return { ok: true };
}

/* ============================================================
   MATCHES
============================================================ */
function getMatches(ss) {
  var sheet = ss.getSheetByName("matches");
  var lastRow = sheet.getLastRow();
  if (!lastRow) return { matches: [] };
  var rows = sheet.getRange(1, 1, lastRow, 9).getValues();
  var matches = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var votes={}, goals={};
    try{ if(r[6]) votes=JSON.parse(r[6]); }catch(e){}
    try{ if(r[8]) goals=JSON.parse(r[8]); }catch(e){}
    matches.push({
      id:     String(r[0]),
      date:   String(r[1]),
      teamA:  r[2] ? String(r[2]).split(",") : [],
      teamB:  r[3] ? String(r[3]).split(",") : [],
      scoreA: parseInt(r[4]) || 0,
      scoreB: parseInt(r[5]) || 0,
      votes:  votes,
      motm:   String(r[7]||""),
      goals:  goals
    });
  }
  return { matches: matches };
}

function saveMatch(ss, match) {
  if (!match || !match.id) return { ok: false, error: "no match data" };
  var sheet = ss.getSheetByName("matches");
  var row = [
    match.id,
    match.date  || new Date().toLocaleDateString("ar-EG"),
    (match.teamA || []).join(","),
    (match.teamB || []).join(","),
    match.scoreA || 0,
    match.scoreB || 0
  ];
  sheet.insertRowBefore(1);
  sheet.getRange(1, 1, 1, 6).setValues([row]);
  return { ok: true };
}

function deleteMatch(ss, id) {
  if (!id) return { ok: false, error: "no id" };
  var sheet = ss.getSheetByName("matches");
  var lastRow = sheet.getLastRow();
  if (!lastRow) return { ok: false, error: "empty sheet" };
  var rows = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: "not found" };
}

function updateGoals(ss, matchId, goals) {
  var sheet = ss.getSheetByName("matches");
  var lastRow = sheet.getLastRow();
  if (!lastRow) return { ok: false };
  var ids = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(matchId)) {
      sheet.getRange(i+1, 9).setValue(JSON.stringify(goals||{}));
      return { ok: true };
    }
  }
  return { ok: false, error: "not found" };
}

function clearMatches(ss) {
  var sheet = ss.getSheetByName("matches");
  sheet.clearContents();
  return { ok: true };
}

function updateMotm(ss, matchId, votes, motm) {
  var sheet = ss.getSheetByName("matches");
  var lastRow = sheet.getLastRow();
  if (!lastRow) return { ok: false };
  var ids = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(matchId)) {
      // العمود 7 للـ votes، العمود 8 للـ motm
      sheet.getRange(i+1, 7).setValue(JSON.stringify(votes||{}));
      sheet.getRange(i+1, 8).setValue(motm||"");
      return { ok: true };
    }
  }
  return { ok: false, error: "not found" };
}

/* ============================================================
   CURRENT SPLIT — بيتحفظ في تبويب "split" في الـ Sheet
============================================================ */
function getCurrentSplit(ss) {
  var sheet = ss.getSheetByName("split");
  if (!sheet) return { split: null };
  var val = sheet.getRange(1, 1).getValue();
  if (!val) return { split: null };
  try { return { split: JSON.parse(val) }; }
  catch(e) { return { split: null }; }
}

function saveCurrentSplit(ss, split) {
  var sheet = ss.getSheetByName("split");
  if (!sheet) sheet = ss.insertSheet("split");
  sheet.getRange(1, 1).setValue(JSON.stringify(split));
  return { ok: true };
}

function clearCurrentSplit(ss) {
  var sheet = ss.getSheetByName("split");
  if (sheet) sheet.getRange(1, 1).clearContent();
  return { ok: true };
}

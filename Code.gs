// Google Apps Script (구글 시트 -> 확장 프로그램 -> Apps Script에 그대로 붙여넣기)
// 배포: [배포] -> [새 배포] -> 유형: [웹 앱] -> 액세스 권한: [모든 사용자]

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = (e && e.parameter && e.parameter.action) || 'load';
  if (action !== 'load') {
    return jsonOut({ ok: false, error: 'unknown action' });
  }

  var goalsSheet = ensureSheet_(ss, 'goals', ['who', 'name', 'targetWeight', 'targetKcal']);
  var weightsSheet = ensureSheet_(ss, 'weights', ['who', 'date', 'weight']);
  var mealsSheet = ensureSheet_(ss, 'meals', ['id', 'who', 'date', 'type', 'name', 'kcal', 'ts']);
  var notesSheet = ensureSheet_(ss, 'notes', ['who', 'date', 'note']);

  var goals = {};
  readRows_(goalsSheet).forEach(function(r) {
    if (r[0]) goals[r[0]] = { name: r[1] || '', targetWeight: r[2] || '', targetKcal: Number(r[3]) || 1600 };
  });

  var weights = {};
  readRows_(weightsSheet).forEach(function(r) {
    if (r[0] && r[1] && r[2] !== '') {
      weights[r[0] + '_' + r[1]] = Number(r[2]);
    }
  });

  var meals = {};
  readRows_(mealsSheet).forEach(function(r) {
    if (!r[0] || !r[1] || !r[2]) return;
    var key = r[1] + '_' + r[2];
    if (!meals[key]) meals[key] = [];
    meals[key].push({
      id: String(r[0]),
      type: String(r[3] || '식사'),
      name: String(r[4] || ''),
      kcal: Number(r[5]) || 0,
      ts: Number(r[6]) || 0
    });
  });

  var notes = {};
  readRows_(notesSheet).forEach(function(r) {
    if (r[0] && r[1]) {
      notes[r[0] + '_' + r[1]] = String(r[2] || '');
    }
  });

  return jsonOut({ ok: true, goals: goals, weights: weights, meals: meals, notes: notes });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var body = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = body.action;

    if (action === 'setWeight') {
      var ws = ensureSheet_(ss, 'weights', ['who', 'date', 'weight']);
      upsertRow_(ws, function(r) { return r[0] === body.who && formatCellDate_(r[1]) === body.date; },
        [body.who, body.date, body.weight === null ? '' : body.weight]);
      return jsonOut({ ok: true });
    }

    if (action === 'addMeal') {
      var ms = ensureSheet_(ss, 'meals', ['id', 'who', 'date', 'type', 'name', 'kcal', 'ts']);
      ms.appendRow([body.id, body.who, body.date, body.type, body.name, body.kcal, body.ts]);
      return jsonOut({ ok: true });
    }

    if (action === 'delMeal') {
      var ms2 = ensureSheet_(ss, 'meals', ['id', 'who', 'date', 'type', 'name', 'kcal', 'ts']);
      deleteRow_(ms2, function(r) { return String(r[0]) === String(body.id); });
      return jsonOut({ ok: true });
    }

    if (action === 'setNote') {
      var ns = ensureSheet_(ss, 'notes', ['who', 'date', 'note']);
      upsertRow_(ns, function(r) { return r[0] === body.who && formatCellDate_(r[1]) === body.date; },
        [body.who, body.date, body.note || '']);
      return jsonOut({ ok: true });
    }

    if (action === 'setGoals') {
      var gs = ensureSheet_(ss, 'goals', ['who', 'name', 'targetWeight', 'targetKcal']);
      if (body.jun) {
        upsertRow_(gs, function(r) { return r[0] === 'jun'; },
          ['jun', body.jun.name, body.jun.targetWeight, body.jun.targetKcal]);
      }
      if (body.na) {
        upsertRow_(gs, function(r) { return r[0] === 'na'; },
          ['na', body.na.name, body.na.targetWeight, body.na.targetKcal]);
      }
      return jsonOut({ ok: true });
    }

    return jsonOut({ ok: false, error: 'unknown action' });
  } finally {
    lock.releaseLock();
  }
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function readRows_(sh) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  var vals = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
  return vals.map(function(r) {
    return r.map(function(c) {
      return c instanceof Date ? Utilities.formatDate(c, 'Asia/Seoul', 'yyyy-MM-dd') : c;
    });
  });
}

function formatCellDate_(c) {
  return c instanceof Date ? Utilities.formatDate(c, 'Asia/Seoul', 'yyyy-MM-dd') : String(c);
}

function upsertRow_(sh, matchFn, newRow) {
  var lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    var vals = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (matchFn(vals[i])) {
        sh.getRange(i + 2, 1, 1, newRow.length).setValues([newRow]);
        return;
      }
    }
  }
  sh.appendRow(newRow);
}

function deleteRow_(sh, matchFn) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  var vals = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (matchFn(vals[i])) {
      sh.deleteRow(i + 2);
    }
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

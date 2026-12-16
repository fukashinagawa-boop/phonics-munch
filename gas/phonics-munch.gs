/**
 * Phonics Munch - score receiver
 * Paste into a new Google Sheet: Extensions > Apps Script.
 * Deploy > New deployment > Web app : Execute as "Me", Who has access "Anyone".
 * Tabs it makes: "log" (every round) and "summary" (per student x stage).
 */
var LOG = 'log';
var SUM = 'summary';
var HEAD = ['time', 'name', 'stage', 'score', 'misses', 'seconds', 'mode', 'missed words', 'mastered words'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var items = d.items || [d];
    var lg = sheet_(LOG);
    if (lg.getLastRow() === 0) {
      lg.appendRow(HEAD);
      lg.setFrozenRows(1);
      lg.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#ffd23f');
    }
    var rows = items.map(function (r) {
      return [r.t || '', r.name || '', r.stage || '', Number(r.sc) || 0, Number(r.mi) || 0,
        Number(r.sec) || 0, r.mode || '', (r.missed || []).join(' '), (r.grown || []).join(' ')];
    });
    if (rows.length) lg.getRange(lg.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
    buildSummary_();
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  /* ?a=s : textbook sentences from the private "sentences" tab (never stored in the public site) */
  if (e && e.parameter && e.parameter.a === 's') {
    return ContentService.createTextOutput(JSON.stringify(readSentences_()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput('Phonics Munch receiver is running.');
}

/* columns: id, group, chunk, name, blank, sentence, emoji, ja, blanks */
function readSentences_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('sentences');
  var out = { v: 1, stages: [] };
  if (!sh || sh.getLastRow() < 2) return out;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getDisplayValues();
  var byId = {};
  rows.forEach(function (r) {
    var id = String(r[0]).trim();
    if (!id || !r[5]) return;
    var st = byId[id];
    if (!st) {
      st = byId[id] = { id: id, g: r[1], chunk: r[2], name: r[3], blank: !!r[4], sents: [] };
      out.stages.push(st);
    }
    var item = [r[5], r[6] || '-', r[7] || ''];
    if (r[8]) item.push(String(r[8]).split(' '));
    st.sents.push(item);
  });
  return out;
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

/* Rebuilds the summary tab from the log tab. Can also be run by hand. */
function buildSummary_() {
  var lg = sheet_(LOG);
  var n = lg.getLastRow();
  var sum = sheet_(SUM);
  sum.clear();
  if (n < 2) return;
  var data = lg.getRange(2, 1, n - 1, HEAD.length).getValues();

  var groups = {}, order = [], mastered = {}, missedCount = {};
  data.forEach(function (r) {
    var name = r[1] || '(no name)', stage = r[2];
    var key = name + '\u0000' + stage;
    if (!groups[key]) { groups[key] = { name: name, stage: stage, scores: [], last: '' }; order.push(key); }
    groups[key].scores.push(Number(r[3]) || 0);
    groups[key].last = r[0];
    if (!mastered[name]) mastered[name] = {};
    String(r[8] || '').split(' ').forEach(function (w) { if (w) mastered[name][w] = true; });
    if (!missedCount[name]) missedCount[name] = {};
    String(r[7] || '').split(' ').forEach(function (w) { if (w) missedCount[name][w] = (missedCount[name][w] || 0) + 1; });
  });

  var out = [['name', 'stage', 'plays', 'best', 'latest', 'avg of last 5', 'last played']];
  order.sort();
  order.forEach(function (k) {
    var g = groups[k], s = g.scores, last5 = s.slice(-5);
    var avg = Math.round(last5.reduce(function (a, b) { return a + b; }, 0) / last5.length);
    out.push([g.name, g.stage, s.length, Math.max.apply(null, s), s[s.length - 1], avg, g.last]);
  });
  sum.getRange(1, 1, out.length, out[0].length).setValues(out);
  sum.getRange(1, 1, 1, out[0].length).setFontWeight('bold').setBackground('#ffd23f');
  sum.setFrozenRows(1);
  for (var i = 2; i <= out.length; i++) {
    if (out[i - 1][3] === 100) sum.getRange(i, 4).setBackground('#ff5a36').setFontColor('#ffffff');
  }

  var row = out.length + 2;
  sum.getRange(row, 1, 1, 3).setValues([['name', 'mastered words (missed before, now perfect)', 'often missed words (times)']])
    .setFontWeight('bold').setBackground('#ffd23f');
  Object.keys(mastered).sort().forEach(function (name) {
    row++;
    var often = Object.keys(missedCount[name] || {})
      .filter(function (w) { return !mastered[name][w]; })
      .sort(function (a, b) { return missedCount[name][b] - missedCount[name][a]; })
      .slice(0, 15)
      .map(function (w) { return w + ' (' + missedCount[name][w] + ')'; });
    sum.getRange(row, 1, 1, 3).setValues([[name, Object.keys(mastered[name]).join(' '), often.join('  ')]]);
  });
  sum.autoResizeColumns(1, 7);
}

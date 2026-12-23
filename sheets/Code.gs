/**
 * Mirrors the collector's CSVs into this Google Sheet once a day.
 * Extensions > Apps Script, paste this, set BASE, then run setup() once.
 * The repository must be public.
 */
const BASE = 'https://raw.githubusercontent.com/finalyearcourses-bot/jee-neet-yt-tracker/main/data/';

function refresh() {
  const history = load_('channel_daily.csv', 'History');
  load_('videos.csv', 'Videos');
  buildSummary_(history, 'JEE');
  buildSummary_(history, 'NEET');
  buildSummary_(history, 'Foundation');
  buildSummary_(history, 'Olympiad');
  buildSummary_(history, 'Boards');
  buildSummary_(history, 'CUET');
}

function setup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refresh')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refresh').timeBased().everyDays(1).atHour(8).inTimezone('Asia/Kolkata').create();
  refresh();
}

function load_(file, tab) {
  const rows = Utilities.parseCsv(UrlFetchApp.fetch(BASE + file).getContentText('UTF-8'));
  // Titles come from strangers: stop any that start like a formula from running as one.
  const safe = rows.map(r => r.map(v => /^[=+\-@]/.test(v) ? "'" + v : v));
  const book = SpreadsheetApp.getActive();
  const sheet = book.getSheetByName(tab) || book.insertSheet(tab);
  sheet.clearContents();
  // A new tab has 1000 rows; the video list is longer than that.
  if (sheet.getMaxRows() < safe.length) sheet.insertRowsAfter(sheet.getMaxRows(), safe.length - sheet.getMaxRows());
  sheet.getRange(1, 1, safe.length, safe[0].length).setValues(safe);
  sheet.setFrozenRows(1);
  return rows;
}

function buildSummary_(rows, exam) {
  const head = rows[0];
  const data = rows.slice(1).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])));
  const latest = data.map(r => r.date).sort().pop();
  const table = data.filter(r => r.date === latest && (r.exam === exam || (r.exam === 'Both' && (exam === 'JEE' || exam === 'NEET'))))
    .map(r => [r.name + (r.exam === 'Both' ? ' *' : ''), r.exam, r.brand, r.subscribers === '' ? '' : Number(r.subscribers), Number(r.views), Number(r.videos)])
    .sort((a, b) => b[4] - a[4]);
  const book = SpreadsheetApp.getActive();
  const sheet = book.getSheetByName(exam) || book.insertSheet(exam, 0);
  sheet.getCharts().forEach(c => sheet.removeChart(c));
  sheet.clearContents();
  const out = [['Channel', 'Exam', 'Brand', 'Subscribers', 'Total views', 'Videos']].concat(table);
  sheet.getRange(1, 1, out.length, 6).setValues(out);
  sheet.getRange(2, 4, table.length, 3).setNumberFormat('#,##0');
  sheet.setFrozenRows(1);
  sheet.insertChart(sheet.newChart().asBarChart()
    .addRange(sheet.getRange(1, 1, out.length, 1))
    .addRange(sheet.getRange(1, 5, out.length, 1))
    .setNumHeaders(1)
    .setTitle(exam + ': total views by channel, ' + latest)
    .setPosition(2, 8, 0, 0)
    .setOption('height', 560)
    .setOption('legend', { position: 'none' })
    .build());
}

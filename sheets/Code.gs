/**
 * Mirrors the collector's CSVs into this Google Sheet once a day.
 * Extensions > Apps Script, paste this, set BASE, then run setup() once.
 * The repository must be public.
 */
const BASE = 'https://raw.githubusercontent.com/finalyearcourses-bot/jee-neet-yt-tracker/main/data/';

function refresh() {
  const history = load_('channel_daily.csv', 'History');
  load_('videos.csv', 'Videos');
  const monthly = load_('monthly.csv', 'Monthly data');
  buildSummary_(history, 'JEE');
  buildSummary_(history, 'NEET');
  buildSummary_(history, 'Foundation');
  buildSummary_(history, 'Olympiad');
  buildSummary_(history, 'Boards');
  buildSummary_(history, 'CUET');
  ['JEE', 'NEET', 'Foundation', 'Olympiad', 'Boards', 'CUET'].forEach(e => buildMonths_(history, monthly, e));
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

function objects_(rows) {
  const head = rows[0];
  return rows.slice(1).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])));
}

// Month-on-month tables, one tab per category.
function buildMonths_(historyRows, monthlyRows, exam) {
  const history = objects_(historyRows).sort((a, b) => a.date.localeCompare(b.date));
  const latest = history[history.length - 1].date;
  const current = latest.slice(0, 7);
  const channels = history.filter(r => r.date === latest
    && (r.exam === exam || (r.exam === 'Both' && (exam === 'JEE' || exam === 'NEET'))));

  const uploads = {};
  objects_(monthlyRows).forEach(r => uploads[r.handle + '|' + r.month] = r);
  // The last 12 calendar months, oldest first.
  const [year, month] = current.split('-').map(Number);
  const months = [];
  for (let i = 11; i >= 0; i--) {
    const total = year * 12 + month - 1 - i;
    months.push(Math.floor(total / 12) + '-' + String(total % 12 + 1).padStart(2, '0'));
  }

  // Gain in a month = last snapshot of that month minus the snapshot before the month began
  // (or the first one inside it, for the month tracking started).
  const gain = (handle, m, field) => {
    const rows = history.filter(r => r.handle === handle && r[field] !== '');
    const inside = rows.filter(r => r.date.slice(0, 7) === m);
    if (!inside.length) return '';
    const before = rows.filter(r => r.date.slice(0, 7) < m).pop() || inside[0];
    const end = inside[inside.length - 1];
    return end === before ? '' : Number(end[field]) - Number(before[field]);
  };
  const tracked = months.filter(m => history.some(r => r.date.slice(0, 7) === m));

  const book = SpreadsheetApp.getActive();
  const name = exam + ' MoM';
  const sheet = book.getSheetByName(name) || book.insertSheet(name);
  sheet.clear();

  const label = m => Utilities.formatDate(new Date(m + '-15T00:00:00Z'), 'UTC', 'MMM yyyy') + (m === current ? ' (so far)' : '');
  let row = 1;
  const table = (title, cols, value) => {
    const full = cols.filter(m => m !== current);
    const compare = full.length >= 2;
    const head = ['Channel'].concat(cols.map(label), compare ? ['Change, last 2 full months'] : []);
    const body = channels.map(c => {
      const values = cols.map(m => value(c.handle, m));
      const line = [c.name + (c.exam === 'Both' ? ' *' : '')].concat(values);
      if (compare) {
        const a = values[cols.indexOf(full[full.length - 2])];
        const b = values[cols.indexOf(full[full.length - 1])];
        line.push(a === '' || b === '' || a === 0 ? '' : (b - a) / a);
      }
      return line;
    });
    if (sheet.getMaxColumns() < head.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), head.length - sheet.getMaxColumns());
    sheet.getRange(row, 1).setValue(title).setFontWeight('bold').setFontSize(12);
    // Plain text, so that "Nov 2026" is not turned into a date.
    sheet.getRange(row + 1, 1, 1, head.length).setNumberFormat('@').setValues([head]).setFontWeight('bold');
    if (body.length) {
      sheet.getRange(row + 2, 1, body.length, head.length).setValues(body);
      sheet.getRange(row + 2, 2, body.length, cols.length).setNumberFormat('#,##0');
      if (compare) sheet.getRange(row + 2, head.length, body.length, 1).setNumberFormat('[color10]+0%;[red]-0%;0%');
    }
    row += body.length + 4;
  };

  table('Videos uploaded per month', months, (h, m) => Number((uploads[h + '|' + m] || {}).uploads || 0));
  table('Views so far on the videos uploaded in each month (older months have had longer to collect views)',
    months, (h, m) => Number((uploads[h + '|' + m] || {}).views || 0));
  table('Channel views gained per month (tracking began ' + history[0].date + ')', tracked, (h, m) => gain(h, m, 'views'));
  table('New subscribers per month (YouTube rounds these counts)', tracked, (h, m) => gain(h, m, 'subscribers'));
  sheet.setFrozenColumns(1);
  sheet.setColumnWidth(1, 240);
}

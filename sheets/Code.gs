/**
 * Mirrors the collector's CSVs into this Google Sheet and lays them out.
 * Extensions > Apps Script, paste this, then run setup() once.
 * After that it refreshes itself every four hours.
 *
 * Backup for GitHub's unreliable timer: if today's data is missing after 6 am IST,
 * it asks GitHub to collect it. This needs a fine-grained token (this repository
 * only, Actions: read and write) in Project Settings > Script properties as
 * GITHUB_TOKEN. Anyone who can edit the Sheet can read it.
 */
const BASE = 'https://raw.githubusercontent.com/finalyearcourses-bot/jee-neet-yt-tracker/main/data/';

const CATEGORIES = ['JEE', 'NEET', 'Foundation', 'Olympiad', 'Boards', 'CUET'];
const COLORS = { JEE: '#3b4fd8', NEET: '#0b7a62', Foundation: '#b4531a', Olympiad: '#7b2fb5', Boards: '#1563a8', CUET: '#a8275a' };
const WORKFLOW = 'https://api.github.com/repos/finalyearcourses-bot/jee-neet-yt-tracker/actions/workflows/daily.yml/dispatches';
const HOME = '#1f2440';
const STRIPE = '#f4f6fb';
// Indian digit grouping: 12,34,56,789
const NUMBER = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0';
const PERCENT = '[color10]▲ 0%;[red]▼ 0%;0%';

function refresh() {
  const history = load_('channel_daily.csv', 'History');
  load_('videos.csv', 'Videos');
  const monthly = load_('monthly.csv', 'Monthly data');
  const data = objects_(history).sort((a, b) => a.date.localeCompare(b.date));
  buildHome_(data);
  CATEGORIES.forEach(c => buildSummary_(data, c));
  CATEGORIES.forEach(c => buildMonths_(data, objects_(monthly), c));
  arrange_();
  // Last, so that a token problem never stops the Sheet from updating.
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const hour = Number(Utilities.formatDate(new Date(), 'Asia/Kolkata', 'H'));
  if (hour >= 6 && data[data.length - 1].date < today) askGitHubToCollect_();
}

// Run this by hand once to check the token.
function testBackup() {
  askGitHubToCollect_();
  console.log('OK: GitHub accepted the request. A new run appears under Actions.');
}

function askGitHubToCollect_() {
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('Add GITHUB_TOKEN under Project Settings > Script properties.');
  const reply = UrlFetchApp.fetch(WORKFLOW, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token.trim(), Accept: 'application/vnd.github+json' },
    payload: JSON.stringify({ ref: 'main' }),
    muteHttpExceptions: true
  });
  // A thrown error makes Google email the owner, so an expired token gets noticed.
  if (reply.getResponseCode() >= 300) {
    throw new Error('GitHub refused (' + reply.getResponseCode() + '). Check that the token has not expired. ' + reply.getContentText());
  }
}

function setup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refresh')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refresh').timeBased().everyHours(4).create();
  // Fixed morning times: the first asks for the data, the second brings it in.
  [6, 8].forEach(h => ScriptApp.newTrigger('refresh').timeBased().everyDays(1).atHour(h).inTimezone('Asia/Kolkata').create());
  refresh();
}

function load_(file, tab) {
  // The query string keeps a cached, older copy from being served.
  const rows = Utilities.parseCsv(UrlFetchApp.fetch(BASE + file + '?t=' + Date.now()).getContentText('UTF-8'));
  // Titles come from strangers: stop any that start like a formula from running as one.
  const safe = rows.map(r => r.map(v => /^[=+\-@]/.test(v) ? "'" + v : v));
  const sheet = tab_(tab);
  sheet.clearContents();
  grow_(sheet, safe.length, safe[0].length);
  sheet.getRange(1, 1, safe.length, safe[0].length).setValues(safe);
  sheet.getRange(1, 1, 1, safe[0].length).setBackground(HOME).setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
  return rows;
}

function objects_(rows) {
  const head = rows[0];
  return rows.slice(1).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])));
}

function tab_(name) {
  const book = SpreadsheetApp.getActive();
  return book.getSheetByName(name) || book.insertSheet(name);
}

function grow_(sheet, rows, cols) {
  if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < cols) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
}

function members_(rows, category) {
  return rows.filter(r => r.exam === category || (r.exam === 'Both' && (category === 'JEE' || category === 'NEET')));
}

// Latest row per channel, with the change since the snapshot before it.
function latest_(data) {
  const last = data[data.length - 1].date;
  const earlier = {};
  data.forEach(r => { if (r.date < last) earlier[r.handle] = r; });
  const diff = (a, b) => b && a !== '' && b !== '' ? Number(a) - Number(b) : '';
  const rows = data.filter(r => r.date === last).map(r => Object.assign({}, r, {
    subs: r.subscribers === '' ? '' : Number(r.subscribers),
    newSubs: diff(r.subscribers, (earlier[r.handle] || {}).subscribers),
    newViews: diff(r.views, (earlier[r.handle] || {}).views)
  }));
  return { date: last, rows: rows };
}

function banner_(sheet, title, subtitle, color, width) {
  sheet.getRange(1, 1, 2, width).setBackground(color).setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(1, 1).setValue(title).setFontSize(20).setFontWeight('bold');
  sheet.getRange(2, 1).setValue(subtitle).setFontSize(10);
  sheet.setRowHeight(1, 44);
  sheet.setRowHeight(2, 24);
}

// A coloured header row followed by striped body rows.
function table_(sheet, row, head, body, color) {
  grow_(sheet, row + body.length, head.length);
  sheet.getRange(row, 1, 1, head.length).setNumberFormat('@').setValues([head])
    .setBackground(color).setFontColor('#ffffff').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(row, 32);
  if (!body.length) return;
  const range = sheet.getRange(row + 1, 1, body.length, head.length);
  range.setValues(body).setVerticalAlignment('middle')
    .setBackgrounds(body.map((_, i) => head.map(() => i % 2 ? STRIPE : '#ffffff')))
    .setBorder(false, false, true, false, false, true, '#e3e6ef', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeights(row + 1, body.length, 26);
}

function fresh_(name, color) {
  const sheet = tab_(name);
  sheet.getCharts().forEach(c => sheet.removeChart(c));
  sheet.clear();
  sheet.setHiddenGridlines(true);
  sheet.setTabColor(color);
  return sheet;
}

function buildHome_(data) {
  const now = latest_(data);
  const sheet = fresh_('Home', HOME);
  banner_(sheet, 'Exam Prep YouTube Tracker', 'Last data: ' + now.date + '  ·  refreshes by itself every 4 hours', HOME, 6);
  const sum = (rows, key) => rows.reduce((t, r) => t + Number(r[key] || 0), 0);
  const body = CATEGORIES.map(c => {
    const rows = members_(now.rows, c);
    return [c, rows.length, sum(rows, 'subs'), sum(rows, 'views'), sum(rows, 'newViews'), sum(rows, 'newSubs')];
  });
  table_(sheet, 4, ['Category', 'Channels', 'Subscribers', 'Total views', 'New views', 'New subscribers'], body, HOME);
  CATEGORIES.forEach((c, i) => sheet.getRange(5 + i, 1).setFontColor(COLORS[c]).setFontWeight('bold').setFontSize(12));
  sheet.getRange(5, 2, body.length, 5).setNumberFormat(NUMBER);
  sheet.getRange(12, 1).setValue('New views and subscribers are since the previous day’s snapshot. Channels covering both exams count under JEE and NEET.')
    .setFontColor('#6b7085').setFontSize(9);
  sheet.setColumnWidth(1, 160);
  for (let col = 2; col <= 6; col++) sheet.setColumnWidth(col, 140);
}

function buildSummary_(data, category) {
  const now = latest_(data);
  const color = COLORS[category];
  const sheet = fresh_(category, color);
  const body = members_(now.rows, category)
    .sort((a, b) => Number(b.views) - Number(a.views))
    .map((r, i) => [i + 1, r.name + (r.exam === 'Both' ? ' *' : ''), r.subs, r.newSubs, Number(r.views), r.newViews, Number(r.videos)]);
  banner_(sheet, category + ' channels', body.length + ' channels  ·  ranked by total views  ·  data of ' + now.date, color, 7);
  table_(sheet, 4, ['#', 'Channel', 'Subscribers', 'New subscribers', 'Total views', 'New views', 'Videos'], body, color);
  if (body.length) sheet.getRange(5, 3, body.length, 5).setNumberFormat(NUMBER);
  sheet.getRange(4, 3, body.length + 1, 5).setHorizontalAlignment('right');
  sheet.setFrozenRows(4);
  [44, 280, 120, 120, 140, 120, 80].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  const top = Math.min(body.length, 15);
  if (!top) return;
  sheet.insertChart(sheet.newChart().asBarChart()
    .addRange(sheet.getRange(4, 2, top + 1, 1))
    .addRange(sheet.getRange(4, 5, top + 1, 1))
    .setNumHeaders(1)
    .setPosition(4, 9, 0, 0)
    .setOption('title', 'Top ' + top + ' by total views')
    .setOption('colors', [color])
    .setOption('width', 620)
    .setOption('height', 480)
    .setOption('legend', { position: 'none' })
    .build());
}

// Month-on-month tables, one tab per category.
function buildMonths_(data, monthly, category) {
  const latest = data[data.length - 1].date;
  const current = latest.slice(0, 7);
  const channels = members_(data.filter(r => r.date === latest), category);
  const uploads = {};
  monthly.forEach(r => uploads[r.handle + '|' + r.month] = r);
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
    const rows = data.filter(r => r.handle === handle && r[field] !== '');
    const inside = rows.filter(r => r.date.slice(0, 7) === m);
    if (!inside.length) return '';
    const before = rows.filter(r => r.date.slice(0, 7) < m).pop() || inside[0];
    const end = inside[inside.length - 1];
    return end === before ? '' : Number(end[field]) - Number(before[field]);
  };
  const tracked = months.filter(m => data.some(r => r.date.slice(0, 7) === m));

  const color = COLORS[category];
  const sheet = fresh_(category + ' MoM', color);
  grow_(sheet, 2, 14);
  banner_(sheet, category + ': month on month', 'Data of ' + latest + '  ·  the change column compares the last two full months', color, 14);

  const label = m => Utilities.formatDate(new Date(m + '-15T00:00:00Z'), 'UTC', 'MMM yyyy') + (m === current ? ' (so far)' : '');
  let row = 4;
  const block = (title, cols, value) => {
    const full = cols.filter(m => m !== current);
    const compare = full.length >= 2;
    const head = ['Channel'].concat(cols.map(label), compare ? ['Change'] : []);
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
    grow_(sheet, row, head.length);
    sheet.getRange(row, 1).setValue(title).setFontWeight('bold').setFontSize(13).setFontColor(color);
    table_(sheet, row + 1, head, body, color);
    if (body.length) {
      sheet.getRange(row + 2, 2, body.length, cols.length).setNumberFormat(NUMBER);
      if (compare) sheet.getRange(row + 2, head.length, body.length, 1).setNumberFormat(PERCENT).setFontWeight('bold');
    }
    row += body.length + 4;
  };

  block('Videos uploaded per month', months, (h, m) => Number((uploads[h + '|' + m] || {}).uploads || 0));
  block('Views so far on each month’s uploads (older months have had longer to collect views)',
    months, (h, m) => Number((uploads[h + '|' + m] || {}).views || 0));
  block('Channel views gained per month (tracking began ' + data[0].date + ')', tracked, (h, m) => gain(h, m, 'views'));
  block('New subscribers per month (YouTube rounds these counts)', tracked, (h, m) => gain(h, m, 'subscribers'));
  sheet.setFrozenRows(2);
  sheet.setColumnWidth(1, 260);
  for (let col = 2; col <= 14; col++) sheet.setColumnWidth(col, 105);
}

// Home first, then the categories; raw data tabs are tucked away.
function arrange_() {
  const book = SpreadsheetApp.getActive();
  const order = ['Home'].concat(CATEGORIES, CATEGORIES.map(c => c + ' MoM'));
  order.forEach((name, i) => {
    book.setActiveSheet(book.getSheetByName(name));
    book.moveActiveSheet(i + 1);
  });
  book.setActiveSheet(book.getSheetByName('Home'));
  ['History', 'Videos', 'Monthly data'].forEach(name => book.getSheetByName(name).hideSheet());
  const empty = book.getSheetByName('Sheet1');
  if (empty && empty.getLastRow() === 0) book.deleteSheet(empty);
}

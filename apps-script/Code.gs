/** @OnlyCurrentDoc */

/**
 * Where We've Wandered: serves the travel sheet to janellepeters.com.
 *
 * The website asks this script for the data instead of reading the published sheet,
 * so the sheet itself can stay private. It sends back only the columns the site uses,
 * and for upcoming trips it sends the destination but no dates or notes, so nobody can
 * tell from the website when the house will be empty.
 *
 * Changes to the sheet show up on the website right away. Nothing else needs to change.
 *
 * Permissions: appsscript.json limits this script to the one spreadsheet it's attached to.
 */

// Columns the website uses. Anything else in the sheet is never sent.
const COLUMNS = [
  'Traveler', 'Cities/Areas Visited', 'State (USA only)', 'Country', 'Continent',
  'Start', 'End', 'Days', 'Transportation', 'Notes', 'Favorite Experience',
  'Latitude', 'Longitude', 'Lat', 'Lng', 'Lon'
];

// For upcoming trips, these are left blank.
const HIDE_WHEN_UPCOMING = ['Start', 'End', 'Days', 'Transportation', 'Notes', 'Favorite Experience'];

function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const values = sheet.getDataRange().getValues();          // real dates, to tell past from future
  const shown = sheet.getDataRange().getDisplayValues();    // text as it appears in the sheet
  if (values.length < 2) return csvResponse([['Traveler']]);

  const header = shown[0].map(h => String(h).trim());
  const keep = COLUMNS.filter(c => header.indexOf(c) !== -1);
  const startCol = header.indexOf('Start');
  const endCol = header.indexOf('End');

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const past = [];
  const upcoming = [];
  for (let r = 1; r < values.length; r++) {
    if (shown[r].every(v => String(v).trim() === '')) continue;
    const start = toDate(values[r][startCol]);
    const end = toDate(values[r][endCol]) || start;
    const row = {};
    keep.forEach(c => { row[c] = shown[r][header.indexOf(c)]; });
    if (start && start > today) {
      upcoming.push({ row: row, start: start, end: end });
    } else {
      past.push(row);
    }
  }

  // Group upcoming destinations into trips (one day apart or less is the same trip),
  // so the site can show "Paris → Rome" without knowing the dates.
  upcoming.sort((a, b) => a.start - b.start);
  let trip = 0;
  let lastEnd = null;
  upcoming.forEach(u => {
    if (!lastEnd || (u.start - lastEnd) / 86400000 > 1) trip++;
    lastEnd = !lastEnd || u.end > lastEnd ? u.end : lastEnd;
    HIDE_WHEN_UPCOMING.forEach(c => { if (c in u.row) u.row[c] = ''; });
    u.row.Upcoming = 'yes';
    u.row.Trip = String(trip);
  });

  const cols = keep.concat(['Upcoming', 'Trip']);
  const rows = [cols];
  past.forEach(p => rows.push(cols.map(c => p[c] || '')));
  upcoming.forEach(u => rows.push(cols.map(c => u.row[c] || '')));
  return csvResponse(rows);
}

function toDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2])) : null;
}

function csvResponse(rows) {
  const csv = rows.map(r => r.map(cell => {
    const s = String(cell);
    return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }).join(',')).join('\n');
  return ContentService.createTextOutput(csv).setMimeType(ContentService.MimeType.CSV);
}

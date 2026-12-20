/* Hobart Cleaning Services: booking form -> Google Calendar + Google Sheet + email
   Paste this whole file into a new Apps Script project, then Deploy as a Web app. */

const SECRET = 'hcs-2815c361ca0e8eba';   // must match the token on the website
const TZ = 'Australia/Hobart';

function doGet() {
  return ContentService.createTextOutput('Hobart Cleaning Services booking endpoint is running.');
}

function doPost(e) {
  let raw = '';
  try {
    raw = e.postData.contents;
    const d = JSON.parse(raw);
    if (d.token !== SECRET) return reply('forbidden');
    if (d.hp) return reply('ok');                       // spam trap

    const s = k => String(d[k] || '').slice(0, 500);
    const start = Utilities.parseDate(s('date') + ' ' + s('time'), TZ, 'yyyy-MM-dd HH:mm');
    const hours = Math.min(Math.max(Number(d.hours) || 3, 1), 12);
    const end = new Date(start.getTime() + hours * 3600 * 1000);

    const cal = CalendarApp.getDefaultCalendar();
    const clash = cal.getEvents(start, end).length > 0;

    const location = s('address') + (s('unit') ? ' (' + s('unit') + ')' : '') + ', ' + s('postcode');
    const description = [
      s('summary'),
      'Name: ' + s('name'),
      'Phone: ' + s('phone'),
      s('email') ? 'Email: ' + s('email') : '',
      'Address: ' + location,
      'Extras: ' + (s('extras') || 'None'),
      'Parking fee: ' + s('parking'),
      d.waitlist ? 'Waiting list OK if time is unavailable' : '',
      s('notes') ? 'Notes: ' + s('notes') : '',
      '',
      'Block shown is the minimum job time (' + hours + ' h). Booking request: confirm with the customer.'
    ].filter(x => x !== '').join('\n');

    const title = (clash ? '⚠ CLASH – ' : '') + 'Clean: ' + s('name') + ' – ' + s('summary');
    const event = cal.createEvent(title, start, end, { location: location, description: description });
    if (clash) event.setColor(CalendarApp.EventColor.RED);

    // Log the booking in a Google Sheet (created automatically the first time). Zapier reads this sheet.
    let sheetUrl = '';
    try {
      const sh = getSheet();
      sh.appendRow([
        new Date(), s('name'), s('phone'), s('email'), location, s('postcode'),
        s('date'), s('time'), s('service'), s('size'), s('frequency'),
        Number(d.price) || '', s('code'), s('extras'), s('parking'), s('notes'),
        clash ? 'CLASH' : '', 'New'
      ]);
      sheetUrl = sh.getParent().getUrl();
    } catch (sheetErr) { sheetUrl = 'Sheet failed: ' + sheetErr; }

    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      subject: (clash ? '⚠ Clash with an existing event: ' : '') + 'New booking request: ' + s('name'),
      body: description + '\n\nStart: ' + Utilities.formatDate(start, TZ, 'EEE d MMM yyyy, h:mm a')
        + (sheetUrl ? '\n\nBookings sheet: ' + sheetUrl : '')
    });
    return reply('ok');
  } catch (err) {
    // Never lose a booking: email the raw request if anything went wrong.
    try {
      MailApp.sendEmail({
        to: Session.getEffectiveUser().getEmail(),
        subject: 'Booking request needs manual entry',
        body: 'The calendar entry failed (' + err + '). Raw request:\n\n' + raw
      });
    } catch (ignore) {}
    return reply('error');
  }
}

const HEADERS = ['Received','Name','Phone','Email','Address','Postcode','Date','Time','Service','Size',
  'Frequency','Price','Code','Extras','Parking','Notes','Clash','Status'];

function getSheet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Hobart Cleaning Services - Bookings');
    props.setProperty('SHEET_ID', ss.getId());
  }
  let sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

// Run this once from the editor (Run > setup) to create the sheet and approve the permissions.
function setup() {
  Logger.log(getSheet().getParent().getUrl());
}

function reply(text) {
  return ContentService.createTextOutput(text);
}

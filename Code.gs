/* Hobart Cleaning Services: bookings -> Google Calendar + Bookings sheet + email; price-quote leads -> Leads sheet + email
   Paste this whole file into a new Apps Script project, then Deploy as a Web app. */

const SECRET = 'hcs-2815c361ca0e8eba';   // must match the token on the website
const TZ = 'Australia/Hobart';
// Only the payment webhook (api/stripe-webhook.js) knows this key, so gifts can only be recorded after Stripe confirms payment.
// It must match the APPS_PAID_KEY setting in Vercel.
const PAID_KEY = 'paid-017d367a159f751f0db5bee7cdf25c56';

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'busy') return busyTimes_(e.parameter.token);
  return ContentService.createTextOutput('Hobart Cleaning Services booking endpoint is running.');
}

// Shares only the busy blocks of your calendar (start and end, no names or addresses) so the website can hide times
// that are already taken. All-day events are ignored: to block a day off, add a timed event, e.g. 8am to 8pm "Unavailable".
function busyTimes_(token) {
  if (token !== SECRET) return ContentService.createTextOutput(JSON.stringify({ error: 'forbidden' })).setMimeType(ContentService.MimeType.JSON);
  const from = new Date(), to = new Date(from.getTime() + 200 * 24 * 3600 * 1000);
  const busy = CalendarApp.getDefaultCalendar().getEvents(from, to)
    .filter(ev => !ev.isAllDayEvent())
    .map(ev => ({ s: ev.getStartTime().getTime(), e: ev.getEndTime().getTime() }));
  return ContentService.createTextOutput(JSON.stringify({ busy: busy })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let raw = '';
  const giftLock = LockService.getScriptLock();
  let giftLocked = false;
  try {
    raw = e.postData.contents;
    const d = JSON.parse(raw);
    if (d.token !== SECRET) return reply('forbidden');
    if (d.hp) return reply('ok');                       // spam trap
    if (d.type === 'lead') return handleLead(d);        // quote request from the home page

    const s = k => String(d[k] || '').slice(0, 500);
    const start = Utilities.parseDate(s('date') + ' ' + s('time'), TZ, 'yyyy-MM-dd HH:mm');
    const hours = Math.min(Math.max(Number(d.hours) || 3, 1), 12);
    const end = new Date(start.getTime() + hours * 3600 * 1000);

    // Gift booking from gift.html: paid for by someone else through Stripe, so it is invoiced at $0.
    const isGift = d.gift === true;
    if (isGift) {
      if (d.paidKey !== PAID_KEY) return reply('forbidden');     // gifts only come from the Stripe webhook
      giftLock.waitLock(25000); giftLocked = true;
      if (giftExists_(s('giftref'))) { giftLock.releaseLock(); giftLocked = false; return reply('ok'); }   // Stripe retried: already recorded
    }
    const giftNote = isGift
      ? '🎁 GIFT ' + s('giftref') + ' from ' + s('buyer') + ' (' + s('buyerPhone') + ', ' + s('buyerEmail') + '). PAID through Stripe: $' + (Number(d.giftPaid) || '?')
        + '. The gift email and PDF go to the recipient automatically at the chosen send time. Invoice at $0.'
        + (s('cardMessage') ? ' Card: "' + s('cardMessage') + '".' : '')
      : '';

    const cal = CalendarApp.getDefaultCalendar();
    const clash = cal.getEvents(start, end).length > 0;

    const location = s('address') + (s('unit') ? ' (' + s('unit') + ')' : '') + ', ' + s('postcode');
    const description = [
      giftNote,
      s('summary'),
      'Name: ' + s('name'),
      'Phone: ' + s('phone'),
      s('email') ? 'Email: ' + s('email') : '',
      'Address: ' + location,
      s('home') ? 'Home: ' + s('home') : '',
      'Extras: ' + (s('extras') || 'None'),
      'Parking fee: ' + s('parking'),
      d.waitlist ? 'Waiting list OK if time is unavailable' : '',
      s('notes') ? 'Notes: ' + s('notes') : '',
      '',
      'Block shown is the minimum job time (' + hours + ' h). Booking request: confirm with the customer.'
    ].filter(x => x !== '').join('\n');

    const title = (clash ? '⚠ CLASH – ' : '') + (isGift ? '🎁 GIFT clean: ' : 'Clean: ') + s('name') + ' – ' + s('summary');
    const event = cal.createEvent(title, start, end, { location: location, description: description });
    if (clash) event.setColor(CalendarApp.EventColor.RED);

    // Log the booking in a Google Sheet (created automatically the first time). Zapier reads this sheet.
    let sheetUrl = '';
    try {
      const sh = getSheet();
      sh.appendRow([
        new Date(), s('name'), s('phone'), s('email'), location, s('postcode'),
        s('date'), s('time'), s('service'), s('size'), s('frequency'),
        Number(d.price) || '', s('code'), s('extras'), s('parking'), (giftNote ? giftNote + ' ' : '') + (s('home') ? 'Home: ' + s('home') + '. ' : '') + s('notes'),
        clash ? 'CLASH' : '', 'New'
      ]);
      sheetUrl = sh.getParent().getUrl();
      if (isGift) {
        giftSheet().appendRow([new Date(), s('giftref'), s('buyer'), s('buyerPhone'), s('buyerEmail'), s('name'), s('email'),
          s('date') + ' ' + s('time'), s('giftWhat') || s('summary'), Number(d.giftPaid) || '', s('cardDesign'), s('cardMessage'), s('sendAt'),
          s('address') + (s('unit') ? ' (' + s('unit') + ')' : '') + ', ' + s('postcode'), 'Paid', '']);
      }
    } catch (sheetErr) { sheetUrl = 'Sheet failed: ' + sheetErr; }

    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      subject: (clash ? '⚠ Clash with an existing event: ' : '') + (isGift ? '🎁 Gift clean PAID: ' : 'New booking request: ') + s('name'),
      body: description + '\n\nStart: ' + Utilities.formatDate(start, TZ, 'EEE d MMM yyyy, h:mm a')
        + (sheetUrl ? '\n\nBookings sheet: ' + sheetUrl : '')
    });
    if (giftLocked) { giftLock.releaseLock(); giftLocked = false; try { sendDueGifts(); } catch (mailErr) {} }   // send the gift email now if it's due
    return reply('ok');
  } catch (err) {
    if (giftLocked) { try { giftLock.releaseLock(); } catch (x) {} }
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

function giftExists_(ref) {
  if (!ref) return false;
  const rows = giftSheet().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (String(rows[i][GC.ref]) === ref) return true;
  return false;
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

function handleLead(d) {
  const s = k => String(d[k] || '').slice(0, 500);
  const ss = getSheet().getParent();
  let sh = ss.getSheetByName('Leads');
  if (!sh) {
    sh = ss.insertSheet('Leads');
    sh.appendRow(LEAD_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LEAD_HEADERS.length).setFontWeight('bold');
  }
  sh.appendRow([new Date(), s('name'), s('phone'), s('email'), s('postcode'), s('service'), s('size'),
    s('frequency'), Number(d.price) || '', s('code'), 'New']);
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'New quote request (call them): ' + s('name'),
    body: ['Name: ' + s('name'), 'Phone: ' + s('phone'), s('email') ? 'Email: ' + s('email') : '',
      'Postcode: ' + s('postcode'), 'Looking at: ' + s('summary')].filter(x => x !== '').join('\n')
  });
  return reply('ok');
}

const LEAD_HEADERS = ['Received','Name','Phone','Email','Postcode','Service','Size','Frequency','Price','Code','Status'];

function reply(text) {
  return ContentService.createTextOutput(text);
}


// ---------- Gift cleans ----------
const GIFT_HEADERS = ['Created','Reference','Buyer name','Buyer phone','Buyer email','Recipient','Recipient email','Clean date/time','What they bought','Paid ($)','Card design','Card message','Send card at','Address','Status','Email sent'];
const GC = { ref: 1, buyer: 2, buyerEmail: 4, rname: 5, remail: 6, when: 7, what: 8, design: 10, msg: 11, sendAt: 12, addr: 13, status: 14, sent: 15 };   // 0-based
const DESIGNS = { 'Merry Christmas!': ['#c1121f', '🎄', '#e8636c', '#fdf1f2'], 'Happy Holidays!': ['#1b8a5a', '🎁', '#7ccf5a', '#eef8f1'], 'To a Special Person!': ['#d9731f', '✨', '#f2c14e', '#fdf3e7'], 'Thank You!': ['#1d6fa5', '💙', '#5cb3e6', '#e8f3f7'], 'Happy Birthday!': ['#8a3fbf', '🎂', '#d46bb5', '#f5eefa'] };

function giftSheet() {
  const ss = getSheet().getParent();
  let sh = ss.getSheetByName('Gifts');
  if (!sh) {
    sh = ss.insertSheet('Gifts');
    sh.appendRow(GIFT_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, GIFT_HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

// Run this ONCE from the editor (Run > setupGifts) and approve the permissions.
// It makes the gift emails go out by themselves: every 15 minutes, and straight away when you set a gift to Paid.
function setupGifts() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'sendDueGifts' || f === 'onGiftEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDueGifts').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('onGiftEdit').forSpreadsheet(getSheet().getParent()).onEdit().create();
  sendDueGifts();
}

function onGiftEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === 'Gifts') sendDueGifts();
}

// Emails the gift to the recipient once the row says Paid and the chosen send time has arrived.
function sendDueGifts() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const sh = giftSheet();
    const rows = sh.getDataRange().getValues();
    const now = new Date();
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[GC.status]).toLowerCase() !== 'paid' || r[GC.sent] || !r[GC.remail]) continue;
      let at = null;
      const raw = r[GC.sendAt];
      if (raw instanceof Date) at = raw;
      else if (String(raw).trim()) at = Utilities.parseDate(String(raw).trim(), TZ, 'yyyy-MM-dd HH:mm');
      if (at && at > now) continue;
      try {
        sendGiftEmail(r);
        sh.getRange(i + 1, GC.sent + 1).setValue(new Date());
      } catch (err) {
        sh.getRange(i + 1, GC.sent + 1).setValue('FAILED: ' + err);
      }
    }
  } finally { lock.releaseLock(); }
}

function esc_(t) { return String(t || '').replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])); }

function giftEmailSubject_(r) {
  return String(r[GC.design]) + ' ' + String(r[GC.buyer]) + ' has gifted you a clean 🎁';
}

function giftEmailHtml_(r) {
  const des = DESIGNS[r[GC.design]] || DESIGNS['Merry Christmas!'];
  const lbl = 'color:#4f6670;font-size:12px;letter-spacing:3px;text-transform:uppercase';
  const msg = r[GC.msg]
    ? '<div style="font:italic 19px/1.5 Georgia,serif;margin:16px 24px 20px;text-align:center">' + esc_(r[GC.msg]) + '</div>'
    : '<div style="height:10px"></div>';
  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:0 auto;color:#0d2530;text-align:center">' +
    '<div style="background:' + des[0] + ';background-image:linear-gradient(135deg,' + des[0] + ',' + des[2] + ');color:#fff;border-radius:16px;padding:36px 20px;text-align:center">' +
    '<div style="font-size:44px">' + des[1] + '</div>' +
    '<div style="font:italic bold 28px Georgia,serif;margin-top:8px">' + esc_(r[GC.design]) + '</div>' +
    '<div style="font-size:15px;margin-top:6px">A gift clean, just for you</div></div>' +
    '<div style="padding:26px 8px 4px;text-align:center">' +
    '<div style="' + lbl + '">This gift is for</div>' +
    '<div style="font:bold 30px Georgia,serif;margin:6px 0">' + esc_(r[GC.rname]) + '</div>' +
    msg +
    '<div style="' + lbl + '">With love from</div>' +
    '<div style="font:bold 22px Georgia,serif;margin:6px 0 4px">' + esc_(r[GC.buyer]) + '</div></div>' +
    '<div style="background:#e8f3f7;border-radius:12px;padding:16px 18px;margin:22px 0;text-align:center;line-height:1.45">' +
    '<b style="color:#1d6fa5;font-size:12px;letter-spacing:2px;text-transform:uppercase">Your gift</b><br>' + esc_(r[GC.what]) + '<br><br>' +
    '<b style="color:#1d6fa5;font-size:12px;letter-spacing:2px;text-transform:uppercase">When</b><br>' + esc_(formatWhen_(r[GC.when])) + '<br><br>' +
    '<b style="color:#1d6fa5;font-size:12px;letter-spacing:2px;text-transform:uppercase">Where</b><br>' + esc_(r[GC.addr]) + '</div>' +
    '<p style="margin:0 0 10px;text-align:center"><b>Need to change the date?</b> No problem. Call or message us on <a href="tel:0458283459">0458 283 459</a> and we’ll move it. Changes are free up to 48 hours before your clean. After that a late change fee may apply.</p>' +
    '<p style="margin:0 0 8px;text-align:center">It’s all paid for, so there’s nothing for you to pay. Your printable gift certificate is attached.</p>' +
    '<p style="color:#4f6670;font-size:14px;margin-top:24px;text-align:center">Hobart Cleaning Services · Hobart, Tasmania · We travel to you · Open 7 days, 8am–8pm</p></div>';
}

function sendGiftEmail(r) {
  const mail = {
    to: r[GC.remail],
    bcc: Session.getEffectiveUser().getEmail(),
    name: 'Hobart Cleaning Services',
    subject: giftEmailSubject_(r),
    htmlBody: giftEmailHtml_(r),
    body: 'This gift is for ' + r[GC.rname] + '\n\n' + (r[GC.msg] ? r[GC.msg] + '\n\n' : '') + 'With love from ' + r[GC.buyer] + '\n\n' +
      r[GC.what] + '\nWhen: ' + formatWhen_(r[GC.when]) + '\nWhere: ' + r[GC.addr] +
      '\n\nNeed to change the date? Call or message 0458 283 459. Free up to 48 hours before; a late change fee may apply after that.'
  };
  // Attach a printable gift certificate. If the PDF can't be made, the email still goes out without it.
  let pdf = null;
  try {
    pdf = giftPdf_(r);
    mail.attachments = [pdf];
  } catch (pdfErr) {}
  MailApp.sendEmail(mail);

  // A copy for the person who bought it, so they have it too. If this fails, the gift has still gone out.
  const buyerEmail = String(r[GC.buyerEmail] || '').trim();
  if (buyerEmail) {
    try {
      const copy = {
        to: buyerEmail,
        name: 'Hobart Cleaning Services',
        subject: 'Your copy: ' + giftEmailSubject_(r),
        htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:0 auto 16px;text-align:center;background:#f2c14e;color:#1d2b24;border-radius:10px;padding:10px 14px;font-size:14px">Your copy: this is the gift we emailed to <b>' + esc_(r[GC.rname]) + '</b> (' + esc_(r[GC.remail]) + '). Keep it handy in case they need it.</div>' + giftEmailHtml_(r),
        body: 'Your copy: this is the gift we emailed to ' + r[GC.rname] + ' (' + r[GC.remail] + ').\n\n' + mail.body
      };
      if (pdf) copy.attachments = [pdf];
      MailApp.sendEmail(copy);
    } catch (copyErr) {}
  }
}

function giftCertHtml_(r) {
  const des = DESIGNS[r[GC.design]] || DESIGNS['Merry Christmas!'];
  const col = des[0];
  const lbl = 'font-size:11px;letter-spacing:2px;text-transform:uppercase;color:#1d6fa5;font-weight:bold';
  const msg = r[GC.msg]
    ? '<div style="font:italic 19px Georgia,serif;line-height:1.5;margin:18px 30px 20px;text-align:center">' + esc_(r[GC.msg]) + '</div>'
    : '<div style="height:12px"></div>';
  return '<html><body style="margin:0;font-family:Helvetica,Arial,sans-serif;color:#0d2530;text-align:center">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="border:3px solid ' + col + '"><tr><td align="center" style="padding:0">' +
    '<table width="100%" cellpadding="0" cellspacing="0"><tr><td align="center" style="background:' + col + ';color:#ffffff;padding:34px 20px 30px;text-align:center">' +
    '<div style="font-size:12px;letter-spacing:4px;text-transform:uppercase">Hobart Cleaning Services</div>' +
    '<div style="font:italic bold 42px Georgia,serif;margin:14px 0 6px">' + esc_(r[GC.design]) + '</div>' +
    '<div style="font-size:15px">A gift clean, just for you</div></td></tr></table>' +
    '<table width="100%" cellpadding="0" cellspacing="0"><tr><td align="center" style="padding:26px 34px;text-align:center">' +
    '<div style="color:#4f6670;font-size:12px;letter-spacing:3px;text-transform:uppercase">This gift is for</div>' +
    '<div style="font:bold 34px Georgia,serif;margin:6px 0">' + esc_(r[GC.rname]) + '</div>' +
    msg +
    '<div style="color:#4f6670;font-size:12px;letter-spacing:3px;text-transform:uppercase">With love from</div>' +
    '<div style="font:bold 24px Georgia,serif;margin:6px 0 24px">' + esc_(r[GC.buyer]) + '</div>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:14px"><tr><td align="center" style="background:#e8f3f7;padding:16px 20px;font-size:17px;line-height:1.4;text-align:center">' +
    '<div style="' + lbl + '">Your gift</div>' + esc_(r[GC.what]) + '<br><br>' +
    '<div style="' + lbl + '">When</div>' + esc_(formatWhen_(r[GC.when])) + '<br><br>' +
    '<div style="' + lbl + '">Where</div>' + esc_(r[GC.addr]) + '</td></tr></table>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="border:2px solid #1d6fa5"><tr><td align="center" style="padding:14px 20px;font-size:14.5px;line-height:1.5;text-align:center">' +
    '<div style="font-size:17px;font-weight:bold;color:#1d6fa5;margin-bottom:6px">Need to change the date?</div>' +
    'No problem. Call or message us on <b>0458 283 459</b> and we’ll move it. Changes are free up to 48 hours before your clean. After that a late change fee may apply. It’s all paid for, so there’s nothing for you to pay.</td></tr></table>' +
    '<div style="margin-top:22px;color:#4f6670;font-size:12.5px;line-height:1.6;text-align:center"><b style="font:bold 18px Georgia,serif;color:#0d2530">Hobart Cleaning Services</b><br>Hobart, Tasmania · We travel to you · Open 7 days, 8am–8pm</div>' +
    '</td></tr></table></td></tr></table></body></html>';
}

function giftPdf_(r) {
  const blob = HtmlService.createHtmlOutput(giftCertHtml_(r)).getBlob().getAs('application/pdf');
  return blob.setName('Gift Certificate - ' + String(r[GC.rname]).replace(/[^A-Za-z0-9 ]/g, '') + '.pdf');
}

function formatWhen_(v) {
  try {
    const d = v instanceof Date ? v : Utilities.parseDate(String(v).trim(), TZ, 'yyyy-MM-dd HH:mm');
    return Utilities.formatDate(d, TZ, 'EEEE d MMMM yyyy') + ' at ' + Utilities.formatDate(d, TZ, 'h:mm a');
  } catch (e) { return String(v); }
}

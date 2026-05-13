// ════════════════════════════════════════════════════════════
//  טולמנס × צבע טרי '26 — סיורי רכישה
//  Google Apps Script backend
// ════════════════════════════════════════════════════════════

// ── הגדרות – שנה כאן בלבד ──────────────────────────────────
const CONFIG = {
  sheetId:     '1duwupaJ7-V5JRE5sJnlhWCp61QI89eIyIDWp17NFgSE',
  adminEmails: ['advakremer@gmail.com'],
  fairLocation: 'יריד צבע טרי, תל אביב',
  senderName:  'TOLLMAN\'S × FRESHPAINT',
};
// ─────────────────────────────────────────────────────────────

const SHEET_BOOKINGS = 'הזמנות';
const SHEET_SLOTS    = 'סלוטים';

// ════════════════════════════════════════════════════════════
//  Entry point
// ════════════════════════════════════════════════════════════
function doGet(e) {
  const action = (e.parameter.action || '').trim();
  let result;

  switch (action) {
    case 'availability': result = getAvailability();        break;
    case 'book':         result = bookSlot(e.parameter);   break;
    case 'cancel':       result = cancelSlot(e.parameter); break;
    case 'report':       result = getReport();             break;
    default:             result = { error: 'unknown_action' };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ════════════════════════════════════════════════════════════
//  זמינות סלוטים
// ════════════════════════════════════════════════════════════
function getAvailability() {
  const sheet = SpreadsheetApp.openById(CONFIG.sheetId).getSheetByName(SHEET_SLOTS);
  const rows  = sheet.getDataRange().getValues().slice(1);
  const booked = rows.filter(r => r[1] === 'מלא').map(r => r[0]);
  return { booked };
}

// ════════════════════════════════════════════════════════════
//  רכישת סיור
// ════════════════════════════════════════════════════════════
function bookSlot(p) {
  const { slot, name, phone, email, tickets, total } = p;
  if (!slot || !name || !phone || !email) {
    return { success: false, error: 'missing_fields' };
  }

  const ss            = SpreadsheetApp.openById(CONFIG.sheetId);
  const slotsSheet    = ss.getSheetByName(SHEET_SLOTS);
  const bookingsSheet = ss.getSheetByName(SHEET_BOOKINGS);

  const lock = LockService.getPublicLock();
  lock.waitLock(15000);

  try {
    const slotsData = slotsSheet.getDataRange().getValues();
    let slotRow = -1;

    for (let i = 1; i < slotsData.length; i++) {
      if (slotsData[i][0] === slot) {
        slotRow = i + 1;
        if (slotsData[i][1] === 'מלא') {
          return { success: false, error: 'slot_taken' };
        }
        break;
      }
    }

    if (slotRow === -1) return { success: false, error: 'slot_not_found' };

    slotsSheet.getRange(slotRow, 2).setValue('מלא');

    const bookingId = 'T' + Date.now().toString().slice(-6);
    const ts        = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm');
    bookingsSheet.appendRow([bookingId, ts, slot, name, phone, email, parseInt(tickets), parseInt(total), 'פעיל']);

    sendCustomerEmail({ email, name, slot, tickets, total, bookingId });
    sendAdminEmail({ name, phone, email, slot, tickets, total, bookingId });

    return { success: true, bookingId };

  } finally {
    lock.releaseLock();
  }
}

// ════════════════════════════════════════════════════════════
//  ביטול הזמנה
// ════════════════════════════════════════════════════════════
function cancelSlot(p) {
  const { bookingId } = p;
  if (!bookingId) return { success: false, error: 'missing_id' };

  const ss            = SpreadsheetApp.openById(CONFIG.sheetId);
  const slotsSheet    = ss.getSheetByName(SHEET_SLOTS);
  const bookingsSheet = ss.getSheetByName(SHEET_BOOKINGS);

  const bookRows = bookingsSheet.getDataRange().getValues();
  let slotName = null, bookRowIdx = -1;

  for (let i = 1; i < bookRows.length; i++) {
    if (bookRows[i][0] === bookingId) {
      slotName   = bookRows[i][2];
      bookRowIdx = i + 1;
      break;
    }
  }

  if (!slotName) return { success: false, error: 'booking_not_found' };

  bookingsSheet.getRange(bookRowIdx, 9).setValue('בוטל');

  const slotsData = slotsSheet.getDataRange().getValues();
  for (let i = 1; i < slotsData.length; i++) {
    if (slotsData[i][0] === slotName) {
      slotsSheet.getRange(i + 1, 2).setValue('פנוי');
      break;
    }
  }

  Logger.log('Cancelled booking ' + bookingId + ' – slot freed: ' + slotName);
  return { success: true };
}

// ════════════════════════════════════════════════════════════
//  מיילים
// ════════════════════════════════════════════════════════════
function sendCustomerEmail({ email, name, slot, tickets, total, bookingId }) {
  const calLink = buildCalendarLink(slot, name);
  const icsBlob = buildICS(slot, name);

  const subject = 'אישור הזמנה #' + bookingId + ' — סיור רכישה ביריד צבע טרי \'26';

  const R = 'direction:rtl;text-align:right;';
  const html = '<!DOCTYPE html>' +
'<html lang="he">' +
'<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
'<title>אישור הזמנה</title></head>' +
'<body style="margin:0;padding:0;background:#f4f1ec;font-family:Arial,sans-serif;' + R + '">' +

'<table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f1ec;padding:40px 16px;">' +
'<tr><td align="center">' +

'<table width="580" cellpadding="0" cellspacing="0" style="max-width:580px;width:100%;">' +

  '<!-- HEADER -->' +
  '<tr><td style="background:#1a1a1a;padding:36px 40px 28px;text-align:center;border-radius:4px 4px 0 0;">' +
    '<p style="margin:0 0 4px;color:#c8cce6;font-size:11px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;text-align:center;">טולמנ׳ס × צבע טרי \'26</p>' +
    '<h1 style="margin:0;color:#ffffff;font-size:26px;font-weight:normal;letter-spacing:1px;text-align:center;">סיורי רכישה</h1>' +
    '<p style="margin:12px 0 0;color:#a0a0a0;font-size:13px;font-family:Arial,sans-serif;text-align:center;">יריד צבע טרי · תל אביב · יוני 2026</p>' +
  '</td></tr>' +

  '<!-- GREEN BAR -->' +
  '<tr><td style="background:#4a7c59;padding:14px 40px;text-align:center;">' +
    '<p style="margin:0;color:#ffffff;font-size:14px;letter-spacing:1px;font-family:Arial,sans-serif;text-align:center;">✓&nbsp;&nbsp;ההזמנה אושרה בהצלחה</p>' +
  '</td></tr>' +

  '<!-- BODY -->' +
  '<tr><td style="background:#ffffff;padding:36px 40px;' + R + '">' +

    '<p style="margin:0 0 24px;color:#1a1a1a;font-size:18px;' + R + '">שלום ' + name + ',</p>' +
    '<p style="margin:0 0 28px;color:#444;font-size:15px;line-height:1.7;font-family:Arial,sans-serif;' + R + '">הרשמתך לסיור הרכישה ביריד צבע טרי \'26 התקבלה בהצלחה.<br>אנו מצפים לפגוש אותך!</p>' +

    '<!-- BOOKING BOX -->' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="background:#f8f6f2;border-radius:4px;border:1px solid #e8e3d8;margin-bottom:28px;">' +
      '<tr><td style="padding:16px 24px;border-bottom:1px solid #e8e3d8;' + R + '">' +
        '<p style="margin:0;color:#888;font-size:11px;letter-spacing:2px;font-family:Arial,sans-serif;text-transform:uppercase;' + R + '">פרטי ההזמנה</p>' +
      '</td></tr>' +
      '<tr><td style="padding:20px 24px;' + R + '">' +
        '<table width="100%" cellpadding="0" cellspacing="0">' +
          '<tr>' +
            '<td style="padding:6px 0;color:#888;font-size:13px;font-family:Arial,sans-serif;width:140px;' + R + '">מספר הזמנה</td>' +
            '<td style="padding:6px 0;color:#1a1a1a;font-size:14px;font-weight:bold;font-family:Arial,sans-serif;' + R + '">' + bookingId + '</td>' +
          '</tr>' +
          '<tr>' +
            '<td style="padding:6px 0;color:#888;font-size:13px;font-family:Arial,sans-serif;' + R + '">מועד הסיור</td>' +
            '<td style="padding:6px 0;color:#1a1a1a;font-size:14px;font-family:Arial,sans-serif;' + R + '">' + slot + '</td>' +
          '</tr>' +
          '<tr>' +
            '<td style="padding:6px 0;color:#888;font-size:13px;font-family:Arial,sans-serif;' + R + '">כרטיסי כניסה</td>' +
            '<td style="padding:6px 0;color:#1a1a1a;font-size:14px;font-family:Arial,sans-serif;' + R + '">' + tickets + '</td>' +
          '</tr>' +
          '<tr>' +
            '<td style="padding:10px 0 6px;color:#888;font-size:13px;font-family:Arial,sans-serif;border-top:1px solid #e8e3d8;' + R + '">סה"כ ששולם</td>' +
            '<td style="padding:10px 0 6px;color:#1a1a1a;font-size:16px;font-weight:bold;font-family:Arial,sans-serif;border-top:1px solid #e8e3d8;' + R + '">' + total + ' ₪</td>' +
          '</tr>' +
        '</table>' +
      '</td></tr>' +
    '</table>' +

    '<!-- INFO NOTE -->' +
    '<p style="margin:0 0 28px;color:#555;font-size:13px;line-height:1.7;background:#fef9f0;border-right:3px solid #c8a96e;padding:12px 16px;font-family:Arial,sans-serif;' + R + '">' +
      'כרטיסי הכניסה ליריד יישלחו לכתובת מייל זו סמוך למועד פתיחת היריד.' +
    '</p>' +

    '<!-- CALENDAR BUTTON -->' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:28px;">' +
      '<tr><td align="center">' +
        '<a href="' + calLink + '" style="display:inline-block;background:#1a1a1a;color:#ffffff;text-decoration:none;padding:14px 32px;font-size:14px;letter-spacing:1px;border-radius:2px;font-family:Arial,sans-serif;">📅 &nbsp;הוסף ליומן Google</a>' +
      '</td></tr>' +
    '</table>' +

    '<p style="margin:0;color:#999;font-size:12px;text-align:center;font-family:Arial,sans-serif;">קובץ .ics לכל יומן אחר (Apple, Outlook) מצורף למייל זה</p>' +

  '</td></tr>' +

  '<!-- FOOTER -->' +
  '<tr><td style="background:#1a1a1a;padding:24px 40px;text-align:center;border-radius:0 0 4px 4px;">' +
    '<p style="margin:0 0 8px;color:#c8cce6;font-size:12px;letter-spacing:2px;font-family:Arial,sans-serif;text-align:center;">טולמנ׳ס × צבע טרי \'26</p>' +
    '<p style="margin:0;color:#666;font-size:11px;font-family:Arial,sans-serif;text-align:center;">לפרטים נוספים: <a href="mailto:info@tollmans.co.il" style="color:#a0a0a0;">info@tollmans.co.il</a></p>' +
  '</td></tr>' +

'</table>' +

'</td></tr></table>' +
'</body></html>';

  const plainText = 'שלום ' + name + ',\n\nהרשמתך לסיור הרכישה ביריד צבע טרי \'26 אושרה!\n\nמספר הזמנה: ' + bookingId + '\nמועד הסיור: ' + slot + '\nכרטיסים: ' + tickets + '\nסכום: ' + total + ' ₪\n\nהוסף ליומן: ' + calLink + '\n\nטולמנס × צבע טרי \'26';

  MailApp.sendEmail({
    to:          email,
    subject:     subject,
    body:        plainText,
    htmlBody:    html,
    name:        CONFIG.senderName,
    attachments: icsBlob ? [icsBlob] : [],
  });
}

function sendAdminEmail({ name, phone, email, slot, tickets, total, bookingId }) {
  if (!CONFIG.adminEmails.length) return;

  const ts      = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm');
  const subject = '✓ הזמנה חדשה #' + bookingId + ' – ' + slot;

  const R2 = 'direction:rtl;text-align:right;';
  const html = '<!DOCTYPE html>' +
'<html lang="he">' +
'<head><meta charset="UTF-8"><title>הזמנה חדשה</title></head>' +
'<body style="margin:0;padding:0;background:#f4f1ec;font-family:Arial,sans-serif;' + R2 + '">' +
'<table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f1ec;padding:32px 16px;">' +
'<tr><td align="center">' +
'<table width="520" cellpadding="0" cellspacing="0" style="max-width:520px;width:100%;">' +

  '<tr><td style="background:#1a1a1a;padding:20px 32px;border-radius:4px 4px 0 0;' + R2 + '">' +
    '<p style="margin:0;color:#c8cce6;font-size:11px;letter-spacing:2px;' + R2 + '">טולמנ׳ס × צבע טרי \'26 — ניהול</p>' +
    '<h2 style="margin:6px 0 0;color:#ffffff;font-size:20px;font-weight:normal;' + R2 + '">✓ סיור רכישה חדש נרשם</h2>' +
  '</td></tr>' +

  '<tr><td style="background:#ffffff;padding:28px 32px;' + R2 + '">' +

    '<table width="100%" cellpadding="0" cellspacing="4">' +
      '<tr style="border-bottom:1px solid #f0f0f0;">' +
        '<td style="padding:10px 0;color:#888;font-size:12px;width:110px;' + R2 + '">מזהה הזמנה</td>' +
        '<td style="padding:10px 0;color:#1a1a1a;font-size:14px;font-weight:bold;' + R2 + '">' + bookingId + '</td>' +
      '</tr>' +
      '<tr><td style="padding:10px 0;color:#888;font-size:12px;' + R2 + '">שם</td><td style="padding:10px 0;color:#1a1a1a;font-size:14px;' + R2 + '">' + name + '</td></tr>' +
      '<tr><td style="padding:10px 0;color:#888;font-size:12px;' + R2 + '">טלפון</td><td style="padding:10px 0;color:#1a1a1a;font-size:14px;' + R2 + '">' + phone + '</td></tr>' +
      '<tr><td style="padding:10px 0;color:#888;font-size:12px;' + R2 + '">מייל</td><td style="padding:10px 0;color:#1a1a1a;font-size:14px;' + R2 + '"><a href="mailto:' + email + '" style="color:#4a7c59;">' + email + '</a></td></tr>' +
      '<tr><td style="padding:10px 0;color:#888;font-size:12px;' + R2 + '">סלוט</td><td style="padding:10px 0;color:#1a1a1a;font-size:14px;font-weight:bold;' + R2 + '">' + slot + '</td></tr>' +
      '<tr><td style="padding:10px 0;color:#888;font-size:12px;' + R2 + '">כרטיסים</td><td style="padding:10px 0;color:#1a1a1a;font-size:14px;' + R2 + '">' + tickets + '</td></tr>' +
      '<tr style="border-top:2px solid #1a1a1a;">' +
        '<td style="padding:12px 0;color:#1a1a1a;font-size:13px;font-weight:bold;' + R2 + '">סכום</td>' +
        '<td style="padding:12px 0;color:#1a1a1a;font-size:18px;font-weight:bold;' + R2 + '">' + total + ' ₪</td>' +
      '</tr>' +
    '</table>' +

    '<p style="margin:16px 0 0;color:#aaa;font-size:11px;border-top:1px solid #f0f0f0;padding-top:12px;' + R2 + '">זמן: ' + ts + '</p>' +

  '</td></tr>' +

  '<tr><td style="background:#1a1a1a;padding:16px 32px;text-align:center;border-radius:0 0 4px 4px;">' +
    '<p style="margin:0;color:#555;font-size:11px;text-align:center;">טולמנס × צבע טרי \'26 — מערכת סיורי רכישה</p>' +
  '</td></tr>' +

'</table>' +
'</td></tr></table>' +
'</body></html>';

  const plainBody = 'סיור רכישה חדש נרשם:\n\nמזהה: ' + bookingId + '\nשם: ' + name + '\nטלפון: ' + phone + '\nמייל: ' + email + '\nמועד הסיור: ' + slot + '\nכרטיסים: ' + tickets + '\nסכום: ' + total + ' ₪\nזמן: ' + ts;

  CONFIG.adminEmails.forEach(function(a) {
    MailApp.sendEmail({ to: a, subject: subject, body: plainBody, htmlBody: html, name: 'טולמנס — סיורי רכישה' });
  });
}

// ════════════════════════════════════════════════════════════
//  יומן – Google Calendar link + ICS
// ════════════════════════════════════════════════════════════
function parseSlotDates(slot) {
  const m = slot.match(/(\d+)\.(\d+)\s*\|\s*(\d+):(\d+)[–\-](\d+):(\d+)/);
  if (!m) return null;
  const [, day, month, sh, sm, eh, em] = m;
  const d = day.padStart(2, '0'), mo = month.padStart(2, '0');
  return {
    start: '2026' + mo + d + 'T' + sh + sm + '00',
    end:   '2026' + mo + d + 'T' + eh + em + '00',
  };
}

function buildCalendarLink(slot, name) {
  const dt = parseSlotDates(slot);
  if (!dt) return '';
  const title   = encodeURIComponent("סיור רכישה — יריד צבע טרי '26 × טולמנס");
  const details = encodeURIComponent("סיור רכישה פרטי עם אוצרת מקצועית.\nשם: " + name);
  const loc     = encodeURIComponent(CONFIG.fairLocation);
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + title + '&dates=' + dt.start + '/' + dt.end + '&details=' + details + '&location=' + loc;
}

function buildICS(slot, name) {
  const dt = parseSlotDates(slot);
  if (!dt) return null;
  const uid = 'siyur-' + Date.now() + '@tollmans.co.il';
  const now = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const ics = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Tollmans//Siyur Rechisha//HE',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    'UID:' + uid,
    'DTSTAMP:' + now,
    'DTSTART;TZID=Asia/Jerusalem:' + dt.start,
    'DTEND;TZID=Asia/Jerusalem:' + dt.end,
    "SUMMARY:סיור רכישה — יריד צבע טרי '26 × טולמנס",
    'DESCRIPTION:סיור רכישה פרטי עם אוצרת מקצועית.\\nשם: ' + name,
    'LOCATION:' + CONFIG.fairLocation,
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  return Utilities.newBlob(ics, 'text/calendar; charset=utf-8', 'siyur-rechisha.ics');
}

// ════════════════════════════════════════════════════════════
//  דוח הזמנות
// ════════════════════════════════════════════════════════════
function getReport() {
  const ss    = SpreadsheetApp.openById(CONFIG.sheetId);
  const sheet = ss.getSheetByName(SHEET_BOOKINGS);
  const rows  = sheet.getDataRange().getValues().slice(1);
  const bookings = rows
    .filter(r => r[0])
    .map(r => ({
      id:      r[0],
      date:    r[1],
      slot:    r[2],
      name:    r[3],
      phone:   r[4],
      email:   r[5],
      tickets: Number(r[6]) || 0,
      amount:  Number(r[7]) || 0,
      status:  r[8],
    }));
  return { success: true, bookings };
}

// ════════════════════════════════════════════════════════════
//  הכנת Google Sheet – הרץ פעם אחת בלבד!
// ════════════════════════════════════════════════════════════
function initSheets() {
  const ss = SpreadsheetApp.openById(CONFIG.sheetId);

  let bookings = ss.getSheetByName(SHEET_BOOKINGS) || ss.insertSheet(SHEET_BOOKINGS);
  bookings.clearContents();
  bookings.appendRow(['מזהה', 'תאריך הזמנה', 'סלוט', 'שם', 'טלפון', 'מייל', 'כרטיסים', 'סכום ₪', 'סטטוס']);
  bookings.getRange(1,1,1,9).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#ffffff');
  bookings.setColumnWidths(1, 9, 150);
  bookings.setFrozenRows(1);

  let slots = ss.getSheetByName(SHEET_SLOTS) || ss.insertSheet(SHEET_SLOTS);
  slots.clearContents();

  const ALL_SLOTS = [
    ['סלוט', 'סטטוס'],
    ['רביעי 24.6 | 15:00–16:30','פנוי'], ['רביעי 24.6 | 16:00–17:30','פנוי'],
    ['רביעי 24.6 | 17:00–18:30','פנוי'], ['רביעי 24.6 | 18:00–19:30','פנוי'],
    ['רביעי 24.6 | 19:00–20:30','פנוי'],
    ['חמישי 25.6 | 15:00–16:30','פנוי'], ['חמישי 25.6 | 16:00–17:30','פנוי'],
    ['חמישי 25.6 | 17:00–18:30','פנוי'], ['חמישי 25.6 | 18:00–19:30','פנוי'],
    ['חמישי 25.6 | 19:00–20:30','פנוי'],
    ['שישי 26.6 | 10:00–11:30','פנוי'],  ['שישי 26.6 | 11:00–12:30','פנוי'],
    ['שישי 26.6 | 12:00–13:30','פנוי'],  ['שישי 26.6 | 13:00–14:30','פנוי'],
    ['שישי 26.6 | 14:00–15:30','פנוי'],
    ['שבת 27.6 | 10:00–11:30','פנוי'],   ['שבת 27.6 | 11:00–12:30','פנוי'],
    ['שבת 27.6 | 12:00–13:30','פנוי'],   ['שבת 27.6 | 13:00–14:30','פנוי'],
    ['שבת 27.6 | 14:00–15:30','פנוי'],   ['שבת 27.6 | 15:00–16:30','פנוי'],
    ['ראשון 28.6 | 15:00–16:30','פנוי'], ['ראשון 28.6 | 16:00–17:30','פנוי'],
    ['ראשון 28.6 | 17:00–18:30','פנוי'], ['ראשון 28.6 | 18:00–19:30','פנוי'],
    ['ראשון 28.6 | 19:00–20:30','פנוי'],
    ['שני 29.6 | 15:00–16:30','פנוי'],   ['שני 29.6 | 16:00–17:30','פנוי'],
    ['שני 29.6 | 17:00–18:30','פנוי'],   ['שני 29.6 | 18:00–19:30','פנוי'],
    ['שני 29.6 | 19:00–20:30','פנוי'],
  ];

  slots.getRange(1,1,ALL_SLOTS.length,2).setValues(ALL_SLOTS);
  slots.getRange(1,1,1,2).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#ffffff');
  slots.getRange(2,2,ALL_SLOTS.length-1,1).setBackground('#e8f5e9');
  slots.setColumnWidth(1, 220);
  slots.setColumnWidth(2, 100);
  slots.setFrozenRows(1);

  SpreadsheetApp.flush();
  Logger.log('✓ גיליונות הוכנו בהצלחה – ' + (ALL_SLOTS.length-1) + ' סלוטים');
}

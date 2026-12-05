/**
 * Venue Room Booking, tahap 1: email notifikasi saat ada booking baru.
 * Pasang di Google Sheet "ROOM BOOKING (Responses)":
 * Extensions > Apps Script, tempel seluruh isi file ini.
 */

const CONFIG = {
  NOTIFY_EMAIL: 'harrisoneliezer@gmail.com', // boleh lebih dari satu, pisahkan dengan koma
  SHEET_NAME: 'Form Responses 1',
  HANDLER: 'notifyNewBooking',
  EMAIL_PER_BOOKING: false, // false = tidak kirim email tiap booking baru (ringkasan harian tetap dikirim Digest.gs)
};

// [label di email, awalan nama kolom di Sheet (huruf kecil)]
const FIELDS = [
  ['Acara', 'event name'],
  ['Pemesan', 'full name'],
  ['Telepon/WA', 'phone number'],
  ['Email', 'email'],
  ['Mulai', 'date start'],
  ['Selesai', 'date end'],
  ['Peralatan', 'equipment'],
  ['Sumber kunci', 'source of key'],
];

/** Dipanggil otomatis oleh trigger "On form submit". */
function notifyNewBooking(e) {
  try {
    const sheet = e && e.range ? e.range.getSheet() : getSheet_();
    const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
    if (CONFIG.EMAIL_PER_BOOKING) sendBookingEmail_(sheet, row);
    processRow_(sheet, row); // tahap 2: cek bentrok (file Conflict.gs)
  } catch (err) {
    console.error('notifyNewBooking gagal: ' + err);
    try {
      MailApp.sendEmail(
        CONFIG.NOTIFY_EMAIL,
        'ERROR script booking',
        String((err && err.stack) || err)
      );
    } catch (ignore) {}
  }
}

function sendBookingEmail_(sheet, row) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet
    .getRange(1, 1, 1, lastCol)
    .getDisplayValues()[0]
    .map((h) => String(h).trim().toLowerCase());
  const values = sheet.getRange(row, 1, 1, lastCol).getDisplayValues()[0];

  const pick = (prefix) => {
    const i = headers.findIndex((h) => h.startsWith(prefix));
    return i === -1 ? '' : String(values[i]).trim();
  };

  const lines = FIELDS.map(([label, prefix]) => label + ': ' + (pick(prefix) || '-'));
  const link =
    sheet.getParent().getUrl() + '#gid=' + sheet.getSheetId() + '&range=A' + row;
  const subject =
    'Booking baru: ' + (pick('event name') || '(tanpa nama)') + ' | ' + (pick('date start') || '-');
  const body = lines.join('\n') + '\n\nBaris sheet: ' + row + '\n' + link;

  MailApp.sendEmail({ to: CONFIG.NOTIFY_EMAIL, subject: subject, body: body });
}

function getSheet_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) throw new Error('Tab tidak ditemukan: ' + CONFIG.SHEET_NAME);
  return sheet;
}

/** Jalankan SEKALI untuk memasang trigger. Aman dijalankan ulang (tidak membuat dobel). */
function installTrigger() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === CONFIG.HANDLER)
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger(CONFIG.HANDLER).forSpreadsheet(ss).onFormSubmit().create();
  console.log('Trigger terpasang untuk: ' + CONFIG.HANDLER);
}

/** Cek trigger apa saja yang aktif di project ini (hasil di menu Execution log). */
function listTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  if (!triggers.length) console.log('Belum ada trigger.');
  triggers.forEach((t) =>
    console.log(t.getHandlerFunction() + ' | ' + t.getEventType() + ' | ' + t.getTriggerSource())
  );
}

/** Uji tanpa mengirim form: mengirim email dari baris data terakhir. */
function testLastRow() {
  notifyNewBooking();
}

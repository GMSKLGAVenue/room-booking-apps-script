/**
 * Venue Room Booking, tahap 3: catatan + ringkasan harian.
 * Tiap hari ~17:30 (zona waktu project), script:
 * 1. Mengumpulkan semua booking yang MASUK hari ini (berdasarkan kolom Timestamp form).
 * 2. Mencatatnya di tab "Log Harian" (dibuat otomatis).
 * 3. Mengirim ringkasan ke email: ruangan apa saja yang sudah di-assign, status, dan jamnya.
 * Buat file baru di Apps Script, namai "Digest", tempel isi file ini.
 */

const DG = {
  LOG_SHEET: 'Log Harian',
  HOUR: 17,
  MINUTE: 30,
};

function dailyDigest() {
  try {
    const sheet = getSheet_();
    const cols = ensureColumns_(sheet);
    const tz = Session.getScriptTimeZone();
    const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const fmt = (d, f) => (d instanceof Date ? Utilities.formatDate(d, tz, f) : String(d || ''));

    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    const headers = sheet
      .getRange(1, 1, 1, lastCol)
      .getValues()[0]
      .map((h) => String(h).trim().toLowerCase());
    const idx = (prefix) => headers.findIndex((h) => h.startsWith(prefix));
    const iTs = idx('timestamp');
    const iEvent = idx('event name');
    const iName = idx('full name');
    const iStart = idx('date start');
    const iEnd = idx('date end');
    if (iTs === -1) throw new Error('Kolom Timestamp tidak ditemukan');

    const rows = [];
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      data.forEach((r, n) => {
        const ts = r[iTs];
        if (!(ts instanceof Date) || fmt(ts, 'yyyy-MM-dd') !== today) return;
        rows.push({
          sheetRow: n + 2,
          room: String(r[cols.room - 1] || '').trim() || '(belum ada ruangan)',
          event: String(r[iEvent] || '').trim(),
          booker: String(r[iName] || '').trim(),
          start: r[iStart],
          end: r[iEnd],
          status: String(r[cols.status - 1] || '').trim() || '(belum diproses)',
          note: String(r[cols.note - 1] || '').trim(),
        });
      });
    }

    // Urutkan sesuai prioritas ruangan, lalu jam mulai
    const order = (room) => {
      const i = BK.ROOM_PRIORITY.indexOf(room);
      return i === -1 ? 99 : i;
    };
    rows.sort(
      (a, b) => order(a.room) - order(b.room) || (a.start instanceof Date && b.start instanceof Date ? a.start - b.start : 0)
    );

    writeLog_(today, rows, fmt);
    sendDigestEmail_(today, rows, fmt);
  } catch (err) {
    console.error('dailyDigest gagal: ' + err);
    try {
      MailApp.sendEmail(CONFIG.NOTIFY_EMAIL, 'ERROR script booking (digest)', String((err && err.stack) || err));
    } catch (ignore) {}
  }
}

function writeLog_(today, rows, fmt) {
  const ss = SpreadsheetApp.getActive();
  let log = ss.getSheetByName(DG.LOG_SHEET);
  if (!log) {
    log = ss.insertSheet(DG.LOG_SHEET);
    log.appendRow(['Tanggal log', 'Ruangan', 'Acara', 'Pemesan', 'Mulai', 'Selesai', 'Status', 'Catatan', 'Baris sheet']);
    log.setFrozenRows(1);
  }
  // Jalankan ulang di hari yang sama tidak membuat dobel: hapus catatan hari ini dulu
  const last = log.getLastRow();
  if (last >= 2) {
    const dates = log.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (let i = dates.length - 1; i >= 0; i--) {
      if (dates[i][0] === today) log.deleteRow(i + 2);
    }
  }
  if (!rows.length) return;
  const out = rows.map((r) => [
    today,
    r.room,
    r.event,
    r.booker,
    fmt(r.start, 'yyyy-MM-dd HH:mm'),
    fmt(r.end, 'yyyy-MM-dd HH:mm'),
    r.status,
    r.note,
    r.sheetRow,
  ]);
  log.getRange(log.getLastRow() + 1, 1, out.length, out[0].length).setValues(out);
}

function sendDigestEmail_(today, rows, fmt) {
  const bentrok = rows.filter((r) => r.room.toUpperCase() === 'BENTROK' || r.status === 'BENTROK').length;
  const subject =
    (bentrok ? '[' + bentrok + ' BENTROK] ' : '') +
    'Ringkasan booking ' + today + ' (' + rows.length + ' masuk)';
  if (!rows.length) {
    MailApp.sendEmail(CONFIG.NOTIFY_EMAIL, subject, 'Tidak ada booking baru yang masuk hari ini.');
    return;
  }
  const perhatian = rows.filter((r) => r.status !== 'OK');
  const lines = rows.map(
    (r) =>
      '- ' + r.room + ' | ' + r.event + ' (' + r.booker + ') | ' +
      fmt(r.start, 'dd MMM HH:mm') + '-' + fmt(r.end, 'HH:mm') + ' | ' + r.status +
      (r.note ? ' | ' + r.note : '')
  );
  const body =
    'Booking yang masuk hari ini:\n\n' + lines.join('\n') +
    (perhatian.length
      ? '\n\nPERLU PERHATIAN: ' + perhatian.length + ' booking belum berstatus OK (lihat di atas).'
      : '\n\nSemua booking berstatus OK.') +
    '\n\nCatatan lengkap: tab "' + DG.LOG_SHEET + '" di sheet booking.';
  MailApp.sendEmail(CONFIG.NOTIFY_EMAIL, subject, body);
}

/** Jalankan SEKALI: memasang trigger harian ~17:30. */
function installDigestTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'dailyDigest')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(DG.HOUR).nearMinute(DG.MINUTE).create();
  console.log('Trigger dailyDigest terpasang (harian, sekitar ' + DG.HOUR + ':' + DG.MINUTE + ').');
}

/**
 * Venue Room Booking, tahap 2: cek bentrok ruangan + buat event di kalender Events.
 * Buat file baru di project Apps Script (tombol + > Script), namai "Conflict", tempel isi file ini.
 *
 * Alur:
 * 1. Form masuk -> baris dibuatkan kolom Status / Assigned Room / Event ID / Catatan (otomatis).
 * 2. Kamu isi kolom "Assigned Room" (mis. 701 atau 709).
 * 3. Script cek kalender: ada event lain di ruangan sama yang waktunya tumpang tindih?
 *    - Tidak ada -> buat event, Status = OK
 *    - Ada       -> Assigned Room diisi "BENTROK", Status = BENTROK (tanpa email; dilaporkan Digest.gs)
 * Booking beruntun (selesai 10:00, berikutnya mulai 10:00) BUKAN bentrok.
 */

const BK = {
  CALENDAR_ID: 'rosckualalumpurvenue@gmail.com', // kalender "Events"
  COLS: {
    status: 'Status',
    room: 'Assigned Room',
    eventId: 'Event ID',
    note: 'Catatan',
  },
  // Urutan prioritas auto-assign. Tulisannya HARUS sama persis dengan isi Location di event kalender.
  ROOM_PRIORITY: ['Prayer Room', 'Green Room', 'Volunteer Room', 'Eagle Nest'],
  // Status yang boleh diproses (ulang). Ketik AUTO di kolom Status untuk minta auto-assign ulang.
  PENDING_STATUSES: ['', 'AUTO', 'PERLU RUANGAN'],
};

/** Event di kalender yang memakai ruangan itu dan tumpang tindih dengan [start, end). */
function clashesFor_(cal, room, start, end) {
  return cal.getEvents(start, end).filter(
    (ev) =>
      String(ev.getLocation() || '').trim().toLowerCase() === room.toLowerCase() &&
      ev.getStartTime() < end &&
      ev.getEndTime() > start
  );
}

/** Dipanggil dari notifyNewBooking (Code.gs) setiap ada kiriman form. */
function processRow_(sheet, row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // cegah dua form bersamaan sama-sama lolos
  try {
    const cols = ensureColumns_(sheet);
    const lastCol = sheet.getLastColumn();
    const headers = sheet
      .getRange(1, 1, 1, lastCol)
      .getValues()[0]
      .map((h) => String(h).trim().toLowerCase());
    const values = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
    const get = (prefix) => {
      const i = headers.findIndex((h) => h.startsWith(prefix));
      return i === -1 ? '' : values[i];
    };
    const set = (status, note, eventId) => {
      sheet.getRange(row, cols.status).setValue(status);
      sheet.getRange(row, cols.note).setValue(note || '');
      if (eventId !== undefined) sheet.getRange(row, cols.eventId).setValue(eventId);
    };

    const currentStatus = String(values[cols.status - 1] || '').trim();
    if (BK.PENDING_STATUSES.indexOf(currentStatus) === -1) return; // sudah diproses

    const start = toDate_(get('date start'));
    const end = toDate_(get('date end'));
    if (!start || !end) return set('TIDAK VALID', 'Tanggal mulai/selesai tidak terbaca');
    if (end <= start) return set('TIDAK VALID', 'Jam selesai tidak setelah jam mulai');

    const cal = CalendarApp.getCalendarById(BK.CALENDAR_ID);
    if (!cal) throw new Error('Kalender tidak ditemukan: ' + BK.CALENDAR_ID);

    const tz = Session.getScriptTimeZone();
    const eventName = String(get('event name')).trim() || '(tanpa nama)';
    const booker = String(get('full name')).trim();

    let room = String(values[cols.room - 1] || '').trim();
    let clashes = [];

    if (!room) {
      // Auto-assign: ruangan pertama (urut prioritas) yang kosong di jam itu
      for (let i = 0; i < BK.ROOM_PRIORITY.length; i++) {
        const c = clashesFor_(cal, BK.ROOM_PRIORITY[i], start, end);
        if (!c.length) {
          room = BK.ROOM_PRIORITY[i];
          break;
        }
      }
      if (!room) {
        // Tanpa email: tandai BENTROK di Assigned Room. Digest.gs yang melaporkan.
        sheet.getRange(row, cols.room).setValue('BENTROK');
        set('BENTROK', 'Semua ruangan penuh di jam itu (' + BK.ROOM_PRIORITY.join(', ') + ')');
        return;
      }
      sheet.getRange(row, cols.room).setValue(room);
    } else {
      clashes = clashesFor_(cal, room, start, end);
    }

    if (clashes.length) {
      const detail = clashes
        .map(
          (ev) =>
            ev.getTitle() +
            ' (' +
            Utilities.formatDate(ev.getStartTime(), tz, 'dd MMM HH:mm') +
            '-' +
            Utilities.formatDate(ev.getEndTime(), tz, 'HH:mm') +
            ')'
        )
        .join('; ');
      // Tanpa email: cukup tandai BENTROK di Assigned Room. Digest.gs yang melaporkan.
      sheet.getRange(row, cols.room).setValue('BENTROK');
      set('BENTROK', 'Ruang ' + room + ' yang diminta sudah dipakai: ' + detail);
      return;
    }

    const description =
      'Pemesan: ' + booker + '\n' +
      'Peralatan: ' + (String(get('equipment')).trim() || '-') + '\n' +
      'Sumber kunci: ' + (String(get('source of key')).trim() || '-') + '\n' +
      'Baris sheet: ' + row;
    const ev = cal.createEvent(eventName + ' (' + booker + ')', start, end, {
      location: room,
      description: description,
    });
    set('OK', '', ev.getId());
  } finally {
    lock.releaseLock();
  }
}

/** Jalan tiap 5 menit: proses baris yang sudah kamu isi Assigned Room-nya. */
function processPending() {
  try {
    const sheet = getSheet_();
    const cols = ensureColumns_(sheet);
    const last = sheet.getLastRow();
    if (last < 2) return;
    const status = sheet.getRange(2, cols.status, last - 1, 1).getValues();
    const room = sheet.getRange(2, cols.room, last - 1, 1).getValues();
    for (let i = 0; i < status.length; i++) {
      const s = String(status[i][0]).trim();
      const r = String(room[i][0]).trim();
      // Baris dengan ruangan terisi manual, atau yang kamu tandai AUTO.
      // Baris lama tanpa ruangan dan tanpa AUTO sengaja dilewati.
      if ((r && BK.PENDING_STATUSES.indexOf(s) !== -1) || s === 'AUTO') processRow_(sheet, i + 2);
    }
  } catch (err) {
    console.error('processPending gagal: ' + err);
    try {
      MailApp.sendEmail(CONFIG.NOTIFY_EMAIL, 'ERROR script booking', String((err && err.stack) || err));
    } catch (ignore) {}
  }
}

/** Membuat kolom Status/Assigned Room/Event ID/Catatan kalau belum ada. Mengembalikan nomor kolom. */
function ensureColumns_(sheet) {
  const out = {};
  Object.keys(BK.COLS).forEach((key) => {
    const name = BK.COLS[key];
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map((h) => String(h).trim());
    let idx = headers.indexOf(name);
    if (idx === -1) {
      sheet.getRange(1, lastCol + 1).setValue(name);
      idx = lastCol;
    }
    out[key] = idx + 1;
  });
  return out;
}

function toDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (!v) return null;
  const d = new Date(v);
  return isNaN(d) ? null : d;
}

/** Jalankan SEKALI: memasang trigger 5 menit untuk processPending. */
function installPendingTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'processPending')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processPending').timeBased().everyMinutes(5).create();
  console.log('Trigger processPending terpasang (tiap 5 menit).');
}

/** Uji: membuat kolom baru dan memproses baris data terakhir. */
function testConflictLastRow() {
  const sheet = getSheet_();
  processRow_(sheet, sheet.getLastRow());
}

/**
 * Google Apps Script untuk Undangan Pernikahan Digital (RSVP & Ucapan Tamu)
 *
 * Cara Deploy:
 * 1. Buka Google Sheet baru -> klik menu "Extensions" (Ekstensi) -> "Apps Script".
 * 2. Hapus kode bawaan, lalu tempel seluruh kode ini dan simpan (Ctrl+S).
 * 3. Klik "Deploy" -> "New deployment".
 * 4. Pilih Type: "Web app".
 * 5. Execute as: "Me" (akun Google Anda).
 * 6. Who has access: "Anyone" (Siapa saja).
 * 7. Klik "Deploy", izinkan akses (Authorize access), lalu salin "Web app URL".
 * 8. Tempel URL tersebut ke variabel GOOGLE_SCRIPT_URL di file index.html.
 */

const SHEET_NAME = 'RSVP';

function getOrCreateRsvpSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Waktu', 'Nama', 'Status Hadir', 'Jumlah Tamu', 'Ucapan']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Mengambil seluruh daftar ucapan & RSVP dari Google Sheet (urutan terbaru di atas)
 */
function doGet(e) {
  try {
    const sheet = getOrCreateRsvpSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return createJsonResponse({ ok: true, wishes: [] });
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    const wishes = values
      .filter((row) => String(row[1] || '').trim() !== '' && String(row[4] || '').trim() !== '')
      .map((row) => ({
        timestamp: String(row[0] || ''),
        name: String(row[1] || ''),
        status: String(row[2] || 'Hadir'),
        count: Number(row[3]) || 0,
        message: String(row[4] || ''),
      }))
      .reverse();

    return createJsonResponse({ ok: true, wishes });
  } catch (err) {
    return createJsonResponse({ ok: false, error: err.message, wishes: [] });
  }
}

/**
 * Menyimpan data konfirmasi kehadiran (RSVP) & ucapan baru ke Google Sheet
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    let payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    const name = String(payload.name || '').trim();
    const status = String(payload.status || 'Hadir').trim();
    const count = status === 'Tidak Hadir' ? 0 : (parseInt(payload.count, 10) || 1);
    const message = String(payload.message || '').trim();
    const timestamp = String(payload.timestamp || '').trim() ||
      Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd MMM yyyy, HH:mm');

    if (!name || !message) {
      return createJsonResponse({ ok: false, error: 'Nama dan ucapan wajib diisi.' });
    }

    const sheet = getOrCreateRsvpSheet();
    sheet.appendRow([timestamp, name, status, count, message]);

    return createJsonResponse({
      ok: true,
      saved: { timestamp, name, status, count, message },
    });
  } catch (err) {
    return createJsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

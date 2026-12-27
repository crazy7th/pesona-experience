/** API backend. Frontend di-host terpisah; doGet hanya untuk health check. */
function doGet() {
  return jsonOutput_({ success: true, service: APP_CONFIG.APP_TITLE, status: 'online' });
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(payload.action || '');
    let data;
    switch (action) {
      case 'getInitialData': data = AssignmentService.getInitialData(); break;
      case 'lookupRfid': data = RFIDService.lookup(payload.rfidId); break;
      case 'assignRfid': data = AssignmentService.assign(payload.playerId, payload.rfidId); break;
      default: throw new Error('Action API tidak dikenal.');
    }
    return jsonOutput_({ success: true, data: data });
  } catch (err) {
    return jsonOutput_({ success: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOutput_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

function setupSheets() { SpreadsheetService.setup(); return 'Sheets berhasil disiapkan.'; }

/** Jalankan SATU KALI setelah memastikan RFID 12739806 memang tidak dimiliki siapa pun.
 * Menghapus kedua record assignment lama untuk RFID tersebut agar bisa di-scan dan di-assign ulang.
 */
function repairInvalidRfid12739806() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetService.getSheet(APP_CONFIG.SHEETS.ASSIGNMENTS);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return 'Tidak ada assignment yang perlu dibersihkan.';
    const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    let removed = 0;
    for (let i = rows.length - 1; i >= 0; i--) {
      if (ValidationService.normalizeId(rows[i][3]) === '12739806') {
        sheet.deleteRow(i + 2);
        removed++;
      }
    }
    return removed + ' record untuk RFID 12739806 dihapus. Gelang sekarang belum ter-assign.';
  } finally { lock.releaseLock(); }
}

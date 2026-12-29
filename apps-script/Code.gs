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
      case 'lookupParticipant': data = ParticipantService.lookup(payload.rfidId); break;
      case 'assignRfid': data = AssignmentService.assign(payload.playerId, payload.rfidId); break;
      case 'getDrawData': data = AssignmentService.getDrawData(); break;
      case 'registerWristband': data = WristbandService.register(payload); break;
      case 'getRecentWristbands': data = WristbandService.getRecent(10); break;
      case 'lookupWristband': data = WristbandService.lookup(payload.rfidId); break;

      case 'getTeamByPlayerId': data = TeamService.getByPlayerId(payload.playerId); break;
      case 'getTeamManageData': data = TeamService.getManageData(payload.team); break;
      case 'saveTeamSessions': data = TeamService.saveSessions(payload); break;
      case 'lockTeam': data = TeamService.lockTeam(payload); break;

      case 'startCompetition': data = CompetitionService.startCompetition(payload); break;
      case 'getCompetitionStatus': data = CompetitionService.getStatus(payload); break;
      case 'checkTimeouts': data = CompetitionService.checkTimeouts(); break;

      case 'processRfidTap': data = CheckpointService.processRfidTap(payload); break;

      case 'getLeaderboard': data = StatisticsService.getLeaderboard(); break;
      case 'getTeamStats': data = StatisticsService.getTeamStats(payload.team); break;
      case 'recalculateStatistics': data = StatisticsService.recalculate(); break;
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

/** Pasang ini di Triggers Apps Script (Time-driven -> Minutes timer -> Every minute). */
function runCompetitionTimeoutCheck() {
  return CompetitionService.checkTimeouts();
}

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

function testDuplicateRfid() {
  const ss = SpreadsheetService.getSpreadsheet();
  const sheet = SpreadsheetService.getSheet(
    APP_CONFIG.SHEETS.ASSIGNMENTS
  );

  const lastRow = sheet.getLastRow();

  const rows = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues()
    : [];

  const targetRfids = ['12783216', '12739806'];

  const result = {
    spreadsheetName: ss.getName(),
    spreadsheetId: ss.getId(),
    sheetName: sheet.getName(),
    totalRecords: rows.length,
    duplicates: {}
  };

  targetRfids.forEach(id => {
    const matches = rows.filter(row =>
      ValidationService.normalizeId(row[3]) === id
    );

    result.duplicates[id] = {
      count: matches.length,
      records: matches
    };
  });

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

function testLookupExistingRfid() {
  const testIds = ['12783216', '12739806'];

  const results = testIds.map(function(id) {
    try {
      const result = RFIDService.lookup(id);

      return {
        rfid: id,
        status: 'ALLOWED',
        result: result
      };

    } catch (error) {
      return {
        rfid: id,
        status: 'BLOCKED',
        message: error.message
      };
    }
  });

  Logger.log(JSON.stringify(results, null, 2));
  return results;
}

function testGetDrawData() {
  try {
    const result = AssignmentService.getDrawData();

    Logger.log(JSON.stringify(result, null, 2));

    return result;

  } catch (error) {
    Logger.log('ERROR: ' + error.message);
    throw error;
  }
}
const SpreadsheetService = {
  getSpreadsheet: function() {
    if (APP_CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (!active) throw new Error('Spreadsheet belum terhubung. Isi APP_CONFIG.SPREADSHEET_ID di Config.gs.');
    return active;
  },
  getSheet: function(name) {
    const sheet = this.getSpreadsheet().getSheetByName(name);
    if (!sheet) throw new Error('Sheet "' + name + '" tidak ditemukan. Jalankan setupSheets().');
    return sheet;
  },
  readRows: function(name) {
    const sheet = this.getSheet(name);
    if (sheet.getLastRow() < 2) return [];
    return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  },
  appendRow: function(name, values) { this.getSheet(name).appendRow(values); },
  setup: function() {
    const ss = this.getSpreadsheet();
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.PLAYERS, APP_CONFIG.HEADERS.PLAYERS, APP_CONFIG.DEMO_PLAYERS || []);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.RFID, APP_CONFIG.HEADERS.RFID, APP_CONFIG.DEMO_RFID || []);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.ASSIGNMENTS, APP_CONFIG.HEADERS.ASSIGNMENTS, []);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.WRISTBAND, APP_CONFIG.HEADERS.WRISTBAND, []);

    const teamRows = (APP_CONFIG.VALID_TEAMS || ['tiger', 'cobra', 'crocodile', 'leopard']).map(function(team) {
      return [team, 'DRAFT', ''];
    });
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.TEAM, APP_CONFIG.HEADERS.TEAM, teamRows);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.TEAM_LINEUP, APP_CONFIG.HEADERS.TEAM_LINEUP, []);

    const wristbandSheet = ss.getSheetByName(APP_CONFIG.SHEETS.WRISTBAND);
    if (wristbandSheet) wristbandSheet.getRange('B:B').setNumberFormat('@');

    this.ensureSheet_(ss, APP_CONFIG.SHEETS.COMPETITION_SESSIONS, APP_CONFIG.HEADERS.COMPETITION_SESSIONS || [], []);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.COMPETITION_RESULTS, APP_CONFIG.HEADERS.COMPETITION_RESULTS || [], []);

    this.ensureSheet_(ss, APP_CONFIG.SHEETS.TEAM_SCORE_SUMMARY, APP_CONFIG.HEADERS.TEAM_SCORE_SUMMARY || [], []);
    this.ensureSheet_(ss, APP_CONFIG.SHEETS.TEAM_POINTS_LOG, APP_CONFIG.HEADERS.TEAM_POINTS_LOG || [], []);
  },
  ensureSheet_: function(ss, name, headers, demoRows) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() !== 0) return;
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    if (demoRows.length) sheet.getRange(2, 1, demoRows.length, headers.length).setValues(demoRows);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#172033').setFontColor('#ffffff');
    sheet.autoResizeColumns(1, headers.length);
  }
};
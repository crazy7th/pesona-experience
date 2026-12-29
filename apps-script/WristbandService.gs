
const WristbandService = {
  SHEET_NAME: 'Wristband',

  HEADERS: [
    'timestamp',
    'rfid_id',
    'team',
    'player_id',
    'player_name'
  ],

  VALID_TEAMS: [
    'tiger',
    'cobra',
    'crocodile',
    'leopard'
  ],

  getSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(this.SHEET_NAME);
      sheet.getRange(1, 1, 1, this.HEADERS.length)
        .setValues([this.HEADERS]);
      sheet.setFrozenRows(1);
    }

    // RFID column must always be stored as text.
    sheet.getRange('B:B').setNumberFormat('@');

    return sheet;
  },

  getAll: function () {
    const sheet = this.getSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return [];

    const rows = sheet
      .getRange(2, 1, lastRow - 1, 5)
      .getDisplayValues();

    return rows.map(function (row) {
      return {
        timestamp: row[0],
        rfidId: String(row[1]).trim(),
        team: row[2],
        playerId: row[3],
        playerName: row[4]
      };
    }).filter(function (item) {
      return item.rfidId;
    });
  },

  lookup: function (rfidId) {
    const id = String(rfidId || '').trim();
    if (!id) throw new Error('RFID ID wajib diisi.');

    const sheet = this.getSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return null;

    const values = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();

    const index = values.findIndex(row =>
      String(row[1]).trim() === id
    );

    if (index === -1) return null;

    const row = values[index];

    return {
      timestamp: row[0],
      rfidId: String(row[1]).trim(),
      team: String(row[2]).trim().toLowerCase(),
      playerId: row[3],
      playerName: row[4]
    };
  },

  register: function (payload) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      const rfidId = String(payload.rfidId || '').trim();
      const team = String(payload.team || '').trim().toLowerCase();
      const playerId = String(payload.playerId || '').trim();
      const playerName = String(payload.playerName || '').trim();

      if (!rfidId) throw new Error('RFID ID wajib diisi.');
      if (!this.VALID_TEAMS.includes(team)) {
        throw new Error('Team tidak valid.');
      }

      const sheet = this.getSheet();
      const lastRow = sheet.getLastRow();

      let targetRow = -1;

      if (lastRow >= 2) {
        const existingIds = sheet
          .getRange(2, 2, lastRow - 1, 1)
          .getDisplayValues();

        const index = existingIds.findIndex(row =>
          String(row[0]).trim() === rfidId
        );

        if (index !== -1) {
          targetRow = index + 2;
        }
      }

      const isUpdate = targetRow !== -1;

      if (!isUpdate) {
        targetRow = lastRow + 1;
      }

      const timestamp = new Date();

      // Pastikan RFID ID selalu disimpan sebagai text.
      sheet.getRange(targetRow, 2).setNumberFormat('@');

      sheet.getRange(targetRow, 1, 1, 5).setValues([[
        timestamp,
        rfidId,
        team,
        playerId,
        playerName
      ]]);

      return {
        updated: isUpdate,
        timestamp: Utilities.formatDate(
          timestamp,
          Session.getScriptTimeZone(),
          'dd/MM/yyyy HH:mm:ss'
        ),
        rfidId: rfidId,
        team: team,
        playerId: playerId,
        playerName: playerName
      };

    } finally {
      lock.releaseLock();
    }
  },

  getRecent: function (limit) {
    const records = this.getAll();

    return records
      .slice(-Math.max(1, Number(limit) || 10))
      .reverse();
  },
  
  getDrawData: function () {
    const records = this.getAll();
    const factions = {
      tiger: [],
      cobra: [],
      crocodile: [],
      leopard: []
    };
    const alias = {
      tiger: 'tiger', merah: 'tiger', red: 'tiger', 'red ninja': 'tiger',
      cobra: 'cobra', biru: 'cobra', blue: 'cobra', 'blue ninja': 'cobra',
      crocodile: 'crocodile', hijau: 'crocodile', green: 'crocodile', 'green ninja': 'crocodile',
      leopard: 'leopard', kuning: 'leopard', yellow: 'leopard', 'yellow ninja': 'leopard'
    };

    const seenIds = new Set();
    let total = 0;

    records.forEach(function (row) {
      const team = alias[String(row.team || '').trim().toLowerCase()];
      const playerId = String(row.playerId || '').trim();
      const playerName = String(row.playerName || '').trim();
      if (!team || !playerId || !playerName) return;
      if (seenIds.has(playerId)) return;
      seenIds.add(playerId);

      factions[team].push({
        playerId: playerId,
        playerName: playerName,
        team: team
      });
      total++;
    });

    return {
      source: this.SHEET_NAME,
      total: total,
      factions: factions
    };
  }
};

const RFIDService = {
  getAll: function() {
    return SpreadsheetService.readRows(APP_CONFIG.SHEETS.RFID)
      .map(function(row) { return { rfidId: ValidationService.normalizeId(row[0]), team: ValidationService.validateTeam(row[1]) }; })
      .filter(function(item) { return item.rfidId; });
  },
  getById: function(rfidId) {
    const id = ValidationService.normalizeId(rfidId);
    const matches = this.getAll().filter(function(item) { return item.rfidId === id; });
    if (matches.length > 1) throw new Error('Data master RFID duplikat: ' + id + '. Periksa sheet RFID.');
    return matches[0] || null;
  },
  lookup: function(rfidId) {
    const id = ValidationService.normalizeId(rfidId);
    ValidationService.requireValue(id, 'ID RFID kosong.');

    // PRIORITAS 1: Cek apakah RFID sudah pernah di-assign.
    const used = AssignmentService.findByRfid(id);
    if (used) {
      throw new Error(
        'WRISTBAND ALREADY ASSIGNED: RFID ' +
        id + ' sudah digunakan oleh ' +
        used.playerName + '.'
      );
    }

    // PRIORITAS 2: Jika belum digunakan, cek master RFID.
    const rfid = this.getById(id);
    if (!rfid) {
      throw new Error(
        'RFID ' + id + ' belum terdaftar di sheet RFID.'
      );
    }

    return rfid;
  }

};

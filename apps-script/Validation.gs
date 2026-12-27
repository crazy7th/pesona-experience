const ValidationService = {
  // RFID reader menghasilkan ID numerik 10 digit. Data lama yang kehilangan
  // leading zero dinormalisasi ke format kanonis yang sama.
  normalizeId: function(value) {
    const raw = String(value == null ? '' : value).trim().replace(/\\s+/g, '');
    if (!raw) return '';
    if (!/^\\d+$/.test(raw)) throw new Error('Format RFID tidak valid.');
    if (raw.length > 10) throw new Error('Panjang RFID tidak valid.');
    return raw.padStart(10, '0');
  },
  requireValue: function(value, message) {
    if (value === null || value === undefined || String(value).trim() === '') throw new Error(message);
  },
  validateTeam: function(team) {
    const normalized = String(team || '').trim().toUpperCase();
    if (APP_CONFIG.VALID_TEAMS.indexOf(normalized) === -1) throw new Error('Nama tim tidak valid: ' + normalized);
    return normalized;
  }
};

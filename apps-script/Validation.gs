const ValidationService = {
  // RFID disimpan sebagai teks 10 digit agar angka nol di depan tidak hilang.
  normalizeId: function(value) {
    const raw = String(value == null ? '' : value)
      .replace(/\s+/g, '')
      .trim();

    if (!raw) return '';
    if (!/^\d+$/.test(raw)) {
      throw new Error('Format RFID tidak valid. Pastikan reader mengirim angka saja.');
    }
    if (raw.length > 10) {
      throw new Error('Panjang RFID tidak valid (maksimal 10 digit).');
    }

    return raw.padStart(10, '0');
  },

  requireValue: function(value, message) {
    if (value === null || value === undefined || String(value).trim() === '') {
      throw new Error(message);
    }
  },

  validateTeam: function(team) {
    const normalized = String(team || '').trim().toUpperCase();
    if (APP_CONFIG.VALID_TEAMS.indexOf(normalized) === -1) {
      throw new Error('Nama tim tidak valid: ' + normalized);
    }
    return normalized;
  }
};

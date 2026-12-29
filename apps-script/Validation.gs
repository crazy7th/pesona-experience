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
    const raw = String(team || '').trim().toLowerCase();
    const aliases = {
      tiger: 'tiger',
      merah: 'tiger',
      cobra: 'cobra',
      biru: 'cobra',
      crocodile: 'crocodile',
      hijau: 'crocodile',
      leopard: 'leopard',
      kuning: 'leopard'
    };

    const canonical = aliases[raw] || raw;
    const validTeams = (typeof APP_CONFIG !== 'undefined' && Array.isArray(APP_CONFIG.VALID_TEAMS) && APP_CONFIG.VALID_TEAMS.length)
      ? APP_CONFIG.VALID_TEAMS.map(function(t) { return String(t).trim().toLowerCase(); })
      : ['tiger', 'cobra', 'crocodile', 'leopard'];

    if (validTeams.indexOf(canonical) === -1) {
      throw new Error('Nama tim tidak valid: ' + String(team || '').trim().toUpperCase());
    }

    return canonical;
  }
};

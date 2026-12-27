const ValidationService = {
  normalizeId: function(value) { return String(value == null ? '' : value).trim().replace(/\s+/g, ''); },
  requireValue: function(value, message) { if (value === null || value === undefined || String(value).trim() === '') throw new Error(message); },
  validateTeam: function(team) {
    const normalized = String(team || '').trim().toUpperCase();
    if (APP_CONFIG.VALID_TEAMS.indexOf(normalized) === -1) throw new Error('Nama tim tidak valid: ' + normalized);
    return normalized;
  }
};

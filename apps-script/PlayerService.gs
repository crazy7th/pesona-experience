const PlayerService = {
  getAll: function() {
    return SpreadsheetService.readRows(APP_CONFIG.SHEETS.PLAYERS)
      .map(function(row) { return { playerId: String(row[0]).trim(), name: String(row[1]).trim() }; })
      .filter(function(p) { return p.playerId && p.name; })
      .sort(function(a, b) { return a.name.localeCompare(b.name, 'id'); });
  },
  getById: function(playerId) {
    const id = String(playerId || '').trim();
    return this.getAll().find(function(p) { return p.playerId === id; }) || null;
  }
};

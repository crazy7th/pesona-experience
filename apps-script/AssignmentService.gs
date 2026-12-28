
const AssignmentService = {
  getAll: function() {
    return SpreadsheetService.readRows(APP_CONFIG.SHEETS.ASSIGNMENTS).map(function(row) {
      return {
        timestamp: row[0] instanceof Date
          ? Utilities.formatDate(
              row[0],
              Session.getScriptTimeZone(),
              'yyyy-MM-dd HH:mm:ss'
            )
          : String(row[0]),

        playerId: String(row[1]),
        playerName: String(row[2]),
        rfidId: ValidationService.normalizeId(row[3]),
        team: String(row[4]).toUpperCase()
      };
    });
  },

  findByPlayer: function(playerId) {
    const id = String(playerId || '').trim();

    return this.getAll().find(function(a) {
      return a.playerId === id;
    }) || null;
  },

  findByRfid: function(rfidId) {
    const id = ValidationService.normalizeId(rfidId);

    return this.getAll().find(function(a) {
      return a.rfidId === id;
    }) || null;
  },

  getInitialData: function() {
    const players = PlayerService.getAll();
    const assignments = this.getAll();

    const rfidCounts = {};
    const playerCounts = {};

    assignments.forEach(function(a) {
      rfidCounts[a.rfidId] = (rfidCounts[a.rfidId] || 0) + 1;
      playerCounts[a.playerId] = (playerCounts[a.playerId] || 0) + 1;
    });

    const integrityIssues = assignments.filter(function(a) {
      return rfidCounts[a.rfidId] > 1 ||
             playerCounts[a.playerId] > 1;
    });

    return {
      players: players.map(function(player) {
        const assignment = assignments.find(function(a) {
          return a.playerId === player.playerId;
        }) || null;

        return {
          playerId: player.playerId,
          name: player.name,
          assigned: Boolean(assignment),
          assignment: assignment
        };
      }),

      assignments: assignments,
      integrityIssues: integrityIssues,

      stats: {
        players: players.length,

        assigned: players.filter(function(p) {
          return playerCounts[p.playerId] > 0;
        }).length,

        available: Math.max(
          0,
          players.length -
          Object.keys(playerCounts).filter(function(id) {
            return playerCounts[id] > 0;
          }).length
        )
      }
    };
  },

  assign: function(playerId, rfidId) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);

    try {
      ValidationService.requireValue(
        playerId,
        'Player harus dipilih.'
      );

      const id = ValidationService.normalizeId(rfidId);

      ValidationService.requireValue(
        id,
        'ID RFID kosong.'
      );

      const player = PlayerService.getById(playerId);

      if (!player) {
        throw new Error('Player tidak ditemukan.');
      }

      const rfid = RFIDService.getById(id);

      if (!rfid) {
        throw new Error('RFID tidak terdaftar.');
      }

      const assignments = this.getAll();

      if (assignments.some(function(a) {
        return a.playerId === player.playerId;
      })) {
        throw new Error('Player ini sudah memiliki gelang.');
      }

      if (assignments.some(function(a) {
        return a.rfidId === id;
      })) {
        throw new Error('RFID ini sudah pernah digunakan.');
      }

      const assignment = {
        playerId: player.playerId,
        playerName: player.name,
        rfidId: id,
        team: rfid.team
      };

      SpreadsheetService.appendRow(
        APP_CONFIG.SHEETS.ASSIGNMENTS,
        [
          new Date(),
          assignment.playerId,
          assignment.playerName,
          assignment.rfidId,
          assignment.team
        ]
      );

      return {
        success: true,
        assignment: assignment
      };

    } finally {
      lock.releaseLock();
    }
  },

  // ==========================================
  // TEAM DRAW DATA
  // Read existing assignments without modifying
  // ==========================================

  getDrawData: function() {
    const assignments = this.getAll();

    const teamMap = {
      MERAH: 'RED NINJA',
      BIRU: 'BLUE NINJA',
      KUNING: 'YELLOW NINJA',
      HIJAU: 'GREEN NINJA'
    };

    const factions = {
      'RED NINJA': [],
      'BLUE NINJA': [],
      'YELLOW NINJA': [],
      'GREEN NINJA': []
    };

    assignments.forEach(function(a) {
      const faction = teamMap[a.team];

      if (!faction) {
        throw new Error(
          'Invalid team assignment for ' +
          a.playerName + ': ' + a.team
        );
      }

      factions[faction].push({
        playerId: a.playerId,
        playerName: a.playerName
      });
    });

    return {
      total: assignments.length,
      factions: factions
    };
  }
};

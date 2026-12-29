const TeamService = {
  TEAM_SHEET_NAME: APP_CONFIG.SHEETS.TEAM || 'Team',
  LINEUP_SHEET_NAME: APP_CONFIG.SHEETS.TEAM_LINEUP || 'TeamLineup',

  TEAM_HEADERS: [
    'team_id',
    'team_name',
    'assignment_status',
    'locked_at',
    'team_color'
  ],

  LINEUP_HEADERS: [
    'player_id',
    'team',
    'session',
    'queue_order',
    'locked_at',
    'updated_at'
  ],

  VALID_TEAMS: APP_CONFIG.VALID_TEAMS || ['tiger', 'cobra', 'crocodile', 'leopard'],
  VALID_SESSIONS: APP_CONFIG.VALID_SESSIONS || ['S1', 'S2'],
  LOCK_TIMEOUT_MS: APP_CONFIG.LOCK_TIMEOUT_MS || 10000,

  getTeamSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.TEAM_SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(this.TEAM_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.TEAM_HEADERS.length)
        .setValues([this.TEAM_HEADERS]);
      sheet.setFrozenRows(1);
    }

    if (sheet.getLastRow() === 1) {
      const defaults = {
        tiger: ['Tiger', 'merah'],
        cobra: ['Cobra', 'biru'],
        crocodile: ['Crocodile', 'hijau'],
        leopard: ['Leopard', 'kuning']
      };
      const rows = this.VALID_TEAMS.map(function (team) {
        const meta = defaults[team] || [team, ''];
        return [team, meta[0], 'DRAFT', '', meta[1]];
      });
      sheet.getRange(2, 1, rows.length, 5).setValues(rows);
    }

    return sheet;
  },

  getLineupSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.LINEUP_SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(this.LINEUP_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.LINEUP_HEADERS.length)
        .setValues([this.LINEUP_HEADERS]);
      sheet.setFrozenRows(1);
    }

    return sheet;
  },

  getByPlayerId: function (playerId) {
    const pid = String(playerId || '').trim();
    if (!pid) throw new Error('Player ID wajib diisi.');

    const activePlayers = this._readActiveWristbandPlayers();
    const matches = activePlayers.filter(function (item) {
      return item.playerId === pid;
    });

    if (matches.length === 0) {
      throw new Error('Player ID "' + pid + '" tidak ditemukan.');
    }
    if (matches.length > 1) {
      throw new Error('Duplikasi data terdeteksi untuk Player ID "' + pid + '".');
    }

    const player = matches[0];
    const teamMeta = this._getTeamStatus(player.team);

    return {
      playerId: player.playerId,
      playerName: player.playerName,
      team: player.team,
      assignmentStatus: teamMeta.assignmentStatus,
      lockedAt: teamMeta.lockedAt
    };
  },

  getManageData: function (team) {
    const normalizedTeam = String(team || '').trim().toLowerCase();
    if (!this.VALID_TEAMS.includes(normalizedTeam)) {
      throw new Error('Team tidak valid: "' + normalizedTeam + '".');
    }

    this.getTeamSheet();
    this.getLineupSheet();

    const activePlayers = this._readActiveWristbandPlayers();
    this._assertNoGlobalDuplicatePlayerIds(activePlayers);

    const teamPlayers = activePlayers.filter(function (item) {
      return item.team === normalizedTeam;
    });
    const lineupMap = this._readTeamLineupMap(normalizedTeam);
    const teamMeta = this._getTeamStatus(normalizedTeam);

    const players = teamPlayers.map(function (player) {
      const assigned = lineupMap[player.playerId] || {};
      return {
        playerId: player.playerId,
        playerName: player.playerName,
        rfidId: player.rfidId,
        team: player.team,
        session: assigned.session || '',
        queueOrder: assigned.queueOrder || ''
      };
    });

    return {
      team: normalizedTeam,
      assignmentStatus: teamMeta.assignmentStatus,
      lockedAt: teamMeta.lockedAt,
      players: players
    };
  },

  getTeamSummary: function () {
    const teamSheet = this.getTeamSheet();
    const lineupSheet = this.getLineupSheet();

    const teamLastRow = teamSheet.getLastRow();
    const teamRows = teamLastRow >= 2
      ? teamSheet.getRange(2, 1, teamLastRow - 1, 5).getDisplayValues()
      : [];

    const lineupLastRow = lineupSheet.getLastRow();
    const lineupRows = lineupLastRow >= 2
      ? lineupSheet.getRange(2, 1, lineupLastRow - 1, 6).getDisplayValues()
      : [];

    // Hitung jumlah pemain per tim & sesi (S1 / S2)
    const lineupStats = {};
    this.VALID_TEAMS.forEach(function (t) {
      lineupStats[t] = { s1: 0, s2: 0, totalAssigned: 0, lastUpdatedAt: '' };
    });

    for (let i = 0; i < lineupRows.length; i++) {
      const t = String(lineupRows[i][1] || '').trim().toLowerCase();
      const sess = String(lineupRows[i][2] || '').trim().toUpperCase();
      const updatedAt = String(lineupRows[i][5] || '').trim();
      if (!lineupStats[t]) continue;

      if (sess === 'S1') lineupStats[t].s1++;
      else if (sess === 'S2') lineupStats[t].s2++;
      if (sess === 'S1' || sess === 'S2') lineupStats[t].totalAssigned++;

      if (updatedAt && updatedAt > lineupStats[t].lastUpdatedAt) {
        lineupStats[t].lastUpdatedAt = updatedAt;
      }
    }

    // Hitung total pemain aktif dari Wristband
    const activePlayers = this._readActiveWristbandPlayers();
    const activeCountByTeam = {};
    this.VALID_TEAMS.forEach(function (t) { activeCountByTeam[t] = 0; });
    for (let i = 0; i < activePlayers.length; i++) {
      const t = activePlayers[i].team;
      if (activeCountByTeam[t] !== undefined) activeCountByTeam[t]++;
    }

    // Gabungkan data sheet Team + statistik lineup
    const teams = teamRows.map(function (row) {
      const id = String(row[0] || '').trim().toLowerCase();
      const stats = lineupStats[id] || { s1: 0, s2: 0, totalAssigned: 0, lastUpdatedAt: '' };
      const totalActive = activeCountByTeam[id] || 0;
      const unassigned = Math.max(0, totalActive - stats.totalAssigned);

      return {
        team: id,
        teamName: String(row[1] || id).trim(),
        assignmentStatus: String(row[2] || 'DRAFT').trim().toUpperCase(),
        lockedAt: String(row[3] || '').trim(),
        teamColor: String(row[4] || '').trim(),
        totalActive: totalActive,
        s1Count: stats.s1,
        s2Count: stats.s2,
        unassignedCount: unassigned,
        lastUpdatedAt: stats.lastUpdatedAt
      };
    });

    return {
      generatedAt: new Date().toISOString(),
      teams: teams
    };
  },

  saveSessions: function (payload) {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const data = payload || {};
      const team = String(data.team || '').trim().toLowerCase();
      const assignments = Array.isArray(data.assignments) ? data.assignments : [];

      if (!this.VALID_TEAMS.includes(team)) {
        throw new Error('Team tidak valid: "' + team + '".');
      }

      const teamMeta = this._getTeamStatus(team);
      if (teamMeta.assignmentStatus === 'LOCKED') {
        throw new Error('Tim "' + team + '" sudah LOCKED dan tidak dapat diubah.');
      }

      const activePlayers = this._readActiveWristbandPlayers();
      this._assertNoGlobalDuplicatePlayerIds(activePlayers);

      const validPlayerIds = new Set(
        activePlayers
          .filter(function (item) { return item.team === team; })
          .map(function (item) { return item.playerId; })
      );

      const seenPlayerIds = new Set();
      const sanitized = [];

      for (let i = 0; i < assignments.length; i++) {
        const item = assignments[i] || {};
        const pid = String(item.playerId || '').trim();
        const session = String(item.session || '').trim().toUpperCase();
        const rawOrder = item.queueOrder;
        const order = (rawOrder === '' || rawOrder === null || rawOrder === undefined)
          ? ''
          : Number(rawOrder);

        if (!validPlayerIds.has(pid)) {
          throw new Error('Player ID "' + pid + '" bukan pemain aktif tim "' + team + '".');
        }
        if (seenPlayerIds.has(pid)) {
          throw new Error('Duplikasi Player ID "' + pid + '" di payload.');
        }
        seenPlayerIds.add(pid);

        if (session && !this.VALID_SESSIONS.includes(session)) {
          throw new Error('Session tidak valid untuk Player ID "' + pid + '": "' + session + '".');
        }
        if (order !== '' && (!Number.isInteger(order) || order < 1)) {
          throw new Error('queueOrder tidak valid untuk Player ID "' + pid + '".');
        }

        sanitized.push({
          playerId: pid,
          team: team,
          session: session,
          queueOrder: order
        });
      }

      const now = new Date().toISOString();
      this._writeTeamLineup(team, sanitized, '', now);

      return {
        team: team,
        assignmentStatus: 'DRAFT',
        updatedAt: now
      };
    } finally {
      lock.releaseLock();
    }
  },

  lockTeam: function (payload) {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const data = payload || {};
      const team = String(data.team || '').trim().toLowerCase();

      if (!this.VALID_TEAMS.includes(team)) {
        throw new Error('Team tidak valid: "' + team + '".');
      }

      const teamMeta = this._getTeamStatus(team);
      if (teamMeta.assignmentStatus === 'LOCKED') {
        throw new Error('Tim "' + team + '" sudah LOCKED sebelumnya.');
      }

      const activePlayers = this._readActiveWristbandPlayers();
      this._assertNoGlobalDuplicatePlayerIds(activePlayers);

      const teamPlayers = activePlayers.filter(function (item) {
        return item.team === team;
      });

      if (teamPlayers.length === 0) {
        throw new Error('Tidak ada pemain aktif pada tim "' + team + '".');
      }

      let sourceList = [];
      if (Array.isArray(data.assignments) && data.assignments.length > 0) {
        sourceList = data.assignments;
      } else {
        const lineupMap = this._readTeamLineupMap(team);
        sourceList = teamPlayers.map(function (player) {
          const current = lineupMap[player.playerId] || {};
          return {
            playerId: player.playerId,
            session: current.session || '',
            queueOrder: current.queueOrder || ''
          };
        });
      }

      const byPid = {};
      for (let i = 0; i < sourceList.length; i++) {
        const item = sourceList[i] || {};
        const pid = String(item.playerId || '').trim();
        if (byPid[pid]) {
          throw new Error('Duplikasi Player ID "' + pid + '" saat lock.');
        }
        byPid[pid] = {
          playerId: pid,
          team: team,
          session: String(item.session || '').trim().toUpperCase(),
          queueOrder: Number(item.queueOrder)
        };
      }

      const finalAssignments = [];
      const ordersBySession = { S1: [], S2: [] };

      for (let i = 0; i < teamPlayers.length; i++) {
        const player = teamPlayers[i];
        const entry = byPid[player.playerId];

        if (!entry) {
          throw new Error('Player ID "' + player.playerId + '" belum di-assign.');
        }
        if (!this.VALID_SESSIONS.includes(entry.session)) {
          throw new Error('Player ID "' + player.playerId + '" wajib memiliki sesi S1 atau S2.');
        }
        if (!Number.isInteger(entry.queueOrder) || entry.queueOrder < 1) {
          throw new Error('Player ID "' + player.playerId + '" wajib memiliki queueOrder >= 1.');
        }

        ordersBySession[entry.session].push(entry.queueOrder);
        finalAssignments.push(entry);
      }

      const sessions = this.VALID_SESSIONS;
      for (let s = 0; s < sessions.length; s++) {
        const sess = sessions[s];
        const orders = ordersBySession[sess].slice().sort(function (a, b) { return a - b; });
        for (let i = 0; i < orders.length; i++) {
          if (orders[i] !== i + 1) {
            throw new Error(
              'Urutan queueOrder sesi ' + sess + ' tim "' + team + '" harus berurutan 1 sampai ' + orders.length + '.'
            );
          }
        }
      }

      const now = new Date().toISOString();
      this._writeTeamLineup(team, finalAssignments, now, now);
      this._setTeamLocked(team, now);

      return {
        team: team,
        assignmentStatus: 'LOCKED',
        lockedAt: now,
        totalPlayers: finalAssignments.length,
        s1Count: ordersBySession.S1.length,
        s2Count: ordersBySession.S2.length
      };
    } finally {
      lock.releaseLock();
    }
  },

  _readActiveWristbandPlayers: function () {
    const records = WristbandService.getAll();
    const self = this;

    return records
      .map(function (row) {
        return {
          rfidId: String(row.rfidId || '').trim(),
          team: String(row.team || '').trim().toLowerCase(),
          playerId: String(row.playerId || '').trim(),
          playerName: String(row.playerName || '').trim()
        };
      })
      .filter(function (item) {
        return item.playerId && item.playerName && self.VALID_TEAMS.includes(item.team);
      });
  },

  _assertNoGlobalDuplicatePlayerIds: function (activePlayers) {
    const seen = new Set();
    for (let i = 0; i < activePlayers.length; i++) {
      const pid = activePlayers[i].playerId;
      if (seen.has(pid)) {
        throw new Error('Duplikasi global terdeteksi pada player_id "' + pid + '" di sheet Wristband.');
      }
      seen.add(pid);
    }
  },

  _getTeamStatus: function (team) {
    const sheet = this.getTeamSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { team: team, assignmentStatus: 'DRAFT', lockedAt: '' };
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]).trim().toLowerCase() === team) {
        return {
          team: team,
          assignmentStatus: String(values[i][2] || 'DRAFT').trim().toUpperCase(),
          lockedAt: String(values[i][3] || '').trim()
        };
      }
    }

    return { team: team, assignmentStatus: 'DRAFT', lockedAt: '' };
  },

  _setTeamLocked: function (team, lockedAtIso) {
    const sheet = this.getTeamSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const values = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
      for (let i = 0; i < values.length; i++) {
        if (String(values[i][0]).trim().toLowerCase() === team) {
          sheet.getRange(i + 2, 3, 1, 2).setValues([['LOCKED', lockedAtIso]]);
          return;
        }
      }
    }
    sheet.appendRow([team, team, 'LOCKED', lockedAtIso, '']);
  },

  _readTeamLineupMap: function (team) {
    const sheet = this.getLineupSheet();
    const lastRow = sheet.getLastRow();
    const map = {};
    if (lastRow < 2) return map;

    const values = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    for (let i = 0; i < values.length; i++) {
      const rowTeam = String(values[i][1] || '').trim().toLowerCase();
      if (rowTeam !== team) continue;

      const pid = String(values[i][0] || '').trim();
      if (!pid) continue;

      map[pid] = {
        playerId: pid,
        team: rowTeam,
        session: String(values[i][2] || '').trim().toUpperCase(),
        queueOrder: values[i][3] === '' ? '' : Number(values[i][3]),
        lockedAt: String(values[i][4] || '').trim(),
        updatedAt: String(values[i][5] || '').trim()
      };
    }

    return map;
  },

  _writeTeamLineup: function (team, assignments, lockedAtIso, updatedAtIso) {
    const sheet = this.getLineupSheet();
    const lastRow = sheet.getLastRow();
    const keptRows = [];

    if (lastRow >= 2) {
      const values = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
      for (let i = 0; i < values.length; i++) {
        const rowTeam = String(values[i][1] || '').trim().toLowerCase();
        if (rowTeam !== team) {
          keptRows.push(values[i]);
        }
      }
    }

    const newRows = assignments.map(function (item) {
      return [
        String(item.playerId),
        team,
        item.session,
        item.queueOrder,
        lockedAtIso,
        updatedAtIso
      ];
    });

    const finalRows = keptRows.concat(newRows);
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 6).clearContent();
    }
    if (finalRows.length > 0) {
      sheet.getRange(2, 1, finalRows.length, 6).setValues(finalRows);
    }
  }
};
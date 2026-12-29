const CheckpointService = {
  VALID_TEAMS: APP_CONFIG.VALID_TEAMS || ['tiger', 'cobra', 'crocodile', 'leopard'],
  VALID_SESSIONS: APP_CONFIG.VALID_SESSIONS || ['S1', 'S2'],
  VALID_CHECKPOINTS: APP_CONFIG.VALID_CHECKPOINTS || ['CP1', 'CP2', 'CP3'],
  TIMEOUT_MS: (APP_CONFIG.TIMEOUT_MINUTES || 15) * 60 * 1000,
  PASS_POINTS: (APP_CONFIG.POINTS && APP_CONFIG.POINTS.PASS) !== undefined ? APP_CONFIG.POINTS.PASS : 50,
  FAIL_POINTS: (APP_CONFIG.POINTS && APP_CONFIG.POINTS.FAIL) !== undefined ? APP_CONFIG.POINTS.FAIL : -50,
  WIN_CP_POINTS: (APP_CONFIG.POINTS && APP_CONFIG.POINTS.WIN_CP) !== undefined ? APP_CONFIG.POINTS.WIN_CP : 70,
  LOCK_TIMEOUT_MS: APP_CONFIG.LOCK_TIMEOUT_MS || 10000,
  COOLDOWN_MS: 5000,

  processRfidTap: function (payload) {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const data = payload || {};
      const rfidId = String(data.rfidId || '').trim();
      const session = String(data.session || '').trim().toUpperCase();
      const checkpoint = String(data.checkpoint || '').trim().toUpperCase();
      const readerId = String(data.readerId || 'READER').trim();

      if (!rfidId) throw new Error('RFID ID wajib diisi.');
      if (!this.VALID_SESSIONS.includes(session)) {
        throw new Error('Session tidak valid: "' + session + '".');
      }
      if (!this.VALID_CHECKPOINTS.includes(checkpoint)) {
        throw new Error('Checkpoint tidak valid: "' + checkpoint + '".');
      }

      // Sinkronkan timeout 15 menit yang sudah lewat sebelum memvalidasi tap
      CompetitionService.checkTimeouts();

      // 1. Validasi sesi kompetisi harus RUNNING
      const sessionMeta = CompetitionService._findSessionRow(session, checkpoint);
      if (!sessionMeta || sessionMeta.status !== 'RUNNING') {
        throw new Error('Kompetisi ' + session + ' - ' + checkpoint + ' belum RUNNING.');
      }

      const globalStartMs = new Date(sessionMeta.globalStartTime).getTime();
      if (!globalStartMs || isNaN(globalStartMs)) {
        throw new Error('globalStartTime tidak valid pada sesi ' + session + ' - ' + checkpoint + '.');
      }

      // 2. Validasi RFID terdaftar & memiliki playerId + playerName aktif
      const wristband = WristbandService.lookup(rfidId);
      if (!wristband) {
        throw new Error('RFID "' + rfidId + '" tidak terdaftar di Wristband.');
      }

      const playerId = String(wristband.playerId || '').trim();
      const playerName = String(wristband.playerName || '').trim();
      const team = String(wristband.team || '').trim().toLowerCase();

      if (!playerId || !playerName) {
        throw new Error('Gelang cadangan / belum aktif tidak diizinkan tap pada kompetisi.');
      }
      if (!this.VALID_TEAMS.includes(team)) {
        throw new Error('Team pemain tidak valid: "' + team + '".');
      }

      // 3. Validasi pemain masuk ke sesi yang sedang berlangsung (1 pemain = 1 sesi)
      const lineupMap = TeamService._readTeamLineupMap(team);
      const lineupEntry = lineupMap[playerId];
      if (!lineupEntry || lineupEntry.session !== session) {
        throw new Error('Pemain ' + playerName + ' (' + playerId + ') tidak terdaftar pada sesi ' + session + '.');
      }

      // 4. Baca baris hasil kompetisi & pastikan 1 record per (session, checkpoint, player_id)
      const resultSheet = CompetitionService.getResultSheet();
      const rLastRow = resultSheet.getLastRow();
      if (rLastRow < 2) {
        throw new Error('Antrean kompetisi belum tersedia.');
      }

      const headers = CompetitionService.RESULT_HEADERS;
      const rValues = resultSheet.getRange(2, 1, rLastRow - 1, headers.length).getDisplayValues();

      const matchingIndices = [];
      const teamIndices = [];

      for (let i = 0; i < rValues.length; i++) {
        const row = rValues[i];
        if (String(row[0]).toUpperCase() === session && String(row[1]).toUpperCase() === checkpoint) {
          if (String(row[2]).toLowerCase() === team) {
            teamIndices.push(i);
            if (String(row[3]).trim() === playerId) {
              matchingIndices.push(i);
            }
          }
        }
      }

      if (matchingIndices.length === 0) {
        throw new Error('Pemain ' + playerId + ' tidak ditemukan pada antrean ' + session + ' - ' + checkpoint + '.');
      }
      if (matchingIndices.length > 1) {
        throw new Error('Duplikasi record terdeteksi untuk pemain ' + playerId + ' di ' + session + ' - ' + checkpoint + '.');
      }

      const playerRowIdx = matchingIndices[0];
      const playerRow = rValues[playerRowIdx];
      const currentStatus = String(playerRow[6] || '').toUpperCase();

      // 5. Guard status final & cooldown 2 reader aktif
      if (currentStatus === 'PASS' || currentStatus === 'FAIL') {
        throw new Error('Pemain ' + playerName + ' sudah tercatat ' + currentStatus + ' di ' + checkpoint + '.');
      }
      if (currentStatus !== 'ACTIVE') {
        throw new Error('Bukan giliran pemain ' + playerName + ' (status saat ini: ' + currentStatus + ').');
      }

      const nowMs = Date.now();
      const updatedAtMs = playerRow[13] ? new Date(playerRow[13]).getTime() : 0;
      if (updatedAtMs && (nowMs - updatedAtMs) < this.COOLDOWN_MS && playerRow[12]) {
        throw new Error('Tap ganda terdeteksi dari reader lain. Tunggu beberapa detik.');
      }

      // 6. Hitung durasi, kumulatif, dan deadline pemain berikutnya
      teamIndices.sort(function (a, b) {
        return Number(rValues[a][5]) - Number(rValues[b][5]);
      });

      const posInTeam = teamIndices.indexOf(playerRowIdx);
      const prevFinishMs = posInTeam === 0
        ? globalStartMs
        : new Date(rValues[teamIndices[posInTeam - 1]][8]).getTime();

      const safePrevMs = (!prevFinishMs || isNaN(prevFinishMs)) ? globalStartMs : prevFinishMs;
      const durationSec = Math.max(0, Math.round((nowMs - safePrevMs) / 1000));
      const cumulativeSec = Math.max(0, Math.round((nowMs - globalStartMs) / 1000));
      const nowIso = new Date(nowMs).toISOString();

      playerRow[6] = 'PASS';
      playerRow[8] = nowIso;
      playerRow[9] = String(durationSec);
      playerRow[10] = String(cumulativeSec);
      playerRow[11] = String(this.PASS_POINTS);
      playerRow[12] = readerId;
      playerRow[13] = nowIso;

      // Aktifkan pemain berikutnya di tim yang sama
      let nextPlayer = null;
      if (posInTeam + 1 < teamIndices.length) {
        const nextRow = rValues[teamIndices[posInTeam + 1]];
        nextRow[6] = 'ACTIVE';
        nextRow[7] = new Date(nowMs + this.TIMEOUT_MS).toISOString();
        nextRow[13] = nowIso;
        nextPlayer = {
          playerId: nextRow[3],
          playerName: nextRow[4],
          queueOrder: Number(nextRow[5]),
          deadlineAt: nextRow[7]
        };
      }

      resultSheet.getRange(2, 1, rValues.length, headers.length).setValues(rValues);

      // 7. Evaluasi apakah seluruh pemain di sesi & checkpoint sudah selesai
      const winnerEval = this._evaluateCheckpointCompletion(session, checkpoint, rValues);

      return {
        session: session,
        checkpoint: checkpoint,
        team: team,
        playerId: playerId,
        playerName: playerName,
        rfidId: rfidId,
        readerId: readerId,
        status: 'PASS',
        pointsAwarded: this.PASS_POINTS,
        finishTime: nowIso,
        durationSec: durationSec,
        cumulativeSec: cumulativeSec,
        nextPlayer: nextPlayer,
        checkpointFinished: winnerEval.finished,
        winnerTeam: winnerEval.winnerTeam,
        winnerBonusPoints: winnerEval.finished ? this.WIN_CP_POINTS : 0
      };
    } finally {
      lock.releaseLock();
    }
  },

  _evaluateCheckpointCompletion: function (session, checkpoint, rValues) {
    const cpRows = rValues.filter(function (row) {
      return String(row[0]).toUpperCase() === session && String(row[1]).toUpperCase() === checkpoint;
    });

    if (cpRows.length === 0) {
      return { finished: false, winnerTeam: '' };
    }

    const allDone = cpRows.every(function (row) {
      const st = String(row[6] || '').toUpperCase();
      return st === 'PASS' || st === 'FAIL';
    });

    if (!allDone) {
      return { finished: false, winnerTeam: '' };
    }

    const statsByTeam = {};
    this.VALID_TEAMS.forEach(function (t) {
      statsByTeam[t] = { team: t, passCount: 0, totalTimeSec: 0 };
    });

    for (let i = 0; i < cpRows.length; i++) {
      const row = cpRows[i];
      const team = String(row[2] || '').toLowerCase();
      if (!statsByTeam[team]) continue;

      const st = String(row[6] || '').toUpperCase();
      const cumSec = Number(row[10] || 0);
      if (st === 'PASS') statsByTeam[team].passCount += 1;
      if (cumSec > statsByTeam[team].totalTimeSec) {
        statsByTeam[team].totalTimeSec = cumSec;
      }
    }

    const ranked = Object.keys(statsByTeam)
      .map(function (t) { return statsByTeam[t]; })
      .sort(function (a, b) {
        if (b.passCount !== a.passCount) return b.passCount - a.passCount;
        return a.totalTimeSec - b.totalTimeSec;
      });

    const winnerTeam = ranked[0] ? ranked[0].team : '';

    const sessionMeta = CompetitionService._findSessionRow(session, checkpoint);
    if (sessionMeta && sessionMeta.status !== 'FINISHED') {
      const sessionSheet = CompetitionService.getSessionSheet();
      sessionSheet.getRange(sessionMeta.rowIndex, 3, 1, 4).setValues([
        ['FINISHED', sessionMeta.globalStartTime, new Date().toISOString(), winnerTeam]
      ]);
      if (winnerTeam) {
        StatisticsService.recordCheckpointWinnerBonus(session, checkpoint, winnerTeam);
      }
    }

    return { finished: true, winnerTeam: winnerTeam };
  }
};
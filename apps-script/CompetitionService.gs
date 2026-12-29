const CompetitionService = {
  SESSION_SHEET_NAME: APP_CONFIG.SHEETS.COMPETITION_SESSIONS || 'CompetitionSessions',
  RESULT_SHEET_NAME: APP_CONFIG.SHEETS.COMPETITION_RESULTS || 'CompetitionResults',

  SESSION_HEADERS: APP_CONFIG.HEADERS.COMPETITION_SESSIONS || [
    'session', 'checkpoint', 'status', 'global_start_time', 'finished_at', 'winner_team'
  ],
  RESULT_HEADERS: APP_CONFIG.HEADERS.COMPETITION_RESULTS || [
    'session', 'checkpoint', 'team', 'player_id', 'player_name', 'queue_order',
    'status', 'deadline_at', 'finish_time', 'duration_sec', 'cumulative_sec',
    'points', 'reader_id', 'updated_at'
  ],

  VALID_TEAMS: APP_CONFIG.VALID_TEAMS || ['tiger', 'cobra', 'crocodile', 'leopard'],
  VALID_SESSIONS: APP_CONFIG.VALID_SESSIONS || ['S1', 'S2'],
  VALID_CHECKPOINTS: APP_CONFIG.VALID_CHECKPOINTS || ['CP1', 'CP2', 'CP3'],
  TIMEOUT_MS: (APP_CONFIG.TIMEOUT_MINUTES || 15) * 60 * 1000,
  FAIL_POINTS: (APP_CONFIG.POINTS && APP_CONFIG.POINTS.FAIL) !== undefined ? APP_CONFIG.POINTS.FAIL : -50,
  LOCK_TIMEOUT_MS: APP_CONFIG.LOCK_TIMEOUT_MS || 10000,

  getSessionSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.SESSION_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(this.SESSION_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.SESSION_HEADERS.length).setValues([this.SESSION_HEADERS]);
      sheet.setFrozenRows(1);
    }
    return sheet;
  },

  getResultSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.RESULT_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(this.RESULT_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.RESULT_HEADERS.length).setValues([this.RESULT_HEADERS]);
      sheet.setFrozenRows(1);
    }
    return sheet;
  },

  /**
   * Memulai sesi & checkpoint: mencatat globalStartTime dan membangun antrean P1..Pn dari TeamLineup
   */
  startCompetition: function (payload) {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const data = payload || {};
      const session = String(data.session || '').trim().toUpperCase();
      const checkpoint = String(data.checkpoint || '').trim().toUpperCase();

      if (!this.VALID_SESSIONS.includes(session)) {
        throw new Error('Session tidak valid: "' + session + '".');
      }
      if (!this.VALID_CHECKPOINTS.includes(checkpoint)) {
        throw new Error('Checkpoint tidak valid: "' + checkpoint + '".');
      }

      const existingSession = this._findSessionRow(session, checkpoint);
      if (existingSession && (existingSession.status === 'RUNNING' || existingSession.status === 'FINISHED')) {
        throw new Error('Kompetisi ' + session + ' - ' + checkpoint + ' sudah berstatus ' + existingSession.status + '.');
      }

      // Ambil mapping nama pemain dari Wristband (hanya yang playerId & playerName terisi)
      const nameMap = {};
      WristbandService.getAll().forEach(function (w) {
        const pid = String(w.playerId || '').trim();
        const pname = String(w.playerName || '').trim();
        if (pid && pname) nameMap[pid] = pname;
      });

      // Ambil antrean dari TeamLineup untuk sesi ini
      const lineupSheet = TeamService.getLineupSheet();
      const lineupLastRow = lineupSheet.getLastRow();
      if (lineupLastRow < 2) {
        throw new Error('Belum ada data di TeamLineup. Kunci minimal satu tim terlebih dahulu.');
      }

      const lineupValues = lineupSheet.getRange(2, 1, lineupLastRow - 1, 6).getDisplayValues();
      const queuesByTeam = {};
      this.VALID_TEAMS.forEach(function (t) { queuesByTeam[t] = []; });

      for (let i = 0; i < lineupValues.length; i++) {
        const row = lineupValues[i];
        const pid = String(row[0] || '').trim();
        const team = String(row[1] || '').trim().toLowerCase();
        const rowSession = String(row[2] || '').trim().toUpperCase();
        const queueOrder = Number(row[3]);

        if (!pid || rowSession !== session || !queuesByTeam[team]) continue;
        queuesByTeam[team].push({
          playerId: pid,
          playerName: nameMap[pid] || '',
          team: team,
          queueOrder: queueOrder
        });
      }

      const now = new Date();
      const nowIso = now.toISOString();
      const firstDeadlineIso = new Date(now.getTime() + this.TIMEOUT_MS).toISOString();

      const newRows = [];
      let totalQueued = 0;

      for (let t = 0; t < this.VALID_TEAMS.length; t++) {
        const team = this.VALID_TEAMS[t];
        const list = queuesByTeam[team].sort(function (a, b) {
          return a.queueOrder - b.queueOrder;
        });

        for (let i = 0; i < list.length; i++) {
          const item = list[i];
          const isFirst = (i === 0);
          newRows.push([
            session,
            checkpoint,
            team,
            item.playerId,
            item.playerName,
            item.queueOrder,
            isFirst ? 'ACTIVE' : 'WAITING',
            isFirst ? firstDeadlineIso : '',
            '', // finish_time
            '', // duration_sec
            '', // cumulative_sec
            0,  // points
            '', // reader_id
            nowIso
          ]);
          totalQueued++;
        }
      }

      if (totalQueued === 0) {
        throw new Error('Tidak ada pemain yang terdaftar pada sesi ' + session + ' di TeamLineup.');
      }

      // Simpan sesi ke CompetitionSessions
      const sessionSheet = this.getSessionSheet();
      if (existingSession) {
        sessionSheet.getRange(existingSession.rowIndex, 3, 1, 4).setValues([['RUNNING', nowIso, '', '']]);
      } else {
        sessionSheet.appendRow([session, checkpoint, 'RUNNING', nowIso, '', '']);
      }

      // Append antrean ke CompetitionResults
      const resultSheet = this.getResultSheet();
      const startRow = resultSheet.getLastRow() + 1;
      resultSheet.getRange(startRow, 1, newRows.length, this.RESULT_HEADERS.length).setValues(newRows);

      return {
        session: session,
        checkpoint: checkpoint,
        status: 'RUNNING',
        globalStartTime: nowIso,
        totalPlayers: totalQueued
      };
    } finally {
      lock.releaseLock();
    }
  },

  /**
   * Memproses timeout 15 menit secara idempoten (aman dipanggil dari API maupun Time-driven Trigger 1 menit)
   */
  checkTimeouts: function () {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      return { processed: 0, skipped: true };
    }

    try {
      const sessionSheet = this.getSessionSheet();
      const sLastRow = sessionSheet.getLastRow();
      if (sLastRow < 2) return { processed: 0 };

      const sValues = sessionSheet.getRange(2, 1, sLastRow - 1, 6).getDisplayValues();
      const runningMap = {};
      for (let i = 0; i < sValues.length; i++) {
        const key = sValues[i][0] + '|' + sValues[i][1];
        if (String(sValues[i][2]).toUpperCase() === 'RUNNING' && sValues[i][3]) {
          runningMap[key] = new Date(sValues[i][3]).getTime();
        }
      }

      const resultSheet = this.getResultSheet();
      const rLastRow = resultSheet.getLastRow();
      if (rLastRow < 2) return { processed: 0 };

      const rValues = resultSheet.getRange(2, 1, rLastRow - 1, this.RESULT_HEADERS.length).getDisplayValues();
      const nowMs = Date.now();
      const nowIso = new Date(nowMs).toISOString();
      let processed = 0;
      let dirty = false;

      // Kelompokkan index baris per (session|checkpoint|team)
      const groups = {};
      for (let i = 0; i < rValues.length; i++) {
        const row = rValues[i];
        const skey = row[0] + '|' + row[1];
        if (runningMap[skey] === undefined) continue;

        const gkey = skey + '|' + row[2];
        if (!groups[gkey]) groups[gkey] = [];
        groups[gkey].push(i);
      }

      Object.keys(groups).forEach(function (gkey) {
        const parts = gkey.split('|');
        const globalStartMs = runningMap[parts[0] + '|' + parts[1]];
        const indices = groups[gkey].sort(function (a, b) {
          return Number(rValues[a][5]) - Number(rValues[b][5]);
        });

        for (let idx = 0; idx < indices.length; idx++) {
          const rIdx = indices[idx];
          const row = rValues[rIdx];
          if (String(row[6]).toUpperCase() !== 'ACTIVE') continue;

          const deadlineStr = String(row[7] || '');
          if (!deadlineStr) break;
          const deadlineMs = new Date(deadlineStr).getTime();

          if (nowMs >= deadlineMs) {
            // Waktu finish tetap menggunakan deadlineMs (bukan waktu eksekusi script)
            const prevFinishMs = idx === 0
              ? globalStartMs
              : new Date(rValues[indices[idx - 1]][8]).getTime();

            const durationSec = Math.round((deadlineMs - prevFinishMs) / 1000);
            const cumulativeSec = Math.round((deadlineMs - globalStartMs) / 1000);

            row[6] = 'FAIL';
            row[8] = new Date(deadlineMs).toISOString();
            row[9] = String(durationSec);
            row[10] = String(cumulativeSec);
            row[11] = String(this.FAIL_POINTS);
            row[12] = 'TIMEOUT';
            row[13] = nowIso;

            processed++;
            dirty = true;

            // Aktifkan pemain berikutnya dengan deadline = finish pemain sebelumnya + 15 menit
            if (idx + 1 < indices.length) {
              const nextRow = rValues[indices[idx + 1]];
              nextRow[6] = 'ACTIVE';
              nextRow[7] = new Date(deadlineMs + this.TIMEOUT_MS).toISOString();
              nextRow[13] = nowIso;
              continue; // lanjut cek jika pemain berikutnya juga sudah lewat deadline
            }
          }
          break;
        }
      }, this);

      if (dirty) {
        resultSheet.getRange(2, 1, rValues.length, this.RESULT_HEADERS.length).setValues(rValues);
      }

      return { processed: processed, checkedAt: nowIso };
    } finally {
      lock.releaseLock();
    }
  },

  /**
   * Mengambil status kompetisi terkini untuk dashboard / monitoring
   */
  getStatus: function (payload) {
    this.checkTimeouts();

    const data = payload || {};
    const session = String(data.session || '').trim().toUpperCase();
    const checkpoint = String(data.checkpoint || '').trim().toUpperCase();

    const sMeta = (session && checkpoint) ? this._findSessionRow(session, checkpoint) : null;
    const resultSheet = this.getResultSheet();
    const rLastRow = resultSheet.getLastRow();
    const items = [];

    if (rLastRow >= 2) {
      const rValues = resultSheet.getRange(2, 1, rLastRow - 1, this.RESULT_HEADERS.length).getDisplayValues();
      for (let i = 0; i < rValues.length; i++) {
        const r = rValues[i];
        if (session && r[0] !== session) continue;
        if (checkpoint && r[1] !== checkpoint) continue;

        items.push({
          session: r[0],
          checkpoint: r[1],
          team: r[2],
          playerId: r[3],
          playerName: r[4],
          queueOrder: Number(r[5]),
          status: r[6],
          deadlineAt: r[7],
          finishTime: r[8],
          durationSec: r[9] === '' ? null : Number(r[9]),
          cumulativeSec: r[10] === '' ? null : Number(r[10]),
          points: Number(r[11] || 0),
          readerId: r[12]
        });
      }
    }

    return {
      session: session || null,
      checkpoint: checkpoint || null,
      status: sMeta ? sMeta.status : 'NOT_STARTED',
      globalStartTime: sMeta ? sMeta.globalStartTime : '',
      winnerTeam: sMeta ? sMeta.winnerTeam : '',
      results: items
    };
  },

  _findSessionRow: function (session, checkpoint) {
    const sheet = this.getSessionSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;

    const values = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]).toUpperCase() === session && String(values[i][1]).toUpperCase() === checkpoint) {
        return {
          rowIndex: i + 2,
          session: values[i][0],
          checkpoint: values[i][1],
          status: String(values[i][2]).toUpperCase(),
          globalStartTime: values[i][3],
          finishedAt: values[i][4],
          winnerTeam: values[i][5]
        };
      }
    }
    return null;
  }
};

/** Pasang ini di Triggers Apps Script (Time-driven -> Minutes timer -> Every minute) */
function runCompetitionTimeoutCheck() {
  return CompetitionService.checkTimeouts();
}
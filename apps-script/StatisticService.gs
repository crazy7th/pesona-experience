const StatisticsService = {
  SUMMARY_SHEET_NAME: (APP_CONFIG.SHEETS && APP_CONFIG.SHEETS.TEAM_SCORE_SUMMARY) || 'TeamScoreSummary',
  LOG_SHEET_NAME: (APP_CONFIG.SHEETS && APP_CONFIG.SHEETS.TEAM_POINTS_LOG) || 'TeamPointsLog',

  SUMMARY_HEADERS: (APP_CONFIG.HEADERS && APP_CONFIG.HEADERS.TEAM_SCORE_SUMMARY) || [
    'team', 'pass_count', 'fail_count', 'base_points', 'win_cp_count',
    'bonus_points', 'total_points', 'total_time_sec', 'rank', 'updated_at'
  ],
  LOG_HEADERS: (APP_CONFIG.HEADERS && APP_CONFIG.HEADERS.TEAM_POINTS_LOG) || [
    'timestamp', 'session', 'checkpoint', 'team', 'source', 'points', 'ref_id', 'note'
  ],

  VALID_TEAMS: APP_CONFIG.VALID_TEAMS || ['tiger', 'cobra', 'crocodile', 'leopard'],
  WIN_CP_POINTS: (APP_CONFIG.POINTS && APP_CONFIG.POINTS.WIN_CP) !== undefined ? APP_CONFIG.POINTS.WIN_CP : 70,
  LOCK_TIMEOUT_MS: APP_CONFIG.LOCK_TIMEOUT_MS || 10000,

  getSummarySheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.SUMMARY_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(this.SUMMARY_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.SUMMARY_HEADERS.length).setValues([this.SUMMARY_HEADERS]);
      sheet.setFrozenRows(1);
    }
    return sheet;
  },

  getLogSheet: function () {
    const ss = SpreadsheetService.getSpreadsheet();
    let sheet = ss.getSheetByName(this.LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(this.LOG_SHEET_NAME);
      sheet.getRange(1, 1, 1, this.LOG_HEADERS.length).setValues([this.LOG_HEADERS]);
      sheet.setFrozenRows(1);
    }
    return sheet;
  },

  /**
   * Mencatat bonus +70 poin pemenang checkpoint secara idempoten (1x per session|checkpoint)
   */
  recordCheckpointWinnerBonus: function (session, checkpoint, winnerTeam) {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const sess = String(session || '').trim().toUpperCase();
      const cp = String(checkpoint || '').trim().toUpperCase();
      const team = String(winnerTeam || '').trim().toLowerCase();

      if (!sess || !cp || !this.VALID_TEAMS.includes(team)) {
        throw new Error('Parameter bonus checkpoint tidak valid.');
      }

      const refId = 'WIN_CP:' + sess + ':' + cp;
      const logSheet = this.getLogSheet();
      const lastRow = logSheet.getLastRow();

      if (lastRow >= 2) {
        const refs = logSheet.getRange(2, 7, lastRow - 1, 1).getDisplayValues();
        for (let i = 0; i < refs.length; i++) {
          if (String(refs[i][0]).trim() === refId) {
            return { recorded: false, refId: refId, team: team, points: this.WIN_CP_POINTS };
          }
        }
      }

      const nowIso = new Date().toISOString();
      logSheet.appendRow([
        nowIso,
        sess,
        cp,
        team,
        'WIN_CP_BONUS',
        this.WIN_CP_POINTS,
        refId,
        'Bonus pemenang ' + sess + ' - ' + cp
      ]);

      return this.recalculate();
    } finally {
      lock.releaseLock();
    }
  },

  /**
   * Menghitung ulang seluruh statistik tim dari CompetitionResults, CompetitionSessions, dan TeamPointsLog
   */
  recalculate: function () {
    const lock = LockService.getScriptLock();
    lock.waitLock(this.LOCK_TIMEOUT_MS);

    try {
      const statsMap = {};
      this.VALID_TEAMS.forEach(function (team) {
        statsMap[team] = {
          team: team,
          passCount: 0,
          failCount: 0,
          basePoints: 0,
          winCpCount: 0,
          bonusPoints: 0,
          totalPoints: 0,
          totalTimeSec: 0,
          rank: 0
        };
      });

      // 1. Agregasi hasil pemain dari CompetitionResults
      const resultSheet = CompetitionService.getResultSheet();
      const rLastRow = resultSheet.getLastRow();
      if (rLastRow >= 2) {
        const rValues = resultSheet
          .getRange(2, 1, rLastRow - 1, CompetitionService.RESULT_HEADERS.length)
          .getDisplayValues();

        for (let i = 0; i < rValues.length; i++) {
          const row = rValues[i];
          const team = String(row[2] || '').trim().toLowerCase();
          if (!statsMap[team]) continue;

          const status = String(row[6] || '').trim().toUpperCase();
          const pts = Number(row[11] || 0);
          const durSec = row[9] === '' ? 0 : Math.max(0, Number(row[9] || 0));

          if (status === 'PASS') statsMap[team].passCount += 1;
          if (status === 'FAIL') statsMap[team].failCount += 1;
          statsMap[team].basePoints += isNaN(pts) ? 0 : pts;
          statsMap[team].totalTimeSec += isNaN(durSec) ? 0 : durSec;
        }
      }

      // 2. Agregasi bonus pemenang checkpoint dari CompetitionSessions (dan pastikan log-nya ada)
      const sessionSheet = CompetitionService.getSessionSheet();
      const sLastRow = sessionSheet.getLastRow();
      const logSheet = this.getLogSheet();
      const existingRefs = new Set();

      const lLastRow = logSheet.getLastRow();
      if (lLastRow >= 2) {
        const refVals = logSheet.getRange(2, 7, lLastRow - 1, 1).getDisplayValues();
        for (let i = 0; i < refVals.length; i++) {
          const ref = String(refVals[i][0] || '').trim();
          if (ref) existingRefs.add(ref);
        }
      }

      const nowIso = new Date().toISOString();
      if (sLastRow >= 2) {
        const sValues = sessionSheet.getRange(2, 1, sLastRow - 1, 6).getDisplayValues();
        for (let i = 0; i < sValues.length; i++) {
          const row = sValues[i];
          const sess = String(row[0] || '').trim().toUpperCase();
          const cp = String(row[1] || '').trim().toUpperCase();
          const status = String(row[2] || '').trim().toUpperCase();
          const winnerTeam = String(row[5] || '').trim().toLowerCase();

          if (status !== 'FINISHED' || !statsMap[winnerTeam]) continue;

          const refId = 'WIN_CP:' + sess + ':' + cp;
          if (!existingRefs.has(refId)) {
            logSheet.appendRow([
              nowIso,
              sess,
              cp,
              winnerTeam,
              'WIN_CP_BONUS',
              this.WIN_CP_POINTS,
              refId,
              'Bonus pemenang ' + sess + ' - ' + cp
            ]);
            existingRefs.add(refId);
          }

          statsMap[winnerTeam].winCpCount += 1;
          statsMap[winnerTeam].bonusPoints += this.WIN_CP_POINTS;
        }
      }

      // 3. Hitung total & ranking
      const ranked = Object.keys(statsMap)
        .map(function (team) {
          const item = statsMap[team];
          item.totalPoints = item.basePoints + item.bonusPoints;
          return item;
        })
        .sort(function (a, b) {
          if (b.totalPoints !== a.totalPoints) return b.totalPoints - a.totalPoints;
          if (b.passCount !== a.passCount) return b.passCount - a.passCount;
          return a.totalTimeSec - b.totalTimeSec;
        });

      ranked.forEach(function (item, idx) {
        item.rank = idx + 1;
      });

      // 4. Tulis ulang TeamScoreSummary
      const summarySheet = this.getSummarySheet();
      const sumLastRow = summarySheet.getLastRow();
      if (sumLastRow > 1) {
        summarySheet.getRange(2, 1, sumLastRow - 1, this.SUMMARY_HEADERS.length).clearContent();
      }

      const outRows = ranked.map(function (item) {
        return [
          item.team,
          item.passCount,
          item.failCount,
          item.basePoints,
          item.winCpCount,
          item.bonusPoints,
          item.totalPoints,
          item.totalTimeSec,
          item.rank,
          nowIso
        ];
      });

      if (outRows.length > 0) {
        summarySheet.getRange(2, 1, outRows.length, this.SUMMARY_HEADERS.length).setValues(outRows);
      }

      return {
        updatedAt: nowIso,
        leaderboard: ranked
      };
    } finally {
      lock.releaseLock();
    }
  },

  getLeaderboard: function () {
    const res = this.recalculate();
    return res;
  },

  getTeamStats: function (team) {
    const normalizedTeam = String(team || '').trim().toLowerCase();
    if (!this.VALID_TEAMS.includes(normalizedTeam)) {
      throw new Error('Team tidak valid: "' + normalizedTeam + '".');
    }

    const res = this.recalculate();
    const found = res.leaderboard.find(function (item) {
      return item.team === normalizedTeam;
    });

    return {
      updatedAt: res.updatedAt,
      stats: found || null
    };
  }
};
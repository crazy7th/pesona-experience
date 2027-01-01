/*
- NITI Warrior v2 - Google Apps Script Backend (Dynamic Roster Edition)
- Supports:
- - 4 teams: macan, buaya, ular, harimau
- - 2 squads per team: A, B (+ CADANGAN swap)
- - 3 zones: Z1_POWER, Z2_RESPECT, Z3_TRUST
- - Dynamic ZoneLogs slots driven by Config.PLAYERS_PER_SQUAD
- - Slot label format: [TEAM] [SQUAD]-[1..N] (e.g., MACAN A-1 .. MACAN A-15)
- - Auto-lookup rfid_uid from Participants on seed & roster sync
- - Direct RFID tap matching per (run_id, zone, rfid_uid) with EXCLUDED guard
- - Non-destructive setActiveRosterSize(n) using EXCLUDED status
- - Separate destructive rebuildZoneLogsFromConfig() with safety guard
- - Cumulative zone timeout gates (15 / 30 / 45 min) & auto-stop at 45 min / full active slots
- - Global-time bonus cutoffs (<5m Z1, <10m Z2, <15m Z3)
- - Recalculable TeamPenalties (-100 per zone per squad once, termasuk PENDING saat STOPPED/FINISHED)
- - AVG & fastestTeam dihitung hanya dari Z3_TRUST pada slot aktif (!= EXCLUDED)
- - Roulette turn order 1-4 (auto-assign 4th team)
- - Force-finish RFID resolution: explicit rfid_uid / slotKey, reuse across zones/Participants, or FRC-... fallback
 */

const TEAMS = ['macan', 'buaya', 'ular', 'harimau'];
const SQUADS = ['A', 'B'];
const ZONES = ['Z1_POWER', 'Z2_RESPECT', 'Z3_TRUST'];
const SLOTS_PER_SQUAD = 15; // fallback jika PLAYERS_PER_SQUAD belum ada di Config

const DEFAULT_CONFIG = {
    PLAYERS_PER_SQUAD: 10,
    POINTS_ZONE_CLEAR: 50,
    POINTS_ZONE_BONUS: 20,
    BONUS_CUTOFF_Z1_MIN: 5,
    BONUS_CUTOFF_Z2_MIN: 10,
    BONUS_CUTOFF_Z3_MIN: 15,
    TIMEOUT_ZONE_MIN: 15,
    TIMEOUT_GLOBAL_MIN: 45,
    PENALTY_ZONE_TIMEOUT: -100,
    POINTS_TEAM_AVG_WINNER: 70
};

const CONFIG_META_ = {
    PLAYERS_PER_SQUAD: { min: 1, max: 50, desc: 'Active players per squad (A and B)' },
    POINTS_ZONE_CLEAR: { min: 0, max: 1000, desc: 'Base points for clearing a zone before timeout' },
    POINTS_ZONE_BONUS: { min: 0, max: 1000, desc: 'Extra points for beating zone time cutoff' },
    BONUS_CUTOFF_Z1_MIN: { min: 1, max: 120, desc: 'Zona Power cutoff (minutes)' },
    BONUS_CUTOFF_Z2_MIN: { min: 1, max: 120, desc: 'Zona Respect cutoff (minutes)' },
    BONUS_CUTOFF_Z3_MIN: { min: 1, max: 120, desc: 'Zona Trust cutoff (minutes)' },
    TIMEOUT_ZONE_MIN: { min: 1, max: 180, desc: 'Per-zone timeout (minutes)' },
    TIMEOUT_GLOBAL_MIN: { min: 1, max: 300, desc: 'Global run max duration (minutes)' },
    PENALTY_ZONE_TIMEOUT: { min: -5000, max: 0, desc: 'Penalty per zone per squad if any player times out' },
    POINTS_TEAM_AVG_WINNER: { min: 0, max: 1000, desc: 'Bonus for fastest 20-player average time' }
};

const TEAM_ALIASES = {
    macan: 'macan', tiger: 'macan', merah: 'macan',
    harimau: 'harimau', leopard: 'harimau', kuning: 'harimau',
    ular: 'ular', cobra: 'ular', biru: 'ular',
    buaya: 'buaya', crocodile: 'buaya', hijau: 'buaya'
};

const ZONE_ALIASES = {
    Z1_POWER: 'Z1_POWER', CP1: 'Z1_POWER', POWER: 'Z1_POWER',
    Z2_RESPECT: 'Z2_RESPECT', CP2: 'Z2_RESPECT', RESPECT: 'Z2_RESPECT',
    Z3_TRUST: 'Z3_TRUST', CP3: 'Z3_TRUST', TRUST: 'Z3_TRUST'
};

function setupSheetV2() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    ensureSheet_(ss, 'Config', ['key', 'value', 'description']);
    ensureSheet_(ss, 'Participants', [
        'rfid_uid', 'player_no', 'name', 'team', 'squad', 'status', 'replaced_by', 'updated_at'
    ]);
    ensureSheet_(ss, 'DrawOrder', ['turn_order', 'team', 'drawn_at']);
    ensureSheet_(ss, 'GameRuns', [
        'run_id', 'team', 'squad', 'status', 'start_time', 'end_time', 'force_stop', 'updated_at'
    ]);
    ensureSheet_(ss, 'ZoneLogs', [
        'slot_key', 'run_id', 'team', 'squad', 'zone', 'slot_label', 'rfid_uid',
        'tap_time', 'elapsed_sec', 'status', 'base_pts', 'bonus_pts', 'source', 'updated_at'
    ]);
    ensureSheet_(ss, 'TeamPenalties', [
        'unique_key', 'run_id', 'team', 'squad', 'zone', 'penalty_pts', 'reason', 'created_at'
    ]);
    ensureSheet_(ss, 'Summary', [
        'team', 'squad_a_pts', 'squad_b_pts', 'penalty_pts', 'avg_time_sec', 'avg_winner_bonus', 'final_total', 'updated_at'
    ]);

    formatUidColumnsAsText_(ss);
    seedConfig_(ss);
    seedGameRuns_(ss);
    seedZoneLogsDynamic_(ss, getPlayersPerSquad_(getConfig_()));
    seedSummary_(ss);
    recalculateAll();
}

function formatUidColumnsAsText_(ss) {
    const partSh = ss.getSheetByName('Participants');
    if (partSh) {
        partSh.getRange(2, 1, Math.max(1, partSh.getMaxRows() - 1), 1).setNumberFormat('@');
        partSh.getRange(2, 7, Math.max(1, partSh.getMaxRows() - 1), 1).setNumberFormat('@');
    }
    const logSh = ss.getSheetByName('ZoneLogs');
    if (logSh) {
        logSh.getRange(2, 7, Math.max(1, logSh.getMaxRows() - 1), 1).setNumberFormat('@');
    }
}

function ensureSheet_(ss, name, headers) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
        sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    return sh;
}

function seedConfig_(ss) {
    const sh = ss.getSheetByName('Config');
    const existing = new Set(
        sh.getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()).filter(Boolean)
    );
    const desc = {
        PLAYERS_PER_SQUAD: 'Active players per squad (A and B)',
        POINTS_ZONE_CLEAR: 'Base points for clearing a zone before timeout',
        POINTS_ZONE_BONUS: 'Extra points for beating zone time cutoff',
        BONUS_CUTOFF_Z1_MIN: 'Zona Power cutoff (minutes)',
        BONUS_CUTOFF_Z2_MIN: 'Zona Respect cutoff (minutes)',
        BONUS_CUTOFF_Z3_MIN: 'Zona Trust cutoff (minutes)',
        TIMEOUT_ZONE_MIN: 'Per-zone timeout (minutes)',
        TIMEOUT_GLOBAL_MIN: 'Global run max duration (minutes)',
        PENALTY_ZONE_TIMEOUT: 'Penalty per zone per squad if any player times out',
        POINTS_TEAM_AVG_WINNER: 'Bonus for fastest team average time'
    };
    const rows = [];
    Object.keys(DEFAULT_CONFIG).forEach(k => {
        if (!existing.has(k)) rows.push([k, DEFAULT_CONFIG[k], desc[k] || '']);
    });
    if (rows.length) {
        sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
    }
}

function upsertConfigKey_(ss, key, value, description) {
    const sh = ensureSheet_(ss, 'Config', ['key', 'value', 'description']);
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === key) {
            sh.getRange(i + 1, 2, 1, 1).setValue(Number(value));
            return;
        }
    }
    sh.appendRow([key, Number(value), description || '']);
}

function getPlayersPerSquad_(cfg) {
    const c = cfg || getConfig_();
    const n = Number(c.PLAYERS_PER_SQUAD);
    return Number.isFinite(n) && n >= 1 ? Math.floor(n) : SLOTS_PER_SQUAD;
}

function seedGameRuns_(ss) {
    const sh = ss.getSheetByName('GameRuns');
    const existing = new Set(sh.getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()));
    const now = new Date().toISOString();
    const rows = [];
    TEAMS.forEach(team => {
        SQUADS.forEach(squad => {
            const runId = `${team.toUpperCase()}-${squad}`;
            if (!existing.has(runId)) {
                rows.push([runId, team, squad, 'IDLE', '', '', false, now]);
            }
        });
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
}

function formatSlotLabel_(team, squad, slotNum) {
    return `${String(team || '').toUpperCase()} ${String(squad || '').toUpperCase()}-${Number(slotNum)}`;
}

function buildParticipantLookupBySquadSlot_(ss) {
    const map = {};
    const sh = ss.getSheetByName('Participants');
    if (!sh || sh.getLastRow() < 2) return map;

    const rows = sh.getDataRange().getValues().slice(1);
    rows.forEach(r => {
        const uid = normalizeUid_(r[0]);
        const playerNoRaw = String(r[1] || '').trim().toUpperCase();
        const team = normalizeTeam_(r[3]);
        const status = String(r[5] || 'ACTIVE').trim().toUpperCase();
        if (!uid || !team || status === 'REPLACED') return;

        // Wajib format A-x atau B-x (mendukung spasi/underscore opsional, mis. A-1, B-15)
        const match = playerNoRaw.match(/^(A|B)[\s_-]*0*(\d+)$/);
        if (!match) return;

        const squad = match[1];
        const slotNum = Number(match[2]);
        if (!slotNum) return;

        const key = `${team}|${squad}|${slotNum}`;
        if (!map[key]) map[key] = uid;
    });
    return map;
}

function applyZoneLogsWibFormulas_(sh, startRow, numRows) {
    if (!sh || numRows < 1) return;
    const formulas = [];
    for (let r = startRow; r < startRow + numRows; r++) {
        formulas.push([
            `=IF(H${r}="","",TEXT(DATEVALUE(LEFT(H${r},10))+TIMEVALUE(MID(H${r},12,8))+TIME(7,0,0),"dd/mm HH:mm:ss"))`
        ]);
    }
    sh.getRange(startRow, 16, numRows, 1).setFormulas(formulas);
}
function seedZoneLogsDynamic_(ss, targetPerSquad) {
    const maxSlots = Math.max(1, Number(targetPerSquad) || getPlayersPerSquad_(getConfig_()));
    const sh = ensureSheet_(ss, 'ZoneLogs', [
        'slot_key', 'run_id', 'team', 'squad', 'zone', 'slot_label', 'rfid_uid',
        'tap_time', 'elapsed_sec', 'status', 'base_pts', 'bonus_pts', 'source', 'updated_at'
    ]);
    const existing = new Set(sh.getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()));
    const participantMap = buildParticipantLookupBySquadSlot_(ss);
    const now = new Date().toISOString();
    const rows = [];

    TEAMS.forEach(team => {
        SQUADS.forEach(squad => {
            const runId = `${team.toUpperCase()}-${squad}`;
            ZONES.forEach(zone => {
                for (let slotNum = 1; slotNum <= maxSlots; slotNum++) {
                    const slotKey = `${runId}_${zone}_P${String(slotNum).padStart(2, '0')}`;
                    if (!existing.has(slotKey)) {
                        const uid = participantMap[`${team}|${squad}|${slotNum}`] || '';
                        rows.push([
                            slotKey, runId, team, squad, zone, formatSlotLabel_(team, squad, slotNum),
                            uid, '', '', 'PENDING', 0, 0, uid ? 'ROSTER_LOOKUP' : '', now
                        ]);
                    }
                }
            });
        });
    });

    if (rows.length) {
        const startRow = sh.getLastRow() + 1;
        sh.getRange(startRow, 1, rows.length, 14).setValues(rows);
        sh.getRange(startRow, 7, rows.length, 1).setNumberFormat('@');
        applyZoneLogsWibFormulas_(sh, startRow, rows.length);
    }
    return rows.length;
}

/**
 * NON-DESTRUCTIVE: Jalankan dari dropdown Apps Script untuk mengubah jumlah roster aktif
 * saat game sedang berjalan. Tidak menghapus baris; slot berlebih ditandai EXCLUDED.
 */
function setActiveRosterSize(targetPerSquad) {
    const n = Number(targetPerSquad);
    if (!Number.isInteger(n) || n < 1) {
        throw new Error('targetPerSquad harus bilangan bulat >= 1.');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    upsertConfigKey_(ss, 'PLAYERS_PER_SQUAD', n, 'Active players per squad (A and B)');

    const logSh = ensureSheet_(ss, 'ZoneLogs', [
        'slot_key', 'run_id', 'team', 'squad', 'zone', 'slot_label', 'rfid_uid',
        'tap_time', 'elapsed_sec', 'status', 'base_pts', 'bonus_pts', 'source', 'updated_at'
    ]);
    const participantMap = buildParticipantLookupBySquadSlot_(ss);
    const nowIso = new Date().toISOString();

    let reactivated = 0;
    let excluded = 0;
    let filledUid = 0;

    if (logSh.getLastRow() > 1) {
        const rows = logSh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            const slotKey = String(rows[i][0] || '').trim();
            const team = normalizeTeam_(rows[i][2]);
            const squad = normalizeSquad_(rows[i][3]);
            const zone = normalizeZone_(rows[i][4]);
            const uid = normalizeUid_(rows[i][6]);
            const status = String(rows[i][9] || 'PENDING').trim().toUpperCase();
            const match = slotKey.match(/_P0?(\d+)$/i);
            if (!match || !team || !squad || !zone) continue;

            const slotNum = Number(match[1]);
            const expectedLabel = formatSlotLabel_(team, squad, slotNum);
            if (rows[i][5] !== expectedLabel) {
                logSh.getRange(i + 1, 6, 1, 1).setValue(expectedLabel);
            }

            if (slotNum <= n) {
                if (status === 'EXCLUDED') {
                    const lookupUid = uid || participantMap[`${team}|${squad}|${slotNum}`] || '';
                    logSh.getRange(i + 1, 7, 1, 1).setNumberFormat('@');
                    logSh.getRange(i + 1, 7, 1, 8).setValues([[
                        lookupUid, '', '', 'PENDING', 0, 0, lookupUid ? 'ROSTER_LOOKUP' : '', nowIso
                    ]]);
                    reactivated += 1;
                } else if (!uid && status === 'PENDING') {
                    const lookupUid = participantMap[`${team}|${squad}|${slotNum}`] || '';
                    if (lookupUid) {
                        logSh.getRange(i + 1, 7, 1, 1).setNumberFormat('@');
                        logSh.getRange(i + 1, 7, 1, 1).setValue(lookupUid);
                        filledUid += 1;
                    }
                }
            } else {
                // Jangan sentuh baris yang sudah CLEAR/TIMEOUT agar riwayat audit tetap utuh
                if (status === 'PENDING') {
                    logSh.getRange(i + 1, 10, 1, 5).setValues([['EXCLUDED', 0, 0, 'ROSTER_TRIM', nowIso]]);
                    excluded += 1;
                }
            }
        }
    }

    const seeded = seedZoneLogsDynamic_(ss, n);
    const recalc = recalculateAll();

    return {
        playersPerSquad: n,
        seeded,
        reactivated,
        excluded,
        filledUid,
        recalculatedAt: recalc.updatedAt
    };
}

function setActiveRoster10() { return setActiveRosterSize(10); }
function setActiveRoster15() { return setActiveRosterSize(15); }

/**
 * DESTRUCTIVE (Clean Seed): Hanya untuk rerun total ZoneLogs berdasarkan Config.PLAYERS_PER_SQUAD.
 * Ditolak otomatis jika ada run RUNNING atau baris CLEAR/TIMEOUT (kecuali force = true).
 */
function clearPenaltiesAndSummary_(ss, nowIso) {
    const penSh = ss.getSheetByName('TeamPenalties');
    if (penSh && penSh.getLastRow() > 1) {
        penSh.getRange(2, 1, penSh.getLastRow() - 1, penSh.getLastColumn()).clearContent();
    }

    const sumSh = ss.getSheetByName('Summary');
    if (sumSh && sumSh.getLastRow() > 1) {
        const rows = sumSh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            const team = normalizeTeam_(rows[i][0]) || String(rows[i][0] || '').trim();
            if (!team) continue;
            sumSh.getRange(i + 1, 2, 1, 7).setValues([[0, 0, 0, 0, 0, 0, nowIso]]);
        }
    }
}

function rebuildZoneLogsFromConfig(force, overridePlayersPerSquad, opts) {
    const options = Object.assign({
        stopRunningGames: true,
        resetRunsToIdle: true,
        clearPenaltiesAndSummary: true
    }, opts || {});

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const runSh = ss.getSheetByName('GameRuns');
    const logSh = ensureSheet_(ss, 'ZoneLogs', [
        'slot_key', 'run_id', 'team', 'squad', 'zone', 'slot_label', 'rfid_uid',
        'tap_time', 'elapsed_sec', 'status', 'base_pts', 'bonus_pts', 'source', 'updated_at'
    ]);

    let runningIds = [];
    if (runSh && runSh.getLastRow() > 1) {
        runningIds = runSh.getDataRange().getValues().slice(1)
            .filter(r => String(r[3] || '').trim().toUpperCase() === 'RUNNING')
            .map(r => String(r[0] || '').trim());
    }

    if (!force) {
        if (runningIds.length && !options.stopRunningGames) {
            throw new Error(`Ditolak: ada run sedang RUNNING (${runningIds.join(', ')}).`);
        }
        if (logSh.getLastRow() > 1) {
            const hasScored = logSh.getDataRange().getValues().slice(1).some(r => {
                const st = String(r[9] || 'PENDING').trim().toUpperCase();
                return st === 'CLEAR' || st === 'TIMEOUT';
            });
            if (hasScored) {
                throw new Error('Ditolak: sudah ada data CLEAR/TIMEOUT di ZoneLogs. Centang Force Rebuild untuk reset total.');
            }
        }
    }

    if (overridePlayersPerSquad !== null && overridePlayersPerSquad !== undefined) {
        const n = Number(overridePlayersPerSquad);
        if (!Number.isInteger(n) || n < 1 || n > 50) {
            throw new Error('playersPerSquad harus bilangan bulat 1..50.');
        }
        upsertConfigKey_(ss, 'PLAYERS_PER_SQUAD', n, 'Active players per squad (A and B)');
    }

    const nowIso = new Date().toISOString();
    const stoppedRuns = [];

    if (runSh && runSh.getLastRow() > 1) {
        const runRows = runSh.getDataRange().getValues();
        for (let i = 1; i < runRows.length; i++) {
            const runId = String(runRows[i][0] || '').trim();
            const st = String(runRows[i][3] || '').trim().toUpperCase();
            if (st === 'RUNNING' && options.stopRunningGames) {
                stoppedRuns.push(runId);
            }
            if (options.resetRunsToIdle) {
                runSh.getRange(i + 1, 4, 1, 5).setValues([['IDLE', '', '', false, nowIso]]);
            } else if (st === 'RUNNING' && options.stopRunningGames) {
                runSh.getRange(i + 1, 4, 1, 5).setValues([['STOPPED', runRows[i][4] || nowIso, nowIso, true, nowIso]]);
            }
        }
    }

    if (logSh.getLastRow() > 1) {
        logSh.getRange(2, 1, logSh.getLastRow() - 1, logSh.getLastColumn()).clearContent();
    }

    if (options.clearPenaltiesAndSummary) {
        clearPenaltiesAndSummary_(ss, nowIso);
    }

    const n = getPlayersPerSquad_(getConfig_());
    const created = seedZoneLogsDynamic_(ss, n);
    recalculateAll();

    return {
        rebuilt: true,
        playersPerSquad: n,
        createdRows: created,
        stoppedRuns,
        resetRunsToIdle: Boolean(options.resetRunsToIdle),
        clearedPenaltiesAndSummary: Boolean(options.clearPenaltiesAndSummary)
    };
}

function migrateSlotLabelsToTeamFormat_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('ZoneLogs');
    if (!sh) return;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        const slotKey = String(rows[i][0] || '').trim();
        const team = normalizeTeam_(rows[i][2]) || String(rows[i][2] || '').trim().toLowerCase();
        const squad = normalizeSquad_(rows[i][3]);
        const m = slotKey.match(/_P0?(\d+)$/i);
        if (team && squad && m) {
            sh.getRange(i + 1, 6).setValue(formatSlotLabel_(team, squad, Number(m[1])));
        }
    }
}

function migrateSlotLabels() {
    return migrateSlotLabelsToTeamFormat_();
}

function seedSummary_(ss) {
    const sh = ss.getSheetByName('Summary');
    const existing = new Set(sh.getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()));
    const now = new Date().toISOString();
    const rows = TEAMS.filter(t => !existing.has(t)).map(t => [t, 0, 0, 0, 0, 0, 0, now]);
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
}

function getConfig_() {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
    const cfg = Object.assign({}, DEFAULT_CONFIG);
    if (!sh) return cfg;
    sh.getDataRange().getValues().slice(1).forEach(r => {
        const k = String(r[0] || '').trim();
        if (k && r[1] !== '') cfg[k] = Number(r[1]);
    });
    return cfg;
}

function doGet(e) {
    return handleRequest_((e && e.parameter) || {});
}

function doPost(e) {
    let body = {};
    try {
        body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (_) {
        body = {};
    }
    return handleRequest_(body);
}

function unwrapPayload_(payload) {
    if (payload && payload.payload && typeof payload.payload === 'object') {
        return Object.assign({}, payload.payload, { action: payload.action });
    }
    return payload || {};
}

function normalizeTeam_(raw) {
    const k = String(raw || '').trim().toLowerCase();
    return TEAM_ALIASES[k] || '';
}

function normalizeSquad_(raw) {
    const s = String(raw || '').trim().toUpperCase();
    if (!s) return '';
    if (s === 'S1' || s === '1' || s === 'A') return 'A';
    if (s === 'S2' || s === '2' || s === 'B') return 'B';
    return s;
}

function normalizeZone_(raw) {
    const z = String(raw || '').trim().toUpperCase();
    return ZONE_ALIASES[z] || '';
}

function handleRequest_(rawPayload) {
    const payload = unwrapPayload_(rawPayload);
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
        const action = String(payload.action || '').trim();
        let data;
        switch (action) {
            case 'getSnapshot':
                data = getSnapshot_();
                break;
            case 'getDrawData':
                data = getDrawData_();
                break;
            case 'drawTurnOrder':
                data = drawTurnOrder_(normalizeTeam_(payload.team));
                break;
            case 'saveDrawOrder':
                data = saveDrawOrder_(payload.entries);
                break;
            case 'startRun':
                data = setRunState_(
                    normalizeTeam_(payload.team),
                    normalizeSquad_(payload.squad) || 'A',
                    'RUNNING',
                    false,
                    payload
                );
                break;
            case 'forceStopRun':
            case 'finishRun':
                data = setRunState_(
                    normalizeTeam_(payload.team),
                    normalizeSquad_(payload.squad) || 'A',
                    'STOPPED',
                    true,
                    payload
                );
                break;
            case 'processRfidTap':
            case 'recordZoneTap':
            case 'recordFinish':
                data = recordZoneTap_(payload);
                break;
            case 'manualFinishSlot':
            case 'forceFinishPlayer':
                data = manualFinishSlot_(payload);
                break;
            case 'resetRun':
                data = resetRun_(normalizeTeam_(payload.team), normalizeSquad_(payload.squad) || 'A');
                break;
            case 'swapBackupPlayer':
                data = swapBackupPlayer_(payload);
                break;
            case 'setActiveRosterSize':
                data = setActiveRosterSize(payload.playersPerSquad || payload.size);
                break;
            case 'recalculateAll':
                data = recalculateAll();
                break;
            case 'closePendingRun': {
                const t = normalizeTeam_(payload.team);
                const sq = normalizeSquad_(payload.squad) || 'A';
                const runId = String(payload.runId || `${t.toUpperCase()}-${sq}`).trim().toUpperCase();
                data = closePendingSlotsForRun(runId, payload.defaultStatus || 'TIMEOUT');
                break;
            }
            case 'repairSheet':
                data = auditAndRepairSheetV2({
                    dryRun: Boolean(payload.dryRun),
                    fixManualUids: true,
                    fixScores: true,
                    fixRunEndTimes: true
                });
                break;
            case 'lookupWristband':
                data = lookupWristband_(normalizeUid_(payload.rfidUid || payload.rfidId || payload.rfid));
                break;
            case 'registerWristband':
                data = registerWristband_(payload);
                break;
            case 'getRecentWristbands':
                data = getRecentWristbands_(15);
                break;
            case 'resetDrawOrder':
                data = resetDrawOrder_();
                break;
            case 'getPlayerLogs':
                data = getPlayerLogs_(payload);
                break;
            case 'lookupParticipant':
                data = lookupWristband_(normalizeUid_(payload.rfidUid || payload.rfidId || payload.rfid));
                if (!data) throw new Error('Gelang belum terdaftar.');
                break;
            case 'rebuildZoneLogsFromConfig': {
                const targetCount = payload.playersPerSquad ?? payload.size;
                data = rebuildZoneLogsFromConfig(
                    Boolean(payload.force),
                    targetCount !== undefined && targetCount !== '' ? Number(targetCount) : null,
                    {
                        stopRunningGames: payload.stopRunningGames !== false, // default true
                        resetRunsToIdle: payload.resetRunsToIdle !== false,   // default true
                        clearPenaltiesAndSummary: payload.clearPenaltiesAndSummary !== false // default true
                    }
                );
                break;
            }
            case 'updateConfig':
                data = updateConfig_(payload.config || payload);
                break;
            default:
                return jsonOut_({ success: false, error: `Unknown action: ${action}` });
        }
        return jsonOut_({ success: true, data });
    } catch (err) {
        return jsonOut_({ success: false, error: err.message || String(err) });
    } finally {
        lock.releaseLock();
    }
}

function jsonOut_(obj) {
    return ContentService.createTextOutput(JSON.stringify(obj))
        .setMimeType(ContentService.MimeType.JSON);
}

function normalizeUid_(val) {
    if (val === null || val === undefined) return '';
    return String(val).replace(/[\s\u0000-\u001F]+/g, '').trim().toUpperCase();
}

function isPlaceholderManualUid_(uid) {
    const u = normalizeUid_(uid);
    return !u || u.indexOf('MANUAL-') === 0;
}

function isForcedRfid_(uid) {
    return normalizeUid_(uid).indexOf('FRC-') === 0;
}

function buildForcedRfid_(runId, zone, slotSuffix) {
    const cleanRun = String(runId || 'RUN').trim().toUpperCase().replace(/[^A-Z0-9-]/g, '');
    const zoneTag = {
        Z1_POWER: 'Z1',
        Z2_RESPECT: 'Z2',
        Z3_TRUST: 'Z3'
    }[normalizeZone_(zone) || zone] || String(zone || 'ZX').toUpperCase();
    const slotTag = String(slotSuffix || 'P00').trim().toUpperCase().replace(/^_/, '');
    return `FRC-${cleanRun}-${slotTag}-${zoneTag}`;
}

function findParticipantRfidForSlot_(ss, team, squad, slotNum) {
    const map = buildParticipantLookupBySquadSlot_(ss);
    return map[`${team}|${squad}|${Number(slotNum)}`] || '';
}

function resolveSlotRfidForForce_(ss, logRows, currentRowIdx, payload) {
    const explicit = normalizeUid_(payload && (payload.rfidUid || payload.rfidId || payload.rfid));
    if (explicit && !isPlaceholderManualUid_(explicit)) return explicit;

    const currentRow = logRows[currentRowIdx];
    const currentUid = normalizeUid_(currentRow[6]);
    if (currentUid && !isPlaceholderManualUid_(currentUid)) return currentUid;

    const slotKey = String(currentRow[0] || '').trim();
    const runId = String(currentRow[1] || '').trim();
    const currentZone = normalizeZone_(currentRow[4]) || String(currentRow[4] || '').trim().toUpperCase();
    const team = normalizeTeam_(currentRow[2]);
    const squad = normalizeSquad_(currentRow[3]);
    const match = slotKey.match(/_(P\d+)$/i);
    const slotSuffix = match ? match[1].toUpperCase() : 'P00';
    const slotNum = match ? Number(match[1].replace(/\D+/g, '')) : 0;

    const usedInZone = new Set();
    for (let i = 1; i < logRows.length; i++) {
        if (i === currentRowIdx) continue;
        const rRunId = String(logRows[i][1] || '').trim();
        const rZone = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
        if (rRunId === runId && rZone === currentZone) {
            const uid = normalizeUid_(logRows[i][6]);
            if (uid && !isPlaceholderManualUid_(uid)) usedInZone.add(uid);
        }
    }

    const zonePriority = ['Z1_POWER', 'Z2_RESPECT', 'Z3_TRUST'];
    const byZone = {};
    for (let i = 1; i < logRows.length; i++) {
        const rRunId = String(logRows[i][1] || '').trim();
        const rKey = String(logRows[i][0] || '').trim();
        if (rRunId === runId && rKey.toUpperCase().endsWith(`_${slotSuffix}`)) {
            const z = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
            const uid = normalizeUid_(logRows[i][6]);
            if (uid && !isPlaceholderManualUid_(uid) && !byZone[z]) {
                byZone[z] = uid;
            }
        }
    }

    for (let i = 0; i < zonePriority.length; i++) {
        const uid = byZone[zonePriority[i]];
        if (uid && !usedInZone.has(uid)) return uid;
    }

    const participantUid = findParticipantRfidForSlot_(ss, team, squad, slotNum);
    if (participantUid && !usedInZone.has(participantUid)) return participantUid;

    return buildForcedRfid_(runId, currentRow[4], slotSuffix);
}

function getZoneTimeoutSec_(cfg, zone) {
    if (zone === 'Z1_POWER') return (Number(cfg.TIMEOUT_ZONE_MIN) || 15) * 60;
    if (zone === 'Z2_RESPECT') return (Number(cfg.TIMEOUT_ZONE_MIN) || 15) * 2 * 60;
    return (Number(cfg.TIMEOUT_GLOBAL_MIN) || 45) * 60;
}

function getZoneBonusCutoffSec_(cfg, zone) {
    if (zone === 'Z1_POWER') return (Number(cfg.BONUS_CUTOFF_Z1_MIN) || 5) * 60;
    if (zone === 'Z2_RESPECT') return (Number(cfg.BONUS_CUTOFF_Z2_MIN) || 10) * 60;
    return (Number(cfg.BONUS_CUTOFF_Z3_MIN) || 15) * 60;
}

function scoreZone_(cfg, zone, globalElapsedSec, isTimeout) {
    if (isTimeout) return { basePts: 0, bonusPts: 0 };
    const cutoffSec = getZoneBonusCutoffSec_(cfg, zone);
    const bonusPts = Number(globalElapsedSec) < cutoffSec ? (Number(cfg.POINTS_ZONE_BONUS) || 0) : 0;
    return { basePts: Number(cfg.POINTS_ZONE_CLEAR) || 0, bonusPts };
}

function getRunMeta_(ss, runId) {
    const sh = ss.getSheetByName('GameRuns');
    const rows = sh.getDataRange().getValues().slice(1);
    const idx = rows.findIndex(r => String(r[0]).trim() === runId);
    if (idx === -1) return null;
    const r = rows[idx];
    const d = r[4] ? new Date(r[4]) : null;
    return {
        rowNumber: idx + 2,
        status: String(r[3] || 'IDLE').toUpperCase(),
        startTime: d && !isNaN(d.getTime()) ? d : null
    };
}

function finalizeStoppedRunSlots_(ss, runId, cfg) {
    const logSh = ss.getSheetByName('ZoneLogs');
    if (!logSh || logSh.getLastRow() < 2) return;
    const logRows = logSh.getDataRange().getValues();
    const nowIso = new Date().toISOString();
    let changed = false;

    for (let i = 1; i < logRows.length; i++) {
        if (String(logRows[i][1] || '').trim() !== runId) continue;
        const st = String(logRows[i][9] || 'PENDING').trim().toUpperCase();
        if (st !== 'PENDING') continue; // EXCLUDED, CLEAR, TIMEOUT dilewati

        const zone = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
        const elapsedSec = getZoneTimeoutSec_(cfg, zone);
        const rfidVal = resolveSlotRfidForForce_(ss, logRows, i, {});
        const cell = logSh.getRange(i + 1, 7, 1, 1);
        cell.setNumberFormat('@');
        logSh.getRange(i + 1, 7, 1, 8).setValues([[
            rfidVal, nowIso, elapsedSec, 'TIMEOUT', 0, 0, 'AUTO_STOP', nowIso
        ]]);
        logRows[i][6] = rfidVal;
        logRows[i][9] = 'TIMEOUT';
        changed = true;
    }
    if (changed) SpreadsheetApp.flush();
}

function checkAutoStopRun_(ss, runId, cfg) {
    const runMeta = getRunMeta_(ss, runId);
    if (!runMeta || runMeta.status !== 'RUNNING' || !runMeta.startTime) return false;

    const elapsedSec = (Date.now() - runMeta.startTime.getTime()) / 1000;
    const globalLimitSec = (Number(cfg.TIMEOUT_GLOBAL_MIN) || 45) * 60;
    const overGlobal = elapsedSec >= globalLimitSec;

    // Cek apakah masih ada slot aktif (!= EXCLUDED) yang berstatus PENDING
    const logSh = ss.getSheetByName('ZoneLogs');
    let activeCount = 0;
    let pendingCount = 0;

    if (logSh && logSh.getLastRow() > 1) {
        const targetRun = String(runId || '').trim().toUpperCase();
        const rows = logSh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            const rRun = String(rows[i][1] || '').trim().toUpperCase();
            if (rRun !== targetRun) continue;

            const st = String(rows[i][9] || 'PENDING').trim().toUpperCase();
            if (st === 'EXCLUDED') continue;

            activeCount += 1;
            if (st === 'PENDING') {
                pendingCount += 1;
            }
        }
    }

    const allSlotsFinished = activeCount > 0 && pendingCount === 0;

    if (overGlobal || allSlotsFinished) {
        const nowIso = new Date().toISOString();
        ss.getSheetByName('GameRuns').getRange(runMeta.rowNumber, 4, 1, 5)
            .setValues([['FINISHED', runMeta.startTime.toISOString(), nowIso, false, nowIso]]);
        
        if (overGlobal) {
            finalizeStoppedRunSlots_(ss, runId, cfg);
        }
        recalculateAll();
        return true;
    }
    return false;
}

function drawTurnOrder_(team) {
    if (TEAMS.indexOf(team) === -1) throw new Error('Invalid team.');
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DrawOrder');
    const rows = sh.getDataRange().getValues().slice(1).filter(r => r[1]);

    const existing = rows.find(r => String(r[1]).toLowerCase() === team);
    if (existing) return { turnOrder: Number(existing[0]), team, autoAssigned: false };

    const usedNumbers = new Set(rows.map(r => Number(r[0])));
    const available = [1, 2, 3, 4].filter(n => !usedNumbers.has(n));
    if (!available.length) throw new Error('All turn orders assigned.');

    const picked = available[Math.floor(Math.random() * available.length)];
    const now = new Date().toISOString();
    sh.appendRow([picked, team, now]);

    const updatedRows = sh.getDataRange().getValues().slice(1).filter(r => r[1]);
    const drawnTeams = new Set(updatedRows.map(r => String(r[1]).toLowerCase()));
    const remainingTeams = TEAMS.filter(t => !drawnTeams.has(t));
    let autoTeam = null;

    if (remainingTeams.length === 1) {
        const usedAfter = new Set(updatedRows.map(r => Number(r[0])));
        const lastNum = [1, 2, 3, 4].find(n => !usedAfter.has(n));
        autoTeam = remainingTeams[0];
        sh.appendRow([lastNum, autoTeam, now]);
    }

    return { turnOrder: picked, team, autoAssignedTeam: autoTeam };
}

function saveDrawOrder_(entries) {
    if (!Array.isArray(entries) || entries.length !== 4) {
        throw new Error('entries harus berisi tepat 4 tim.');
    }

    const usedTeams = new Set();
    const usedOrders = new Set();
    const now = new Date().toISOString();
    const rows = entries.map(item => {
        const team = normalizeTeam_(item && item.team);
        const turnOrder = Number(item && item.turnOrder);

        if (TEAMS.indexOf(team) === -1) throw new Error(`Invalid team: ${item && item.team}`);
        if (!Number.isInteger(turnOrder) || turnOrder < 1 || turnOrder > 4) {
            throw new Error(`Invalid turnOrder: ${item && item.turnOrder}`);
        }
        if (usedTeams.has(team)) throw new Error(`Duplicate team: ${team}`);
        if (usedOrders.has(turnOrder)) throw new Error(`Duplicate turnOrder: ${turnOrder}`);

        usedTeams.add(team);
        usedOrders.add(turnOrder);
        return [turnOrder, team, now];
    }).sort((a, b) => a[0] - b[0]);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ensureSheet_(ss, 'DrawOrder', ['turn_order', 'team', 'drawn_at']);
    const lastRow = sh.getLastRow();
    if (lastRow > 1) {
        sh.getRange(2, 1, lastRow - 1, 3).clearContent();
    }
    sh.getRange(2, 1, rows.length, 3).setValues(rows);

    return {
        saved: true,
        drawOrder: rows.map(r => ({ turn_order: r[0], team: r[1], drawn_at: r[2] }))
    };
}

function setRunState_(team, squad, status, forceStop, payload) {
    if (TEAMS.indexOf(team) === -1 || SQUADS.indexOf(squad) === -1) {
        throw new Error('Invalid team or squad.');
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('GameRuns');
    const values = sh.getDataRange().getValues();
    const runId = `${team.toUpperCase()}-${squad}`;
    const serverNow = new Date();

    let eventTime = serverNow;
    if (payload && (payload.startedAt || payload.startedAtIso)) {
        const parsed = payload.startedAt
            ? new Date(Number(payload.startedAt))
            : new Date(payload.startedAtIso);
        if (!isNaN(parsed.getTime()) && Math.abs(serverNow.getTime() - parsed.getTime()) <= 5 * 60 * 1000) {
            eventTime = parsed;
        }
    }
    const eventIso = eventTime.toISOString();
    const updatedIso = serverNow.toISOString();

    for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === runId) {
            const startTime = status === 'RUNNING' ? eventIso : (values[i][4] || eventIso);
            const endTime = status === 'RUNNING' ? '' : updatedIso;
            const flag = status === 'RUNNING' ? false : Boolean(forceStop);
            sh.getRange(i + 1, 4, 1, 5).setValues([[status, startTime, endTime, flag, updatedIso]]);
            values[i][3] = status;
            values[i][4] = startTime;
            values[i][5] = endTime;
            values[i][6] = flag;
            values[i][7] = updatedIso;
            break;
        }
    }

    if (status !== 'RUNNING') {
        finalizeStoppedRunSlots_(ss, runId, getConfig_());
        recalculateAll();
    }

    const headers = values[0] || [];
    const gameRuns = values.slice(1).map(r => {
        const obj = {};
        headers.forEach((h, idx) => { obj[h] = r[idx]; });
        return obj;
    });

    return { runId, status, timestamp: eventIso, gameRuns };
}

function resetRun_(team, squad) {
    if (TEAMS.indexOf(team) === -1 || SQUADS.indexOf(squad) === -1) {
        throw new Error('Invalid team or squad.');
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const runId = `${team.toUpperCase()}-${squad}`;
    const nowIso = new Date().toISOString();

    const runSh = ss.getSheetByName('GameRuns');
    const runRows = runSh.getDataRange().getValues();
    for (let i = 1; i < runRows.length; i++) {
        if (String(runRows[i][0]).trim() === runId) {
            runSh.getRange(i + 1, 4, 1, 5).setValues([['IDLE', '', '', false, nowIso]]);
            break;
        }
    }

    const logSh = ss.getSheetByName('ZoneLogs');
    const logRows = logSh.getDataRange().getValues();
    const maxSlots = getPlayersPerSquad_(getConfig_());
    const participantMap = buildParticipantLookupBySquadSlot_(ss);

    for (let i = 1; i < logRows.length; i++) {
        if (String(logRows[i][1]).trim() === runId) {
            const m = String(logRows[i][0] || '').match(/_P0?(\d+)$/i);
            const slotNum = m ? Number(m[1]) : 0;
            const lookupUid = participantMap[`${team}|${squad}|${slotNum}`] || normalizeUid_(logRows[i][6]);
            const nextStatus = slotNum > maxSlots ? 'EXCLUDED' : 'PENDING';
            const rng = logSh.getRange(i + 1, 7, 1, 8);
            rng.setNumberFormat('@');
            rng.setValues([[lookupUid, '', '', nextStatus, 0, 0, lookupUid ? 'ROSTER_LOOKUP' : '', nowIso]]);
        }
    }

    recalculateAll();
    return { runId, status: 'IDLE', resetAt: nowIso };
}

function resolveRunForTap_(ss, payload) {
    let team = normalizeTeam_(payload.team);
    let squad = normalizeSquad_(payload.squad) || 'A';
    if (team && SQUADS.indexOf(squad) !== -1) {
        const runId = `${team.toUpperCase()}-${squad}`;
        const meta = getRunMeta_(ss, runId);
        if (meta && meta.status === 'RUNNING') return { team, squad, runId, runMeta: meta };
    }

    const sessionRaw = String(payload.session || '').trim().toUpperCase();
    const preferredSquad = sessionRaw === 'S2' ? 'B' : (sessionRaw === 'S1' ? 'A' : squad);
    const runSh = ss.getSheetByName('GameRuns');
    const rows = runSh.getDataRange().getValues().slice(1);

    for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const rTeam = normalizeTeam_(r[1]);
        const rSquad = normalizeSquad_(r[2]);
        const rStatus = String(r[3] || '').toUpperCase();
        if (rStatus === 'RUNNING' && (!preferredSquad || rSquad === preferredSquad)) {
            const d = r[4] ? new Date(r[4]) : null;
            return {
                team: rTeam,
                squad: rSquad,
                runId: String(r[0]).trim(),
                runMeta: {
                    rowNumber: i + 2,
                    status: rStatus,
                    startTime: d && !isNaN(d.getTime()) ? d : null
                }
            };
        }
    }

    return { team, squad, runId: team ? `${team.toUpperCase()}-${squad}` : '', runMeta: null };
}

function lookupParticipant_(ss, rfidUid) {
    const sh = ss.getSheetByName('Participants');
    if (!sh) return null;
    const target = normalizeUid_(rfidUid);
    const rows = sh.getDataRange().getValues().slice(1);
    for (let i = 0; i < rows.length; i++) {
        const uid = normalizeUid_(rows[i][0]);
        const status = String(rows[i][5] || 'ACTIVE').trim().toUpperCase();
        if (uid && uid === target && status !== 'REPLACED') {
            return {
                rfidUid: uid,
                playerNo: String(rows[i][1] || '').trim(),
                team: normalizeTeam_(rows[i][3]),
                squad: normalizeSquad_(rows[i][4])
            };
        }
    }
    return null;
}

function parseTapTime_(payload, fallbackDate) {
    const raw = payload && (payload.scannedAtIso || payload.scannedAt);
    if (raw === undefined || raw === null || raw === '') return fallbackDate;
    const d = typeof raw === 'number' ? new Date(raw) : new Date(String(raw));
    if (isNaN(d.getTime())) return fallbackDate;
    if (d.getTime() - fallbackDate.getTime() > 5 * 60 * 1000) return fallbackDate;
    return d;
}

function recordZoneTap_(payload) {
    const rfidUid = normalizeUid_(payload.rfidUid || payload.rfidId || payload.rfid);
    if (!rfidUid) throw new Error('RFID UID is required.');

    const zone = normalizeZone_(payload.zone || payload.checkpoint);
    if (ZONES.indexOf(zone) === -1) throw new Error('Invalid zone.');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const participant = lookupParticipant_(ss, rfidUid);
    const resolved = resolveRunForTap_(ss, Object.assign({}, payload, {
        team: payload.team || (participant && participant.team) || '',
        squad: payload.squad || (participant && participant.squad) || ''
    }));

    const { team, squad, runId, runMeta } = resolved;
    if (!runMeta || runMeta.status !== 'RUNNING') {
        throw new Error(`Run ${runId || 'UNKNOWN'} belum di-start operator (status: ${runMeta ? runMeta.status : 'IDLE'}).`);
    }

    const cfg = getConfig_();
    const serverNow = new Date();
    const tapTime = parseTapTime_(payload, serverNow);
    const globalElapsedSec = runMeta.startTime
        ? Math.max(0, Math.round((tapTime.getTime() - runMeta.startTime.getTime()) / 1000))
        : 0;

    if (checkAutoStopRun_(ss, runId, cfg)) {
        throw new Error(`Run ${runId} sudah berakhir (batas 45 menit / slot aktif penuh).`);
    }

    const logSh = ss.getSheetByName('ZoneLogs');
    const data = logSh.getDataRange().getValues();
    let targetRow = -1;

    // Cari baris yang memang sudah dipetakan ke (run_id, zone, rfid_uid)
    for (let i = 1; i < data.length; i++) {
        const rRun = String(data[i][1] || '').trim().toUpperCase();
        const rZone = normalizeZone_(data[i][4]) || String(data[i][4] || '').trim().toUpperCase();
        const rUid = normalizeUid_(data[i][6]);
        if (rRun === runId && rZone === zone && rUid === rfidUid) {
            const curStatus = String(data[i][9] || 'PENDING').trim().toUpperCase();
            if (curStatus === 'EXCLUDED') {
                return {
                    ignored: true,
                    reason: 'EXCLUDED',
                    playerId: rfidUid,
                    slotKey: data[i][0],
                    slotLabel: data[i][5],
                    team,
                    squad,
                    status: 'EXCLUDED'
                };
            }
            if (curStatus === 'CLEAR' || curStatus === 'TIMEOUT') {
                const rowTeam = normalizeTeam_(data[i][2]) || team;
                const rowSquad = normalizeSquad_(data[i][3]) || squad;
                return {
                    duplicate: true,
                    playerId: rfidUid,
                    slotKey: data[i][0],
                    slotLabel: data[i][5] || formatSlotLabel_(rowTeam, rowSquad, i),
                    team: rowTeam,
                    squad: rowSquad,
                    status: curStatus,
                    elapsedMs: (Number(data[i][8]) || 0) * 1000
                };
            }
            targetRow = i + 1;
            break;
        }
    }

    if (targetRow === -1) {
        throw new Error(`RFID ${rfidUid} tidak terdaftar di roster aktif ${runId} zona ${zone}.`);
    }

    const timeoutSec = getZoneTimeoutSec_(cfg, zone);
    const isTimeout = globalElapsedSec > timeoutSec;
    const finalElapsed = isTimeout ? Math.max(globalElapsedSec, timeoutSec) : globalElapsedSec;

    const scored = scoreZone_(cfg, zone, globalElapsedSec, isTimeout);
    const cell = logSh.getRange(targetRow, 7, 1, 1);
    cell.setNumberFormat('@');
    logSh.getRange(targetRow, 7, 1, 8).setValues([[
        rfidUid, tapTime.toISOString(), finalElapsed, isTimeout ? 'TIMEOUT' : 'CLEAR',
        scored.basePts, scored.bonusPts, payload.source || 'RFID', serverNow.toISOString()
    ]]);

    SpreadsheetApp.flush();
    const autoFinished = checkAutoStopRun_(ss, runId, cfg);
    if (!autoFinished) recalculateAll();
    return {
        duplicate: false,
        playerId: rfidUid,
        slotKey: data[targetRow - 1][0],
        slotLabel: data[targetRow - 1][5],
        team,
        squad,
        elapsedSec: finalElapsed,
        elapsedMs: finalElapsed * 1000,
        status: isTimeout ? 'TIMEOUT' : 'CLEAR',
        points: scored.basePts + scored.bonusPts
    };
}

function manualFinishSlot_(payload) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSh = ss.getSheetByName('ZoneLogs');
    const data = logSh.getDataRange().getValues();
    const cfg = getConfig_();

    const serverNow = new Date();
    const rawTime = payload && (payload.scannedAtIso || payload.scannedAt);
    let eventTime = serverNow;
    if (rawTime !== undefined && rawTime !== null && rawTime !== '') {
        const parsed = typeof rawTime === 'number' ? new Date(rawTime) : new Date(String(rawTime));
        if (!isNaN(parsed.getTime())) eventTime = parsed;
    }
    const eventIso = eventTime.toISOString();

    const explicitRfid = normalizeUid_(payload.rfidUid || payload.rfidId || payload.rfid);
    const zoneFilter = normalizeZone_(payload.zone || payload.checkpoint);
    const teamFilter = normalizeTeam_(payload.team);
    const squadFilter = normalizeSquad_(payload.squad) || '';
    const runIdFilter = teamFilter && squadFilter ? `${teamFilter.toUpperCase()}-${squadFilter}` : '';

    let slotKey = String(payload.slotKey || '').trim();
    let rowIdx = -1;

    // 1. Cari via slotKey jika dikirim
    if (slotKey) {
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === slotKey) {
                rowIdx = i;
                break;
            }
        }
    }

    // 2. Cari via rfid_uid (+ zone/runId bila ada) dari payload tombol control.html
    if (rowIdx === -1 && explicitRfid) {
        for (let i = 1; i < data.length; i++) {
            const rUid = normalizeUid_(data[i][6]);
            const rZone = normalizeZone_(data[i][4]);
            const rRun = String(data[i][1] || '').trim().toUpperCase();
            if (rUid === explicitRfid &&
                (!zoneFilter || rZone === zoneFilter) &&
                (!runIdFilter || rRun === runIdFilter)) {
                rowIdx = i;
                slotKey = String(data[i][0]).trim();
                break;
            }
        }
    }

    // 3. Fallback konstruksi slotKey dari team/squad/zone/nomor
    if (rowIdx === -1 && teamFilter && zoneFilter) {
        const slotNum = Number(String(payload.rfidId || payload.rfidUid || payload.slotNum || '').replace(/\D+/g, '')) || 1;
        const sq = squadFilter || 'A';
        slotKey = `${teamFilter.toUpperCase()}-${sq}_${zoneFilter}_P${String(slotNum).padStart(2, '0')}`;
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === slotKey) {
                rowIdx = i;
                break;
            }
        }
    }

    if (rowIdx === -1) {
        throw new Error(`Slot not found (slotKey=${slotKey || '-'}, rfid=${explicitRfid || '-'}).`);
    }

    const rowStatus = String(data[rowIdx][9] || 'PENDING').trim().toUpperCase();
    if (rowStatus === 'EXCLUDED') {
        throw new Error(`Slot ${slotKey} berstatus EXCLUDED dan tidak bisa di-force finish.`);
    }

    const runId = String(data[rowIdx][1]);
    const zone = normalizeZone_(data[rowIdx][4]) || String(data[rowIdx][4]);
    const runMeta = getRunMeta_(ss, runId);
    const timeoutSec = getZoneTimeoutSec_(cfg, zone);

    const globalElapsedSec = (runMeta && runMeta.startTime)
        ? Math.max(0, Math.round((eventTime.getTime() - runMeta.startTime.getTime()) / 1000))
        : (payload.elapsedSec !== undefined ? Math.max(0, Number(payload.elapsedSec) || 0) : 240);

    const rawStatus = String(payload.status || 'CLEAR').toUpperCase();
    const requestedTimeout = rawStatus === 'TIMEOUT' || rawStatus === 'FAILED' || rawStatus === 'FAIL';
    const isTimeout = requestedTimeout || globalElapsedSec > timeoutSec;
    const elapsedSec = isTimeout ? Math.max(globalElapsedSec, timeoutSec) : globalElapsedSec;

    const scored = scoreZone_(cfg, zone, globalElapsedSec, isTimeout);
    const rfidVal = resolveSlotRfidForForce_(ss, data, rowIdx, payload);

    const cell = logSh.getRange(rowIdx + 1, 7, 1, 1);
    cell.setNumberFormat('@');
    logSh.getRange(rowIdx + 1, 7, 1, 8).setValues([[
        rfidVal, eventIso, elapsedSec, isTimeout ? 'TIMEOUT' : 'CLEAR',
        scored.basePts, scored.bonusPts, 'MANUAL', eventIso
    ]]);

    SpreadsheetApp.flush();
    const autoFinished = checkAutoStopRun_(ss, runId, cfg);
    if (!autoFinished) recalculateAll();
    return {
        slotKey,
        rfidUid: rfidVal,
        forcedRfid: isForcedRfid_(rfidVal),
        status: isTimeout ? 'TIMEOUT' : 'CLEAR',
        elapsedSec,
        basePts: scored.basePts,
        bonusPts: scored.bonusPts
    };
}

function swapBackupPlayer_(payload) {
    const activeRfid = normalizeUid_(payload.activeRfid);
    const backupRfid = normalizeUid_(payload.backupRfid);
    if (!activeRfid || !backupRfid) throw new Error('Both activeRfid and backupRfid are required.');

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Participants');
    const values = sh.getDataRange().getValues();
    const now = new Date().toISOString();
    let activeRow = -1, backupRow = -1;

    for (let i = 1; i < values.length; i++) {
        const uid = normalizeUid_(values[i][0]);
        if (uid === activeRfid) activeRow = i + 1;
        if (uid === backupRfid) backupRow = i + 1;
    }
    if (activeRow === -1 || backupRow === -1) throw new Error('Participant RFID not found.');

    const activeTeam = values[activeRow - 1][3];
    const activeSquad = values[activeRow - 1][4];
    const activeSlot = values[activeRow - 1][1];

    sh.getRange(activeRow, 6, 1, 3).setValues([['REPLACED', backupRfid, now]]);
    sh.getRange(backupRow, 2, 1, 5).setValues([[activeSlot, values[backupRow - 1][2], activeTeam, activeSquad, 'ACTIVE']]);
    sh.getRange(backupRow, 8, 1, 1).setValue(now);

    return { swapped: true, activeRfid, backupRfid };
}

function recalculateAll() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = getConfig_();
    const logSh = ss.getSheetByName('ZoneLogs');
    const penSh = ss.getSheetByName('TeamPenalties');
    const sumSh = ss.getSheetByName('Summary');
    const runSh = ss.getSheetByName('GameRuns');

    const stoppedRuns = new Set();
    if (runSh && runSh.getLastRow() > 1) {
        runSh.getDataRange().getValues().slice(1).forEach(r => {
            const rId = String(r[0] || '').trim().toUpperCase();
            const st = String(r[3] || '').trim().toUpperCase();
            if (rId && (st === 'STOPPED' || st === 'FINISHED')) stoppedRuns.add(rId);
        });
    }

    const logRows = logSh.getDataRange().getValues();
    const zoneTimeoutRuns = new Set();
    const z3FinishSec = {};
    const z3ActiveSlots = {};
    const teamStats = {};
    const scoreUpdates = [];

    TEAMS.forEach(t => {
        teamStats[t] = { squadA: 0, squadB: 0, penalty: 0 };
        z3ActiveSlots[t] = 0;
    });

    for (let i = 1; i < logRows.length; i++) {
        const [slotKeyRaw, runIdRaw, teamRaw, squadRaw, zoneRaw, , rfidUid, , elapsedRaw, statusRaw, curBase, curBonus] = logRows[i];
        const runId = String(runIdRaw || '').trim().toUpperCase();
        const team = normalizeTeam_(teamRaw);
        const squad = normalizeSquad_(squadRaw);
        const zone = normalizeZone_(zoneRaw);
        const status = String(statusRaw || 'PENDING').trim().toUpperCase();

        // Abaikan baris EXCLUDED sepenuhnya dari skor, penalti, dan AVG
        if (status === 'EXCLUDED') {
            scoreUpdates.push([0, 0]);
            continue;
        }

        let nextBase = Number(curBase) || 0;
        let nextBonus = Number(curBonus) || 0;

        if (team && teamStats[team] && zone) {
            const isTimeout = status === 'TIMEOUT';
            const isClear = status === 'CLEAR';
            const hasUid = Boolean(normalizeUid_(rfidUid));
            const elapsedSec = elapsedRaw === '' ? 0 : Number(elapsedRaw) || 0;

            if (isTimeout || (stoppedRuns.has(runId) && status === 'PENDING')) {
                zoneTimeoutRuns.add(`${runId}_${zone}`);
            }

            if (zone === 'Z3_TRUST') {
                z3ActiveSlots[team] += 1;
                if (isClear && hasUid) {
                    const m = String(slotKeyRaw || '').match(/_P0?(\d+)$/i);
                    if (m && squad) {
                        z3FinishSec[`${team}|${squad}|${Number(m[1])}`] = elapsedSec;
                    }
                }
            }

            if (isClear || isTimeout) {
                const scored = scoreZone_(cfg, zone, elapsedSec, isTimeout);
                nextBase = scored.basePts;
                nextBonus = scored.bonusPts;

                const pts = nextBase + nextBonus;
                if (squad === 'A') teamStats[team].squadA += pts;
                if (squad === 'B') teamStats[team].squadB += pts;
            } else {
                nextBase = 0;
                nextBonus = 0;
            }
        }
        scoreUpdates.push([nextBase, nextBonus]);
    }

    if (scoreUpdates.length) {
        logSh.getRange(2, 11, scoreUpdates.length, 2).setValues(scoreUpdates);
    }

    const nowIso = new Date().toISOString();
    const penRows = [];
    zoneTimeoutRuns.forEach(key => {
        const parts = key.split('_');
        const runId = parts[0];
        const zone = parts.slice(1).join('_');
        const [teamRaw, squad] = runId.split('-');
        const team = normalizeTeam_(teamRaw);
        penRows.push([key, runId, team, squad, zone, cfg.PENALTY_ZONE_TIMEOUT, 'Zone timeout penalty', nowIso]);
        if (team && teamStats[team]) teamStats[team].penalty += cfg.PENALTY_ZONE_TIMEOUT;
    });

    if (penSh.getLastRow() > 1) {
        penSh.getRange(2, 1, penSh.getLastRow() - 1, 8).clearContent();
    }
    if (penRows.length) {
        penSh.getRange(2, 1, penRows.length, 8).setValues(penRows);
    }

    const globalTimeoutSec = (Number(cfg.TIMEOUT_GLOBAL_MIN) || 45) * 60;
    let fastestTeam = null;
    let bestAvg = Infinity;
    const teamAvgSec = {};

    TEAMS.forEach(t => {
        let sumZ3 = 0;
        let clearedCount = 0;
        const activeCount = z3ActiveSlots[t] || 0;

        Object.keys(z3FinishSec).forEach(k => {
            if (k.indexOf(`${t}|`) === 0) {
                sumZ3 += z3FinishSec[k];
                clearedCount += 1;
            }
        });

        const unfinishedCount = Math.max(0, activeCount - clearedCount);
        sumZ3 += unfinishedCount * globalTimeoutSec;

        const avgSec = activeCount ? Math.round(sumZ3 / activeCount) : 0;
        teamAvgSec[t] = avgSec;

        if (clearedCount >= 1 && avgSec < bestAvg) {
            bestAvg = avgSec;
            fastestTeam = t;
        }
    });

    const summaryRows = TEAMS.map(t => {
        const st = teamStats[t];
        const avgSec = teamAvgSec[t] || 0;
        const winBonus = t === fastestTeam ? cfg.POINTS_TEAM_AVG_WINNER : 0;
        const finalTotal = st.squadA + st.squadB + st.penalty + winBonus;
        return [t, st.squadA, st.squadB, st.penalty, avgSec, winBonus, finalTotal, nowIso];
    });
    sumSh.getRange(2, 1, summaryRows.length, 8).setValues(summaryRows);

    return { updatedAt: nowIso, fastestTeam, penaltiesCount: penRows.length };
}

function getSnapshot_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const readTab = name => {
        const sh = ss.getSheetByName(name);
        if (!sh) return [];
        const rows = sh.getDataRange().getValues();
        const headers = rows.shift() || [];
        return rows.map(r => {
            const obj = {};
            headers.forEach((h, idx) => {
                obj[h] = h === 'rfid_uid' ? normalizeUid_(r[idx]) : r[idx];
            });
            return obj;
        });
    };
    return {
        config: getConfig_(),
        drawOrder: readTab('DrawOrder'),
        gameRuns: readTab('GameRuns'),
        zoneLogs: readTab('ZoneLogs'),
        penalties: readTab('TeamPenalties'),
        summary: readTab('Summary')
    };
}

function getDrawData_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Participants');
    if (!sh) return { total: 0, players: [] };

    const rows = sh.getDataRange().getValues().slice(1);
    const players = [];

    rows.forEach(r => {
        const rfidUid = normalizeUid_(r[0]);
        const playerNo = String(r[1] || '').trim();
        const name = String(r[2] || '').trim();
        const team = normalizeTeam_(r[3]);
        const squad = normalizeSquad_(r[4]);
        const status = String(r[5] || 'ACTIVE').trim().toUpperCase();
        const leaderRaw = String(r[8] || '').trim().toLowerCase();
        const isLeader = Boolean(leaderRaw) && !['false', '0', 'no', 'member', '-'].includes(leaderRaw);

        if (!team || !name || status === 'REPLACED') return;

        const m = playerNo.match(/(\d+)$/);
        const slotNum = m ? Number(m[1]) : 1;

        players.push({
            playerId: playerNo || rfidUid || name,
            playerName: name,
            slotLabel: formatSlotLabel_(team, squad, slotNum),
            rfidUid,
            team,
            squad,
            isLeader,
            leaderRole: isLeader ? String(r[8]).trim() : ''
        });
    });

    return { total: players.length, players };
}

function lookupWristband_(rfidUid) {
    if (!rfidUid) return null;
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Participants');
    if (!sh) return null;
    const rows = sh.getDataRange().getValues().slice(1);
    for (let i = rows.length - 1; i >= 0; i--) {
        if (normalizeUid_(rows[i][0]) === rfidUid) {
            return {
                rfid_uid: rfidUid,
                player_no: String(rows[i][1] || '').trim(),
                name: String(rows[i][2] || '').trim(),
                team: normalizeTeam_(rows[i][3]) || String(rows[i][3] || '').trim(),
                squad: normalizeSquad_(rows[i][4]),
                status: String(rows[i][5] || 'ACTIVE').trim(),
                updated_at: rows[i][7] || ''
            };
        }
    }
    return null;
}

function registerWristband_(payload) {
    const rfidUid = normalizeUid_(payload.rfidUid || payload.rfidId || payload.rfid);
    const team = normalizeTeam_(payload.team);
    const squad = normalizeSquad_(payload.squad);

    if (!rfidUid) throw new Error('RFID UID wajib diisi.');
    if (TEAMS.indexOf(team) === -1) throw new Error('Tim tidak valid.');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ensureSheet_(ss, 'Participants', [
        'rfid_uid', 'player_no', 'name', 'team', 'squad', 'status', 'replaced_by', 'updated_at'
    ]);
    const rows = sh.getDataRange().getValues();
    const nowIso = new Date().toISOString();
    const playerNo = String(payload.playerNo || payload.playerId || '').trim();
    const playerName = String(payload.playerName || payload.name || '').trim();

    for (let i = 1; i < rows.length; i++) {
        if (normalizeUid_(rows[i][0]) === rfidUid) {
            const nextSquad = squad || normalizeSquad_(rows[i][4]);
            const rng = sh.getRange(i + 1, 1, 1, 8);
            sh.getRange(i + 1, 1, 1, 1).setNumberFormat('@');
            sh.getRange(i + 1, 7, 1, 1).setNumberFormat('@');
            rng.setValues([[rfidUid, playerNo, playerName, team, nextSquad, 'ACTIVE', rows[i][6] || '', nowIso]]);
            return { rfidUid, team, squad: nextSquad, updated: true };
        }
    }

    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 1).setNumberFormat('@');
    sh.getRange(nextRow, 7, 1, 1).setNumberFormat('@');
    sh.getRange(nextRow, 1, 1, 8).setValues([[rfidUid, playerNo, playerName, team, squad, 'ACTIVE', '', nowIso]]);
    return { rfidUid, team, squad, updated: false };
}

function getRecentWristbands_(limit) {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Participants');
    if (!sh) return [];
    const rows = sh.getDataRange().getValues().slice(1);
    const out = [];
    for (let i = rows.length - 1; i >= 0 && out.length < (limit || 15); i--) {
        const uid = normalizeUid_(rows[i][0]);
        if (!uid) continue;
        out.push({
            rfid_uid: uid,
            player_no: String(rows[i][1] || '').trim(),
            name: String(rows[i][2] || '').trim(),
            team: normalizeTeam_(rows[i][3]) || String(rows[i][3] || '').trim(),
            squad: normalizeSquad_(rows[i][4]),
            status: String(rows[i][5] || 'ACTIVE').trim(),
            updated_at: rows[i][7] || ''
        });
    }
    return out;
}

function repairAllDryRun() {
    return auditAndRepairSheetV2({ dryRun: true, fixManualUids: true, fixScores: true, fixRunEndTimes: true });
}

function repairAllApply() {
    return auditAndRepairSheetV2({ dryRun: false, fixManualUids: true, fixScores: true, fixRunEndTimes: true });
}

function auditAndRepairSheetV2(options) {
    const opts = Object.assign({
        dryRun: true,
        fixManualUids: true,
        fixScores: true,
        fixRunEndTimes: true
    }, options || {});

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = getConfig_();
    const report = {
        dryRun: Boolean(opts.dryRun),
        checkedAt: new Date().toISOString(),
        issues: [],
        repairs: {
            uidFormatFixed: 0,
            manualOrMissingRfidFixed: 0,
            scoresFixed: 0,
            runEndTimesFixed: 0,
            duplicateRfidInSameZone: [],
            crossZoneSameRfid: [],
            recalculated: false
        }
    };

    if (!opts.dryRun) {
        formatUidColumnsAsText_(ss);
        report.repairs.uidFormatFixed = 1;
    }

    const runSh = ss.getSheetByName('GameRuns');
    if (runSh && runSh.getLastRow() > 1) {
        const runRows = runSh.getDataRange().getValues();
        const nowIso = new Date().toISOString();
        for (let i = 1; i < runRows.length; i++) {
            const runId = String(runRows[i][0] || '').trim();
            const status = String(runRows[i][3] || '').trim().toUpperCase();
            const startTime = runRows[i][4];
            const endTime = runRows[i][5];

            if ((status === 'STOPPED' || status === 'FINISHED') && !endTime) {
                report.issues.push(`GameRuns ${runId}: status ${status} tanpa end_time`);
                if (!opts.dryRun && opts.fixRunEndTimes) {
                    runSh.getRange(i + 1, 6, 1, 3).setValues([[nowIso, status === 'STOPPED', nowIso]]);
                    report.repairs.runEndTimesFixed += 1;
                }
            }
            if (status === 'RUNNING' && !startTime) {
                report.issues.push(`GameRuns ${runId}: status RUNNING tanpa start_time`);
            }
        }
    }

    const logSh = ss.getSheetByName('ZoneLogs');
    if (logSh && logSh.getLastRow() > 1) {
        const logRows = logSh.getDataRange().getValues();
        const seenZoneRfid = {};
        const seenRunRfidZones = {};

        for (let i = 1; i < logRows.length; i++) {
            const slotKey = String(logRows[i][0] || '').trim();
            const runId = String(logRows[i][1] || '').trim();
            const zone = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
            const status = String(logRows[i][9] || 'PENDING').trim().toUpperCase();
            if (status === 'EXCLUDED') continue;

            const rawUid = String(logRows[i][6] || '').trim();
            const normUid = normalizeUid_(rawUid);
            const elapsedSec = logRows[i][8] === '' ? 0 : Number(logRows[i][8]) || 0;

            if (status !== 'PENDING' && isPlaceholderManualUid_(normUid)) {
                report.issues.push(`ZoneLogs ${slotKey}: status ${status} memakai UID kosong/MANUAL`);
                if (!opts.dryRun && opts.fixManualUids) {
                    const replacementUid = resolveSlotRfidForForce_(ss, logRows, i, {});
                    const cell = logSh.getRange(i + 1, 7, 1, 1);
                    cell.setNumberFormat('@');
                    cell.setValue(replacementUid);
                    logRows[i][6] = replacementUid;
                    report.repairs.manualOrMissingRfidFixed += 1;
                }
            }

            const finalUid = normalizeUid_(logRows[i][6]);
            if (finalUid && !isPlaceholderManualUid_(finalUid)) {
                const zoneKey = `${runId}|${zone}|${finalUid}`;
                if (seenZoneRfid[zoneKey]) {
                    report.repairs.duplicateRfidInSameZone.push({
                        slotKey,
                        duplicateOf: seenZoneRfid[zoneKey],
                        rfid: finalUid
                    });
                } else {
                    seenZoneRfid[zoneKey] = slotKey;
                }

                const runRfidKey = `${runId}|${finalUid}`;
                if (!seenRunRfidZones[runRfidKey]) seenRunRfidZones[runRfidKey] = [];
                seenRunRfidZones[runRfidKey].push({ slotKey, zone, status });
            }

            if (status === 'CLEAR' || status === 'TIMEOUT') {
                const isTimeout = status === 'TIMEOUT';
                const scored = scoreZone_(cfg, zone, elapsedSec, isTimeout);
                const curBase = Number(logRows[i][10]) || 0;
                const curBonus = Number(logRows[i][11]) || 0;
                if (curBase !== scored.basePts || curBonus !== scored.bonusPts) {
                    report.issues.push(
                        `ZoneLogs ${slotKey}: skor ${curBase}+${curBonus} != ${scored.basePts}+${scored.bonusPts}`
                    );
                    if (!opts.dryRun && opts.fixScores) {
                        logSh.getRange(i + 1, 11, 1, 2).setValues([[scored.basePts, scored.bonusPts]]);
                        report.repairs.scoresFixed += 1;
                    }
                }
            }
        }

        Object.keys(seenRunRfidZones).forEach(k => {
            const entries = seenRunRfidZones[k];
            const distinctZones = new Set(entries.map(e => e.zone));
            if (distinctZones.size > 1) {
                report.repairs.crossZoneSameRfid.push({ key: k, entries });
            }
        });
    }

    if (!opts.dryRun) {
        recalculateAll();
        report.repairs.recalculated = true;
    }

    Logger.log(JSON.stringify(report, null, 2));
    return report;
}

function closePendingSlotsForRun(runId, defaultStatus) {
    const targetRunId = String(runId || '').trim().toUpperCase();
    const finalStatus = String(defaultStatus || 'TIMEOUT').trim().toUpperCase();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSh = ss.getSheetByName('ZoneLogs');
    if (!logSh || logSh.getLastRow() < 2) return { updated: 0 };

    const cfg = getConfig_();
    const logRows = logSh.getDataRange().getValues();
    const nowIso = new Date().toISOString();
    let updated = 0;

    for (let i = 1; i < logRows.length; i++) {
        const rId = String(logRows[i][1] || '').trim().toUpperCase();
        const status = String(logRows[i][9] || 'PENDING').trim().toUpperCase();
        if (rId !== targetRunId || status !== 'PENDING') continue; // EXCLUDED dilewati

        const zone = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
        const elapsedSec = getZoneTimeoutSec_(cfg, zone);
        const isTimeout = finalStatus === 'TIMEOUT';
        const scored = scoreZone_(cfg, zone, elapsedSec, isTimeout);
        const rfidVal = resolveSlotRfidForForce_(ss, logRows, i, {});

        const cell = logSh.getRange(i + 1, 7, 1, 1);
        cell.setNumberFormat('@');
        logSh.getRange(i + 1, 7, 1, 8).setValues([[
            rfidVal, nowIso, elapsedSec, isTimeout ? 'TIMEOUT' : 'CLEAR',
            scored.basePts, scored.bonusPts, 'AUTO_CLOSE', nowIso
        ]]);
        logRows[i][6] = rfidVal;
        logRows[i][9] = isTimeout ? 'TIMEOUT' : 'CLEAR';
        updated += 1;
    }

    recalculateAll();
    return { runId: targetRunId, updated, status: finalStatus };
}

function closeUlarAPendingTimeout() {
    return closePendingSlotsForRun('ULAR-A', 'TIMEOUT');
}

function resetDrawOrder_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('DrawOrder');
    if (!sheet) {
        throw new Error('Sheet "DrawOrder" tidak ditemukan');
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
        sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }

    return { reset: true, drawOrder: [] };
}

function getPlayerLogs_(payload) {
    const data = payload || {};
    const inputRfid = normalizeUid_(data.rfidId || data.rfidUid || data.rfid);
    const inputPid = String(data.playerId || data.playerNo || '').trim().toUpperCase();
    const inputTeam = normalizeTeam_(data.team);

    if (!inputRfid && !inputPid) {
        throw new Error('Player ID atau RFID ID wajib diisi.');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const partSh = ss.getSheetByName('Participants');
    if (!partSh || partSh.getLastRow() < 2) {
        throw new Error('Sheet Participants kosong.');
    }

    // 1. Cari profil pemain di Participants (wajib cocok tim jika pakai playerId)
    const partRows = partSh.getDataRange().getValues().slice(1);
    let player = null;

    for (let i = partRows.length - 1; i >= 0; i--) {
        const uid = normalizeUid_(partRows[i][0]);
        const playerNo = String(partRows[i][1] || '').trim().toUpperCase();
        const name = String(partRows[i][2] || '').trim();
        const team = normalizeTeam_(partRows[i][3]) || String(partRows[i][3] || '').trim().toLowerCase();
        const squad = normalizeSquad_(partRows[i][4]);
        const status = String(partRows[i][5] || 'ACTIVE').trim().toUpperCase();

        if (status === 'REPLACED') continue;

        const matchRfid = inputRfid && uid === inputRfid;
        const matchPid = inputPid && playerNo === inputPid && (!inputTeam || team === inputTeam);
        if (matchRfid || matchPid) {
            player = { rfidId: uid, playerId: playerNo, playerName: name, team, squad };
            break;
        }
    }

    if (!player) {
        if (inputRfid) throw new Error('Gelang belum terdaftar.');
        throw new Error(
            inputTeam
                ? `Player ID "${inputPid}" untuk tim "${inputTeam}" tidak ditemukan.`
                : `Player ID "${inputPid}" tidak ditemukan.`
        );
    }

    // 2. Mapping team v2 -> class warna kartu Portal
    const TEAM_TO_CARD = {
        macan: 'tiger',
        ular: 'cobra',
        harimau: 'leopard',
        buaya: 'crocodile'
    };

    // 3. Mapping zone v2 -> kode CP Portal (urut Z1_POWER -> Z2_RESPECT -> Z3_TRUST)
    const ZONE_TO_CP = {
        Z1_POWER: 'CP1',
        Z2_RESPECT: 'CP2',
        Z3_TRUST: 'CP3'
    };
    const CP_ORDER = { CP1: 1, CP2: 2, CP3: 3 };

    const logSh = ss.getSheetByName('ZoneLogs');
    const logs = [];
    let totalPoints = 0;

    if (logSh && logSh.getLastRow() >= 2) {
        const logRows = logSh.getDataRange().getValues().slice(1);
        const matchPidNum = player.playerId.match(/^(A|B)[\s_-]*0*(\d+)$/);
        const expectedSquad = matchPidNum ? matchPidNum[1] : player.squad;
        const expectedSlotNum = matchPidNum ? Number(matchPidNum[2]) : 0;

        for (let i = 0; i < logRows.length; i++) {
            const r = logRows[i];
            const slotKey = String(r[0] || '').trim().toUpperCase();
            const rUid = normalizeUid_(r[6]);
            const rTeam = normalizeTeam_(r[2]);
            const rSquad = normalizeSquad_(r[3]);
            const rZone = normalizeZone_(r[4]);
            const rStatus = String(r[9] || 'PENDING').trim().toUpperCase();

            if (rStatus === 'EXCLUDED') continue;
            if (rTeam !== player.team) continue;

            const slotMatch = slotKey.match(/_P0?(\d+)$/i);
            const rSlotNum = slotMatch ? Number(slotMatch[1]) : 0;

            const byUid = player.rfidId && rUid === player.rfidId;
            const bySlot = !player.rfidId && expectedSlotNum > 0 && rSquad === expectedSquad && rSlotNum === expectedSlotNum;
            if (!byUid && !bySlot) continue;

            const cp = ZONE_TO_CP[rZone] || rZone;
            const elapsedSec = r[8] === '' ? null : Number(r[8]);
            const basePts = Number(r[10]) || 0;
            const bonusPts = Number(r[11]) || 0;
            const pts = basePts + bonusPts;

            totalPoints += pts;

            let mappedStatus = 'PENDING';
            if (rStatus === 'CLEAR') mappedStatus = 'PASSED';
            else if (rStatus === 'TIMEOUT') mappedStatus = 'FAILED';

            logs.push({
                session: rSquad === 'B' ? 'S2' : 'S1',
                checkpoint: cp,
                zone: rZone,
                status: mappedStatus,
                durationSec: elapsedSec,
                points: pts,
                basePts: basePts,
                bonusPts: bonusPts,
                finishTime: r[7] || ''
            });
        }
    }

    logs.sort((a, b) => (CP_ORDER[a.checkpoint] || 99) - (CP_ORDER[b.checkpoint] || 99));

    return {
        session: player.squad === 'B' ? 'S2' : 'S1',
        totalPoints,
        player: {
            rfidId: player.rfidId,
            team: TEAM_TO_CARD[player.team] || player.team,
            playerId: player.playerId || player.rfidId,
            playerName: player.playerName || 'WARRIOR'
        },
        logs
    };
}

function updateConfig_(input) {
    const src = input && typeof input === 'object' ? input : {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const updated = {};

    Object.keys(CONFIG_META_).forEach(key => {
        if (!(key in src) || src[key] === '' || src[key] === null || src[key] === undefined) return;
        const val = Number(src[key]);
        const meta = CONFIG_META_[key];
        if (!Number.isFinite(val) || val < meta.min || val > meta.max) {
            throw new Error(`Nilai ${key} tidak valid (${meta.min}..${meta.max}).`);
        }
        upsertConfigKey_(ss, key, val, meta.desc);
        updated[key] = val;
    });

    if (!Object.keys(updated).length) {
        throw new Error('Tidak ada key Config yang dikirim untuk diupdate.');
    }

    const recalc = recalculateAll();
    return {
        updated,
        config: getConfig_(),
        recalculatedAt: recalc.updatedAt
    };
}
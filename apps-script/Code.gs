/*
- NITI Warrior v2 - Google Apps Script Backend
- Supports:
- - 4 teams: macan, buaya, ular, harimau
- - 2 squads per team: A, B (+ CADANGAN swap)
- - 3 zones: Z1_POWER, Z2_RESPECT, Z3_TRUST
- - Pre-seeded 240 ZoneLogs slots (safe for manual GSheet force-fill)
- - Anti double-tap per (run_id, zone, rfid_uid) with leading zeros preserved
- - Cumulative zone timeout gates (15 / 30 / 45 min) & auto-stop at 45 min / full slots
- - Global-time bonus cutoffs (<5m Z1, <10m Z2, <15m Z3)
- - Recalculable TeamPenalties (-100 per zone per squad once, termasuk PENDING saat STOPPED/FINISHED)
- - AVG & fastestTeam dihitung hanya dari Z3_TRUST
- - Roulette turn order 1-4 (auto-assign 4th team)
- - Force-finish RFID resolution: reuse existing slot RFID across zones/Participants, or FRC-... fallback
 */

const TEAMS = ['macan', 'buaya', 'ular', 'harimau'];
const SQUADS = ['A', 'B'];
const ZONES = ['Z1_POWER', 'Z2_RESPECT', 'Z3_TRUST'];
const SLOTS_PER_SQUAD = 10;

const DEFAULT_CONFIG = {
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

const TEAM_SLOT_BASE = {
    macan: 0,
    buaya: 20,
    ular: 40,
    harimau: 60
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
    seedZoneLogs240_(ss);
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
        POINTS_ZONE_CLEAR: 'Base points for clearing a zone before timeout',
        POINTS_ZONE_BONUS: 'Extra points for beating zone time cutoff',
        BONUS_CUTOFF_Z1_MIN: 'Zona Power cutoff (minutes)',
        BONUS_CUTOFF_Z2_MIN: 'Zona Respect cutoff (minutes)',
        BONUS_CUTOFF_Z3_MIN: 'Zona Trust cutoff (minutes)',
        TIMEOUT_ZONE_MIN: 'Per-zone timeout (minutes)',
        TIMEOUT_GLOBAL_MIN: 'Global run max duration (minutes)',
        PENALTY_ZONE_TIMEOUT: 'Penalty per zone per squad if any player times out',
        POINTS_TEAM_AVG_WINNER: 'Bonus for fastest 20-player average time'
    };
    const rows = [];
    Object.keys(DEFAULT_CONFIG).forEach(k => {
        if (!existing.has(k)) rows.push([k, DEFAULT_CONFIG[k], desc[k] || '']);
    });
    if (rows.length) {
        sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
    }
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
    const base = Number(TEAM_SLOT_BASE[team] || 0);
    return `${String(team || '').toUpperCase()} ${String(squad || '').toUpperCase()}-${base + Number(slotNum)}`;
}

function seedZoneLogs240_(ss) {
    const sh = ss.getSheetByName('ZoneLogs');
    const existing = new Set(sh.getDataRange().getValues().slice(1).map(r => String(r[0] || '').trim()));
    const now = new Date().toISOString();
    const rows = [];

    TEAMS.forEach(team => {
        SQUADS.forEach(squad => {
            const runId = `${team.toUpperCase()}-${squad}`;
            const offset = squad === 'A' ? 0 : 10;
            ZONES.forEach(zone => {
                for (let i = 1; i <= SLOTS_PER_SQUAD; i++) {
                    const slotNum = offset + i;
                    const slotKey = `${runId}_${zone}_P${String(slotNum).padStart(2, '0')}`;
                    if (!existing.has(slotKey)) {
                        rows.push([
                            slotKey, runId, team, squad, zone, formatSlotLabel_(team, squad, slotNum),
                            '', '', '', 'PENDING', 0, 0, '', now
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
    }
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

// [UPDATE] Tambah action recalculateAll, closePendingRun, dan repairSheet untuk dipicu dari control.html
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
    const sh = ss.getSheetByName('Participants');
    if (!sh) return '';
    const rows = sh.getDataRange().getValues().slice(1);
    const targetNo = String(slotNum || '').trim();
    for (let i = 0; i < rows.length; i++) {
        const uid = normalizeUid_(rows[i][0]);
        const pNo = String(rows[i][1] || '').trim();
        const pTeam = normalizeTeam_(rows[i][3]);
        const pSquad = normalizeSquad_(rows[i][4]);
        const status = String(rows[i][5] || 'ACTIVE').trim().toUpperCase();
        if (uid && !isPlaceholderManualUid_(uid) && status !== 'REPLACED' &&
            pTeam === team && pSquad === squad && targetNo && pNo === targetNo) {
            return uid;
        }
    }
    return '';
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

    // Kumpulkan semua UID yang sudah dipakai di (runId, currentZone) agar tidak duplikat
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

    // Prioritas 1: Pakai UID dari Z1_POWER (atau zona lain di slot yang sama) jika belum dipakai di zona ini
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

    // Prioritas 2: Cari dari Participants jika belum dipakai di zona ini
    const participantUid = findParticipantRfidForSlot_(ss, team, squad, slotNum);
    if (participantUid && !usedInZone.has(participantUid)) return participantUid;

    // Prioritas 3: Fallback aman tanpa duplikat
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
        if (st !== 'PENDING') continue;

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
    if (!runMeta || runMeta.status !== 'RUNNING') return false;

    const logSh = ss.getSheetByName('ZoneLogs');
    const rows = logSh.getDataRange().getValues().slice(1)
        .filter(r => String(r[1]).trim() === runId);

    const allFilled = rows.length > 0 && rows.every(r => normalizeUid_(r[6]) !== '');
    const overGlobal = runMeta.startTime &&
        ((Date.now() - runMeta.startTime.getTime()) / 1000) >= cfg.TIMEOUT_GLOBAL_MIN * 60;

    if (allFilled || overGlobal) {
        const nowIso = new Date().toISOString();
        ss.getSheetByName('GameRuns').getRange(runMeta.rowNumber, 4, 1, 5)
            .setValues([['FINISHED', runMeta.startTime ? runMeta.startTime.toISOString() : nowIso, nowIso, false, nowIso]]);
        finalizeStoppedRunSlots_(ss, runId, cfg);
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
    for (let i = 1; i < logRows.length; i++) {
        if (String(logRows[i][1]).trim() === runId) {
            const rng = logSh.getRange(i + 1, 7, 1, 8);
            rng.setNumberFormat('@');
            rng.setValues([['', '', '', 'PENDING', 0, 0, '', nowIso]]);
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
    // Tolak timestamp yang terlalu jauh di masa depan (> 5 menit) agar tidak merusak durasi
    if (d.getTime() - fallbackDate.getTime() > 5 * 60 * 1000) return fallbackDate;
    return d;
}

function findZ1SlotIndexForUid_(logRows, runId, rfidUid) {
    const target = normalizeUid_(rfidUid);
    const targetRun = String(runId || '').trim().toUpperCase();
    if (!target || !targetRun) return '';
    for (let i = 1; i < logRows.length; i++) {
        const rRun = String(logRows[i][1] || '').trim().toUpperCase();
        const rZone = normalizeZone_(logRows[i][4]) || String(logRows[i][4] || '').trim().toUpperCase();
        if (rRun === targetRun && rZone === 'Z1_POWER' && normalizeUid_(logRows[i][6]) === target) {
            const m = String(logRows[i][0] || '').trim().match(/_(P\d+)$/i);
            return m ? m[1].toUpperCase() : '';
        }
    }
    return '';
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
        throw new Error(`Run ${runId} sudah berakhir (batas 45 menit / slot penuh).`);
    }

    const logSh = ss.getSheetByName('ZoneLogs');
    const data = logSh.getDataRange().getValues();

    // Anti double-tap per (run_id, zone, rfid_uid)
    for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]) === runId && String(data[i][4]) === zone && normalizeUid_(data[i][6]) === rfidUid) {
            const rowTeam = normalizeTeam_(data[i][2]) || team;
            const rowSquad = normalizeSquad_(data[i][3]) || squad;
            return {
                duplicate: true,
                playerId: rfidUid,
                slotKey: data[i][0],
                slotLabel: data[i][5] || formatSlotLabel_(rowTeam, rowSquad, i),
                team: rowTeam,
                squad: rowSquad,
                status: data[i][9],
                elapsedMs: (Number(data[i][8]) || 0) * 1000
            };
        }
    }

    let targetRow = -1;
    let tapSource = payload.source || 'RFID';

    // Prioritas 1: Untuk Z2 & Z3, ikut indeks slot (P01..P20) milik UID ini di Z1_POWER
    if (zone !== 'Z1_POWER') {
        const z1SlotSuffix = findZ1SlotIndexForUid_(data, runId, rfidUid);
        if (z1SlotSuffix) {
            for (let i = 1; i < data.length; i++) {
                const rRun = String(data[i][1] || '').trim().toUpperCase();
                const rZone = normalizeZone_(data[i][4]) || String(data[i][4] || '').trim().toUpperCase();
                const matchesSlot = String(data[i][0] || '').trim().toUpperCase().endsWith(`_${z1SlotSuffix}`);
                if (rRun === String(runId).trim().toUpperCase() && rZone === zone && matchesSlot && !normalizeUid_(data[i][6])) {
                    targetRow = i + 1;
                    break;
                }
            }
        } else {
            tapSource = 'RFID_UNANCHORED';
        }
    }

    // Prioritas 2 (Z1_POWER atau fallback): isi baris kosong pertama di zona ini
    if (targetRow === -1) {
        for (let i = 1; i < data.length; i++) {
            if (String(data[i][1]) === runId && String(data[i][4]) === zone && !normalizeUid_(data[i][6])) {
                targetRow = i + 1;
                break;
            }
        }
    }
    if (targetRow === -1) throw new Error(`All slots filled for ${runId} ${zone}.`);

    const timeoutSec = getZoneTimeoutSec_(cfg, zone);
    const isTimeout = globalElapsedSec > timeoutSec;
    const finalElapsed = isTimeout ? Math.max(globalElapsedSec, timeoutSec) : globalElapsedSec;

    const scored = scoreZone_(cfg, zone, globalElapsedSec, isTimeout);
    const cell = logSh.getRange(targetRow, 7, 1, 1);
    cell.setNumberFormat('@');
    logSh.getRange(targetRow, 7, 1, 8).setValues([[
        rfidUid, tapTime.toISOString(), finalElapsed, isTimeout ? 'TIMEOUT' : 'CLEAR',
        scored.basePts, scored.bonusPts, tapSource, serverNow.toISOString()
    ]]);

    checkAutoStopRun_(ss, runId, cfg);
    recalculateAll();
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

    let slotKey = String(payload.slotKey || '').trim();
    if (!slotKey) {
        const team = normalizeTeam_(payload.team);
        const squad = normalizeSquad_(payload.squad) || 'A';
        const zone = normalizeZone_(payload.zone || payload.checkpoint);
        const slotNum = Number(String(payload.rfidId || payload.rfidUid || '').replace(/\D+/g, '')) || 1;
        const runId = `${team.toUpperCase()}-${squad}`;
        slotKey = `${runId}_${zone}_P${String(slotNum).padStart(2, '0')}`;
    }

    for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === slotKey) {
            const runId = String(data[i][1]);
            const zone = normalizeZone_(data[i][4]) || String(data[i][4]);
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
            const rfidVal = resolveSlotRfidForForce_(ss, data, i, payload);

            const cell = logSh.getRange(i + 1, 7, 1, 1);
            cell.setNumberFormat('@');
            logSh.getRange(i + 1, 7, 1, 8).setValues([[
                rfidVal, eventIso, elapsedSec, isTimeout ? 'TIMEOUT' : 'CLEAR',
                scored.basePts, scored.bonusPts, 'MANUAL', eventIso
            ]]);

            checkAutoStopRun_(ss, runId, cfg);
            recalculateAll();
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
    }
    throw new Error(`Slot not found: ${slotKey}`);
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

// [UPDATE] Penalti zona termasuk PENDING pada STOPPED/FINISHED; AVG & fastestTeam hanya dari Z3_TRUST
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
    const teamStats = {};
    const scoreUpdates = [];

    TEAMS.forEach(t => {
        teamStats[t] = { squadA: 0, squadB: 0, penalty: 0 };
    });

    for (let i = 1; i < logRows.length; i++) {
        const [slotKeyRaw, runIdRaw, teamRaw, squadRaw, zoneRaw, , rfidUid, , elapsedRaw, statusRaw, curBase, curBonus] = logRows[i];
        const runId = String(runIdRaw || '').trim().toUpperCase();
        const team = normalizeTeam_(teamRaw);
        const squad = normalizeSquad_(squadRaw);
        const zone = normalizeZone_(zoneRaw);

        let nextBase = Number(curBase) || 0;
        let nextBonus = Number(curBonus) || 0;

        if (team && teamStats[team] && zone) {
            const status = String(statusRaw || 'PENDING').trim().toUpperCase();
            const isTimeout = status === 'TIMEOUT';
            const hasUid = Boolean(normalizeUid_(rfidUid));
            const elapsedSec = elapsedRaw === '' ? 0 : Number(elapsedRaw) || 0;

            if (isTimeout || (stoppedRuns.has(runId) && status === 'PENDING')) {
                zoneTimeoutRuns.add(`${runId}_${zone}`);
            }

            if (zone === 'Z3_TRUST' && status === 'CLEAR' && hasUid) {
                const m = String(slotKeyRaw || '').match(/_P0?(\d+)$/i);
                if (m && squad) {
                    z3FinishSec[`${team}|${squad}|${Number(m[1])}`] = elapsedSec;
                }
            }

            if (hasUid) {
                const scored = scoreZone_(cfg, zone, elapsedSec, isTimeout);
                nextBase = scored.basePts;
                nextBonus = scored.bonusPts;

                const pts = nextBase + nextBonus;
                if (squad === 'A') teamStats[team].squadA += pts;
                if (squad === 'B') teamStats[team].squadB += pts;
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
        let totalSlots = 0;
        let clearedCount = 0;

        SQUADS.forEach(sq => {
            const offset = sq === 'A' ? 0 : 10;
            for (let s = 1; s <= SLOTS_PER_SQUAD; s++) {
                const slotNum = offset + s;
                const key = `${t}|${sq}|${slotNum}`;
                if (z3FinishSec[key] !== undefined) {
                    sumZ3 += z3FinishSec[key];
                    clearedCount += 1;
                } else {
                    sumZ3 += globalTimeoutSec;
                }
                totalSlots += 1;
            }
        });

        const avgSec = totalSlots ? Math.round(sumZ3 / totalSlots) : 0;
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

        players.push({
            playerId: playerNo || rfidUid || name,
            playerName: name,
            slotLabel: formatSlotLabel_(team, squad, playerNo || 1),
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
        if (rId !== targetRunId || status !== 'PENDING') continue;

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

// force update
function closeUlarAPendingTimeout() {
    return closePendingSlotsForRun('ULAR-A', 'TIMEOUT');
}

function resetDrawOrder_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('DrawOrder'); // sesuaikan nama sheet jika berbeda
    if (!sheet) {
        throw new Error('Sheet "DrawOrder" tidak ditemukan');
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
        // Hapus semua baris data, tapi biarkan baris 1 (header) tetap ada
        sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }

    return { reset: true, drawOrder: [] };
}
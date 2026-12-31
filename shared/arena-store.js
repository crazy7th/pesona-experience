window.ArenaStore = (() => {
    const KEY = 'niti_warrior_arena_v1';
    const API_URL = window.RFID_API_URL || '/.netlify/functions/api';

    const ZONES = [
        { id: 'power', label: 'Zona 1 · Power', cp: 1, code: 'CP1' },
        { id: 'trust', label: 'Zona 2 · Trust', cp: 2, code: 'CP2' },
        { id: 'respect', label: 'Zona 3 · Respect', cp: 3, code: 'CP3' }
    ];

    const TEAMS = [
        { id: 'tiger', label: 'Macan · Merah', name: 'TIGER', prefix: 'Macan', color: '#ef4444' },
        { id: 'leopard', label: 'Harimau · Kuning', name: 'LEOPARD', prefix: 'Harimau', color: '#d97706' },
        { id: 'cobra', label: 'Ular · Biru', name: 'COBRA', prefix: 'Ular', color: '#2563eb' },
        { id: 'crocodile', label: 'Buaya · Hijau', name: 'CROCODILE', prefix: 'Buaya', color: '#059669' }
    ];

    const SLOT_RANGES = {
        tiger: { A: 0, B: 10 },
        leopard: { A: 20, B: 30 },
        cobra: { A: 40, B: 50 },
        crocodile: { A: 60, B: 70 }
    };

    const TEAM_ALIASES = {
        macan: 'tiger', merah: 'tiger', tiger: 'tiger',
        harimau: 'leopard', kuning: 'leopard', leopard: 'leopard',
        ular: 'cobra', biru: 'cobra', cobra: 'cobra',
        buaya: 'crocodile', hijau: 'crocodile', crocodile: 'crocodile'
    };

    const seed = () => ({
        runs: {},
        finishes: []
    });

    function normalizeTeam(raw) {
        const k = String(raw || '').trim().toLowerCase();
        return TEAM_ALIASES[k] || 'tiger';
    }

    function normalizeBatch(raw) {
        const b = String(raw || '').trim().toUpperCase();
        if (b === 'S2' || b === '2' || b === 'B') return 'B';
        return 'A';
    }

    function slotNumber(team, batch, slotIndex = 1) {
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const idx = Math.max(1, Math.min(10, Number(slotIndex) || 1));
        const base = (SLOT_RANGES[t] && SLOT_RANGES[t][b]) || 0;
        return base + idx;
    }

    function formatAnonPlayer(team, batch, slotIndex = 1) {
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const meta = TEAMS.find(x => x.id === t) || TEAMS[0];
        const num = slotNumber(t, b, slotIndex);
        return `${meta.prefix}-${b} ${num}`;
    }

    function buildAnonRoster(team, batch, count = 10) {
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const list = [];
        for (let i = 1; i <= count; i++) {
            const num = slotNumber(t, b, i);
            list.push({
                playerId: String(num),
                playerName: formatAnonPlayer(t, b, i),
                queueOrder: i,
                team: t,
                batch: b,
                session: b === 'B' ? 'S2' : 'S1'
            });
        }
        return list;
    }

    function load() {
        try {
            const parsed = JSON.parse(localStorage.getItem(KEY) || 'null');
            return parsed && parsed.runs ? parsed : seed();
        } catch (_) {
            return seed();
        }
    }

    function save(state) {
        localStorage.setItem(KEY, JSON.stringify(state));
        window.dispatchEvent(new CustomEvent('arena:updated', { detail: state }));
    }

    function runKey(zone, team, batch) {
        return `${zone}:${normalizeTeam(team)}:${normalizeBatch(batch)}`;
    }

    function getRun(zone, team, batch) {
        const s = load();
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        return s.runs[runKey(zone, t, b)] || {
            runId: null, zone, team: t, batch: b, status: 'IDLE', startedAt: null, endedAt: null
        };
    }

    async function syncApi(action, payload) {
        try {
            await fetch(API_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ action, payload })
            });
        } catch (_) { }
    }

    function startRun(zone, team, batch) {
        const s = load();
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const run = {
            runId: `RUN-${zone.toUpperCase()}-${t.toUpperCase()}-${b}-${Date.now().toString(36)}`,
            zone, team: t, batch: b,
            status: 'RUNNING',
            startedAt: Date.now(),
            endedAt: null
        };
        s.runs[runKey(zone, t, b)] = run;
        save(s);
        syncApi('startRun', run);
        return run;
    }

    function finishRun(zone, team, batch) {
        const s = load();
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const k = runKey(zone, t, b);
        const cur = s.runs[k];
        if (!cur) return null;
        cur.status = 'FINISHED';
        cur.endedAt = Date.now();
        s.runs[k] = cur;
        save(s);
        syncApi('finishRun', cur);
        return cur;
    }

    function resolveAnonLabel(team, batch, rfid, playerName) {
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const cleanId = String(rfid || '').trim().toUpperCase();
        const numMatch = cleanId.match(/\d+/);
        if (numMatch) {
            const n = Number(numMatch[0]);
            const meta = TEAMS.find(x => x.id === t) || TEAMS[0];
            const range = SLOT_RANGES[t];
            const inferredBatch = (n >= range.B + 1 && n <= range.B + 10) ? 'B'
                : (n >= range.A + 1 && n <= range.A + 10) ? 'A' : b;
            return `${meta.prefix}-${inferredBatch} ${n}`;
        }
        if (playerName && /^(Macan|Harimau|Ular|Buaya)-(A|B)\s+\d+$/i.test(playerName.trim())) {
            return playerName.trim();
        }
        return formatAnonPlayer(t, b, 1);
    }

    function recordFinish({ zone, team, batch, rfid, playerName, forcedByAdmin = false, status = 'DONE' }) {
        const s = load();
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        const run = s.runs[runKey(zone, t, b)];
        if (!forcedByAdmin && (!run || run.status !== 'RUNNING')) {
            return { ok: false, reason: 'RUN_NOT_STARTED' };
        }

        const cleanRfid = String(rfid || '').trim().toUpperCase();
        const existing = s.finishes.find(
            f => f.zone === zone && f.team === t && f.batch === b && f.rfid === cleanRfid
        );
        if (existing && !forcedByAdmin) {
            return { ok: false, reason: 'DUPLICATE_RFID', existing };
        }

        const now = Date.now();
        const elapsedMs = run && run.startedAt ? Math.max(0, now - run.startedAt) : 0;
        const anonName = resolveAnonLabel(t, b, cleanRfid, playerName);

        const entry = {
            id: `FIN-${now}-${Math.random().toString(36).slice(2, 6)}`,
            runId: run?.runId || 'ADMIN-OVERRIDE',
            zone, team: t, batch: b,
            rfid: cleanRfid,
            playerName: anonName,
            finishedAt: now,
            elapsedMs,
            forcedByAdmin,
            status
        };

        if (existing && forcedByAdmin) {
            Object.assign(existing, entry);
        } else {
            s.finishes.push(entry);
        }
        save(s);
        syncApi('recordFinish', entry);
        return { ok: true, entry };
    }

    function resetRun(zone, team, batch) {
        const s = load();
        const t = normalizeTeam(team);
        const b = normalizeBatch(batch);
        delete s.runs[runKey(zone, t, b)];
        s.finishes = s.finishes.filter(f => !(f.zone === zone && f.team === t && f.batch === b));
        save(s);
        syncApi('resetRun', { zone, team: t, batch: b });
    }

    function getContextFromQuery(defaults = {}) {
        const p = new URLSearchParams(location.search);
        return {
            zone: ZONES.some(z => z.id === p.get('zone')) ? p.get('zone') : (defaults.zone || 'power'),
            team: TEAMS.some(t => t.id === normalizeTeam(p.get('team')) && p.get('team')) ? normalizeTeam(p.get('team')) : (defaults.team || 'tiger'),
            batch: ['A', 'B'].includes(normalizeBatch(p.get('batch'))) && p.get('batch') ? normalizeBatch(p.get('batch')) : (defaults.batch || 'A')
        };
    }

    function setContextQuery({ zone, team, batch }) {
        const url = new URL(location.href);
        url.searchParams.set('zone', zone);
        url.searchParams.set('team', team);
        url.searchParams.set('batch', batch);
        history.replaceState(null, '', url.toString());
    }

    return {
        ZONES, TEAMS, SLOT_RANGES,
        normalizeTeam, normalizeBatch, slotNumber, formatAnonPlayer, buildAnonRoster, resolveAnonLabel,
        load, getRun, startRun, finishRun, recordFinish, resetRun,
        getContextFromQuery, setContextQuery
    };
})();
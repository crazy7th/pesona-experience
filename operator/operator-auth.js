(function (global) {
    'use strict';

    const ADMIN_ACCESS_KEY = '2787';
    const AUTH_STORAGE_KEY = 'POTW_ADMIN_AUTH_V1';
    const AUTH_META_KEY = 'POTW_ADMIN_AUTH_META_V1';
    const TTL_MS = 12 * 60 * 60 * 1000;

    function safeGet(storage, key) {
        try { return storage ? storage.getItem(key) : null; } catch (_) { return null; }
    }

    function safeSet(storage, key, val) {
        try { if (storage) storage.setItem(key, val); } catch (_) {}
    }

    function safeRemove(storage, key) {
        try { if (storage) storage.removeItem(key); } catch (_) {}
    }

    function isValidMeta(raw) {
        if (!raw) return false;
        try {
            const meta = JSON.parse(raw);
            return Boolean(meta && meta.authed === true && (!meta.exp || Date.now() < Number(meta.exp)));
        } catch (_) {
            return false;
        }
    }

    function isAuthenticated() {
        const localFlag = safeGet(global.localStorage, AUTH_STORAGE_KEY);
        const sessionFlag = safeGet(global.sessionStorage, AUTH_STORAGE_KEY);
        const localMeta = safeGet(global.localStorage, AUTH_META_KEY);

        if (localFlag === '1' || sessionFlag === '1') return true;
        if (isValidMeta(localMeta)) return true;
        return false;
    }

    function unlockWithKey(key) {
        const ok = String(key || '').trim() === ADMIN_ACCESS_KEY;
        if (!ok) return false;

        const meta = JSON.stringify({ authed: true, exp: Date.now() + TTL_MS });
        safeSet(global.localStorage, AUTH_STORAGE_KEY, '1');
        safeSet(global.localStorage, AUTH_META_KEY, meta);
        safeSet(global.sessionStorage, AUTH_STORAGE_KEY, '1');
        global.dispatchEvent(new CustomEvent('operator:auth-change', { detail: { authed: true } }));
        return true;
    }

    function lock() {
        safeRemove(global.localStorage, AUTH_STORAGE_KEY);
        safeRemove(global.localStorage, AUTH_META_KEY);
        safeRemove(global.sessionStorage, AUTH_STORAGE_KEY);
        global.dispatchEvent(new CustomEvent('operator:auth-change', { detail: { authed: false } }));
    }

    function bindSync(onChange) {
        const handleStorage = (e) => {
            if (e.key === AUTH_STORAGE_KEY || e.key === AUTH_META_KEY) {
                onChange(isAuthenticated());
            }
        };
        const handleCustom = (e) => {
            onChange(Boolean(e && e.detail && e.detail.authed));
        };
        global.addEventListener('storage', handleStorage);
        global.addEventListener('operator:auth-change', handleCustom);
        return () => {
            global.removeEventListener('storage', handleStorage);
            global.removeEventListener('operator:auth-change', handleCustom);
        };
    }

    global.OperatorAuth = {
        key: AUTH_STORAGE_KEY,
        isAuthenticated,
        unlockWithKey,
        lock,
        bindSync
    };
})(window);
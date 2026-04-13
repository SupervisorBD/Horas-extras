(() => {
  'use strict';

  const STORAGE_KEY = (window.APP_CONFIG && window.APP_CONFIG.storageKey) ? String(window.APP_CONFIG.storageKey) : 'hxe.state.v1';

  function apiBase() {
    const base = (window.APP_CONFIG && window.APP_CONFIG.apiBase) ? String(window.APP_CONFIG.apiBase).trim() : '';
    return base.replace(/\/+$/, '');
  }

  function stateUrl() {
    const explicit = (window.APP_CONFIG && window.APP_CONFIG.stateUrl) ? String(window.APP_CONFIG.stateUrl).trim() : 'data/state.json';
    return explicit || 'data/state.json';
  }

  function join(path) {
    const base = apiBase();
    return base ? `${base}${path}` : path;
  }

  function authHeaders() {
    const auth = window.HorasExtrasAuth;
    return auth && typeof auth.authHeaders === 'function' ? auth.authHeaders() : {};
  }

  function readLocalState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function writeLocalState(payload) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
      return true;
    } catch {
      return false;
    }
  }

  async function getState() {
    const base = apiBase();
    if (base) {
      const res = await fetch(join('/api/state'), { cache: 'no-store', headers: authHeaders() });
      if (!res.ok) throw new Error('No se pudo leer el estado');
      return res.json();
    }

    const stored = readLocalState();
    if (stored) return stored;

    const res = await fetch(stateUrl(), { cache: 'no-store' });
    if (!res.ok) throw new Error('No se pudo leer el estado');
    return res.json();
  }

  async function saveState(payload) {
    const base = apiBase();
    if (!base) {
      writeLocalState(payload);
      return { ok: true, local: true };
    }

    const res = await fetch(join('/api/state'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', ...authHeaders() },
      body: JSON.stringify(payload),
    });
    if (!res.ok) throw new Error('No se pudo guardar el estado');
    return res.json();
  }

  async function download(path) {
    const res = await fetch(join(path), { cache: 'no-store', headers: authHeaders() });
    if (!res.ok) throw new Error('No se pudo descargar');
    return res.blob();
  }

  window.HorasExtrasAPI = {
    apiBase,
    join,
    getState,
    saveState,
    download,
  };
})();

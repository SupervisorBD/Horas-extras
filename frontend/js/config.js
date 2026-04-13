(() => {
  'use strict';

  function detectApiBase() {
    const current = (window.APP_CONFIG && typeof window.APP_CONFIG === 'object') ? window.APP_CONFIG : {};
    const explicit = String(current.apiBase ?? window.__HORAS_EXTRAS_API_BASE__ ?? '').trim();
    return explicit ? explicit.replace(/\/+$/, '') : '';
  }

  const current = (window.APP_CONFIG && typeof window.APP_CONFIG === 'object') ? window.APP_CONFIG : {};
  const defaults = {
    appName: 'Portal de Horas Extras',
    companyName: 'PLANTA DE ARROZ',
    syncIntervalMs: 15000,
    apiBase: detectApiBase(),
    stateUrl: String(current.stateUrl || 'data/state.json').trim() || 'data/state.json',
    storageKey: String(current.storageKey || 'hxe.state.v1').trim() || 'hxe.state.v1',
  };

  const apiBase = String(current.apiBase ?? defaults.apiBase ?? '').trim().replace(/\/+$/, '');

  window.APP_CONFIG = {
    ...defaults,
    ...current,
    apiBase,
    stateUrl: String(current.stateUrl ?? defaults.stateUrl).trim() || defaults.stateUrl,
    storageKey: String(current.storageKey ?? defaults.storageKey).trim() || defaults.storageKey,
  };
})();

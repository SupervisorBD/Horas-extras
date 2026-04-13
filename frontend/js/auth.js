(() => {
  'use strict';

  const SESSION_KEY = 'hxe.session.v1';

  function apiBase() {
    const cfg = (window.APP_CONFIG && typeof window.APP_CONFIG === 'object') ? window.APP_CONFIG : {};
    return String(cfg.apiBase || '').trim().replace(/\/+$/, '');
  }

  function readSession() {
    try {
      const raw = sessionStorage.getItem(SESSION_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function writeSession(payload) {
    sessionStorage.setItem(SESSION_KEY, JSON.stringify(payload));
  }

  function clearSession() {
    sessionStorage.removeItem(SESSION_KEY);
  }

  function authHeaders() {
    const session = readSession();
    const token = session && session.token ? String(session.token) : '';
    if (!token) return {};
    return {
      Authorization: `Bearer ${token}`,
      'X-HXE-Token': token,
    };
  }

  function sessionMatchesBackend(session) {
    if (!session) return false;
    const base = apiBase();
    if (!base) return true;
    return Boolean(session.token) && String(session.apiBase || '').replace(/\/+$/, '') === base;
  }

  async function login(username, password) {
    const user = String(username || '').trim();
    const pass = String(password || '').trim();
    if (!user || !pass) return { ok: false, message: 'Completa usuario y contraseña.' };

    const base = apiBase();
    if (!base) {
      writeSession({
        user,
        displayName: user.toUpperCase(),
        role: 'Sesión local',
        at: new Date().toISOString(),
      });
      return { ok: true, mode: 'local' };
    }

    const res = await fetch(`${base}/api/login`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: user, password: pass }),
    });

    let data = null;
    try {
      data = await res.json();
    } catch {
      data = null;
    }

    if (!res.ok || !data || !data.ok || !data.token) {
      return { ok: false, message: data?.error || 'No se pudo iniciar sesión.' };
    }

    writeSession({
      user,
      displayName: user.toUpperCase(),
      role: 'Servidor',
      at: new Date().toISOString(),
      apiBase: base,
      token: data.token,
      expiresIn: data.expiresIn || 0,
    });
    return { ok: true, mode: 'server' };
  }

  function requireSession() {
    const session = readSession();
    if (!sessionMatchesBackend(session)) {
      clearSession();
      location.replace('index.html');
      return false;
    }
    return true;
  }

  function bindLoginForm() {
    const form = document.getElementById('loginForm');
    if (!form) return;

    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      const user = document.getElementById('loginUser')?.value || '';
      const pass = document.getElementById('loginPass')?.value || '';
      try {
        const result = await login(user, pass);
        if (!result.ok) {
          alert(result.message || 'Acceso no válido');
          return;
        }
        location.href = 'app.html';
      } catch (err) {
        alert(err?.message || 'No se pudo iniciar sesión.');
      }
    });

    const session = readSession();
    if (sessionMatchesBackend(session)) {
      location.replace('app.html');
    }
  }

  window.HorasExtrasAuth = {
    SESSION_KEY,
    readSession,
    writeSession,
    clearSession,
    authHeaders,
    login,
    requireSession,
    bindLoginForm,
  };

  document.addEventListener('DOMContentLoaded', () => {
    if (document.body?.dataset?.page === 'login') {
      bindLoginForm();
    } else {
      requireSession();
    }
  });
})();

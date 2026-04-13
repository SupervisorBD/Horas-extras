
(() => {
  'use strict';

  const Core = window.HorasExtrasCore;
  if (!Core) throw new Error('No se pudo cargar HorasExtrasCore.');

  const APP_CONFIG = window.APP_CONFIG || {};
  const API_BASE = String(APP_CONFIG.apiBase || '').replace(/\/+$/, '');
  const STATIC_STATE_URL = String(APP_CONFIG.stateUrl || 'data/state.json').trim() || 'data/state.json';
  const STORAGE_KEY = String(APP_CONFIG.storageKey || 'hxe.state.v1').trim() || 'hxe.state.v1';
  const API_STATE = API_BASE ? `${API_BASE}/api/state` : '';
  const API_XLSX = API_BASE ? `${API_BASE}/api/export.xlsx` : '';
  const API_PDF = API_BASE ? `${API_BASE}/api/export.pdf` : '';
  const STATE_SOURCE_URL = API_STATE || STATIC_STATE_URL;

  function authHeaders() {
    const auth = window.HorasExtrasAuth;
    return auth && typeof auth.authHeaders === 'function' ? auth.authHeaders() : {};
  }

  const els = {};
  const state = {
    version: 1,
    updated: '',
    employees: [],
    weekRecords: [],
    selectedYear: new Date().getFullYear(),
    selectedMonth: new Date().getMonth() + 1,
    selectedHalf: Core.getCurrentHalf(new Date()),
    companyName: 'PLANTA DE ARROZ',
    companyLogo: '',
    search: '',
    processFilter: '',
    showOfficialExtras: false,
    lockedPeriods: [],
    history: [],
    appearance: {
      extra25: '#eef1f4',
      extra75: '#92D050',
      extra100: '#f9e1b5',
      sunday: '#ffe2b5',
      diurna: '#ffffff',
      nocturna: '#dff4dd',
      mixta: '#ecf8ea'
    }
  };

  let draftWeek = null;
  let statusTimer = null;
  let debounceTimer = null;
  let clockTimer = null;
  let syncTimer = null;
  let lastRemoteUpdated = '';
  let employeeDraftUid = '';
  let employeeModalOpen = false;
  let weekRowEditIndex = -1;
  let payrollModalOpen = false;
  let notificationsOpen = false;
  let unreadNotifications = 0;
  let lastHistoryLength = 0;
  let payrollEmployeeUid = '';

  function resolveRowNormal(row) {
    return Core.round1(Number(row?.normal) || Core.limitForJornada(row?.jornada || row?.rawJornada || '') || 0);
  }

  function buildDefaultState() {
    return {
      version: 1,
      updated: '',
      employees: Core.normalizeEmployees(Array.isArray(window.DEFAULT_EMPLOYEES) ? window.DEFAULT_EMPLOYEES : []),
      weekRecords: [],
      selectedYear: new Date().getFullYear(),
      selectedMonth: new Date().getMonth() + 1,
      selectedHalf: Core.getCurrentHalf(new Date()),
      companyName: 'PLANTA DE ARROZ',
      companyLogo: '',
      search: '',
      processFilter: '',
      showOfficialExtras: false,
      lockedPeriods: [],
      history: [],
      appearance: {
        extra25: '#eef1f4',
        extra75: '#92D050',
        extra100: '#f9e1b5',
        sunday: '#ffe2b5',
        diurna: '#ffffff',
        nocturna: '#dff4dd',
        mixta: '#ecf8ea'
      }
    };
  }

  function readStoredState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function writeStoredState(payload) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
      return true;
    } catch {
      return false;
    }
  }

  function toTime(value) {
    const ts = Date.parse(String(value || ''));
    return Number.isFinite(ts) ? ts : 0;
  }

  function pickLatestState(a, b) {
    if (a && !b) return a;
    if (!a && b) return b;
    if (!a && !b) return null;
    const ta = toTime(a?.updated);
    const tb = toTime(b?.updated);
    if (ta === tb) return a || b;
    return ta > tb ? a : b;
  }

  async function readJson(url) {
    if (!url) return null;
    try {
      const res = await fetch(url, { cache: 'no-store', headers: authHeaders() });
      if (!res.ok) return null;
      return await res.json();
    } catch {
      return null;
    }
  }

  function downloadBlob(blob, filename) {
    const a = document.createElement('a');
    const objectUrl = URL.createObjectURL(blob);
    a.href = objectUrl;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(objectUrl), 1000);
  }

  function buildSpreadsheetHtml() {
    const title = Core.safeText(els.sheetTitle?.textContent || 'Registro oficial quincenal');
    const subtitle = Core.safeText(els.sheetSubTitle?.textContent || '');
    const period = Core.safeText(els.periodLabel?.textContent || '');
    const head = els.officialHead ? els.officialHead.innerHTML : '';
    const body = els.officialBody ? els.officialBody.innerHTML : '';
    return `<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <meta http-equiv="content-type" content="application/vnd.ms-excel; charset=utf-8">
  <title>${title}</title>
  <style>
    body{font-family:Arial,sans-serif;margin:20px;color:#111}
    h1{font-size:18px;margin:0 0 6px}
    p{margin:0 0 8px;color:#444}
    table{border-collapse:collapse;width:100%;font-size:11px}
    th,td{border:1px solid #999;padding:4px 6px;vertical-align:top}
    th{background:#f2f2f2}
  </style>
</head>
<body>
  <h1>${title}</h1>
  <p>${subtitle}</p>
  <p>${period}</p>
  <table>
    <thead>${head}</thead>
    <tbody>${body}</tbody>
  </table>
</body>
</html>`;
  }

  document.addEventListener('DOMContentLoaded', init);

  async function init() {
    cacheEls();
    fillSelectors();
    bindEvents();
    await loadState();
    hydrateState();
    renderAll();
    updateClock();
    clockTimer = setInterval(updateClock, 1000);
    startAutoSync();
    window.addEventListener('beforeprint', preparePrintLayout);
    window.addEventListener('afterprint', resetPrintLayout);
    window.addEventListener('beforeunload', () => { clearInterval(syncTimer); clearInterval(clockTimer); clearTimeout(debounceTimer); });
    setStatus('Listo para cargar una semana.', 'ok');
  }

  function cacheEls() {
    const ids = [
      'selectedYear', 'selectedMonth', 'selectedHalf', 'processFilter', 'sheetSearch', 'btnSearch',
      'btnPasteWeek', 'btnSaveState', 'btnOpenEmployees', 'btnOpenEmployeesSheet', 'btnExportXlsx', 'btnExportPdf', 'btnPrint',
      'statEmployees', 'statWeeks', 'statHours', 'statExtras', 'statusBox',
      'weekList', 'previewHead', 'previewBody', 'officialHead', 'officialBody',
      'sheetTitle', 'sheetSubTitle', 'periodLabel', 'clockBox', 'logoBox', 'logoUpload', 'btnToggleOfficialExtras', 'btnTogglePeriodLock', 'btnClearLogo',
      'historyList', 'btnNotifications', 'notificationsPopover', 'notificationsList', 'notifBadge', 'btnCloseNotifications',
      'btnOpenPayrollCalc', 'payrollModal', 'btnClosePayrollModal', 'btnClosePayrollModal2', 'btnRunPayrollCalc',
      'payrollEmployeeSearch', 'payrollEmployeeOptions', 'payrollSalary', 'payrollResult',
      'weekModal', 'btnCloseWeekModal', 'btnCloseWeekModal2', 'btnProcessWeek', 'btnResetPaste',
      'btnSaveDraft', 'weekPasteText', 'weekPreviewHead', 'weekPreviewBody', 'weekModalNote',
      'employeeModal', 'btnCloseEmployees', 'btnEmployeeNew', 'btnEmployeeSave', 'btnEmployeeDelete',
      'btnEmployeeCancel', 'employeeListHead', 'employeeListBody', 'empCode', 'empName', 'empJob',
      'empPatron', 'empProcess', 'empActive',
      'weekRowModal', 'btnCloseWeekRowModal', 'btnCloseWeekRowModal2', 'weekRowEditBody', 'btnSaveWeekRowEdit'
    ];
    ids.forEach((id) => { els[id] = document.getElementById(id); });
  }

  function bindEvents() {
    els.selectedYear.addEventListener('change', () => {
      state.selectedYear = Number(els.selectedYear.value) || state.selectedYear;
      renderAll();
      persistSoon();
    });
    els.selectedMonth.addEventListener('change', () => {
      state.selectedMonth = Number(els.selectedMonth.value) || state.selectedMonth;
      renderAll();
      persistSoon();
    });
    els.selectedHalf.addEventListener('change', () => {
      state.selectedHalf = els.selectedHalf.value || 'second';
      renderAll();
      persistSoon();
    });
    els.processFilter.addEventListener('change', () => {
      state.processFilter = els.processFilter.value || '';
      renderOfficial();
      persistSoon();
    });
    els.sheetSearch.addEventListener('input', () => {
      state.search = els.sheetSearch.value;
      renderOfficial();
    });
    els.btnSearch.addEventListener('click', () => {
      state.search = els.sheetSearch.value;
      renderOfficial();
      setStatus('Filtro aplicado.', 'ok');
    });

    let weekProcessTimer = null;
    els.weekPasteText.addEventListener('input', () => {
      clearTimeout(weekProcessTimer);
      weekProcessTimer = setTimeout(() => {
        if ((els.weekPasteText.value || '').trim()) processWeekPaste();
      }, 700);
    });

    els.btnPasteWeek.addEventListener('click', openWeekModal);
    els.btnCloseWeekModal.addEventListener('click', closeWeekModal);
    els.btnCloseWeekModal2.addEventListener('click', closeWeekModal);
    els.btnProcessWeek.addEventListener('click', processWeekPaste);
    els.btnResetPaste.addEventListener('click', resetDraftWeek);
    els.btnSaveDraft.addEventListener('click', saveDraftWeek);
    if (els.btnCloseWeekRowModal) els.btnCloseWeekRowModal.addEventListener('click', closeWeekRowModal);
    if (els.btnCloseWeekRowModal2) els.btnCloseWeekRowModal2.addEventListener('click', closeWeekRowModal);
    if (els.btnSaveWeekRowEdit) els.btnSaveWeekRowEdit.addEventListener('click', saveWeekRowEdit);

    els.btnSaveState.addEventListener('click', saveStateOnly);
    if (els.btnNotifications) els.btnNotifications.addEventListener('click', toggleNotificationsPopover);
    if (els.btnCloseNotifications) els.btnCloseNotifications.addEventListener('click', closeNotificationsPopover);
    if (els.btnOpenPayrollCalc) els.btnOpenPayrollCalc.addEventListener('click', openPayrollCalcModal);
    if (els.btnClosePayrollModal) els.btnClosePayrollModal.addEventListener('click', closePayrollCalcModal);
    if (els.btnClosePayrollModal2) els.btnClosePayrollModal2.addEventListener('click', closePayrollCalcModal);
    if (els.btnRunPayrollCalc) els.btnRunPayrollCalc.addEventListener('click', calculatePayrollAndLog);
    if (els.payrollEmployeeSearch) {
      els.payrollEmployeeSearch.addEventListener('input', () => {
        const emp = findPayrollEmployee(els.payrollEmployeeSearch.value);
        payrollEmployeeUid = emp ? emp.uid : '';
        renderPayrollCalculation();
      });
    }
    if (els.payrollSalary) {
      els.payrollSalary.addEventListener('input', renderPayrollCalculation);
    }
    els.btnExportXlsx.addEventListener('click', () => exportFile(API_XLSX, 'Horas Extras Planta de Arroz.xlsx'));
    els.btnExportPdf.addEventListener('click', () => exportFile(API_PDF, 'Horas Extras Planta de Arroz.pdf'));
    els.btnPrint.addEventListener('click', () => { renderOfficial(); window.print(); });
    els.btnToggleOfficialExtras.addEventListener('click', toggleOfficialExtras);
    if (els.btnTogglePeriodLock) els.btnTogglePeriodLock.addEventListener('click', toggleCurrentPeriodLock);
    els.btnClearLogo.addEventListener('click', clearLogo);

    els.logoBox.addEventListener('click', () => els.logoUpload.click());
    els.logoUpload.addEventListener('change', handleLogoUpload);
    els.officialBody.addEventListener('click', handleOfficialBodyClick);
    els.weekPreviewBody.addEventListener('click', handleWeekPreviewClick);

    els.btnOpenEmployees.addEventListener('click', openEmployeeModal);
    if (els.btnOpenEmployeesSheet) els.btnOpenEmployeesSheet.addEventListener('click', openEmployeeModal);
    els.btnCloseEmployees.addEventListener('click', closeEmployeeModal);
    els.btnEmployeeNew.addEventListener('click', startNewEmployee);
    els.btnEmployeeSave.addEventListener('click', saveEmployeeDraft);
    els.btnEmployeeDelete.addEventListener('click', deleteEmployeeDraft);
    els.btnEmployeeCancel.addEventListener('click', clearEmployeeDraft);

    document.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') {
        closeWeekModal();
        closeWeekRowModal();
        closeEmployeeModal();
        closePayrollCalcModal();
        closeNotificationsPopover();
      }
    });

    els.employeeListBody.addEventListener('click', (ev) => {
      const btn = ev.target.closest('button[data-action]');
      if (!btn) return;
      const uid = btn.getAttribute('data-uid');
      const action = btn.getAttribute('data-action');
      if (!uid) return;
      if (action === 'edit') editEmployee(uid);
      if (action === 'toggle') toggleEmployee(uid);
      if (action === 'delete') removeEmployee(uid);
    });
  }

  function fillSelectors() {
    const yearSelect = els.selectedYear;
    const monthSelect = els.selectedMonth;
    const currentYear = new Date().getFullYear();

    yearSelect.innerHTML = '';
    for (let y = currentYear - 2; y <= currentYear + 2; y++) {
      const opt = document.createElement('option');
      opt.value = String(y);
      opt.textContent = String(y);
      yearSelect.appendChild(opt);
    }

    monthSelect.innerHTML = '';
    const months = [
      'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
      'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
    ];
    months.forEach((m, idx) => {
      const opt = document.createElement('option');
      opt.value = String(idx + 1);
      opt.textContent = m;
      monthSelect.appendChild(opt);
    });
  }

  async function loadState() {
    const seed = buildDefaultState();
    mergeState(seed);

    const remote = await readJson(STATE_SOURCE_URL);
    const stored = readStoredState();
    const picked = pickLatestState(remote, stored);

    if (picked) {
      mergeState(picked);
      lastRemoteUpdated = String(picked.updated || '');
    } else {
      lastRemoteUpdated = String(seed.updated || '');
    }

    writeStoredState(serializeState());
  }

  function startAutoSync() {
    clearInterval(syncTimer);
    const interval = Math.max(5000, Number(APP_CONFIG.syncIntervalMs) || 15000);
    syncTimer = setInterval(() => {
      syncRemoteState().catch(() => {});
    }, interval);
  }

  function shouldPauseSync() {
    const active = document.activeElement;
    if (active && /INPUT|TEXTAREA|SELECT/.test(active.tagName)) return true;
    return employeeModalOpen;
  }

  async function syncRemoteState() {
    if (shouldPauseSync()) return;
    const payload = await readJson(STATE_SOURCE_URL);
    if (!payload) return;

    const remoteUpdated = String(payload?.updated || '');
    if (!remoteUpdated || remoteUpdated === lastRemoteUpdated) return;

    const localUpdated = String(state.updated || '');
    if (toTime(remoteUpdated) >= toTime(localUpdated)) {
      mergeState(payload);
      hydrateState();
      renderAll();
      writeStoredState(serializeState());
      setStatus('Datos sincronizados desde GitHub Pages.', 'ok');
    }
    lastRemoteUpdated = remoteUpdated;
  }

  function mergeState(payload) {
    if (!payload || typeof payload !== 'object') return;
    state.version = payload.version || 1;
    state.updated = payload.updated || '';
    lastRemoteUpdated = state.updated || lastRemoteUpdated;
    state.employees = Core.normalizeEmployees(payload.employees || window.DEFAULT_EMPLOYEES || []);
    const weeks = Array.isArray(payload.weekRecords)
      ? payload.weekRecords
      : (payload.weekRecords && typeof payload.weekRecords === 'object')
        ? Object.values(payload.weekRecords)
        : [];
    state.weekRecords = weeks;
    state.selectedYear = Number(payload.selectedYear) || state.selectedYear;
    state.selectedMonth = Number(payload.selectedMonth) || state.selectedMonth;
    state.selectedHalf = payload.selectedHalf || state.selectedHalf;
    state.companyName = payload.companyName || state.companyName;
    state.companyLogo = payload.companyLogo || '';
    state.search = payload.search || '';
    state.processFilter = payload.processFilter || '';
    state.showOfficialExtras = payload.showOfficialExtras === undefined ? !!state.showOfficialExtras : !!payload.showOfficialExtras;
    state.lockedPeriods = Array.isArray(payload.lockedPeriods) ? payload.lockedPeriods : [];
    state.history = Array.isArray(payload.history) ? payload.history : [];
    state.appearance = Object.assign({}, state.appearance, payload.appearance || {});
  }

  function hydrateState() {
    els.selectedYear.value = String(state.selectedYear);
    els.selectedMonth.value = String(state.selectedMonth);
    els.selectedHalf.value = state.selectedHalf;
    if (els.processFilter) els.processFilter.value = state.processFilter || '';
    els.sheetSearch.value = state.search || '';
    renderLogo();
    lastHistoryLength = Array.isArray(state.history) ? state.history.length : 0;
    unreadNotifications = 0;
    payrollEmployeeUid = '';
  }

  function renderAll() {
    renderLogo();
    if (els.processFilter) els.processFilter.value = state.processFilter || '';
    renderStats();
    renderWeeksList();
    renderHistory();
    syncNotificationState();
    renderNotifications();
    renderPreview();
    renderOfficial();
    renderPeriodLabel();
    if (els.btnToggleOfficialExtras) els.btnToggleOfficialExtras.textContent = state.showOfficialExtras ? 'OCULTAR EXTRAS' : 'MOSTRAR EXTRAS';
    if (els.btnTogglePeriodLock) els.btnTogglePeriodLock.textContent = isCurrentPeriodLocked() ? 'ABRIR PERIODO' : 'CERRAR PERIODO';
    if (employeeModalOpen) renderEmployees();
    if (payrollModalOpen) renderPayrollCalculation();
  }

  function renderLogo() {
    const box = els.logoBox;
    box.innerHTML = '';
    if (state.companyLogo) {
      const img = document.createElement('img');
      img.alt = 'Logo';
      img.src = state.companyLogo;
      box.appendChild(img);
    } else {
      box.textContent = state.companyName || 'PLANTA DE ARROZ';
    }
  }

  function renderStats() {
    const totals = Core.summarizeTotals({
      employees: state.employees,
      weekRecords: state.weekRecords
    });
    els.statEmployees.textContent = String(totals.employees);
    els.statWeeks.textContent = String(totals.weeks);
    els.statHours.textContent = Core.fmtNumber(totals.hours);
    els.statExtras.textContent = Core.fmtNumber(totals.extras);
  }


  function renderPeriodLabel() {
    const label = Core.getPeriodLabel(state.selectedYear, state.selectedMonth, state.selectedHalf);
    els.periodLabel.textContent = `${label}${isCurrentPeriodLocked() ? ' · CERRADO' : ''}`;
    els.sheetTitle.textContent = 'Registro oficial quincenal';
    els.sheetSubTitle.textContent = 'La tabla se arma desde la base maestra y la información semanal cargada.';
  }


  function getCurrentPeriodKey() {
    const month = String(Number(state.selectedMonth) || 0).padStart(2, '0');
    return `${Number(state.selectedYear) || 0}-${month}-${state.selectedHalf}`;
  }

  function isCurrentPeriodLocked() {
    return Array.isArray(state.lockedPeriods) && state.lockedPeriods.includes(getCurrentPeriodKey());
  }

  function pushHistory(action, detail = '') {
    const entry = {
      at: new Date().toISOString(),
      action: Core.safeText(action || ''),
      detail: Core.safeText(detail || '')
    };
    state.history = Array.isArray(state.history) ? state.history : [];
    state.history.unshift(entry);
    state.history = state.history.slice(0, 80);
    syncNotificationState();
    renderHistory();
    renderNotifications();
  }

  function renderHistory() {
    if (!els.historyList) return;
    const items = Array.isArray(state.history) ? state.history.slice(0, 12) : [];
    if (!items.length) {
      els.historyList.innerHTML = '<div class="note">Sin historial todavía.</div>';
      return;
    }
    els.historyList.innerHTML = items.map((item) => {
      const when = item.at ? new Date(item.at).toLocaleString('es-HN') : '--';
      return `<div class="history-item"><div class="when">${Core.escapeHtml(when)}</div><div class="what"><strong>${Core.escapeHtml(item.action || '')}</strong>${item.detail ? ` — ${Core.escapeHtml(item.detail)}` : ''}</div></div>`;
    }).join('');
  }

  function syncNotificationState() {
    const currentLength = Array.isArray(state.history) ? state.history.length : 0;
    if (currentLength > lastHistoryLength) {
      unreadNotifications += currentLength - lastHistoryLength;
    }
    lastHistoryLength = currentLength;
    if (els.notifBadge) els.notifBadge.textContent = String(Math.max(0, unreadNotifications));
  }

  function renderNotifications() {
    if (!els.notificationsPopover || !els.notificationsList) return;
    const items = Array.isArray(state.history) ? state.history.slice(0, 8) : [];
    if (!items.length) {
      els.notificationsList.innerHTML = '<div class="notification-empty">Sin notificaciones todavía.</div>';
    } else {
      els.notificationsList.innerHTML = items.map((item) => {
        const when = item.at ? new Date(item.at).toLocaleString('es-HN') : '--';
        return `<div class="notification-item"><div class="when">${Core.escapeHtml(when)}</div><div class="what"><strong>${Core.escapeHtml(item.action || '')}</strong>${item.detail ? ` — ${Core.escapeHtml(item.detail)}` : ''}</div></div>`;
      }).join('');
    }
    els.notificationsPopover.classList.toggle('open', notificationsOpen);
    els.notificationsPopover.setAttribute('aria-hidden', notificationsOpen ? 'false' : 'true');
    if (els.btnNotifications) els.btnNotifications.setAttribute('aria-expanded', notificationsOpen ? 'true' : 'false');
  }

  function openNotificationsPopover() {
    notificationsOpen = true;
    unreadNotifications = 0;
    lastHistoryLength = Array.isArray(state.history) ? state.history.length : 0;
    renderNotifications();
  }

  function closeNotificationsPopover() {
    notificationsOpen = false;
    renderNotifications();
  }

  function toggleNotificationsPopover() {
    if (notificationsOpen) closeNotificationsPopover();
    else openNotificationsPopover();
  }

  function preparePrintLayout() {
    const count = Math.max(1, (Core.buildOfficialRows(state).rows || []).length);
    const scale = Math.max(0.55, Math.min(1, 28 / Math.max(count, 10)));
    document.documentElement.style.setProperty('--print-scale', String(Number(scale.toFixed(2))));
  }

  function resetPrintLayout() {
    document.documentElement.style.setProperty('--print-scale', '1');
  }

  function validateDraftWeek(draft) {
    const rows = Array.isArray(draft && draft.rows) ? draft.rows : [];
    const issues = [];
    rows.forEach((row, idx) => {
      const hours = Array.isArray(row.hours) ? row.hours : [];
      if (!hours.length) issues.push(`Fila ${idx + 1}: sin horas.`);
      hours.forEach((hour, hIdx) => {
        const value = Number(hour);
        if (!Number.isFinite(value) || value < 0) issues.push(`Fila ${idx + 1}: hora inválida en día ${hIdx + 1}.`);
      });
      const total = Core.round1(hours.reduce((sum, val) => sum + (Number(val) || 0), 0));
      const normal = Core.round1(Number(row.normal) || 0);
      if (total < 0 || normal < 0) issues.push(`Fila ${idx + 1}: totales negativos.`);
    });
    return { ok: issues.length === 0, issues };
  }

  function renderWeeksList() {
    const weeks = Core.summarizeWeeks({ weekRecords: state.weekRecords });
    if (!weeks.length) {
      els.weekList.innerHTML = '<div class="note">No hay semanas cargadas todavía.</div>';
      return;
    }

    els.weekList.innerHTML = weeks.map((wk) => {
      const chips = [];
      if (wk.dates && wk.dates.length) {
        const start = wk.start || wk.dates[0];
        const end = wk.end || wk.dates[wk.dates.length - 1];
        const dateText = `${Core.shortDate(new Date(start + 'T00:00:00'))} → ${Core.shortDate(new Date(end + 'T00:00:00'))}`;
        chips.push(`<span class="chip sun">${Core.escapeHtml(dateText)}</span>`);
      }
      if (wk.jornadaLabel) {
        wk.jornadaLabel.split('/').map((s) => s.trim()).filter(Boolean).forEach((j) => {
          const cls = j.includes('NOCT') ? 'night' : j.includes('MIX') ? 'mixed' : 'day';
          chips.push(`<span class="chip ${cls}">${Core.escapeHtml(j)}</span>`);
        });
      }
      return `
        <div class="week-item">
          <div class="row1">
            <p class="title">${Core.escapeHtml(wk.label || 'Semana guardada')}</p>
            <span class="chip">${Core.escapeHtml(wk.rowsCount)} filas</span>
          </div>
          <div class="meta">Horas: ${Core.fmtNumber(wk.totalHours)} · Extras: ${Core.fmtNumber(wk.extras)}</div>
          <div class="chips">${chips.join('')}</div>
        </div>`;
    }).join('');
  }

  function summarizeQuincena() {
    const weeks = Core.summarizeWeeks({ weekRecords: state.weekRecords });
    const period = Core.periodDates(state.selectedYear, state.selectedMonth, state.selectedHalf);
    const start = period[0] ? Core.isoDate(period[0]) : '';
    const end = period[period.length - 1] ? Core.isoDate(period[period.length - 1]) : '';
    const filtered = weeks.filter((wk) => (wk.start || '') <= end && (wk.end || '') >= start);
    const totals = filtered.reduce((acc, wk) => {
      acc.weeks += 1;
      acc.hours += Number(wk.totalHours) || 0;
      acc.extra25 += Number(wk.rows.reduce((s, r) => s + (Number(r.extra25) || 0), 0));
      acc.extra75 += Number(wk.rows.reduce((s, r) => s + (Number(r.extra75) || 0), 0));
      acc.extra100 += Number(wk.rows.reduce((s, r) => s + (Number(r.extra100) || 0), 0));
      return acc;
    }, { weeks: 0, hours: 0, extra25: 0, extra75: 0, extra100: 0 });
    totals.totalExtras = totals.extra25 + totals.extra75 + totals.extra100;
    return { period, filtered, totals, start, end };
  }

  function renderPreview() {
    const info = summarizeQuincena();
    if (!info.filtered.length) {
      els.previewHead.innerHTML = '';
      els.previewBody.innerHTML = '<tr><td class="note empty-preview-note" colspan="6">Sin datos. Pega una semana para ver la vista previa limpia.</td></tr>';
      return;
    }

    els.previewHead.innerHTML = `
      <tr>
        <th>Periodo</th>
        <th>Semanas</th>
        <th class="extra-25">25%</th>
        <th class="extra-75">75%</th>
        <th class="extra-100">100%</th>
        <th>Total extras</th>
      </tr>`;
    els.previewBody.innerHTML = `
      <tr>
        <td class="label">${Core.escapeHtml(Core.getPeriodLabel(state.selectedYear, state.selectedMonth, state.selectedHalf))}</td>
        <td>${info.totals.weeks}</td>
        <td class="extra-25">${Core.fmtNumber(info.totals.extra25)}</td>
        <td class="extra-75">${Core.fmtNumber(info.totals.extra75)}</td>
        <td class="extra-100">${Core.fmtNumber(info.totals.extra100)}</td>
        <td>${Core.fmtNumber(info.totals.totalExtras)}</td>
      </tr>`;
  }


  function renderOfficial() {
    const model = Core.buildOfficialRows(state);
    const query = Core.norm(state.search || '');
    const processFilter = Core.norm(state.processFilter || '');
    const period = model.period;
    const filtered = model.rows.filter((row) => {
      if (processFilter && Core.norm(row.employee.process || '') !== processFilter) return false;
      if (!query) return true;
      const hay = [
        row.employee.code,
        row.employee.name,
        row.employee.job,
        row.employee.patron,
        row.employee.process,
        row.jornadaLabel,
        row.note
      ].join(' ');
      return Core.norm(hay).includes(query);
    });

    const scale = Math.max(0.55, Math.min(1, 28 / Math.max((model.rows || []).length || 1, 10)));
    document.documentElement.style.setProperty('--print-scale', String(Number(scale.toFixed(2))));
    renderOfficialHead(period, state.showOfficialExtras);
    renderOfficialBody(filtered, filtered, state.showOfficialExtras);
    renderPeriodLabel();
  }


function renderOfficialHead(period, showExtras) {
  const totalCols = 6 + period.length + 3 + (showExtras ? 3 : 0);
  const titleRow = `<tr><th class="top-title sticky-row-title" colspan="${totalCols}">${Core.escapeHtml(state.companyName || 'PLANTA DE ARROZ')}</th></tr>`;
  const row1 = [];
  row1.push('<tr>');
  row1.push('<th class="code fixed fixed-1 sticky-head head-gray" rowspan="2">EMPLEADO</th>');
  row1.push('<th class="name fixed fixed-2 sticky-head head-gray" rowspan="2">NOMBRE</th>');
  row1.push('<th class="job fixed fixed-3 sticky-head head-gray" rowspan="2">PUESTO DE TRABAJO</th>');
  row1.push('<th class="patron fixed fixed-4 sticky-head head-gray" rowspan="2">PATRONO</th>');
  row1.push('<th class="process fixed fixed-5 sticky-head head-gray" rowspan="2">PROCESO</th>');
  period.forEach((d) => {
    const date = new Date(d);
    const sun = date.getDay() === 0 ? ' sun-head' : '';
    row1.push(`<th class="day date-head${sun}">${Core.weekdayAbbr(date)}</th>`);
  });
  row1.push('<th class="extra sticky-head extra-25" colspan="3">HORAS EXTRAS</th>');
  row1.push('<th class="action sticky-head head-gray" rowspan="2">✎</th>');
  if (showExtras) {
    row1.push('<th class="total sticky-head" rowspan="2">TOTAL HORAS</th>');
    row1.push('<th class="total sticky-head" rowspan="2">DIFERENCIA</th>');
    row1.push('<th class="obs sticky-head" rowspan="2">OBSERVACIONES</th>');
  }
  row1.push('</tr>');

  const row2 = ['<tr>'];
  period.forEach((d) => {
    const date = new Date(d);
    const sun = date.getDay() === 0 ? ' sun-head' : '';
    row2.push(`<th class="day date-head${sun}">${Core.escapeHtml(String(date.getDate()))}</th>`);
  });
  row2.push('<th class="extra sticky-head extra-25">25%</th>');
  row2.push('<th class="extra sticky-head extra-75">75%</th>');
  row2.push('<th class="extra sticky-head extra-100">100%</th>');
  if (showExtras) {
    row2.push('<th class="total sticky-head"></th>');
    row2.push('<th class="total sticky-head"></th>');
    row2.push('<th class="obs sticky-head"></th>');
  }
  row2.push('</tr>');

  els.officialHead.innerHTML = titleRow + row1.join('') + row2.join('');
}

function renderOfficialBody(rows, allRows, showExtras) {
  if (!rows.length) {
    const colspan = 6 + Core.periodDates(state.selectedYear, state.selectedMonth, state.selectedHalf).length + 3 + (showExtras ? 3 : 0);
    els.officialBody.innerHTML = `<tr><td class="note empty-preview-note" colspan="${colspan}">No hay registros cargados en esta quincena.</td></tr>`;
    return;
  }

  const bodyRows = rows.map((row) => {
    const cells = row.days.map((day) => {
      const date = new Date(day.date + 'T00:00:00');
      const classes = [];
      if (date.getDay() === 0) classes.push('sun-cell');
      if (day.fillClass) classes.push(day.fillClass);
      const text = day.value ? Core.escapeHtml(day.value) : '';
      return `<td class="day center ${classes.join(' ')}" title="${Core.escapeHtml(day.weekLabel || '')}">${text}</td>`;
    }).join('');

    const obs = row.note || row.jornadaLabel;
    const firstCell = `
      <td class="code fixed fixed-1">
        <span class="code-text">${Core.escapeHtml(row.employee.code)}</span>
      </td>`;

    const rowCells = [
      firstCell,
      `<td class="name fixed fixed-2">${Core.escapeHtml(row.employee.name)}</td>`,
      `<td class="job fixed fixed-3">${Core.escapeHtml(row.employee.job)}</td>`,
      `<td class="patron fixed fixed-4">${Core.escapeHtml(row.employee.patron)}</td>`,
      `<td class="process fixed fixed-5">${Core.escapeHtml(row.employee.process)}</td>`,
      cells,
      `<td class="extra extra-25 right">${Core.fmtNumber(row.extra25)}</td>`,
      `<td class="extra extra-75 right">${Core.fmtNumber(row.extra75)}</td>`,
      `<td class="extra extra-100 right">${Core.fmtNumber(row.extra100)}</td>`,
    ];

    if (showExtras) {
      rowCells.push(`<td class="total right">${Core.fmtNumber(row.totalHours)}</td>`);
      rowCells.push(`<td class="total right">${Core.fmtNumber(row.difference)}</td>`);
      rowCells.push(`<td class="obs">${Core.escapeHtml(obs)}</td>`);
    }
    rowCells.push(`<td class="action center"><button class="btn soft small" type="button" data-edit-official-uid="${Core.escapeHtml(row.employee.uid || row.employee.code || row.employee.name || '')}" title="Editar semana origen">✎</button></td>`);

    return `<tr>${rowCells.join('')}</tr>`;
  });

  if (showExtras) {
    const totals = rows.reduce((acc, row) => {
      acc.totalHours += Number(row.totalHours) || 0;
      acc.extra25 += Number(row.extra25) || 0;
      acc.extra75 += Number(row.extra75) || 0;
      acc.extra100 += Number(row.extra100) || 0;
      acc.difference += Number(row.difference) || 0;
      return acc;
    }, { totalHours: 0, extra25: 0, extra75: 0, extra100: 0, difference: 0 });

    bodyRows.push(`
      <tr class="total-row">
        <td class="fixed fixed-1 label">TOTAL QUINCENA</td>
        <td class="fixed fixed-2">—</td>
        <td class="fixed fixed-3">—</td>
        <td class="fixed fixed-4">—</td>
        <td class="fixed fixed-5">—</td>
        ${rows[0].days.map(() => '<td class="day"></td>').join('')}
        <td class="extra extra-25 right">${Core.fmtNumber(totals.extra25)}</td>
        <td class="extra extra-75 right">${Core.fmtNumber(totals.extra75)}</td>
        <td class="extra extra-100 right">${Core.fmtNumber(totals.extra100)}</td>
        <td class="total right">${Core.fmtNumber(totals.totalHours)}</td>
        <td class="total right">${Core.fmtNumber(totals.difference)}</td>
        <td class="obs">Total consolidado de la quincena.</td>
        <td class="action"></td>
      </tr>`);
  }

  els.officialBody.innerHTML = bodyRows.join('');
}

function openWeekModal() {


    els.weekModal.classList.add('open');
    els.weekModal.setAttribute('aria-hidden', 'false');
    if (!els.weekPasteText.value) els.weekPasteText.focus();
  }

  function closeWeekModal() {
    els.weekModal.classList.remove('open');
    els.weekModal.setAttribute('aria-hidden', 'true');
  }

  function resetDraftWeek() {
    draftWeek = null;
    els.weekPasteText.value = '';
    renderWeekDraftPreview();
    setStatus('Pega una semana para procesarla.', 'ok');
  }

  function processWeekPaste() {
    if (isCurrentPeriodLocked()) {
      setStatus('Este periodo está cerrado. Ábrelo antes de cargar semanas.', 'error');
      return;
    }
    const text = els.weekPasteText.value || '';
    if (!text.trim()) {
      setStatus('Pega primero el bloque semanal.', 'error');
      return;
    }
    const parsed = Core.parseWeekBlock(text, state.selectedYear);
    if (parsed.error || !parsed.rows || !parsed.rows.length) {
      draftWeek = null;
      renderWeekDraftPreview();
      els.weekModalNote.textContent = parsed.error || 'No se detectaron filas válidas.';
      setStatus(parsed.error || 'No se detectaron filas válidas en el bloque.', 'error');
      return;
    }
    draftWeek = {
      ...parsed,
      rows: (parsed.rows || []).map((row) => ({
        ...row,
        dayModes: Array.isArray(row.hours) ? row.hours.map(() => 1) : [],
      }))
    };
    renderWeekDraftPreview();
    setStatus(`Semana procesada: ${parsed.label || 'lista'}.`, 'ok');
  }

  function renderWeekDraftPreview() {
    if (!draftWeek || !draftWeek.rows || !draftWeek.rows.length) {
      els.weekPreviewHead.innerHTML = '';
      els.weekPreviewBody.innerHTML = '<tr><td class="note" colspan="21">Sin datos. Pega una semana para ver la vista previa limpia.</td></tr>';
      els.weekModalNote.textContent = 'La semana procesada aparecerá aquí antes de guardarla.';
      return;
    }

    const validation = validateDraftWeek(draftWeek);

    const dates = draftWeek.dates.map((d) => new Date(d + 'T00:00:00'));
    const headTop = ['Nº', 'CÓDIGO', 'NOMBRE', 'PUESTO DE TRABAJO', 'PATRONO', 'JORNADA']
      .concat(dates.map((d) => Core.shortDate(d)))
      .concat(['TOTAL HORAS', 'HORA TURNO NORMAL', '25%', '75%', '100%', 'DIFERENCIA', 'OBSERVACIONES', '✎']);

    const headBottom = ['','','','','','']
      .concat(dates.map((d) => Core.weekdayAbbr(d)))
      .concat(['','','','','','','','']);

    const buildHead = () => `
      <tr>${headTop.map((h, i) => `<th class="${i >= 6 && i < 6 + dates.length && new Date(dates[i - 6]).getDay() === 0 ? 'sun' : ''}">${Core.escapeHtml(h)}</th>`).join('')}</tr>
      <tr>${headBottom.map((h, i) => `<th class="${i >= 6 && i < 6 + dates.length && new Date(dates[i - 6]).getDay() === 0 ? 'sun' : ''}">${Core.escapeHtml(h)}</th>`).join('')}</tr>`;

    els.weekPreviewHead.innerHTML = buildHead();

    const rows = draftWeek.rows.map((r, idx) => {
      const dayCells = r.hours.map((v, dayIdx) => {
        const d = dates[dayIdx];
        const mode = Number((r.dayModes && r.dayModes[dayIdx]) || 1);
        const isDouble = mode === 2;
        const hasValue = v > 0;
        const cls = [
          d.getDay() === 0 ? 'sun' : '',
          hasValue ? 'fill' : '',
          isDouble ? 'double-day' : ''
        ].filter(Boolean).join(' ');
        const shown = hasValue ? Core.fmtNumber(v * mode) : '';
        return `<td class="week-preview-cell ${cls} center" data-row="${idx}" data-day="${dayIdx}" data-mode="${mode}">${shown}</td>`;
      }).join('');
      const total = Core.round1((r.hours || []).reduce((sum, val, i) => sum + (Number(val) || 0) * Number((r.dayModes && r.dayModes[i]) || 1), 0));
      const normal = resolveRowNormal(r);
      const difference = Core.round1(total - normal);
      return `
        <tr>
          <td class="center">${idx + 1}</td>
          <td class="center">${Core.escapeHtml(r.code)}</td>
          <td>${Core.escapeHtml(r.name)}</td>
          <td>${Core.escapeHtml(r.job)}</td>
          <td>${Core.escapeHtml(r.patron)}</td>
          <td class="center">${Core.escapeHtml(r.jornada)}</td>
          ${dayCells}
          <td class="right">${Core.fmtNumber(total)}</td>
          <td class="right">${Core.fmtNumber(normal)}</td>
          <td class="right">${Core.fmtNumber(r.extra25)}</td>
          <td class="right">${Core.fmtNumber(r.extra75)}</td>
          <td class="right">${Core.fmtNumber(r.extra100)}</td>
          <td class="right">${Core.fmtNumber(difference)}</td>
          <td>${Core.escapeHtml(r.note)}</td>
          <td class="center"><button class="btn soft small week-row-edit-btn" type="button" data-edit-row="${idx}" title="Editar horas">✎</button></td>
        </tr>`;
    }).join('');

    els.weekPreviewBody.innerHTML = rows;
    els.weekModalNote.textContent = draftWeek.label ? `${draftWeek.label} lista para guardar.` : 'Semana procesada lista para guardar.';
  }

  function handleWeekPreviewClick(event) {
    const editBtn = event.target.closest('button[data-edit-row]');
    if (editBtn) {
      const rowIdx = Number(editBtn.getAttribute('data-edit-row'));
      openWeekRowEditor(rowIdx);
      return;
    }
    const cell = event.target.closest('td[data-row][data-day]');
    if (!cell || !draftWeek || !Array.isArray(draftWeek.rows)) return;
    const rowIdx = Number(cell.getAttribute('data-row'));
    const dayIdx = Number(cell.getAttribute('data-day'));
    const row = draftWeek.rows[rowIdx];
    if (!row || !Array.isArray(row.hours) || !row.hours[dayIdx] || Number(row.hours[dayIdx]) <= 0) return;
    const modes = Array.isArray(row.dayModes) ? row.dayModes : (row.dayModes = row.hours.map(() => 1));
    modes[dayIdx] = Number(modes[dayIdx]) === 2 ? 1 : 2;
    renderWeekDraftPreview();
  }

  function openWeekRowEditor(rowIdx) {
    if (!draftWeek || !Array.isArray(draftWeek.rows) || !draftWeek.rows[rowIdx]) return;
    weekRowEditIndex = rowIdx;
    const row = draftWeek.rows[rowIdx];
    const dates = (draftWeek.dates || []).map((d) => new Date(d + 'T00:00:00'));
    const modes = Array.isArray(row.dayModes) ? row.dayModes : (row.dayModes = (row.hours || []).map(() => 1));
    const inputs = (row.hours || []).map((v, idx) => {
      const date = dates[idx];
      const label = date ? `${Core.shortDate(date)} · ${Core.weekdayAbbr(date)}` : `Día ${idx + 1}`;
      return `
        <div class="day-edit-row">
          <div class="day-edit-label">${Core.escapeHtml(label)}</div>
          <input class="day-edit-hours" type="number" step="0.1" min="0" value="${Core.escapeHtml(String(v ?? ''))}" data-day-hour="${idx}">
          <select class="day-edit-mode" data-day-mode="${idx}">
            <option value="1"${Number(modes[idx] || 1) === 1 ? ' selected' : ''}>Normal</option>
            <option value="2"${Number(modes[idx] || 1) === 2 ? ' selected' : ''}>Doble</option>
          </select>
        </div>`;
    }).join('');
    if (els.weekRowEditBody) {
      els.weekRowEditBody.innerHTML = `
        <div class="row-edit-summary">
          <div><strong>${Core.escapeHtml(row.code || '')}</strong> · ${Core.escapeHtml(row.name || '')}</div>
          <div class="muted">${Core.escapeHtml(row.job || '')} · ${Core.escapeHtml(row.patron || '')}</div>
        </div>
        <div class="field" style="margin-top:10px">
          <label for="weekRowJornada">Jornada</label>
          <input id="weekRowJornada" type="text" value="${Core.escapeHtml(row.jornada || '')}">
        </div>
        <div class="row-edit-grid">${inputs}</div>
        <div class="field" style="margin-top:10px">
          <label for="weekRowNote">Observaciones</label>
          <textarea id="weekRowNote" class="textarea" rows="3">${Core.escapeHtml(row.note || '')}</textarea>
        </div>
      `;
    }
    if (els.weekRowModal) {
      els.weekRowModal.classList.add('open');
      els.weekRowModal.setAttribute('aria-hidden', 'false');
    }
  }

  function closeWeekRowModal() {
    weekRowEditIndex = -1;
    if (!els.weekRowModal) return;
    els.weekRowModal.classList.remove('open');
    els.weekRowModal.setAttribute('aria-hidden', 'true');
  }

  function sameEmployeeMatch(emp, row) {
    if (!emp || !row) return false;
    const codeA = Core.cleanCode(emp.code || emp.uid || '');
    const codeB = Core.cleanCode(row.code || row.employee?.code || row.uid || '');
    if (codeA && codeB && codeA === codeB) return true;
    const nameA = Core.norm(emp.name || '');
    const nameB = Core.norm(row.name || row.employee?.name || '');
    return !!(nameA && nameB && nameA === nameB);
  }

  function openOfficialRowEditor(uid) {
    if (isCurrentPeriodLocked()) {
      setStatus('Este periodo está cerrado. Ábrelo antes de editar la semana asociada.', 'error');
      return;
    }
    const official = Core.buildOfficialRows(state);
    const employee = official.rows.find((row) => {
      const code = Core.cleanCode(row.employee.code || row.employee.uid || '');
      const target = Core.cleanCode(uid || '');
      return code && target && code === target;
    }) || official.rows.find((row) => Core.norm(row.employee.name || '') === Core.norm(uid || ''));
    if (!employee) {
      setStatus('No se encontró el empleado para editar.', 'error');
      return;
    }

    const normalizedWeeks = (Array.isArray(state.weekRecords) ? state.weekRecords : [])
      .map((wk) => Core.normalizeWeekRecord(wk))
      .filter((wk) => wk && wk.rows && wk.rows.length);

    const matches = [];
    normalizedWeeks.forEach((wk) => {
      wk.rows.forEach((row, idx) => {
        if (sameEmployeeMatch(employee.employee, row)) {
          matches.push({ wk, idx });
        }
      });
    });

    if (!matches.length) {
      setStatus('No hay semana asociada a este empleado en el periodo.', 'error');
      return;
    }

    const target = [...matches].sort((a, b) => (a.wk.end || '').localeCompare(b.wk.end || '')).pop();
    draftWeek = JSON.parse(JSON.stringify(target.wk));
    draftWeek.rows = (draftWeek.rows || []).map((row) => ({
      ...row,
      dayModes: Array.isArray(row.dayModes) ? row.dayModes : (Array.isArray(row.hours) ? row.hours.map(() => 1) : [])
    }));
    renderWeekDraftPreview();
    openWeekModal();
    openWeekRowEditor(target.idx);
    setStatus(`Edición abierta para ${employee.employee.name || employee.employee.code || 'el empleado'}.`, 'ok');
  }

  function openPayrollCalcModal() {
    payrollModalOpen = true;
    if (els.payrollModal) {
      els.payrollModal.classList.add('open');
      els.payrollModal.setAttribute('aria-hidden', 'false');
    }
    renderPayrollEmployeeOptions();
    renderPayrollCalculation();
    if (els.payrollEmployeeSearch) els.payrollEmployeeSearch.focus();
  }

  function closePayrollCalcModal() {
    payrollModalOpen = false;
    if (els.payrollModal) {
      els.payrollModal.classList.remove('open');
      els.payrollModal.setAttribute('aria-hidden', 'true');
    }
  }

  function renderPayrollEmployeeOptions() {
    if (!els.payrollEmployeeOptions) return;
    const employees = [...Core.normalizeEmployees(state.employees || [])]
      .filter((emp) => emp.active !== false)
      .sort((a, b) => (Core.cleanCode(a.code) || a.name).localeCompare(Core.cleanCode(b.code) || b.name));
    els.payrollEmployeeOptions.innerHTML = employees.map((emp) => {
      const label = `${emp.code || ''} ${emp.name || ''}`.trim();
      return `<option value="${Core.escapeHtml(label)}"></option>`;
    }).join('');
  }

  function findPayrollEmployee(query) {
    const q = Core.norm(query || '');
    if (!q) return null;
    const employees = Core.normalizeEmployees(state.employees || []).filter((emp) => emp.active !== false);
    return employees.find((emp) => {
      const code = Core.cleanCode(emp.code || emp.uid || '');
      const name = Core.norm(emp.name || '');
      const label = Core.norm(`${emp.code || ''} ${emp.name || ''}`);
      return (code && Core.cleanCode(q) === code) || (name && q === name) || label.includes(q);
    }) || null;
  }

  function renderPayrollCalculation() {
    if (!els.payrollResult) return;
    const employee = findPayrollEmployee(els.payrollEmployeeSearch ? els.payrollEmployeeSearch.value : payrollEmployeeUid)
      || Core.normalizeEmployees(state.employees || []).find((emp) => emp.uid === payrollEmployeeUid)
      || null;
    if (employee) payrollEmployeeUid = employee.uid || '';

    const salary = Number(els.payrollSalary ? els.payrollSalary.value : 0) || 0;
    const official = Core.buildOfficialRows(state);
    const row = employee
      ? official.rows.find((r) => sameEmployeeMatch(employee, r.employee))
      : null;

    const hours25 = Number(row?.extra25) || 0;
    const hours75 = Number(row?.extra75) || 0;
    const hours100 = Number(row?.extra100) || 0;
    const totalHours = Core.round1(hours25 + hours75 + hours100);

    const hourly = salary > 0 ? (salary / 240) : 0;
    const amount25 = Core.round1(hours25 * hourly * 1.25);
    const amount75 = Core.round1(hours75 * hourly * 1.75);
    const amount100 = Core.round1(hours100 * hourly * 2);
    const extrasTotal = Core.round1(amount25 + amount75 + amount100);
    const totalPay = Core.round1(salary + extrasTotal);

    const money = new Intl.NumberFormat('es-HN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const fmtMoney = (v) => `L ${money.format(Number(v) || 0)}`;

    if (!employee || !salary) {
      els.payrollResult.innerHTML = '<div class="note">Selecciona un empleado y escribe el salario base para ver el cálculo.</div>';
      return;
    }

    els.payrollResult.innerHTML = `
      <div class="payroll-cards">
        <div class="payroll-card"><div class="k">Empleado</div><div class="v">${Core.escapeHtml(employee.name || employee.code || '')}</div><div class="s">${Core.escapeHtml(employee.code || '')} · ${Core.escapeHtml(employee.process || '')}</div></div>
        <div class="payroll-card"><div class="k">Salario base</div><div class="v">${fmtMoney(salary)}</div><div class="s">Valor ingresado por ti</div></div>
        <div class="payroll-card"><div class="k">Valor hora</div><div class="v">${fmtMoney(hourly)}</div><div class="s">Salario ÷ 240</div></div>
        <div class="payroll-card"><div class="k">Horas extra</div><div class="v">${Core.fmtNumber(totalHours)}</div><div class="s">25% + 75% + 100%</div></div>
      </div>
      <table class="payroll-table">
        <thead>
          <tr><th>Tramo</th><th>Horas</th><th>Factor</th><th>Monto</th></tr>
        </thead>
        <tbody>
          <tr><td>25%</td><td>${Core.fmtNumber(hours25)}</td><td>1.25</td><td>${fmtMoney(amount25)}</td></tr>
          <tr><td>75%</td><td>${Core.fmtNumber(hours75)}</td><td>1.75</td><td>${fmtMoney(amount75)}</td></tr>
          <tr><td>100%</td><td>${Core.fmtNumber(hours100)}</td><td>2.00</td><td>${fmtMoney(amount100)}</td></tr>
          <tr><th>Total extras</th><th>${Core.fmtNumber(totalHours)}</th><th>—</th><th>${fmtMoney(extrasTotal)}</th></tr>
          <tr><th>Total a pagar</th><th colspan="2">Salario + extras</th><th>${fmtMoney(totalPay)}</th></tr>
        </tbody>
      </table>
    `;

    // Vista previa: el guardado de la notificación se hace solo al ejecutar el cálculo.
  }

  function calculatePayrollAndLog() {
    renderPayrollCalculation();
    const employee = findPayrollEmployee(els.payrollEmployeeSearch ? els.payrollEmployeeSearch.value : payrollEmployeeUid)
      || Core.normalizeEmployees(state.employees || []).find((emp) => emp.uid === payrollEmployeeUid)
      || null;
    const salary = Number(els.payrollSalary ? els.payrollSalary.value : 0) || 0;
    if (!employee || !salary) return;
    const label = `${employee.code || ''} ${employee.name || ''}`.trim();
    pushHistory('Cálculo de planilla', label ? `${label} · salario ${salary}` : `salario ${salary}`);
    renderAll();
    persistSoon();
    setStatus('Cálculo de planilla registrado.', 'ok');
  }

  function closeWeekRowModal() {
    weekRowEditIndex = -1;
    if (!els.weekRowModal) return;
    els.weekRowModal.classList.remove('open');
    els.weekRowModal.setAttribute('aria-hidden', 'true');
  }

  function saveWeekRowEdit() {
    if (isCurrentPeriodLocked()) {
      setStatus('Este periodo está cerrado. Ábrelo antes de editar filas.', 'error');
      return;
    }
    if (!draftWeek || !Array.isArray(draftWeek.rows) || weekRowEditIndex < 0 || !draftWeek.rows[weekRowEditIndex]) {
      setStatus('No hay fila lista para editar.', 'error');
      return;
    }
    const row = draftWeek.rows[weekRowEditIndex];
    const hours = (row.hours || []).map((_, idx) => {
      const input = document.querySelector(`[data-day-hour="${idx}"]`);
      const value = input ? Number(input.value) : 0;
      return Core.round1(Number.isFinite(value) && value > 0 ? value : 0);
    });
    const modes = (row.hours || []).map((_, idx) => {
      const select = document.querySelector(`[data-day-mode="${idx}"]`);
      return Number(select ? select.value : 1) === 2 ? 2 : 1;
    });
    const jornada = Core.safeText(els.weekRowEditBody?.querySelector('#weekRowJornada')?.value || row.jornada || '');
    const note = Core.safeText(els.weekRowEditBody?.querySelector('#weekRowNote')?.value || row.note || '');
    const normal = resolveRowNormal({ ...row, jornada });
    const total = Core.round1(hours.reduce((sum, val, idx) => sum + (Number(val) || 0) * (Number(modes[idx]) || 1), 0));
    const bucketed = recalculateExtraBuckets(row, total, normal);
    draftWeek.rows[weekRowEditIndex] = {
      ...row,
      hours,
      dayModes: modes,
      jornada,
      note,
      normal,
      total,
      difference: Core.round1(total - normal),
      extra25: bucketed.extra25,
      extra75: bucketed.extra75,
      extra100: bucketed.extra100
    };
    renderWeekDraftPreview();
    closeWeekRowModal();
    setStatus('Fila actualizada.', 'ok');
  }

function handleOfficialBodyClick(event) {
  const officialEditBtn = event.target.closest('[data-edit-official-uid]');
  if (officialEditBtn) {
    const uid = officialEditBtn.getAttribute('data-edit-official-uid') || '';
    if (uid) openOfficialRowEditor(uid);
    return;
  }
  const button = event.target.closest('[data-edit-uid]');
  if (!button) return;
  const uid = button.getAttribute('data-edit-uid') || '';
  if (uid) openEmployeeModal(uid);
}

function toggleOfficialExtras() {
  state.showOfficialExtras = !state.showOfficialExtras;
  renderOfficial();
  persistSoon();
  if (els.btnToggleOfficialExtras) els.btnToggleOfficialExtras.textContent = state.showOfficialExtras ? 'OCULTAR EXTRAS' : 'MOSTRAR EXTRAS';
  setStatus(state.showOfficialExtras ? 'Extras visibles.' : 'Extras ocultos.', 'ok');
}

function toggleCurrentPeriodLock() {
  const key = getCurrentPeriodKey();
  state.lockedPeriods = Array.isArray(state.lockedPeriods) ? state.lockedPeriods : [];
  if (state.lockedPeriods.includes(key)) {
    state.lockedPeriods = state.lockedPeriods.filter((item) => item !== key);
    pushHistory('Periodo abierto', key);
    setStatus('Periodo abierto.', 'ok');
  } else {
    state.lockedPeriods.push(key);
    pushHistory('Periodo cerrado', key);
    setStatus('Periodo cerrado.', 'ok');
  }
  renderAll();
  persistSoon();
}

function updateClock() {
  if (!els.clockBox) return;
  const now = new Date();
  try {
    const dateFmt = new Intl.DateTimeFormat('es-HN', {
      timeZone: 'America/Tegucigalpa',
      weekday: 'long',
      day: '2-digit',
      month: 'long',
      year: 'numeric'
    });
    const timeFmt = new Intl.DateTimeFormat('es-HN', {
      timeZone: 'America/Tegucigalpa',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    });
    const dateText = dateFmt.format(now).replace(/^(\w)/, (m) => m.toUpperCase());
    els.clockBox.textContent = `${dateText} · ${timeFmt.format(now)}`;
  } catch {
    els.clockBox.textContent = now.toLocaleString();
  }
}

  async function saveDraftWeek() {
    if (isCurrentPeriodLocked()) {
      setStatus('Este periodo está cerrado. Ábrelo antes de guardar.', 'error');
      return;
    }
    if (!draftWeek || !draftWeek.rows || !draftWeek.rows.length) {
      setStatus('No hay semana procesada para guardar.', 'error');
      return;
    }

    const rows = (draftWeek.rows || []).map((row) => {
      const modes = Array.isArray(row.dayModes) ? row.dayModes : [];
      const hours = (Array.isArray(row.hours) ? row.hours : []).map((v, idx) => Core.round1((Number(v) || 0) * Number(modes[idx] || 1)));
      const normal = resolveRowNormal(row);
      const total = Core.round1(hours.reduce((sum, val) => sum + Number(val || 0), 0));
      const bucketed = recalculateExtraBuckets(row, total, normal);
      return {
        ...row,
        hours,
        normal,
        total,
        difference: Core.round1(total - normal),
        extra25: bucketed.extra25,
        extra75: bucketed.extra75,
        extra100: bucketed.extra100,
      };
    });

    const validation = validateDraftWeek({ ...draftWeek, rows });
    if (!validation.ok) {
      setStatus(`Corrige la semana antes de guardar: ${validation.issues[0]}`, 'error');
      return;
    }

    const rec = {
      key: draftWeek.key || `${draftWeek.start}-${draftWeek.end}-${Date.now()}`,
      weekNumber: draftWeek.weekNumber,
      label: draftWeek.label,
      start: draftWeek.start,
      end: draftWeek.end,
      dates: draftWeek.dates,
      rows,
      importedAt: draftWeek.importedAt || new Date().toISOString(),
      sourceTitle: draftWeek.sourceTitle || ''
    };

    const existingIdx = state.weekRecords.findIndex((wk) => wk.key === rec.key);
    if (existingIdx >= 0) state.weekRecords[existingIdx] = rec;
    else state.weekRecords.push(rec);

    draftWeek = null;
    els.weekPasteText.value = '';
    pushHistory('Semana guardada', rec.label || rec.key || 'Registro semanal');
    renderAll();
    await persistToServer('Semana guardada en el registro.');
    setStatus('Semana guardada en el registro.', 'ok');
    closeWeekModal();
  }

  function openEmployeeModal(uid = '') {
    employeeModalOpen = true;
    els.employeeModal.classList.add('open');
    els.employeeModal.setAttribute('aria-hidden', 'false');
    renderEmployees();
    if (uid) editEmployee(uid);
  }

  function closeEmployeeModal() {
    employeeModalOpen = false;
    els.employeeModal.classList.remove('open');
    els.employeeModal.setAttribute('aria-hidden', 'true');
  }

  function renderEmployees() {
    const employees = [...Core.normalizeEmployees(state.employees || [])].sort((a, b) => {
      const aa = Core.cleanCode(a.code) || a.name;
      const bb = Core.cleanCode(b.code) || b.name;
      return aa.localeCompare(bb);
    });

    els.employeeListHead.innerHTML = `
      <tr>
        <th>Código</th>
        <th>Nombre</th>
        <th>Puesto</th>
        <th>Patrono</th>
        <th>Proceso</th>
        <th>Estado</th>
        <th>Acciones</th>
      </tr>`;

    if (!employees.length) {
      els.employeeListBody.innerHTML = '<tr><td colspan="7" class="note">No hay empleados en la base maestra.</td></tr>';
      return;
    }

    els.employeeListBody.innerHTML = employees.map((emp) => {
      const active = emp.active !== false;
      return `
        <tr>
          <td>${Core.escapeHtml(emp.code)}</td>
          <td>${Core.escapeHtml(emp.name)}</td>
          <td>${Core.escapeHtml(emp.job)}</td>
          <td>${Core.escapeHtml(emp.patron)}</td>
          <td>${Core.escapeHtml(emp.process)}</td>
          <td><span class="badge-status ${active ? 'on' : 'off'}">${active ? 'Activo' : 'Inactivo'}</span></td>
          <td class="actions">
            <button class="icon-btn edit" data-action="edit" data-uid="${Core.escapeHtml(emp.uid)}" type="button">✎</button>
            <button class="icon-btn toggle ${active ? 'active' : 'inactive'}" data-action="toggle" data-uid="${Core.escapeHtml(emp.uid)}" type="button">${active ? 'Inactivar' : 'Activar'}</button>
            <button class="icon-btn" data-action="delete" data-uid="${Core.escapeHtml(emp.uid)}" type="button">✕</button>
          </td>
        </tr>`;
    }).join('');
  }

  function startNewEmployee() {
    employeeDraftUid = '';
    els.empCode.value = '';
    els.empName.value = '';
    els.empJob.value = '';
    els.empPatron.value = '';
    els.empProcess.value = '';
    els.empActive.value = 'true';
    setStatus('Registro nuevo listo.', 'ok');
  }

  function editEmployee(uid) {
    const emp = Core.normalizeEmployees(state.employees || []).find((item) => item.uid === uid);
    if (!emp) return;
    employeeDraftUid = uid;
    els.empCode.value = emp.code || '';
    els.empName.value = emp.name || '';
    els.empJob.value = emp.job || '';
    els.empPatron.value = emp.patron || '';
    els.empProcess.value = emp.process || '';
    els.empActive.value = emp.active === false ? 'false' : 'true';
    setStatus('Empleado listo para editar.', 'ok');
  }

  function readEmployeeForm() {
    return {
      uid: employeeDraftUid || `emp-${Date.now()}`,
      code: Core.safeText(els.empCode.value),
      name: Core.safeText(els.empName.value),
      job: Core.safeText(els.empJob.value),
      patron: Core.safeText(els.empPatron.value),
      process: Core.safeText(els.empProcess.value),
      active: els.empActive.value !== 'false'
    };
  }

  async function saveEmployeeDraft() {
    const emp = readEmployeeForm();
    if (!emp.name) {
      setStatus('El nombre es obligatorio.', 'error');
      return;
    }
    const normalized = Core.normalizeEmployee(emp, state.employees.length + 1);
    const idx = state.employees.findIndex((item) => item.uid === normalized.uid);
    if (idx >= 0) state.employees[idx] = normalized;
    else state.employees.push(normalized);
    employeeDraftUid = normalized.uid;
    pushHistory(idx >= 0 ? 'Empleado actualizado' : 'Empleado creado', `${normalized.code || ''} ${normalized.name || ''}`.trim());
    renderAll();
    renderEmployees();
    await persistToServer('Base maestra guardada.');
    setStatus('Base maestra guardada.', 'ok');
  }

  async function deleteEmployeeDraft() {
    if (!employeeDraftUid) {
      setStatus('Selecciona un empleado para eliminar.', 'error');
      return;
    }
    removeEmployee(employeeDraftUid);
  }

  function clearEmployeeDraft() {
    employeeDraftUid = '';
    els.empCode.value = '';
    els.empName.value = '';
    els.empJob.value = '';
    els.empPatron.value = '';
    els.empProcess.value = '';
    els.empActive.value = 'true';
  }

  async function toggleEmployee(uid) {
    const idx = state.employees.findIndex((item) => item.uid === uid);
    if (idx < 0) return;
    const emp = Core.normalizeEmployee(state.employees[idx], idx + 1);
    emp.active = emp.active === false ? true : false;
    state.employees[idx] = emp;
    pushHistory('Empleado activado/inactivado', `${emp.code || ''} ${emp.name || ''}`.trim());
    renderAll();
    renderEmployees();
    await persistToServer('Estado de empleado actualizado.');
    setStatus('Estado de empleado actualizado.', 'ok');
    if (employeeDraftUid === uid) editEmployee(uid);
  }

  async function removeEmployee(uid) {
    const idx = state.employees.findIndex((item) => item.uid === uid);
    if (idx < 0) return;
    state.employees.splice(idx, 1);
    if (employeeDraftUid === uid) clearEmployeeDraft();
    renderAll();
    renderEmployees();
    await persistToServer('Empleado eliminado.');
    setStatus('Empleado eliminado.', 'ok');
  }

  async function saveStateOnly() {
    pushHistory('Guardado manual', 'Registro completo');
    await persistToServer('Registro guardado.');
  }

  async function persistToServer(msg = '') {
    const payload = serializeState();

    if (API_STATE) {
      try {
        const res = await fetch(API_STATE, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', ...authHeaders() },
          body: JSON.stringify(payload)
        });
        if (!res.ok) {
          let detail = '';
          const contentType = String(res.headers.get('content-type') || '').toLowerCase();
          if (contentType.includes('application/json')) {
            const data = await res.json().catch(() => null);
            detail = data?.error ? `: ${data.error}` : '';
          }
          throw new Error(`No se pudo guardar${detail}`);
        }
        const data = await res.json().catch(() => null);
        if (data && data.ok) {
          lastRemoteUpdated = payload.updated;
        }
        writeStoredState(payload);
        if (msg) setStatus(msg, 'ok');
        await syncRemoteState();
        return;
      } catch (err) {
        const message = err && err.message ? err.message : 'No se pudo guardar.';
        writeStoredState(payload);
        setStatus(`${message} Se guardó una copia local en este navegador.`, 'error');
        return;
      }
    }

    writeStoredState(payload);
    if (msg) setStatus(msg || 'Guardado localmente.', 'ok');
  }

  function serializeState() {
    return {
      version: state.version,
      updated: new Date().toISOString(),
      employees: state.employees,
      weekRecords: state.weekRecords,
      selectedYear: state.selectedYear,
      selectedMonth: state.selectedMonth,
      selectedHalf: state.selectedHalf,
      companyName: state.companyName,
      companyLogo: state.companyLogo,
      search: state.search,
      processFilter: state.processFilter,
      showOfficialExtras: state.showOfficialExtras,
      lockedPeriods: Array.isArray(state.lockedPeriods) ? state.lockedPeriods : [],
      history: Array.isArray(state.history) ? state.history : [],
      appearance: state.appearance
    };
  }


  function recalculateExtraBuckets(row, total, normal) {
    const target = Math.max(0, Core.round1(Number(total) - Number(normal)));
    const current = [
      Number(row.extra25) || 0,
      Number(row.extra75) || 0,
      Number(row.extra100) || 0
    ];
    const currentSum = Core.round1(current.reduce((sum, value) => sum + value, 0));

    if (target <= 0) {
      return { extra25: 0, extra75: 0, extra100: 0 };
    }

    if (currentSum <= 0) {
      return { extra25: target, extra75: 0, extra100: 0 };
    }

    const scale = target / currentSum;
    const scaled = current.map((value) => Core.round1(value * scale));
    const scaledSum = Core.round1(scaled.reduce((sum, value) => sum + value, 0));
    const diff = Core.round1(target - scaledSum);

    if (Math.abs(diff) >= 0.1) {
      scaled[0] = Core.round1(Math.max(0, scaled[0] + diff));
    }

    return {
      extra25: scaled[0],
      extra75: scaled[1],
      extra100: scaled[2]
    };
  }

  function persistSoon() {
    clearTimeout(debounceTimer);
    debounceTimer = setTimeout(() => {
      persistToServer('');
    }, 500);
  }

  async function exportFile(url, filename) {
    try {
      if (API_STATE && url) {
        const res = await fetch(url, { cache: 'no-store', headers: authHeaders() });
        const contentType = String(res.headers.get('content-type') || '').toLowerCase();
        const expectedPdf = filename.toLowerCase().endsWith('.pdf');
        const expectedXlsx = filename.toLowerCase().endsWith('.xlsx');
        const looksLikePdf = contentType.includes('application/pdf');
        const looksLikeXlsx = contentType.includes('spreadsheetml.sheet') || contentType.includes('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');

        if (!res.ok) {
          let msg = `No se pudo exportar (HTTP ${res.status}).`;
          const body = await res.text().catch(() => '');
          if (body.trim()) msg = body.trim().slice(0, 220);
          throw new Error(msg);
        }

        if ((expectedPdf && !looksLikePdf) || (expectedXlsx && !looksLikeXlsx)) {
          const body = await res.text().catch(() => '');
          const snippet = body.trim() ? `: ${body.trim().slice(0, 220)}` : '';
          throw new Error(`El servidor respondió con un formato inesperado${snippet}`);
        }

        const blob = await res.blob();
        downloadBlob(blob, filename);
        setStatus(`Exportado: ${filename}`, 'ok');
        return;
      }

      if (filename.toLowerCase().endsWith('.pdf')) {
        renderOfficial();
        window.print();
        setStatus('Usa el diálogo del navegador para guardar como PDF.', 'ok');
        return;
      }

      renderOfficial();
      const html = buildSpreadsheetHtml();
      const blob = new Blob([html], { type: 'application/vnd.ms-excel;charset=utf-8' });
      const fallbackName = filename.toLowerCase().endsWith('.xlsx') ? filename.replace(/\.xlsx$/i, '.xls') : filename;
      downloadBlob(blob, fallbackName);
      setStatus(`Exportado: ${fallbackName}`, 'ok');
    } catch (err) {
      setStatus(err?.message || 'No se pudo exportar.', 'error');
    }
  }

  function handleLogoUpload() {
    const file = els.logoUpload.files && els.logoUpload.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      state.companyLogo = String(reader.result || '');
      renderLogo();
      persistSoon();
      setStatus('Logo cargado.', 'ok');
    };
    reader.readAsDataURL(file);
  }

  function clearLogo() {
    state.companyLogo = '';
    els.logoUpload.value = '';
    renderLogo();
    persistSoon();
    setStatus('Logo quitado.', 'ok');
  }

  function setStatus(msg, kind = '') {
    els.statusBox.textContent = msg;
    els.statusBox.classList.remove('ok', 'error');
    if (kind) els.statusBox.classList.add(kind);
    clearTimeout(statusTimer);
    statusTimer = setTimeout(() => {
      els.statusBox.classList.remove('ok', 'error');
    }, 2400);
  }
})();

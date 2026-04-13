
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  root.HorasExtrasCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : window, function () {
  'use strict';

  const LIMITS = { DIURNA: 44, NOCTURNA: 36, MIXTA: 42 };
  const WEEKDAY_ABBR = ['LUN', 'MAR', 'MIÉ', 'JUE', 'VIE', 'SÁB', 'DOM'];
  const MONTH_SHORT = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const MONTH_LONG = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  function safeText(v) {
    return String(v ?? '').replace(/\r/g, '').trim();
  }

  function norm(v) {
    return safeText(v).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function cleanCode(v) {
    return safeText(v).replace(/\s+/g, '');
  }

  function asNumber(v) {
    const s = safeText(v).replace(',', '.');
    if (!s || s === '-' || s === '—') return 0;
    const n = Number(s);
    return Number.isFinite(n) ? n : 0;
  }

  function round1(n) {
    return Math.round((Number(n) || 0) * 10) / 10;
  }

  function fmtNumber(n) {
    const v = round1(n);
    if (!Number.isFinite(v)) return '';
    return Number.isInteger(v) ? String(v) : String(v).replace(/\.0+$/, '');
  }

  function parseDate(value, fallbackYear) {
    const s = norm(value).replace(/\./g, '');
    if (!s) return null;

    // YYYY-MM-DD
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) {
      const [_, y, mo, d] = m;
      return new Date(Number(y), Number(mo) - 1, Number(d));
    }

    // M/D/YYYY or D/M/YYYY -> infer the safest interpretation from the values
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
    if (m) {
      let [, a, b, y] = m;
      y = Number(y);
      if (y < 100) y += 2000;
      const first = Number(a);
      const second = Number(b);
      const useDayFirst = first > 12 || (first <= 12 && second <= 12);
      const month = useDayFirst ? second : first;
      const day = useDayFirst ? first : second;
      const dt = new Date(y, month - 1, day);
      if (!Number.isNaN(dt.getTime()) && dt.getMonth() === month - 1 && dt.getDate() === day) return dt;
    }

    // DD-MMM-YYYY / DD-Month
    m = s.match(/^(\d{1,2})-([a-zñ]+)-(\d{2,4})$/);
    if (m) {
      let [, d, monthName, y] = m;
      y = Number(y);
      if (y < 100) y += 2000;
      const monthIndex = monthNameToIndex(monthName);
      if (monthIndex >= 0) return new Date(y, monthIndex, Number(d));
    }

    const months = {
      ene: 0, enero: 0, jan: 0, january: 0,
      feb: 1, febrero: 1,
      mar: 2, marzo: 2,
      abr: 3, abril: 3, apr: 3,
      may: 4, mayo: 4,
      jun: 5, junio: 5,
      jul: 6, julio: 6,
      ago: 7, agosto: 7, aug: 7,
      sep: 8, sept: 8, septiembre: 8, september: 8,
      oct: 9, octubre: 9,
      nov: 10, noviembre: 10,
      dic: 11, diciembre: 11, dec: 11,
    };
    for (const key of Object.keys(months)) {
      if (s.includes(key)) {
        const nums = (s.match(/\d+/g) || []).map(Number);
        if (nums.length >= 1) {
          const day = nums[0];
          let year = nums[1] || fallbackYear || new Date().getFullYear();
          if (year < 100) year += 2000;
          return new Date(year, months[key], day);
        }
      }
    }

    return null;
  }

  function monthNameToIndex(name) {
    const m = {
      ene: 0, enero: 0, feb: 1, febrero: 1, mar: 2, marzo: 2, abr: 3, abril: 3,
      may: 4, mayo: 4, jun: 5, junio: 5, jul: 6, julio: 6, ago: 7, agosto: 7,
      sep: 8, sept: 8, septiembre: 8, oct: 9, octubre: 9, nov: 10, noviembre: 10,
      dic: 11, diciembre: 11
    };
    return Object.prototype.hasOwnProperty.call(m, name) ? m[name] : -1;
  }

  function isoDate(d) {
    return d.toISOString().slice(0, 10);
  }

  function shortDate(d) {
    return `${d.getDate()}-${MONTH_SHORT[d.getMonth()]}`;
  }

  function weekdayIndex(d) {
    // JS: Sunday=0. We want Monday=0 .. Sunday=6
    return (d.getDay() + 6) % 7;
  }

  function weekdayAbbr(d) {
    return WEEKDAY_ABBR[weekdayIndex(d)];
  }

  function daysInMonth(year, month1based) {
    return new Date(year, month1based, 0).getDate();
  }

  function getCurrentHalf(now = new Date()) {
    return now.getDate() <= 15 ? 'first' : 'second';
  }

  function periodDates(year, month, half) {
    const startDay = half === 'second' ? 16 : 1;
    const endDay = half === 'second' ? daysInMonth(year, month) : 15;
    const out = [];
    for (let day = startDay; day <= endDay; day++) {
      out.push(new Date(year, month - 1, day));
    }
    return out;
  }

  function getPeriodLabel(year, month, half) {
    const m = MONTH_LONG[month - 1] || String(month);
    const yy = String(year).slice(-2);
    return `${half === 'first' ? '1ra' : '2da'} quincena de ${m}-${yy}`;
  }

  function limitForJornada(jornada) {
    const j = norm(jornada);
    if (j.includes('noct')) return LIMITS.NOCTURNA;
    if (j.includes('mix')) return LIMITS.MIXTA;
    return LIMITS.DIURNA;
  }

  function jornadaClass(jornada) {
    const j = norm(jornada);
    if (j.includes('noct')) return 'jornada-nocturna';
    if (j.includes('mix')) return 'jornada-mixta';
    return 'jornada-diurna';
  }

  function jornadaShort(jornada) {
    const j = norm(jornada);
    if (j.includes('noct')) return 'NOCTURNA';
    if (j.includes('mix')) return 'MIXTA';
    return 'DIURNA';
  }

  function normalizeEmployee(emp, index = 0) {
    const code = safeText(emp.code ?? emp.CODIGO ?? emp.codigo ?? emp.Código ?? emp['# EMPLEADO'] ?? emp['# Empleado']);
    const activeValue = emp.active ?? emp.ACTIVO ?? emp.activo;
    return {
      uid: safeText(emp.uid ?? emp.id ?? emp.UID ?? `${code || 'emp'}-${index}`),
      code,
      name: safeText(emp.name ?? emp.NOMBRE ?? emp.nombre),
      job: safeText(emp.job ?? emp['PUESTO DE TRABAJO'] ?? emp.puesto ?? emp['Puesto de trabajo']),
      patron: safeText(emp.patron ?? emp.PATRONO ?? emp.patrono),
      process: safeText(emp.process ?? emp.PROCESO ?? emp.proceso),
      salaryBase: asNumber(emp.salaryBase ?? emp.salario_base ?? emp.salarioBase),
      active: activeValue === undefined ? true : !(activeValue === false || activeValue === 'false' || activeValue === 0 || activeValue === '0' || /^(inactivo|no|off)$/i.test(safeText(activeValue))),
    };
  }

  function normalizeEmployees(list) {
    return (Array.isArray(list) ? list : []).map((emp, i) => normalizeEmployee(emp, i + 1));
  }

  function normalizeWeekRecord(rec) {
    const dates = (Array.isArray(rec.dates) ? rec.dates : [])
      .map((d) => {
        if (d instanceof Date) return d;
        const parsed = parseDate(d, new Date().getFullYear());
        return parsed;
      })
      .filter(Boolean)
      .map((d) => new Date(d.getFullYear(), d.getMonth(), d.getDate()))
      .sort((a, b) => a - b);

    const rows = (Array.isArray(rec.rows) ? rec.rows : []).map((row, i) => {
      const hours = (Array.isArray(row.hours) ? row.hours : []).map(asNumber);
      const total = row.total !== undefined ? asNumber(row.total) : round1(hours.reduce((a, b) => a + b, 0));
      const normal = row.normal !== undefined ? asNumber(row.normal) : limitForJornada(row.jornada);
      const extra25 = row.extra25 !== undefined ? asNumber(row.extra25) : 0;
      const extra75 = row.extra75 !== undefined ? asNumber(row.extra75) : 0;
      const extra100 = row.extra100 !== undefined ? asNumber(row.extra100) : 0;
      const difference = row.difference !== undefined ? asNumber(row.difference) : round1(total - normal);
      return {
        index: i + 1,
        code: safeText(row.code),
        name: safeText(row.name),
        job: safeText(row.job),
        patron: safeText(row.patron),
        jornada: jornadaShort(row.jornada),
        hours,
        total,
        normal,
        extra25,
        extra75,
        extra100,
        difference,
        note: safeText(row.note),
        rawJornada: safeText(row.rawJornada || row.jornada),
      };
    });

    const allDates = dates.slice().sort((a, b) => a - b);
    const start = allDates[0] || null;
    const end = allDates[allDates.length - 1] || null;
    const weekNumber = safeText(rec.weekNumber ?? rec.week ?? rec.number ?? rec.label).match(/(\d+)/)?.[1] || '';

    return {
      key: safeText(rec.key || `${weekNumber || 'wk'}-${start ? isoDate(start) : 'na'}-${end ? isoDate(end) : 'na'}`),
      weekNumber: weekNumber ? Number(weekNumber) : null,
      label: safeText(rec.label || (weekNumber ? `Semana ${weekNumber}` : '') || `${start ? shortDate(start) : ''} → ${end ? shortDate(end) : ''}`),
      start: start ? isoDate(start) : '',
      end: end ? isoDate(end) : '',
      dates: allDates.map(isoDate),
      rows,
      importedAt: safeText(rec.importedAt),
      title: safeText(rec.title || ''),
    };
  }

  function makeEmptyDraft() {
    return {
      key: '',
      weekNumber: null,
      label: '',
      start: '',
      end: '',
      dates: [],
      rows: [],
      sourceTitle: '',
      importedAt: '',
    };
  }

  function parseWeekBlock(text, fallbackYear = new Date().getFullYear()) {
    const raw = safeText(text).replace(/\r/g, '');
    const lines = raw.split('\n').map((l) => l.replace(/\s+$/g, ''));
    const split = (line) => line.split('\t').map((c) => safeText(c));

    const cells = lines.map(split);

    const weekNumber = (raw.match(/SEMANA\s+(\d+)/i) || raw.match(/SEMANA\s*:?[\s-]*(\d+)/i) || [])[1] || null;
    const titleLine = lines.find((l) => /LISTA DE ASISTENCIA SEMANAL|PRODUCCION ARROZ|PLANTA DE ARROZ/i.test(l)) || '';

    let headerIdx = -1;
    let dateCells = [];
    for (let i = 0; i < cells.length; i++) {
      const row = cells[i];
      const parsed = row
        .map((c, idx) => ({ c, idx, d: parseDate(c, fallbackYear) }))
        .filter((x) => x.d);
      if (parsed.length >= 2 && row.some((c) => /CODIGO|N[ºO]|EMPLEADO|JORNADA/i.test(c))) {
        headerIdx = i;
        dateCells = parsed;
        break;
      }
    }

    if (headerIdx < 0 || !dateCells.length) {
      return { ...makeEmptyDraft(), sourceTitle: titleLine, error: 'No se encontró la fila de fechas.' };
    }

    const dateIndexes = dateCells.map((d) => d.idx);
    const dateValues = dateCells.map((d) => new Date(d.d.getFullYear(), d.d.getMonth(), d.d.getDate()));
    const start = dateValues[0];
    const end = dateValues[dateValues.length - 1];

    const rows = [];
    for (let i = headerIdx + 1; i < cells.length; i++) {
      const row = cells[i];
      if (!row.length) continue;

      const lineText = norm(row.join(' '));
      if (
        !lineText ||
        /^(0\s*)+$/.test(lineText.replace(/\s+/g, '')) ||
        /^(lista de asistencia semanal|produccion arroz|planta de arroz)$/i.test(lineText)
      ) continue;
      if (/^turno de|^departamento de|^molino|^paqueteria|^calidad|^mantenimiento|^planta de escaldado|^molinos\b/i.test(lineText) && !/diur|noct|mix/i.test(lineText)) {
        continue;
      }

      const jornadaIdx = row.findIndex((c) => /^(DIURNA|NOCTURNA|MIXTA|MIXTO)$/i.test(safeText(c)));
      if (jornadaIdx < 4) continue;

      const code = safeText(row[jornadaIdx - 4] || '');
      const name = safeText(row[jornadaIdx - 3] || '');
      const job = safeText(row[jornadaIdx - 2] || '');
      const patron = safeText(row[jornadaIdx - 1] || '');
      const jornada = jornadaShort(row[jornadaIdx] || '');

      if (!/\d/.test(code) || !/[A-Za-zÁÉÍÓÚÑáéíóúñ]/.test(name) || code === '0') continue;

      const hours = [];
      for (let d = 0; d < dateIndexes.length; d++) {
        const cell = safeText(row[jornadaIdx + 1 + d] || '');
        hours.push(asNumber(cell));
      }

      const metricStart = jornadaIdx + 1 + dateIndexes.length;
      const total = asNumber(row[metricStart] || '');
      const normal = asNumber(row[metricStart + 1] || '');
      const extra25 = asNumber(row[metricStart + 2] || '');
      const extra75 = asNumber(row[metricStart + 3] || '');
      const extra100 = asNumber(row[metricStart + 4] || '');
      const difference = asNumber(row[metricStart + 5] || '');
      const note = row.slice(metricStart + 6).filter(Boolean).join(' ').trim();

      const computedTotal = round1(hours.reduce((a, b) => a + b, 0));
      const hasHours = computedTotal > 0 || total > 0 || normal > 0 || extra25 > 0 || extra75 > 0 || extra100 > 0 || difference !== 0 || note;

      if (!hasHours) continue;

      rows.push({
        code,
        name,
        job,
        patron,
        jornada,
        hours,
        total: total > 0 ? total : computedTotal,
        normal: normal > 0 ? normal : limitForJornada(jornada),
        extra25,
        extra75,
        extra100,
        difference: difference !== 0 ? difference : round1((total > 0 ? total : computedTotal) - (normal > 0 ? normal : limitForJornada(jornada))),
        note,
        rawJornada: jornada,
      });
    }

    const trimmedRows = rows.filter((r) => r.code && r.name);

    const source = {
      key: `wk-${weekNumber || start.toISOString().slice(0, 10)}-${end.toISOString().slice(0, 10)}`,
      weekNumber: weekNumber ? Number(weekNumber) : null,
      label: weekNumber ? `Semana ${weekNumber}` : `${shortDate(start)} → ${shortDate(end)}`,
      start: isoDate(start),
      end: isoDate(end),
      dates: dateValues.map(isoDate),
      rows: trimmedRows,
      importedAt: new Date().toISOString(),
      sourceTitle: titleLine,
    };

    return source;
  }

  function matchEmployee(emp, row) {
    if (!emp || !row) return false;
    const codeA = cleanCode(emp.code);
    const codeB = cleanCode(row.code);
    if (codeA && codeB && codeA === codeB) return true;
    if (norm(emp.name) && norm(row.name) && norm(emp.name) === norm(row.name)) return true;
    return false;
  }

  function buildOfficialRows(state) {
    const employees = normalizeEmployees(state.employees || []).filter((emp) => emp.active !== false);
    const year = Number(state.selectedYear) || new Date().getFullYear();
    const month = Number(state.selectedMonth) || (new Date().getMonth() + 1);
    const half = state.selectedHalf || getCurrentHalf();
    const period = periodDates(year, month, half);
    const periodKeys = period.map(isoDate);

    const weekRecords = (Array.isArray(state.weekRecords) ? state.weekRecords : [])
      .map(normalizeWeekRecord)
      .filter((wk) => wk && wk.rows && wk.rows.length);

    const rows = employees.map((emp, idx) => {
      const summary = {
        employee: emp,
        order: idx + 1,
        days: period.map((d) => ({
          date: isoDate(d),
          label: weekdayAbbr(d),
          value: '',
          jornada: '',
          fillClass: '',
          weekKey: '',
          weekLabel: '',
        })),
        jornadaSet: new Set(),
        totalHours: 0,
        normalHours: 0,
        extra25: 0,
        extra75: 0,
        extra100: 0,
        difference: 0,
        notes: [],
      };

      weekRecords.forEach((wk) => {
        wk.rows.forEach((row) => {
          if (!matchEmployee(emp, row)) return;
          summary.jornadaSet.add(row.jornada || '');
          summary.totalHours += asNumber(row.total);
          summary.normalHours += asNumber(row.normal);
          summary.extra25 += asNumber(row.extra25);
          summary.extra75 += asNumber(row.extra75);
          summary.extra100 += asNumber(row.extra100);
          summary.difference += asNumber(row.difference);
          if (row.note) summary.notes.push(row.note);

          const limit = limitForJornada(row.jornada);
          let running = 0;

          wk.dates.forEach((dateStr, dateIdx) => {
            const periodIndex = periodKeys.indexOf(dateStr);
            if (periodIndex < 0) return;

            const raw = asNumber(row.hours[dateIdx]);
            if (raw <= 0) return;

            let display = '';
            if (running >= limit) {
              display = raw;
            } else if (running + raw <= limit) {
              running += raw;
              display = '';
            } else {
              display = round1(running + raw - limit);
              running = limit;
            }

            if (display !== '') {
              const date = new Date(dateStr + 'T00:00:00');
              const isSunday = date.getDay() === 0;
              let fillClass = 'fill-day';
              const j = norm(row.jornada);
              if (isSunday) {
                fillClass = 'fill-sunday';
              } else if (j.includes('noct')) {
                fillClass = 'fill-night';
              } else if (j.includes('mix')) {
                fillClass = 'fill-mixed';
              }
              summary.days[periodIndex] = {
                date: dateStr,
                label: weekdayAbbr(date),
                value: fmtNumber(display),
                jornada: row.jornada,
                fillClass,
                weekKey: wk.key,
                weekLabel: wk.label || wk.key,
              };
            }
          });
        });
      });

      const jornadaUnique = Array.from(summary.jornadaSet).filter(Boolean);
      summary.jornadaLabel = jornadaUnique.length ? jornadaUnique.join(' / ') : '';
      summary.note = Array.from(new Set(summary.notes.filter(Boolean))).join(' | ');
      return summary;
    });

    return {
      period,
      periodKeys,
      rows,
      weekRecords,
    };
  }

  function summarizeWeeks(state) {
    const weekRecords = (Array.isArray(state.weekRecords) ? state.weekRecords : []).map(normalizeWeekRecord).filter((wk) => wk.rows.length);
    const sorted = [...weekRecords].sort((a, b) => (a.start || '').localeCompare(b.start || ''));
    return sorted.map((wk) => {
      const jornadas = new Set();
      let totalHours = 0;
      let extras = 0;
      let rows = 0;
      wk.rows.forEach((r) => {
        jornadas.add(r.jornada);
        rows += 1;
        totalHours += asNumber(r.total);
        extras += Math.max(0, asNumber(r.extra25) + asNumber(r.extra75) + asNumber(r.extra100));
      });
      return {
        ...wk,
        jornadaLabel: Array.from(jornadas).filter(Boolean).join(' / '),
        rowsCount: rows,
        totalHours: round1(totalHours),
        extras: round1(extras),
      };
    }).sort((a, b) => (b.start || '').localeCompare(a.start || ''));
  }

  function summarizeTotals(state) {
    const employees = normalizeEmployees(state.employees || []);
    const weeks = summarizeWeeks(state);
    let hours = 0;
    let extras = 0;
    weeks.forEach((wk) => {
      hours += wk.totalHours;
      extras += wk.extras;
    });
    return {
      employees: employees.length,
      weeks: weeks.length,
      hours: round1(hours),
      extras: round1(extras),
    };
  }

  function weekBadgeStyle(jornada) {
    const j = jornadaShort(jornada);
    if (j === 'NOCTURNA') return 'badge-night';
    if (j === 'MIXTA') return 'badge-mixed';
    return 'badge-day';
  }

  function escapeHtml(str) {
    return safeText(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  return {
    LIMITS,
    safeText,
    norm,
    cleanCode,
    asNumber,
    round1,
    fmtNumber,
    parseDate,
    isoDate,
    shortDate,
    weekdayAbbr,
    daysInMonth,
    getCurrentHalf,
    periodDates,
    getPeriodLabel,
    limitForJornada,
    jornadaClass,
    jornadaShort,
    weekBadgeStyle,
    normalizeEmployee,
    normalizeEmployees,
    normalizeWeekRecord,
    parseWeekBlock,
    buildOfficialRows,
    summarizeWeeks,
    summarizeTotals,
    escapeHtml,
  };
});

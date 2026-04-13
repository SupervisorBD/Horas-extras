(() => {
  'use strict';

  function applyThemeFromConfig() {
    const root = document.documentElement;
    root.dataset.theme = 'corporate';
  }

  function setDensity(level = 'normal') {
    document.documentElement.dataset.density = String(level);
  }

  window.HorasExtrasUI = {
    applyThemeFromConfig,
    setDensity,
  };

  document.addEventListener('DOMContentLoaded', applyThemeFromConfig);
})();

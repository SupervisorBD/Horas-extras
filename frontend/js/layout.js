(() => {
  'use strict';

  function setPageTitle(title) {
    document.title = String(title || document.title);
  }

  function scrollToTop() {
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  window.HorasExtrasLayout = {
    setPageTitle,
    scrollToTop,
  };
})();

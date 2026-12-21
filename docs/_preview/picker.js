/* Native links already lead to the matching chapter (or the edition's start page).
   When possible, follow a section even if it moved to another chapter. */
(function () {
  "use strict";
  function init() {
    const picker = document.querySelector(".vba-picker");
    if (!picker) return;
    const summary = picker.querySelector("summary");
    const current = picker.querySelector("a[aria-current]");
    const choices = Array.from(picker.querySelectorAll("a[data-pages]"), link => ({
      link, fallback: link.href, pages: JSON.parse(link.dataset.pages),
    }));

    function updateLinks() {
      const source = new URL(location.href);
      // On file URLs the browser can refuse history.replaceState after a setup change.
      for (const [key, attr] of [["app", "tool"], ["run", "run"]]) {
        const button = document.querySelector('.setup [data-' + attr + '][aria-pressed="true"]');
        if (button) source.searchParams.set(key, button.dataset[attr]);
      }
      current.href = source.href;
      let section = source.hash.slice(1);
      try { section = decodeURIComponent(section); } catch { section = ""; }
      for (const { link, fallback, pages } of choices) {
        let target = new URL(fallback);
        if (section) {
          const page = link.dataset.page;
          const match = pages[page]?.includes(section) ? page :
            Object.keys(pages).find(name => pages[name].includes(section));
          if (match) {
            target = new URL(match + ".html", fallback);
            target.hash = source.hash;
          }
        }
        if (target.origin === source.origin) {
          for (const key of ["app", "run"]) {
            if (source.searchParams.has(key)) target.searchParams.set(key, source.searchParams.get(key));
          }
        }
        link.href = target.href;
      }
    }

    picker.addEventListener("toggle", () => { if (picker.open) updateLinks(); });
    current.addEventListener("click", event => {
      event.preventDefault();
      picker.open = false;
      summary.focus();
    });
    window.addEventListener("hashchange", updateLinks);
    document.addEventListener("click", event => {
      if (picker.open && !picker.contains(event.target)) picker.open = false;
    });
    document.addEventListener("focusin", event => {
      if (picker.open && !picker.contains(event.target)) picker.open = false;
    });
    document.addEventListener("keydown", event => {
      if (event.key === "Escape" && picker.open) {
        picker.open = false;
        summary.focus();
      }
    });
    updateLinks();
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();

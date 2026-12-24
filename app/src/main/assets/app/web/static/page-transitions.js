(() => {
  "use strict";

  const root = document.documentElement;
  const reduceMotion = () => !!(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);
  const sameOrigin = (value) => {
    if (!value) return false;
    try { return new URL(value, window.location.href).origin === window.location.origin; } catch (_error) { return false; }
  };
  const clearEnter = () => root.classList.remove("pt-enter-forward", "pt-enter-back");
  const clearLeaving = () => root.classList.remove("pt-leaving-forward", "pt-leaving-back");

  const applyEnter = () => {
    if (reduceMotion()) return;
    let navigationType = "";
    try {
      const entry = performance.getEntriesByType && performance.getEntriesByType("navigation")[0];
      navigationType = entry && entry.type ? entry.type : "";
    } catch (_error) { /* navigation timing unavailable */ }
    if (navigationType === "back_forward") {
      root.classList.add("pt-enter-back");
    } else if (sameOrigin(document.referrer)) {
      root.classList.add("pt-enter-forward");
    }
    if (root.classList.contains("pt-enter-forward") || root.classList.contains("pt-enter-back")) {
      window.setTimeout(clearEnter, 300);
    }
  };

  applyEnter();

  let navigating = false;
  const beginExit = (direction, href) => {
    if (navigating) return;
    navigating = true;
    if (reduceMotion()) {
      window.location.href = href;
      return;
    }
    clearEnter();
    clearLeaving();
    root.classList.add(direction === "back" ? "pt-leaving-back" : "pt-leaving-forward");
    window.setTimeout(() => { window.location.href = href; }, 170);
  };

  const beginBack = (href) => {
    if (navigating) return;
    navigating = true;
    let canBack = false;
    try {
      canBack = window.history.length > 1 && !!document.referrer && new URL(document.referrer).origin === window.location.origin;
    } catch (_error) { /* use href */ }
    if (reduceMotion()) {
      if (canBack) window.history.back(); else window.location.href = href;
      return;
    }
    clearEnter();
    clearLeaving();
    root.classList.add("pt-leaving-back");
    window.setTimeout(() => {
      if (canBack) window.history.back(); else window.location.href = href;
    }, 170);
  };

  // Back links are handled before the page scripts so rule-page fallback logic
  // does not race with the animated return.
  document.addEventListener("click", (event) => {
    if (event.defaultPrevented || event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
    const link = event.target.closest && event.target.closest("a[data-page-back]");
    if (!link || link.hasAttribute("download") || (link.target && link.target !== "_self")) return;
    event.preventDefault();
    event.stopPropagation();
    beginBack(link.getAttribute("href") || "/");
  }, true);

  const attachForwardNavigation = () => {
    // Registered after page scripts so their guards can cancel navigation first.
    document.addEventListener("click", (event) => {
      if (event.defaultPrevented || event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
      const link = event.target.closest && event.target.closest("a[href]");
      if (!link || link.hasAttribute("download") || link.hasAttribute("data-page-back")) return;
      if (link.target && link.target !== "_self") return;
      const raw = link.getAttribute("href") || "";
      if (!raw || raw.startsWith("#") || raw.startsWith("mailto:") || raw.startsWith("tel:") || raw.startsWith("javascript:")) return;
      let url;
      try { url = new URL(raw, window.location.href); } catch (_error) { return; }
      if (url.origin !== window.location.origin) return;
      if (url.pathname === window.location.pathname && url.search === window.location.search && url.hash === window.location.hash) return;
      // Same-page anchors use native scroll and the heading settle transition.
      if (url.pathname === window.location.pathname && url.hash) return;
      if (reduceMotion()) return;
      event.preventDefault();
      beginExit("forward", url.href);
    });
  };
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", attachForwardNavigation, { once: true });
  } else {
    attachForwardNavigation();
  }

  const settleSection = (hash) => {
    if (reduceMotion() || !hash) return;
    let target;
    try { target = document.querySelector(hash); } catch (_error) { return; }
    if (!target) return;
    const heading = target.querySelector("h1, h2");
    if (!heading) return;
    heading.classList.remove("pt-section-settle");
    window.requestAnimationFrame(() => window.requestAnimationFrame(() => {
      heading.classList.add("pt-section-settle");
      window.setTimeout(() => heading.classList.remove("pt-section-settle"), 260);
    }));
  };

  let settleTimer = 0;
  const scheduleSettle = (hash) => {
    window.clearTimeout(settleTimer);
    let done = false;
    const run = () => {
      if (done) return;
      done = true;
      settleSection(hash);
    };
    if ("onscrollend" in window) {
      const onEnd = () => {
        window.removeEventListener("scrollend", onEnd);
        run();
      };
      window.addEventListener("scrollend", onEnd, { once: true });
      settleTimer = window.setTimeout(() => {
        window.removeEventListener("scrollend", onEnd);
        run();
      }, 380);
    } else {
      settleTimer = window.setTimeout(run, 300);
    }
  };
  window.addEventListener("hashchange", () => scheduleSettle(window.location.hash));

  window.addEventListener("pageshow", (event) => {
    if (!event.persisted) return;
    clearLeaving();
    clearEnter();
    if (reduceMotion()) return;
    root.classList.add("pt-enter-back");
    window.setTimeout(clearEnter, 300);
  });
})();

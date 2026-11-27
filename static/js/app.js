/* Nómina BI · utilidades de interfaz */
(function () {
  "use strict";

  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

  /* ── tema ─────────────────────────────────────────────── */
  const root = document.documentElement;
  const themeBtn = $("#themeToggle");

  function paintTheme(theme) {
    root.setAttribute("data-theme", theme);
    if (themeBtn) {
      $(".theme-sun", themeBtn)?.classList.toggle("hidden", theme !== "dark");
      $(".theme-moon", themeBtn)?.classList.toggle("hidden", theme === "dark");
    }
  }

  const stored = localStorage.getItem("nomina-theme");
  const preferred = window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  paintTheme(stored || preferred);

  themeBtn?.addEventListener("click", () => {
    const next = root.getAttribute("data-theme") === "dark" ? "light" : "dark";
    localStorage.setItem("nomina-theme", next);
    paintTheme(next);
    window.dispatchEvent(new CustomEvent("themechange", { detail: next }));
  });

  /* ── menú móvil ───────────────────────────────────────── */
  const sidebar = $("#sidebar");
  const menuBtn = $("#menuBtn");
  let scrim = null;

  function closeMenu() {
    sidebar?.classList.remove("is-open");
    scrim?.remove();
    scrim = null;
  }

  menuBtn?.addEventListener("click", () => {
    if (!sidebar) return;
    const open = sidebar.classList.toggle("is-open");
    if (open) {
      scrim = document.createElement("div");
      scrim.className = "sidebar-scrim";
      scrim.addEventListener("click", closeMenu);
      document.body.appendChild(scrim);
    } else {
      closeMenu();
    }
  });

  /* ── toasts ───────────────────────────────────────────── */
  const stack = $("#toastStack");
  const ICONS = {
    success: '<path d="M20 6 9 17l-5-5"/>',
    error: '<circle cx="12" cy="12" r="9"/><path d="M12 8v4M12 16h.01"/>',
    warning: '<path d="M12 9v4M12 17h.01"/><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0Z"/>',
    info: '<circle cx="12" cy="12" r="9"/><path d="M12 16v-4M12 8h.01"/>',
  };

  function toast(message, options = {}) {
    if (!stack) return;
    const type = options.type || "success";
    const el = document.createElement("div");
    el.className = "toast is-" + type;
    el.innerHTML =
      '<span class="toast-icon"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" ' +
      'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
      (ICONS[type] || ICONS.info) + "</svg></span>" +
      '<div style="min-width:0"><strong>' + escapeHtml(options.title || message) + "</strong>" +
      (options.message ? "<p>" + escapeHtml(options.message) + "</p>" : "") +
      "</div>" +
      '<button class="toast-close" aria-label="Cerrar">✕</button>';
    el.querySelector(".toast-close").addEventListener("click", () => el.remove());
    stack.appendChild(el);
    const ttl = options.timeout ?? 4600;
    if (ttl) setTimeout(() => el.remove(), ttl);
    return el;
  }

  function notifyExcel(excel) {
    if (!excel) return;
    if (excel.ok) {
      toast("Excel actualizado", {
        type: "success",
        message: "Los cambios también quedaron guardados en el archivo .xlsx.",
      });
    } else {
      toast("No se pudo actualizar el Excel", {
        type: "warning",
        message: excel.error || "El cambio quedó en MySQL. Usa «Exportar ahora».",
      });
    }
  }

  /* ── utilidades ───────────────────────────────────────── */
  function escapeHtml(value) {
    return String(value ?? "").replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
    }[c]));
  }

  async function api(url, options = {}) {
    const init = {
      method: options.method || "GET",
      credentials: "same-origin",
      headers: { Accept: "application/json" },
    };
    if (options.body !== undefined) {
      init.headers["Content-Type"] = "application/json";
      init.body = JSON.stringify(options.body);
    }
    const res = await fetch(url, init);
    let data = {};
    try { data = await res.json(); } catch (e) { /* respuesta sin JSON */ }
    if (!res.ok || data.ok === false) {
      const error = new Error(data.message || "No se pudo completar la operación.");
      error.data = data;
      error.status = res.status;
      throw error;
    }
    return data;
  }

  /* ── modales ──────────────────────────────────────────── */
  let activeModal = null;

  function closeModal() {
    if (!activeModal) return;
    activeModal.backdrop.remove();
    activeModal = null;
    document.body.style.overflow = "";
  }

  function openModal(html, options = {}) {
    closeModal();
    const backdrop = document.createElement("div");
    backdrop.className = "modal-backdrop";
    backdrop.innerHTML = '<div class="modal ' + (options.wide ? "wide" : "") + '">' + html + "</div>";
    const modal = backdrop.firstElementChild;
    backdrop.addEventListener("mousedown", (event) => {
      if (event.target === backdrop) closeModal();
    });
    const closeBtn = $("[data-close]", modal);
    closeBtn?.addEventListener("click", closeModal);
    document.body.appendChild(backdrop);
    document.body.style.overflow = "hidden";
    activeModal = { backdrop, modal };
    const focusable = $("[autofocus]", modal) || $("input, select, textarea, button", modal);
    setTimeout(() => focusable?.focus(), 60);
    return modal;
  }

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") closeModal();
  });

  function confirmDialog(options = {}) {
    return new Promise((resolve) => {
      const modal = openModal(
        '<div class="modal-head"><div><h3>' + escapeHtml(options.title || "¿Confirmar?") + "</h3>" +
        "<p>" + escapeHtml(options.message || "Esta acción no se puede deshacer.") + "</p></div>" +
        '<button class="icon-btn modal-close" data-close aria-label="Cerrar">✕</button></div>' +
        '<div class="modal-foot" style="padding-top:18px">' +
        '<button class="btn btn-ghost" data-cancel>Cancelar</button>' +
        '<button class="btn ' + (options.danger === false ? "btn-primary" : "btn-danger") + '" data-ok>' +
        escapeHtml(options.confirmText || "Eliminar") + "</button></div>"
      );
      const done = (value) => { closeModal(); resolve(value); };
      $("[data-ok]", modal).addEventListener("click", () => done(true));
      $("[data-cancel]", modal).addEventListener("click", () => done(false));
      modal.closest(".modal-backdrop").addEventListener("mousedown", (event) => {
        if (event.target === event.currentTarget) done(false);
      });
    });
  }

  /* ── estado de conexión ───────────────────────────────── */
  const dot = $("#syncDot");
  const syncText = $("#syncText");

  async function checkHealth() {
    try {
      const res = await fetch("/api/health", { headers: { Accept: "application/json" } });
      const data = await res.json();
      if (dot) dot.classList.toggle("is-off", !data.db?.ok);
      if (syncText) {
        syncText.textContent = data.db?.ok
          ? "MySQL " + (data.db.version || "").split("-")[0] + " · en línea"
          : "Sin conexión a MySQL";
      }
    } catch (error) {
      if (dot) dot.classList.add("is-off");
      if (syncText) syncText.textContent = "Sin conexión con el servidor";
    }
  }
  checkHealth();

  /* ── helpers de tabla ─────────────────────────────────── */
  function avatarClass(index) {
    return "av-" + ((Number(index) % 6) + 1);
  }

  function badgeClass(estado) {
    const key = String(estado || "").toLowerCase();
    return ["activo", "inactivo", "retirado", "egresado"].includes(key)
      ? "badge-" + key
      : "badge-neutral";
  }

  window.App = {
    $, $$, toast, notifyExcel, api, openModal, closeModal, confirmDialog,
    escapeHtml, avatarClass, badgeClass,
  };
})();

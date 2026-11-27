/* Nómina BI · catálogo de ubicaciones */
(function () {
  "use strict";

  const { api, toast, notifyExcel, openModal, closeModal, confirmDialog, escapeHtml } = window.App;
  const PROVINCIAS = window.__PROVINCIAS__ || [];
  const $ = (sel, root = document) => root.querySelector(sel);

  function done(message, excel) {
    toast(message, { type: "success" });
    notifyExcel(excel);
    setTimeout(() => window.location.reload(), 750);
  }

  function provinceOptions(selected) {
    return PROVINCIAS.map((p) => (
      '<option value="' + p.id_prov + '"' + (String(p.id_prov) === String(selected) ? " selected" : "") + ">" +
      escapeHtml(p.nombre_prov.charAt(0) + p.nombre_prov.slice(1).toLowerCase()) + "</option>"
    )).join("");
  }

  /* ── alta de provincia ── */
  $("#provForm")?.addEventListener("submit", async (event) => {
    event.preventDefault();
    const input = event.target.nombre_prov;
    const nombre = input.value.trim();
    if (nombre.length < 3) return toast("El nombre debe tener al menos 3 caracteres.", { type: "warning" });
    try {
      const result = await api("/api/provincias", { method: "POST", body: { nombre_prov: nombre } });
      done(result.message, result.excel);
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  });

  /* ── alta de cantón ── */
  $("#canForm")?.addEventListener("submit", async (event) => {
    event.preventDefault();
    const form = event.target;
    const nombre = form.nombre_can.value.trim();
    const idProv = form.id_prov.value;
    if (nombre.length < 3) return toast("El nombre debe tener al menos 3 caracteres.", { type: "warning" });
    if (!idProv) return toast("Selecciona la provincia del cantón.", { type: "warning" });
    try {
      const result = await api("/api/cantones", {
        method: "POST",
        body: { nombre_can: nombre, id_prov: idProv },
      });
      done(result.message, result.excel);
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  });

  /* ── editar provincia ── */
  function editProvince(id, nombre) {
    const modal = openModal(
      '<form id="editProv"><div class="modal-head"><div><h3>Editar provincia</h3>' +
      '<p>El cambio se refleja en MySQL y en el Excel.</p></div>' +
      '<button type="button" class="icon-btn modal-close" data-close aria-label="Cerrar">✕</button></div>' +
      '<div class="modal-body"><div class="field"><label for="ep-nombre">Nombre de la provincia</label>' +
      '<input class="input" id="ep-nombre" name="nombre" autofocus value="' + escapeHtml(nombre) + '"></div></div>' +
      '<div class="modal-foot"><button type="button" class="btn btn-ghost" data-close>Cancelar</button>' +
      '<button class="btn btn-primary" type="submit">Guardar</button></div></form>'
    );
    $("#editProv", modal).addEventListener("submit", async (event) => {
      event.preventDefault();
      const nuevo = event.target.nombre.value.trim();
      if (nuevo.length < 3) return toast("Nombre demasiado corto.", { type: "warning" });
      try {
        const result = await api("/api/provincias/" + id, { method: "POST", body: { nombre_prov: nuevo } });
        closeModal();
        done(result.message, result.excel);
      } catch (error) {
        toast(error.message, { type: "error" });
      }
    });
  }

  /* ── editar cantón ── */
  function editCanton(id, nombre, idProv) {
    const modal = openModal(
      '<form id="editCan"><div class="modal-head"><div><h3>Editar cantón</h3>' +
      '<p>El cambio se refleja en MySQL y en el Excel.</p></div>' +
      '<button type="button" class="icon-btn modal-close" data-close aria-label="Cerrar">✕</button></div>' +
      '<div class="modal-body"><div class="form-grid">' +
      '<div class="field"><label for="ec-nombre">Nombre del cantón</label>' +
      '<input class="input" id="ec-nombre" name="nombre" autofocus value="' + escapeHtml(nombre) + '"></div>' +
      '<div class="field"><label for="ec-prov">Provincia</label>' +
      '<select class="select" id="ec-prov" name="id_prov">' + provinceOptions(idProv) + "</select></div>" +
      "</div></div>" +
      '<div class="modal-foot"><button type="button" class="btn btn-ghost" data-close>Cancelar</button>' +
      '<button class="btn btn-primary" type="submit">Guardar</button></div></form>'
    );
    $("#editCan", modal).addEventListener("submit", async (event) => {
      event.preventDefault();
      const nuevo = event.target.nombre.value.trim();
      const provincia = event.target.id_prov.value;
      if (nuevo.length < 3) return toast("Nombre demasiado corto.", { type: "warning" });
      try {
        const result = await api("/api/cantones/" + id, {
          method: "POST",
          body: { nombre_can: nuevo, id_prov: provincia },
        });
        closeModal();
        done(result.message, result.excel);
      } catch (error) {
        toast(error.message, { type: "error" });
      }
    });
  }

  /* ── eliminar ── */
  async function removeProvince(id, nombre) {
    const ok = await confirmDialog({
      title: "Eliminar provincia",
      message: "Se eliminará «" + nombre + "». Solo es posible si no tiene cantones asociados.",
      confirmText: "Eliminar provincia",
    });
    if (!ok) return;
    try {
      const result = await api("/api/provincias/" + id, { method: "DELETE" });
      done(result.message, result.excel);
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  }

  async function removeCanton(id, nombre) {
    const ok = await confirmDialog({
      title: "Eliminar cantón",
      message: "Se eliminará «" + nombre + "». Solo es posible si no tiene estudiantes asignados.",
      confirmText: "Eliminar cantón",
    });
    if (!ok) return;
    try {
      const result = await api("/api/cantones/" + id, { method: "DELETE" });
      done(result.message, result.excel);
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  }

  /* ── eventos delegados ── */
  document.addEventListener("click", (event) => {
    const target = event.target.closest("button");
    if (!target) return;

    if (target.dataset.editProv) {
      editProvince(target.dataset.editProv, target.dataset.nombre);
    } else if (target.dataset.delProv) {
      removeProvince(target.dataset.delProv, target.dataset.nombre);
    } else if (target.dataset.editCan) {
      editCanton(target.dataset.editCan, target.dataset.nombre, target.dataset.prov);
    } else if (target.dataset.delCan) {
      removeCanton(target.dataset.delCan, target.dataset.nombre);
    }
  });

  /* ── filtro de tabla ── */
  $("#canFilterProv")?.addEventListener("change", (event) => {
    const prov = event.target.value;
    document.querySelectorAll("#canTable tr[data-prov]").forEach((row) => {
      row.hidden = Boolean(prov) && row.dataset.prov !== prov;
    });
  });
})();

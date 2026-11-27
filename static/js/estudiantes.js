/* Nómina BI · gestión de estudiantes */
(function () {
  "use strict";

  const { api, toast, notifyExcel, openModal, closeModal, confirmDialog, escapeHtml } = window.App;
  const LOCS = window.__LOCS__ || { provincias: [], cantones: [], estados: [] };

  const $ = (sel, root = document) => root.querySelector(sel);

  function fmtFecha(valor, conHora = false) {
    if (!valor) return "—";
    const texto = String(valor).replace("T", " ");
    const [fecha, hora] = texto.split(" ");
    const partes = fecha.split("-");
    if (partes.length !== 3) return texto;
    const base = partes[2] + "/" + partes[1] + "/" + partes[0];
    return conHora && hora ? base + " " + hora.slice(0, 5) : base;
  }

  function cantonOptions(provinciaId, selected) {
    const list = LOCS.cantones.filter((c) => !provinciaId || String(c.id_prov) === String(provinciaId));
    return ['<option value="">Selecciona un cantón…</option>']
      .concat(list.map((c) => (
        '<option value="' + c.id_can + '"' + (String(c.id_can) === String(selected) ? " selected" : "") + ">" +
        escapeHtml(c.nombre_can.charAt(0) + c.nombre_can.slice(1).toLowerCase()) + "</option>"
      )))
      .join("");
  }

  function provinceOfCanton(cantonId) {
    const canton = LOCS.cantones.find((c) => String(c.id_can) === String(cantonId));
    return canton ? canton.id_prov : "";
  }

  function formHtml(est) {
    const e = est || {};
    const provinciaId = e.id_can ? provinceOfCanton(e.id_can) : "";
    return (
      '<form id="estForm" novalidate>' +
      '<div class="modal-head"><div><h3>' + (e.id_est ? "Editar estudiante" : "Nuevo estudiante") + "</h3>" +
      '<p>' + (e.id_est
        ? "Actualiza los datos. El cambio se guarda en MySQL y en el Excel."
        : "Completa la ficha. La cédula se valida con el dígito verificador.") + "</p></div>" +
      '<button type="button" class="icon-btn modal-close" data-close aria-label="Cerrar">✕</button></div>' +
      '<div class="modal-body"><div class="form-grid">' +

      '<div class="field"><label for="f-apellido">Apellido <span class="req">*</span></label>' +
      '<input class="input" id="f-apellido" name="apellido_est" autofocus autocomplete="off" value="' +
      escapeHtml(e.apellido_est || "") + '" placeholder="Ej. MOYA">' +
      '<small class="field-error" data-error="apellido_est"></small></div>' +

      '<div class="field"><label for="f-nombre">Nombre <span class="req">*</span></label>' +
      '<input class="input" id="f-nombre" name="nombre_est" autocomplete="off" value="' +
      escapeHtml(e.nombre_est || "") + '" placeholder="Ej. ROBINSON">' +
      '<small class="field-error" data-error="nombre_est"></small></div>' +

      '<div class="field"><label for="f-cedula">Cédula <span class="req">*</span></label>' +
      '<input class="input" id="f-cedula" name="cedula_est" inputmode="numeric" maxlength="10" autocomplete="off" value="' +
      escapeHtml(e.cedula_est || "") + '" placeholder="10 dígitos">' +
      '<small class="field-error" data-error="cedula_est"></small></div>' +

      '<div class="field"><label for="f-fecha">Fecha de nacimiento <span class="req">*</span></label>' +
      '<input class="input" id="f-fecha" name="fecha_nacimiento_est" type="date" value="' +
      escapeHtml(e.fecha_nacimiento_est || "") + '">' +
      '<small class="field-error" data-error="fecha_nacimiento_est"></small></div>' +

      '<div class="field"><label for="f-provincia">Provincia</label>' +
      '<select class="select" id="f-provincia"><option value="">Todas</option>' +
      LOCS.provincias.map((p) => (
        '<option value="' + p.id_prov + '"' + (String(p.id_prov) === String(provinciaId) ? " selected" : "") + ">" +
        escapeHtml(p.nombre_prov.charAt(0) + p.nombre_prov.slice(1).toLowerCase()) + "</option>"
      )).join("") + "</select>" +
      '<small class="hint">Filtra la lista de cantones.</small></div>' +

      '<div class="field"><label for="f-canton">Cantón <span class="req">*</span></label>' +
      '<select class="select" id="f-canton" name="id_can">' + cantonOptions(provinciaId, e.id_can) + "</select>" +
      '<small class="field-error" data-error="id_can"></small></div>' +

      '<div class="field full"><label for="f-direccion">Dirección</label>' +
      '<textarea class="textarea" id="f-direccion" name="direccion_est" placeholder="Barrio, sector o referencia">' +
      escapeHtml(e.direccion_est || "") + "</textarea>" +
      '<small class="field-error" data-error="direccion_est"></small></div>' +

      '<div class="field"><label for="f-estado">Estado</label>' +
      '<select class="select" id="f-estado" name="estado_est">' +
      LOCS.estados.map((s) => (
        '<option value="' + s + '"' + ((e.estado_est || "ACTIVO") === s ? " selected" : "") + ">" +
        s.charAt(0) + s.slice(1).toLowerCase() + "</option>"
      )).join("") + "</select>" +
      '<small class="field-error" data-error="estado_est"></small></div>' +

      "</div></div>" +
      '<div class="modal-foot"><button type="button" class="btn btn-ghost" data-close>Cancelar</button>' +
      '<button type="submit" class="btn btn-primary" id="estSubmit">' +
      (e.id_est ? "Guardar cambios" : "Registrar estudiante") + "</button></div>" +
      "</form>"
    );
  }

  function wireProvinceSelect(modal) {
    const provincia = $("#f-provincia", modal);
    const canton = $("#f-canton", modal);
    provincia?.addEventListener("change", () => {
      canton.innerHTML = cantonOptions(provincia.value);
    });
  }

  function clearErrors(modal) {
    modal.querySelectorAll(".field.has-error").forEach((f) => f.classList.remove("has-error"));
    modal.querySelectorAll("[data-error]").forEach((n) => { n.textContent = ""; });
  }

  function showErrors(modal, errors) {
    Object.entries(errors || {}).forEach(([field, message]) => {
      const holder = modal.querySelector('[data-error="' + field + '"]');
      if (holder) {
        holder.textContent = message;
        holder.closest(".field")?.classList.add("has-error");
      }
    });
    modal.querySelector(".field.has-error input, .field.has-error select, .field.has-error textarea")?.focus();
  }

  function openForm(est) {
    const modal = openModal(formHtml(est), { wide: false });
    wireProvinceSelect(modal);
    const form = $("#estForm", modal);
    const submit = $("#estSubmit", modal);

    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      clearErrors(modal);
      const data = {
        apellido_est: form.apellido_est.value,
        nombre_est: form.nombre_est.value,
        cedula_est: form.cedula_est.value,
        fecha_nacimiento_est: form.fecha_nacimiento_est.value,
        direccion_est: form.direccion_est.value,
        id_can: form.id_can.value,
        estado_est: form.estado_est.value,
      };
      const isEdit = Boolean(est && est.id_est);
      submit.disabled = true;
      const original = submit.innerHTML;
      submit.innerHTML = "Guardando…";
      try {
        const result = await api(
          isEdit ? "/api/estudiantes/" + est.id_est : "/api/estudiantes",
          { method: "POST", body: data }
        );
        toast(result.message || "Guardado", { type: "success" });
        notifyExcel(result.excel);
        closeModal();
        setTimeout(() => window.location.reload(), 750);
      } catch (error) {
        showErrors(modal, error.data?.errors);
        toast(error.message, { type: "error" });
        submit.disabled = false;
        submit.innerHTML = original;
      }
    });
  }

  async function openDetail(id) {
    try {
      const result = await api("/api/estudiantes/" + id);
      const e = result.estudiante;
      const modal = openModal(
        '<div class="modal-head"><div><h3>Ficha del estudiante</h3>' +
        '<p>Registro #' + e.id_est + " · alta " + fmtFecha(e.fecha_creacion_est, true) + "</p></div>" +
        '<button class="icon-btn modal-close" data-close aria-label="Cerrar">✕</button></div>' +
        '<div class="modal-body">' +
        '<div class="detail-hero"><span class="avatar av-2">' +
        escapeHtml((e.nombre_est || "?").charAt(0) + (e.apellido_est || "?").charAt(0)) + "</span>" +
        "<div><h3>" + escapeHtml(e.nombre_est) + " " + escapeHtml(e.apellido_est) + "</h3>" +
        '<p class="mono">' + escapeHtml(e.cedula_est) + "</p></div>" +
        '<span class="badge badge-' + String(e.estado_est || "").toLowerCase() + '" style="margin-left:auto">' +
        escapeHtml(e.estado_est) + "</span></div>" +
        '<div class="detail-grid">' +
        '<div class="detail-item"><span>Edad</span><strong>' + (e.edad ?? "—") + " años</strong></div>" +
        '<div class="detail-item"><span>Fecha de nacimiento</span><strong>' + fmtFecha(e.fecha_nacimiento_est) + "</strong></div>" +
        '<div class="detail-item"><span>Provincia</span><strong>' + escapeHtml(e.nombre_prov || "—") + "</strong></div>" +
        '<div class="detail-item"><span>Cantón</span><strong>' + escapeHtml(e.nombre_can || "—") + "</strong></div>" +
        '<div class="detail-item" style="grid-column:1/-1"><span>Dirección</span><strong>' +
        escapeHtml(e.direccion_est || "—") + "</strong></div>" +
        '<div class="detail-item"><span>Última actualización</span><strong>' + fmtFecha(e.fecha_actualizacion_est, true) + "</strong></div>" +
        "</div></div>" +
        '<div class="modal-foot"><button class="btn btn-ghost" data-close>Cerrar</button>' +
        '<button class="btn btn-primary" data-edit>Editar ficha</button></div>'
      );
      $("[data-edit]", modal).addEventListener("click", () => {
        closeModal();
        setTimeout(() => openForm(e), 120);
      });
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  }

  async function removeStudent(id) {
    const ok = await confirmDialog({
      title: "Eliminar estudiante",
      message: "Se borrará el registro de MySQL y del Excel espejo. Esta acción no se puede deshacer.",
      confirmText: "Sí, eliminar",
    });
    if (!ok) return;
    try {
      const result = await api("/api/estudiantes/" + id, { method: "DELETE" });
      toast(result.message || "Eliminado", { type: "success" });
      notifyExcel(result.excel);
      setTimeout(() => window.location.reload(), 750);
    } catch (error) {
      toast(error.message, { type: "error" });
    }
  }

  /* ── eventos ── */
  $("#btnNuevo")?.addEventListener("click", () => openForm(null));

  document.addEventListener("click", (event) => {
    const action = event.target.closest("[data-action]")?.dataset.action;
    if (!action) return;
    const id = event.target.closest("[data-id]")?.dataset.id;
    if (action === "nuevo") return openForm(null);
    if (!id) return;
    if (action === "ver") return openDetail(id);
    if (action === "editar") {
      api("/api/estudiantes/" + id)
        .then((r) => openForm(r.estudiante))
        .catch((error) => toast(error.message, { type: "error" }));
    }
    if (action === "eliminar") removeStudent(id);
  });

  /* filtros */
  const filterForm = $("#filterForm");
  const filterProvincia = $("#filterProvincia");
  const filterCanton = $("#filterCanton");

  function filterCantons() {
    if (!filterCanton) return;
    const prov = filterProvincia?.value || "";
    let visible = 0;
    Array.from(filterCanton.options).forEach((option) => {
      if (!option.value) return;
      const match = !prov || option.dataset.prov === prov;
      option.hidden = !match;
      if (match) visible += 1;
    });
    if (filterCanton.selectedOptions[0]?.hidden) filterCanton.value = "";
    filterCanton.size = 1;
    return visible;
  }

  filterProvincia?.addEventListener("change", () => {
    filterCantons();
    filterForm?.requestSubmit();
  });
  filterCanton?.addEventListener("change", () => filterForm?.requestSubmit());
  filterForm?.querySelectorAll("select").forEach((select) => {
    if (select.id === "filterProvincia" || select.id === "filterCanton") return;
    select.addEventListener("change", () => filterForm.requestSubmit());
  });

  let searchTimer = null;
  filterForm?.querySelector('input[name="q"]')?.addEventListener("input", (event) => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => filterForm.requestSubmit(), 550);
  });

  if (filterProvincia?.value) filterCantons();

  /* abrir alta desde el panel */
  const params = new URLSearchParams(window.location.search);
  if (params.get("nuevo")) {
    openForm(null);
    params.delete("nuevo");
    const qs = params.toString();
    history.replaceState({}, "", window.location.pathname + (qs ? "?" + qs : ""));
  }
})();

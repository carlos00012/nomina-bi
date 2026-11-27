/* Nómina BI · sincronización MySQL ↔ Excel */
(function () {
  "use strict";

  const { toast, escapeHtml } = window.App;
  const $ = (sel, root = document) => root.querySelector(sel);

  /* ── exportar ── */
  async function exportNow(button) {
    const original = button.innerHTML;
    button.disabled = true;
    button.innerHTML = "Exportando…";
    try {
      const res = await fetch("/api/sincronizar/exportar", {
        method: "POST",
        headers: { Accept: "application/json" },
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.message || "No se pudo exportar.");
      toast("Excel actualizado", { message: "El libro se regeneró con los datos actuales de MySQL." });
      setTimeout(() => window.location.reload(), 900);
    } catch (error) {
      toast(error.message, { type: "error" });
      button.disabled = false;
      button.innerHTML = original;
    }
  }

  ["#btnExport", "#btnExport2"].forEach((selector) => {
    const button = $(selector);
    button?.addEventListener("click", () => exportNow(button));
  });

  /* ── importar ── */
  const dropzone = $("#dropzone");
  const input = $("#fileInput");
  const resultBox = $("#importResult");

  function showResult(result) {
    const ok = result.ok;
    const parts = [];
    parts.push(
      '<div class="import-result ' + (ok ? "is-ok" : "is-error") + '">' +
      "<strong>" + escapeHtml(result.message || (ok ? "Importación completada" : "No se pudo importar")) + "</strong>" +
      (ok
        ? "<p style='margin-top:4px'>" +
          result.insertados + " nuevos · " + result.actualizados + " actualizados · " +
          result.errores + " con error</p>"
        : "")
    );
    const lines = []
      .concat(result.detalles || [])
      .concat(result.ubicaciones_creadas || []);
    if (lines.length) {
      parts.push("<ul>" + lines.slice(0, 12).map((line) => "<li>" + escapeHtml(line) + "</li>").join("") + "</ul>");
    }
    if (ok && result.backup) {
      parts.push('<p class="small faint" style="margin-top:6px">Copia previa: ' + escapeHtml(result.backup.split("\\").pop()) + "</p>");
    }
    parts.push("</div>");
    resultBox.innerHTML = parts.join("");
  }

  function upload(file) {
    if (!file) return;
    if (!/\.(xlsx|xlsm)$/i.test(file.name)) {
      toast("Formato no válido", { type: "warning", message: "Selecciona un archivo .xlsx o .xlsm." });
      return;
    }

    const zoneTitle = $("strong", dropzone);
    const zoneHint = $("p", dropzone);
    const originalTitle = zoneTitle.textContent;
    const originalHint = zoneHint.textContent;
    zoneTitle.textContent = "Importando " + file.name + "…";
    zoneHint.textContent = "No cierres esta ventana.";
    resultBox.innerHTML = "";

    const form = new FormData();
    form.append("archivo", file);

    const xhr = new XMLHttpRequest();
    xhr.open("POST", "/api/sincronizar/importar");
    xhr.responseType = "json";

    xhr.upload.addEventListener("progress", (event) => {
      if (event.lengthComputable) {
        const pct = Math.round((event.loaded / event.total) * 100);
        zoneHint.textContent = "Subiendo… " + pct + "%";
      }
    });

    xhr.addEventListener("load", () => {
      zoneTitle.textContent = originalTitle;
      zoneHint.textContent = originalHint;
      const data = xhr.response || {};
      if (xhr.status >= 200 && xhr.status < 300 && data.ok) {
        showResult(data);
        toast("Importación completada", { type: "success", message: data.message });
        if (!data.errores) setTimeout(() => window.location.reload(), 2600);
      } else {
        showResult({ ok: false, message: data.message || "No se pudo importar el archivo." });
        toast(data.message || "Error al importar", { type: "error" });
      }
    });

    xhr.addEventListener("error", () => {
      zoneTitle.textContent = originalTitle;
      zoneHint.textContent = originalHint;
      showResult({ ok: false, message: "Error de red al subir el archivo." });
      toast("Error de red", { type: "error" });
    });

    xhr.send(form);
  }

  dropzone?.addEventListener("click", () => input?.click());
  input?.addEventListener("change", (event) => upload(event.target.files[0]));

  ["dragenter", "dragover"].forEach((name) => {
    dropzone?.addEventListener(name, (event) => {
      event.preventDefault();
      dropzone.classList.add("is-over");
    });
  });
  ["dragleave", "drop"].forEach((name) => {
    dropzone?.addEventListener(name, (event) => {
      event.preventDefault();
      dropzone.classList.remove("is-over");
    });
  });
  dropzone?.addEventListener("drop", (event) => {
    const file = event.dataTransfer?.files?.[0];
    upload(file);
  });

  /* ── copiar Power Query ── */
  $("#copyPq")?.addEventListener("click", async () => {
    const code = $("#pqCode")?.textContent || "";
    try {
      await navigator.clipboard.writeText(code);
      toast("Código copiado", { message: "Pégalo en el Editor avanzado de Power Query." });
    } catch (error) {
      const range = document.createRange();
      range.selectNodeContents($("#pqCode"));
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
      toast("Selecciona y copia con Ctrl+C", { type: "warning" });
    }
  });
})();

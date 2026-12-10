(() => {
  const API = "/api/proveedor/comparar";
  const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  const files = { template: null, acaloven: null };
  let lastResult = null;

  const esc = value => String(value ?? "").replace(/[&<>"']/g, ch => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[ch]));

  const fmtNum = n => Number(n || 0).toLocaleString("es-PA");

  function notify(message, type = "info") {
    if (window.QAMantoToast) window.QAMantoToast(message, type);
    else alert(message);
  }

  /* Convierte .xls (u otros formatos soportados por SheetJS) a .xlsx en el navegador */
  async function ensureXlsx(file) {
    if (/\.xlsx$/i.test(file.name)) return file;
    if (!/\.xls$/i.test(file.name)) throw new Error("Solo se aceptan archivos Excel (.xlsx o .xls).");
    if (!window.XLSX) throw new Error("No se pudo convertir el archivo .xls. Guárdalo como .xlsx e inténtalo de nuevo.");
    const wb = window.XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
    const out = window.XLSX.write(wb, { type: "array", bookType: "xlsx" });
    return new File([out], file.name.replace(/\.xls$/i, ".xlsx"), { type: XLSX_MIME });
  }

  function downloadBase64Xlsx(base64, filename) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    const blob = new Blob([bytes], { type: XLSX_MIME });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename || "CASE_REGISTER_1A_ACTUALIZADO.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  function uploadCard(kind, title, message) {
    return `
      <section class="search-card proveedor-card proveedor-upload-card" id="proveedor-card-${kind}">
        <div class="proveedor-card-step">${kind === "template" ? "1" : "2"}</div>
        <h3>${esc(title)}</h3>
        <p class="proveedor-upload-message">${esc(message)}</p>
        <div class="proveedor-upload-row">
          <label class="btn btn-outline" for="proveedor-file-${kind}">Seleccionar Excel</label>
          <input id="proveedor-file-${kind}" class="hidden" type="file" accept=".xlsx,.xls">
          <span id="proveedor-name-${kind}" class="proveedor-file-name">Ningún archivo seleccionado</span>
        </div>
        <div class="field-help">Solo archivos Excel (.xlsx / .xls).</div>
      </section>`;
  }

  function render() {
    return `
      <section class="screen">
        ${window.QAMantoHeaderHTML ? window.QAMantoHeaderHTML() : ""}
        <div class="page proveedor-page">
          <div class="topbar">
            <div>
              <h2>Proveedor</h2>
              <p class="ad-module-subtitle">Compara CASE REGISTER 1A + COPA USAGE contra ACALOVEN usando el Allocation Number y genera la plantilla actualizada.</p>
            </div>
            <div class="topbar-actions">
              <button id="proveedor-back" class="btn btn-secondary" type="button">← Dashboard</button>
            </div>
          </div>

          <div class="proveedor-upload-grid">
            ${uploadCard("template", "Plantilla oficial", "Adjunte el archivo de plantilla (CASE REGISTER 1A + COPA USAGE)")}
            ${uploadCard("acaloven", "Archivo descargable", "Adjunte el archivo descargable (ACALOVEN)")}
          </div>

          <section class="search-card proveedor-card">
            <h3>Reglas de comparación</h3>
            <div class="proveedor-rules">
              <div><strong>Eliminar (SYSDEL / DELVEN)</strong><span>Si el Action Code es SYSDEL o DELVEN, el proveedor se busca por Allocation Number en la plantilla y se elimina.</span></div>
              <div><strong>Agregar (nuevo)</strong><span>Si el proveedor no existe en la plantilla y su Action Code es distinto de SYSDEL y DELVEN, se agrega mapeando las columnas equivalentes.</span></div>
              <div><strong>Sin cambios</strong><span>Si ya existe en la plantilla y no es SYSDEL/DELVEN, no se modifica ni aparece en el resumen.</span></div>
            </div>
            <button id="proveedor-run" class="btn btn-primary" type="button" disabled>Comparar y Actualizar</button>
            <span id="proveedor-progress" class="field-help" aria-live="polite"></span>
          </section>

          <section id="proveedor-report" class="results-card">
            <div class="results-head"><h3>Resumen de cambios</h3><span class="result-count">Sin ejecutar</span></div>
            <div class="empty-results"><strong>Sin cambios registrados</strong><span>Adjunta ambos archivos y presiona “Comparar y Actualizar”.</span></div>
          </section>
        </div>
      </section>`;
  }

  function updateRunButton() {
    const btn = document.getElementById("proveedor-run");
    if (btn) btn.disabled = !(files.template && files.acaloven);
  }

  async function onFileChosen(kind, input) {
    const file = input.files?.[0] || null;
    const nameEl = document.getElementById(`proveedor-name-${kind}`);
    const card = document.getElementById(`proveedor-card-${kind}`);
    if (!file) return;
    if (!/\.(xlsx|xls)$/i.test(file.name)) {
      input.value = "";
      files[kind] = null;
      if (nameEl) nameEl.textContent = "Ningún archivo seleccionado";
      card?.classList.remove("has-file");
      notify("Solo se aceptan archivos Excel (.xlsx o .xls).", "error");
      updateRunButton();
      return;
    }
    files[kind] = file;
    if (nameEl) nameEl.textContent = file.name;
    card?.classList.add("has-file");
    updateRunButton();
  }

  function renderReport(result) {
    const area = document.getElementById("proveedor-report");
    if (!area || !result) return;

    const changes = result.changes || [];
    const when = new Date(result.completedAt).toLocaleString("es-PA");

    const rows = changes.map(c => `
      <tr class="${c.status === "Eliminado" ? "proveedor-row-deleted" : "proveedor-row-added"}">
        <td>${esc(c.supplierName || "—")}</td>
        <td>${esc(c.division || "—")}</td>
        <td>${esc(c.allocation || "—")}</td>
        <td>${esc(c.country || "—")}</td>
        <td>${esc(c.qualityCode || "—")}</td>
        <td><code>${esc(c.actionCode || "(vacío)")}</code></td>
      </tr>`).join("");

    const warnings = [];
    if (result.skippedNoAllocation) warnings.push(`${fmtNum(result.skippedNoAllocation)} fila(s) de ACALOVEN sin Allocation Number fueron omitidas.`);
    if (result.unmappedTemplateColumns?.length) warnings.push(`Columnas de la plantilla sin equivalente en ACALOVEN (quedan vacías en proveedores agregados): ${result.unmappedTemplateColumns.join(", ")}.`);

    area.innerHTML = `
      <div class="results-head">
        <h3>Resumen de cambios</h3>
        <span class="result-count">${esc(when)}</span>
      </div>
      <div class="proveedor-report-grid proveedor-report-grid-5">
        <div><strong>${fmtNum(result.totalOriginal)}</strong><span>Registros plantilla original</span></div>
        <div class="stat-deleted"><strong>${fmtNum(result.deleted)}</strong><span>Proveedores eliminados</span></div>
        <div class="stat-added"><strong>${fmtNum(result.added)}</strong><span>Proveedores agregados</span></div>
        <div><strong>${fmtNum(result.totalFinal)}</strong><span>Total final de registros</span></div>
        <div><strong class="stat-date">${esc(when)}</strong><span>Fecha y hora de ejecución</span></div>
      </div>
      ${warnings.length ? `<div class="proveedor-warning" style="margin:0 18px 14px;">${warnings.map(esc).join("<br>")}</div>` : ""}
      <div class="proveedor-download-row">
        <button id="proveedor-download" class="btn btn-primary" type="button">↓ Descargar ${esc(result.fileName)}</button>
        <span class="field-help">Los colores rojo/verde solo se muestran aquí; el Excel descargado no los incluye.</span>
      </div>
      ${changes.length ? `
        <div class="table-wrap" style="border-top:1px solid var(--border);">
          <table class="proveedor-report-table proveedor-changes-table">
            <thead>
              <tr><th>Supplier Name</th><th>Supplier Division / dba</th><th>Allocation Number</th><th>Supplier Country</th><th>Quality Code</th><th>Action Code</th></tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
        <div class="proveedor-legend">
          <span><i class="legend-dot legend-deleted"></i> Eliminado</span>
          <span><i class="legend-dot legend-added"></i> Agregado</span>
        </div>`
      : `<div class="empty-results"><strong>No hubo cambios que aplicar</strong><span>Ningún proveedor fue agregado ni eliminado. El archivo descargable es idéntico a la plantilla original.</span></div>`}`;

    document.getElementById("proveedor-download")?.addEventListener("click", () => {
      if (lastResult?.fileBase64) downloadBase64Xlsx(lastResult.fileBase64, lastResult.fileName);
    });
  }

  async function run() {
    if (!files.template || !files.acaloven) return;
    const btn = document.getElementById("proveedor-run");
    const progress = document.getElementById("proveedor-progress");
    btn.disabled = true;
    btn.textContent = "Procesando...";
    progress.textContent = "Validando, comparando por Allocation Number y generando el archivo...";

    try {
      const [template, acaloven] = await Promise.all([ensureXlsx(files.template), ensureXlsx(files.acaloven)]);
      const form = new FormData();
      form.append("template", template, template.name);
      form.append("acaloven", acaloven, acaloven.name);

      const response = await fetch(API, { method: "POST", body: form });
      const data = await response.json().catch(() => ({}));
      if (!response.ok) throw new Error(data.error || `Error ${response.status}`);

      lastResult = data;
      renderReport(data);
      const msg = `Proceso completado: ${fmtNum(data.added)} agregados, ${fmtNum(data.deleted)} eliminados.`;
      progress.textContent = msg;
      notify(msg, "success");
    } catch (error) {
      progress.textContent = error.message;
      notify(error.message, "error");
    } finally {
      btn.textContent = "Comparar y Actualizar";
      updateRunButton();
    }
  }

  function init() {
    files.template = null;
    files.acaloven = null;
    lastResult = null;
    document.getElementById("proveedor-back")?.addEventListener("click", () => window.QAMantoNavigateDashboard?.());
    ["template", "acaloven"].forEach(kind => {
      const input = document.getElementById(`proveedor-file-${kind}`);
      input?.addEventListener("change", () => onFileChosen(kind, input));
    });
    document.getElementById("proveedor-run")?.addEventListener("click", run);
    updateRunButton();
  }

  window.ProveedorModule = { render, init };
})();

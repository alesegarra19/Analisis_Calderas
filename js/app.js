(function () {
  const state = {
    fileName: "",
    workbook: null,
    columns: [],
    profiles: {},
    catCols: [],
    numCols: [],
    dateCol: "",
    destCol: "",
    equipCol: "",

    // Estados del pipeline de datos
    rawRows: [],
    naRows: null,
    outlierRows: null,
    activeRows: [],
    stage: "raw", // "raw" | "na" | "outliers" | "imputed"
    outlierCellSet: new Set(),
    imputedCellSet: new Set(),
    detectedOutliers: [],

    // Paginación tabla
    page: 1,
    pageSize: 40,
    searchQuery: "",

    // Gráficos Chart.js
    charts: {}
  };

  const $ = id => document.getElementById(id);
  const fmt = (v, d = 2) => (v === null || v === undefined || Number.isNaN(v)) ? "—" : Number(v).toLocaleString("es-EC", { maximumFractionDigits: d });

  function escapeHtml(s) {
    return String(s ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function destroyChart(key) {
    if (state.charts[key]) {
      state.charts[key].destroy();
      delete state.charts[key];
    }
  }

  // ==================== CARGA DE DATOS ====================
  function loadDataset(name, columns, rows, workbook = null) {
    state.fileName = name;
    state.workbook = workbook;
    state.columns = columns;
    state.rawRows = rows;
    state.profiles = DataEngine.profileColumns(columns, rows);

    state.numCols = columns.filter(c => state.profiles[c].type === "numeric" && c.toLowerCase() !== "año");
    state.catCols = columns.filter(c => state.profiles[c].type === "categorical");
    state.dateCol = columns.find(c => state.profiles[c].type === "date") || columns[0] || "";

    // Detectar columnas principales de Destino y Equipo
    state.destCol = state.catCols.find(c => /destino/i.test(c)) || state.catCols[0] || "";
    state.equipCol = state.catCols.find(c => /equipo|caldera|descrip/i.test(c)) || state.catCols[1] || state.catCols[0] || "";

    restoreToRaw();
    populateAllSelectors();
    renderAll();
  }

  function restoreToRaw() {
    state.naRows = null;
    state.outlierRows = null;
    state.activeRows = state.rawRows.map(r => ({ ...r }));
    state.stage = "raw";
    state.outlierCellSet = new Set();
    state.imputedCellSet = new Set();
    state.detectedOutliers = [];
    state.page = 1;
    $("outlier-summary").textContent = "Aún no se ha ejecutado la detección de outliers.";
    $("impute-summary").textContent = "Estado actual: sin imputación aplicada.";
    updateStatusBadge();
  }

  function updateStatusBadge() {
    const el = $("pipeline-status");
    const lbl = $("preview-mode-label");
    if (state.stage === "raw") {
      el.className = "status-pill status-raw";
      el.textContent = "🟡 Base Cruda (Sin depurar)";
      lbl.textContent = "Base Cruda (Tal cual se subió)";
    } else if (state.stage === "imputed") {
      el.className = "status-pill status-imputed";
      el.textContent = "🟢 Depurada + Imputada";
      lbl.textContent = "Depurada e Imputada";
    } else {
      el.className = "status-pill status-clean";
      el.textContent = state.stage === "outliers" ? "🔵 Depurada (Outliers tratados)" : "🔵 Depurada (NAs limpios)";
      lbl.textContent = state.stage === "outliers" ? "Depurada (Con NAs / Outliers tratados)" : "Depurada (Con NAs)";
    }
  }

  function loadSample() {
    const ex = window.EJEMPLO_CALDERAS;
    const { columns, rows } = DataEngine.rowsFromMatrix(ex.columnas, ex.filas);
    $("sheet-select").style.display = "none";
    $("dataset-title").textContent = `${ex.nombre} (${rows.length} registros)`;
    $("dataset-subtitle").textContent = ex.nota;
    loadDataset(ex.nombre, columns, rows, null);
  }

  function handleFile(file) {
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv" || ext === "txt") {
      const reader = new FileReader();
      reader.onload = e => {
        const { columns, rows } = DataEngine.parseCSVText(e.target.result);
        $("sheet-select").style.display = "none";
        $("dataset-title").textContent = `${file.name} (${rows.length} registros)`;
        $("dataset-subtitle").textContent = "Archivo CSV cargado correctamente en estado crudo.";
        loadDataset(file.name, columns, rows, null);
      };
      reader.readAsText(file, "UTF-8");
    } else if (ext === "xlsx" || ext === "xls") {
      if (typeof XLSX === "undefined") {
        alert("No se pudo cargar la librería SheetJS (xlsx). Verifica tu conexión a internet o convierte el archivo a CSV delimitado por comas.");
        return;
      }
      const reader = new FileReader();
      reader.onload = e => {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetSel = $("sheet-select");
        sheetSel.innerHTML = wb.SheetNames.map(s => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join("");
        sheetSel.style.display = wb.SheetNames.length > 1 ? "inline-block" : "none";
        loadExcelSheet(wb, wb.SheetNames[0], file.name);
      };
      reader.readAsArrayBuffer(file);
    } else {
      alert("Formato no soportado. Usa archivos .xlsx, .xls o .csv");
    }
  }

  function loadExcelSheet(wb, sheetName, fileName) {
    const ws = wb.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    const nonEmpty = matrix.filter(r => r.some(c => String(c).trim() !== ""));
    if (!nonEmpty.length) {
      alert(`La hoja "${sheetName}" está vacía.`);
      return;
    }
    const { columns, rows } = DataEngine.rowsFromMatrix(nonEmpty[0], nonEmpty.slice(1));
    $("dataset-title").textContent = `${fileName} · Hoja: ${sheetName} (${rows.length} registros)`;
    $("dataset-subtitle").textContent = "Archivo Excel cargado en estado crudo (tal cual se subió).";
    loadDataset(fileName, columns, rows, wb);
  }

  // ==================== SELECTORES ====================
  function populateAllSelectors() {
    // Opciones de agrupación para Outliers e Imputación
    const groupOpts = [`<option value="">Global (toda la base)</option>`]
      .concat(state.catCols.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`))
      .join("");
    $("outlier-group").innerHTML = groupOpts;
    $("impute-group").innerHTML = groupOpts;
    if (state.destCol) $("outlier-group").value = state.destCol;
    if (state.equipCol) $("impute-group").value = state.equipCol;

    // Selectores numéricos
    const numOpts = state.numCols.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    $("exp-var").innerHTML = numOpts;
    $("gfx-var").innerHTML = numOpts;
    $("single-var").innerHTML = numOpts;
    $("adv-var").innerHTML = numOpts;
    $("influence-target").innerHTML = numOpts;
    $("reg-x").innerHTML = numOpts;
    $("reg-y").innerHTML = numOpts;
    const silCol = state.numCols.find(c => /s[ií]lice/i.test(c));
    if (silCol) $("influence-target").value = silCol;
    if (state.numCols.length > 1) {
      $("reg-x").value = state.numCols.find(c => /conductiv/i.test(c)) || state.numCols[0];
      $("reg-y").value = state.numCols.find(c => /alcalinidad\s*m|purga/i.test(c)) || state.numCols[1];
    }

    // Agrupación para Ranking y ANOVA
    const catOpts = state.catCols.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    $("rank-groupby").innerHTML = catOpts;
    $("adv-group").innerHTML = catOpts;
    if (state.equipCol) {
      $("rank-groupby").value = state.equipCol;
      $("adv-group").value = state.equipCol;
    }

    refreshCategoryFilters();
    buildNABoundsList(true);
    buildCriteriaBuilder();
  }

  function suggestBoundForCol(col) {
    const c = col.toLowerCase();
    if (/^ph$/.test(c)) return { min: 0, max: 14 };
    if (/conductiv/.test(c)) return { min: 0, max: 5000 };
    if (/alcalinidad\s*p/.test(c)) return { min: 0, max: 1000 };
    if (/alcalinidad\s*m/.test(c)) return { min: 0, max: 1500 };
    if (/alcalinidad\s*oh/.test(c)) return { min: 0, max: 800 };
    if (/dureza/.test(c)) return { min: 0, max: 50 };
    if (/s[ií]lice/.test(c)) return { min: 0, max: 250 };
    if (/sulfito/.test(c)) return { min: 0, max: 200 };
    if (/purga/.test(c)) return { min: 0, max: 50 };
    return { min: 0, max: "" };
  }

  function buildNABoundsList(withSuggestions = false) {
    const wrap = $("na-bounds-list");
    if (!wrap) return;
    let html = `<div class="bound-row" style="font-weight:800; color:#5d7b89;"><span>Variable</span><span>Mínimo</span><span>Máximo</span></div>`;
    state.numCols.forEach(col => {
      const def = withSuggestions ? suggestBoundForCol(col) : { min: "", max: "" };
      html += `<div class="bound-row" data-col="${escapeHtml(col)}">
        <span title="${escapeHtml(col)}"><b>${escapeHtml(col)}</b></span>
        <input type="number" class="bnd-min" placeholder="Sin mín" value="${def.min}" step="any">
        <input type="number" class="bnd-max" placeholder="Sin máx" value="${def.max}" step="any">
      </div>`;
    });
    wrap.innerHTML = html;
  }

  function refreshCategoryFilters() {
    const destVals = getUniqueValues(state.activeRows, state.destCol);
    const prevDest = new Set(Array.from(document.querySelectorAll(".dest-chk:checked")).map(e => e.value));
    const hasPrevDest = document.querySelectorAll(".dest-chk").length > 0;

    $("lbl-cat1").textContent = state.destCol || "Segmento 1";
    $("lbl-cat2").textContent = state.equipCol || "Calderas / Equipos";

    $("flt-dest-list").innerHTML = destVals.map(v => {
      const checked = !hasPrevDest || prevDest.has(v);
      return `<label><input type="checkbox" class="dest-chk" value="${escapeHtml(v)}" ${checked ? "checked" : ""}> ${escapeHtml(v)}</label>`;
    }).join("") || `<span style="font-size:11px; color:var(--muted);">Sin columna de destino</span>`;

    // Rango de años disponible
    const years = getYearsFromRows(state.activeRows);
    if (years.length && !$("flt-year-from").value && !$("flt-year-to").value) {
      $("flt-year-from").placeholder = `Ej: ${Math.min(...years)}`;
      $("flt-year-to").placeholder = `Ej: ${Math.max(...years)}`;
    }

    refreshEquipmentCheckboxes(true);
  }

  function getYearsFromRows(rows) {
    const yearCol = state.columns.find(c => /^a[ñn]o$/i.test(c.trim()));
    const set = new Set();
    rows.forEach(r => {
      if (yearCol && DataEngine.isNumericStrict(r[yearCol])) {
        set.add(Number(r[yearCol]));
      } else if (state.dateCol) {
        const d = DataEngine.parseSpanishOrAnyDate(r[state.dateCol]);
        if (d) set.add(d.getFullYear());
      }
    });
    return Array.from(set).sort((a, b) => a - b);
  }

  function refreshEquipmentCheckboxes(preserveSelection = false) {
    const selectedDests = new Set(Array.from(document.querySelectorAll(".dest-chk:checked")).map(el => el.value));
    const rowsForEq = (state.destCol && document.querySelectorAll(".dest-chk").length > 0)
      ? state.activeRows.filter(r => selectedDests.has(String(r[state.destCol] ?? "").trim()))
      : state.activeRows;

    const eqVals = getUniqueValues(rowsForEq, state.equipCol);
    const prevEq = new Set(Array.from(document.querySelectorAll(".eq-chk:checked")).map(e => e.value));
    const hadEq = document.querySelectorAll(".eq-chk").length > 0;

    $("flt-equip-list").innerHTML = eqVals.map(v => {
      const checked = !preserveSelection || !hadEq || prevEq.has(v);
      return `<label><input type="checkbox" class="eq-chk" value="${escapeHtml(v)}" ${checked ? "checked" : ""}> ${escapeHtml(v)}</label>`;
    }).join("") || `<span style="font-size:11px; color:var(--muted);">No hay equipos en los destinos elegidos</span>`;
  }

  function getUniqueValues(rows, col) {
    if (!col) return [];
    const s = new Set();
    rows.forEach(r => {
      const v = String(r[col] ?? "").trim();
      if (v !== "") s.add(v);
    });
    return Array.from(s).sort();
  }

  // ==================== TAB 1: AUDITORÍA Y PIPELINE ====================
  function renderAuditAndPipeline() {
    const audit = DataEngine.detectQualityAudit(state.columns, state.rawRows, state.profiles);
    const totalNAsNow = countTotalNAs(state.activeRows);

    $("audit-kpis").innerHTML = `
      <div class="kpi-card"><span>Filas actuales</span><strong>${fmt(state.activeRows.length, 0)}</strong><small>Original: ${fmt(audit.totalRows, 0)} filas</small></div>
      <div class="kpi-card"><span>Columnas</span><strong>${audit.totalCols}</strong><small>${state.numCols.length} numéricas · ${state.catCols.length} categóricas</small></div>
      <div class="kpi-card"><span>NAs actuales</span><strong>${fmt(totalNAsNow, 0)}</strong><small>Celdas vacías / faltantes</small></div>
      <div class="kpi-card"><span>Outliers detectados</span><strong>${fmt(state.detectedOutliers.length, 0)}</strong><small>Según regla actual</small></div>
      <div class="kpi-card"><span>Celdas imputadas</span><strong>${fmt(state.imputedCellSet.size, 0)}</strong><small>${state.stage === "imputed" ? "Imputación activa" : "Sin imputar"}</small></div>
    `;

    const negMsg = audit.numericWithNegatives.map(x => `${x.col} (${x.count})`).join(", ");
    const tokMsg = audit.tokenCounts.slice(0, 6).map(([k, c]) => `"${k}" (${c})`).join(", ");
    $("audit-alert").innerHTML = `
      <strong>Auditoría automática de la base cruda:</strong>
      ${audit.tokenCounts.length ? `Textos no numéricos detectados: ${tokMsg}.` : "Sin textos extraños en columnas numéricas."}
      ${audit.numericWithNegatives.length ? ` · Valores negativos imposibles en: <b>${escapeHtml(negMsg)}</b>.` : ""}
      ${audit.whitespaceCount ? ` · ${audit.whitespaceCount} celdas con espacios extra.` : ""}
      ${audit.duplicateRows ? ` · ${audit.duplicateRows} filas duplicadas.` : ""}
    `;

    // Tokens para convertir en NAs
    const detectedToks = audit.tokenCounts.map(([k]) => k).filter(k => k !== "(vacío)");
    const allToks = Array.from(new Set([...detectedToks, "No disp", "No Hay dato", "no hay dato", "NA", "N/A"]));
    $("na-tokens-list").innerHTML = allToks.map(tok => `
      <label><input type="checkbox" class="na-tok-chk" value="${escapeHtml(tok)}" checked> ${escapeHtml(tok)}</label>
    `).join("");

    renderNASummaryTable();
    renderBeforeAfterTable();
    renderOutlierListTable();
    renderPreviewTable();
  }

  function renderBeforeAfterTable() {
    const el = $("before-after-table");
    if (!el) return;
    let html = `<thead><tr>
      <th>Variable</th>
      <th>Válidos (Antes → Después)</th>
      <th>NAs (Antes → Después)</th>
      <th>Mín–Máx (Antes)</th>
      <th>Mín–Máx (Después)</th>
      <th>Media (Antes → Después)</th>
      <th>CV% (Antes → Después)</th>
    </tr></thead><tbody>`;

    state.numCols.forEach(col => {
      const rawVals = state.rawRows.map(r => DataEngine.toNumber(r[col]));
      const curVals = state.activeRows.map(r => DataEngine.toNumber(r[col]));
      const s0 = StatsEngine.descriptiveStats(rawVals, state.rawRows.length);
      const s1 = StatsEngine.descriptiveStats(curVals, state.activeRows.length);
      html += `<tr>
        <td><b>${escapeHtml(col)}</b></td>
        <td>${s0.n} → <b>${s1.n}</b></td>
        <td>${s0.naCount} → <b>${s1.naCount}</b></td>
        <td>[${fmt(s0.min, 1)}, ${fmt(s0.max, 1)}]</td>
        <td><b>[${fmt(s1.min, 1)}, ${fmt(s1.max, 1)}]</b></td>
        <td>${fmt(s0.mean)} → <b>${fmt(s1.mean)}</b></td>
        <td>${s0.cv !== null ? fmt(s0.cv, 1) + "%" : "—"} → <b>${s1.cv !== null ? fmt(s1.cv, 1) + "%" : "—"}</b></td>
      </tr>`;
    });
    html += `</tbody>`;
    el.innerHTML = html;
  }

  function countTotalNAs(rows) {
    let cnt = 0;
    rows.forEach(r => {
      state.columns.forEach(c => {
        if (r[c] === null || r[c] === undefined || r[c] === "") cnt++;
      });
    });
    return cnt;
  }

  function applyStep1NA() {
    const selectedTokens = Array.from(document.querySelectorAll(".na-tok-chk:checked")).map(el => el.value);
    const custom = $("custom-na-tokens").value.split(",").map(s => s.trim()).filter(Boolean);
    const naTokens = [...DataEngine.DEFAULT_NA_TOKENS, ...selectedTokens, ...custom];

    const domainBounds = {};
    document.querySelectorAll("#na-bounds-list .bound-row[data-col]").forEach(rowEl => {
      const col = rowEl.dataset.col;
      const minV = rowEl.querySelector(".bnd-min").value;
      const maxV = rowEl.querySelector(".bnd-max").value;
      if (minV !== "" || maxV !== "") {
        domainBounds[col] = { min: minV, max: maxV };
      }
    });

    const res = DataEngine.applyNAConversion(state.rawRows, state.columns, state.profiles, {
      naTokens,
      trimStrings: $("chk-trim").checked,
      negativesToNA: $("chk-negatives").checked,
      removeDuplicates: $("chk-dedup").checked,
      domainBounds
    });

    state.naRows = res.rows;
    state.outlierRows = null;
    state.activeRows = res.rows.map(r => ({ ...r }));
    state.stage = "na";
    state.outlierCellSet = new Set();
    state.imputedCellSet = new Set();
    state.detectedOutliers = [];
    state.page = 1;

    updateStatusBadge();
    refreshCategoryFilters();
    renderAll();
  }

  function applyStep2Outliers() {
    const base = state.naRows ? state.naRows : state.rawRows;
    const method = $("outlier-method").value;
    const param = Number($("outlier-param").value) || 1.5;
    const groupByCol = $("outlier-group").value;
    const action = $("outlier-action").value;

    const res = DataEngine.processOutliers(base, state.numCols, {
      method, param, groupByCol, action
    });

    state.outlierRows = res.rows;
    state.activeRows = res.rows.map(r => ({ ...r }));
    state.detectedOutliers = res.detected;
    state.outlierCellSet = action === "mark" ? res.outlierCellSet : new Set();
    state.imputedCellSet = new Set();
    state.stage = "outliers";
    state.page = 1;

    $("outlier-summary").innerHTML = `Se detectaron <b>${res.detected.length}</b> outliers (${method.toUpperCase()}, k=${param}, ${groupByCol || "Global"}). Acción: <b>${action}</b>.`;
    updateStatusBadge();
    refreshCategoryFilters();
    renderAll();
  }

  function undoOutliers() {
    if (state.naRows) {
      state.outlierRows = null;
      state.activeRows = state.naRows.map(r => ({ ...r }));
      state.stage = "na";
    } else {
      restoreToRaw();
    }
    state.detectedOutliers = [];
    state.outlierCellSet = new Set();
    state.imputedCellSet = new Set();
    $("outlier-summary").textContent = "Outliers restaurados (regla quitada).";
    updateStatusBadge();
    refreshCategoryFilters();
    renderAll();
  }

  function applyStep3Impute() {
    const base = state.outlierRows || state.naRows || state.rawRows;
    const method = $("impute-method").value;
    const groupByCol = $("impute-group").value;

    if (method === "none") {
      undoImputation();
      return;
    }

    const res = DataEngine.imputeMissingValues(base, state.columns, state.profiles, {
      method,
      groupByCol,
      dateCol: state.dateCol,
      targetCols: state.numCols
    });

    state.activeRows = res.rows;
    state.imputedCellSet = res.imputedCellSet;
    state.stage = "imputed";
    state.page = 1;

    $("impute-summary").innerHTML = `Se imputaron <b>${res.imputedCount}</b> celdas faltantes usando <b>${method.toUpperCase()}</b> (${groupByCol || "Global"}).`;
    updateStatusBadge();
    renderAll();
  }

  function undoImputation() {
    const base = state.outlierRows || state.naRows || state.rawRows;
    state.activeRows = base.map(r => ({ ...r }));
    state.imputedCellSet = new Set();
    state.stage = state.outlierRows ? "outliers" : (state.naRows ? "na" : "raw");
    $("impute-summary").textContent = "Imputación quitada. Trabajando con NAs reales.";
    updateStatusBadge();
    renderAll();
  }

  function runQuickAutoClean() {
    applyStep1NA();
    $("outlier-method").value = "mad";
    $("outlier-param").value = "3.5";
    $("outlier-action").value = "to_na";
    applyStep2Outliers();
    $("impute-method").value = "median";
    applyStep3Impute();
  }

  function renderNASummaryTable() {
    const rows = state.activeRows;
    const total = rows.length || 1;
    let html = `<thead><tr><th>Columna</th><th>Tipo</th><th>Válidos</th><th>NAs</th><th>% NAs</th></tr></thead><tbody>`;
    state.columns.forEach(col => {
      let na = 0;
      rows.forEach(r => {
        if (r[col] === null || r[col] === undefined || r[col] === "") na++;
      });
      const pct = (na / total) * 100;
      html += `<tr>
        <td><b>${escapeHtml(col)}</b></td>
        <td>${state.profiles[col].type}</td>
        <td>${total - na}</td>
        <td>${na}</td>
        <td>${pct.toFixed(1)}%</td>
      </tr>`;
    });
    html += `</tbody>`;
    $("na-summary-table").innerHTML = html;
  }

  function renderOutlierListTable() {
    $("outlier-count-badge").textContent = state.detectedOutliers.length;
    if (!state.detectedOutliers.length) {
      $("outlier-list-table").innerHTML = `<tbody><tr><td style="color:var(--muted);">No hay outliers marcados/detectados.</td></tr></tbody>`;
      return;
    }
    let html = `<thead><tr><th>Fila</th><th>Grupo</th><th>Equipo</th><th>Variable</th><th>Valor</th><th>Límites</th></tr></thead><tbody>`;
    state.detectedOutliers.slice(0, 150).forEach(o => {
      html += `<tr>
        <td>#${o.rowIndex + 1}</td>
        <td>${escapeHtml(o.group)}</td>
        <td>${escapeHtml(o.equipo)}</td>
        <td><b>${escapeHtml(o.col)}</b></td>
        <td class="cell-outlier">${fmt(o.value, 2)}</td>
        <td>[${fmt(o.low, 1)}, ${fmt(o.high, 1)}]</td>
      </tr>`;
    });
    html += `</tbody>`;
    $("outlier-list-table").innerHTML = html;
  }

  function renderPreviewTable() {
    const q = state.searchQuery.trim().toLowerCase();
    const indexed = state.activeRows.map((r, i) => ({ r, i }));
    const filtered = q
      ? indexed.filter(({ r }) => state.columns.some(c => String(r[c] ?? "").toLowerCase().includes(q)))
      : indexed;

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * state.pageSize;
    const slice = filtered.slice(start, start + state.pageSize);

    let html = `<thead><tr><th>#</th>${state.columns.map(c => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead><tbody>`;
    slice.forEach(({ r, i }) => {
      html += `<tr><td>${i + 1}</td>`;
      state.columns.forEach(c => {
        const val = r[c];
        const key = `${i}|${c}`;
        if (val === null || val === undefined || val === "") {
          html += `<td class="cell-na">NA</td>`;
        } else if (state.outlierCellSet.has(key)) {
          html += `<td class="cell-outlier" title="Outlier detectado">${escapeHtml(val)}</td>`;
        } else if (state.imputedCellSet.has(key)) {
          html += `<td class="cell-imputed" title="Valor imputado">${escapeHtml(val)}</td>`;
        } else {
          html += `<td>${escapeHtml(val)}</td>`;
        }
      });
      html += `</tr>`;
    });
    html += `</tbody>`;
    $("data-preview-table").innerHTML = html;
    $("preview-info").textContent = `Mostrando ${slice.length} de ${filtered.length} registros (Página ${state.page} de ${totalPages})`;
  }

  // ==================== FILTROS GLOBALES (TAB 2, 3 y 4) ====================
  function getGlobalFilteredRows() {
    const destChks = document.querySelectorAll(".dest-chk");
    const checkedDest = new Set(Array.from(document.querySelectorAll(".dest-chk:checked")).map(el => el.value));
    const eqChks = document.querySelectorAll(".eq-chk");
    const checkedEq = new Set(Array.from(document.querySelectorAll(".eq-chk:checked")).map(el => el.value));

    const yFrom = $("flt-year-from").value !== "" ? Number($("flt-year-from").value) : null;
    const yTo = $("flt-year-to").value !== "" ? Number($("flt-year-to").value) : null;
    const dFrom = $("exp-date-from").value ? new Date($("exp-date-from").value + "T00:00:00") : null;
    const dTo = $("exp-date-to").value ? new Date($("exp-date-to").value + "T23:59:59") : null;
    const yearCol = state.columns.find(c => /^a[ñn]o$/i.test(c.trim()));

    const filtered = state.activeRows.filter(r => {
      if (state.destCol && destChks.length > 0 && !checkedDest.has(String(r[state.destCol] ?? "").trim())) return false;
      if (state.equipCol && eqChks.length > 0 && !checkedEq.has(String(r[state.equipCol] ?? "").trim())) return false;

      if (yFrom !== null || yTo !== null) {
        let yr = null;
        if (yearCol && DataEngine.isNumericStrict(r[yearCol])) yr = Number(r[yearCol]);
        else if (state.dateCol) {
          const d = DataEngine.parseSpanishOrAnyDate(r[state.dateCol]);
          if (d) yr = d.getFullYear();
        }
        if (yr === null) return false;
        if (yFrom !== null && yr < yFrom) return false;
        if (yTo !== null && yr > yTo) return false;
      }

      if ((dFrom || dTo) && state.dateCol) {
        const d = DataEngine.parseSpanishOrAnyDate(r[state.dateCol]);
        if (!d) return false;
        if (dFrom && d < dFrom) return false;
        if (dTo && d > dTo) return false;
      }
      return true;
    });

    $("global-filter-count").textContent = `Mostrando ${fmt(filtered.length, 0)} de ${fmt(state.activeRows.length, 0)} registros`;
    return filtered;
  }

  function renderExplorer() {
    const rows = getGlobalFilteredRows();
    const mainVar = $("exp-var").value || state.numCols[0];
    const vals = rows.map(r => DataEngine.toNumber(r[mainVar]));
    const st = StatsEngine.descriptiveStats(vals, rows.length);
    const eqCount = getUniqueValues(rows, state.equipCol).length;

    $("exp-kpis").innerHTML = `
      <div class="kpi-card"><span>Registros filtrados</span><strong>${fmt(rows.length, 0)}</strong><small>${eqCount} equipos distintos</small></div>
      <div class="kpi-card"><span>Media (${escapeHtml(mainVar)})</span><strong>${fmt(st.mean)}</strong><small>DE: ${fmt(st.sd)} · CV: ${st.cv !== null ? fmt(st.cv, 1) + "%" : "—"}</small></div>
      <div class="kpi-card"><span>Mediana (RIC)</span><strong>${fmt(st.median)}</strong><small>RIC: ${fmt(st.iqr)} [${fmt(st.q1)} – ${fmt(st.q3)}]</small></div>
      <div class="kpi-card"><span>Rango [Mín – Máx]</span><strong>${fmt(st.min)} – ${fmt(st.max)}</strong><small>Válidos: ${st.n} (${(100 - st.naPct).toFixed(1)}%)</small></div>
    `;

    // Tabla de descriptivos para TODAS las variables numéricas
    let tbl = `<thead><tr>
      <th>Variable</th><th>n</th><th>% NAs</th><th>Media</th><th>DE</th><th>CV%</th>
      <th>Mín</th><th>Q1</th><th>Mediana</th><th>Q3</th><th>RIC</th><th>Máx</th><th>Asimetría</th><th>Curtosis</th>
    </tr></thead><tbody>`;
    state.numCols.forEach(col => {
      const colVals = rows.map(r => DataEngine.toNumber(r[col]));
      const s = StatsEngine.descriptiveStats(colVals, rows.length);
      tbl += `<tr>
        <td><b>${escapeHtml(col)}</b></td>
        <td>${s.n}</td>
        <td>${s.naPct.toFixed(1)}%</td>
        <td>${fmt(s.mean)}</td>
        <td>${fmt(s.sd)}</td>
        <td>${s.cv !== null ? fmt(s.cv, 1) + "%" : "—"}</td>
        <td>${fmt(s.min)}</td>
        <td>${fmt(s.q1)}</td>
        <td><b>${fmt(s.median)}</b></td>
        <td>${fmt(s.q3)}</td>
        <td>${fmt(s.iqr)}</td>
        <td>${fmt(s.max)}</td>
        <td>${fmt(s.skewness)}</td>
        <td>${fmt(s.kurtosis)}</td>
      </tr>`;
    });
    tbl += `</tbody>`;
    $("desc-stats-table").innerHTML = tbl;

    renderBoxplotSVG(rows, mainVar);
    renderHistogram(vals.filter(v => v !== null), mainVar);
    renderTimeSeries(rows, mainVar);
  }

  function renderBoxplotSVG(rows, varName) {
    const wrap = $("boxplot-svg-wrap");
    const groups = new Map();
    rows.forEach(r => {
      const g = String(r[state.equipCol] ?? "Todos").trim() || "Sin nombre";
      const v = DataEngine.toNumber(r[varName]);
      if (v !== null) {
        if (!groups.has(g)) groups.set(g, []);
        groups.get(g).push(v);
      }
    });

    const entries = Array.from(groups.entries()).filter(([, arr]) => arr.length >= 2);
    if (!entries.length) {
      wrap.innerHTML = `<p style="color:var(--muted); padding:20px;">No hay suficientes datos numéricos por equipo para dibujar el boxplot.</p>`;
      return;
    }

    const allVals = entries.flatMap(([, a]) => a);
    const refLine = $("exp-ref-line").value !== "" ? Number($("exp-ref-line").value) : null;
    let minV = Math.min(...allVals);
    let maxV = Math.max(...allVals);
    if (refLine !== null && Number.isFinite(refLine)) {
      minV = Math.min(minV, refLine);
      maxV = Math.max(maxV, refLine);
    }
    if (minV === maxV) { minV -= 1; maxV += 1; }
    const pad = (maxV - minV) * 0.08;
    minV -= pad; maxV += pad;

    const W = Math.max(560, entries.length * 95);
    const H = 330;
    const margin = { top: 20, right: 20, bottom: 75, left: 58 };
    const plotH = H - margin.top - margin.bottom;
    const yScale = v => margin.top + plotH - ((v - minV) / (maxV - minV)) * plotH;

    let svg = `<svg viewBox="0 0 ${W} ${H}" xmlns="http://www.w3.org/2000/svg">`;
    // Grid lines
    for (let t = 0; t <= 4; t++) {
      const val = minV + ((maxV - minV) * t) / 4;
      const y = yScale(val);
      svg += `<line x1="${margin.left}" y1="${y}" x2="${W - margin.right}" y2="${y}" stroke="#e7f1f4" />`;
      svg += `<text x="${margin.left - 8}" y="${y + 4}" text-anchor="end" font-size="10" fill="#64808e">${fmt(val, 1)}</text>`;
    }

    const stepX = (W - margin.left - margin.right) / entries.length;
    entries.forEach(([name, arr], idx) => {
      const s = StatsEngine.descriptiveStats(arr);
      const cx = margin.left + stepX * (idx + 0.5);
      const boxW = Math.min(40, stepX * 0.55);
      const lowFence = s.q1 - 1.5 * s.iqr;
      const highFence = s.q3 + 1.5 * s.iqr;
      const inliers = arr.filter(v => v >= lowFence && v <= highFence);
      const wLow = inliers.length ? Math.min(...inliers) : s.min;
      const wHigh = inliers.length ? Math.max(...inliers) : s.max;
      const outliers = arr.filter(v => v < lowFence || v > highFence);

      // Whisker
      svg += `<line x1="${cx}" y1="${yScale(wLow)}" x2="${cx}" y2="${yScale(wHigh)}" stroke="#328eb6" stroke-width="1.5"/>`;
      svg += `<line x1="${cx - boxW / 3}" y1="${yScale(wLow)}" x2="${cx + boxW / 3}" y2="${yScale(wLow)}" stroke="#328eb6" stroke-width="1.5"/>`;
      svg += `<line x1="${cx - boxW / 3}" y1="${yScale(wHigh)}" x2="${cx + boxW / 3}" y2="${yScale(wHigh)}" stroke="#328eb6" stroke-width="1.5"/>`;

      // Box Q1..Q3
      const yTop = yScale(s.q3);
      const yBot = yScale(s.q1);
      svg += `<rect x="${cx - boxW / 2}" y="${yTop}" width="${boxW}" height="${Math.max(2, yBot - yTop)}" fill="#d7f1f9" stroke="#328eb6" stroke-width="1.8" rx="4"/>`;
      // Median
      svg += `<line x1="${cx - boxW / 2}" y1="${yScale(s.median)}" x2="${cx + boxW / 2}" y2="${yScale(s.median)}" stroke="#183d51" stroke-width="2.5"/>`;

      // Outliers
      outliers.slice(0, 30).forEach(ov => {
        svg += `<circle cx="${cx}" cy="${yScale(ov)}" r="3" fill="#c0392b" opacity="0.75"/>`;
      });

      const shortName = name.length > 14 ? name.slice(0, 13) + "…" : name;
      svg += `<text x="${cx}" y="${H - 52}" text-anchor="middle" font-size="10" font-weight="700" fill="#183d51" transform="rotate(-20 ${cx} ${H - 52})">${escapeHtml(shortName)}</text>`;
    });

    svg += `</svg>`;
    if (refLine !== null && Number.isFinite(refLine)) {
      const ry = yScale(refLine);
      const refSvg = `<line x1="${margin.left}" y1="${ry}" x2="${W - margin.right}" y2="${ry}" stroke="#c0392b" stroke-width="1.8" stroke-dasharray="6 4"/>
        <text x="${W - margin.right - 4}" y="${ry - 5}" text-anchor="end" font-size="10" font-weight="800" fill="#c0392b">Meta: ${fmt(refLine, 1)}</text>`;
      svg = svg.replace("</svg>", refSvg + "</svg>");
    }
    wrap.innerHTML = svg;

    // Conclusión automática del Boxplot
    const medSorted = entries.map(([name, arr]) => ({ name, s: StatsEngine.descriptiveStats(arr) }))
      .sort((a, b) => (b.s.median ?? 0) - (a.s.median ?? 0));
    const highest = medSorted[0];
    const lowest = medSorted[medSorted.length - 1];
    const mostVar = [...medSorted].sort((a, b) => (b.s.iqr ?? 0) - (a.s.iqr ?? 0))[0];
    const leastVar = [...medSorted].sort((a, b) => (a.s.iqr ?? 0) - (b.s.iqr ?? 0))[0];
    $("conc-boxplot").innerHTML = `<strong>Conclusión (Boxplot):</strong> Entre ${entries.length} equipos analizados para <b>${escapeHtml(varName)}</b>, la mediana más alta corresponde a <b>${escapeHtml(highest.name)}</b> (${fmt(highest.s.median)}) y la más baja a <b>${escapeHtml(lowest.name)}</b> (${fmt(lowest.s.median)}). La mayor dispersión intercuartílica (RIC) se observa en <b>${escapeHtml(mostVar.name)}</b> (RIC=${fmt(mostVar.s.iqr)}), mientras que <b>${escapeHtml(leastVar.name)}</b> presenta la distribución más compacta (RIC=${fmt(leastVar.s.iqr)}).`;
  }

  function renderHistogram(vals, varName) {
    destroyChart("hist");
    if (!vals.length) {
      $("conc-hist").textContent = "Sin datos numéricos suficientes para construir el histograma.";
      return;
    }
    const bins = Math.min(18, Math.max(6, Math.ceil(Math.sqrt(vals.length))));
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    const span = max - min || 1;
    const step = span / bins;
    const counts = new Array(bins).fill(0);
    vals.forEach(v => {
      let b = Math.floor((v - min) / step);
      if (b >= bins) b = bins - 1;
      counts[b]++;
    });
    const labels = counts.map((_, i) => `${fmt(min + (i + 0.5) * step, 1)}`);

    state.charts.hist = new Chart($("hist-chart"), {
      data: {
        labels,
        datasets: [
          {
            type: "bar",
            label: `Histograma (${varName})`,
            data: counts,
            backgroundColor: "rgba(91, 180, 207, 0.55)",
            borderColor: "#328eb6",
            borderWidth: 1,
            borderRadius: 4
          },
          {
            type: "line",
            label: "Polígono de frecuencias",
            data: counts,
            borderColor: "#183d51",
            backgroundColor: "#183d51",
            borderWidth: 2,
            tension: 0.25,
            pointRadius: 3
          }
        ]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });

    const st = StatsEngine.descriptiveStats(vals);
    const skewTxt = st.skewness === null ? "indeterminada" : (st.skewness > 0.5 ? "asimétrica positiva (sesgada a la derecha)" : st.skewness < -0.5 ? "asimétrica negativa (sesgada a la izquierda)" : "aproximadamente simétrica");
    const maxBinIdx = counts.indexOf(Math.max(...counts));
    $("conc-hist").innerHTML = `<strong>Conclusión (Histograma y Polígono):</strong> La distribución de <b>${escapeHtml(varName)}</b> (n=${st.n}) es <b>${skewTxt}</b> (asimetría=${fmt(st.skewness)}, curtosis=${fmt(st.kurtosis)}). El intervalo modal se centra alrededor de <b>${labels[maxBinIdx]}</b> (${counts[maxBinIdx]} observaciones), con media=${fmt(st.mean)} y mediana=${fmt(st.median)}.`;
  }

  function renderTimeSeries(rows, varName) {
    destroyChart("time");
    if (!state.dateCol) return;
    const byEquip = new Map();
    const allDates = new Set();

    rows.forEach(r => {
      const d = DataEngine.parseSpanishOrAnyDate(r[state.dateCol]);
      const v = DataEngine.toNumber(r[varName]);
      if (!d || v === null) return;
      const iso = DataEngine.formatDateISO(d);
      const eq = String(r[state.equipCol] ?? "Global").trim();
      allDates.add(iso);
      if (!byEquip.has(eq)) byEquip.set(eq, new Map());
      byEquip.get(eq).set(iso, v);
    });

    const sortedDates = Array.from(allDates).sort();
    const palette = ["#328eb6", "#e67e22", "#1f8a5b", "#9b59b6", "#c0392b", "#16a085", "#2c3e50", "#d35400"];
    const datasets = Array.from(byEquip.entries()).slice(0, 8).map(([eq, dateMap], idx) => ({
      label: eq,
      data: sortedDates.map(dt => dateMap.has(dt) ? dateMap.get(dt) : null),
      borderColor: palette[idx % palette.length],
      backgroundColor: palette[idx % palette.length],
      tension: 0.2,
      spanGaps: true,
      pointRadius: 2
    }));

    const refLine = $("exp-ref-line").value !== "" ? Number($("exp-ref-line").value) : null;
    if (refLine !== null && Number.isFinite(refLine) && sortedDates.length) {
      datasets.push({
        label: `Meta (${refLine})`,
        data: sortedDates.map(() => refLine),
        borderColor: "#c0392b",
        borderDash: [6, 4],
        borderWidth: 2,
        pointRadius: 0
      });
    }

    state.charts.time = new Chart($("time-chart"), {
      type: "line",
      data: { labels: sortedDates, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: "index", intersect: false }
      }
    });

    if (sortedDates.length >= 2) {
      $("conc-time").innerHTML = `<strong>Conclusión (Serie Temporal):</strong> Se analizan <b>${sortedDates.length}</b> fechas desde <b>${sortedDates[0]}</b> hasta <b>${sortedDates[sortedDates.length - 1]}</b> para ${datasets.length} equipos en <b>${escapeHtml(varName)}</b>, permitiendo identificar tendencias, cambios de régimen o picos puntuales en el tiempo.`;
    } else {
      $("conc-time").textContent = "No hay suficientes fechas válidas en la selección actual para concluir sobre la evolución temporal.";
    }
  }

  // ==================== TAB 3: MEJOR CALDERA / RANKING ====================
  function renderSingleExtraInputs() {
    const mode = $("single-mode").value;
    const wrap = $("single-extra-inputs");
    if (mode === "target") {
      wrap.innerHTML = `<div style="flex:1;"><label class="field-label">Valor Objetivo</label><input type="number" id="single-target" value="11" step="0.1"></div>`;
      $("single-target").addEventListener("input", renderSingleRanking);
    } else if (mode === "range") {
      wrap.innerHTML = `
        <div style="flex:1;"><label class="field-label">Mín Óptimo</label><input type="number" id="single-min" value="10.5" step="0.1"></div>
        <div style="flex:1;"><label class="field-label">Máx Óptimo</label><input type="number" id="single-max" value="11.5" step="0.1"></div>
      `;
      $("single-min").addEventListener("input", renderSingleRanking);
      $("single-max").addEventListener("input", renderSingleRanking);
    } else {
      wrap.innerHTML = "";
    }
  }

  function getRankingRows() {
    return getGlobalFilteredRows();
  }

  function renderSingleRanking() {
    const rows = getRankingRows();
    const groupCol = $("rank-groupby").value || state.equipCol;
    const col = $("single-var").value;
    const mode = $("single-mode").value;
    if (!col || !groupCol) return;

    const crit = {
      col,
      mode,
      weight: 100,
      target: $("single-target") ? Number($("single-target").value) : 0,
      minOpt: $("single-min") ? Number($("single-min").value) : 0,
      maxOpt: $("single-max") ? Number($("single-max").value) : 100
    };

    const ranked = StatsEngine.rankEntities(rows, groupCol, [crit]);
    const medals = ["🥇", "🥈", "🥉"];

    $("single-podium").innerHTML = ranked.slice(0, 3).map((item, idx) => {
      const b = item.breakdown[0];
      return `<div class="podium-card ${idx === 0 ? "first" : ""}">
        <div class="podium-rank">${medals[idx]} #${idx + 1}</div>
        <div class="podium-name">${escapeHtml(item.entity)}</div>
        <div class="podium-score">${item.finalScore.toFixed(1)} <small style="font-size:12px;">pts</small></div>
        <div style="font-size:11.5px; color:var(--muted); margin-top:4px;">
          Media: <b>${fmt(b.mean)}</b> · CV: <b>${b.cv !== null ? fmt(b.cv, 1) + "%" : "—"}</b> · n=${b.n}
        </div>
      </div>`;
    }).join("") || `<p style="color:var(--muted);">Sin datos suficientes para comparar.</p>`;

    let tbl = `<thead><tr><th>#</th><th>Equipo</th><th>Puntaje</th><th>Media</th><th>Mediana</th><th>DE</th><th>CV%</th><th>% En Rango</th><th>n</th></tr></thead><tbody>`;
    ranked.forEach((item, idx) => {
      const b = item.breakdown[0];
      tbl += `<tr>
        <td><b>${idx + 1}</b></td>
        <td><b>${escapeHtml(item.entity)}</b></td>
        <td><b>${item.finalScore.toFixed(1)}</b></td>
        <td>${fmt(b.mean)}</td>
        <td>${fmt(b.median)}</td>
        <td>${fmt(b.sd)}</td>
        <td>${b.cv !== null ? fmt(b.cv, 1) + "%" : "—"}</td>
        <td>${b.pctInRange !== null ? fmt(b.pctInRange, 1) + "%" : "—"}</td>
        <td>${b.n}</td>
      </tr>`;
    });
    tbl += `</tbody>`;
    $("single-rank-table").innerHTML = tbl;

    destroyChart("singleRank");
    state.charts.singleRank = new Chart($("single-rank-chart"), {
      type: "bar",
      data: {
        labels: ranked.map(r => r.entity),
        datasets: [{
          label: `Puntaje en ${col} (0–100)`,
          data: ranked.map(r => Number(r.finalScore.toFixed(2))),
          backgroundColor: ranked.map((_, i) => i === 0 ? "#1f8a5b" : "#5bb4cf"),
          borderRadius: 6
        }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        scales: { x: { min: 0, max: 100 } }
      }
    });

    if (ranked.length >= 2) {
      const top = ranked[0], last = ranked[ranked.length - 1];
      $("conc-single-rank").innerHTML = `<strong>Conclusión (Ranking por ${escapeHtml(col)}):</strong> <b>${escapeHtml(top.entity)}</b> lidera con <b>${top.finalScore.toFixed(1)}/100 pts</b> (media=${fmt(top.breakdown[0].mean)}, CV=${top.breakdown[0].cv !== null ? fmt(top.breakdown[0].cv, 1) + "%" : "—"}), superando a <b>${escapeHtml(last.entity)}</b> (${last.finalScore.toFixed(1)} pts).`;
    } else {
      $("conc-single-rank").textContent = "Se requieren al menos 2 equipos para establecer una comparación.";
    }
  }

  function buildCriteriaBuilder(preset = "calderas") {
    const wrap = $("criteria-builder");
    let html = `<div class="criteria-row" style="background:#f4fafc; font-weight:800; color:#5d7b89;">
      <span></span><span>Variable</span><span>Objetivo</span><span>Parámetro (Objetivo / Rango)</span><span>Peso</span>
    </div>`;

    state.numCols.forEach(col => {
      let checked = false;
      let mode = "min";
      let p1 = "";
      let p2 = "";
      let weight = 20;

      if (preset === "calderas") {
        if (/^ph$/i.test(col)) { checked = true; mode = "range"; p1 = "10.5"; p2 = "11.5"; weight = 25; }
        else if (/conductiv/i.test(col)) { checked = true; mode = "min"; weight = 20; }
        else if (/dureza/i.test(col)) { checked = true; mode = "min"; weight = 25; }
        else if (/sulfito/i.test(col)) { checked = true; mode = "range"; p1 = "20"; p2 = "50"; weight = 15; }
        else if (/s[ií]lice/i.test(col)) { checked = true; mode = "min"; weight = 15; }
      } else if (preset === "estabilidad") {
        if (/ph|conductiv|alcalinidad|sulfito|dureza/i.test(col)) {
          checked = true; mode = "stability"; weight = 20;
        }
      }

      html += `<div class="criteria-row" data-col="${escapeHtml(col)}">
        <input type="checkbox" class="crit-chk" ${checked ? "checked" : ""}>
        <b>${escapeHtml(col)}</b>
        <select class="crit-mode">
          <option value="min" ${mode === "min" ? "selected" : ""}>Minimizar promedio</option>
          <option value="max" ${mode === "max" ? "selected" : ""}>Maximizar promedio</option>
          <option value="stability" ${mode === "stability" ? "selected" : ""}>Mayor estabilidad (menor CV%)</option>
          <option value="target" ${mode === "target" ? "selected" : ""}>Cercano a objetivo</option>
          <option value="range" ${mode === "range" ? "selected" : ""}>% dentro de rango [Mín, Máx]</option>
        </select>
        <div style="display:flex; gap:4px;">
          <input type="number" class="crit-p1" placeholder="Mín/Obj" value="${p1}" step="0.1">
          <input type="number" class="crit-p2" placeholder="Máx" value="${p2}" step="0.1">
        </div>
        <input type="number" class="crit-w" value="${weight}" min="0" max="100">
      </div>`;
    });

    wrap.innerHTML = html;
    renderMultiRanking();
  }

  function renderMultiRanking() {
    const rows = getRankingRows();
    const groupCol = $("rank-groupby").value || state.equipCol;
    const criteria = [];

    document.querySelectorAll("#criteria-builder .criteria-row[data-col]").forEach(rowEl => {
      const chk = rowEl.querySelector(".crit-chk");
      if (!chk || !chk.checked) return;
      criteria.push({
        col: rowEl.dataset.col,
        mode: rowEl.querySelector(".crit-mode").value,
        minOpt: rowEl.querySelector(".crit-p1").value,
        target: rowEl.querySelector(".crit-p1").value,
        maxOpt: rowEl.querySelector(".crit-p2").value,
        weight: Number(rowEl.querySelector(".crit-w").value) || 0
      });
    });

    if (!criteria.length) {
      $("multi-conclusion").textContent = "Selecciona al menos un criterio para calcular el ranking multi-criterio.";
      $("multi-rank-table").innerHTML = "";
      destroyChart("radar");
      return;
    }

    const ranked = StatsEngine.rankEntities(rows, groupCol, criteria);
    if (!ranked.length) {
      $("multi-conclusion").textContent = "No hay suficientes datos válidos para calcular el ranking con los filtros actuales.";
      return;
    }

    const best = ranked[0];
    const topCrits = best.breakdown
      .filter(b => b.score !== null)
      .sort((a, b) => b.score - a.score)
      .slice(0, 2)
      .map(b => `${b.col} (${b.score.toFixed(0)}/100)`)
      .join(" y ");

    $("multi-conclusion").innerHTML = `
      <strong>Conclusión Automática:</strong> Bajo la combinación de ${criteria.length} criterios seleccionados,
      el mejor equipo es <b>${escapeHtml(best.entity)}</b> con un índice global de <b>${best.finalScore.toFixed(1)} / 100 pts</b>
      (n=${best.rowCount} registros), destacando principalmente en <b>${escapeHtml(topCrits)}</b>.
    `;

    let tbl = `<thead><tr><th>#</th><th>Equipo</th><th>Índice Global</th>${criteria.map(c => `<th>${escapeHtml(c.col)}</th>`).join("")}</tr></thead><tbody>`;
    ranked.forEach((item, idx) => {
      tbl += `<tr>
        <td><b>${idx + 1}</b></td>
        <td><b>${escapeHtml(item.entity)}</b></td>
        <td><strong style="color:var(--ok);">${item.finalScore.toFixed(1)}</strong></td>
        ${item.breakdown.map(b => `<td>${b.score !== null ? `${b.score.toFixed(0)} pts <small style="color:var(--muted);">(${fmt(b.mean)})</small>` : "—"}</td>`).join("")}
      </tr>`;
    });
    tbl += `</tbody>`;
    $("multi-rank-table").innerHTML = tbl;

    // Radar Chart comparando Top 4
    destroyChart("radar");
    const palette = ["#1f8a5b", "#328eb6", "#e67e22", "#9b59b6"];
    state.charts.radar = new Chart($("radar-chart"), {
      type: "radar",
      data: {
        labels: criteria.map(c => c.col),
        datasets: ranked.slice(0, 4).map((item, idx) => ({
          label: `${idx + 1}. ${item.entity}`,
          data: item.breakdown.map(b => b.score !== null ? Number(b.score.toFixed(1)) : 0),
          borderColor: palette[idx % palette.length],
          backgroundColor: palette[idx % palette.length] + "22",
          borderWidth: 2
        }))
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: { r: { min: 0, max: 100 } }
      }
    });

    $("conc-radar").innerHTML = `<strong>Conclusión (Gráfico Radar):</strong> El perfil multidimensional compara las ${Math.min(4, ranked.length)} mejores calderas en ${criteria.length} dimensiones simultáneas. <b>${escapeHtml(best.entity)}</b> presenta el polígono más equilibrado y cercano a 100 puntos en los criterios de mayor peso.`;
  }

  // ==================== TAB 4: ESTADÍSTICA ANALÍTICA AVANZADA ====================
  function renderAdvancedStats() {
    const rows = getGlobalFilteredRows();
    const varName = $("adv-var").value || state.numCols[0];
    const groupCol = $("adv-group").value || state.equipCol;

    // ANOVA & Kruskal-Wallis
    const groupsMap = new Map();
    rows.forEach(r => {
      const g = String(r[groupCol] ?? "").trim();
      const v = DataEngine.toNumber(r[varName]);
      if (g && v !== null) {
        if (!groupsMap.has(g)) groupsMap.set(g, []);
        groupsMap.get(g).push(v);
      }
    });

    const anova = StatsEngine.oneWayAnova(groupsMap);
    const kw = StatsEngine.kruskalWallis(groupsMap);

    if (anova && kw) {
      $("anova-kpis").innerHTML = `
        <div class="kpi-card"><span>Estadístico F (ANOVA)</span><strong>${fmt(anova.F, 3)}</strong><small>gl = (${anova.df1}, ${anova.df2})</small></div>
        <div class="kpi-card"><span>p-valor (ANOVA)</span><strong>${anova.pValue < 0.0001 ? "< 0.0001" : anova.pValue.toFixed(4)}</strong><small>${anova.pValue < 0.05 ? "Significativo (p < 0.05)" : "No significativo"}</small></div>
        <div class="kpi-card"><span>Tamaño del efecto (η²)</span><strong>${(anova.etaSq * 100).toFixed(1)}%</strong><small>Varianza explicada por grupo</small></div>
        <div class="kpi-card"><span>Kruskal-Wallis (H)</span><strong>${fmt(kw.H, 3)}</strong><small>p = ${kw.pValue < 0.0001 ? "< 0.0001" : kw.pValue.toFixed(4)} (no paramétrico)</small></div>
      `;
      const sig = kw.pValue < 0.05 || anova.pValue < 0.05;
      $("anova-conclusion").className = sig ? "note-box ok" : "note-box";
      $("anova-conclusion").innerHTML = sig
        ? `<strong>Interpretación:</strong> Existen diferencias estadísticamente significativas en <b>${escapeHtml(varName)}</b> entre los grupos de <b>${escapeHtml(groupCol)}</b> (p &lt; 0.05). El factor grupo explica el <b>${(anova.etaSq * 100).toFixed(1)}%</b> de la variabilidad total.`
        : `<strong>Interpretación:</strong> No se detecta evidencia estadística suficiente (p ≥ 0.05) para afirmar que las medias/medianas de <b>${escapeHtml(varName)}</b> difieran entre grupos.`;
    } else {
      $("anova-kpis").innerHTML = "";
      $("anova-conclusion").textContent = "Se necesitan al menos 2 grupos con ≥2 observaciones válidas para ejecutar ANOVA y Kruskal-Wallis.";
    }

    // Matriz de Correlación
    const corrType = $("corr-type").value;
    const cols = state.numCols.slice(0, 10);
    let corrHtml = `<thead><tr><th>Variable</th>${cols.map(c => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead><tbody>`;
    cols.forEach(c1 => {
      const v1 = rows.map(r => DataEngine.toNumber(r[c1]));
      corrHtml += `<tr><td><b>${escapeHtml(c1)}</b></td>`;
      cols.forEach(c2 => {
        const v2 = rows.map(r => DataEngine.toNumber(r[c2]));
        const res = StatsEngine.pearsonAndRegression(v1, v2);
        const val = corrType === "spearman" ? res.spearman : res.r;
        if (val === null) {
          corrHtml += `<td class="corr-cell">—</td>`;
        } else {
          const alpha = Math.min(0.85, Math.abs(val) * 0.85);
          const bg = val >= 0 ? `rgba(50, 142, 182, ${alpha})` : `rgba(192, 57, 43, ${alpha})`;
          const color = Math.abs(val) > 0.45 ? "#fff" : "#183d51";
          corrHtml += `<td class="corr-cell" style="background:${bg}; color:${color};">${val.toFixed(2)}</td>`;
        }
      });
      corrHtml += `</tr>`;
    });
    corrHtml += `</tbody>`;
    $("corr-matrix-table").innerHTML = corrHtml;

    renderInfluenceRanking(rows);
    renderScatterAndRegression(rows);
  }

  function renderInfluenceRanking(rows) {
    const target = $("influence-target").value;
    if (!target) return;
    const predictors = state.numCols.filter(c => c !== target && !/molibdato|hierro/i.test(c));
    const yVals = rows.map(r => DataEngine.toNumber(r[target]));
    const mult = StatsEngine.multipleRegressionBeta(rows, target, predictors);

    const list = predictors.map(col => {
      const xVals = rows.map(r => DataEngine.toNumber(r[col]));
      const reg = StatsEngine.pearsonAndRegression(xVals, yVals);
      const beta = mult && mult.betas[col] !== undefined ? mult.betas[col] : null;
      return {
        col,
        n: reg.n,
        r: reg.r,
        r2: reg.r2,
        spearman: reg.spearman,
        beta,
        score: Math.abs(beta !== null ? beta : (reg.r ?? 0))
      };
    }).filter(x => x.r !== null).sort((a, b) => Math.abs(b.r) - Math.abs(a.r));

    let html = `<thead><tr><th>#</th><th>Variable Predictora</th><th>Pearson r</th><th>Spearman ρ</th><th>R² Individual</th><th>β Estandarizado (Reg. Múltiple)</th><th>n</th></tr></thead><tbody>`;
    list.forEach((item, idx) => {
      html += `<tr>
        <td><b>${idx + 1}</b></td>
        <td><b>${escapeHtml(item.col)}</b></td>
        <td>${item.r.toFixed(3)}</td>
        <td>${item.spearman.toFixed(3)}</td>
        <td>${(item.r2 * 100).toFixed(1)}%</td>
        <td>${item.beta !== null ? item.beta.toFixed(3) : "—"}</td>
        <td>${item.n}</td>
      </tr>`;
    });
    html += `</tbody>`;
    $("influence-table").innerHTML = html;

    if (list.length) {
      const top = list[0];
      const topBeta = mult ? [...list].sort((a, b) => Math.abs(b.beta ?? 0) - Math.abs(a.beta ?? 0))[0] : null;
      $("conc-influence").innerHTML = `<strong>Conclusión (Influencia sobre ${escapeHtml(target)}):</strong> La variable con mayor correlación bivariada es <b>${escapeHtml(top.col)}</b> (|r|=${Math.abs(top.r).toFixed(3)}, R²=${(top.r2 * 100).toFixed(1)}%, ρ=${top.spearman.toFixed(3)}). ${topBeta && mult ? `En el modelo conjunto de regresión múltiple (R²=${(mult.r2 * 100).toFixed(1)}%, n=${mult.n}), el mayor peso estandarizado corresponde a <b>${escapeHtml(topBeta.col)}</b> (β=${topBeta.beta.toFixed(3)}).` : ""}`;
    } else {
      $("conc-influence").textContent = "No hay suficientes datos válidos para calcular el ranking de influencia.";
    }
  }

  function renderScatterAndRegression(rows) {
    destroyChart("scatter");
    const xCol = $("reg-x").value;
    const yCol = $("reg-y").value;
    if (!xCol || !yCol) return;

    const pts = [];
    const xs = [];
    const ys = [];
    rows.forEach(r => {
      const x = DataEngine.toNumber(r[xCol]);
      const y = DataEngine.toNumber(r[yCol]);
      if (x !== null && y !== null) {
        pts.push({ x, y });
        xs.push(x);
        ys.push(y);
      }
    });

    const reg = StatsEngine.pearsonAndRegression(xs, ys);
    if (reg.n < 3) {
      $("reg-stats").textContent = "No hay suficientes pares (X, Y) válidos para calcular la regresión.";
      return;
    }

    const sign = reg.intercept >= 0 ? "+" : "-";
    $("reg-stats").innerHTML = `
      <b>Ecuación:</b> ŷ = ${reg.slope.toFixed(4)}·x ${sign} ${Math.abs(reg.intercept).toFixed(2)}
      · <b>R²:</b> ${(reg.r2 * 100).toFixed(1)}%
      · <b>Pearson r:</b> ${reg.r.toFixed(3)}
      · <b>Spearman ρ:</b> ${reg.spearman.toFixed(3)} (n=${reg.n})
    `;

    const minX = Math.min(...xs);
    const maxX = Math.max(...xs);
    const linePts = [
      { x: minX, y: reg.slope * minX + reg.intercept },
      { x: maxX, y: reg.slope * maxX + reg.intercept }
    ];

    state.charts.scatter = new Chart($("scatter-chart"), {
      type: "scatter",
      data: {
        datasets: [
          {
            label: `${yCol} vs ${xCol}`,
            data: pts.slice(0, 600),
            backgroundColor: "rgba(50, 142, 182, 0.55)",
            pointRadius: 3.5
          },
          {
            type: "line",
            label: "Recta de Regresión",
            data: linePts,
            borderColor: "#c0392b",
            borderWidth: 2,
            pointRadius: 0,
            fill: false
          }
        ]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });

    const strength = Math.abs(reg.r) >= 0.7 ? "fuerte" : Math.abs(reg.r) >= 0.4 ? "moderada" : "débil";
    const dir = reg.r >= 0 ? "positiva (directa)" : "negativa (inversa)";
    $("conc-scatter").innerHTML = `<strong>Conclusión (Regresión y Dispersión):</strong> Existe una relación lineal <b>${strength}</b> y <b>${dir}</b> entre <b>${escapeHtml(xCol)}</b> y <b>${escapeHtml(yCol)}</b> (r=${reg.r.toFixed(3)}, ρ=${reg.spearman.toFixed(3)}). El modelo explica el <b>${(reg.r2 * 100).toFixed(1)}%</b> de la variabilidad de ${escapeHtml(yCol)}.`;
  }

  // ==================== TAB 3: GALERÍA DE GRÁFICOS ESTADÍSTICOS ====================
  function setDefaultGfxRange(col) {
    const c = (col || "").toLowerCase();
    if (/^ph$/.test(c)) { $("gfx-min").value = 10.5; $("gfx-max").value = 11.5; }
    else if (/conductiv/.test(c)) { $("gfx-min").value = 1000; $("gfx-max").value = 2200; }
    else if (/dureza/.test(c)) { $("gfx-min").value = 0; $("gfx-max").value = 4; }
    else if (/sulfito/.test(c)) { $("gfx-min").value = 20; $("gfx-max").value = 50; }
    else if (/s[ií]lice/.test(c)) { $("gfx-min").value = 0; $("gfx-max").value = 80; }
    else if (/purga/.test(c)) { $("gfx-min").value = 0; $("gfx-max").value = 4; }
    else { $("gfx-min").value = 0; $("gfx-max").value = 500; }
  }

  function renderStatisticalGallery() {
    const rows = getGlobalFilteredRows();
    const varName = $("gfx-var").value || state.numCols[0];
    if (!varName) return;

    const vals = rows.map(r => DataEngine.toNumber(r[varName])).filter(v => v !== null);
    const st = StatsEngine.descriptiveStats(vals, rows.length);

    // 1. Histograma + Polígono de Frecuencia & 2. Ojiva Acumulada
    destroyChart("gfxPoly");
    destroyChart("gfxOgive");
    if (vals.length >= 3) {
      const bins = Math.min(16, Math.max(6, Math.ceil(Math.sqrt(vals.length))));
      const span = (st.max - st.min) || 1;
      const step = span / bins;
      const counts = new Array(bins).fill(0);
      vals.forEach(v => {
        let b = Math.floor((v - st.min) / step);
        if (b >= bins) b = bins - 1;
        counts[b]++;
      });
      const labels = counts.map((_, i) => fmt(st.min + (i + 0.5) * step, 1));
      let acc = 0;
      const cumPct = counts.map(c => {
        acc += c;
        return Number(((acc / vals.length) * 100).toFixed(1));
      });

      state.charts.gfxPoly = new Chart($("gfx-poly-chart"), {
        data: {
          labels,
          datasets: [
            { type: "bar", label: "Frecuencia absoluta", data: counts, backgroundColor: "rgba(91,180,207,0.5)", borderColor: "#328eb6", borderWidth: 1 },
            { type: "line", label: "Polígono de frecuencias", data: counts, borderColor: "#183d51", borderWidth: 2.2, tension: 0.2, pointRadius: 3 }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false }
      });

      const skewTxt = st.skewness === null ? "" : (st.skewness > 0.5 ? "sesgo positivo a la derecha" : st.skewness < -0.5 ? "sesgo negativo a la izquierda" : "forma aproximadamente simétrica");
      $("conc-gfx-poly").innerHTML = `<strong>Conclusión:</strong> En <b>${escapeHtml(varName)}</b> (n=${st.n}), la distribución presenta <b>${skewTxt}</b> (Asimetría=${fmt(st.skewness)}, Curtosis=${fmt(st.kurtosis)}). La media (${fmt(st.mean)}) y la mediana (${fmt(st.median)}) ${Math.abs((st.mean ?? 0) - (st.median ?? 0)) <= (st.sd ?? 0) * 0.25 ? "son cercanas, indicando baja distorsión por extremos" : "difieren notablemente, por lo que la mediana es mejor medida de tendencia central"}.`;

      state.charts.gfxOgive = new Chart($("gfx-ogive-chart"), {
        type: "line",
        data: {
          labels: counts.map((_, i) => fmt(st.min + (i + 1) * step, 1)),
          datasets: [{
            label: "% Acumulado (Ojiva)",
            data: cumPct,
            borderColor: "#1f8a5b",
            backgroundColor: "rgba(31,138,91,0.12)",
            fill: true,
            tension: 0.25,
            pointRadius: 3
          }]
        },
        options: { responsive: true, maintainAspectRatio: false, scales: { y: { min: 0, max: 100 } } }
      });

      $("conc-gfx-ogive").innerHTML = `<strong>Conclusión (Ojiva):</strong> El 25% de las mediciones de <b>${escapeHtml(varName)}</b> están por debajo de <b>${fmt(st.q1)}</b>, el 50% por debajo de <b>${fmt(st.median)}</b> (mediana) y el 75% por debajo de <b>${fmt(st.q3)}</b>.`;
    }

    // Tabla de frecuencias por intervalos explícita
    const fRows = StatsEngine.frequencyTable(vals);
    if (fRows.length) {
      let fHtml = `<thead><tr><th>Intervalo [Linf – Lsup)</th><th>Marca de clase (xᵢ)</th><th>fᵢ (Absoluta)</th><th>hᵢ (%)</th><th>Fᵢ (Acumulada)</th><th>Hᵢ (% Acum.)</th></tr></thead><tbody>`;
      fRows.forEach(r => {
        fHtml += `<tr>
          <td>[${fmt(r.linf, 2)} – ${fmt(r.lsup, 2)})</td>
          <td>${fmt(r.xi, 2)}</td>
          <td><b>${r.fi}</b></td>
          <td>${r.hi.toFixed(1)}%</td>
          <td>${r.Fi}</td>
          <td>${r.Hi.toFixed(1)}%</td>
        </tr>`;
      });
      fHtml += `</tbody>`;
      $("freq-table").innerHTML = fHtml;
    } else {
      $("freq-table").innerHTML = `<tbody><tr><td style="color:var(--muted);">Sin datos suficientes para tabla de frecuencias.</td></tr></tbody>`;
    }

    // 3. Comparación de Medias e Intervalo (±1 DE) & 4. Cumplimiento de Rango Óptimo
    destroyChart("gfxMeans");
    destroyChart("gfxCompliance");
    const groups = new Map();
    rows.forEach(r => {
      const g = String(r[state.equipCol] ?? "Global").trim();
      const v = DataEngine.toNumber(r[varName]);
      if (g && v !== null) {
        if (!groups.has(g)) groups.set(g, []);
        groups.get(g).push(v);
      }
    });

    const gEntries = Array.from(groups.entries()).filter(([, a]) => a.length >= 2);
    const minOpt = Number($("gfx-min").value);
    const maxOpt = Number($("gfx-max").value);

    if (gEntries.length) {
      const gStats = gEntries.map(([name, arr]) => ({
        name,
        s: StatsEngine.descriptiveStats(arr),
        inPct: (arr.filter(v => v >= minOpt && v <= maxOpt).length / arr.length) * 100
      }));

      state.charts.gfxMeans = new Chart($("gfx-means-chart"), {
        data: {
          labels: gStats.map(g => g.name),
          datasets: [
            { type: "bar", label: "Media", data: gStats.map(g => Number(g.s.mean.toFixed(2))), backgroundColor: "#5bb4cf", borderRadius: 5 },
            { type: "line", label: "Media + 1 DE", data: gStats.map(g => Number((g.s.mean + g.s.sd).toFixed(2))), borderColor: "#e67e22", borderDash: [5, 4], pointRadius: 3 },
            { type: "line", label: "Media - 1 DE", data: gStats.map(g => Number((g.s.mean - g.s.sd).toFixed(2))), borderColor: "#7c97a4", borderDash: [5, 4], pointRadius: 3 }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false }
      });

      const minCV = [...gStats].sort((a, b) => (a.s.cv ?? 999) - (b.s.cv ?? 999))[0];
      const maxMean = [...gStats].sort((a, b) => b.s.mean - a.s.mean)[0];
      $("conc-gfx-means").innerHTML = `<strong>Conclusión (Medias y Dispersión):</strong> <b>${escapeHtml(maxMean.name)}</b> registra el promedio más elevado (${fmt(maxMean.s.mean)} ± ${fmt(maxMean.s.sd)}), mientras que <b>${escapeHtml(minCV.name)}</b> muestra la mayor estabilidad relativa con el menor coeficiente de variación (CV=${minCV.s.cv !== null ? fmt(minCV.s.cv, 1) + "%" : "—"}).`;

      state.charts.gfxCompliance = new Chart($("gfx-compliance-chart"), {
        type: "bar",
        data: {
          labels: gStats.map(g => g.name),
          datasets: [
            { label: `% Dentro de [${minOpt}, ${maxOpt}]`, data: gStats.map(g => Number(g.inPct.toFixed(1))), backgroundColor: "#1f8a5b" },
            { label: "% Fuera de rango", data: gStats.map(g => Number((100 - g.inPct).toFixed(1))), backgroundColor: "#e58c8b" }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true }, y: { stacked: true, min: 0, max: 100 } } }
      });

      const bestComp = [...gStats].sort((a, b) => b.inPct - a.inPct)[0];
      const worstComp = [...gStats].sort((a, b) => a.inPct - b.inPct)[0];
      $("conc-gfx-compliance").innerHTML = `<strong>Conclusión (Cumplimiento de Rango [${minOpt}, ${maxOpt}]):</strong> El equipo con mayor cumplimiento operativo es <b>${escapeHtml(bestComp.name)}</b> (${bestComp.inPct.toFixed(1)}% dentro de rango), frente a <b>${escapeHtml(worstComp.name)}</b> (${worstComp.inPct.toFixed(1)}%).`;
    }

    // 5. Carta de Control Estadístico (Media ± 2σ y ± 3σ)
    destroyChart("gfxControl");
    if (vals.length >= 5 && st.sd > 0) {
      const seq = [];
      rows.forEach((r, idx) => {
        const v = DataEngine.toNumber(r[varName]);
        if (v === null) return;
        const d = state.dateCol ? DataEngine.parseSpanishOrAnyDate(r[state.dateCol]) : null;
        seq.push({ idx, date: d ? DataEngine.formatDateISO(d) : `#${idx + 1}`, v });
      });
      seq.sort((a, b) => a.date.localeCompare(b.date));
      const slice = seq.slice(-120);
      const ucl = st.mean + 3 * st.sd;
      const lcl = st.mean - 3 * st.sd;
      const outOfCtrl = slice.filter(p => p.v > ucl || p.v < lcl).length;

      state.charts.gfxControl = new Chart($("gfx-control-chart"), {
        type: "line",
        data: {
          labels: slice.map(p => p.date),
          datasets: [
            { label: varName, data: slice.map(p => p.v), borderColor: "#328eb6", pointRadius: 2.5, tension: 0.1 },
            { label: "LCS (+3σ)", data: slice.map(() => Number(ucl.toFixed(2))), borderColor: "#c0392b", borderDash: [6, 4], pointRadius: 0 },
            { label: "Media", data: slice.map(() => Number(st.mean.toFixed(2))), borderColor: "#1f8a5b", borderDash: [3, 3], pointRadius: 0 },
            { label: "LCI (-3σ)", data: slice.map(() => Number(lcl.toFixed(2))), borderColor: "#c0392b", borderDash: [6, 4], pointRadius: 0 }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false }
      });

      $("conc-gfx-control").innerHTML = outOfCtrl === 0
        ? `<strong>Conclusión (Carta de Control ±3σ):</strong> El proceso en <b>${escapeHtml(varName)}</b> se mantiene <b>bajo control estadístico</b> en las últimas ${slice.length} observaciones (0 puntos fuera de [${fmt(lcl)}, ${fmt(ucl)}]).`
        : `<strong>Conclusión (Carta de Control ±3σ):</strong> Se detectaron <b>${outOfCtrl}</b> observaciones fuera de los límites de control [${fmt(lcl)}, ${fmt(ucl)}] en las últimas ${slice.length} mediciones, señalando causas especiales de variación.`;
    }

    // 6. Diagrama de Pareto
    destroyChart("gfxPareto");
    const countsByEq = Array.from(groups.entries()).map(([name, arr]) => ({ name, n: arr.length }))
      .sort((a, b) => b.n - a.n);
    if (countsByEq.length) {
      const totalN = countsByEq.reduce((s, x) => s + x.n, 0);
      let acc = 0;
      const cum = countsByEq.map(x => { acc += x.n; return Number(((acc / totalN) * 100).toFixed(1)); });

      state.charts.gfxPareto = new Chart($("gfx-pareto-chart"), {
        data: {
          labels: countsByEq.map(x => x.name),
          datasets: [
            { type: "bar", label: "Registros válidos", data: countsByEq.map(x => x.n), backgroundColor: "#5bb4cf", yAxisID: "y" },
            { type: "line", label: "% Acumulado", data: cum, borderColor: "#d97706", borderWidth: 2, yAxisID: "y1" }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            y: { beginAtZero: true },
            y1: { position: "right", min: 0, max: 100, grid: { drawOnChartArea: false } }
          }
        }
      });

      $("conc-gfx-pareto").innerHTML = `<strong>Conclusión (Pareto):</strong> De ${totalN} mediciones válidas de <b>${escapeHtml(varName)}</b>, <b>${escapeHtml(countsByEq[0].name)}</b> concentra la mayor cantidad (${countsByEq[0].n} registros, ${((countsByEq[0].n / totalN) * 100).toFixed(1)}%).`;
    }
  }

  // ==================== TAB 6: ANÁLISIS INTEGRAL DE CALDERAS ====================
  function renderIntegralBoilers() {
    const rows = getGlobalFilteredRows();
    const groups = new Map();
    rows.forEach(r => {
      const eq = String(r[state.equipCol] ?? "").trim();
      if (!eq) return;
      if (!groups.has(eq)) groups.set(eq, []);
      groups.get(eq).push(r);
    });

    const keyVars = state.numCols.filter(c => !/molibdato|hierro/i.test(c)).slice(0, 8);
    const equips = Array.from(groups.keys());

    // Tabla maestra
    let tbl = `<thead><tr><th>Equipo / Caldera</th><th>n</th>${keyVars.map(v => `<th>${escapeHtml(v)}<br><small>Media ± DE (CV%)</small></th>`).join("")}</tr></thead><tbody>`;
    const eqSummary = [];

    equips.forEach(eq => {
      const eqRows = groups.get(eq);
      const varStats = {};
      tbl += `<tr><td><b>${escapeHtml(eq)}</b></td><td>${eqRows.length}</td>`;
      keyVars.forEach(v => {
        const vals = eqRows.map(r => DataEngine.toNumber(r[v]));
        const s = StatsEngine.descriptiveStats(vals, eqRows.length);
        varStats[v] = s;
        tbl += `<td>${s.n > 0 ? `<b>${fmt(s.mean, 1)}</b> ± ${fmt(s.sd, 1)} <small style="color:var(--muted);">(${s.cv !== null ? fmt(s.cv, 0) + "%" : "—"})</small>` : "—"}</td>`;
      });
      tbl += `</tr>`;
      eqSummary.push({ eq, n: eqRows.length, varStats });
    });
    tbl += `</tbody>`;
    $("integral-master-table").innerHTML = tbl;

    $("conc-integral-master").innerHTML = `<strong>Resumen Consolidado:</strong> Se comparan <b>${equips.length}</b> equipos/calderas a lo largo de <b>${keyVars.length}</b> parámetros físico-químicos (${rows.length} registros totales filtrados).`;

    // Gráfico de %CV por equipo y variable clave
    destroyChart("integralCv");
    const cvVars = keyVars.slice(0, 4);
    const palette = ["#328eb6", "#1f8a5b", "#e67e22", "#9b59b6"];
    state.charts.integralCv = new Chart($("integral-cv-chart"), {
      type: "bar",
      data: {
        labels: eqSummary.map(e => e.eq),
        datasets: cvVars.map((v, i) => ({
          label: `CV% ${v}`,
          data: eqSummary.map(e => e.varStats[v]?.cv !== null ? Number(e.varStats[v].cv.toFixed(1)) : 0),
          backgroundColor: palette[i % palette.length]
        }))
      },
      options: { responsive: true, maintainAspectRatio: false }
    });
    $("conc-integral-cv").innerHTML = `<strong>Conclusión (Estabilidad %CV):</strong> Valores más bajos de %CV indican operación química más estable y controlada; picos de %CV señalan dosificación irregular o cambios bruscos de purga.`;

    // Gráfico Purgas vs Conductividad
    destroyChart("integralPurga");
    const condCol = state.numCols.find(c => /conductiv/i.test(c));
    const purgaCol = state.numCols.find(c => /purga/i.test(c));
    if (condCol && purgaCol) {
      state.charts.integralPurga = new Chart($("integral-purga-chart"), {
        data: {
          labels: eqSummary.map(e => e.eq),
          datasets: [
            { type: "bar", label: `Media ${condCol}`, data: eqSummary.map(e => Number((e.varStats[condCol]?.mean ?? 0).toFixed(1))), backgroundColor: "#5bb4cf", yAxisID: "y" },
            { type: "line", label: `Media ${purgaCol}`, data: eqSummary.map(e => Number((e.varStats[purgaCol]?.mean ?? 0).toFixed(2))), borderColor: "#c0392b", borderWidth: 2.5, yAxisID: "y1" }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            y: { beginAtZero: true, title: { display: true, text: condCol } },
            y1: { position: "right", beginAtZero: true, grid: { drawOnChartArea: false }, title: { display: true, text: purgaCol } }
          }
        }
      });
      $("conc-integral-purga").innerHTML = `<strong>Conclusión (Purgas vs Conductividad):</strong> Permite verificar si los equipos con mayor conductividad están realizando purgas proporcionales para controlar sólidos disueltos.`;
    }

    // Tarjetas de diagnóstico químico-operativo por caldera
    const phCol = state.numCols.find(c => /^ph$/i.test(c));
    const durCol = state.numCols.find(c => /dureza/i.test(c));
    const sulCol = state.numCols.find(c => /sulfito/i.test(c));
    const silCol = state.numCols.find(c => /s[ií]lice/i.test(c));

    $("integral-cards").innerHTML = eqSummary.map(item => {
      const alerts = [];
      const okPts = [];
      if (phCol && item.varStats[phCol]?.mean !== null) {
        const m = item.varStats[phCol].mean;
        if (m < 10.5 || m > 12) alerts.push(`pH promedio (${fmt(m)}) fuera de rango alcalino típico de caldera (10.5–12).`);
        else okPts.push(`pH promedio controlado en ${fmt(m)}.`);
      }
      if (durCol && item.varStats[durCol]?.mean !== null) {
        const m = item.varStats[durCol].mean;
        if (m > 4) alerts.push(`Dureza total promedio elevada (${fmt(m)}), riesgo de incrustación.`);
        else okPts.push(`Baja dureza total (${fmt(m)}), buena protección contra incrustación.`);
      }
      if (sulCol && item.varStats[sulCol]?.mean !== null) {
        const m = item.varStats[sulCol].mean;
        if (m < 20) alerts.push(`Sulfito promedio bajo (${fmt(m)} ppm), riesgo de corrosión por oxígeno.`);
        else okPts.push(`Reserva de sulfito adecuada (${fmt(m)} ppm).`);
      }
      if (silCol && item.varStats[silCol]?.mean !== null) {
        const m = item.varStats[silCol].mean;
        if (m > 100) alerts.push(`Sílice elevada (${fmt(m)} ppm), revisar ciclos de concentración.`);
        else okPts.push(`Sílice controlada (${fmt(m)} ppm).`);
      }

      return `<div class="boiler-card">
        <h4>${escapeHtml(item.eq)} <span class="chip" style="float:right;">n=${item.n}</span></h4>
        ${okPts.length ? `<div style="font-size:11.5px; color:var(--ok); margin-top:6px;"><b>Fortalezas:</b><ul>${okPts.map(x => `<li>${x}</li>`).join("")}</ul></div>` : ""}
        ${alerts.length ? `<div style="font-size:11.5px; color:var(--warn); margin-top:6px;"><b>Alertas:</b><ul>${alerts.map(x => `<li>${x}</li>`).join("")}</ul></div>` : `<p style="font-size:11.5px; color:var(--ok); margin-top:6px;">Sin alertas operativas mayores en los promedios evaluados.</p>`}
      </div>`;
    }).join("");
  }

  function renderAll() {
    renderAuditAndPipeline();
    renderExplorer();
    setDefaultGfxRange($("gfx-var").value);
    renderStatisticalGallery();
    renderSingleExtraInputs();
    renderSingleRanking();
    renderMultiRanking();
    renderAdvancedStats();
    renderIntegralBoilers();
  }

  // ==================== EVENTOS ====================
  function bindEvents() {
    // Tabs
    document.querySelectorAll(".tab-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
        document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
        btn.classList.add("active");
        $(btn.dataset.tab).classList.add("active");
      });
    });

    // Upload & Drag-Drop
    $("btn-upload").addEventListener("click", () => $("file-input").click());
    $("file-input").addEventListener("change", e => handleFile(e.target.files[0]));
    $("btn-load-sample").addEventListener("click", loadSample);
    $("sheet-select").addEventListener("change", e => {
      if (state.workbook) loadExcelSheet(state.workbook, e.target.value, state.fileName);
    });

    const dz = $("drop-zone");
    dz.addEventListener("dragover", e => { e.preventDefault(); dz.classList.add("dragover"); });
    dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
    dz.addEventListener("drop", e => {
      e.preventDefault();
      dz.classList.remove("dragover");
      handleFile(e.dataTransfer.files[0]);
    });

    // Pipeline buttons
    $("btn-restore-raw").addEventListener("click", () => { restoreToRaw(); refreshCategoryFilters(); renderAll(); });
    $("btn-keep-raw").addEventListener("click", () => { restoreToRaw(); refreshCategoryFilters(); renderAll(); });
    $("btn-run-all-auto").addEventListener("click", runQuickAutoClean);
    $("btn-apply-na").addEventListener("click", applyStep1NA);
    $("btn-apply-outliers").addEventListener("click", applyStep2Outliers);
    $("btn-undo-outliers").addEventListener("click", undoOutliers);
    $("btn-apply-impute").addEventListener("click", applyStep3Impute);
    $("btn-undo-impute").addEventListener("click", undoImputation);

    $("btn-export-csv").addEventListener("click", () => {
      DataEngine.exportToCSV(state.columns, state.activeRows, `base_${state.stage}.csv`);
    });

    // Tabla preview
    $("table-search").addEventListener("input", e => {
      state.searchQuery = e.target.value;
      state.page = 1;
      renderPreviewTable();
    });
    $("prev-page").addEventListener("click", () => {
      if (state.page > 1) { state.page--; renderPreviewTable(); }
    });
    $("next-page").addEventListener("click", () => {
      state.page++; renderPreviewTable();
    });

    // Límites de NAs
    $("btn-suggest-bounds").addEventListener("click", () => buildNABoundsList(true));
    $("btn-clear-bounds").addEventListener("click", () => buildNABoundsList(false));

    // Filtros Globales (aplican a Explorador, Gráficos, Ranking, Avanzada e Integral)
    const onFilterChange = () => {
      renderExplorer();
      renderStatisticalGallery();
      renderSingleRanking();
      renderMultiRanking();
      renderAdvancedStats();
      renderIntegralBoilers();
    };
    $("flt-dest-list").addEventListener("change", () => {
      refreshEquipmentCheckboxes(false);
      onFilterChange();
    });
    $("flt-equip-list").addEventListener("change", onFilterChange);
    $("flt-year-from").addEventListener("input", onFilterChange);
    $("flt-year-to").addEventListener("input", onFilterChange);
    $("exp-date-from").addEventListener("change", onFilterChange);
    $("exp-date-to").addEventListener("change", onFilterChange);
    $("exp-var").addEventListener("change", renderExplorer);
    $("gfx-var").addEventListener("change", e => { setDefaultGfxRange(e.target.value); renderStatisticalGallery(); });
    $("gfx-min").addEventListener("input", renderStatisticalGallery);
    $("gfx-max").addEventListener("input", renderStatisticalGallery);

    $("btn-eq-all").addEventListener("click", () => {
      document.querySelectorAll(".eq-chk").forEach(c => (c.checked = true));
      onFilterChange();
    });
    $("btn-eq-none").addEventListener("click", () => {
      document.querySelectorAll(".eq-chk").forEach(c => (c.checked = false));
      onFilterChange();
    });
    $("btn-filter-only-calderas").addEventListener("click", () => {
      document.querySelectorAll(".dest-chk").forEach(c => {
        c.checked = /^calderas$/i.test(c.value);
      });
      refreshEquipmentCheckboxes(false);
      onFilterChange();
    });
    $("btn-filter-all").addEventListener("click", () => {
      document.querySelectorAll(".dest-chk").forEach(c => (c.checked = true));
      refreshEquipmentCheckboxes(false);
      onFilterChange();
    });
    $("btn-clear-filters").addEventListener("click", () => {
      document.querySelectorAll(".dest-chk").forEach(c => (c.checked = true));
      $("flt-year-from").value = "";
      $("flt-year-to").value = "";
      $("exp-date-from").value = "";
      $("exp-date-to").value = "";
      refreshEquipmentCheckboxes(false);
      onFilterChange();
    });

    // Ranking
    $("rank-groupby").addEventListener("change", () => { renderSingleRanking(); renderMultiRanking(); });
    $("single-var").addEventListener("change", renderSingleRanking);
    $("single-mode").addEventListener("change", () => { renderSingleExtraInputs(); renderSingleRanking(); });
    $("btn-preset-calderas").addEventListener("click", () => buildCriteriaBuilder("calderas"));
    $("btn-preset-estabilidad").addEventListener("click", () => buildCriteriaBuilder("estabilidad"));
    $("btn-calc-multi").addEventListener("click", renderMultiRanking);

    // Avanzada
    $("adv-var").addEventListener("change", renderAdvancedStats);
    $("adv-group").addEventListener("change", renderAdvancedStats);
    $("corr-type").addEventListener("change", renderAdvancedStats);
    $("influence-target").addEventListener("change", () => renderInfluenceRanking(getGlobalFilteredRows()));
    $("exp-ref-line").addEventListener("input", renderExplorer);
    $("reg-x").addEventListener("change", () => renderScatterAndRegression(getGlobalFilteredRows()));
    $("reg-y").addEventListener("change", () => renderScatterAndRegression(getGlobalFilteredRows()));

    // Código Reproducible & Reporte PDF 1 Plana
    $("btn-open-code").addEventListener("click", () => {
      $("code-output").textContent = generateReproducibleCode($("code-lang").value);
      $("code-modal").classList.add("open");
    });
    $("btn-close-code").addEventListener("click", () => $("code-modal").classList.remove("open"));
    $("code-lang").addEventListener("change", e => {
      $("code-output").textContent = generateReproducibleCode(e.target.value);
    });
    $("btn-copy-code").addEventListener("click", () => {
      navigator.clipboard.writeText($("code-output").textContent);
      $("btn-copy-code").textContent = "✓ Copiado";
      setTimeout(() => ($("btn-copy-code").textContent = "📋 Copiar Código"), 1800);
    });
    $("btn-print-pdf").addEventListener("click", () => {
      buildOnePagePrintReport();
      window.print();
    });
  }

  function generateReproducibleCode(lang) {
    const dests = Array.from(document.querySelectorAll(".dest-chk:checked")).map(e => e.value);
    const eqs = Array.from(document.querySelectorAll(".eq-chk:checked")).map(e => e.value);
    const yFrom = $("flt-year-from").value || "None";
    const yTo = $("flt-year-to").value || "None";
    const outMethod = $("outlier-method").value;
    const outParam = $("outlier-param").value;
    const impMethod = $("impute-method").value;
    const targetVar = $("influence-target").value || "Sílice";

    if (lang === "r") {
      return `# =====================================================================
# ESTADÍSTICA ANALÍTICA - REPORTE REPRODUCIBLE EN R
# Archivo: ${state.fileName}
# =====================================================================
library(readxl); library(dplyr); library(moments); library(ggplot2)

# 1. Carga de datos crudos
df_raw <- read_excel("${state.fileName}")

# 2. Conversión a NAs y límites físicos
na_tokens <- c("No disp", "No Hay dato", "no hay dato", "NA", "")
df_clean <- df_raw %>%
  mutate(across(where(is.character), ~ trimws(.))) %>%
  mutate(across(all_of(c(${state.numCols.map(c => `"${c}"`).join(", ")})),
    ~ suppressWarnings(as.numeric(ifelse(. %in% na_tokens, NA, .))))) %>%
  mutate(across(where(is.numeric), ~ ifelse(. < 0, NA, .)))

# 3. Filtrado de segmentación (Destinos, Equipos y Años)
df_seg <- df_clean %>%
  filter(${state.destCol ? `\`${state.destCol}\` %in% c(${dests.map(d => `"${d}"`).join(", ")})` : "TRUE"}) %>%
  filter(${state.equipCol ? `\`${state.equipCol}\` %in% c(${eqs.map(d => `"${d}"`).join(", ")})` : "TRUE"})

# 4. Primera iteración de outliers (${outMethod.toUpperCase()}, k=${outParam}) por equipo
quitar_outliers <- function(x, k = ${outParam}) {
  q <- quantile(x, probs = c(0.25, 0.75), na.rm = TRUE)
  iqr <- q[2] - q[1]
  ifelse(x < (q[1] - k * iqr) | x > (q[2] + k * iqr), NA, x)
}
df_dep <- df_seg %>%
  group_by(\`${state.equipCol}\`) %>%
  mutate(across(where(is.numeric), ~ quitar_outliers(.))) %>%
  ungroup()

# 5. Estadísticos descriptivos (Media, DE, CV%, Asimetría, Curtosis)
resumen <- df_dep %>%
  group_by(\`${state.equipCol}\`) %>%
  summarise(
    n = sum(!is.na(\`${targetVar}\`)),
    media = mean(\`${targetVar}\`, na.rm = TRUE),
    de = sd(\`${targetVar}\`, na.rm = TRUE),
    cv_pct = (de / media) * 100,
    asimetria = skewness(\`${targetVar}\`, na.rm = TRUE),
    curtosis = kurtosis(\`${targetVar}\`, na.rm = TRUE) - 3
  )
print(resumen)

# 6. Correlación e influencia sobre ${targetVar} y ANOVA
cor(df_dep %>% select(where(is.numeric)), use = "pairwise.complete.obs")
summary(aov(\`${targetVar}\` ~ \`${state.equipCol}\`, data = df_dep))

# 7. Gráficos de respaldo (Boxplot + Histograma + Polígono)
ggplot(df_dep, aes(x = \`${state.equipCol}\`, y = \`${targetVar}\`)) +
  geom_boxplot(fill = "#d7f1f9") + geom_hline(yintercept = 100, linetype = "dashed", color = "red") + theme_minimal()`;
    }

    return `# =====================================================================
# ESTADÍSTICA ANALÍTICA - REPORTE REPRODUCIBLE EN PYTHON
# Archivo: ${state.fileName}
# =====================================================================
import pandas as pd
import numpy as np
from scipy import stats
import matplotlib.pyplot as plt
import seaborn as sns

# 1. Carga de datos crudos
df_raw = pd.read_excel("${state.fileName}")

# 2. Conversión a NAs y límites físicos
na_tokens = ["No disp", "No Hay dato", "no hay dato", "NA", "N/A", ""]
df_clean = df_raw.copy()
for col in df_clean.select_dtypes(include="object").columns:
    df_clean[col] = df_clean[col].astype(str).str.strip().replace(na_tokens, np.nan)

num_cols = [${state.numCols.map(c => `"${c}"`).join(", ")}]
for col in num_cols:
    df_clean[col] = pd.to_numeric(df_clean[col], errors="coerce")
    df_clean.loc[df_clean[col] < 0, col] = np.nan

# 3. Filtrado de segmentación (Destinos, Equipos y Años)
destinos = [${dests.map(d => `"${d}"`).join(", ")}]
equipos = [${eqs.map(d => `"${d}"`).join(", ")}]
df_seg = df_clean[df_clean["${state.destCol}"].isin(destinos) & df_clean["${state.equipCol}"].isin(equipos)].copy()
# Filtro de años: ${yFrom} a ${yTo}

# 4. Primera iteración de outliers (${outMethod.toUpperCase()}, k=${outParam}) por equipo
for col in num_cols:
    q1 = df_seg.groupby("${state.equipCol}")[col].transform(lambda s: s.quantile(0.25))
    q3 = df_seg.groupby("${state.equipCol}")[col].transform(lambda s: s.quantile(0.75))
    iqr = q3 - q1
    mask = (df_seg[col] < q1 - ${outParam} * iqr) | (df_seg[col] > q3 + ${outParam} * iqr)
    df_seg.loc[mask, col] = np.nan

# Imputación configurada: ${impMethod}
# 5. Estadísticos descriptivos (Media, DE, CV%, Asimetría, Curtosis)
desc = df_seg.groupby("${state.equipCol}")["${targetVar}"].agg(
    n="count", media="mean", mediana="median", de="std",
    cv_pct=lambda s: (s.std() / s.mean()) * 100,
    asimetria=lambda s: stats.skew(s.dropna()),
    curtosis=lambda s: stats.kurtosis(s.dropna())
)
print(desc)

# 6. Correlación e influencia sobre ${targetVar}
print(df_seg[num_cols].corr(method="pearson")["${targetVar}"].sort_values(ascending=False))

# 7. Boxplot e Histograma + Polígono de frecuencias
fig, ax = plt.subplots(1, 2, figsize=(12, 4))
sns.boxplot(data=df_seg, x="${state.equipCol}", y="${targetVar}", ax=ax[0])
ax[0].axhline(100, color="red", linestyle="--", label="Límite 100 ppm")
sns.histplot(df_seg["${targetVar}"].dropna(), kde=True, ax=ax[1])
plt.tight_layout()
plt.show()`;
  }

  function buildOnePagePrintReport() {
    const rows = getGlobalFilteredRows();
    const targetVar = $("influence-target").value || state.numCols[0];
    const sheet = $("print-report-sheet");
    const eqList = getUniqueValues(rows, state.equipCol);

    const baRows = state.numCols.slice(0, 6).map(col => {
      const s0 = StatsEngine.descriptiveStats(state.rawRows.map(r => DataEngine.toNumber(r[col])), state.rawRows.length);
      const s1 = StatsEngine.descriptiveStats(rows.map(r => DataEngine.toNumber(r[col])), rows.length);
      return `<tr><td><b>${escapeHtml(col)}</b></td><td>${s0.n} → ${s1.n}</td><td>${s0.naCount} → ${s1.naCount}</td><td>${fmt(s0.mean)} → ${fmt(s1.mean)}</td><td>${s0.cv !== null ? fmt(s0.cv, 1) + "%" : "—"} → ${s1.cv !== null ? fmt(s1.cv, 1) + "%" : "—"}</td></tr>`;
    }).join("");

    const eqRows = eqList.map(eq => {
      const sub = rows.filter(r => String(r[state.equipCol] ?? "").trim() === eq);
      const s = StatsEngine.descriptiveStats(sub.map(r => DataEngine.toNumber(r[targetVar])), sub.length);
      return `<tr><td><b>${escapeHtml(eq)}</b></td><td>${s.n}</td><td>${fmt(s.mean)}</td><td>${fmt(s.median)}</td><td>${fmt(s.sd)}</td><td>${s.cv !== null ? fmt(s.cv, 1) + "%" : "—"}</td><td>${fmt(s.skewness)}</td><td>${fmt(s.kurtosis)}</td></tr>`;
    }).join("");

    sheet.innerHTML = `
      <h1>Reporte Estadístico Ejecutivo — Análisis de Calderas (${escapeHtml(state.fileName)})</h1>
      <p style="margin:0 0 6px; color:#466979;">Estado de datos: <b>${escapeHtml($("pipeline-status").textContent)}</b> · Registros analizados: <b>${rows.length}</b> de ${state.rawRows.length} · Variable objetivo: <b>${escapeHtml(targetVar)}</b></p>

      <div class="print-grid">
        <div class="print-box">
          <h2>1. Depuración: Antes (Cruda) vs. Después (Actual)</h2>
          <table><thead><tr><th>Variable</th><th>Válidos</th><th>NAs</th><th>Media</th><th>CV%</th></tr></thead><tbody>${baRows}</tbody></table>
        </div>
        <div class="print-box">
          <h2>2. Estadísticos por Caldera (${escapeHtml(targetVar)})</h2>
          <table><thead><tr><th>Caldera</th><th>n</th><th>Media</th><th>Med</th><th>DE</th><th>CV%</th><th>AS</th><th>Curt</th></tr></thead><tbody>${eqRows}</tbody></table>
        </div>
      </div>

      <div class="print-grid" style="margin-top:8px;">
        <div class="print-box">
          <h2>3. Influencia sobre ${escapeHtml(targetVar)}</h2>
          <p style="margin:0;">${$("conc-influence").innerHTML}</p>
        </div>
        <div class="print-box">
          <h2>4. Conclusión Multi-Criterio (Caldera Referencia)</h2>
          <p style="margin:0;">${$("multi-conclusion").innerHTML}</p>
        </div>
      </div>

      <div class="print-box" style="margin-top:8px;">
        <h2>5. Respaldo Inferencial (ANOVA / Kruskal-Wallis) y Gráficas</h2>
        <p style="margin:0 0 4px;">${$("anova-conclusion").innerHTML}</p>
        <p style="margin:0;">${$("conc-boxplot").innerHTML} ${$("conc-hist").innerHTML}</p>
      </div>
    `;
  }

  document.addEventListener("DOMContentLoaded", () => {
    bindEvents();
    loadSample();
  });
})();

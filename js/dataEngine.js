// Motor de carga, auditoría, depuración, manejo de NAs, detección de outliers e imputación.
// Funciona 100% en el navegador para archivos CSV y Excel (.xlsx/.xls via SheetJS).

(function (global) {
  const DEFAULT_NA_TOKENS = [
    "no disp", "no hay dato", "na", "n/a", "null", "none", "nan", "-", "--", "s/d", "sin dato", ""
  ];

  const MESES_ES = {
    enero: 0, febrero: 1, marzo: 2, abril: 3, mayo: 4, junio: 5,
    julio: 6, agosto: 7, septiembre: 8, setiembre: 8, octubre: 9, noviembre: 10, diciembre: 11
  };

  function parseSpanishOrAnyDate(val) {
    if (val === null || val === undefined || val === "") return null;
    if (val instanceof Date && !isNaN(val.getTime())) return val;
    if (typeof val === "number" && val > 20000 && val < 80000) {
      // Excel serial date
      const utcDays = Math.floor(val - 25569);
      return new Date(utcDays * 86400 * 1000);
    }
    const s = String(val).trim();
    // "miércoles, 31 de diciembre de 2025" o "31 de diciembre de 2025"
    const mEs = s.toLowerCase().match(/(?:[a-záéíóúñ]+,\s*)?(\d{1,2})\s+de\s+([a-záéíóúñ]+)\s+de\s+(\d{4})/);
    if (mEs) {
      const d = parseInt(mEs[1], 10);
      const mes = MESES_ES[mEs[2]];
      const y = parseInt(mEs[3], 10);
      if (mes !== undefined) return new Date(y, mes, d);
    }
    // ISO YYYY-MM-DD
    const mIso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (mIso) return new Date(+mIso[1], +mIso[2] - 1, +mIso[3]);
    // DD/MM/YYYY
    const mLat = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if (mLat) return new Date(+mLat[3], +mLat[2] - 1, +mLat[1]);
    const parsed = new Date(s);
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  function formatDateISO(d) {
    if (!(d instanceof Date) || isNaN(d.getTime())) return "";
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function isNumericStrict(v) {
    if (v === null || v === undefined) return false;
    if (typeof v === "number") return Number.isFinite(v);
    const s = String(v).trim().replace(",", ".");
    if (s === "") return false;
    return !Number.isNaN(Number(s)) && Number.isFinite(Number(s));
  }

  function toNumber(v) {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number") return Number.isFinite(v) ? v : null;
    const s = String(v).trim().replace(",", ".");
    if (s === "") return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }

  // Parser CSV robusto (soporta comillas, comas internas, saltos de línea en comillas, BOM)
  function parseCSVText(text, delimiter = ",") {
    const clean = text.replace(/^\uFEFF/, "");
    // Auto-detectar si el delimitador es ';' cuando casi no hay comas en la primera línea
    const firstLine = clean.split(/\r?\n/)[0] || "";
    if (delimiter === "," && !firstLine.includes(",") && firstLine.includes(";")) {
      delimiter = ";";
    }
    const rows = [];
    let row = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      const next = clean[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          cur += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === delimiter) {
          row.push(cur);
          cur = "";
        } else if (ch === "\r" && next === "\n") {
          row.push(cur);
          rows.push(row);
          row = [];
          cur = "";
          i++;
        } else if (ch === "\n" || ch === "\r") {
          row.push(cur);
          rows.push(row);
          row = [];
          cur = "";
        } else {
          cur += ch;
        }
      }
    }
    if (cur.length > 0 || row.length > 0) {
      row.push(cur);
      rows.push(row);
    }
    const nonEmpty = rows.filter(r => r.some(c => String(c).trim() !== ""));
    if (!nonEmpty.length) return { columns: [], rows: [] };
    const columns = nonEmpty[0].map((c, idx) => String(c).trim() || `Columna_${idx + 1}`);
    const dataRows = nonEmpty.slice(1).map(r => {
      const obj = {};
      columns.forEach((col, idx) => {
        const val = r[idx] !== undefined ? r[idx] : "";
        obj[col] = isNumericStrict(val) ? Number(String(val).trim().replace(",", ".")) : val;
      });
      return obj;
    });
    return { columns, rows: dataRows };
  }

  function rowsFromMatrix(columns, matrixRows) {
    const cols = columns.map((c, i) => String(c || "").trim() || `Columna_${i + 1}`);
    const rows = matrixRows.map(arr => {
      const obj = {};
      cols.forEach((col, idx) => {
        obj[col] = arr[idx] !== undefined ? arr[idx] : "";
      });
      return obj;
    });
    return { columns: cols, rows };
  }

  function profileColumns(columns, rows) {
    const profiles = {};
    columns.forEach(col => {
      let numCount = 0;
      let dateCount = 0;
      let textCount = 0;
      let nonEmpty = 0;
      const textTokens = new Map();
      let negCount = 0;

      for (let i = 0; i < rows.length; i++) {
        const v = rows[i][col];
        if (v === null || v === undefined || String(v).trim() === "") continue;
        nonEmpty++;
        if (isNumericStrict(v)) {
          numCount++;
          if (toNumber(v) < 0) negCount++;
        } else if (parseSpanishOrAnyDate(v) !== null && !/^\d+$/.test(String(v).trim())) {
          dateCount++;
        } else {
          textCount++;
          const tok = String(v).trim();
          textTokens.set(tok, (textTokens.get(tok) || 0) + 1);
        }
      }

      let type = "categorical";
      if (dateCount > nonEmpty * 0.5 && dateCount > 0) {
        type = "date";
      } else if (numCount > 0 && numCount >= textCount * 0.5) {
        // Incluso si hay muchos "No disp", si la mayoría de los valores reales son números, es numérica
        type = "numeric";
      }
      // Caso especial: Año suele ser numérica/discreta
      profiles[col] = {
        name: col,
        type,
        nonEmpty,
        numCount,
        dateCount,
        textCount,
        negCount,
        textTokens
      };
    });
    return profiles;
  }

  function detectQualityAudit(columns, rawRows, profiles) {
    const tokenCounts = new Map();
    let whitespaceCount = 0;
    const seenHashes = new Set();
    let duplicateRows = 0;

    rawRows.forEach(row => {
      const hash = columns.map(c => String(row[c] ?? "")).join("|");
      if (seenHashes.has(hash)) duplicateRows++;
      else seenHashes.add(hash);

      columns.forEach(col => {
        const v = row[col];
        if (v === null || v === undefined) {
          tokenCounts.set("(vacío)", (tokenCounts.get("(vacío)") || 0) + 1);
          return;
        }
        const s = String(v);
        if (s !== s.trim()) whitespaceCount++;
        const st = s.trim();
        if (profiles[col].type === "numeric" && !isNumericStrict(v)) {
          const key = st === "" ? "(vacío)" : st;
          tokenCounts.set(key, (tokenCounts.get(key) || 0) + 1);
        }
      });
    });

    const numericWithNegatives = columns.filter(c => profiles[c].type === "numeric" && profiles[c].negCount > 0)
      .map(c => ({ col: c, count: profiles[c].negCount }));

    return {
      totalRows: rawRows.length,
      totalCols: columns.length,
      tokenCounts: Array.from(tokenCounts.entries()).sort((a, b) => b[1] - a[1]),
      whitespaceCount,
      duplicateRows,
      numericWithNegatives
    };
  }

  // Paso 1: Convertir tokens y/o valores imposibles en NAs (null)
  function applyNAConversion(rawRows, columns, profiles, options) {
    const {
      naTokens = DEFAULT_NA_TOKENS,
      trimStrings = true,
      removeDuplicates = false,
      negativesToNA = true,
      domainBounds = {} // { col: { min, max } }
    } = options;

    const tokenSet = new Set(naTokens.map(t => String(t).trim().toLowerCase()));
    const out = [];
    const seen = new Set();
    let convertedToNA = 0;
    let impossibleToNA = 0;

    rawRows.forEach(r => {
      const copy = {};
      columns.forEach(col => {
        let v = r[col];
        if (v === undefined || v === null) {
          copy[col] = null;
          return;
        }
        if (typeof v === "string") {
          if (trimStrings) v = v.trim();
          if (tokenSet.has(v.toLowerCase())) {
            copy[col] = null;
            convertedToNA++;
            return;
          }
        }
        if (profiles[col].type === "numeric") {
          const num = toNumber(v);
          if (num === null) {
            copy[col] = null;
            convertedToNA++;
            return;
          }
          if (negativesToNA && num < 0) {
            copy[col] = null;
            impossibleToNA++;
            return;
          }
          const b = domainBounds[col];
          if (b) {
            if ((b.min !== null && b.min !== "" && num < Number(b.min)) ||
                (b.max !== null && b.max !== "" && num > Number(b.max))) {
              copy[col] = null;
              impossibleToNA++;
              return;
            }
          }
          copy[col] = num;
        } else {
          copy[col] = v === "" ? null : v;
        }
      });

      if (removeDuplicates) {
        const hash = columns.map(c => String(copy[c] ?? "")).join("|");
        if (seen.has(hash)) return;
        seen.add(hash);
      }
      out.push(copy);
    });

    return { rows: out, convertedToNA, impossibleToNA };
  }

  // Utilidades estadísticas base para detección de outliers
  function quantileSorted(sorted, q) {
    if (!sorted.length) return null;
    const pos = (sorted.length - 1) * q;
    const base = Math.floor(pos);
    const rest = pos - base;
    if (sorted[base + 1] !== undefined) {
      return sorted[base] + rest * (sorted[base + 1] - sorted[base]);
    }
    return sorted[base];
  }

  function computeBoundsForArray(values, method, param) {
    const clean = values.filter(v => typeof v === "number" && Number.isFinite(v));
    if (clean.length < 4) return null;
    const sorted = [...clean].sort((a, b) => a - b);

    if (method === "iqr") {
      const k = Number(param) || 1.5;
      const q1 = quantileSorted(sorted, 0.25);
      const q3 = quantileSorted(sorted, 0.75);
      const iqr = q3 - q1;
      return { low: q1 - k * iqr, high: q3 + k * iqr };
    }
    if (method === "zscore") {
      const thr = Number(param) || 3;
      const mean = clean.reduce((a, b) => a + b, 0) / clean.length;
      const sd = Math.sqrt(clean.reduce((a, b) => a + (b - mean) ** 2, 0) / (clean.length - 1));
      if (sd === 0) return { low: mean, high: mean };
      return { low: mean - thr * sd, high: mean + thr * sd };
    }
    if (method === "mad") {
      const thr = Number(param) || 3.5;
      const med = quantileSorted(sorted, 0.5);
      const absDevs = clean.map(v => Math.abs(v - med)).sort((a, b) => a - b);
      const mad = quantileSorted(absDevs, 0.5);
      if (mad === 0) return { low: med, high: med };
      // Factor 0.6745 para consistencia con desviación estándar normal
      const scale = mad / 0.6745;
      return { low: med - thr * scale, high: med + thr * scale };
    }
    if (method === "percentile") {
      const p = Number(param) || 1; // e.g., 1 => P1..P99, 5 => P5..P95
      return {
        low: quantileSorted(sorted, p / 100),
        high: quantileSorted(sorted, 1 - p / 100)
      };
    }
    return null;
  }

  // Paso 2: Detectar y manejar Outliers
  function processOutliers(rows, targetCols, options) {
    const {
      method = "iqr",       // "iqr" | "zscore" | "mad" | "percentile"
      param = 1.5,
      groupByCol = "",      // "" (global) o columna de agrupación (ej. "Destino de Agua" o "Descripcion equipo")
      action = "mark"       // "mark" | "to_na" | "remove_rows" | "winsorize"
    } = options;

    // Calcular límites por grupo (o global)
    const boundsMap = new Map(); // key -> { col -> { low, high } }
    const groups = new Map();
    rows.forEach((r, idx) => {
      const gKey = groupByCol ? String(r[groupByCol] ?? "Sin grupo") : "__ALL__";
      if (!groups.has(gKey)) groups.set(gKey, []);
      groups.get(gKey).push({ r, idx });
    });

    groups.forEach((items, gKey) => {
      const colBounds = {};
      targetCols.forEach(col => {
        const vals = items.map(it => it.r[col]).filter(v => typeof v === "number" && Number.isFinite(v));
        const b = computeBoundsForArray(vals, method, param);
        if (b) colBounds[col] = b;
      });
      boundsMap.set(gKey, colBounds);
    });

    const detected = []; // { rowIndex, group, col, value, low, high }
    const outRows = [];
    const outlierCellSet = new Set(); // "rowIndex|col"

    rows.forEach((r, idx) => {
      const gKey = groupByCol ? String(r[groupByCol] ?? "Sin grupo") : "__ALL__";
      const colBounds = boundsMap.get(gKey) || {};
      const copy = { ...r };
      let rowHasOutlier = false;

      targetCols.forEach(col => {
        const val = copy[col];
        const b = colBounds[col];
        if (typeof val === "number" && Number.isFinite(val) && b) {
          if (val < b.low || val > b.high) {
            rowHasOutlier = true;
            detected.push({
              rowIndex: idx,
              group: groupByCol ? gKey : "Global",
              equipo: r["Descripcion equipo"] ?? r[Object.keys(r)[1]] ?? "",
              col,
              value: val,
              low: b.low,
              high: b.high
            });
            outlierCellSet.add(`${idx}|${col}`);
            if (action === "to_na") {
              copy[col] = null;
            } else if (action === "winsorize") {
              copy[col] = val < b.low ? Number(b.low.toFixed(2)) : Number(b.high.toFixed(2));
            }
          }
        }
      });

      if (action === "remove_rows" && rowHasOutlier) {
        return;
      }
      outRows.push(copy);
    });

    return {
      rows: outRows,
      detected,
      outlierCellSet
    };
  }

  // Paso 3: Imputación de valores faltantes (NAs)
  function imputeMissingValues(rows, columns, profiles, options) {
    const {
      method = "none", // "none" | "mean" | "median" | "mode" | "locf" | "zero"
      groupByCol = "", // "" (global) o columna de agrupación
      dateCol = "",    // para ordenar en LOCF
      targetCols = null
    } = options;

    if (method === "none") {
      return { rows: rows.map(r => ({ ...r })), imputedCount: 0, imputedCellSet: new Set() };
    }

    const colsToImpute = targetCols || columns.filter(c => profiles[c].type === "numeric");
    const working = rows.map((r, i) => ({ ...r, __origIdx: i }));

    // Si es LOCF, ordenar por fecha ascendente dentro de cada grupo
    if (method === "locf" && dateCol) {
      working.sort((a, b) => {
        const da = parseSpanishOrAnyDate(a[dateCol]);
        const db = parseSpanishOrAnyDate(b[dateCol]);
        if (!da && !db) return a.__origIdx - b.__origIdx;
        if (!da) return -1;
        if (!db) return 1;
        return da.getTime() - db.getTime();
      });
    }

    // Agrupar
    const groups = new Map();
    working.forEach(r => {
      const gKey = groupByCol ? String(r[groupByCol] ?? "Sin grupo") : "__ALL__";
      if (!groups.has(gKey)) groups.set(gKey, []);
      groups.get(gKey).push(r);
    });

    let imputedCount = 0;
    const imputedCellSet = new Set();

    groups.forEach(groupRows => {
      colsToImpute.forEach(col => {
        const isNum = profiles[col]?.type === "numeric";
        const validVals = groupRows.map(r => r[col]).filter(v => v !== null && v !== undefined && v !== "");
        if (!validVals.length && method !== "zero") return;

        let fillVal = null;
        if (method === "zero") {
          fillVal = 0;
        } else if (method === "mean" && isNum) {
          const nums = validVals.map(Number).filter(Number.isFinite);
          if (nums.length) fillVal = Number((nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2));
        } else if (method === "median" && isNum) {
          const nums = validVals.map(Number).filter(Number.isFinite).sort((a, b) => a - b);
          if (nums.length) fillVal = Number(quantileSorted(nums, 0.5).toFixed(2));
        } else if (method === "mode") {
          const freq = new Map();
          validVals.forEach(v => freq.set(v, (freq.get(v) || 0) + 1));
          fillVal = Array.from(freq.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
        }

        if (method === "locf") {
          // Forward fill + backward fill para los primeros NAs
          let last = null;
          for (let i = 0; i < groupRows.length; i++) {
            const v = groupRows[i][col];
            if (v !== null && v !== undefined && v !== "") {
              last = v;
            } else if (last !== null) {
              groupRows[i][col] = last;
              imputedCount++;
              imputedCellSet.add(`${groupRows[i].__origIdx}|${col}`);
            }
          }
          // Backward fill si quedaron NAs al inicio
          let next = null;
          for (let i = groupRows.length - 1; i >= 0; i--) {
            const v = groupRows[i][col];
            if (v !== null && v !== undefined && v !== "") {
              next = v;
            } else if (next !== null) {
              groupRows[i][col] = next;
              imputedCount++;
              imputedCellSet.add(`${groupRows[i].__origIdx}|${col}`);
            }
          }
        } else if (fillVal !== null) {
          groupRows.forEach(r => {
            if (r[col] === null || r[col] === undefined || r[col] === "") {
              r[col] = fillVal;
              imputedCount++;
              imputedCellSet.add(`${r.__origIdx}|${col}`);
            }
          });
        }
      });
    });

    // Restaurar orden original
    working.sort((a, b) => a.__origIdx - b.__origIdx);
    const cleaned = working.map(r => {
      const { __origIdx, ...rest } = r;
      return rest;
    });

    return { rows: cleaned, imputedCount, imputedCellSet };
  }

  function exportToCSV(columns, rows, filename = "base_depurada.csv") {
    const escape = v => {
      if (v === null || v === undefined) return "";
      const s = String(v);
      if (s.includes(",") || s.includes('"') || s.includes("\n")) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    };
    const lines = [columns.map(escape).join(",")];
    rows.forEach(r => {
      lines.push(columns.map(c => escape(r[c])).join(","));
    });
    const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  global.DataEngine = {
    DEFAULT_NA_TOKENS,
    parseSpanishOrAnyDate,
    formatDateISO,
    isNumericStrict,
    toNumber,
    parseCSVText,
    rowsFromMatrix,
    profileColumns,
    detectQualityAudit,
    applyNAConversion,
    processOutliers,
    imputeMissingValues,
    exportToCSV
  };
})(window);

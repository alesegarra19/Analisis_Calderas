// Motor de Estadística Descriptiva, Inferencial (ANOVA, Kruskal-Wallis, Correlación, Regresión)
// y Ranking Multi-Criterio de Calderas / Equipos.

(function (global) {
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

  function descriptiveStats(values, totalCount = null) {
    const valid = values.filter(v => typeof v === "number" && Number.isFinite(v));
    const total = totalCount !== null ? totalCount : values.length;
    const n = valid.length;
    const naCount = Math.max(0, total - n);
    const naPct = total > 0 ? (naCount / total) * 100 : 0;

    if (n === 0) {
      return {
        n: 0, total, naCount, naPct,
        mean: null, sd: null, cv: null,
        min: null, q1: null, median: null, q3: null, iqr: null, max: null,
        skewness: null, kurtosis: null
      };
    }

    const sorted = [...valid].sort((a, b) => a - b);
    const sum = valid.reduce((a, b) => a + b, 0);
    const mean = sum / n;
    const variance = n > 1 ? valid.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1) : 0;
    const sd = Math.sqrt(variance);
    const cv = mean !== 0 ? Math.abs((sd / mean) * 100) : null;

    const min = sorted[0];
    const max = sorted[n - 1];
    const q1 = quantileSorted(sorted, 0.25);
    const median = quantileSorted(sorted, 0.5);
    const q3 = quantileSorted(sorted, 0.75);
    const iqr = q3 - q1;

    let skewness = null;
    let kurtosis = null;
    if (n >= 3 && sd > 0) {
      const m3 = valid.reduce((a, b) => a + ((b - mean) / sd) ** 3, 0) / n;
      skewness = m3;
    }
    if (n >= 4 && sd > 0) {
      const m4 = valid.reduce((a, b) => a + ((b - mean) / sd) ** 4, 0) / n;
      kurtosis = m4 - 3; // exceso de curtosis
    }

    return {
      n, total, naCount, naPct,
      mean, sd, cv,
      min, q1, median, q3, iqr, max,
      skewness, kurtosis
    };
  }

  // Funciones especiales para p-valores aproximados (Gamma / Chi2 / F)
  function logGamma(z) {
    const cof = [
      76.18009172947146, -86.50532032941677, 24.01409824083091,
      -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5
    ];
    let x = z;
    let y = z;
    let tmp = x + 5.5;
    tmp -= (x + 0.5) * Math.log(tmp);
    let ser = 1.000000000190015;
    for (let j = 0; j < 6; j++) ser += cof[j] / ++y;
    return -tmp + Math.log((2.5066282746310005 * ser) / x);
  }

  function betacf(a, b, x) {
    const MAXIT = 100;
    const EPS = 3e-7;
    const FPMIN = 1e-30;
    let qab = a + b, qap = a + 1, qam = a - 1;
    let c = 1, d = 1 - qab * x / qap;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    d = 1 / d;
    let h = d;
    for (let m = 1; m <= MAXIT; m++) {
      let m2 = 2 * m;
      let aa = m * (b - m) * x / ((qam + m2) * (a + m2));
      d = 1 + aa * d;
      if (Math.abs(d) < FPMIN) d = FPMIN;
      c = 1 + aa / c;
      if (Math.abs(c) < FPMIN) c = FPMIN;
      d = 1 / d;
      h *= d * c;
      aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
      d = 1 + aa * d;
      if (Math.abs(d) < FPMIN) d = FPMIN;
      c = 1 + aa / c;
      if (Math.abs(c) < FPMIN) c = FPMIN;
      d = 1 / d;
      let del = d * c;
      h *= del;
      if (Math.abs(del - 1) < EPS) break;
    }
    return h;
  }

  function betaInc(a, b, x) {
    if (x <= 0) return 0;
    if (x >= 1) return 1;
    const bt = Math.exp(logGamma(a + b) - logGamma(a) - logGamma(b) + a * Math.log(x) + b * Math.log(1 - x));
    if (x < (a + 1) / (a + b + 2)) return (bt * betacf(a, b, x)) / a;
    return 1 - (bt * betacf(b, a, 1 - x)) / b;
  }

  function fTestPValue(F, df1, df2) {
    if (!Number.isFinite(F) || F <= 0 || df1 <= 0 || df2 <= 0) return 1;
    const x = df2 / (df2 + df1 * F);
    return Math.min(1, Math.max(0, betaInc(df2 / 2, df1 / 2, x)));
  }

  function gammaIncUpper(a, x) {
    if (x <= 0) return 1;
    // Serie o fracción continua
    if (x < a + 1) {
      let ap = a, sum = 1 / a, del = sum;
      for (let n = 1; n <= 100; n++) {
        ap += 1;
        del *= x / ap;
        sum += del;
        if (Math.abs(del) < Math.abs(sum) * 3e-7) break;
      }
      return Math.max(0, 1 - sum * Math.exp(-x + a * Math.log(x) - logGamma(a)));
    }
    let b = x + 1 - a, c = 1 / 1e-30, d = 1 / b, h = d;
    for (let i = 1; i <= 100; i++) {
      let an = -i * (i - a);
      b += 2;
      d = an * d + b;
      if (Math.abs(d) < 1e-30) d = 1e-30;
      c = b + an / c;
      if (Math.abs(c) < 1e-30) c = 1e-30;
      d = 1 / d;
      let del = d * c;
      h *= del;
      if (Math.abs(del - 1) < 3e-7) break;
    }
    return Math.min(1, Math.max(0, Math.exp(-x + a * Math.log(x) - logGamma(a)) * h));
  }

  function chi2PValue(chi2, df) {
    if (!Number.isFinite(chi2) || chi2 <= 0 || df <= 0) return 1;
    return gammaIncUpper(df / 2, chi2 / 2);
  }

  // ANOVA de 1 vía entre grupos
  function oneWayAnova(groupsMap) {
    const groups = [];
    groupsMap.forEach((vals, name) => {
      const clean = vals.filter(v => typeof v === "number" && Number.isFinite(v));
      if (clean.length >= 2) groups.push({ name, vals: clean });
    });
    if (groups.length < 2) return null;

    const allVals = groups.flatMap(g => g.vals);
    const N = allVals.length;
    const k = groups.length;
    if (N <= k) return null;

    const grandMean = allVals.reduce((a, b) => a + b, 0) / N;
    let ssBetween = 0;
    let ssWithin = 0;

    groups.forEach(g => {
      const m = g.vals.reduce((a, b) => a + b, 0) / g.vals.length;
      ssBetween += g.vals.length * (m - grandMean) ** 2;
      g.vals.forEach(v => {
        ssWithin += (v - m) ** 2;
      });
    });

    const df1 = k - 1;
    const df2 = N - k;
    const msBetween = ssBetween / df1;
    const msWithin = ssWithin / df2;
    const F = msWithin > 0 ? msBetween / msWithin : 0;
    const pValue = fTestPValue(F, df1, df2);
    const etaSq = (ssBetween + ssWithin) > 0 ? ssBetween / (ssBetween + ssWithin) : 0;

    return { k, N, df1, df2, F, pValue, etaSq };
  }

  // Prueba no paramétrica Kruskal-Wallis
  function kruskalWallis(groupsMap) {
    const items = [];
    const groupSizes = new Map();
    groupsMap.forEach((vals, name) => {
      const clean = vals.filter(v => typeof v === "number" && Number.isFinite(v));
      if (clean.length >= 2) {
        groupSizes.set(name, clean.length);
        clean.forEach(v => items.push({ name, v }));
      }
    });
    const k = groupSizes.size;
    const N = items.length;
    if (k < 2 || N < 4) return null;

    items.sort((a, b) => a.v - b.v);
    const rankSum = new Map();
    let i = 0;
    while (i < N) {
      let j = i;
      while (j + 1 < N && items[j + 1].v === items[i].v) j++;
      const avgRank = (i + 1 + j + 1) / 2;
      for (let t = i; t <= j; t++) {
        rankSum.set(items[t].name, (rankSum.get(items[t].name) || 0) + avgRank);
      }
      i = j + 1;
    }

    let sumTerm = 0;
    groupSizes.forEach((ni, name) => {
      const R = rankSum.get(name) || 0;
      sumTerm += (R * R) / ni;
    });
    const H = (12 / (N * (N + 1))) * sumTerm - 3 * (N + 1);
    const df = k - 1;
    const pValue = chi2PValue(H, df);
    return { k, N, df, H, pValue };
  }

  function rankArray(arr) {
    const indexed = arr.map((v, idx) => ({ v, idx })).sort((a, b) => a.v - b.v);
    const ranks = new Array(arr.length);
    let i = 0;
    while (i < indexed.length) {
      let j = i;
      while (j + 1 < indexed.length && indexed[j + 1].v === indexed[i].v) j++;
      const avgRank = (i + 1 + j + 1) / 2;
      for (let t = i; t <= j; t++) ranks[indexed[t].idx] = avgRank;
      i = j + 1;
    }
    return ranks;
  }

  function pearsonAndRegression(xVals, yVals) {
    const pairs = [];
    for (let i = 0; i < xVals.length; i++) {
      const x = xVals[i], y = yVals[i];
      if (typeof x === "number" && Number.isFinite(x) && typeof y === "number" && Number.isFinite(y)) {
        pairs.push([x, y]);
      }
    }
    const n = pairs.length;
    if (n < 3) return { n, r: null, r2: null, spearman: null, slope: null, intercept: null };

    const xs = pairs.map(p => p[0]);
    const ys = pairs.map(p => p[1]);
    const mx = xs.reduce((a, b) => a + b, 0) / n;
    const my = ys.reduce((a, b) => a + b, 0) / n;

    let num = 0, dx2 = 0, dy2 = 0;
    for (let i = 0; i < n; i++) {
      const dx = xs[i] - mx;
      const dy = ys[i] - my;
      num += dx * dy;
      dx2 += dx * dx;
      dy2 += dy * dy;
    }
    const denom = Math.sqrt(dx2 * dy2);
    const r = denom > 0 ? num / denom : 0;
    const slope = dx2 > 0 ? num / dx2 : 0;
    const intercept = my - slope * mx;

    // Spearman
    const rx = rankArray(xs);
    const ry = rankArray(ys);
    const mrx = (n + 1) / 2;
    let sNum = 0, sDx2 = 0, sDy2 = 0;
    for (let i = 0; i < n; i++) {
      const dx = rx[i] - mrx;
      const dy = ry[i] - mrx;
      sNum += dx * dy;
      sDx2 += dx * dx;
      sDy2 += dy * dy;
    }
    const sDenom = Math.sqrt(sDx2 * sDy2);
    const spearman = sDenom > 0 ? sNum / sDenom : 0;

    return { n, r, r2: r * r, spearman, slope, intercept };
  }

  // Motor de Ranking: "¿Cuál es la mejor caldera / equipo?"
  // criteria: [{ col, mode: 'min'|'max'|'target'|'range'|'stability', weight, target, minOpt, maxOpt }]
  function rankEntities(rows, groupCol, criteria) {
    const groupsMap = new Map();
    rows.forEach(r => {
      const key = String(r[groupCol] ?? "").trim();
      if (!key) return;
      if (!groupsMap.has(key)) groupsMap.set(key, []);
      groupsMap.get(key).push(r);
    });

    const entities = Array.from(groupsMap.keys());
    if (!entities.length || !criteria.length) return [];

    // Calcular métrica cruda por entidad y por criterio
    const rawMetrics = {}; // entity -> { critIdx -> { rawMetric, stats, pctInRange } }
    entities.forEach(ent => {
      rawMetrics[ent] = {};
      const entRows = groupsMap.get(ent);
      criteria.forEach((crit, idx) => {
        const vals = entRows.map(r => r[crit.col]).filter(v => typeof v === "number" && Number.isFinite(v));
        const st = descriptiveStats(vals, entRows.length);
        let metric = null;
        let pctInRange = null;

        if (st.n > 0) {
          if (crit.mode === "min") metric = st.mean;
          else if (crit.mode === "max") metric = st.mean;
          else if (crit.mode === "stability") metric = st.cv !== null ? st.cv : st.sd;
          else if (crit.mode === "target") {
            const tgt = Number(crit.target ?? 0);
            metric = Math.abs(st.mean - tgt); // menor distancia es mejor
          } else if (crit.mode === "range") {
            const lo = Number(crit.minOpt ?? -Infinity);
            const hi = Number(crit.maxOpt ?? Infinity);
            const inRange = vals.filter(v => v >= lo && v <= hi).length;
            pctInRange = (inRange / vals.length) * 100;
            metric = pctInRange; // mayor % es mejor
          }
        }
        rawMetrics[ent][idx] = { metric, stats: st, pctInRange };
      });
    });

    // Normalizar cada criterio a escala 0..100
    const normalized = {};
    entities.forEach(e => (normalized[e] = {}));

    criteria.forEach((crit, idx) => {
      const validEnts = entities.filter(e => rawMetrics[e][idx].metric !== null);
      if (!validEnts.length) return;
      const vals = validEnts.map(e => rawMetrics[e][idx].metric);
      const minV = Math.min(...vals);
      const maxV = Math.max(...vals);
      const span = maxV - minV;

      const higherIsBetter = crit.mode === "max" || crit.mode === "range";

      validEnts.forEach(e => {
        const val = rawMetrics[e][idx].metric;
        if (crit.mode === "range") {
          // Usar directamente el porcentaje de cumplimiento (0..100)
          normalized[e][idx] = val;
        } else if (span === 0) {
          normalized[e][idx] = 100;
        } else {
          const ratio = (val - minV) / span;
          normalized[e][idx] = (higherIsBetter ? ratio : 1 - ratio) * 100;
        }
      });
    });

    // Calcular puntaje compuesto ponderado
    const results = entities.map(ent => {
      let weightedSum = 0;
      let totalWeight = 0;
      const breakdown = [];

      criteria.forEach((crit, idx) => {
        const score = normalized[ent][idx];
        const w = Number(crit.weight) || 0;
        const info = rawMetrics[ent][idx];
        if (score !== undefined && w > 0) {
          weightedSum += score * w;
          totalWeight += w;
        }
        breakdown.push({
          col: crit.col,
          mode: crit.mode,
          weight: w,
          score: score !== undefined ? score : null,
          mean: info.stats.mean,
          median: info.stats.median,
          sd: info.stats.sd,
          cv: info.stats.cv,
          pctInRange: info.pctInRange,
          n: info.stats.n
        });
      });

      const finalScore = totalWeight > 0 ? weightedSum / totalWeight : 0;
      return {
        entity: ent,
        rowCount: groupsMap.get(ent).length,
        finalScore,
        hasValidData: totalWeight > 0,
        breakdown
      };
    });

    return results
      .filter(r => r.hasValidData)
      .sort((a, b) => b.finalScore - a.finalScore);
  }

  // Tabla de frecuencias por intervalos (regla de Sturges / raíz cuadrada)
  function frequencyTable(values) {
    const valid = values.filter(v => typeof v === "number" && Number.isFinite(v));
    const n = valid.length;
    if (n < 2) return [];
    const min = Math.min(...valid);
    const max = Math.max(...valid);
    const k = Math.min(14, Math.max(5, Math.ceil(1 + 3.322 * Math.log10(n))));
    const span = (max - min) || 1;
    const width = span / k;
    const counts = new Array(k).fill(0);
    valid.forEach(v => {
      let idx = Math.floor((v - min) / width);
      if (idx >= k) idx = k - 1;
      counts[idx]++;
    });
    let cum = 0;
    return counts.map((fi, i) => {
      const linf = min + i * width;
      const lsup = linf + width;
      const xi = (linf + lsup) / 2;
      cum += fi;
      return {
        linf,
        lsup,
        xi,
        fi,
        hi: (fi / n) * 100,
        Fi: cum,
        Hi: (cum / n) * 100
      };
    });
  }

  // Regresión Lineal Múltiple Estandarizada (coeficientes Beta) por eliminación gaussiana
  function multipleRegressionBeta(rows, targetCol, predictorCols) {
    const cols = predictorCols.filter(c => c !== targetCol);
    const validRows = rows.filter(r => {
      const y = r[targetCol];
      if (typeof y !== "number" || !Number.isFinite(y)) return false;
      return cols.every(c => typeof r[c] === "number" && Number.isFinite(r[c]));
    });
    const n = validRows.length;
    const p = cols.length;
    if (n < p + 3 || p === 0) return null;

    const standardize = col => {
      const arr = validRows.map(r => r[col]);
      const mean = arr.reduce((a, b) => a + b, 0) / n;
      const sd = Math.sqrt(arr.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1));
      return sd > 0 ? arr.map(v => (v - mean) / sd) : arr.map(() => 0);
    };

    const zy = standardize(targetCol);
    const zX = cols.map(c => standardize(c));

    // Construir matriz normal (X^T X) de tamaño p x p y vector (X^T y)
    const A = Array.from({ length: p }, () => new Array(p + 1).fill(0));
    for (let i = 0; i < p; i++) {
      for (let j = 0; j < p; j++) {
        let s = 0;
        for (let k = 0; k < n; k++) s += zX[i][k] * zX[j][k];
        A[i][j] = s + (i === j ? 1e-6 : 0); // pequeña regularización ridge numérica
      }
      let sy = 0;
      for (let k = 0; k < n; k++) sy += zX[i][k] * zy[k];
      A[i][p] = sy;
    }

    // Eliminación gaussiana con pivoteo parcial
    for (let i = 0; i < p; i++) {
      let maxRow = i;
      for (let r = i + 1; r < p; r++) {
        if (Math.abs(A[r][i]) > Math.abs(A[maxRow][i])) maxRow = r;
      }
      [A[i], A[maxRow]] = [A[maxRow], A[i]];
      const piv = A[i][i];
      if (Math.abs(piv) < 1e-12) continue;
      for (let j = i; j <= p; j++) A[i][j] /= piv;
      for (let r = 0; r < p; r++) {
        if (r === i) continue;
        const factor = A[r][i];
        for (let j = i; j <= p; j++) A[r][j] -= factor * A[i][j];
      }
    }

    const betas = {};
    cols.forEach((c, i) => { betas[c] = A[i][p]; });

    // R² múltiple
    let ssTot = 0, ssRes = 0;
    for (let k = 0; k < n; k++) {
      let yHat = 0;
      for (let i = 0; i < p; i++) yHat += A[i][p] * zX[i][k];
      ssTot += zy[k] ** 2;
      ssRes += (zy[k] - yHat) ** 2;
    }
    const r2 = ssTot > 0 ? Math.max(0, 1 - ssRes / ssTot) : 0;
    return { n, r2, betas };
  }

  global.StatsEngine = {
    descriptiveStats,
    oneWayAnova,
    kruskalWallis,
    pearsonAndRegression,
    rankEntities,
    frequencyTable,
    multipleRegressionBeta
  };
})(window);

/**
 * Dam Displacement Prediction — fully client-side RNN app.
 *
 * Everything below (Excel parsing, scaling, sequence building, model
 * training and inference, plotting) runs entirely in the user's browser.
 * There is no backend: this file, together with index.html and style.css,
 * can be hosted as a static site (e.g. GitHub Pages) and will keep
 * working forever without any server to maintain.
 *
 * Libraries used (all loaded from CDNs in index.html):
 *   - SheetJS (xlsx.js)   -> reads .xlsx files in the browser
 *   - TensorFlow.js        -> builds/trains/runs the RNN in the browser
 *   - Plotly.js             -> interactive charts
 */

// ---------------------------------------------------------------------
// Application state
// ---------------------------------------------------------------------
const state = {
  headers: [],   // column names found in the uploaded file
  rows: [],      // parsed rows, as an array of plain objects {colName: value}
};

// ---------------------------------------------------------------------
// DOM references
// ---------------------------------------------------------------------
const el = {
  dropzone: document.getElementById('dropzone'),
  dropzoneLabel: document.getElementById('dropzone-label'),
  fileInput: document.getElementById('file-input'),
  fileStatus: document.getElementById('file-status'),

  columnSection: document.getElementById('column-section'),
  dateCol: document.getElementById('date-col'),
  targetCol: document.getElementById('target-col'),
  modeRadios: document.querySelectorAll('input[name="mode"]'),
  multivariateCols: document.getElementById('multivariate-cols'),
  waterCol: document.getElementById('water-col'),
  tempCol: document.getElementById('temp-col'),

  splitSection: document.getElementById('split-section'),
  trainPct: document.getElementById('train-pct'),
  trainPctOut: document.getElementById('train-pct-out'),
  valPct: document.getElementById('val-pct'),
  valPctOut: document.getElementById('val-pct-out'),

  modelSection: document.getElementById('model-section'),
  seqLength: document.getElementById('seq-length'),
  rnnUnits1: document.getElementById('rnn-units-1'),
  rnnUnits2: document.getElementById('rnn-units-2'),
  dropoutRate: document.getElementById('dropout-rate'),
  learningRate: document.getElementById('learning-rate'),

  trainingSection: document.getElementById('training-section'),
  epochs: document.getElementById('epochs'),
  batchSize: document.getElementById('batch-size'),
  patience: document.getElementById('patience'),

  runButton: document.getElementById('run-button'),

  rawPreview: document.getElementById('raw-preview'),
  rawPlot: document.getElementById('raw-plot'),
  frequencyCard: document.getElementById('frequency-card'),
  deltaPlot: document.getElementById('delta-plot'),
  deltaTableBody: document.querySelector('#delta-table tbody'),
  decompositionCard: document.getElementById('decomposition-card'),
  decompObserved: document.getElementById('decomp-observed'),
  decompTrend: document.getElementById('decomp-trend'),
  decompSeasonal: document.getElementById('decomp-seasonal'),
  decompResidual: document.getElementById('decomp-residual'),
  decompMeta: document.getElementById('decomp-meta'),
  decompNote: document.getElementById('decomp-note'),
  freqValue: document.getElementById('freq-value'),
  freqNote: document.getElementById('freq-note'),
  deltaValue: document.getElementById('delta-value'),
  deltaNote: document.getElementById('delta-note'),
  nValue: document.getElementById('n-value'),
  periodValue: document.getElementById('period-value'),
  periodNote: document.getElementById('period-note'),
  modelType: document.getElementById('model-type'),
  modelNote: document.getElementById('model-note'),
  progressModelBadge: document.getElementById('progress-model-badge'),
  trainingCurveCard: document.getElementById('training-curve-card'),
  trainingCurve: document.getElementById('training-curve'),

  trainingProgress: document.getElementById('training-progress'),
  progressFill: document.getElementById('progress-fill'),
  progressLabel: document.getElementById('progress-label'),

  metricsCard: document.getElementById('metrics-card'),
  metricsTableBody: document.querySelector('#metrics-table tbody'),

  mainPlotCard: document.getElementById('main-plot-card'),
  mainPlot: document.getElementById('main-plot'),

  residualPlotCard: document.getElementById('residual-plot-card'),
  residualPlot: document.getElementById('residual-plot'),

  scatterPlotCard: document.getElementById('scatter-plot-card'),
  scatterPlot: document.getElementById('scatter-plot'),

  emptyState: document.getElementById('empty-state'),
};

// Sanity-check that the required CDN libraries actually loaded. This is the
// most common cause of "nothing happens" reports: an ad-blocker, browser
// extension, or a restricted network silently blocks the CDN request, so
// XLSX/tf/Plotly stay undefined and every action fails silently.
(function checkLibraries() {
  const missing = [];
  if (typeof XLSX === 'undefined') missing.push('SheetJS (xlsx.js)');
  if (typeof tf === 'undefined') missing.push('TensorFlow.js');
  if (typeof Plotly === 'undefined') missing.push('Plotly.js');

  if (missing.length) {
    const status = document.getElementById('file-status');
    if (status) {
      status.textContent =
        `⚠️ Failed to load: ${missing.join(', ')}. This is usually caused by an ` +
        `ad-blocker/extension or a network that blocks CDN requests (cdnjs.cloudflare.com, ` +
        `cdn.jsdelivr.net, cdn.plot.ly). Try disabling extensions, switching networks, or using a VPN.`;
      status.style.color = '#b3261e';
    }
  }
})();

// Colorblind-safe pair (Okabe-Ito): blue for actual data, amber for predictions.
const COLOR_ACTUAL = '#0072B2';
const COLOR_PREDICTED = '#E69F00';
const COLOR_SPLIT_LINE = '#7A8C94';
const SPLIT_COLORS = { Train: '#0072B2', Validation: '#E69F00', Test: '#2F7D5A' };

// =======================================================================
// 1. File loading
// =======================================================================

el.dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  el.dropzone.classList.add('dragover');
});
el.dropzone.addEventListener('dragleave', () => el.dropzone.classList.remove('dragover'));
el.dropzone.addEventListener('drop', (e) => {
  e.preventDefault();
  el.dropzone.classList.remove('dragover');
  if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});
el.fileInput.addEventListener('change', (e) => {
  if (e.target.files.length) handleFile(e.target.files[0]);
});

function handleFile(file) {
  el.fileStatus.textContent = `Reading "${file.name}"…`;

  const reader = new FileReader();
  reader.onload = (event) => {
    try {
      const data = new Uint8Array(event.target.result);
      // cellDates: true makes SheetJS return JS Date objects for date cells
      const workbook = XLSX.read(data, { type: 'array', cellDates: true });
      const firstSheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { raw: true, defval: null });

      if (!rows.length) {
        el.fileStatus.textContent = 'The file appears to be empty.';
        return;
      }

      state.headers = Object.keys(rows[0]);
      state.rows = rows;

      el.fileStatus.textContent = `Loaded "${file.name}" — ${rows.length} rows, ${state.headers.length} columns.`;
      el.dropzoneLabel.textContent = file.name;

      populateColumnSelectors();
      revealConfigSections();
    } catch (err) {
      console.error(err);
      el.fileStatus.textContent = `Could not read this file: ${err.message}`;
    }
  };
  reader.readAsArrayBuffer(file);
}

function populateColumnSelectors() {
  const buildOptions = (selectEl, guessFn) => {
    selectEl.innerHTML = '';
    state.headers.forEach((h) => {
      const opt = document.createElement('option');
      opt.value = h;
      opt.textContent = h;
      selectEl.appendChild(opt);
    });
    const guess = guessFn(state.headers);
    if (guess) selectEl.value = guess;
  };

  buildOptions(el.dateCol, (headers) => headers.find((h) => /date/i.test(h)));
  buildOptions(el.targetCol, (headers) => headers.find((h) => !/date|water|level|temp/i.test(h)));
  buildOptions(el.waterCol, (headers) => headers.find((h) => /water|level|reservoir/i.test(h)));
  buildOptions(el.tempCol, (headers) => headers.find((h) => /temp/i.test(h)));

  plotRawSeries();
}

function revealConfigSections() {
  el.columnSection.hidden = false;
  el.splitSection.hidden = false;
  el.modelSection.hidden = false;
  el.trainingSection.hidden = false;
  el.runButton.hidden = false;
  el.rawPreview.hidden = false;
  el.emptyState.hidden = true;
}

// =======================================================================
// 2. UI wiring (mode toggle, collapsibles, sliders, re-plot on change)
// =======================================================================

el.modeRadios.forEach((radio) => {
  radio.addEventListener('change', () => {
    const isMultivariate = document.querySelector('input[name="mode"]:checked').value === 'multivariate';
    el.multivariateCols.hidden = !isMultivariate;
  });
});

document.querySelectorAll('.collapsible__toggle').forEach((btn) => {
  btn.addEventListener('click', () => {
    const section = btn.closest('.collapsible');
    const isOpen = section.getAttribute('data-open') === 'true';
    section.setAttribute('data-open', String(!isOpen));
    btn.setAttribute('aria-expanded', String(!isOpen));
  });
});

el.trainPct.addEventListener('input', () => { el.trainPctOut.textContent = el.trainPct.value; });
el.valPct.addEventListener('input', () => { el.valPctOut.textContent = el.valPct.value; });

el.modelType.addEventListener('change', updateModelDefaults);

function updateModelDefaults() {
  const type = el.modelType.value;
  const defaults = {
    RNN: { u1: 90, u2: 32, note: 'Simple RNN — compact recurrent baseline with two recurrent layers.' },
    LSTM: { u1: 128, u2: 32, note: 'LSTM — gated memory cells for longer temporal dependencies.' },
    GRU: { u1: 128, u2: 32, note: 'GRU — gated recurrent model with a lighter parameterization than LSTM.' },
  };
  const d = defaults[type] || defaults.RNN;
  el.rnnUnits1.value = d.u1;
  el.rnnUnits2.value = d.u2;
  el.modelNote.textContent = d.note;
  if (el.progressModelBadge) el.progressModelBadge.textContent = type === 'RNN' ? 'Simple RNN' : type;
}

el.targetCol.addEventListener('change', plotRawSeries);
updateModelDefaults();
el.dateCol.addEventListener('change', plotRawSeries);

function plotRawSeries() {
  const dateKey = el.dateCol.value;
  const targetKey = el.targetCol.value;
  if (!dateKey || !targetKey || !state.rows.length) return;

  const sorted = [...state.rows]
    .sort((a, b) => toDate(a[dateKey]) - toDate(b[dateKey]))
    .filter((r) => {
      const d = toDate(r[dateKey]);
      const v = Number(r[targetKey]);
      return Number.isFinite(d.getTime()) && Number.isFinite(v);
    });

  const dates = sorted.map((r) => toDate(r[dateKey]));
  const values = sorted.map((r) => Number(r[targetKey]));
  if (!values.length) return;

  const freq = inferFrequency(dates);
  const periodInfo = chooseSeasonalPeriod(values, freq);

  renderTimeDiagnostics(dates, values, freq, periodInfo);

  // Large observed series, shown separately before STL.
  Plotly.newPlot(
    el.rawPlot,
    [{
      x: dates,
      y: values,
      type: 'scatter',
      mode: 'lines+markers',
      line: { color: COLOR_ACTUAL, width: 2.2 },
      marker: { size: 3.5, color: COLOR_ACTUAL, opacity: 0.55 },
      name: 'Instrument',
      hovertemplate: '%{x|%d %b %Y}<br>Instrument: %{y:.3f}<extra></extra>'
    }],
    baseLayout('Observed instrument time series', 'Date', 'Instrument reading'),
    { displayModeBar: false, responsive: true }
  );

  const stlInput = document.getElementById('stl-period');
  if (stlInput) stlInput.value = periodInfo.period;

  el.decompositionCard.hidden = false;
  el.decompMeta.textContent = `Auto period ${periodInfo.period}`;
  el.decompNote.textContent =
    `Auto period ${periodInfo.period} was selected automatically. ` +
    `Enter one integer period and click “Update STL” to change the decomposition.`;

  renderDecomposition(dates, values, periodInfo.period);
}

function inferFrequency(dates) {
  if (dates.length < 2) {
    return { label: 'Insufficient data', medianDays: NaN, dominantDays: NaN, share: 0, deltas: [], counts: new Map() };
  }

  const deltas = [];
  for (let i = 1; i < dates.length; i++) {
    const days = (dates[i] - dates[i - 1]) / 86400000;
    if (Number.isFinite(days) && days > 0) deltas.push(days);
  }

  if (!deltas.length) {
    return { label: 'Irregular', medianDays: NaN, dominantDays: NaN, share: 0, deltas: [], counts: new Map() };
  }

  const rounded = deltas.map((d) => Math.round(d * 1000) / 1000);
  const counts = new Map();
  rounded.forEach((d) => counts.set(d, (counts.get(d) || 0) + 1));

  const dominantDays = [...counts.entries()]
    .sort((a, b) => b[1] - a[1] || a[0] - b[0])[0][0];

  const sorted = [...rounded].sort((a, b) => a - b);
  const medianDays = sorted[Math.floor(sorted.length / 2)];
  const share = counts.get(dominantDays) / rounded.length;

  let label = 'Irregular';
  const near = (x, y, tol) => Math.abs(x - y) <= tol;

  if (near(dominantDays, 1, .02)) label = 'D (daily)';
  else if (near(dominantDays, 7, .05)) label = 'W (weekly)';
  else if (near(dominantDays, 14, .05)) label = '2W';
  else if (near(dominantDays, 15, .05)) label = '15D';
  else if (near(dominantDays, 30, 1.2)) label = 'M (~monthly)';
  else if (near(dominantDays, 90, 3)) label = 'Q (~quarterly)';
  else if (near(dominantDays, 365, 5)) label = 'Y (~annual)';
  else label = `${formatDays(dominantDays)} interval`;

  return { label, medianDays, dominantDays, share, deltas: rounded, counts };
}

function formatDays(days) {
  if (!Number.isFinite(days)) return '—';
  if (days < 1) return `${Math.round(days * 24)} h`;
  if (Math.abs(days - Math.round(days)) < 0.01) return `${Math.round(days)} d`;
  return `${days.toFixed(2)} d`;
}

function chooseSeasonalPeriod(values, freq) {
  const n = values.length;
  const candidates = [2, 4, 6, 12, 24].filter((p) => p < Math.floor(n / 3));

  if (!candidates.length) {
    return { period: Math.max(2, Math.floor(n / 4)), scores: [], frequency: freq.label };
  }

  const xMean = (n - 1) / 2;
  const yMean = values.reduce((a, b) => a + b, 0) / n;

  let num = 0;
  let den = 0;
  for (let i = 0; i < n; i++) {
    const dx = i - xMean;
    num += dx * (values[i] - yMean);
    den += dx * dx;
  }

  const slope = den ? num / den : 0;
  const detrended = values.map((v, i) => v - (yMean + slope * (i - xMean)));

  const scores = candidates.map((p) => ({
    period: p,
    score: Math.abs(acfAtLag(detrended, p))
  }));

  scores.sort((a, b) => b.score - a.score);
  return { period: scores[0].period, scores, frequency: freq.label };
}

function acfAtLag(values, lag) {
  const n = values.length;
  if (lag >= n) return 0;

  const mean = values.reduce((a, b) => a + b, 0) / n;
  let den = 0;
  let num = 0;

  for (let i = 0; i < n; i++) den += (values[i] - mean) ** 2;
  for (let i = lag; i < n; i++) {
    num += (values[i] - mean) * (values[i - lag] - mean);
  }

  return den ? num / den : 0;
}

function renderTimeDiagnostics(dates, values, freq, periodInfo) {
  el.frequencyCard.hidden = false;

  el.freqValue.textContent = freq.label;
  el.freqNote.textContent =
    `${Math.round((freq.share || 0) * 100)}% of intervals match the dominant step`;

  el.deltaValue.textContent = formatDays(freq.dominantDays);
  el.deltaNote.textContent = `Median: ${formatDays(freq.medianDays)}`;

  el.nValue.textContent = values.length.toLocaleString();

  el.periodValue.textContent = periodInfo.period;
  el.periodNote.textContent = 'selected automatically from candidate cycles';

  const entries = [...freq.counts.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 12);

  el.deltaTableBody.innerHTML = entries.map(([d, c]) => `
    <tr>
      <td>${formatDays(d)}</td>
      <td>${c}</td>
      <td>${(100 * c / freq.deltas.length).toFixed(1)}%</td>
    </tr>
  `).join('');

  Plotly.newPlot(
    el.deltaPlot,
    [{
      x: entries.map((e) => formatDays(e[0])),
      y: entries.map((e) => e[1]),
      type: 'bar',
      marker: { color: '#4f6f7a', line: { color: '#29434d', width: 0.6 } },
      hovertemplate: 'Δt = %{x}<br>Count = %{y}<extra></extra>'
    }],
    baseLayout('Observed Δt frequencies', 'Time interval', 'Count'),
    { displayModeBar: false, responsive: true }
  );
}

// Self-contained browser decomposition.
// No server-side statsmodels dependency is needed on GitHub Pages.
function seasonalDecomposition(values, period) {
  const n = values.length;
  const p = Math.max(2, Math.min(Math.floor(Number(period)), Math.floor(n / 3)));

  let trend = movingAverage(values, Math.max(3, odd(Math.min(n - 1, 2 * p + 1))));
  let seasonal = new Array(n).fill(0);

  for (let iter = 0; iter < 3; iter++) {
    const detrended = values.map((v, i) => v - trend[i]);
    const phaseMeans = new Array(p).fill(0);
    const phaseCounts = new Array(p).fill(0);

    for (let i = 0; i < n; i++) {
      if (Number.isFinite(detrended[i])) {
        phaseMeans[i % p] += detrended[i];
        phaseCounts[i % p]++;
      }
    }

    for (let j = 0; j < p; j++) {
      phaseMeans[j] = phaseCounts[j] ? phaseMeans[j] / phaseCounts[j] : 0;
    }

    const meanSeason = phaseMeans.reduce((a, b) => a + b, 0) / p;
    for (let j = 0; j < p; j++) phaseMeans[j] -= meanSeason;

    seasonal = Array.from({ length: n }, (_, i) => phaseMeans[i % p]);

    trend = movingAverage(
      values.map((v, i) => v - seasonal[i]),
      Math.max(3, odd(Math.min(n - 1, Math.max(3, Math.floor(1.5 * p) + 1))))
    );
  }

  const residual = values.map((v, i) => v - trend[i] - seasonal[i]);
  return { trend, seasonal, residual };
}

function renderDecomposition(dates, values, period) {
  const numericPeriod = Math.floor(Number(period));

  if (!Number.isFinite(numericPeriod) || numericPeriod < 2 || numericPeriod >= values.length / 3) {
    el.decompNote.textContent =
      `Invalid STL period. Use one integer from 2 to ${Math.max(2, Math.floor(values.length / 3) - 1)}.`;
    return;
  }

  const d = seasonalDecomposition(values, numericPeriod);

  el.decompositionCard.hidden = false;
  el.decompMeta.textContent = `Period ${numericPeriod}`;

  const common = { displayModeBar: false, responsive: true };

  Plotly.newPlot(
    el.decompTrend,
    [{ x: dates, y: d.trend, mode: 'lines', line: { color: '#2f7d5a', width: 2.2 } }],
    baseLayout('Trend', 'Date', 'Trend'),
    common
  );

  Plotly.newPlot(
    el.decompSeasonal,
    [{ x: dates, y: d.seasonal, mode: 'lines', line: { color: '#a65e00', width: 1.8 } }],
    baseLayout('Seasonal', 'Date', 'Seasonal'),
    common
  );

  Plotly.newPlot(
    el.decompResidual,
    [
      {
        x: dates,
        y: d.residual,
        mode: 'lines+markers',
        marker: { size: 3, color: '#6b5b95' },
        line: { color: '#6b5b95', width: 1 }
      },
      {
        x: [dates[0], dates[dates.length - 1]],
        y: [0, 0],
        mode: 'lines',
        line: { color: '#1b2b33', dash: 'dash', width: 1 },
        showlegend: false
      }
    ],
    baseLayout('Residual', 'Date', 'Residual'),
    common
  );
}

function odd(x) {
  const k = Math.max(3, Math.round(x));
  return k % 2 ? k : k + 1;
}

function movingAverage(values, window) {
  const n = values.length;
  const w = Math.max(3, Math.min(window, n % 2 ? n : n - 1));
  const half = Math.floor(w / 2);
  const out = new Array(n);

  for (let i = 0; i < n; i++) {
    let sum = 0;
    let count = 0;

    for (let j = Math.max(0, i - half); j <= Math.min(n - 1, i + half); j++) {
      if (Number.isFinite(values[j])) {
        sum += values[j];
        count++;
      }
    }

    out[i] = count ? sum / count : values[i];
  }

  return out;
}

// Single-number STL control.
const stlApply = document.getElementById('stl-apply');
if (stlApply) {
  stlApply.addEventListener('click', () => {
    if (!state.rows.length) return;

    const dateKey = el.dateCol.value;
    const targetKey = el.targetCol.value;
    const period = Math.floor(Number(document.getElementById('stl-period').value));

    const sorted = [...state.rows]
      .sort((a, b) => toDate(a[dateKey]) - toDate(b[dateKey]))
      .filter((r) => {
        const d = toDate(r[dateKey]);
        const v = Number(r[targetKey]);
        return Number.isFinite(d.getTime()) && Number.isFinite(v);
      });

    const dates = sorted.map((r) => toDate(r[dateKey]));
    const values = sorted.map((r) => Number(r[targetKey]));

    renderDecomposition(dates, values, period);
  });
}

function toDate(value) {
  if (value instanceof Date) return value;

  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);
    return parsed
      ? new Date(Date.UTC(1899, 11, 30) + value * 86400000)
      : new Date(NaN);
  }

  return new Date(value);
}

function baseLayout(title, xTitle, yTitle) {
  return {
    title: { text: title, font: { family: 'Inter, sans-serif', size: 14 } },
    xaxis: { title: xTitle, gridcolor: '#e6ebec' },
    yaxis: { title: yTitle, gridcolor: '#e6ebec' },
    margin: { t: 40, r: 20, b: 45, l: 55 },
    paper_bgcolor: 'white',
    plot_bgcolor: 'white',
    font: { family: 'Inter, sans-serif', size: 12, color: '#1b2b33' },
    legend: { orientation: 'h', y: -0.2 }
  };
}

// =======================================================================
// 3. Min-max scaler (mirrors sklearn.preprocessing.MinMaxScaler)
// =======================================================================

class MinMaxScaler {
  fit(values) {
    this.dataMin = Math.min(...values);
    this.dataMax = Math.max(...values);
    this.range = (this.dataMax - this.dataMin) || 1e-8; // avoid div-by-zero on constant columns
    return this;
  }
  transform(values) {
    return values.map((v) => (v - this.dataMin) / this.range);
  }
  inverseTransform(values) {
    return values.map((v) => v * this.range + this.dataMin);
  }
}

// =======================================================================
// 4. Sequence building (mirrors the original create_sequences() helper)
// =======================================================================

function createSequences(matrix, window, targetIndex) {
  const X = [];
  const y = [];
  for (let i = 0; i <= matrix.length - window - 1; i++) {
    X.push(matrix.slice(i, i + window));
    y.push([matrix[i + window][targetIndex]]);
  }
  return { X, y };
}

// =======================================================================
// 5. Evaluation metrics (mirrors sklearn.metrics)
// =======================================================================

function evaluateMetrics(yTrue, yPred) {
  const n = yTrue.length;
  const meanY = yTrue.reduce((a, b) => a + b, 0) / n;

  let sumSqErr = 0;
  let sumAbsErr = 0;
  let sumSqTotal = 0;

  for (let i = 0; i < n; i++) {
    const err = yTrue[i] - yPred[i];
    sumSqErr += err * err;
    sumAbsErr += Math.abs(err);
    sumSqTotal += (yTrue[i] - meanY) ** 2;
  }

  const mse = sumSqErr / n;
  return {
    r2: 1 - sumSqErr / (sumSqTotal || 1e-8),
    mae: sumAbsErr / n,
    mse,
    rmse: Math.sqrt(mse),
  };
}

// =======================================================================
// 6. Main pipeline: run on "Run model" click
// =======================================================================

el.runButton.addEventListener('click', runPipeline);

async function runPipeline() {
  el.runButton.disabled = true;
  el.trainingProgress.hidden = false;
  el.progressFill.style.width = '0%';
  el.progressLabel.textContent = 'Preparing data…';

  try {
    // --- Read configuration from the UI ---------------------------------
    const dateKey = el.dateCol.value;
    const targetKey = el.targetCol.value;
    const mode = document.querySelector('input[name="mode"]:checked').value;
    const waterKey = el.waterCol.value;
    const tempKey = el.tempCol.value;

    const trainPct = Number(el.trainPct.value);
    const valPct = Number(el.valPct.value);
    const seqLen = Number(el.seqLength.value);
    const units1 = Number(el.rnnUnits1.value);
    const units2 = Number(el.rnnUnits2.value);
    const dropoutRate = Number(el.dropoutRate.value);
    const learningRate = Number(el.learningRate.value);
    const epochs = Number(el.epochs.value);
    const batchSize = Number(el.batchSize.value);
    const patience = Number(el.patience.value);

    // --- Build the feature list and target index -------------------------
    // Univariate mode:   features = [target]
    // Multivariate mode: features = [target, water level, temperature]
    const featureKeys = mode === 'multivariate' ? [targetKey, waterKey, tempKey] : [targetKey];
    const targetIndex = 0; // target is always the first feature column

    // --- Sort rows chronologically and build the raw numeric matrix ------
    const sorted = [...state.rows].sort((a, b) => toDate(a[dateKey]) - toDate(b[dateKey]));
    const dates = sorted.map((r) => toDate(r[dateKey]));
    const matrix = sorted.map((r) => featureKeys.map((k) => Number(r[k])));

    const n = matrix.length;
    const trainSize = Math.floor(n * (trainPct / 100));
    const valSize = Math.floor(n * (valPct / 100));

    const trainRaw = matrix.slice(0, trainSize);
    const valRaw = matrix.slice(trainSize, trainSize + valSize);
    const testRaw = matrix.slice(trainSize + valSize);

    // --- Fit one MinMaxScaler per feature, using the training split only -
    const scalers = featureKeys.map((_, f) => new MinMaxScaler().fit(trainRaw.map((row) => row[f])));
    const scaleMatrix = (mat) => mat.map((row) => row.map((v, f) => scalers[f].transform([v])[0]));

    const trainScaled = scaleMatrix(trainRaw);
    const valScaled = scaleMatrix(valRaw);
    const testScaled = scaleMatrix(testRaw);

    // --- Build sliding-window sequences, carrying the trailing window ----
    // from the previous split forward (same approach as the original
    // Python pipeline) so validation/test predictions are not starved of
    // context right at the split boundary.
    const { X: XTrainArr, y: yTrainArr } = createSequences(trainScaled, seqLen, targetIndex);
    const valInput = trainScaled.slice(-seqLen).concat(valScaled);
    const { X: XValArr, y: yValArr } = createSequences(valInput, seqLen, targetIndex);
    const testInput = valScaled.slice(-seqLen).concat(testScaled);
    const { X: XTestArr, y: yTestArr } = createSequences(testInput, seqLen, targetIndex);

    const numFeatures = featureKeys.length;
    const XTrain = tf.tensor3d(XTrainArr, [XTrainArr.length, seqLen, numFeatures]);
    const yTrain = tf.tensor2d(yTrainArr, [yTrainArr.length, 1]);
    const XVal = tf.tensor3d(XValArr, [XValArr.length, seqLen, numFeatures]);
    const yVal = tf.tensor2d(yValArr, [yValArr.length, 1]);
    const XTest = tf.tensor3d(XTestArr, [XTestArr.length, seqLen, numFeatures]);
    const yTest = tf.tensor2d(yTestArr, [yTestArr.length, 1]);

    // --- Build the model ---------------------------------------------------
    const modelType = el.modelType.value;
    if (el.progressModelBadge) el.progressModelBadge.textContent = modelType === 'RNN' ? 'Simple RNN' : modelType;

    const model = tf.sequential();
    const recurrentOptions = { units: units1, returnSequences: true, inputShape: [seqLen, numFeatures] };
    if (modelType === 'LSTM') {
      recurrentOptions.activation = 'tanh';
      recurrentOptions.recurrentActivation = 'sigmoid';
      model.add(tf.layers.lstm(recurrentOptions));
    } else if (modelType === 'GRU') {
      model.add(tf.layers.gru(recurrentOptions));
    } else {
      model.add(tf.layers.simpleRNN(recurrentOptions));
    }
    model.add(tf.layers.dropout({ rate: dropoutRate }));
    const second = { units: units2, returnSequences: false };
    if (modelType === 'LSTM') {
      second.activation = 'tanh';
      second.recurrentActivation = 'sigmoid';
      model.add(tf.layers.lstm(second));
    } else if (modelType === 'GRU') {
      model.add(tf.layers.gru(second));
    } else {
      model.add(tf.layers.simpleRNN(second));
    }
    model.add(tf.layers.dense({ units: 64, activation: 'relu' }));
    model.add(tf.layers.dense({ units: 32, activation: 'relu' }));
    model.add(tf.layers.dense({ units: 1 }));
    model.compile({ optimizer: tf.train.adam(learningRate), loss: 'meanSquaredError', metrics: ['mae'] });

    // --- Train, with early stopping + "reduce LR on plateau" -----------------
    // NOTE: we deliberately do NOT use tf.callbacks.earlyStopping() combined
    // with another callback in the same array — mixing a built-in Callback
    // instance with a plain-object callback triggers a known TensorFlow.js
    // bug ("setParams is not a function", see tensorflow/tfjs#1792).
    // Instead we drive training epoch-by-epoch ourselves, which also lets us
    // faithfully replicate Keras' restore_best_weights=True behaviour.
    let bestValLoss = Infinity;
    let bestWeights = null;
    const trainLossHistory = [];
    const valLossHistory = [];
    let earlyStopWait = 0;
    let plateauWait = 0;
    const PLATEAU_PATIENCE = 8;
    const PLATEAU_FACTOR = 0.5;
    const MIN_DELTA = 1e-6;

    for (let epoch = 0; epoch < epochs; epoch++) {
      const history = await model.fit(XTrain, yTrain, {
        epochs: 1,
        batchSize,
        validationData: [XVal, yVal],
        verbose: 0,
      });
      const trainLoss = history.history.loss[0];
      const valLoss = history.history.val_loss[0];
      trainLossHistory.push(trainLoss);
      valLossHistory.push(valLoss);

      const pct = Math.min(100, Math.round(((epoch + 1) / epochs) * 100));
      el.progressFill.style.width = `${pct}%`;
      el.progressLabel.textContent = `Epoch ${epoch + 1}/${epochs} — val_loss: ${valLoss.toFixed(5)}`;

      if (valLoss < bestValLoss - MIN_DELTA) {
        bestValLoss = valLoss;
        earlyStopWait = 0;
        plateauWait = 0;
        // Keep a snapshot of the best weights so far (restore_best_weights)
        if (bestWeights) bestWeights.forEach((t) => t.dispose());
        bestWeights = model.getWeights().map((w) => w.clone());
      } else {
        earlyStopWait++;
        plateauWait++;

        if (plateauWait >= PLATEAU_PATIENCE) {
          model.optimizer.learningRate = model.optimizer.learningRate * PLATEAU_FACTOR;
          plateauWait = 0;
        }
        if (earlyStopWait >= patience) {
          el.progressLabel.textContent =
            `Early stopping at epoch ${epoch + 1} (best val_loss: ${bestValLoss.toFixed(5)})`;
          break;
        }
      }

      await tf.nextFrame(); // keep the UI responsive during training
    }

    // Restore the best-performing weights, mirroring restore_best_weights=True
    if (bestWeights) {
      model.setWeights(bestWeights);
      bestWeights.forEach((t) => t.dispose());
    }

    el.progressLabel.textContent = 'Training complete. Generating predictions…';

    // --- Predict and inverse-transform back to physical units -------------
    const inverseTarget = (arr2d) => arr2d.map((row) => scalers[targetIndex].inverseTransform(row)[0]);

    const trainPredScaled = await model.predict(XTrain).array();
    const valPredScaled = await model.predict(XVal).array();
    const testPredScaled = await model.predict(XTest).array();

    const trainPred = inverseTarget(trainPredScaled);
    const valPred = inverseTarget(valPredScaled);
    const testPred = inverseTarget(testPredScaled);

    const yTrainReal = inverseTarget(yTrainArr);
    const yValReal = inverseTarget(yValArr);
    const yTestReal = inverseTarget(yTestArr);

    // --- Align each split with its dates -----------------------------------
    const dateTrain = dates.slice(seqLen, seqLen + yTrainReal.length);
    const dateVal = dates.slice(trainSize, trainSize + yValReal.length);
    const dateTest = dates.slice(trainSize + valSize, trainSize + valSize + yTestReal.length);
    const splitDates = [dates[trainSize], dates[trainSize + valSize]];

    // --- Metrics -------------------------------------------------------------
    const metrics = {
      Train: evaluateMetrics(yTrainReal, trainPred),
      Validation: evaluateMetrics(yValReal, valPred),
      Test: evaluateMetrics(yTestReal, testPred),
    };

    renderTrainingCurve(trainLossHistory, valLossHistory, modelType);
    renderMetrics(metrics);
    renderMainPlot({ dateTrain, yTrainReal, trainPred, dateVal, yValReal, valPred, dateTest, yTestReal, testPred, splitDates }, targetKey);
    renderResidualPlot({ dateTrain, yTrainReal, trainPred, dateVal, yValReal, valPred, dateTest, yTestReal, testPred });
    renderScatterPlot({ yTrainReal, trainPred, yValReal, valPred, yTestReal, testPred });

    el.trainingProgress.hidden = true;

    // Free up GPU/CPU memory held by tensors
    [XTrain, yTrain, XVal, yVal, XTest, yTest].forEach((t) => t.dispose());
  } catch (err) {
    console.error(err);
    el.progressLabel.textContent = `Error: ${err.message}`;
  } finally {
    el.runButton.disabled = false;
  }
}

// =======================================================================
// 7. Rendering
// =======================================================================

function renderTrainingCurve(trainLoss, valLoss, modelType) {
  el.trainingCurveCard.hidden = false;
  const epochs = trainLoss.map((_, i) => i + 1);
  Plotly.newPlot(el.trainingCurve, [
    { x: epochs, y: trainLoss, name: 'Training loss', mode: 'lines', line: { color: COLOR_ACTUAL, width: 2.2 } },
    { x: epochs, y: valLoss, name: 'Validation loss', mode: 'lines', line: { color: COLOR_PREDICTED, width: 2.2 } },
  ], baseLayout(`${modelType === 'RNN' ? 'Simple RNN' : modelType} learning curve`, 'Epoch', 'MSE loss'), { displayModeBar: false, responsive: true });
}

function renderMetrics(metrics) {
  el.metricsCard.hidden = false;
  el.metricsTableBody.innerHTML = '';
  Object.entries(metrics).forEach(([split, m]) => {
    const row = document.createElement('tr');
    row.innerHTML = `
      <td>${split}</td>
      <td>${m.r2.toFixed(4)}</td>
      <td>${m.mae.toFixed(4)}</td>
      <td>${m.mse.toFixed(4)}</td>
      <td>${m.rmse.toFixed(4)}</td>`;
    el.metricsTableBody.appendChild(row);
  });
}

function renderMainPlot(d, targetKey) {
  el.mainPlotCard.hidden = false;

  const traces = [
    { x: d.dateTrain, y: d.yTrainReal, name: 'Actual (Train)', mode: 'lines', line: { color: COLOR_ACTUAL } },
    { x: d.dateTrain, y: d.trainPred, name: 'Predicted (Train)', mode: 'lines', line: { color: COLOR_PREDICTED, dash: 'dash' } },
    { x: d.dateVal, y: d.yValReal, name: 'Actual (Val)', mode: 'lines', line: { color: COLOR_ACTUAL }, showlegend: false },
    { x: d.dateVal, y: d.valPred, name: 'Predicted (Val)', mode: 'lines', line: { color: COLOR_PREDICTED, dash: 'dash' }, showlegend: false },
    { x: d.dateTest, y: d.yTestReal, name: 'Actual (Test)', mode: 'lines', line: { color: COLOR_ACTUAL }, showlegend: false },
    { x: d.dateTest, y: d.testPred, name: 'Predicted (Test)', mode: 'lines', line: { color: COLOR_PREDICTED, dash: 'dash' }, showlegend: false },
  ];

  const layout = baseLayout('Actual vs. predicted', 'Date', `${targetKey} (mm)`);
  layout.shapes = d.splitDates.map((sd) => ({
    type: 'line', x0: sd, x1: sd, y0: 0, y1: 1, yref: 'paper',
    line: { color: COLOR_SPLIT_LINE, dash: 'dot', width: 1 },
  }));

  Plotly.newPlot(el.mainPlot, traces, layout, { displayModeBar: false, responsive: true });
}

function renderResidualPlot(d) {
  el.residualPlotCard.hidden = false;

  // All three splits are shown on one time axis, colored by split — a
  // simpler alternative to three separate subplots that still makes
  // any drift or bias in the residuals easy to spot over time.
  const residual = (real, pred) => real.map((v, i) => v - pred[i]);

  const traces = [
    { x: d.dateTrain, y: residual(d.yTrainReal, d.trainPred), name: 'Train', mode: 'lines', line: { color: SPLIT_COLORS.Train } },
    { x: d.dateVal, y: residual(d.yValReal, d.valPred), name: 'Validation', mode: 'lines', line: { color: SPLIT_COLORS.Validation } },
    { x: d.dateTest, y: residual(d.yTestReal, d.testPred), name: 'Test', mode: 'lines', line: { color: SPLIT_COLORS.Test } },
  ];

  const layout = baseLayout('Residuals over time', 'Date', 'Residual (mm)');
  layout.shapes = [{ type: 'line', x0: d.dateTrain[0], x1: d.dateTest[d.dateTest.length - 1], y0: 0, y1: 0, line: { color: '#1b2b33', dash: 'dash', width: 1 } }];

  Plotly.newPlot(el.residualPlot, traces, layout, { displayModeBar: false, responsive: true });
}

function renderScatterPlot(d) {
  el.scatterPlotCard.hidden = false;

  const allActual = [...d.yTrainReal, ...d.yValReal, ...d.yTestReal];
  const allPred = [...d.trainPred, ...d.valPred, ...d.testPred];
  const lo = Math.min(...allActual, ...allPred);
  const hi = Math.max(...allActual, ...allPred);

  const traces = [
    { x: d.yTrainReal, y: d.trainPred, name: 'Train', mode: 'markers', marker: { color: SPLIT_COLORS.Train, size: 6, opacity: 0.65 } },
    { x: d.yValReal, y: d.valPred, name: 'Validation', mode: 'markers', marker: { color: SPLIT_COLORS.Validation, size: 6, opacity: 0.65 } },
    { x: d.yTestReal, y: d.testPred, name: 'Test', mode: 'markers', marker: { color: SPLIT_COLORS.Test, size: 6, opacity: 0.65 } },
    { x: [lo, hi], y: [lo, hi], name: '1:1 line', mode: 'lines', line: { color: '#1b2b33', dash: 'dash', width: 1 } },
  ];

  Plotly.newPlot(el.scatterPlot, traces, baseLayout('Actual vs. predicted', 'Actual', 'Predicted'), { displayModeBar: false, responsive: true });
}

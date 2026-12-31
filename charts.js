/**
 * Ravin Smart Stock Transfer System — Dashboard charts (Chart.js wrappers).
 * Status colors (shortage/surplus/healthy) are reserved semantic colors and
 * never reused as generic series colors; categorical series use the accent
 * pair. Colors are read from CSS custom properties so charts stay correct
 * in both light and dark themes.
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else root.Charts = factory();
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var registry = new Map();

  function cssVar(name, fallback) {
    try {
      var v = getComputedStyle(document.documentElement).getPropertyValue(name).trim();
      return v || fallback;
    } catch (e) { return fallback; }
  }

  function palette() {
    return {
      text: cssVar('--chart-text', '#5b6475'),
      grid: cssVar('--chart-grid', 'rgba(120,130,150,0.15)'),
      accent: cssVar('--accent', '#d9a443'),
      accent2: cssVar('--primary-light', '#3a5da8'),
      critical: cssVar('--status-critical', '#c0463a'),
      warning: cssVar('--status-warning', '#d9a443'),
      good: cssVar('--status-good', '#2f7d5b'),
      neutral: cssVar('--status-neutral', '#9aa2b1'),
    };
  }

  function destroy(canvasId) {
    var existing = registry.get(canvasId);
    if (existing) { existing.destroy(); registry.set(canvasId, null); }
  }

  function baseOptions(pal, extra) {
    var opts = {
      responsive: true,
      maintainAspectRatio: false,
      animation: { duration: 400 },
      plugins: {
        legend: { labels: { color: pal.text, usePointStyle: true, boxWidth: 8 } },
        tooltip: { mode: 'index', intersect: false },
      },
      scales: {
        x: { ticks: { color: pal.text }, grid: { color: pal.grid } },
        y: { ticks: { color: pal.text }, grid: { color: pal.grid }, beginAtZero: true },
      },
    };
    return Object.assign(opts, extra || {});
  }

  function ensureChart(canvasEl, config) {
    if (typeof Chart === 'undefined') return null;
    destroy(canvasEl.id);
    var chart = new Chart(canvasEl.getContext('2d'), config);
    registry.set(canvasEl.id, chart);
    return chart;
  }

  /** Grouped bar: units moving out vs. in, per branch. */
  function renderStockMovement(canvasEl, branches, outQty, inQty) {
    var pal = palette();
    return ensureChart(canvasEl, {
      type: 'bar',
      data: {
        labels: branches,
        datasets: [
          { label: 'Units Transferring Out', data: outQty, backgroundColor: pal.warning, borderRadius: 4, maxBarThickness: 26 },
          { label: 'Units Transferring In', data: inQty, backgroundColor: pal.accent2, borderRadius: 4, maxBarThickness: 26 },
        ],
      },
      options: baseOptions(pal),
    });
  }

  /** Grouped bar: total sales qty vs current stock qty, per branch. */
  function renderSalesVsStock(canvasEl, branches, salesQty, stockQty) {
    var pal = palette();
    return ensureChart(canvasEl, {
      type: 'bar',
      data: {
        labels: branches,
        datasets: [
          { label: 'Units Sold (period)', data: salesQty, backgroundColor: pal.good, borderRadius: 4, maxBarThickness: 26 },
          { label: 'Current Stock', data: stockQty, backgroundColor: pal.neutral, borderRadius: 4, maxBarThickness: 26 },
        ],
      },
      options: baseOptions(pal),
    });
  }

  /** Horizontal bar: branches most in need (sum of shortage qty needed). */
  function renderTopNeedBranches(canvasEl, labels, values) {
    var pal = palette();
    return ensureChart(canvasEl, {
      type: 'bar',
      data: { labels: labels, datasets: [{ label: 'Units needed', data: values, backgroundColor: pal.critical, borderRadius: 4 }] },
      options: baseOptions(pal, { indexAxis: 'y', plugins: { legend: { display: false } } }),
    });
  }

  /** Horizontal bar: branches with the most surplus stock available to give. */
  function renderTopSurplusBranches(canvasEl, labels, values) {
    var pal = palette();
    return ensureChart(canvasEl, {
      type: 'bar',
      data: { labels: labels, datasets: [{ label: 'Units available', data: values, backgroundColor: pal.warning, borderRadius: 4 }] },
      options: baseOptions(pal, { indexAxis: 'y', plugins: { legend: { display: false } } }),
    });
  }

  /** Horizontal bar: item codes with the largest suggested transfer quantity. */
  function renderTopItemsNeedingTransfer(canvasEl, labels, values) {
    var pal = palette();
    return ensureChart(canvasEl, {
      type: 'bar',
      data: { labels: labels, datasets: [{ label: 'Units suggested', data: values, backgroundColor: pal.accent, borderRadius: 4 }] },
      options: baseOptions(pal, { indexAxis: 'y', plugins: { legend: { display: false } } }),
    });
  }

  return {
    renderStockMovement: renderStockMovement,
    renderSalesVsStock: renderSalesVsStock,
    renderTopNeedBranches: renderTopNeedBranches,
    renderTopSurplusBranches: renderTopSurplusBranches,
    renderTopItemsNeedingTransfer: renderTopItemsNeedingTransfer,
    destroy: destroy,
  };
});

/**
 * Ravin Smart Stock Transfer System — Analysis Engine
 * Pure calculation logic, no DOM/UI dependencies, so it can be unit-tested
 * in Node and reused unchanged in the browser.
 *
 * Core formulas (as specified):
 *   avgDailySales   = soldQty / periodDays
 *   coverageDays    = currentStock / avgDailySales   (special-cased when avgDailySales = 0)
 *   turnoverRate    = soldQty / currentStock          (special-cased when currentStock = 0)
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = factory();
  } else {
    root.AnalysisEngine = factory();
  }
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var MS_PER_DAY = 24 * 60 * 60 * 1000;
  var SEP = '␟'; // unlikely to collide with real data

  function toDateOnly(d) {
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }

  /** Inclusive day count between two dates (same day => 1). */
  function dayDiffInclusive(start, end) {
    var s = toDateOnly(start);
    var e = toDateOnly(end);
    return Math.round((e - s) / MS_PER_DAY) + 1;
  }

  function makeKey(parts) {
    return parts
      .map(function (p) {
        return p === null || p === undefined ? '' : String(p).trim();
      })
      .join(SEP);
  }

  function splitKey(key) {
    return key.split(SEP);
  }

  function num(v) {
    var n = Number(v);
    return isFinite(n) ? n : 0;
  }

  /**
   * Aggregate normalized sales + stock rows into one row per
   * (branch, itemCode, size), with the derived metrics.
   *
   * @param {Array<{branch,itemCode,department,size,soldQty,salesValue,salesDate:Date}>} salesRows
   * @param {Array<{branch,itemCode,department,size,stockQty,itemPrice}>} stockRows
   * @param {{start:Date, end:Date}} period
   */
  function runAnalysis(salesRows, stockRows, period) {
    var periodDays = Math.max(1, dayDiffInclusive(period.start, period.end));
    var periodStart = toDateOnly(period.start).getTime();
    var periodEnd = toDateOnly(period.end).getTime();

    var salesAgg = new Map();
    for (var i = 0; i < salesRows.length; i++) {
      var r = salesRows[i];
      if (!r.salesDate) continue;
      var t = toDateOnly(r.salesDate).getTime();
      if (t < periodStart || t > periodEnd) continue;
      var key = makeKey([r.branch, r.itemCode, r.size]);
      var a = salesAgg.get(key);
      if (!a) {
        a = { soldQty: 0, salesValue: 0, department: r.department || '' };
        salesAgg.set(key, a);
      }
      a.soldQty += num(r.soldQty);
      a.salesValue += num(r.salesValue);
      if (!a.department && r.department) a.department = r.department;
    }

    var stockAgg = new Map();
    for (var j = 0; j < stockRows.length; j++) {
      var sr = stockRows[j];
      var skey = makeKey([sr.branch, sr.itemCode, sr.size]);
      var sa = stockAgg.get(skey);
      if (!sa) {
        sa = { stockQty: 0, itemPrice: num(sr.itemPrice), department: sr.department || '' };
        stockAgg.set(skey, sa);
      }
      sa.stockQty += num(sr.stockQty);
      if (num(sr.itemPrice) > 0) sa.itemPrice = num(sr.itemPrice);
      if (!sa.department && sr.department) sa.department = sr.department;
    }

    var allKeys = new Set();
    salesAgg.forEach(function (_, k) { allKeys.add(k); });
    stockAgg.forEach(function (_, k) { allKeys.add(k); });

    var branchSet = new Set();
    var rows = [];

    allKeys.forEach(function (key) {
      var parts = splitKey(key);
      var branch = parts[0], itemCode = parts[1], size = parts[2];
      branchSet.add(branch);
      var s = salesAgg.get(key);
      var st = stockAgg.get(key);
      var soldQty = s ? s.soldQty : 0;
      var salesValue = s ? s.salesValue : 0;
      var stockQty = st ? st.stockQty : 0;
      var itemPrice = st ? st.itemPrice : 0;
      var department = (s && s.department) || (st && st.department) || '';

      var avgDailySales = soldQty / periodDays;
      var coverageDays;
      if (avgDailySales > 0) {
        coverageDays = stockQty / avgDailySales;
      } else {
        coverageDays = stockQty > 0 ? Infinity : 0;
      }
      var turnoverRate;
      if (stockQty > 0) {
        turnoverRate = soldQty / stockQty;
      } else {
        turnoverRate = soldQty > 0 ? Infinity : 0;
      }

      rows.push({
        branch: branch,
        itemCode: itemCode,
        size: size,
        department: department,
        soldQty: soldQty,
        salesValue: salesValue,
        stockQty: stockQty,
        itemPrice: itemPrice,
        avgDailySales: avgDailySales,
        coverageDays: coverageDays,
        turnoverRate: turnoverRate,
        hasSalesRecord: !!s,
        hasStockRecord: !!st,
      });
    });

    return { rows: rows, periodDays: periodDays, branches: Array.from(branchSet).sort() };
  }

  /**
   * Classify a single branch/item/size row given the tunable thresholds.
   * - shortage: real demand, stock will run out before shortageThresholdDays
   * - surplus:  stock sitting well beyond surplusThresholdDays of cover (or no demand at all but has stock)
   * - inactive: no demand and no stock (nothing to do)
   * - healthy:  everything else
   */
  function classifyRow(row, settings) {
    var shortageThresholdDays = settings.shortageThresholdDays;
    var surplusThresholdDays = settings.surplusThresholdDays;

    if (row.avgDailySales > 0 && row.coverageDays < shortageThresholdDays) return 'shortage';
    if (row.stockQty > 0 && (row.avgDailySales === 0 || row.coverageDays > surplusThresholdDays)) return 'surplus';
    if (row.avgDailySales === 0 && row.stockQty === 0) return 'inactive';
    return 'healthy';
  }

  function summarize(analysis, settings) {
    var classified = analysis.rows.map(function (r) {
      var out = {};
      for (var k in r) out[k] = r[k];
      out.status = classifyRow(r, settings);
      return out;
    });

    var itemAgg = new Map();
    classified.forEach(function (r) {
      var key = makeKey([r.itemCode, r.size]);
      var a = itemAgg.get(key);
      if (!a) {
        a = { itemCode: r.itemCode, size: r.size, department: r.department, soldQty: 0, salesValue: 0, stockQty: 0 };
        itemAgg.set(key, a);
      }
      a.soldQty += r.soldQty;
      a.salesValue += r.salesValue;
      a.stockQty += r.stockQty;
    });
    var items = Array.from(itemAgg.values());
    var bestSellers = items.slice().sort(function (a, b) { return b.soldQty - a.soldQty; }).slice(0, 50);
    var worstSellers = items
      .filter(function (i) { return i.stockQty > 0; })
      .sort(function (a, b) { return a.soldQty - b.soldQty; })
      .slice(0, 50);

    var branchMap = new Map();
    classified.forEach(function (r) {
      var b = branchMap.get(r.branch);
      if (!b) {
        b = {
          branch: r.branch, soldQty: 0, salesValue: 0, stockQty: 0, stockValue: 0,
          shortageCount: 0, surplusCount: 0, codeCount: 0,
        };
        branchMap.set(r.branch, b);
      }
      b.soldQty += r.soldQty;
      b.salesValue += r.salesValue;
      b.stockQty += r.stockQty;
      b.stockValue += r.stockQty * r.itemPrice;
      b.codeCount += 1;
      if (r.status === 'shortage') b.shortageCount++;
      if (r.status === 'surplus') b.surplusCount++;
    });
    var branchSummary = Array.from(branchMap.values());

    return { classified: classified, bestSellers: bestSellers, worstSellers: worstSellers, branchSummary: branchSummary };
  }

  return {
    runAnalysis: runAnalysis,
    classifyRow: classifyRow,
    summarize: summarize,
    dayDiffInclusive: dayDiffInclusive,
    makeKey: makeKey,
    splitKey: splitKey,
  };
});

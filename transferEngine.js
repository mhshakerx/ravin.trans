/**
 * Ravin Smart Stock Transfer System — Transfer Decision Engine
 * Pure logic, no DOM dependency. Consumes the classified rows produced by
 * analysisEngine.summarize() and proposes donor -> receiver transfers.
 *
 * Rules enforced (per spec):
 *  - A branch is a RECEIVER candidate only if it has real, fast-enough demand
 *    and its coverage is below the shortage threshold.
 *  - A branch is a DONOR candidate only if it is in surplus (slow-moving /
 *    over the surplus threshold) AND only the quantity above its own
 *    safety-stock floor (avgDailySales * safetyStockDays) may ever be offered —
 *    a donor's own safety stock is never touched.
 *  - A suggested quantity never exceeds what the donor has available, and
 *    never exceeds what the receiver actually needs to reach the target
 *    coverage (no over-transferring).
 *  - At most one suggestion row per (item, size, from-branch, to-branch) —
 *    the greedy pass below cannot produce duplicates for the same group.
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = factory();
  } else {
    root.TransferEngine = factory();
  }
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var DEFAULT_SETTINGS = {
    targetCoverageDays: 30,
    safetyStockDays: 7,
    shortageThresholdDays: 15,
    surplusThresholdDays: 60,
    minTransferQty: 1,
    excludedItemCodes: [],
  };

  function groupByItem(classifiedRows) {
    var map = new Map();
    classifiedRows.forEach(function (r) {
      var key = r.itemCode + '␟' + r.size;
      var g = map.get(key);
      if (!g) {
        g = { itemCode: r.itemCode, size: r.size, department: r.department, branches: [] };
        map.set(key, g);
      }
      g.branches.push(r);
      if (!g.department && r.department) g.department = r.department;
    });
    return Array.from(map.values());
  }

  /** High / Medium / Low priority tier for the receiving branch's urgency. */
  function priorityTier(coverageDays, settings) {
    if (!isFinite(coverageDays)) return 'Low';
    if (coverageDays <= settings.shortageThresholdDays * 0.34) return 'High';
    if (coverageDays <= settings.shortageThresholdDays * 0.7) return 'Medium';
    return 'Low';
  }

  function buildReason(donor, recv, qty, settings) {
    var toCov = isFinite(recv.coverageDays) ? recv.coverageDays.toFixed(1) : '0';
    var fromCov = isFinite(donor.coverageDays) ? donor.coverageDays.toFixed(1) : '90+';
    return (
      recv.branch + ' has about ' + toCov + ' day(s) of stock left for this code/size ' +
      '(selling ~' + recv.avgDailySales.toFixed(2) + ' units/day), while ' + donor.branch +
      ' is carrying about ' + fromCov + ' days of cover (slow-moving / surplus). ' +
      'Moving ' + qty + ' unit(s) brings ' + recv.branch + ' closer to the ' +
      settings.targetCoverageDays + '-day target without touching ' + donor.branch +
      "'s own " + settings.safetyStockDays + '-day safety stock.'
    );
  }

  /**
   * @param {Array} classifiedRows - output of AnalysisEngine.summarize(...).classified
   * @param {Object} settingsIn - see DEFAULT_SETTINGS
   * @returns {Array} suggestion rows
   */
  function computeTransfers(classifiedRows, settingsIn) {
    var settings = Object.assign({}, DEFAULT_SETTINGS, settingsIn || {});
    var excluded = settings.excludedItemCodes instanceof Set
      ? settings.excludedItemCodes
      : new Set(settings.excludedItemCodes || []);

    var groups = groupByItem(classifiedRows);
    var suggestions = [];

    groups.forEach(function (g) {
      if (excluded.has(g.itemCode)) return;

      var receivers = [];
      var donors = [];

      g.branches.forEach(function (b) {
        if (b.status === 'shortage') {
          var neededQty = Math.max(0, Math.ceil(b.avgDailySales * settings.targetCoverageDays - b.stockQty));
          if (neededQty >= settings.minTransferQty) {
            receivers.push({
              branch: b.branch,
              remaining: neededQty,
              avgDailySales: b.avgDailySales,
              stockQty: b.stockQty,
              coverageDays: b.coverageDays,
              itemPrice: b.itemPrice,
              priority: (settings.targetCoverageDays - Math.min(b.coverageDays, settings.targetCoverageDays)) *
                (b.avgDailySales + 0.0001),
            });
          }
        } else if (b.status === 'surplus') {
          var floor = b.avgDailySales * settings.safetyStockDays;
          var available = Math.max(0, Math.floor(b.stockQty - floor));
          if (available >= settings.minTransferQty) {
            donors.push({
              branch: b.branch,
              remaining: available,
              avgDailySales: b.avgDailySales,
              stockQty: b.stockQty,
              coverageDays: b.coverageDays,
              itemPrice: b.itemPrice,
            });
          }
        }
      });

      if (receivers.length === 0 || donors.length === 0) return;

      receivers.sort(function (a, b) { return b.priority - a.priority; });
      // Most-surplus donors offered first (Infinity-coverage / zero-sales donors sort to the top).
      donors.sort(function (a, b) {
        var ca = isFinite(a.coverageDays) ? a.coverageDays : Number.MAX_VALUE;
        var cb = isFinite(b.coverageDays) ? b.coverageDays : Number.MAX_VALUE;
        return cb - ca;
      });

      receivers.forEach(function (recv) {
        if (recv.remaining < settings.minTransferQty) return;
        donors.forEach(function (donor) {
          if (recv.remaining < settings.minTransferQty) return;
          if (donor.remaining < settings.minTransferQty) return;
          if (donor.branch === recv.branch) return; // never transfer to itself

          var qty = Math.min(recv.remaining, donor.remaining);
          if (qty < settings.minTransferQty) return;

          var price = recv.itemPrice || donor.itemPrice || 0;

          suggestions.push({
            id: g.itemCode + '|' + g.size + '|' + donor.branch + '|' + recv.branch,
            fromBranch: donor.branch,
            toBranch: recv.branch,
            itemCode: g.itemCode,
            department: g.department,
            size: g.size,
            currentStockFrom: donor.stockQty,
            salesFrom: Math.round(donor.avgDailySales * 1000) / 1000,
            currentStockTo: recv.stockQty,
            salesTo: Math.round(recv.avgDailySales * 1000) / 1000,
            suggestedQty: qty,
            originalQty: qty,
            itemPrice: price,
            transferValue: Math.round(qty * price * 100) / 100,
            priority: priorityTier(recv.coverageDays, settings),
            reason: buildReason(donor, recv, qty, settings),
            status: 'Pending',
            excluded: false,
          });

          recv.remaining -= qty;
          donor.remaining -= qty;
        });
      });
    });

    return suggestions;
  }

  return {
    computeTransfers: computeTransfers,
    groupByItem: groupByItem,
    priorityTier: priorityTier,
    DEFAULT_SETTINGS: DEFAULT_SETTINGS,
  };
});

/**
 * Ravin Smart Stock Transfer System — Data Model
 * Column auto-mapping, normalization, and validation for the Sales file
 * and the Stock file. Pure logic (no DOM), reusable from Node or browser.
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = factory();
  } else {
    root.DataModel = factory();
  }
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var SALES_FIELDS = ['branch', 'itemCode', 'department', 'size', 'soldQty', 'salesValue', 'salesDate'];
  var STOCK_FIELDS = ['branch', 'itemCode', 'department', 'size', 'stockQty', 'itemPrice'];

  var FIELD_LABELS = {
    branch: 'Branch Name', itemCode: 'Item Code', department: 'Department', size: 'Size',
    soldQty: 'Sold Quantity', salesValue: 'Sales Value', salesDate: 'Sales Date',
    stockQty: 'Stock Quantity', itemPrice: 'Item Price',
  };

  var REQUIRED_SALES = ['branch', 'itemCode', 'soldQty', 'salesDate'];
  var REQUIRED_STOCK = ['branch', 'itemCode', 'stockQty'];

  // Alias lists used for auto-detection; normalized (lowercased, no punctuation) at match time.
  var ALIASES = {
    branch: ['branch', 'branch name', 'branchname', 'store', 'store name', 'shop', 'location', 'outlet',
      'الفرع', 'اسم الفرع', 'المحل', 'الفروع'],
    itemCode: ['item code', 'itemcode', 'code', 'sku', 'item no', 'itemno', 'barcode', 'style', 'style code',
      'الكود', 'كود الصنف', 'كود الصنف', 'كود'],
    department: ['department', 'dept', 'category', 'section', 'القسم', 'الادارة'],
    size: ['size', 'المقاس', 'المقاسات'],
    soldQty: ['sold quantity', 'soldquantity', 'sold qty', 'quantity sold', 'qty sold', 'sales qty', 'salesqty',
      'الكمية المباعة', 'كمية البيع'],
    salesValue: ['sales value', 'salesvalue', 'value', 'sales amount', 'amount', 'net sales', 'net value',
      'قيمة المبيعات', 'قيمة البيع'],
    salesDate: ['sales date', 'salesdate', 'date', 'invoice date', 'transaction date',
      'تاريخ البيع', 'التاريخ'],
    stockQty: ['stock quantity', 'stockquantity', 'stock qty', 'current stock', 'quantity', 'qty', 'available qty',
      'المخزون', 'كمية المخزون', 'الكمية المتاحة'],
    itemPrice: ['item price', 'itemprice', 'price', 'unit price', 'unitprice', 'retail price',
      'سعر القطعة', 'السعر', 'سعر الوحدة'],
  };

  function normHeader(h) {
    return String(h == null ? '' : h)
      .toLowerCase()
      .replace(/[_\-\.]/g, ' ')
      .replace(/[^\p{L}\p{N} ]/gu, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  /**
   * Guess a header->field mapping for the given sheet headers.
   * @param {Array<string>} headers raw column headers from the sheet
   * @param {Array<string>} fields the target fields to resolve (SALES_FIELDS or STOCK_FIELDS)
   * @returns {{mapping: Object<field,header|null>, unmatchedHeaders: string[]}}
   */
  function autoDetectMapping(headers, fields) {
    var normalizedHeaders = headers.map(normHeader);
    var mapping = {};
    var used = new Set();

    fields.forEach(function (field) {
      var aliasSet = ALIASES[field] || [field];
      var bestIdx = -1;
      // 1) exact normalized match
      for (var i = 0; i < normalizedHeaders.length; i++) {
        if (used.has(i)) continue;
        if (aliasSet.indexOf(normalizedHeaders[i]) !== -1) { bestIdx = i; break; }
      }
      // 2) contains-match fallback
      if (bestIdx === -1) {
        for (var j = 0; j < normalizedHeaders.length; j++) {
          if (used.has(j)) continue;
          var h = normalizedHeaders[j];
          if (aliasSet.some(function (a) { return h.indexOf(a) !== -1 || a.indexOf(h) !== -1; })) {
            bestIdx = j; break;
          }
        }
      }
      if (bestIdx !== -1) {
        mapping[field] = headers[bestIdx];
        used.add(bestIdx);
      } else {
        mapping[field] = null;
      }
    });

    var unmatchedHeaders = headers.filter(function (_, idx) { return !used.has(idx); });
    return { mapping: mapping, unmatchedHeaders: unmatchedHeaders };
  }

  // ---- value coercion helpers ----

  function toTrimmedString(v) {
    if (v === null || v === undefined) return '';
    return String(v).trim();
  }

  function toNumber(v) {
    if (v === null || v === undefined || v === '') return { ok: true, value: 0 };
    if (typeof v === 'number') return isFinite(v) ? { ok: true, value: v } : { ok: false, value: 0 };
    var cleaned = String(v).replace(/,/g, '').trim();
    if (cleaned === '') return { ok: true, value: 0 };
    var n = Number(cleaned);
    return isFinite(n) ? { ok: true, value: n } : { ok: false, value: 0 };
  }

  var EXCEL_EPOCH = Date.UTC(1899, 11, 30);

  function toDate(v) {
    if (v === null || v === undefined || v === '') return { ok: false, value: null };
    if (v instanceof Date && !isNaN(v)) return { ok: true, value: v };
    if (typeof v === 'number' && isFinite(v)) {
      // Excel serial date number
      var ms = EXCEL_EPOCH + Math.round(v) * 86400000;
      var dt = new Date(ms);
      return { ok: !isNaN(dt), value: isNaN(dt) ? null : dt };
    }
    var s = String(v).trim();
    if (!s) return { ok: false, value: null };
    // Try DD/MM/YYYY or DD-MM-YYYY first (common in regional exports), then fall back to native parse.
    var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (m) {
      var a = parseInt(m[1], 10), b = parseInt(m[2], 10), y = parseInt(m[3], 10);
      if (y < 100) y += 2000;
      // Heuristic: if first segment > 12 it must be the day.
      var day, month;
      if (a > 12) { day = a; month = b; } else if (b > 12) { day = b; month = a; } else { day = a; month = b; } // assume DD/MM/YYYY by default
      var dt2 = new Date(y, month - 1, day);
      if (!isNaN(dt2)) return { ok: true, value: dt2 };
    }
    var native = new Date(s);
    return { ok: !isNaN(native), value: isNaN(native) ? null : native };
  }

  /**
   * Apply a header mapping to raw sheet rows (array of {header: value}) and
   * produce normalized rows + a list of issues (missing/invalid data, per row).
   */
  function normalizeRows(rawRows, mapping, kind) {
    var requiredFields = kind === 'sales' ? REQUIRED_SALES : REQUIRED_STOCK;
    var rows = [];
    var issues = [];

    rawRows.forEach(function (raw, idx) {
      var rowNum = idx + 2; // +1 for header row, +1 for 1-based display
      var rec = { __row: rowNum, __sourceFile: raw.__sourceFile || '' };
      var rowOk = true;
      var rowIssues = [];

      function field(name) {
        var header = mapping[name];
        return header ? raw[header] : undefined;
      }

      rec.branch = toTrimmedString(field('branch'));
      rec.itemCode = toTrimmedString(field('itemCode'));
      rec.department = toTrimmedString(field('department'));
      rec.size = toTrimmedString(field('size'));

      if (kind === 'sales') {
        var qty = toNumber(field('soldQty'));
        var val = toNumber(field('salesValue'));
        var dt = toDate(field('salesDate'));
        rec.soldQty = qty.value;
        rec.salesValue = val.value;
        rec.salesDate = dt.value;
        if (!qty.ok) { rowIssues.push('Sold Quantity is not a valid number'); }
        if (!val.ok) { rowIssues.push('Sales Value is not a valid number'); }
        if (!dt.ok) { rowIssues.push('Sales Date could not be parsed'); }
      } else {
        var sqty = toNumber(field('stockQty'));
        var price = toNumber(field('itemPrice'));
        rec.stockQty = sqty.value;
        rec.itemPrice = price.value;
        if (!sqty.ok) rowIssues.push('Stock Quantity is not a valid number');
        if (!price.ok) rowIssues.push('Item Price is not a valid number');
      }

      requiredFields.forEach(function (f) {
        var v = rec[f];
        var missing = (f === 'salesDate') ? !v : (v === '' || v === null || v === undefined);
        if (missing) {
          rowIssues.push('Missing required field: ' + FIELD_LABELS[f]);
        }
      });

      if ((kind === 'sales' && rec.soldQty < 0) || (kind === 'stock' && rec.stockQty < 0)) {
        rowIssues.push('Negative quantity');
      }

      if (rowIssues.length > 0) {
        rowOk = false;
        issues.push({ row: rowNum, sourceFile: rec.__sourceFile, messages: rowIssues });
      }

      rec.__valid = rowOk;
      rows.push(rec);
    });

    return { rows: rows, issues: issues };
  }

  /** Find duplicate dimension keys (same branch+code+size [+date for sales]). */
  function findDuplicates(rows, kind) {
    var counts = new Map();
    rows.forEach(function (r) {
      if (!r.__valid) return;
      var keyParts = [r.branch, r.itemCode, r.size];
      if (kind === 'sales') keyParts.push(r.salesDate ? r.salesDate.toISOString().slice(0, 10) : '');
      var key = keyParts.join('|');
      counts.set(key, (counts.get(key) || 0) + 1);
    });
    var dups = [];
    counts.forEach(function (count, key) {
      if (count > 1) dups.push({ key: key, count: count });
    });
    return dups;
  }

  /** Cross-check item codes that appear in one file but not the other. */
  function matchCodes(salesRows, stockRows) {
    var salesCodes = new Set(salesRows.filter(function (r) { return r.__valid; }).map(function (r) { return r.itemCode; }));
    var stockCodes = new Set(stockRows.filter(function (r) { return r.__valid; }).map(function (r) { return r.itemCode; }));
    var onlyInSales = Array.from(salesCodes).filter(function (c) { return !stockCodes.has(c); });
    var onlyInStock = Array.from(stockCodes).filter(function (c) { return !salesCodes.has(c); });
    return { onlyInSales: onlyInSales, onlyInStock: onlyInStock };
  }

  function getDateRange(salesRows) {
    var min = null, max = null;
    salesRows.forEach(function (r) {
      if (!r.salesDate) return;
      if (!min || r.salesDate < min) min = r.salesDate;
      if (!max || r.salesDate > max) max = r.salesDate;
    });
    return { min: min, max: max };
  }

  return {
    SALES_FIELDS: SALES_FIELDS,
    STOCK_FIELDS: STOCK_FIELDS,
    FIELD_LABELS: FIELD_LABELS,
    REQUIRED_SALES: REQUIRED_SALES,
    REQUIRED_STOCK: REQUIRED_STOCK,
    autoDetectMapping: autoDetectMapping,
    normalizeRows: normalizeRows,
    findDuplicates: findDuplicates,
    matchCodes: matchCodes,
    getDateRange: getDateRange,
    normHeader: normHeader,
    toNumber: toNumber,
    toDate: toDate,
  };
});

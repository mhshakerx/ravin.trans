/**
 * Ravin Smart Stock Transfer System — Excel I/O
 * Reading uploaded workbooks uses SheetJS (window.XLSX, handles .xlsx/.xls/.csv).
 * Writing (export + templates) uses ExcelJS (window.ExcelJS) for proper
 * styling, autofilters, freeze panes and totals — both are free/open source,
 * no paid tier required.
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = factory();
  } else {
    root.ExcelIO = factory();
  }
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var BRAND = {
    headerFill: 'FF1B2A4A',   // deep navy
    headerFont: 'FFFFFFFF',
    accentFill: 'FFD9A443',   // warm amber
    shortageFill: 'FFFBE3E0',
    surplusFill: 'FFE4F3E8',
    totalsFill: 'FFEFEFF2',
  };

  // ---------------------------------------------------------------------
  // READING (SheetJS)
  // ---------------------------------------------------------------------

  /**
   * Read a File/Blob (xlsx/xls/csv) into { sheetNames, sheets: {name:{headers, rows}} }.
   * `rows` is an array of plain objects keyed by the raw header text, plus a
   * `__sourceFile` tag carrying the original filename for traceability.
   */
  function readFile(file) {
    return new Promise(function (resolve, reject) {
      if (typeof XLSX === 'undefined') {
        reject(new Error('The Excel reader library did not load. Check your internet connection and reload.'));
        return;
      }
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Could not read file: ' + file.name)); };
      reader.onload = function (e) {
        try {
          var data = new Uint8Array(e.target.result);
          var wb = XLSX.read(data, { type: 'array', cellDates: true });
          var sheets = {};
          wb.SheetNames.forEach(function (name) {
            var ws = wb.Sheets[name];
            var json = XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
            var headerRow = XLSX.utils.sheet_to_json(ws, { header: 1, range: 0 })[0] || [];
            json.forEach(function (r) { r.__sourceFile = file.name; });
            sheets[name] = { headers: headerRow.map(String), rows: json };
          });
          resolve({ sheetNames: wb.SheetNames, sheets: sheets });
        } catch (err) {
          reject(new Error('Failed to parse "' + file.name + '": ' + err.message));
        }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  /** Read several files and merge all their rows/headers per logical file-kind. */
  function readFiles(files) {
    return Promise.all(Array.prototype.map.call(files, readFile));
  }

  // ---------------------------------------------------------------------
  // WRITING (ExcelJS)
  // ---------------------------------------------------------------------

  function requireExcelJS() {
    if (typeof ExcelJS === 'undefined') {
      throw new Error('The Excel export library did not load. Check your internet connection and reload.');
    }
  }

  function styleHeaderRow(row) {
    row.eachCell(function (cell) {
      cell.font = { bold: true, color: { argb: BRAND.headerFont } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BRAND.headerFill } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = { bottom: { style: 'thin', color: { argb: 'FFBBBBBB' } } };
    });
    row.height = 22;
  }

  function autoWidth(ws, minWidth) {
    ws.columns.forEach(function (col) {
      var max = minWidth || 10;
      col.eachCell({ includeEmpty: true }, function (cell) {
        var len = cell.value == null ? 0 : String(cell.value).length;
        if (len > max) max = len;
      });
      col.width = Math.min(max + 2, 42);
    });
  }

  function money(n) { return Math.round((Number(n) || 0) * 100) / 100; }

  /**
   * Build the 4-sheet master Transfer Plan workbook.
   * @param {Array} transfers - only the rows the user wants to send (status === 'Accepted')
   * @param {Object} meta - {generatedAt, periodLabel, companyName}
   * @returns {Promise<ArrayBuffer>}
   */
  function buildTransferPlanWorkbook(transfers, meta) {
    requireExcelJS();
    meta = meta || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = meta.companyName || 'Ravin Smart Stock Transfer System';
    wb.created = new Date();

    // ---- Sheet 1: Transfer Summary ----
    var s1 = wb.addWorksheet('Transfer Summary');
    s1.mergeCells('A1:B1');
    s1.getCell('A1').value = (meta.companyName || 'Ravin') + ' — Transfer Plan Summary';
    s1.getCell('A1').font = { bold: true, size: 14, color: { argb: BRAND.headerFill } };
    s1.getCell('A2').value = 'Generated: ' + (meta.generatedAt || new Date().toLocaleString());
    s1.getCell('A3').value = 'Period analyzed: ' + (meta.periodLabel || '');
    s1.addRow([]);

    var totalQty = transfers.reduce(function (s, t) { return s + t.suggestedQty; }, 0);
    var totalValue = transfers.reduce(function (s, t) { return s + t.transferValue; }, 0);
    var fromBranches = new Set(transfers.map(function (t) { return t.fromBranch; }));
    var toBranches = new Set(transfers.map(function (t) { return t.toBranch; }));
    var codes = new Set(transfers.map(function (t) { return t.itemCode; }));

    var summaryHeaderRow = s1.addRow(['Metric', 'Value']);
    styleHeaderRow(summaryHeaderRow);
    [
      ['Approved transfer lines', transfers.length],
      ['Total pieces to transfer', totalQty],
      ['Total transfer value', money(totalValue)],
      ['Donor branches involved', fromBranches.size],
      ['Receiving branches involved', toBranches.size],
      ['Item codes involved', codes.size],
    ].forEach(function (r) { s1.addRow(r); });
    s1.getColumn(1).width = 32;
    s1.getColumn(2).width = 22;
    s1.getColumn(2).numFmt = '#,##0.00';

    // ---- Sheet 2: Detailed Transfers ----
    var s2 = wb.addWorksheet('Detailed Transfers', { views: [{ state: 'frozen', ySplit: 1 }] });
    s2.columns = [
      { header: 'From Branch', key: 'fromBranch', width: 16 },
      { header: 'To Branch', key: 'toBranch', width: 16 },
      { header: 'Item Code', key: 'itemCode', width: 14 },
      { header: 'Department', key: 'department', width: 16 },
      { header: 'Size', key: 'size', width: 10 },
      { header: 'Transfer Quantity', key: 'suggestedQty', width: 16 },
      { header: 'Item Price', key: 'itemPrice', width: 12 },
      { header: 'Total Value', key: 'transferValue', width: 14 },
      { header: 'Priority', key: 'priority', width: 10 },
      { header: 'Reason', key: 'reason', width: 60 },
    ];
    styleHeaderRow(s2.getRow(1));
    transfers.forEach(function (t) {
      s2.addRow({
        fromBranch: t.fromBranch, toBranch: t.toBranch, itemCode: t.itemCode,
        department: t.department, size: t.size || '-', suggestedQty: t.suggestedQty,
        itemPrice: money(t.itemPrice), transferValue: money(t.transferValue),
        priority: t.priority, reason: t.reason,
      });
    });
    var lastRow = transfers.length + 1;
    if (transfers.length > 0) {
      var totalsRow2 = s2.addRow({ fromBranch: 'TOTAL', suggestedQty: totalQty, transferValue: money(totalValue) });
      totalsRow2.font = { bold: true };
      totalsRow2.eachCell(function (c) { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BRAND.totalsFill } }; });
      s2.autoFilter = { from: 'A1', to: 'J' + lastRow };
    }
    s2.getColumn('itemPrice').numFmt = '#,##0.00';
    s2.getColumn('transferValue').numFmt = '#,##0.00';
    s2.views = [{ state: 'frozen', ySplit: 1 }];

    // ---- Sheet 3: Branch Wise Transfers ----
    var s3 = wb.addWorksheet('Branch Wise Transfers', { views: [{ state: 'frozen', ySplit: 1 }] });
    s3.columns = [
      { header: 'Branch', key: 'branch', width: 16 },
      { header: 'Role', key: 'role', width: 12 },
      { header: 'Counterparty Branch', key: 'counterparty', width: 18 },
      { header: 'Item Code', key: 'itemCode', width: 14 },
      { header: 'Department', key: 'department', width: 16 },
      { header: 'Size', key: 'size', width: 10 },
      { header: 'Quantity', key: 'qty', width: 12 },
      { header: 'Value', key: 'value', width: 14 },
    ];
    styleHeaderRow(s3.getRow(1));
    var branchWiseRows = [];
    transfers.forEach(function (t) {
      branchWiseRows.push({ branch: t.fromBranch, role: 'Send', counterparty: t.toBranch, itemCode: t.itemCode, department: t.department, size: t.size || '-', qty: t.suggestedQty, value: money(t.transferValue) });
      branchWiseRows.push({ branch: t.toBranch, role: 'Receive', counterparty: t.fromBranch, itemCode: t.itemCode, department: t.department, size: t.size || '-', qty: t.suggestedQty, value: money(t.transferValue) });
    });
    branchWiseRows.sort(function (a, b) { return a.branch.localeCompare(b.branch) || a.role.localeCompare(b.role); });
    branchWiseRows.forEach(function (r) { s3.addRow(r); });
    if (branchWiseRows.length > 0) s3.autoFilter = { from: 'A1', to: 'H' + (branchWiseRows.length + 1) };
    s3.getColumn('value').numFmt = '#,##0.00';

    // ---- Sheet 4: Branch Transfer Files (compact per-branch action list) ----
    var s4 = wb.addWorksheet('Branch Transfer Files');
    var branches = Array.from(new Set(transfers.flatMap(function (t) { return [t.fromBranch, t.toBranch]; }))).sort();
    var rowCursor = 1;
    branches.forEach(function (branch) {
      s4.getCell('A' + rowCursor).value = branch;
      s4.getCell('A' + rowCursor).font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
      s4.mergeCells('A' + rowCursor + ':D' + rowCursor);
      s4.getRow(rowCursor).eachCell({ includeEmpty: true }, function (c) {
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BRAND.headerFill } };
      });
      rowCursor++;

      var toSend = transfers.filter(function (t) { return t.fromBranch === branch; });
      var toReceive = transfers.filter(function (t) { return t.toBranch === branch; });

      s4.getCell('A' + rowCursor).value = 'Codes to SEND';
      s4.getCell('A' + rowCursor).font = { bold: true };
      rowCursor++;
      var headA = s4.getRow(rowCursor);
      headA.values = ['Item Code', 'Department', 'Size', 'Qty', 'To Branch'];
      styleHeaderRow(headA);
      rowCursor++;
      toSend.forEach(function (t) {
        s4.getRow(rowCursor).values = [t.itemCode, t.department, t.size || '-', t.suggestedQty, t.toBranch];
        rowCursor++;
      });
      rowCursor++;

      s4.getCell('A' + rowCursor).value = 'Codes to RECEIVE';
      s4.getCell('A' + rowCursor).font = { bold: true };
      rowCursor++;
      var headB = s4.getRow(rowCursor);
      headB.values = ['Item Code', 'Department', 'Size', 'Qty', 'From Branch'];
      styleHeaderRow(headB);
      rowCursor++;
      toReceive.forEach(function (t) {
        s4.getRow(rowCursor).values = [t.itemCode, t.department, t.size || '-', t.suggestedQty, t.fromBranch];
        rowCursor++;
      });
      rowCursor += 2;
    });
    s4.columns = [{ width: 16 }, { width: 16 }, { width: 10 }, { width: 10 }, { width: 16 }];

    return wb.xlsx.writeBuffer();
  }

  /** Build a single-branch focused workbook (what to send / what to receive). */
  function buildBranchWorkbook(branchName, transfers, meta) {
    requireExcelJS();
    meta = meta || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = meta.companyName || 'Ravin Smart Stock Transfer System';
    wb.created = new Date();

    var toSend = transfers.filter(function (t) { return t.fromBranch === branchName; });
    var toReceive = transfers.filter(function (t) { return t.toBranch === branchName; });

    function buildSheet(name, rows, counterpartLabel, counterpartKey) {
      var ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] });
      ws.columns = [
        { header: 'Item Code', key: 'itemCode', width: 14 },
        { header: 'Department', key: 'department', width: 16 },
        { header: 'Size', key: 'size', width: 10 },
        { header: 'Quantity', key: 'qty', width: 12 },
        { header: counterpartLabel, key: 'counterpart', width: 16 },
        { header: 'Item Price', key: 'itemPrice', width: 12 },
        { header: 'Total Value', key: 'value', width: 14 },
      ];
      styleHeaderRow(ws.getRow(1));
      rows.forEach(function (t) {
        ws.addRow({ itemCode: t.itemCode, department: t.department, size: t.size || '-', qty: t.suggestedQty, counterpart: t[counterpartKey], itemPrice: money(t.itemPrice), value: money(t.transferValue) });
      });
      if (rows.length > 0) {
        var totalRow = ws.addRow({ itemCode: 'TOTAL', qty: rows.reduce(function (s, r) { return s + r.suggestedQty; }, 0), value: money(rows.reduce(function (s, r) { return s + r.transferValue; }, 0)) });
        totalRow.font = { bold: true };
        ws.autoFilter = { from: 'A1', to: 'G' + (rows.length + 1) };
      }
      ws.getColumn('itemPrice').numFmt = '#,##0.00';
      ws.getColumn('value').numFmt = '#,##0.00';
    }

    buildSheet('To Send', toSend, 'To Branch', 'toBranch');
    buildSheet('To Receive', toReceive, 'From Branch', 'fromBranch');

    return wb.xlsx.writeBuffer();
  }

  /** Build the empty upload template (Sales + Stock sheets with headers + one example row). */
  function buildTemplateWorkbook() {
    requireExcelJS();
    var wb = new ExcelJS.Workbook();
    wb.creator = 'Ravin Smart Stock Transfer System';
    wb.created = new Date();

    var s1 = wb.addWorksheet('Sales Template');
    s1.columns = [
      { header: 'Branch Name', key: 'branch', width: 16 },
      { header: 'Item Code', key: 'itemCode', width: 14 },
      { header: 'Department', key: 'department', width: 16 },
      { header: 'Size', key: 'size', width: 10 },
      { header: 'Sold Quantity', key: 'soldQty', width: 14 },
      { header: 'Sales Value', key: 'salesValue', width: 14 },
      { header: 'Sales Date', key: 'salesDate', width: 14 },
    ];
    styleHeaderRow(s1.getRow(1));
    s1.addRow({ branch: 'Branch 1', itemCode: 'ITM-0001', department: 'Men', size: 'M', soldQty: 12, salesValue: 1200, salesDate: new Date() });
    s1.getRow(2).font = { italic: true, color: { argb: 'FF888888' } };
    s1.getColumn('salesDate').numFmt = 'yyyy-mm-dd';

    var s2 = wb.addWorksheet('Stock Template');
    s2.columns = [
      { header: 'Branch Name', key: 'branch', width: 16 },
      { header: 'Item Code', key: 'itemCode', width: 14 },
      { header: 'Department', key: 'department', width: 16 },
      { header: 'Size', key: 'size', width: 10 },
      { header: 'Stock Quantity', key: 'stockQty', width: 14 },
      { header: 'Item Price', key: 'itemPrice', width: 12 },
    ];
    styleHeaderRow(s2.getRow(1));
    s2.addRow({ branch: 'Branch 1', itemCode: 'ITM-0001', department: 'Men', size: 'M', stockQty: 40, itemPrice: 100 });
    s2.getRow(2).font = { italic: true, color: { argb: 'FF888888' } };

    var s3 = wb.addWorksheet('Instructions');
    s3.getColumn(1).width = 100;
    [
      'Ravin Smart Stock Transfer System — Upload Template',
      '',
      '1) Fill in "Sales Template" with each sale line for the period you want to analyze (one row per branch + item code + size + date, or pre-aggregated per day).',
      '2) Fill in "Stock Quantity" with the CURRENT stock on hand for every branch + item code + size.',
      '3) You can upload all branches in one file, or a separate file per branch — the app will merge them.',
      '4) Column names do not need to match exactly: the app will try to auto-detect them, and lets you map them manually if needed.',
      '5) Delete the example (italic) row before uploading real data.',
    ].forEach(function (line, i) { s3.getCell('A' + (i + 1)).value = line; });
    s3.getCell('A1').font = { bold: true, size: 13 };

    return wb.xlsx.writeBuffer();
  }

  return {
    readFile: readFile,
    readFiles: readFiles,
    buildTransferPlanWorkbook: buildTransferPlanWorkbook,
    buildBranchWorkbook: buildBranchWorkbook,
    buildTemplateWorkbook: buildTemplateWorkbook,
    BRAND: BRAND,
  };
});

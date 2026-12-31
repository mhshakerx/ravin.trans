/**
 * Ravin Smart Stock Transfer System — App Controller
 * Wires DataModel / AnalysisEngine / TransferEngine / ExcelIO / Charts to the UI.
 */
(function () {
  'use strict';

  // ---------------------------------------------------------------------
  // STATE
  // ---------------------------------------------------------------------
  var state = {
    files: { sales: [], stock: [] }, // {id, fileName, headers, rawRows, mapping}
    normalized: { sales: [], stock: [] },
    issues: { sales: [], stock: [] },
    duplicates: { sales: [], stock: [] },
    codeMismatch: { onlyInSales: [], onlyInStock: [] },
    period: { start: null, end: null },
    settings: {
      targetCoverageDays: 30,
      safetyStockDays: 7,
      shortageThresholdDays: 15,
      surplusThresholdDays: 60,
      minTransferQty: 1,
      excludedItemCodes: new Set(),
    },
    analysis: null,
    summary: null,
    transfers: [],
    filters: { fromBranch: '', toBranch: '', itemCode: '', department: '', size: '', qtyMin: '', qtyMax: '', priority: '' },
    downloadsApi: undefined, // undefined = not yet resolved, null = unavailable
    fileIdSeq: 1,
  };

  // ---------------------------------------------------------------------
  // UTILITIES
  // ---------------------------------------------------------------------
  function $(id) { return document.getElementById(id); }
  function escapeHtml(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function fmtNum(n) {
    if (!isFinite(n)) return '∞';
    return Math.round(n).toLocaleString('en-US');
  }
  function fmtMoney(n) {
    if (!isFinite(n)) return '∞';
    return Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function fmtCoverage(d) {
    if (d === Infinity) return '90+';
    return (Math.round(d * 10) / 10).toString();
  }
  function toDateInputValue(d) {
    if (!d) return '';
    var y = d.getFullYear(), m = String(d.getMonth() + 1).padStart(2, '0'), day = String(d.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + day;
  }
  function fromDateInputValue(v) {
    if (!v) return null;
    var parts = v.split('-');
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }

  function toast(message, kind) {
    var container = $('toastContainer');
    var el = document.createElement('div');
    el.className = 'toast' + (kind === 'error' ? ' toast-error' : kind === 'success' ? ' toast-success' : '');
    el.textContent = message;
    container.appendChild(el);
    setTimeout(function () {
      el.style.transition = 'opacity .3s';
      el.style.opacity = '0';
      setTimeout(function () { el.remove(); }, 300);
    }, 3200);
  }

  function openModal(id) { $(id).hidden = false; }
  function closeModal(id) { $(id).hidden = true; }

  document.addEventListener('click', function (e) {
    var closeBtn = e.target.closest('[data-close-modal]');
    if (closeBtn) closeModal(closeBtn.getAttribute('data-close-modal'));
    var overlay = e.target.classList && e.target.classList.contains('modal-overlay') ? e.target : null;
    if (overlay) overlay.hidden = true;
  });

  // ---------------------------------------------------------------------
  // TABS
  // ---------------------------------------------------------------------
  function setActiveTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      var active = btn.getAttribute('data-tab') === tabName;
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    ['upload', 'settings', 'dashboard', 'transfers'].forEach(function (name) {
      $('view-' + name).hidden = name !== tabName;
    });
  }
  $('tabNav').addEventListener('click', function (e) {
    var btn = e.target.closest('.tab-btn');
    if (btn) setActiveTab(btn.getAttribute('data-tab'));
  });

  // ---------------------------------------------------------------------
  // LANGUAGE
  // ---------------------------------------------------------------------
  $('btnLangToggle').addEventListener('click', function () {
    var next = I18N.getLanguage() === 'en' ? 'ar' : 'en';
    I18N.setLanguage(next);
    I18N.applyToDom(document);
    $('btnLangToggle').textContent = I18N.t('language');
    renderTransfersTable(); // priority/status text depends on language in table footer summary
    renderFilterOptions();
  });
  I18N.applyToDom(document);

  // ---------------------------------------------------------------------
  // DOWNLOADS CAPABILITY
  // ---------------------------------------------------------------------
  function getDownloads() {
    if (state.downloadsApi !== undefined) return Promise.resolve(state.downloadsApi);
    if (typeof window.claude === 'undefined' || !window.claude.use) {
      state.downloadsApi = null;
      return Promise.resolve(null);
    }
    return window.claude.use('downloads').then(function (api) {
      state.downloadsApi = api || null;
      return state.downloadsApi;
    }).catch(function () { state.downloadsApi = null; return null; });
  }

  function saveGeneratedFile(filename, data) {
    return getDownloads().then(function (downloads) {
      if (!downloads) {
        toast('Downloads are not available in this view. Try opening this app directly in Claude.', 'error');
        return;
      }
      return downloads.save({ filename: filename, data: data }).then(function () {
        toast('Saved ' + filename, 'success');
      }).catch(function (err) {
        if (err && err.code === 'declined') return;
        toast('Could not save file: ' + (err && err.message ? err.message : 'unknown error'), 'error');
      });
    });
  }

  // ---------------------------------------------------------------------
  // FILE UPLOAD (dropzones)
  // ---------------------------------------------------------------------
  function setupDropzone(zoneId, inputId, kind) {
    var zone = $(zoneId), input = $(inputId);
    zone.addEventListener('click', function () { input.click(); });
    zone.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') input.click(); });
    zone.addEventListener('dragover', function (e) { e.preventDefault(); zone.classList.add('dragover'); });
    zone.addEventListener('dragleave', function () { zone.classList.remove('dragover'); });
    zone.addEventListener('drop', function (e) {
      e.preventDefault(); zone.classList.remove('dragover');
      handleFiles(e.dataTransfer.files, kind);
    });
    input.addEventListener('change', function () {
      handleFiles(input.files, kind);
      input.value = '';
    });
  }
  setupDropzone('dropzoneSales', 'fileInputSales', 'sales');
  setupDropzone('dropzoneStock', 'fileInputStock', 'stock');

  function handleFiles(fileList, kind) {
    var files = Array.prototype.slice.call(fileList);
    if (files.length === 0) return;
    toast('Reading ' + files.length + ' file(s)...');
    ExcelIO.readFiles(files).then(function (results) {
      results.forEach(function (res, idx) {
        var fileName = files[idx].name;
        Object.keys(res.sheets).forEach(function (sheetName) {
          var sheet = res.sheets[sheetName];
          if (!sheet.rows.length) return;
          var fields = kind === 'sales' ? DataModel.SALES_FIELDS : DataModel.STOCK_FIELDS;
          var detected = DataModel.autoDetectMapping(sheet.headers, fields);
          var entry = {
            id: state.fileIdSeq++,
            fileName: fileName + (res.sheetNames.length > 1 ? (' — ' + sheetName) : ''),
            headers: sheet.headers,
            rawRows: sheet.rows,
            mapping: detected.mapping,
          };
          state.files[kind].push(entry);
        });
      });
      recomputeNormalized();
      renderFileChips(kind);
      toast('Loaded ' + files.length + ' file(s) for ' + (kind === 'sales' ? 'Sales' : 'Stock') + '.', 'success');
      maybeOpenMappingModal(kind);
    }).catch(function (err) {
      toast(err.message, 'error');
    });
  }

  function renderFileChips(kind) {
    var container = $(kind === 'sales' ? 'salesFileChips' : 'stockFileChips');
    container.innerHTML = '';
    state.files[kind].forEach(function (f) {
      var chip = document.createElement('div');
      chip.className = 'file-chip';
      var requiredFields = kind === 'sales' ? DataModel.REQUIRED_SALES : DataModel.REQUIRED_STOCK;
      var unmapped = requiredFields.filter(function (field) { return !f.mapping[field]; });
      chip.innerHTML = '<span>' + escapeHtml(f.fileName) + ' (' + f.rawRows.length + ' rows)' +
        (unmapped.length ? ' ⚠️' : '') + '</span>';
      var removeBtn = document.createElement('button');
      removeBtn.textContent = '✕';
      removeBtn.title = 'Remove file';
      removeBtn.addEventListener('click', function () {
        state.files[kind] = state.files[kind].filter(function (x) { return x.id !== f.id; });
        recomputeNormalized();
        renderFileChips(kind);
      });
      chip.appendChild(removeBtn);
      container.appendChild(chip);
    });
    $(kind === 'sales' ? 'btnMapSales' : 'btnMapStock').disabled = state.files[kind].length === 0;
    $(kind === 'sales' ? 'btnPreviewSales' : 'btnPreviewStock').disabled = state.files[kind].length === 0;
  }

  function maybeOpenMappingModal(kind) {
    var requiredFields = kind === 'sales' ? DataModel.REQUIRED_SALES : DataModel.REQUIRED_STOCK;
    var anyUnmapped = state.files[kind].some(function (f) {
      return requiredFields.some(function (field) { return !f.mapping[field]; });
    });
    if (anyUnmapped) openMappingModal(kind);
  }

  // ---------------------------------------------------------------------
  // COLUMN MAPPING MODAL
  // ---------------------------------------------------------------------
  function openMappingModal(kind) {
    var fields = kind === 'sales' ? DataModel.SALES_FIELDS : DataModel.STOCK_FIELDS;
    var required = kind === 'sales' ? DataModel.REQUIRED_SALES : DataModel.REQUIRED_STOCK;
    $('modalMappingTitle').textContent = 'Map Columns — ' + (kind === 'sales' ? 'Sales File(s)' : 'Stock File(s)');
    var body = $('modalMappingBody');
    body.innerHTML = '';

    if (state.files[kind].length === 0) {
      body.innerHTML = '<div class="muted">No files uploaded yet.</div>';
    }

    state.files[kind].forEach(function (f) {
      var section = document.createElement('div');
      section.style.marginBottom = '18px';
      var title = document.createElement('div');
      title.className = 'card-desc';
      title.style.marginBottom = '8px';
      title.innerHTML = '<strong>' + escapeHtml(f.fileName) + '</strong>';
      section.appendChild(title);

      fields.forEach(function (field) {
        var row = document.createElement('div');
        row.className = 'map-row';
        var isReq = required.indexOf(field) !== -1;
        var nameDiv = document.createElement('div');
        nameDiv.className = 'map-field-name';
        nameDiv.innerHTML = DataModel.FIELD_LABELS[field] + (isReq ? ' <span class="req">*</span>' : '');
        var select = document.createElement('select');
        select.dataset.fileId = f.id;
        select.dataset.field = field;
        var noneOpt = document.createElement('option');
        noneOpt.value = ''; noneOpt.textContent = '— none —';
        select.appendChild(noneOpt);
        f.headers.forEach(function (h) {
          var opt = document.createElement('option');
          opt.value = h; opt.textContent = h;
          if (f.mapping[field] === h) opt.selected = true;
          select.appendChild(opt);
        });
        row.appendChild(nameDiv);
        row.appendChild(select);
        section.appendChild(row);
      });
      body.appendChild(section);
    });

    $('btnApplyMapping').onclick = function () {
      body.querySelectorAll('select[data-file-id]').forEach(function (sel) {
        var fileId = Number(sel.dataset.fileId), field = sel.dataset.field;
        var f = state.files[kind].find(function (x) { return x.id === fileId; });
        if (f) f.mapping[field] = sel.value || null;
      });
      recomputeNormalized();
      renderFileChips(kind);
      closeModal('modalMapping');
      toast('Column mapping updated.', 'success');
    };

    openModal('modalMapping');
  }
  $('btnMapSales').addEventListener('click', function () { openMappingModal('sales'); });
  $('btnMapStock').addEventListener('click', function () { openMappingModal('stock'); });

  // ---------------------------------------------------------------------
  // PREVIEW MODAL
  // ---------------------------------------------------------------------
  function openPreviewModal(kind) {
    $('modalPreviewTitle').textContent = 'Preview — ' + (kind === 'sales' ? 'Sales Data' : 'Stock Data');
    var rows = state.normalized[kind].slice(0, 25);
    var fields = kind === 'sales'
      ? ['branch', 'itemCode', 'department', 'size', 'soldQty', 'salesValue', 'salesDate']
      : ['branch', 'itemCode', 'department', 'size', 'stockQty', 'itemPrice'];
    var html = '<div class="preview-table-wrap"><table class="data-table"><thead><tr>' +
      fields.map(function (f) { return '<th>' + DataModel.FIELD_LABELS[f] + '</th>'; }).join('') +
      '<th>Valid?</th></tr></thead><tbody>' +
      rows.map(function (r) {
        return '<tr' + (!r.__valid ? ' class="row-rejected"' : '') + '>' + fields.map(function (f) {
          var v = r[f];
          if (f === 'salesDate') v = v ? toDateInputValue(v) : '';
          if (typeof v === 'number') v = Math.round(v * 100) / 100;
          return '<td>' + escapeHtml(v) + '</td>';
        }).join('') + '<td>' + (r.__valid ? '✅' : '❌') + '</td></tr>';
      }).join('') +
      '</tbody></table></div>' +
      '<div class="field-hint" style="margin-top:8px;">Showing first ' + rows.length + ' of ' + state.normalized[kind].length + ' rows (merged across all uploaded files, after column mapping).</div>';
    $('modalPreviewBody').innerHTML = html;
    openModal('modalPreview');
  }
  $('btnPreviewSales').addEventListener('click', function () { openPreviewModal('sales'); });
  $('btnPreviewStock').addEventListener('click', function () { openPreviewModal('stock'); });

  // ---------------------------------------------------------------------
  // NORMALIZE + VALIDATE (runs whenever files/mapping change)
  // ---------------------------------------------------------------------
  function recomputeNormalized() {
    ['sales', 'stock'].forEach(function (kind) {
      var allRows = [], allIssues = [];
      state.files[kind].forEach(function (f) {
        var result = DataModel.normalizeRows(f.rawRows, f.mapping, kind);
        result.rows.forEach(function (r) { r.__sourceFile = f.fileName; });
        allRows = allRows.concat(result.rows);
        result.issues.forEach(function (i) { i.sourceFile = f.fileName; });
        allIssues = allIssues.concat(result.issues);
      });
      state.normalized[kind] = allRows;
      state.issues[kind] = allIssues;
      state.duplicates[kind] = DataModel.findDuplicates(allRows, kind);
    });
    state.codeMismatch = DataModel.matchCodes(state.normalized.sales, state.normalized.stock);

    if (state.normalized.sales.length && !state.period.start) {
      var range = DataModel.getDateRange(state.normalized.sales.filter(function (r) { return r.__valid; }));
      if (range.min) { state.period.start = range.min; $('periodStart').value = toDateInputValue(range.min); }
      if (range.max) { state.period.end = range.max; $('periodEnd').value = toDateInputValue(range.max); }
    }

    renderValidationSummary();
    updateRunAnalysisEnabled();
  }

  function renderValidationSummary() {
    var validSales = state.normalized.sales.filter(function (r) { return r.__valid; }).length;
    var validStock = state.normalized.stock.filter(function (r) { return r.__valid; }).length;
    var totalIssues = state.issues.sales.length + state.issues.stock.length;
    var totalDups = state.duplicates.sales.length + state.duplicates.stock.length;
    var mismatches = state.codeMismatch.onlyInSales.length + state.codeMismatch.onlyInStock.length;

    if (!state.normalized.sales.length && !state.normalized.stock.length) {
      $('validationSummary').textContent = 'Upload both files to see data checks here.';
      return;
    }
    var parts = [
      validSales + ' valid sales row(s)', validStock + ' valid stock row(s)',
      totalIssues + ' row issue(s)', totalDups + ' duplicate key(s)', mismatches + ' code mismatch(es)',
    ];
    $('validationSummary').textContent = parts.join(' · ');
  }

  function renderValidationModal() {
    var html = '';
    function section(title, items, renderItem, warn) {
      if (!items.length) return '<div class="section-title">' + title + '</div><div class="muted" style="margin-bottom:14px;">None found.</div>';
      return '<div class="section-title">' + title + ' (' + items.length + ')</div>' +
        '<ul class="issue-list" style="margin-bottom:14px;">' + items.map(function (it) {
          return '<li class="issue-item' + (warn ? ' warn' : '') + '">' + renderItem(it) + '</li>';
        }).join('') + '</ul>';
    }
    html += section('Sales file row issues', state.issues.sales, function (i) {
      return 'Row ' + i.row + ' (' + escapeHtml(i.sourceFile) + '): ' + escapeHtml(i.messages.join('; '));
    });
    html += section('Stock file row issues', state.issues.stock, function (i) {
      return 'Row ' + i.row + ' (' + escapeHtml(i.sourceFile) + '): ' + escapeHtml(i.messages.join('; '));
    });
    html += section('Duplicate rows — Sales (same branch + code + size + date)', state.duplicates.sales, function (d) {
      return escapeHtml(d.key) + ' — appears ' + d.count + ' times (quantities will be summed)';
    }, true);
    html += section('Duplicate rows — Stock (same branch + code + size)', state.duplicates.stock, function (d) {
      return escapeHtml(d.key) + ' — appears ' + d.count + ' times (quantities will be summed)';
    }, true);
    html += section('Item codes sold but missing from Stock file', state.codeMismatch.onlyInSales, function (c) { return escapeHtml(c); }, true);
    html += section('Item codes in Stock file but never sold', state.codeMismatch.onlyInStock, function (c) { return escapeHtml(c); }, true);
    $('modalValidationBody').innerHTML = html;
  }
  $('btnViewValidation').addEventListener('click', function () { renderValidationModal(); openModal('modalValidation'); });

  function updateRunAnalysisEnabled() {
    var hasValidSales = state.normalized.sales.some(function (r) { return r.__valid; });
    var hasValidStock = state.normalized.stock.some(function (r) { return r.__valid; });
    $('btnRunAnalysis').disabled = !(hasValidSales && hasValidStock && state.period.start && state.period.end);
  }

  $('periodStart').addEventListener('change', function (e) { state.period.start = fromDateInputValue(e.target.value); updateRunAnalysisEnabled(); });
  $('periodEnd').addEventListener('change', function (e) { state.period.end = fromDateInputValue(e.target.value); updateRunAnalysisEnabled(); });

  // ---------------------------------------------------------------------
  // SETTINGS TAB
  // ---------------------------------------------------------------------
  function readSettingsFromForm() {
    state.settings.targetCoverageDays = Math.max(1, Number($('setTargetCoverage').value) || 30);
    state.settings.safetyStockDays = Math.max(0, Number($('setSafetyStock').value) || 0);
    state.settings.shortageThresholdDays = Math.max(0.1, Number($('setShortageThreshold').value) || 15);
    state.settings.surplusThresholdDays = Math.max(0.1, Number($('setSurplusThreshold').value) || 60);
    state.settings.minTransferQty = Math.max(1, Number($('setMinQty').value) || 1);
    validateSettingsConsistency();
  }
  function validateSettingsConsistency() {
    var s = state.settings;
    var warn = $('settingsWarning');
    if (s.shortageThresholdDays >= s.targetCoverageDays || s.targetCoverageDays >= s.surplusThresholdDays) {
      warn.hidden = false;
      warn.textContent = 'For sensible results, keep: Shortage threshold < Target coverage < Surplus threshold.';
    } else {
      warn.hidden = true;
    }
  }
  ['setTargetCoverage', 'setSafetyStock', 'setShortageThreshold', 'setSurplusThreshold', 'setMinQty'].forEach(function (id) {
    $(id).addEventListener('change', readSettingsFromForm);
  });

  function renderExcludedCodes() {
    var box = $('excludedCodesList');
    var codes = Array.from(state.settings.excludedItemCodes);
    if (!codes.length) { box.textContent = 'No codes excluded. Exclude a code from the Suggested Transfers table.'; return; }
    box.innerHTML = codes.map(function (c) {
      return '<span class="pill pill-neutral" style="margin:3px 6px 3px 0; cursor:pointer;" data-reinclude="' + escapeHtml(c) + '">' + escapeHtml(c) + ' ✕</span>';
    }).join('');
    box.querySelectorAll('[data-reinclude]').forEach(function (el) {
      el.addEventListener('click', function () {
        state.settings.excludedItemCodes.delete(el.getAttribute('data-reinclude'));
        renderExcludedCodes();
        toast('Code re-included. Click Recalculate to bring its transfers back.');
      });
    });
  }

  function runFullPipeline() {
    readSettingsFromForm();
    var validSales = state.normalized.sales.filter(function (r) { return r.__valid; });
    var validStock = state.normalized.stock.filter(function (r) { return r.__valid; });
    state.analysis = AnalysisEngine.runAnalysis(validSales, validStock, state.period);
    state.summary = AnalysisEngine.summarize(state.analysis, state.settings);
    state.transfers = TransferEngine.computeTransfers(state.summary.classified, state.settings);
    renderDashboard();
    renderFilterOptions();
    renderTransfersTable();
    renderBranchFileList();
    renderExcludedCodes();
    var badge = $('tabBadgeTransfers');
    badge.hidden = state.transfers.length === 0;
    badge.textContent = state.transfers.length;
  }

  $('btnRunAnalysis').addEventListener('click', function () {
    try {
      runFullPipeline();
      setActiveTab('dashboard');
      toast('Analysis complete.', 'success');
    } catch (err) {
      console.error(err);
      toast('Could not run analysis: ' + err.message, 'error');
    }
  });

  $('btnRecalculate').addEventListener('click', function () {
    if (state.transfers.some(function (t) { return t.status !== 'Pending'; })) {
      openModal('modalConfirmRecalc');
    } else {
      runFullPipeline();
      toast('Recalculated.', 'success');
    }
  });
  $('btnConfirmRecalc').addEventListener('click', function () {
    closeModal('modalConfirmRecalc');
    runFullPipeline();
    toast('Recalculated.', 'success');
  });

  $('btnDownloadTemplate').addEventListener('click', function () {
    ExcelIO.buildTemplateWorkbook().then(function (buf) {
      saveGeneratedFile('Ravin_Upload_Template.xlsx', buf);
    }).catch(function (err) { toast(err.message, 'error'); });
  });

  // ---------------------------------------------------------------------
  // DASHBOARD
  // ---------------------------------------------------------------------
  function renderDashboard() {
    $('dashboardEmptyState').hidden = !!state.analysis;
    $('dashboardContent').hidden = !state.analysis;
    if (!state.analysis) return;

    var classified = state.summary.classified;
    var branches = state.analysis.branches;
    var codesAnalyzed = new Set(classified.map(function (r) { return r.itemCode + '|' + r.size; })).size;
    var totalQty = state.transfers.reduce(function (s, t) { return s + t.suggestedQty; }, 0);
    var totalValue = state.transfers.reduce(function (s, t) { return s + t.transferValue; }, 0);
    var receivingBranches = new Set(state.transfers.map(function (t) { return t.toBranch; })).size;
    var donorBranches = new Set(state.transfers.map(function (t) { return t.fromBranch; })).size;
    var codesNeedingAction = new Set(state.transfers.map(function (t) { return t.itemCode; })).size;

    var kpis = [
      { label: I18N.t('kpiBranches'), value: fmtNum(branches.length) },
      { label: I18N.t('kpiCodes'), value: fmtNum(codesAnalyzed) },
      { label: I18N.t('kpiQty'), value: fmtNum(totalQty), cls: 'accent' },
      { label: I18N.t('kpiValue'), value: fmtMoney(totalValue), cls: 'accent' },
      { label: I18N.t('kpiReceiving'), value: fmtNum(receivingBranches), cls: 'critical' },
      { label: I18N.t('kpiDonating'), value: fmtNum(donorBranches), cls: 'good' },
      { label: I18N.t('kpiNeedIntervention'), value: fmtNum(codesNeedingAction) },
    ];
    $('kpiGrid').innerHTML = kpis.map(function (k) {
      return '<div class="kpi-tile"><div class="kpi-label">' + escapeHtml(k.label) + '</div>' +
        '<div class="kpi-value tabular' + (k.cls ? ' ' + k.cls : '') + '">' + k.value + '</div></div>';
    }).join('');

    // Branch-level rollups for charts
    var byBranch = new Map();
    state.summary.branchSummary.forEach(function (b) { byBranch.set(b.branch, b); });
    var outByBranch = {}, inByBranch = {};
    state.transfers.forEach(function (t) {
      outByBranch[t.fromBranch] = (outByBranch[t.fromBranch] || 0) + t.suggestedQty;
      inByBranch[t.toBranch] = (inByBranch[t.toBranch] || 0) + t.suggestedQty;
    });
    var movementBranches = branches.filter(function (b) { return outByBranch[b] || inByBranch[b]; });
    if (movementBranches.length) {
      Charts.renderStockMovement($('chartStockMovement'), movementBranches,
        movementBranches.map(function (b) { return outByBranch[b] || 0; }),
        movementBranches.map(function (b) { return inByBranch[b] || 0; }));
    } else {
      Charts.destroy('chartStockMovement');
    }

    Charts.renderSalesVsStock($('chartSalesVsStock'), branches,
      branches.map(function (b) { return byBranch.get(b) ? Math.round(byBranch.get(b).soldQty) : 0; }),
      branches.map(function (b) { return byBranch.get(b) ? Math.round(byBranch.get(b).stockQty) : 0; }));

    var needByBranch = {};
    state.transfers.forEach(function (t) { needByBranch[t.toBranch] = (needByBranch[t.toBranch] || 0) + t.suggestedQty; });
    var topNeed = Object.keys(needByBranch).sort(function (a, b) { return needByBranch[b] - needByBranch[a]; }).slice(0, 8);
    if (topNeed.length) Charts.renderTopNeedBranches($('chartTopNeed'), topNeed, topNeed.map(function (b) { return needByBranch[b]; }));
    else Charts.destroy('chartTopNeed');

    var surplusByBranch = {};
    state.transfers.forEach(function (t) { surplusByBranch[t.fromBranch] = (surplusByBranch[t.fromBranch] || 0) + t.suggestedQty; });
    var topSurplus = Object.keys(surplusByBranch).sort(function (a, b) { return surplusByBranch[b] - surplusByBranch[a]; }).slice(0, 8);
    if (topSurplus.length) Charts.renderTopSurplusBranches($('chartTopSurplus'), topSurplus, topSurplus.map(function (b) { return surplusByBranch[b]; }));
    else Charts.destroy('chartTopSurplus');

    var byItem = {};
    state.transfers.forEach(function (t) {
      var key = t.itemCode + (t.size ? ' (' + t.size + ')' : '');
      byItem[key] = (byItem[key] || 0) + t.suggestedQty;
    });
    var topItems = Object.keys(byItem).sort(function (a, b) { return byItem[b] - byItem[a]; }).slice(0, 10);
    if (topItems.length) Charts.renderTopItemsNeedingTransfer($('chartTopItems'), topItems, topItems.map(function (k) { return byItem[k]; }));
    else Charts.destroy('chartTopItems');

    $('bestSellersTable').querySelector('tbody').innerHTML = state.summary.bestSellers.slice(0, 15).map(function (i) {
      return '<tr><td>' + escapeHtml(i.itemCode) + '</td><td>' + escapeHtml(i.size || '-') + '</td><td>' + escapeHtml(i.department) + '</td><td class="tabular">' + fmtNum(i.soldQty) + '</td></tr>';
    }).join('') || '<tr><td colspan="4" class="table-empty">No data</td></tr>';

    $('worstSellersTable').querySelector('tbody').innerHTML = state.summary.worstSellers.slice(0, 15).map(function (i) {
      return '<tr><td>' + escapeHtml(i.itemCode) + '</td><td>' + escapeHtml(i.size || '-') + '</td><td>' + escapeHtml(i.department) + '</td><td class="tabular">' + fmtNum(i.soldQty) + '</td><td class="tabular">' + fmtNum(i.stockQty) + '</td></tr>';
    }).join('') || '<tr><td colspan="5" class="table-empty">No data</td></tr>';
  }

  // ---------------------------------------------------------------------
  // TRANSFERS TABLE
  // ---------------------------------------------------------------------
  function renderFilterOptions() {
    if (!state.analysis) return;
    var branches = state.analysis.branches;
    var departments = Array.from(new Set(state.summary.classified.map(function (r) { return r.department; }).filter(Boolean))).sort();
    var sizes = Array.from(new Set(state.summary.classified.map(function (r) { return r.size; }).filter(Boolean))).sort();

    function fillSelect(id, values, keepValue) {
      var sel = $(id);
      var current = sel.value;
      sel.innerHTML = '<option value="">All</option>' + values.map(function (v) { return '<option value="' + escapeHtml(v) + '">' + escapeHtml(v) + '</option>'; }).join('');
      if (keepValue && values.indexOf(current) !== -1) sel.value = current;
    }
    fillSelect('filterFromBranch', branches, true);
    fillSelect('filterToBranch', branches, true);
    fillSelect('filterDepartment', departments, true);
    fillSelect('filterSize', sizes, true);
  }

  ['filterFromBranch', 'filterToBranch', 'filterDepartment', 'filterSize', 'filterPriority'].forEach(function (id) {
    $(id).addEventListener('change', function () { readFilters(); renderTransfersTable(); });
  });
  ['filterItemCode', 'filterQtyMin', 'filterQtyMax'].forEach(function (id) {
    $(id).addEventListener('input', function () { readFilters(); renderTransfersTable(); });
  });
  $('btnClearFilters').addEventListener('click', function () {
    ['filterFromBranch', 'filterToBranch', 'filterDepartment', 'filterSize', 'filterPriority'].forEach(function (id) { $(id).value = ''; });
    ['filterItemCode', 'filterQtyMin', 'filterQtyMax'].forEach(function (id) { $(id).value = ''; });
    readFilters();
    renderTransfersTable();
  });
  function readFilters() {
    state.filters = {
      fromBranch: $('filterFromBranch').value, toBranch: $('filterToBranch').value,
      itemCode: $('filterItemCode').value.trim().toLowerCase(), department: $('filterDepartment').value,
      size: $('filterSize').value, qtyMin: $('filterQtyMin').value, qtyMax: $('filterQtyMax').value,
      priority: $('filterPriority').value,
    };
  }

  function filteredTransfers() {
    var f = state.filters;
    return state.transfers.filter(function (t) {
      if (f.fromBranch && t.fromBranch !== f.fromBranch) return false;
      if (f.toBranch && t.toBranch !== f.toBranch) return false;
      if (f.itemCode && t.itemCode.toLowerCase().indexOf(f.itemCode) === -1) return false;
      if (f.department && t.department !== f.department) return false;
      if (f.size && t.size !== f.size) return false;
      if (f.priority && t.priority !== f.priority) return false;
      if (f.qtyMin !== '' && t.suggestedQty < Number(f.qtyMin)) return false;
      if (f.qtyMax !== '' && t.suggestedQty > Number(f.qtyMax)) return false;
      return true;
    });
  }

  function getAnalysisRow(branch, itemCode, size) {
    return state.summary.classified.find(function (r) { return r.branch === branch && r.itemCode === itemCode && r.size === size; });
  }

  function branchOptionsFor(itemCode, size, excludeBranch) {
    return state.analysis.branches.filter(function (b) { return b !== excludeBranch; });
  }

  function renderTransfersTable() {
    $('transfersEmptyState').hidden = !!state.analysis;
    $('transfersContent').hidden = !state.analysis;
    if (!state.analysis) return;

    var excludedCodes = Array.from(state.settings.excludedItemCodes);
    var banner = $('excludedBanner');
    if (excludedCodes.length) {
      banner.hidden = false;
      banner.innerHTML = '<strong>Excluded codes:</strong> ' + excludedCodes.map(escapeHtml).join(', ') + ' — re-include them from the Settings tab, then Recalculate.';
    } else {
      banner.hidden = true;
    }

    var rows = filteredTransfers();
    var tbody = $('transfersTbody');

    if (!rows.length) {
      tbody.innerHTML = '<tr><td colspan="16" class="table-empty">No transfers match the current filters.</td></tr>';
    } else {
      tbody.innerHTML = rows.map(function (t) {
        var excluded = state.settings.excludedItemCodes.has(t.itemCode);
        var rowClass = excluded ? 'row-excluded' : (t.status === 'Rejected' ? 'row-rejected' : '');
        var branchOptsFrom = branchOptionsFor(t.itemCode, t.size, t.toBranch).map(function (b) {
          return '<option value="' + escapeHtml(b) + '"' + (b === t.fromBranch ? ' selected' : '') + '>' + escapeHtml(b) + '</option>';
        }).join('');
        var branchOptsTo = branchOptionsFor(t.itemCode, t.size, t.fromBranch).map(function (b) {
          return '<option value="' + escapeHtml(b) + '"' + (b === t.toBranch ? ' selected' : '') + '>' + escapeHtml(b) + '</option>';
        }).join('');
        return '<tr class="' + rowClass + '" data-id="' + escapeHtml(t.id) + '">' +
          '<td><select class="branch-select" data-action="change-from">' + branchOptsFrom + '</select></td>' +
          '<td><select class="branch-select" data-action="change-to">' + branchOptsTo + '</select></td>' +
          '<td>' + escapeHtml(t.itemCode) + '</td>' +
          '<td>' + escapeHtml(t.department) + '</td>' +
          '<td>' + escapeHtml(t.size || '-') + '</td>' +
          '<td class="tabular">' + fmtNum(t.currentStockFrom) + '</td>' +
          '<td class="tabular">' + t.salesFrom.toFixed(2) + '</td>' +
          '<td class="tabular">' + fmtNum(t.currentStockTo) + '</td>' +
          '<td class="tabular">' + t.salesTo.toFixed(2) + '</td>' +
          '<td><input type="number" class="cell-qty-input tabular" min="0" value="' + t.suggestedQty + '" data-action="edit-qty"></td>' +
          '<td class="tabular">' + fmtMoney(t.itemPrice) + '</td>' +
          '<td class="tabular">' + fmtMoney(t.transferValue) + '</td>' +
          '<td><span class="pill pill-' + t.priority.toLowerCase() + '">' + escapeHtml(t.priority) + '</span></td>' +
          '<td><span class="pill pill-' + t.status.toLowerCase() + '">' + escapeHtml(I18N.t(t.status.toLowerCase())) + '</span></td>' +
          '<td><button class="reason-btn" data-action="show-reason" title="Why?">ℹ️</button></td>' +
          '<td class="cell-actions">' +
            '<button class="btn btn-sm" data-action="accept" title="' + I18N.t('accept') + '">✓</button>' +
            '<button class="btn btn-sm" data-action="reject" title="' + I18N.t('reject') + '">✕</button>' +
            '<button class="btn btn-sm btn-danger" data-action="exclude" title="' + I18N.t('exclude') + '">⦸</button>' +
          '</td>' +
          '</tr>';
      }).join('');
    }

    var totalQty = rows.reduce(function (s, t) { return s + t.suggestedQty; }, 0);
    var totalValue = rows.reduce(function (s, t) { return s + t.transferValue; }, 0);
    var accepted = state.transfers.filter(function (t) { return t.status === 'Accepted'; }).length;
    $('transfersFooter').textContent = 'Showing ' + rows.length + ' of ' + state.transfers.length + ' suggestions · ' +
      fmtNum(totalQty) + ' pieces · ' + fmtMoney(totalValue) + ' value (filtered view)';
    $('transferCounts').textContent = accepted + ' accepted / ' + state.transfers.length + ' total';
    $('btnExportPlan').disabled = accepted === 0;

    var badge = $('tabBadgeTransfers');
    badge.hidden = state.transfers.length === 0;
    badge.textContent = state.transfers.length;
  }

  function findTransferById(id) { return state.transfers.find(function (t) { return t.id === id; }); }

  $('transfersTbody').addEventListener('click', function (e) {
    var btn = e.target.closest('button[data-action]');
    if (!btn) return;
    var tr = btn.closest('tr');
    var id = tr.getAttribute('data-id');
    var t = findTransferById(id);
    if (!t) return;
    var action = btn.getAttribute('data-action');
    if (action === 'accept') { t.status = t.status === 'Accepted' ? 'Pending' : 'Accepted'; renderTransfersTable(); }
    else if (action === 'reject') { t.status = t.status === 'Rejected' ? 'Pending' : 'Rejected'; renderTransfersTable(); }
    else if (action === 'exclude') {
      state.settings.excludedItemCodes.add(t.itemCode);
      state.transfers = state.transfers.filter(function (x) { return x.itemCode !== t.itemCode; });
      renderExcludedCodes();
      renderTransfersTable();
      renderDashboard();
      toast('Excluded "' + t.itemCode + '" from all transfer suggestions.');
    } else if (action === 'show-reason') {
      $('modalReasonBody').innerHTML = '<p><strong>' + escapeHtml(t.fromBranch) + ' → ' + escapeHtml(t.toBranch) +
        ' · ' + escapeHtml(t.itemCode) + (t.size ? ' (' + escapeHtml(t.size) + ')' : '') + '</strong></p><p>' + escapeHtml(t.reason) + '</p>';
      openModal('modalReason');
    }
  });

  $('transfersTbody').addEventListener('change', function (e) {
    var tr = e.target.closest('tr');
    if (!tr) return;
    var id = tr.getAttribute('data-id');
    var t = findTransferById(id);
    if (!t) return;
    var action = e.target.getAttribute('data-action');
    if (action === 'edit-qty') {
      var qty = Math.max(0, Number(e.target.value) || 0);
      t.suggestedQty = qty;
      t.transferValue = Math.round(qty * t.itemPrice * 100) / 100;
      renderTransfersTable();
      renderDashboard();
    } else if (action === 'change-from' || action === 'change-to') {
      var newBranch = e.target.value;
      if (action === 'change-from') t.fromBranch = newBranch; else t.toBranch = newBranch;
      var fromRow = getAnalysisRow(t.fromBranch, t.itemCode, t.size);
      var toRow = getAnalysisRow(t.toBranch, t.itemCode, t.size);
      t.currentStockFrom = fromRow ? fromRow.stockQty : 0;
      t.salesFrom = fromRow ? fromRow.avgDailySales : 0;
      t.currentStockTo = toRow ? toRow.stockQty : 0;
      t.salesTo = toRow ? toRow.avgDailySales : 0;
      t.itemPrice = (toRow && toRow.itemPrice) || (fromRow && fromRow.itemPrice) || t.itemPrice;
      t.transferValue = Math.round(t.suggestedQty * t.itemPrice * 100) / 100;
      t.reason += ' (Manually re-routed by user.)';
      renderTransfersTable();
      renderDashboard();
    }
  });

  $('btnAcceptAllFiltered').addEventListener('click', function () {
    filteredTransfers().forEach(function (t) { t.status = 'Accepted'; });
    renderTransfersTable();
  });
  $('btnRejectAllFiltered').addEventListener('click', function () {
    filteredTransfers().forEach(function (t) { t.status = 'Rejected'; });
    renderTransfersTable();
  });

  // ---------------------------------------------------------------------
  // EXPORT
  // ---------------------------------------------------------------------
  $('btnExportPlan').addEventListener('click', function () {
    var accepted = state.transfers.filter(function (t) { return t.status === 'Accepted'; });
    if (!accepted.length) { toast('Accept at least one transfer before exporting.', 'error'); return; }
    var periodLabel = toDateInputValue(state.period.start) + ' to ' + toDateInputValue(state.period.end);
    ExcelIO.buildTransferPlanWorkbook(accepted, { companyName: 'Ravin', generatedAt: new Date().toLocaleString(), periodLabel: periodLabel })
      .then(function (buf) { saveGeneratedFile('Ravin_Transfer_Plan.xlsx', buf); })
      .catch(function (err) { toast(err.message, 'error'); });
  });

  function renderBranchFileList() {
    var branches = Array.from(new Set(state.transfers.flatMap(function (t) { return [t.fromBranch, t.toBranch]; }))).sort();
    var list = $('branchFileList');
    if (!branches.length) { list.innerHTML = '<div class="muted">No transfers yet.</div>'; return; }
    list.innerHTML = branches.map(function (b) {
      var sendCount = state.transfers.filter(function (t) { return t.fromBranch === b; }).length;
      var recvCount = state.transfers.filter(function (t) { return t.toBranch === b; }).length;
      return '<div class="branch-file-row"><div><div class="branch-file-name">' + escapeHtml(b) + '</div>' +
        '<div class="branch-file-meta">' + sendCount + ' to send · ' + recvCount + ' to receive</div></div>' +
        '<button class="btn btn-sm btn-primary" data-branch="' + escapeHtml(b) + '" data-action="export-branch">' + I18N.t('exportBranch') + '</button></div>';
    }).join('');
    list.querySelectorAll('[data-action="export-branch"]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var branch = btn.getAttribute('data-branch');
        var accepted = state.transfers.filter(function (t) { return t.status === 'Accepted' && (t.fromBranch === branch || t.toBranch === branch); });
        if (!accepted.length) { toast('No accepted transfers for ' + branch + ' yet. Accept some rows in the Transfers table first.', 'error'); return; }
        ExcelIO.buildBranchWorkbook(branch, accepted, { companyName: 'Ravin' })
          .then(function (buf) { saveGeneratedFile('Ravin_Transfer_' + branch.replace(/[^\w\-]+/g, '_') + '.xlsx', buf); })
          .catch(function (err) { toast(err.message, 'error'); });
      });
    });
  }

  // ---------------------------------------------------------------------
  // INIT
  // ---------------------------------------------------------------------
  renderExcludedCodes();
  readSettingsFromForm();
})();

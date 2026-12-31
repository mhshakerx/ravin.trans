/**
 * Ravin Smart Stock Transfer System — lightweight i18n (English default,
 * optional Arabic/RTL). Only UI chrome is translated; uploaded business data
 * (branch names, item codes, departments) is shown exactly as given.
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else root.I18N = factory();
})(typeof window !== 'undefined' ? window : globalThis, function () {
  'use strict';

  var STRINGS = {
    en: {
      appName: 'Ravin Smart Stock Transfer System',
      tabUpload: 'Upload Data',
      tabSettings: 'Settings',
      tabDashboard: 'Dashboard',
      tabTransfers: 'Suggested Transfers',
      uploadSalesTitle: 'Sales File(s)',
      uploadStockTitle: 'Current Stock File(s)',
      uploadHint: 'Drop .xlsx / .xls / .csv files here, or click to browse. You can upload all branches in one file or separate files per branch.',
      downloadTemplate: 'Download Empty Template',
      mapColumns: 'Map Columns',
      previewData: 'Preview Data',
      periodLabel: 'Sales period to analyze',
      from: 'From',
      to: 'To',
      runAnalysis: 'Run Analysis',
      recalculate: 'Recalculate',
      validationTitle: 'Data Checks',
      noIssues: 'No issues found.',
      kpiBranches: 'Branches',
      kpiCodes: 'Item Codes Analyzed',
      kpiQty: 'Pieces Suggested',
      kpiValue: 'Total Transfer Value',
      kpiReceiving: 'Receiving Branches',
      kpiDonating: 'Donor Branches',
      kpiNeedIntervention: 'Codes Needing Action',
      topSurplus: 'Top Branches by Surplus',
      topNeed: 'Top Branches by Need',
      exportPlan: 'Export Transfer Plan to Excel',
      exportBranch: 'Download',
      accept: 'Accept',
      reject: 'Reject',
      pending: 'Pending',
      accepted: 'Accepted',
      rejected: 'Rejected',
      exclude: 'Exclude code',
      included: 'Include code',
      reason: 'Why?',
      filters: 'Filters',
      fromBranch: 'From Branch',
      toBranch: 'To Branch',
      itemCode: 'Item Code',
      department: 'Department',
      size: 'Size',
      qty: 'Qty',
      priority: 'Priority',
      status: 'Status',
      language: 'العربية',
    },
    ar: {
      appName: 'نظام رافين الذكي لتحويل المخزون بين الفروع',
      tabUpload: 'رفع البيانات',
      tabSettings: 'الإعدادات',
      tabDashboard: 'لوحة التحكم',
      tabTransfers: 'التحويلات المقترحة',
      uploadSalesTitle: 'ملف (ملفات) المبيعات',
      uploadStockTitle: 'ملف (ملفات) المخزون الحالي',
      uploadHint: 'اسحب ملفات xlsx / xls / csv هنا أو اضغط للاختيار. يمكن رفع كل الفروع في ملف واحد أو ملف لكل فرع.',
      downloadTemplate: 'تنزيل نموذج فارغ',
      mapColumns: 'مطابقة الأعمدة',
      previewData: 'معاينة البيانات',
      periodLabel: 'فترة المبيعات المراد تحليلها',
      from: 'من',
      to: 'إلى',
      runAnalysis: 'بدء التحليل',
      recalculate: 'إعادة الحساب',
      validationTitle: 'فحص البيانات',
      noIssues: 'لا توجد مشاكل.',
      kpiBranches: 'عدد الفروع',
      kpiCodes: 'عدد الأكواد المحللة',
      kpiQty: 'القطع المقترح تحويلها',
      kpiValue: 'إجمالي قيمة التحويلات',
      kpiReceiving: 'الفروع المستقبلة',
      kpiDonating: 'الفروع المانحة',
      kpiNeedIntervention: 'أكواد تحتاج تدخل',
      topSurplus: 'أعلى الفروع فائضاً',
      topNeed: 'أعلى الفروع احتياجاً',
      exportPlan: 'تصدير خطة التحويل إلى Excel',
      exportBranch: 'تنزيل',
      accept: 'قبول',
      reject: 'رفض',
      pending: 'قيد المراجعة',
      accepted: 'مقبول',
      rejected: 'مرفوض',
      exclude: 'استبعاد الكود',
      included: 'إدراج الكود',
      reason: 'السبب؟',
      filters: 'الفلاتر',
      fromBranch: 'الفرع المانح',
      toBranch: 'الفرع المستلم',
      itemCode: 'الكود',
      department: 'القسم',
      size: 'المقاس',
      qty: 'الكمية',
      priority: 'الأولوية',
      status: 'الحالة',
      language: 'English',
    },
  };

  var current = 'en';

  function t(key) {
    return (STRINGS[current] && STRINGS[current][key]) || STRINGS.en[key] || key;
  }

  function setLanguage(lang) {
    current = STRINGS[lang] ? lang : 'en';
    return current;
  }

  function getLanguage() { return current; }

  function applyToDom(root) {
    root = root || document;
    root.querySelectorAll('[data-i18n]').forEach(function (el) {
      el.textContent = t(el.getAttribute('data-i18n'));
    });
    root.querySelectorAll('[data-i18n-placeholder]').forEach(function (el) {
      el.setAttribute('placeholder', t(el.getAttribute('data-i18n-placeholder')));
    });
    document.documentElement.setAttribute('dir', current === 'ar' ? 'rtl' : 'ltr');
    document.documentElement.setAttribute('lang', current);
  }

  return { t: t, setLanguage: setLanguage, getLanguage: getLanguage, applyToDom: applyToDom, STRINGS: STRINGS };
});

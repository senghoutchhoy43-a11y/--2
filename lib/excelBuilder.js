/**
 * Isomorphic ExcelJS Workbook Builder (Node.js + Browser)
 * Preserves the exact 23-column Khmer Concrete Sample Testing Report layout
 * and auto-merges vertical cells whenever a test entry has multiple specimens.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ExcelReportBuilder = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  const FONT_FAMILY = 'Khmer OS Siemreap';
  const THIN_BORDER = {
    top: { style: 'thin', color: { argb: 'FF1F2937' } },
    left: { style: 'thin', color: { argb: 'FF1F2937' } },
    bottom: { style: 'thin', color: { argb: 'FF1F2937' } },
    right: { style: 'thin', color: { argb: 'FF1F2937' } }
  };
  const MED_BORDER = {
    top: { style: 'medium', color: { argb: 'FF111827' } },
    left: { style: 'medium', color: { argb: 'FF111827' } },
    bottom: { style: 'medium', color: { argb: 'FF111827' } },
    right: { style: 'medium', color: { argb: 'FF111827' } }
  };

  function toNum(val) {
    if (val === null || val === undefined || val === '') return null;
    const n = Number(val);
    return Number.isFinite(n) ? n : null;
  }

  function formatDisplayDate(isoOrRaw) {
    if (!isoOrRaw) return '';
    return String(isoOrRaw);
  }

  function applyCellStyle(cell, opts = {}) {
    cell.font = {
      name: FONT_FAMILY,
      size: opts.size || 10,
      bold: Boolean(opts.bold),
      color: { argb: opts.color || 'FF111827' }
    };
    cell.alignment = {
      horizontal: opts.horizontal || 'center',
      vertical: opts.vertical || 'middle',
      wrapText: opts.wrapText !== undefined ? opts.wrapText : true,
      textRotation: opts.textRotation || 0
    };
    if (opts.border) {
      cell.border = opts.border;
    }
    if (opts.fill) {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: opts.fill }
      };
    }
    if (opts.numFmt) {
      cell.numFmt = opts.numFmt;
    }
  }

  function addDailyReportSheet(workbook, sheetName, meta, entries) {
    const ws = workbook.addWorksheet(sheetName || 'Daily Report', {
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0
      },
      views: [{ showGridLines: true }]
    });

    const colWidths = [
      5,   // 1: ល.រ
      11,  // 2: ថ្ងៃចាក់
      15,  // 3: ឈ្មោះអតិថិជន
      10,  // 4: លេខកូដឡាបូ
      14,  // 5: ឈ្មោះទីផ្សារ
      16,  // 6: ទីតាំងចាក់
      17,  // 7: ប្រភេទសំណង់
      13,  // 8: ប្រភេទការងារ
      7,   // 9: ស្លាំ
      9,   // 10: ថ្នាក់កម្លាំង
      7,   // 11: អាយុកាល
      9.5, // 12: Loading KN
      8.5, // 13: Loading Mpa
      10,  // 14: មធ្យមភាគ
      7,   // 15: %
      10,  // 16: ប្រភេទស៊ីម៉ងត៍
      8.5, // 17: ស៊ីម៉ង់ត៍ kg
      7.5, // 18: ថ្ម kg
      7.5, // 19: ខ្សាច់ kg
      7.5, // 20: ទឹក L
      7,   // 21: បរិមាណ
      8.5, // 22: ឈ្មោះទឹកថ្នាំ
      9.5  // 23: Other
    ];
    colWidths.forEach((w, idx) => {
      ws.getColumn(idx + 1).width = w;
    });

    // Row 1: Title Box
    ws.mergeCells(1, 1, 1, 23);
    ws.getRow(1).height = 30;
    const titleCell = ws.getCell(1, 1);
    titleCell.value = `របាយការណ៍នៃការធ្វើតេស្តសំណាកបេតុងថ្ងៃទី :${meta.reportDate || ''}`;
    for (let c = 1; c <= 23; c++) {
      applyCellStyle(ws.getCell(1, c), {
        size: 13,
        bold: true,
        border: {
          top: MED_BORDER.top,
          bottom: MED_BORDER.bottom,
          left: c === 1 ? MED_BORDER.left : undefined,
          right: c === 23 ? MED_BORDER.right : undefined
        }
      });
    }

    // Row 2: Branch & Reference Code
    ws.mergeCells(2, 1, 2, 6);
    ws.getCell(2, 1).value = `សាខា: ${meta.branch || 'បាត់ដំបង'}`;
    applyCellStyle(ws.getCell(2, 1), { size: 10, bold: true, horizontal: 'left' });

    ws.mergeCells(2, 16, 2, 23);
    ws.getCell(2, 16).value = `លេខកូដឯកសារយោង៖ ${meta.refCode || 'CMP-RPT-WH2-2026-11'}`;
    applyCellStyle(ws.getCell(2, 16), { size: 10, bold: true, horizontal: 'right' });
    ws.getRow(2).height = 20;

    // Row 3: Branch Code
    ws.mergeCells(3, 1, 3, 6);
    ws.getCell(3, 1).value = `លេខកូដ: ${meta.branchCode || 'WH2'}`;
    applyCellStyle(ws.getCell(3, 1), { size: 10, bold: true, horizontal: 'left' });
    ws.getRow(3).height = 20;

    // Row 4-5: Two-row Table Header
    ws.getRow(4).height = 22;
    ws.getRow(5).height = 54;

    const singleHeaders = [
      { col: 1, text: 'ល.រ' },
      { col: 2, text: 'ថ្ងៃចាក់' },
      { col: 3, text: 'ឈ្មោះអតិថិជន' },
      { col: 4, text: 'លេខកូដ\nឡាបូ\nLab/026/00' },
      { col: 5, text: 'ឈ្មោះទីផ្សារ' },
      { col: 6, text: 'ទីតាំងចាក់' },
      { col: 7, text: 'ប្រភេទសំណង់' },
      { col: 8, text: 'ប្រភេទការងារ' },
      { col: 9, text: 'ស្លាំ (Cm)' },
      { col: 10, text: 'ថ្នាក់កម្លាំង/កម្លាំង Mpa' },
      { col: 11, text: 'អាយុកាល' },
      { col: 14, text: 'មធ្យមភាគ (Mpa)' },
      { col: 15, text: '%' },
      { col: 16, text: 'ប្រភេទស៊ីម៉ងត៍' },
      { col: 23, text: 'Other' }
    ];

    singleHeaders.forEach(h => {
      ws.mergeCells(4, h.col, 5, h.col);
      ws.getCell(4, h.col).value = h.text;
    });

    // Loading group (12-13)
    ws.mergeCells(4, 12, 4, 13);
    ws.getCell(4, 12).value = 'Loading';
    ws.getCell(5, 12).value = 'KN';
    ws.getCell(5, 13).value = 'Mpa';

    // Mix ratio group (17-22)
    ws.mergeCells(4, 17, 4, 22);
    ws.getCell(4, 17).value = 'សមាមាត្រលាយក្នុង1m3';
    const mixSubHeaders = [
      { col: 17, text: 'ស៊ីម៉ង់ត៍\n(kg)' },
      { col: 18, text: 'ថ្ម\n(Kg)' },
      { col: 19, text: 'ខ្សាច់\n(Kg)' },
      { col: 20, text: 'ទឹក\n(Litre)' },
      { col: 21, text: 'បរិមាណ' },
      { col: 22, text: 'ឈ្មោះ\nទឹក\nថ្នាំ' }
    ];
    mixSubHeaders.forEach(h => {
      ws.getCell(5, h.col).value = h.text;
    });

    for (let r = 4; r <= 5; r++) {
      for (let c = 1; c <= 23; c++) {
        applyCellStyle(ws.getCell(r, c), {
          size: 9.5,
          bold: true,
          border: THIN_BORDER,
          fill: 'FFF8FAFC'
        });
      }
    }

    // Row 6: Section Banner "I. អតិថិជន"
    ws.mergeCells(6, 1, 6, 23);
    ws.getRow(6).height = 20;
    ws.getCell(6, 1).value = 'I. អតិថិជន';
    for (let c = 1; c <= 23; c++) {
      applyCellStyle(ws.getCell(6, c), {
        size: 10,
        bold: true,
        border: THIN_BORDER,
        fill: 'FFF1F5F9'
      });
    }

    // Data Rows (auto-merge vertical cells for multi-specimen entries)
    let currentRow = 7;
    (entries || []).forEach((entry, entryIdx) => {
      const specs = Array.isArray(entry.specimens) && entry.specimens.length > 0
        ? entry.specimens
        : [{ loadKn: '', mpa: '' }];
      const span = specs.length;
      const startRow = currentRow;
      const endRow = currentRow + span - 1;

      const avgMpaNum = toNum(entry.avgMpa);
      const pctNum = toNum(entry.percent);
      const colValues = {
        1: entry.no !== undefined && entry.no !== '' ? entry.no : entryIdx + 1,
        2: formatDisplayDate(entry.castingDate),
        3: entry.customer || '',
        4: entry.labCode || '',
        5: entry.salesperson || '',
        6: entry.location || '',
        7: entry.projectType || '',
        8: entry.workType || '',
        9: toNum(entry.slump) !== null ? toNum(entry.slump) : (entry.slump || ''),
        10: entry.strengthGrade || '',
        11: toNum(entry.age) !== null ? toNum(entry.age) : (entry.age || ''),
        14: avgMpaNum !== null ? avgMpaNum : (entry.avgMpa || ''),
        15: pctNum !== null ? pctNum : (entry.percent || ''),
        16: entry.cementType || '',
        17: toNum(entry.mixCement) !== null ? toNum(entry.mixCement) : (entry.mixCement || ''),
        18: toNum(entry.mixStone) !== null ? toNum(entry.mixStone) : (entry.mixStone || ''),
        19: toNum(entry.mixSand) !== null ? toNum(entry.mixSand) : (entry.mixSand || ''),
        20: toNum(entry.mixWater) !== null ? toNum(entry.mixWater) : (entry.mixWater || ''),
        21: toNum(entry.mixAdmixtureQty) !== null ? toNum(entry.mixAdmixtureQty) : (entry.mixAdmixtureQty || ''),
        22: entry.mixAdmixtureName || '',
        23: entry.other || ''
      };

      Object.keys(colValues).forEach(colStr => {
        const col = Number(colStr);
        ws.getCell(startRow, col).value = colValues[col];
      });

      for (let i = 0; i < span; i++) {
        const r = startRow + i;
        ws.getRow(r).height = span === 1 ? 26 : 20;
        const spec = specs[i] || {};
        const kn = toNum(spec.loadKn);
        const mpa = toNum(spec.mpa);
        ws.getCell(r, 12).value = kn !== null ? kn : (spec.loadKn || '');
        ws.getCell(r, 13).value = mpa !== null ? mpa : (spec.mpa || '');

        for (let c = 1; c <= 23; c++) {
          let numFmt;
          if ((c === 12 || c === 13 || c === 14) && typeof ws.getCell(r, c).value === 'number') {
            numFmt = '0.00';
          }
          applyCellStyle(ws.getCell(r, c), {
            size: 9.5,
            border: THIN_BORDER,
            numFmt
          });
        }
      }

      // Auto-merge all non-specimen columns across the N specimen sub-rows
      if (span > 1) {
        for (let c = 1; c <= 11; c++) {
          ws.mergeCells(startRow, c, endRow, c);
        }
        for (let c = 14; c <= 23; c++) {
          ws.mergeCells(startRow, c, endRow, c);
        }
      }

      currentRow += span;
    });

    return ws;
  }

  function computeManagementStats(entries) {
    const list = entries || [];
    let totalSpecimens = 0;
    let sumPercent = 0;
    let countPercent = 0;
    let pass100 = 0;
    let pass85 = 0;
    let below85 = 0;

    const byGrade = {};
    const bySalesperson = {};
    const byCement = {};
    const byDate = {};

    list.forEach(e => {
      const specs = Array.isArray(e.specimens) ? e.specimens : [];
      totalSpecimens += Math.max(1, specs.length);
      const pct = toNum(e.percent);
      const avg = toNum(e.avgMpa);

      if (pct !== null) {
        sumPercent += pct;
        countPercent++;
        if (pct >= 100) pass100++;
        else if (pct >= 85) pass85++;
        else below85++;
      }

      const grade = (e.strengthGrade || 'N/A').trim();
      if (!byGrade[grade]) byGrade[grade] = { grade, tests: 0, specimens: 0, sumMpa: 0, sumPct: 0, pctCount: 0, cementKg: 0 };
      byGrade[grade].tests++;
      byGrade[grade].specimens += Math.max(1, specs.length);
      if (avg !== null) byGrade[grade].sumMpa += avg;
      if (pct !== null) { byGrade[grade].sumPct += pct; byGrade[grade].pctCount++; }
      const cem = toNum(e.mixCement);
      if (cem !== null) byGrade[grade].cementKg += cem;

      const sp = (e.salesperson || 'មិនបញ្ជាក់').trim();
      if (!bySalesperson[sp]) bySalesperson[sp] = { name: sp, tests: 0, specimens: 0, sumPct: 0, pctCount: 0 };
      bySalesperson[sp].tests++;
      bySalesperson[sp].specimens += Math.max(1, specs.length);
      if (pct !== null) { bySalesperson[sp].sumPct += pct; bySalesperson[sp].pctCount++; }

      const cemBrand = (e.cementType || 'មិនបញ្ជាក់').trim();
      if (!byCement[cemBrand]) byCement[cemBrand] = { brand: cemBrand, tests: 0, sumPct: 0, pctCount: 0 };
      byCement[cemBrand].tests++;
      if (pct !== null) { byCement[cemBrand].sumPct += pct; byCement[cemBrand].pctCount++; }

      const dKey = e.reportDate || e.testDate || e.castingDate || 'មិនបញ្ជាក់';
      if (!byDate[dKey]) byDate[dKey] = { date: dKey, tests: 0, specimens: 0, sumPct: 0, pctCount: 0 };
      byDate[dKey].tests++;
      byDate[dKey].specimens += Math.max(1, specs.length);
      if (pct !== null) { byDate[dKey].sumPct += pct; byDate[dKey].pctCount++; }
    });

    return {
      totalTests: list.length,
      totalSpecimens,
      avgPercent: countPercent ? +(sumPercent / countPercent).toFixed(1) : 0,
      pass100,
      pass85,
      below85,
      byGrade: Object.values(byGrade),
      bySalesperson: Object.values(bySalesperson),
      byCement: Object.values(byCement),
      byDate: Object.values(byDate)
    };
  }

  function addManagementSummarySheet(workbook, sheetName, meta, entries) {
    const ws = workbook.addWorksheet(sheetName || 'សង្ខេបគណៈគ្រប់គ្រង', {
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1 }
    });
    const stats = computeManagementStats(entries);

    [26, 16, 16, 18, 18, 18].forEach((w, i) => {
      ws.getColumn(i + 1).width = w;
    });

    ws.mergeCells('A1:F1');
    ws.getRow(1).height = 30;
    ws.getCell('A1').value = `${meta.periodTitle || 'របាយការណ៍សង្ខេបជូនគណៈគ្រប់គ្រង'} (${meta.periodLabel || ''})`;
    applyCellStyle(ws.getCell('A1'), { size: 13, bold: true, fill: 'FF1E3A8A', color: 'FFFFFFFF', border: THIN_BORDER });

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = `សាខា: ${meta.branch || 'បាត់ដំបង'} (${meta.branchCode || 'WH2'})`;
    applyCellStyle(ws.getCell('A2'), { size: 10, bold: true, horizontal: 'left' });

    ws.mergeCells('D2:F2');
    ws.getCell('D2').value = `លេខកូដឯកសារ៖ ${meta.refCode || 'CMP-RPT-WH2'}`;
    applyCellStyle(ws.getCell('D2'), { size: 10, bold: true, horizontal: 'right' });

    // KPI Section
    ws.mergeCells('A4:F4');
    ws.getCell('A4').value = '១. សេចក្តីសង្ខេបលទ្ធផលតេស្តសរុប (KPI Summary)';
    applyCellStyle(ws.getCell('A4'), { size: 11, bold: true, horizontal: 'left', fill: 'FFE2E8F0', border: THIN_BORDER });

    const kpis = [
      ['ចំនួនករណីតេស្តសរុប', stats.totalTests, 'ចំនួនដុំសំណាកសរុប', stats.totalSpecimens, 'មធ្យមភាគ % កម្លាំង', `${stats.avgPercent}%`],
      ['ជាប់គោលដៅ >= 100%', stats.pass100, 'កម្រិត 85% - 99%', stats.pass85, 'ក្រោម 85% (ត្រូវតាមដាន)', stats.below85]
    ];
    kpis.forEach((rowVals, idx) => {
      const r = 5 + idx;
      ws.getRow(r).height = 24;
      rowVals.forEach((v, cIdx) => {
        const cell = ws.getCell(r, cIdx + 1);
        cell.value = v;
        applyCellStyle(cell, {
          size: 10,
          bold: cIdx % 2 === 1,
          fill: cIdx % 2 === 0 ? 'FFF8FAFC' : 'FFFFFFFF',
          border: THIN_BORDER
        });
      });
    });

    // Breakdown by Strength Grade
    let r = 8;
    ws.mergeCells(r, 1, r, 6);
    ws.getCell(r, 1).value = '២. សង្ខេបតាមថ្នាក់កម្លាំងបេតុង (By Strength Grade)';
    applyCellStyle(ws.getCell(r, 1), { size: 11, bold: true, horizontal: 'left', fill: 'FFE2E8F0', border: THIN_BORDER });
    r++;
    ['ថ្នាក់កម្លាំង', 'ចំនួនតេស្ត', 'ចំនួនដុំសំណាក', 'មធ្យមភាគ MPa', 'មធ្យមភាគ %', 'ស៊ីម៉ង់ត៍សរុប (kg/batch)'].forEach((h, i) => {
      const cell = ws.getCell(r, i + 1);
      cell.value = h;
      applyCellStyle(cell, { size: 10, bold: true, fill: 'FFF1F5F9', border: THIN_BORDER });
    });
    r++;
    stats.byGrade.forEach(g => {
      const avgMpa = g.tests ? +(g.sumMpa / g.tests).toFixed(2) : 0;
      const avgPct = g.pctCount ? +(g.sumPct / g.pctCount).toFixed(1) : 0;
      [g.grade, g.tests, g.specimens, avgMpa, `${avgPct}%`, g.cementKg].forEach((v, i) => {
        const cell = ws.getCell(r, i + 1);
        cell.value = v;
        applyCellStyle(cell, { size: 10, border: THIN_BORDER });
      });
      r++;
    });

    // Breakdown by Salesperson
    r += 1;
    ws.mergeCells(r, 1, r, 6);
    ws.getCell(r, 1).value = '៣. សង្ខេបតាមឈ្មោះទីផ្សារ (By Salesperson)';
    applyCellStyle(ws.getCell(r, 1), { size: 11, bold: true, horizontal: 'left', fill: 'FFE2E8F0', border: THIN_BORDER });
    r++;
    ['ឈ្មោះទីផ្សារ', 'ចំនួនតេស្ត', 'ចំនួនដុំសំណាក', 'មធ្យមភាគ %', '', ''].forEach((h, i) => {
      const cell = ws.getCell(r, i + 1);
      cell.value = h;
      applyCellStyle(cell, { size: 10, bold: true, fill: 'FFF1F5F9', border: THIN_BORDER });
    });
    r++;
    stats.bySalesperson.forEach(s => {
      const avgPct = s.pctCount ? +(s.sumPct / s.pctCount).toFixed(1) : 0;
      [s.name, s.tests, s.specimens, `${avgPct}%`, '', ''].forEach((v, i) => {
        const cell = ws.getCell(r, i + 1);
        cell.value = v;
        applyCellStyle(cell, { size: 10, border: THIN_BORDER });
      });
      r++;
    });

    return ws;
  }

  function buildDailyWorkbook(ExcelJS, meta, entries) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Concrete Lab AI Reporter';
    workbook.created = new Date();
    addDailyReportSheet(workbook, 'Daily Report', meta, entries);
    return workbook;
  }

  function buildPeriodWorkbook(ExcelJS, meta, entries) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Concrete Lab AI Reporter';
    workbook.created = new Date();
    addManagementSummarySheet(workbook, 'សង្ខេបគណៈគ្រប់គ្រង', meta, entries);
    addDailyReportSheet(workbook, 'ទិន្នន័យលម្អិត', meta, entries);
    return workbook;
  }

  return {
    buildDailyWorkbook,
    buildPeriodWorkbook,
    addDailyReportSheet,
    addManagementSummarySheet,
    computeManagementStats
  };
});

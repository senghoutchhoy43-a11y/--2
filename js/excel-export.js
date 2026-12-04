(function (root) {
  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1000);
  }

  async function exportDailyExcel(meta, entries) {
    if (!root.ExcelJS || !root.ExcelReportBuilder) {
      throw new Error('ExcelJS library not loaded');
    }
    const workbook = root.ExcelReportBuilder.buildDailyWorkbook(root.ExcelJS, meta, entries);
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const safeDate = String(meta.reportDate || 'daily').replace(/[^\w-]+/g, '-');
    downloadBlob(blob, `Concrete-Report-${meta.branchCode || 'WH2'}-${safeDate}.xlsx`);
  }

  async function exportPeriodExcel(mode, meta, entries) {
    if (!root.ExcelJS || !root.ExcelReportBuilder) {
      throw new Error('ExcelJS library not loaded');
    }
    const workbook = root.ExcelReportBuilder.buildPeriodWorkbook(root.ExcelJS, meta, entries);
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const safeLabel = String(meta.periodLabel || mode).replace(/[^\w-]+/g, '-');
    downloadBlob(blob, `Concrete-Management-${mode}-${safeLabel}.xlsx`);
  }

  /**
   * Parses an uploaded Telegram Excel (.xlsx / .xls / .csv) to extract Mix Ratio rows
   * Looks flexibly for Khmer or English column headers (Strength Grade, Cement, Stone, Sand, Water, Admixture)
   */
  async function parseTelegramExcelFile(file) {
    if (!root.XLSX) {
      throw new Error('SheetJS (XLSX) library not loaded');
    }
    const arrayBuffer = await file.arrayBuffer();
    const wb = root.XLSX.read(arrayBuffer, { type: 'array' });
    const extractedRules = [];

    wb.SheetNames.forEach(sheetName => {
      const ws = wb.Sheets[sheetName];
      const rows = root.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      if (!rows || rows.length < 2) return;

      // Find header row index by scanning first 10 rows for keywords
      let headerIdx = -1;
      for (let r = 0; r < Math.min(12, rows.length); r++) {
        const joined = rows[r].map(c => String(c || '').toLowerCase()).join(' ');
        if (
          joined.includes('c30') ||
          joined.includes('strength') ||
          joined.includes('កម្លាំង') ||
          joined.includes('ស៊ីម៉ង់ត៍') ||
          joined.includes('cement')
        ) {
          headerIdx = r;
          break;
        }
      }

      if (headerIdx === -1) headerIdx = 0;
      const headers = rows[headerIdx].map(h => String(h || '').trim().toLowerCase());

      // Column finder helper
      const findCol = (patterns) => headers.findIndex(h => patterns.some(p => h.includes(p)));
      const idxGrade = findCol(['ថ្នាក់', 'កម្លាំង', 'strength', 'grade', 'mpa', 'class']);
      const idxCustomer = findCol(['អតិថិជន', 'customer', 'client']);
      const idxCementType = findCol(['ប្រភេទស៊ីម៉ង', 'cement type', 'brand']);
      const idxCement = findCol(['ស៊ីម៉ង់ត៍', 'cement']);
      const idxStone = findCol(['ថ្ម', 'stone', 'aggregate']);
      const idxSand = findCol(['ខ្សាច់', 'sand']);
      const idxWater = findCol(['ទឹក', 'water']);
      const idxAdmixQty = findCol(['បរិមាណ', 'admix', 'dosage']);
      const idxAdmixName = findCol(['ទឹកថ្នាំ', 'chemical', 'name']);

      for (let r = headerIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!row || row.every(c => c === '' || c === null)) continue;

        // Detect grade either from dedicated column or any cell matching C25/C30/CY30/C32/C35/CY35
        let grade = idxGrade >= 0 ? String(row[idxGrade] || '').trim() : '';
        if (!grade) {
          const gradeCell = row.find(c => /^(CY?\d{2})$/i.test(String(c || '').trim()));
          if (gradeCell) grade = String(gradeCell).trim();
        }
        if (!grade) continue;

        const cementKg = idxCement >= 0 && idxCement !== idxCementType ? Number(row[idxCement]) : Number(row.find((c, i) => i > 8 && Number(c) >= 200 && Number(c) <= 550) || 0);
        const stoneKg = idxStone >= 0 ? Number(row[idxStone]) : 0;
        const sandKg = idxSand >= 0 ? Number(row[idxSand]) : 0;
        const waterL = idxWater >= 0 ? Number(row[idxWater]) : 0;

        if (cementKg || stoneKg || sandKg) {
          extractedRules.push({
            id: `tg-${Date.now()}-${r}`,
            strengthGrade: grade.toUpperCase(),
            customer: idxCustomer >= 0 ? String(row[idxCustomer] || '').trim() : '',
            cementType: idxCementType >= 0 ? String(row[idxCementType] || 'Conch').trim() : 'Conch',
            mixCement: cementKg || '',
            mixStone: stoneKg || '',
            mixSand: sandKg || '',
            mixWater: waterL || '',
            mixAdmixtureQty: idxAdmixQty >= 0 ? (Number(row[idxAdmixQty]) || String(row[idxAdmixQty] || '')) : '',
            mixAdmixtureName: idxAdmixName >= 0 ? String(row[idxAdmixName] || '').trim() : 'G-230',
            defaultOther: 'កន្លែង'
          });
        }
      }
    });

    return extractedRules;
  }

  root.ConcreteLabExcel = {
    exportDailyExcel,
    exportPeriodExcel,
    parseTelegramExcelFile,
    downloadBlob
  };
})(window);

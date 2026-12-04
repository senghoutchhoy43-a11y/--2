const assert = require('assert');
const http = require('http');
const ExcelJS = require('exceljs');
const app = require('../server');
const { buildDailyWorkbook, buildPeriodWorkbook, computeManagementStats } = require('../lib/excelBuilder');
const { parseAIJson, normalizeExtraction } = require('../lib/aiPrompt');

async function runTests() {
  console.log('1. Testing AI Prompt JSON parser & Khmer normalizer...');
  const rawAi = '```json\n' + JSON.stringify({
    castingDate: '25.11.26',
    testDate: '03.12.26',
    customer: 'កែស៊ីនួន',
    labCode: '026/00',
    salesperson: 'ឆយ សេងហួត',
    location: 'ដំណាក់ហ្លួង',
    projectType: 'មន្ទីរពេទ្យកែស៊ីនួន',
    workType: 'ជើងតាង',
    slump: '12.5',
    slumpUnit: 'mm',
    strengthGrade: 'CY: 35 MPa',
    age: 7,
    specimens: [
      { no: 1, loadKn: 612.86, mpa: 34.68 },
      { no: 2, loadKn: 612.44, mpa: 34.66 },
      { no: 3, loadKn: 660.83, mpa: 37.40 },
      { no: 4, loadKn: 548.02, mpa: 31.01 },
      { no: 5, loadKn: 632.07, mpa: 35.77 },
      { no: 6, loadKn: 567.75, mpa: 32.13 }
    ],
    avgMpa: 34.29,
    percent: 98
  }) + '\n```';

  const normalized = normalizeExtraction(parseAIJson(rawAi));
  assert.strictEqual(normalized.customer, 'កែស៊ីនួន');
  assert.strictEqual(normalized.projectType, 'មន្ទីរពេទ្យកែស៊ីនួន');
  assert.strictEqual(normalized.specimens.length, 6);
  assert.strictEqual(normalized.targetMpa, 35);
  assert.strictEqual(normalized.percent, 98);
  console.log('   PASS: Khmer extraction normalization');

  console.log('2. Testing Daily Excel Workbook & Auto-Merge Cells...');
  const entries = [
    {
      no: '1',
      castingDate: '4-Nov-26',
      customer: 'ជាង សុខ',
      labCode: '844',
      salesperson: 'អង ដួងម',
      location: 'មុខ Office ស្រះត្រី',
      projectType: '',
      workType: 'ធ្នឹម',
      slump: '18',
      strengthGrade: 'CY30',
      age: 7,
      specimens: [{ loadKn: 543.34, mpa: 30.75 }],
      avgMpa: 30.70,
      percent: 102,
      cementType: 'Conch',
      mixCement: 310,
      mixStone: 1040,
      mixSand: 900,
      mixWater: 110,
      mixAdmixtureQty: 3.1,
      mixAdmixtureName: 'G-230',
      other: 'កន្លែង'
    },
    {
      no: '1',
      castingDate: '11/4/2026',
      customer: 'អ៊ី ឡាលសៃ',
      labCode: '842',
      salesperson: 'កាន់ ភីរះ',
      location: 'រោងម៉ាស៊ីនថ្មគោល',
      projectType: 'រោងម៉ាស៊ីន',
      workType: 'សាប',
      slump: '20',
      strengthGrade: 'C30',
      age: 7,
      specimens: [
        { loadKn: 625.80, mpa: 27.81 },
        { loadKn: 633.59, mpa: 28.16 },
        { loadKn: 616.81, mpa: 27.41 }
      ],
      avgMpa: 27.80,
      percent: 92.7,
      cementType: 'Conch',
      mixCement: 310,
      mixStone: 1040,
      mixSand: 900,
      mixWater: 110,
      mixAdmixtureQty: 3.1,
      mixAdmixtureName: '169G',
      other: 'កន្លែង'
    },
    {
      ...normalized,
      no: '10',
      cementType: 'Conch',
      mixCement: 385,
      mixStone: 1040,
      mixSand: 880,
      mixWater: 120,
      mixAdmixtureQty: 3.85,
      mixAdmixtureName: 'G-230',
      other: 'ការដ្ឋាន'
    }
  ];

  const meta = {
    reportDate: '11/11/26',
    branch: 'បាត់ដំបង',
    branchCode: 'WH2',
    refCode: 'CMP-RPT-WH2-2026-11'
  };

  const wb = buildDailyWorkbook(ExcelJS, meta, entries);
  const buf = await wb.xlsx.writeBuffer();
  const readWb = new ExcelJS.Workbook();
  await readWb.xlsx.load(buf);

  const ws = readWb.getWorksheet('Daily Report');
  assert(ws, 'Daily Report sheet should exist');
  assert(String(ws.getCell('A1').value).includes('របាយការណ៍នៃការធ្វើតេស្តសំណាកបេតុងថ្ងៃទី :11/11/26'));
  assert.strictEqual(ws.getCell('A6').value, 'I. អតិថិជន');

  // Entry 1 (1 specimen) -> row 7
  assert.strictEqual(ws.getCell('C7').value, 'ជាង សុខ');
  assert.strictEqual(ws.getCell('L7').value, 543.34);

  // Entry 2 (3 specimens) -> rows 8..10, merged on A..K and N..W, unmerged on L & M
  assert.strictEqual(ws.getCell('C8').value, 'អ៊ី ឡាលសៃ');
  assert.strictEqual(ws.getCell('C8').isMerged, true);
  assert.strictEqual(ws.getCell('C10').master.address, 'C8');
  assert.strictEqual(ws.getCell('N10').master.address, 'N8');
  assert.strictEqual(ws.getCell('L8').isMerged, false);
  assert.strictEqual(ws.getCell('L9').value, 633.59);
  assert.strictEqual(ws.getCell('M10').value, 27.41);

  // Entry 3 (6 specimens from whiteboard) -> rows 11..16, merged on A..K and N..W
  assert.strictEqual(ws.getCell('C11').value, 'កែស៊ីនួន');
  assert.strictEqual(ws.getCell('C16').master.address, 'C11');
  assert.strictEqual(ws.getCell('W16').master.address, 'W11');
  assert.strictEqual(ws.getCell('L11').isMerged, false);
  assert.strictEqual(ws.getCell('L16').value, 567.75);
  assert.strictEqual(ws.getCell('M16').value, 32.13);
  console.log('   PASS: Daily Excel layout & 3-row / 6-row auto-merged cells verified');

  console.log('3. Testing Weekly/Monthly Management Workbook...');
  const stats = computeManagementStats(entries);
  assert.strictEqual(stats.totalTests, 3);
  assert.strictEqual(stats.totalSpecimens, 10);

  const periodWb = buildPeriodWorkbook(ExcelJS, {
    ...meta,
    periodTitle: 'របាយការណ៍សង្ខេបប្រចាំខែ',
    periodLabel: '2026-11'
  }, entries);
  const pBuf = await periodWb.xlsx.writeBuffer();
  const readPWb = new ExcelJS.Workbook();
  await readPWb.xlsx.load(pBuf);
  assert(readPWb.getWorksheet('សង្ខេបគណៈគ្រប់គ្រង'));
  assert(readPWb.getWorksheet('ទិន្នន័យលម្អិត'));
  console.log('   PASS: Management multi-sheet workbook verified');

  console.log('4. Testing Express Backend API endpoints...');
  const server = http.createServer(app);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const port = server.address().port;
  const baseUrl = `http://127.0.0.1:${port}`;

  try {
    const health = await fetch(`${baseUrl}/api/health`).then(r => r.json());
    assert.strictEqual(health.ok, true);

    const badOcr = await fetch(`${baseUrl}/api/extract-whiteboard`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({})
    });
    assert.strictEqual(badOcr.status, 400);

    const excelResp = await fetch(`${baseUrl}/api/export-excel`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ mode: 'daily', meta, entries })
    });
    assert.strictEqual(excelResp.status, 200);
    const excelArrBuf = await excelResp.arrayBuffer();
    const apiWb = new ExcelJS.Workbook();
    await apiWb.xlsx.load(excelArrBuf);
    assert.strictEqual(apiWb.getWorksheet('Daily Report').getCell('C16').master.address, 'C11');
    console.log('   PASS: Express API /api/health, /api/extract-whiteboard validation, and /api/export-excel verified');
  } finally {
    server.close();
  }

  console.log('\nALL TESTS PASSED!');
}

runTests().catch(err => {
  console.error('TEST FAILED:', err);
  process.exit(1);
});

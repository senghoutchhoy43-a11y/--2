(function (root) {
  const STORAGE_KEYS = {
    ENTRIES: 'clab_entries_v1',
    META: 'clab_meta_v1',
    MIX_RATIOS: 'clab_mix_ratios_v1',
    SETTINGS: 'clab_settings_v1',
    TELEGRAM_BATCHES: 'clab_telegram_batches_v1'
  };

  const DEFAULT_META = {
    reportDate: '11/11/26',
    isoDate: '2026-11-11',
    branch: 'បាត់ដំបង',
    branchCode: 'WH2',
    refCode: 'CMP-RPT-WH2-2026-11'
  };

  const DEFAULT_MIX_RATIOS = [
    { id: 'mr-cy30', strengthGrade: 'CY30', cementType: 'Conch', mixCement: 310, mixStone: 1040, mixSand: 900, mixWater: 110, mixAdmixtureQty: 3.1, mixAdmixtureName: 'G-230', defaultOther: 'កន្លែង' },
    { id: 'mr-c30', strengthGrade: 'C30', cementType: 'Conch', mixCement: 310, mixStone: 1040, mixSand: 900, mixWater: 110, mixAdmixtureQty: 3.1, mixAdmixtureName: '169G', defaultOther: 'កន្លែង' },
    { id: 'mr-c32', strengthGrade: 'C32', cementType: 'Conch', mixCement: 325, mixStone: 1050, mixSand: 900, mixWater: 110, mixAdmixtureQty: 3.3, mixAdmixtureName: 'G-230', defaultOther: 'កន្លែង' },
    { id: 'mr-c35', strengthGrade: 'C35', cementType: 'Conch', mixCement: 340, mixStone: 1060, mixSand: 900, mixWater: 110, mixAdmixtureQty: 3.4, mixAdmixtureName: '169G', defaultOther: 'កន្លែង' },
    { id: 'mr-cy35', strengthGrade: 'CY35', cementType: 'Conch', mixCement: 385, mixStone: 1040, mixSand: 880, mixWater: 120, mixAdmixtureQty: 3.85, mixAdmixtureName: 'G-230', defaultOther: 'ការដ្ឋាន' },
    { id: 'mr-c25', strengthGrade: 'C25', cementType: 'Conch', mixCement: 280, mixStone: 1050, mixSand: 920, mixWater: 115, mixAdmixtureQty: 2.8, mixAdmixtureName: 'G-230', defaultOther: 'កន្លែង' }
  ];

  // Seed records directly matching the user's Battambang WH2 report photo
  const SEED_ENTRIES = [
    {
      id: 'seed-1',
      reportDate: '2026-11-11',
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
      id: 'seed-2',
      reportDate: '2026-11-11',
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
      id: 'seed-3',
      reportDate: '2026-11-11',
      no: '2',
      castingDate: '4-Nov-26',
      customer: 'អ៊ី វ៉ាយសា',
      labCode: '843',
      salesperson: 'រ៉ន វណ្ណនី',
      location: 'មុខផ្សារពាណិជ្ជ',
      projectType: '',
      workType: 'សាប',
      slump: '20',
      strengthGrade: 'C30',
      age: 7,
      specimens: [
        { loadKn: 613.69, mpa: 27.28 },
        { loadKn: 628.69, mpa: 27.94 }
      ],
      avgMpa: 27.61,
      percent: 92,
      cementType: 'Conch',
      mixCement: 310,
      mixStone: 1000,
      mixSand: 940,
      mixWater: 120,
      mixAdmixtureQty: 3.1,
      mixAdmixtureName: 'G-230',
      other: 'កន្លែង'
    },
    {
      id: 'seed-4',
      reportDate: '2026-11-11',
      no: '3',
      castingDate: '28-Oct-26',
      customer: 'បង ណារ៉ាត់',
      labCode: '885',
      salesperson: 'វីរេជជាវ៉ា',
      location: 'អាស្រមបិតសាវង្ស',
      projectType: '',
      workType: 'ជើងតាង',
      slump: '19',
      strengthGrade: 'C32',
      age: 14,
      specimens: [{ loadKn: 724.39, mpa: 32.20 }],
      avgMpa: 32.20,
      percent: 101,
      cementType: 'Conch',
      mixCement: 325,
      mixStone: 1050,
      mixSand: 900,
      mixWater: 110,
      mixAdmixtureQty: 3.3,
      mixAdmixtureName: 'G-230',
      other: 'កន្លែង'
    },
    {
      id: 'seed-5',
      reportDate: '2026-11-11',
      no: '4',
      castingDate: '28-Oct-26',
      customer: 'បង រិទ្ធ',
      labCode: '883',
      salesperson: 'រ៉ន វណ្ណនី',
      location: 'ក្រោយខេមរ៉ា',
      projectType: '',
      workType: 'សាប',
      slump: '17',
      strengthGrade: 'C35',
      age: 14,
      specimens: [{ loadKn: 800.08, mpa: 35.56 }],
      avgMpa: 35.56,
      percent: 102,
      cementType: 'Conch1',
      mixCement: 340,
      mixStone: 1060,
      mixSand: 900,
      mixWater: 110,
      mixAdmixtureQty: 3.4,
      mixAdmixtureName: '169G',
      other: 'កន្លែង'
    },
    {
      id: 'seed-6',
      reportDate: '2026-11-11',
      no: '5',
      castingDate: '28-Oct-26',
      customer: 'បង សុភក្រ្ត័',
      labCode: '887',
      salesperson: 'វីរេជជាវ៉ា',
      location: 'មោងឬស្សី',
      projectType: '',
      workType: 'ប្លង់សេ',
      slump: '19',
      strengthGrade: 'C32',
      age: 14,
      specimens: [{ loadKn: 822.57, mpa: 36.56 }],
      avgMpa: 36.56,
      percent: 114,
      cementType: 'Star',
      mixCement: 330,
      mixStone: 1040,
      mixSand: 900,
      mixWater: 115,
      mixAdmixtureQty: 3.3,
      mixAdmixtureName: '169G',
      other: 'កន្លែង'
    },
    {
      id: 'seed-7',
      reportDate: '2026-11-11',
      no: '6',
      castingDate: '28-Oct-26',
      customer: 'សុង ចំណាន',
      labCode: '886',
      salesperson: 'ឆយ សេងហួត',
      location: 'ដំណាក់ហ្លួង',
      projectType: 'មន្ទីរពេទ្យកែស៊ីនួន',
      workType: 'គ្រឹះខួង P17',
      slump: '17',
      strengthGrade: 'CY35',
      age: 14,
      specimens: [
        { loadKn: 720.14, mpa: 40.75 },
        { loadKn: 746.55, mpa: 42.25 }
      ],
      avgMpa: 41.50,
      percent: 119,
      cementType: 'Conch',
      mixCement: 385,
      mixStone: 1040,
      mixSand: 880,
      mixWater: 120,
      mixAdmixtureQty: 3.85,
      mixAdmixtureName: 'G-230',
      other: 'ការដ្ឋាន'
    },
    {
      id: 'seed-8',
      reportDate: '2026-11-11',
      no: '7',
      castingDate: '28-Oct-26',
      customer: 'សុង ចំណាន',
      labCode: '886',
      salesperson: 'ឆយ សេងហួត',
      location: 'ដំណាក់ហ្លួង',
      projectType: 'មន្ទីរពេទ្យកែស៊ីនួន',
      workType: 'គ្រឹះខួង P3',
      slump: '19',
      strengthGrade: 'CY35',
      age: 14,
      specimens: [
        { loadKn: 703.06, mpa: 39.78 },
        { loadKn: 703.86, mpa: 39.83 }
      ],
      avgMpa: 39.81,
      percent: 114,
      cementType: 'Conch',
      mixCement: 385,
      mixStone: 1040,
      mixSand: 880,
      mixWater: 120,
      mixAdmixtureQty: 3.85,
      mixAdmixtureName: 'G-230',
      other: 'ការដ្ឋាន'
    },
    {
      id: 'seed-9',
      reportDate: '2026-11-11',
      no: '8',
      castingDate: '28-Oct-26',
      customer: 'សុង ចំណាន',
      labCode: '886',
      salesperson: 'ឆយ សេងហួត',
      location: 'ដំណាក់ហ្លួង',
      projectType: 'មន្ទីរពេទ្យកែស៊ីនួន',
      workType: 'គ្រឹះខួង P33',
      slump: '18',
      strengthGrade: 'CY35',
      age: 14,
      specimens: [
        { loadKn: 743.34, mpa: 42.06 },
        { loadKn: 760.18, mpa: 43.02 }
      ],
      avgMpa: 42.54,
      percent: 122,
      cementType: 'Conch',
      mixCement: 385,
      mixStone: 1040,
      mixSand: 880,
      mixWater: 120,
      mixAdmixtureQty: 3.85,
      mixAdmixtureName: 'G-230',
      other: 'ការដ្ឋាន'
    },
    {
      id: 'seed-10',
      reportDate: '2026-11-11',
      no: '9',
      castingDate: '14-Oct-26',
      customer: 'សុង ចំណាន',
      labCode: '886',
      salesperson: 'ឆយ សេងហួត',
      location: 'ដំណាក់ហ្លួង',
      projectType: 'មន្ទីរពេទ្យកែស៊ីនួន',
      workType: 'គ្រឹះខួង P2',
      slump: '20',
      strengthGrade: 'CY35',
      age: 28,
      specimens: [
        { loadKn: 750.34, mpa: 42.46 },
        { loadKn: 731.48, mpa: 41.39 }
      ],
      avgMpa: 41.93,
      percent: 120,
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

  // Exact ground truth of the user's attached whiteboard photo (photo-1796390820-2.jpg)
  const SAMPLE_WHITEBOARD_EXTRACTION = {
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
    strengthGrade: 'CY35',
    targetMpa: 35,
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
    computedAvgMpa: 34.28,
    percent: 98,
    computedPercent: 98,
    testBy: 'Sok Peang',
    specimenDimensions: 'Concrete Cylinder 15 cm x 35 cm',
    other: 'ការដ្ឋាន'
  };

  function loadJson(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  }

  function saveJson(key, val) {
    try {
      localStorage.setItem(key, JSON.stringify(val));
    } catch (e) {
      console.warn('localStorage save failed:', e);
    }
  }

  function loadState() {
    return {
      entries: loadJson(STORAGE_KEYS.ENTRIES, SEED_ENTRIES),
      meta: loadJson(STORAGE_KEYS.META, DEFAULT_META),
      mixRatios: loadJson(STORAGE_KEYS.MIX_RATIOS, DEFAULT_MIX_RATIOS),
      settings: loadJson(STORAGE_KEYS.SETTINGS, {
        provider: 'gemini',
        model: 'gemini-2.5-flash',
        apiKey: '',
        backendUrl: ''
      }),
      telegramBatches: loadJson(STORAGE_KEYS.TELEGRAM_BATCHES, [])
    };
  }

  function parseFlexibleDate(str) {
    if (!str) return null;
    const s = String(str).trim();
    // YYYY-MM-DD
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return new Date(s + 'T00:00:00');
    // DD.MM.YY or DD/MM/YY
    let m = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{2,4})$/);
    if (m) {
      let d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
      if (y < 100) y += 2000;
      // Handle M/D/YYYY vs D/M/YYYY gracefully when second number > 12
      if (mo > 12 && d <= 12) { const tmp = d; d = mo; mo = tmp; }
      return new Date(y, mo - 1, d);
    }
    // D-MMM-YY
    const parsed = new Date(s);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }

  function toIsoDate(str) {
    const dt = parseFlexibleDate(str);
    if (!dt) return '';
    const y = dt.getFullYear();
    const m = String(dt.getMonth() + 1).padStart(2, '0');
    const d = String(dt.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function formatShortReportDate(iso) {
    if (!iso) return '';
    const [y, m, d] = iso.split('-');
    if (!d) return iso;
    return `${d}/${m}/${y.slice(-2)}`;
  }

  function getIsoWeekKey(dateObj) {
    const d = new Date(Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()));
    const dayNum = d.getUTCDay() || 7;
    d.setUTCDate(d.getUTCDate() + 4 - dayNum);
    const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
    const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
    return `${d.getUTCFullYear()}-W${String(weekNo).padStart(2, '0')}`;
  }

  root.ConcreteLabData = {
    STORAGE_KEYS,
    DEFAULT_META,
    DEFAULT_MIX_RATIOS,
    SEED_ENTRIES,
    SAMPLE_WHITEBOARD_EXTRACTION,
    loadState,
    saveJson,
    parseFlexibleDate,
    toIsoDate,
    formatShortReportDate,
    getIsoWeekKey
  };
})(window);

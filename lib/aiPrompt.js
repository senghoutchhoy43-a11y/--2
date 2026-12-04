/**
 * Isomorphic AI Vision Prompt & Response Normalizer for Khmer Concrete Lab Whiteboards
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.WhiteboardAIHelper = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  const SYSTEM_PROMPT = [
    'You are a precision OCR & data extraction AI for a Cambodian Concrete Testing Laboratory (បេតុងឡាបូ).',
    'Read the uploaded whiteboard photo carefully. It contains BOTH Khmer handwritten script and English/numeric lab measurements.',
    'Extract ALL fields accurately into strict JSON ONLY (no markdown fences, no commentary):',
    '{',
    '  "castingDate": "DD.MM.YY or D-MMM-YY from Casting Date column",',
    '  "testDate": "DD.MM.YY from Test Date column",',
    '  "customer": "Khmer customer name after Customer:",',
    '  "labCode": "Lab code / specimen number if shown, else 026/00 or extracted digits",',
    '  "salesperson": "Khmer salesperson name after ទីផ្សារ:",',
    '  "location": "Khmer location after Location:",',
    '  "projectType": "Khmer project/building name after Project:",',
    '  "workType": "Khmer structural part after Part of Structure: (e.g. ជើងតាង, សាប, ធ្នឹម, ប្លង់សេ, គ្រឹះខួង)",',
    '  "slump": "Numeric slump value in cm (note: if whiteboard says 12.5 mm or 18 cm, return number as written and note unit)",',
    '  "slumpUnit": "cm or mm",',
    '  "strengthGrade": "Strength class e.g. CY35, C35, CY30, C30, C32",',
    '  "targetMpa": 35,',
    '  "age": 7,',
    '  "specimens": [',
    '    { "no": 1, "loadKn": 612.86, "mpa": 34.68 }',
    '  ],',
    '  "avgMpa": 34.29,',
    '  "percent": 98,',
    '  "testBy": "Technician name after Test by",',
    '  "specimenDimensions": "e.g. Concrete Cylinder 15 cm x 35 cm",',
    '  "other": "ការដ្ឋាន or កន្លែង if inferable, default កន្លែង"',
    '}',
    'Pay extreme attention to Khmer Unicode spelling (e.g. មន្ទីរពេទ្យកែស៊ីនួន, ដំណាក់ហ្លួង, កែស៊ីនួន, ជើងតាង, ឆយ សេងហួត) and every decimal number in Load KN and MPa.'
  ].join('\n');

  function parseAIJson(rawText) {
    if (!rawText) throw new Error('Empty AI response');
    const cleaned = String(rawText)
      .replace(/^```(?:json)?\s*/i, '')
      .replace(/\s*```$/i, '')
      .trim();
    const match = cleaned.match(/\{[\s\S]*\}/);
    const jsonStr = match ? match[0] : cleaned;
    return JSON.parse(jsonStr);
  }

  function extractTargetMpa(grade, fallback) {
    if (fallback && Number.isFinite(Number(fallback))) return Number(fallback);
    const m = String(grade || '').match(/(\d+(?:\.\d+)?)/);
    return m ? Number(m[1]) : 30;
  }

  function normalizeExtraction(raw) {
    const specimens = Array.isArray(raw.specimens)
      ? raw.specimens
          .filter(s => s && (s.loadKn !== '' || s.mpa !== ''))
          .map((s, idx) => ({
            no: s.no || idx + 1,
            loadKn: s.loadKn !== undefined && s.loadKn !== '' ? Number(s.loadKn) : '',
            mpa: s.mpa !== undefined && s.mpa !== '' ? Number(s.mpa) : ''
          }))
      : [];

    const validMpas = specimens.map(s => Number(s.mpa)).filter(n => Number.isFinite(n) && n > 0);
    const computedAvg = validMpas.length
      ? +(validMpas.reduce((a, b) => a + b, 0) / validMpas.length).toFixed(2)
      : (raw.avgMpa ? Number(raw.avgMpa) : '');

    const targetMpa = extractTargetMpa(raw.strengthGrade, raw.targetMpa);
    const reportedAvg = raw.avgMpa !== undefined && raw.avgMpa !== '' ? Number(raw.avgMpa) : computedAvg;
    const computedPct = (reportedAvg && targetMpa)
      ? Math.round((reportedAvg / targetMpa) * 100)
      : (raw.percent || '');

    return {
      castingDate: raw.castingDate || '',
      testDate: raw.testDate || '',
      customer: raw.customer || '',
      labCode: raw.labCode || '',
      salesperson: raw.salesperson || '',
      location: raw.location || '',
      projectType: raw.projectType || '',
      workType: raw.workType || '',
      slump: raw.slump !== undefined ? String(raw.slump) : '',
      slumpUnit: raw.slumpUnit || 'cm',
      strengthGrade: String(raw.strengthGrade || '').replace(/\s+/g, '').replace(':', ''),
      targetMpa,
      age: raw.age !== undefined && raw.age !== '' ? Number(raw.age) : 7,
      specimens,
      avgMpa: reportedAvg,
      computedAvgMpa: computedAvg,
      percent: raw.percent !== undefined && raw.percent !== '' ? Number(raw.percent) : computedPct,
      computedPercent: computedPct,
      testBy: raw.testBy || '',
      specimenDimensions: raw.specimenDimensions || '',
      other: raw.other || 'ការដ្ឋាន'
    };
  }

  return {
    SYSTEM_PROMPT,
    parseAIJson,
    normalizeExtraction,
    extractTargetMpa
  };
});

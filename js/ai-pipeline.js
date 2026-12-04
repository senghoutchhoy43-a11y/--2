(function (root) {
  function fileToBase64(fileOrBlob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const result = String(reader.result || '');
        const commaIdx = result.indexOf(',');
        const header = commaIdx >= 0 ? result.slice(0, commaIdx) : '';
        const mimeMatch = header.match(/data:([^;]+)/);
        resolve({
          dataUrl: result,
          base64: commaIdx >= 0 ? result.slice(commaIdx + 1) : result,
          mimeType: mimeMatch ? mimeMatch[1] : (fileOrBlob.type || 'image/jpeg')
        });
      };
      reader.onerror = () => reject(new Error('Failed to read image file'));
      reader.readAsDataURL(fileOrBlob);
    });
  }

  /**
   * AI Agent 1: Vision OCR Extractor (Khmer + Concrete Lab Digits)
   * Priority:
   *  1) Custom/Local Backend API (/api/extract-whiteboard) if reachable or configured
   *  2) Direct Browser Call to Gemini Vision API or OpenAI Vision API using user's API key
   *  3) Built-in Demo Mode when testing the attached sample whiteboard without an API key
   */
  async function runAgent1VisionOCR({ base64, mimeType, isSampleDemo, settings, onLog }) {
    const log = onLog || (() => {});
    const { provider = 'gemini', model, apiKey, backendUrl } = settings || {};

    // Try backend API first if backendUrl is set or running on localhost Node server
    const tryServerUrl = backendUrl
      ? `${backendUrl.replace(/\/$/, '')}/api/extract-whiteboard`
      : (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1'
          ? '/api/extract-whiteboard'
          : '');

    if (tryServerUrl && (apiKey || !isSampleDemo)) {
      try {
        log('កំពុងភ្ជាប់ទៅ Backend API (/api/extract-whiteboard)...');
        const resp = await fetch(tryServerUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ imageBase64: base64, mimeType, provider, apiKey, model })
        });
        if (resp.ok) {
          const json = await resp.json();
          if (json.ok && json.data) {
            log('AI Agent 1 (Server API): ចាប់យកអក្សរខ្មែរ និងលេខពីក្តារខៀនជោគជ័យ!');
            return { mode: 'server-api', extracted: json.data };
          }
        }
      } catch {
        log('មិនមាន Node Backend API កំពុងដំណើរការ — ប្តូរទៅ Browser Direct Vision API...');
      }
    }

    if (apiKey && apiKey.trim()) {
      const cleanKey = apiKey.trim();
      const { SYSTEM_PROMPT, parseAIJson, normalizeExtraction } = root.WhiteboardAIHelper;

      if (provider === 'openai') {
        log(`AI Agent 1 (OpenAI ${model || 'gpt-4o'}): កំពុងវិភាគរូបភាពក្តារខៀន...`);
        const resp = await fetch('https://api.openai.com/v1/chat/completions', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${cleanKey}`
          },
          body: JSON.stringify({
            model: model || 'gpt-4o',
            temperature: 0.1,
            response_format: { type: 'json_object' },
            messages: [
              { role: 'system', content: SYSTEM_PROMPT },
              {
                role: 'user',
                content: [
                  { type: 'text', text: 'Extract all Khmer and numeric fields from this concrete testing whiteboard.' },
                  { type: 'image_url', image_url: { url: `data:${mimeType};base64,${base64}` } }
                ]
              }
            ]
          })
        });
        if (!resp.ok) {
          const errText = await resp.text();
          throw new Error(`OpenAI API Error (${resp.status}): ${errText}`);
        }
        const json = await resp.json();
        const rawText = json?.choices?.[0]?.message?.content || '';
        return { mode: 'openai-direct', extracted: normalizeExtraction(parseAIJson(rawText)) };
      }

      // Default: Gemini Vision API
      const chosenModel = model || 'gemini-2.5-flash';
      log(`AI Agent 1 (Gemini ${chosenModel}): កំពុងអានអក្សរខ្មែរ និងតារាងតួលេខ...`);
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(chosenModel)}:generateContent?key=${encodeURIComponent(cleanKey)}`;
      const resp = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                { text: SYSTEM_PROMPT },
                { inlineData: { mimeType: mimeType || 'image/jpeg', data: base64 } }
              ]
            }
          ],
          generationConfig: {
            temperature: 0.1,
            responseMimeType: 'application/json'
          }
        })
      });
      if (!resp.ok) {
        const errText = await resp.text();
        throw new Error(`Gemini API Error (${resp.status}): ${errText}`);
      }
      const json = await resp.json();
      const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '';
      return { mode: 'gemini-direct', extracted: normalizeExtraction(parseAIJson(rawText)) };
    }

    if (isSampleDemo) {
      log('AI Agent 1 (Demo Mode): កំពុងបង្ហាញលទ្ធផលគំរូពីរូបភាពក្តារខៀនដែលអ្នកបានភ្ជាប់...');
      await new Promise(r => setTimeout(r, 450));
      return {
        mode: 'sample-demo',
        extracted: JSON.parse(JSON.stringify(root.ConcreteLabData.SAMPLE_WHITEBOARD_EXTRACTION))
      };
    }

    throw new Error('សូមបញ្ចូល Gemini ឬ OpenAI API Key នៅក្នុងផ្ទាំង "កំណត់ API & Telegram" ជាមុនសិន ដើម្បីឱ្យ AI ចាប់យកទិន្នន័យពីរូបភាពថ្មីនេះបាន។');
  }

  /**
   * AI Agent 2: Mix Ratio Matcher (Telegram Excel / Presets) & Strength QA Validator
   */
  function runAgent2MixAndQA(extracted, mixRatios, telegramBatches, onLog) {
    const log = onLog || (() => {});
    const warnings = [];
    const gradeNorm = String(extracted.strengthGrade || '').toUpperCase().replace(/\s+/g, '');

    // 1. Try matching from uploaded Telegram Excel batches first (by customer + grade, or grade)
    let matchedBatch = null;
    if (Array.isArray(telegramBatches) && telegramBatches.length > 0) {
      matchedBatch = telegramBatches.find(b =>
        (b.customer && extracted.customer && b.customer.includes(extracted.customer)) &&
        (!b.strengthGrade || b.strengthGrade.toUpperCase() === gradeNorm)
      ) || telegramBatches.find(b =>
        b.strengthGrade && b.strengthGrade.toUpperCase() === gradeNorm
      );
    }

    // 2. Fallback to Mix Ratio Preset Library
    const matchedPreset = !matchedBatch
      ? (mixRatios || []).find(m => m.strengthGrade.toUpperCase() === gradeNorm) ||
        (mixRatios || []).find(m => gradeNorm.includes(m.strengthGrade.toUpperCase()))
      : null;

    const mixSource = matchedBatch || matchedPreset || {};
    if (matchedBatch) {
      log(`AI Agent 2: រកឃើញសមាមាត្រពី Telegram Excel សម្រាប់ ${gradeNorm} (${mixSource.cementType || 'Conch'})`);
    } else if (matchedPreset) {
      log(`AI Agent 2: ផ្គូផ្គងសមាមាត្រលាយក្នុង 1m³ ស្វ័យប្រវត្តិសម្រាប់ថ្នាក់កម្លាំង ${gradeNorm}`);
    } else {
      warnings.push(`មិនទាន់មានសមាមាត្រគំរូសម្រាប់ "${gradeNorm || 'N/A'}" — សូមបំពេញ ឬជ្រើសរើសដោយដៃ។`);
    }

    // Validate specimen math
    const specs = Array.isArray(extracted.specimens) ? extracted.specimens : [];
    const validMpas = specs.map(s => Number(s.mpa)).filter(n => Number.isFinite(n) && n > 0);
    const mathAvg = validMpas.length
      ? +(validMpas.reduce((a, b) => a + b, 0) / validMpas.length).toFixed(2)
      : Number(extracted.avgMpa || 0);

    if (extracted.avgMpa && validMpas.length && Math.abs(Number(extracted.avgMpa) - mathAvg) > 0.05) {
      warnings.push(`មធ្យមភាគលើក្តារខៀន (${extracted.avgMpa}) ខុសពីការគណនា (${mathAvg}) បន្តិច — សូមត្រួតពិនិត្យ។`);
    }

    // Slump mm -> cm check
    let slumpVal = extracted.slump || '';
    if (String(extracted.slumpUnit).toLowerCase() === 'mm' && Number(slumpVal) > 0 && Number(slumpVal) < 50) {
      warnings.push(`លើក្តារខៀនសរសេរ Slump ${slumpVal} mm (ក្នុងតារាង Excel ប្រើ Cm) — សូមផ្ទៀងផ្ទាត់។`);
    }

    return {
      mergedRecord: {
        ...extracted,
        cementType: mixSource.cementType || 'Conch',
        mixCement: mixSource.mixCement ?? '',
        mixStone: mixSource.mixStone ?? '',
        mixSand: mixSource.mixSand ?? '',
        mixWater: mixSource.mixWater ?? '',
        mixAdmixtureQty: mixSource.mixAdmixtureQty ?? '',
        mixAdmixtureName: mixSource.mixAdmixtureName || '',
        other: extracted.other || mixSource.defaultOther || 'ការដ្ឋាន',
        avgMpa: extracted.avgMpa || mathAvg,
        percent: extracted.percent || (mathAvg && extracted.targetMpa ? Math.round((mathAvg / extracted.targetMpa) * 100) : '')
      },
      warnings,
      matchedFrom: matchedBatch ? 'Telegram Excel' : (matchedPreset ? 'Preset Library' : 'Manual')
    };
  }

  /**
   * AI Agent 3: Auto-Merge Layout Planner
   */
  function runAgent3LayoutPlan(record, onLog) {
    const log = onLog || (() => {});
    const count = Array.isArray(record.specimens) ? Math.max(1, record.specimens.length) : 1;
    log(`AI Agent 3: រៀបចំរចនាសម្ព័ន្ធ Excel Row — មានដុំតេស្តចំនួន ${count} ដុំ (Auto-Merge Vertical Cells ${count} rows លើ 21 ជួរឈរ)!`);
    return {
      specimenCount: count,
      autoMergedColumns: count > 1 ? 21 : 0
    };
  }

  root.ConcreteLabAI = {
    fileToBase64,
    runAgent1VisionOCR,
    runAgent2MixAndQA,
    runAgent3LayoutPlan
  };
})(window);

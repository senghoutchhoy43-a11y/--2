const express = require('express');
const cors = require('cors');
const multer = require('multer');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');
const { buildDailyWorkbook, buildPeriodWorkbook } = require('./lib/excelBuilder');
const { SYSTEM_PROMPT, parseAIJson, normalizeExtraction } = require('./lib/aiPrompt');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_FILE = path.join(__dirname, 'data', 'reports.json');

app.use(cors());
app.use(express.json({ limit: '25mb' }));
app.use(express.static(__dirname));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024 }
});

function readStoredData() {
  try {
    if (fs.existsSync(DATA_FILE)) {
      return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
    }
  } catch (err) {
    console.error('Error reading reports.json:', err.message);
  }
  return { entries: [] };
}

function writeStoredData(payload) {
  fs.mkdirSync(path.dirname(DATA_FILE), { recursive: true });
  fs.writeFileSync(DATA_FILE, JSON.stringify(payload, null, 2), 'utf8');
}

async function callGeminiVision({ base64Data, mimeType, apiKey, model }) {
  const key = apiKey || process.env.GEMINI_API_KEY;
  if (!key) {
    throw new Error('Missing Gemini API Key (set GEMINI_API_KEY or pass apiKey in request)');
  }
  const chosenModel = model || 'gemini-2.5-flash';
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(chosenModel)}:generateContent?key=${encodeURIComponent(key)}`;
  const body = {
    contents: [
      {
        parts: [
          { text: SYSTEM_PROMPT },
          { inlineData: { mimeType: mimeType || 'image/jpeg', data: base64Data } }
        ]
      }
    ],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };
  const resp = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  });
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`Gemini API HTTP ${resp.status}: ${errText}`);
  }
  const json = await resp.json();
  const text = json?.candidates?.[0]?.content?.parts?.[0]?.text || '';
  return normalizeExtraction(parseAIJson(text));
}

async function callOpenAIVision({ base64Data, mimeType, apiKey, model }) {
  const key = apiKey || process.env.OPENAI_API_KEY;
  if (!key) {
    throw new Error('Missing OpenAI API Key (set OPENAI_API_KEY or pass apiKey in request)');
  }
  const chosenModel = model || 'gpt-4o';
  const resp = await fetch('https://api.openai.com/v1/chat/completions', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${key}`
    },
    body: JSON.stringify({
      model: chosenModel,
      temperature: 0.1,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: SYSTEM_PROMPT },
        {
          role: 'user',
          content: [
            { type: 'text', text: 'Extract all Khmer and numeric fields from this concrete testing whiteboard.' },
            { type: 'image_url', image_url: { url: `data:${mimeType || 'image/jpeg'};base64,${base64Data}` } }
          ]
        }
      ]
    })
  });
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`OpenAI API HTTP ${resp.status}: ${errText}`);
  }
  const json = await resp.json();
  const text = json?.choices?.[0]?.message?.content || '';
  return normalizeExtraction(parseAIJson(text));
}

app.get('/api/health', (req, res) => {
  res.json({ ok: true, service: 'khmer-concrete-lab-ai-report' });
});

/**
 * POST /api/extract-whiteboard
 * Accepts multipart file field "image" OR JSON { imageBase64, mimeType, provider, apiKey, model }
 */
app.post('/api/extract-whiteboard', upload.single('image'), async (req, res) => {
  try {
    let base64Data = req.body?.imageBase64 || '';
    let mimeType = req.body?.mimeType || 'image/jpeg';

    if (req.file) {
      base64Data = req.file.buffer.toString('base64');
      mimeType = req.file.mimetype || 'image/jpeg';
    } else if (base64Data.startsWith('data:')) {
      const m = base64Data.match(/^data:([^;]+);base64,(.+)$/);
      if (m) {
        mimeType = m[1];
        base64Data = m[2];
      }
    }

    if (!base64Data) {
      return res.status(400).json({ ok: false, error: 'សូមផ្ញើរូបភាពក្តារខៀន (No image provided)' });
    }

    const provider = (req.body?.provider || 'gemini').toLowerCase();
    const apiKey = req.body?.apiKey || req.headers['x-ai-api-key'];
    const model = req.body?.model;

    const extracted = provider === 'openai'
      ? await callOpenAIVision({ base64Data, mimeType, apiKey, model })
      : await callGeminiVision({ base64Data, mimeType, apiKey, model });

    res.json({ ok: true, provider, data: extracted });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

/**
 * POST /api/export-excel
 * Generates exact formatted .xlsx workbook with auto-merged cells
 * Body: { mode: 'daily' | 'weekly' | 'monthly', meta: {...}, entries: [...] }
 */
app.post('/api/export-excel', async (req, res) => {
  try {
    const { mode = 'daily', meta = {}, entries = [] } = req.body || {};
    const workbook = mode === 'daily'
      ? buildDailyWorkbook(ExcelJS, meta, entries)
      : buildPeriodWorkbook(ExcelJS, meta, entries);

    const buffer = await workbook.xlsx.writeBuffer();
    const filename = `concrete-report-${mode}-${Date.now()}.xlsx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(Buffer.from(buffer));
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.get('/api/reports', (req, res) => {
  res.json({ ok: true, ...readStoredData() });
});

app.post('/api/reports', (req, res) => {
  const { entries } = req.body || {};
  if (!Array.isArray(entries)) {
    return res.status(400).json({ ok: false, error: 'entries must be an array' });
  }
  writeStoredData({ entries, updatedAt: new Date().toISOString() });
  res.json({ ok: true, count: entries.length });
});

if (require.main === module) {
  app.listen(PORT, () => {
    console.log(`Concrete Lab AI Server running at http://localhost:${PORT}`);
  });
}

module.exports = app;

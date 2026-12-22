const os = require('os');
const express = require('express');
const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');
const {
  resolveTargetExcelPath,
  getSheetName,
  syncMonthToExcel,
  buildMonthBuffer
} = require('./excelGenerator');
const {
  buildReportHtml,
  generateMonthPdfBuffer
} = require('./pdfGenerator');

const app = express();
const PORT = process.env.PORT || 3456;

const DATA_DIR = path.join(__dirname, 'data');
const OUTPUT_DIR = path.join(__dirname, 'output');
const SETTINGS_PATH = path.join(DATA_DIR, 'settings.json');

fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(OUTPUT_DIR, { recursive: true });

const DEFAULT_SETTINGS = {
  defaultExchangeRate: 4000,
  defaultCurrency: 'KHR',
  excelMode: 'yearly', // 'yearly' | 'monthly'
  customExcelPath: '',
  autoSync: true,
  includeEmptyDays: false
};

const SEED_SUGGESTIONS = [
  'ប្រេងកាត',
  'សម្ភារៈជាង',
  'ថ្លៃបាយ បុគ្គលិក (យប់)',
  'សម្ភារៈបោះពុម្ព',
  'ស្រ្ពាយច្រេស',
  'ស្ព្រាយច្រេស',
  'សម្លៀងកាំបិត',
  'ប្រេងបូម',
  'សេវាដឹកជញ្ជូន សម្ភារៈ',
  'ថ្លៃដឹកជញ្ជូន សម្ភារៈ',
  'ក្រណាត់ជូត'
];

function readSettings() {
  if (!fs.existsSync(SETTINGS_PATH)) {
    fs.writeFileSync(SETTINGS_PATH, JSON.stringify(DEFAULT_SETTINGS, null, 2), 'utf8');
    return { ...DEFAULT_SETTINGS };
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(SETTINGS_PATH, 'utf8'));
    return { ...DEFAULT_SETTINGS, ...parsed };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

function writeSettings(settings) {
  const merged = { ...DEFAULT_SETTINGS, ...settings };
  fs.writeFileSync(SETTINGS_PATH, JSON.stringify(merged, null, 2), 'utf8');
  return merged;
}

function getMonthFilePath(year, month) {
  const mm = String(month).padStart(2, '0');
  return path.join(DATA_DIR, `${year}-${mm}.json`);
}

function readMonthData(year, month) {
  const filePath = getMonthFilePath(year, month);
  const settings = readSettings();
  if (!fs.existsSync(filePath)) {
    return {
      year,
      month,
      exchangeRate: settings.defaultExchangeRate,
      days: {},
      updatedAt: null
    };
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    return {
      year,
      month,
      exchangeRate: parsed.exchangeRate || settings.defaultExchangeRate,
      days: parsed.days || {},
      updatedAt: parsed.updatedAt || null
    };
  } catch {
    return {
      year,
      month,
      exchangeRate: settings.defaultExchangeRate,
      days: {},
      updatedAt: null
    };
  }
}

function writeMonthData(year, month, payload) {
  const filePath = getMonthFilePath(year, month);
  const data = {
    year,
    month,
    exchangeRate: Number(payload.exchangeRate) || readSettings().defaultExchangeRate,
    days: payload.days || {},
    updatedAt: new Date().toISOString()
  };
  fs.writeFileSync(filePath, JSON.stringify(data, null, 2), 'utf8');
  return data;
}

function collectSuggestions() {
  const set = new Set(SEED_SUGGESTIONS);
  const files = fs.readdirSync(DATA_DIR).filter((f) => /^\d{4}-\d{2}\.json$/.test(f));
  for (const file of files) {
    try {
      const parsed = JSON.parse(fs.readFileSync(path.join(DATA_DIR, file), 'utf8'));
      const days = parsed.days || {};
      for (const items of Object.values(days)) {
        if (!Array.isArray(items)) continue;
        for (const item of items) {
          if (item && typeof item.product === 'string' && item.product.trim()) {
            set.add(item.product.trim());
          }
        }
      }
    } catch {
      // Ignore malformed file
    }
  }
  return Array.from(set);
}

app.use(express.json({ limit: '5mb' }));
app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/settings', (req, res) => {
  res.json(readSettings());
});

app.put('/api/settings', (req, res) => {
  const updated = writeSettings(req.body || {});
  res.json(updated);
});

app.get('/api/suggestions', (req, res) => {
  res.json({ suggestions: collectSuggestions() });
});

app.get('/api/month/:year/:month', (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).json({ error: 'Invalid year or month' });
  }
  const settings = readSettings();
  const data = readMonthData(year, month);
  const targetPath = resolveTargetExcelPath(data, settings, OUTPUT_DIR);
  const sheetName = getSheetName(year, month);
  res.json({
    ...data,
    targetPath,
    sheetName,
    excelExists: fs.existsSync(targetPath)
  });
});

app.put('/api/month/:year/:month', async (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).json({ error: 'Invalid year or month' });
  }
  const settings = readSettings();
  const saved = writeMonthData(year, month, req.body || {});
  const targetPath = resolveTargetExcelPath(saved, settings, OUTPUT_DIR);
  const sheetName = getSheetName(year, month);

  if (!settings.autoSync) {
    return res.json({
      saved: true,
      synced: false,
      targetPath,
      sheetName,
      updatedAt: saved.updatedAt
    });
  }

  try {
    const result = await syncMonthToExcel(saved, settings, OUTPUT_DIR);
    return res.json({
      saved: true,
      synced: true,
      ...result,
      updatedAt: saved.updatedAt
    });
  } catch (err) {
    return res.json({
      saved: true,
      synced: false,
      syncError: err.message,
      syncErrorCode: err.code || 'SYNC_ERROR',
      targetPath,
      sheetName,
      updatedAt: saved.updatedAt
    });
  }
});

app.post('/api/month/:year/:month/sync', async (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).json({ error: 'Invalid year or month' });
  }
  const settings = readSettings();
  const data = readMonthData(year, month);
  try {
    const result = await syncMonthToExcel(data, settings, OUTPUT_DIR);
    return res.json({ synced: true, ...result });
  } catch (err) {
    const status = err.code === 'FILE_LOCKED' ? 423 : 500;
    return res.status(status).json({
      synced: false,
      error: err.message,
      code: err.code || 'SYNC_ERROR'
    });
  }
});

app.get('/api/month/:year/:month/download', async (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).json({ error: 'Invalid year or month' });
  }
  const settings = readSettings();
  const data = readMonthData(year, month);
  try {
    const buffer = await buildMonthBuffer(data, settings);
    const mm = String(month).padStart(2, '0');
    const filename = `Petty_Cash_${year}-${mm}.xlsx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    return res.send(Buffer.from(buffer));
  } catch (err) {
    return res.status(500).json({ error: err.message });
  }
});

app.get('/api/month/:year/:month/pdf', async (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).json({ error: 'Invalid year or month' });
  }
  const settings = readSettings();
  const data = readMonthData(year, month);
  try {
    const buffer = await generateMonthPdfBuffer(data, {
      includeEmptyDays: settings.includeEmptyDays
    });
    const mm = String(month).padStart(2, '0');
    const filename = `Petty_Cash_${year}-${mm}.pdf`;
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    return res.send(buffer);
  } catch (err) {
    return res.status(500).json({ error: err.message });
  }
});

app.get('/report/:year/:month', (req, res) => {
  const year = parseInt(req.params.year, 10);
  const month = parseInt(req.params.month, 10);
  if (!year || !month || month < 1 || month > 12) {
    return res.status(400).send('Invalid year or month');
  }
  const settings = readSettings();
  const data = readMonthData(year, month);
  res.setHeader('Content-Type', 'text/html; charset=utf-8');
  res.send(buildReportHtml(data, { includeEmptyDays: settings.includeEmptyDays }));
});

app.post('/api/open-output-folder', (req, res) => {
  const settings = readSettings();
  const custom = settings.customExcelPath && settings.customExcelPath.trim();
  const folder = custom ? path.dirname(path.resolve(custom)) : OUTPUT_DIR;
  fs.mkdirSync(folder, { recursive: true });
  exec(`explorer "${folder}"`, () => {
    res.json({ opened: folder });
  });
});

function getLanAddresses() {
  const nets = os.networkInterfaces();
  const ips = [];
  for (const list of Object.values(nets)) {
    for (const net of list || []) {
      if (net.family === 'IPv4' && !net.internal) {
        ips.push(net.address);
      }
    }
  }
  return ips;
}

app.get('/api/network-info', (req, res) => {
  const ips = getLanAddresses();
  res.json({
    port: PORT,
    urls: ips.map((ip) => `http://${ip}:${PORT}`)
  });
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Petty Cash Quick Input running at http://localhost:${PORT}`);
  const ips = getLanAddresses();
  for (const ip of ips) {
    console.log(`Mobile / LAN access: http://${ip}:${PORT}`);
  }
});

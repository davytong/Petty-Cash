const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFile } = require('child_process');
const { KHMER_MONTHS, toKhmerDigits, computeUsd } = require('./excelGenerator');

const BROWSER_CANDIDATES = [
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe'
];

function findChromiumBrowser() {
  for (const p of BROWSER_CANDIDATES) {
    if (fs.existsSync(p)) return p;
  }
  return null;
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatUsdCell(val) {
  const num = Number(val || 0);
  if (num === 0) {
    return '<span class="cur-sym">$</span><span class="cur-val">-</span>';
  }
  const formatted = num.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  });
  return `<span class="cur-sym">$</span><span class="cur-val">${formatted}</span>`;
}

function buildReportHtml(monthData, options = {}) {
  const { year, month, exchangeRate = 4000, days = {} } = monthData;
  const includeEmptyDays = Boolean(options.includeEmptyDays);
  const khmerMonth = KHMER_MONTHS[month - 1];
  const khmerYear = toKhmerDigits(year);
  const daysInMonth = new Date(year, month, 0).getDate();

  let itemIndex = 0;
  let grandTotal = 0;
  let rowsHtml = '';

  for (let d = 1; d <= daysInMonth; d++) {
    const dayKey = String(d).padStart(2, '0');
    const items = Array.isArray(days[dayKey])
      ? days[dayKey].filter((it) => it && (it.product || Number(it.amount)))
      : [];

    if (items.length === 0 && !includeEmptyDays) continue;

    const khmerDay = toKhmerDigits(dayKey);
    const dateBanner = `ថ្ងៃទី ${khmerDay} ខែ ${khmerMonth} ឆ្នាំ ${khmerYear}`;
    rowsHtml += `<tr class="date-banner"><td colspan="4">${escapeHtml(dateBanner)}</td></tr>\n`;

    let dailyTotal = 0;
    if (items.length === 0) {
      rowsHtml += `<tr><td class="col-no"></td><td class="col-prod"></td><td class="col-price">${formatUsdCell(0)}</td><td class="col-note"></td></tr>\n`;
    } else {
      for (const item of items) {
        itemIndex += 1;
        const usd = computeUsd(item, exchangeRate);
        dailyTotal = Math.round((dailyTotal + usd) * 100) / 100;
        rowsHtml += `
          <tr>
            <td class="col-no">${itemIndex}</td>
            <td class="col-prod">${escapeHtml(item.product || '')}</td>
            <td class="col-price">${formatUsdCell(usd)}</td>
            <td class="col-note">${escapeHtml(item.note || '')}</td>
          </tr>\n`;
      }
    }

    grandTotal = Math.round((grandTotal + dailyTotal) * 100) / 100;
    rowsHtml += `
      <tr class="subtotal-row">
        <td colspan="2" class="sub-label">សរុប</td>
        <td class="col-price sub-val">${formatUsdCell(dailyTotal)}</td>
        <td></td>
      </tr>\n`;
  }

  return `<!DOCTYPE html>
<html lang="km">
<head>
<meta charset="UTF-8" />
<title>Petty Cash ${year}-${String(month).padStart(2, '0')}</title>
<style>
  @page {
    size: A4 portrait;
    margin: 15mm 14mm;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: 'Khmer OS Siemreap', 'Khmer OS Battambang', 'Kantumruy Pro', Arial, sans-serif;
    color: #000;
    background: #fff;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .doc-title {
    font-family: 'Khmer OS Muol Light', 'Khmer OS Muol', 'Khmer OS Siemreap', sans-serif;
    font-size: 16pt;
    font-weight: 400;
    text-align: center;
    margin: 0 0 10px 0;
    padding: 4px 0;
    line-height: 1.6;
  }
  table {
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    font-size: 11pt;
  }
  th, td {
    border: 1px solid #000;
    padding: 5px 8px;
    vertical-align: middle;
    word-wrap: break-word;
    line-height: 1.5;
  }
  .header-row th {
    font-family: 'Khmer OS Muol Light', 'Khmer OS Muol', 'Khmer OS Siemreap', sans-serif;
    font-size: 10.5pt;
    font-weight: 400;
    text-align: center;
    padding: 7px 6px;
    background: #fff;
  }
  .col-no { width: 6%; text-align: center; }
  .col-prod { width: 44%; text-align: left; }
  .col-price { width: 22%; font-family: Arial, sans-serif; }
  .col-note { width: 28%; text-align: left; }
  .col-price {
    position: relative;
  }
  .cur-sym {
    float: left;
  }
  .cur-val {
    float: right;
  }
  .date-banner td {
    background: #FCE4D6;
    color: #FF0000;
    font-weight: 400;
    text-align: center;
    padding: 5px 8px;
  }
  .subtotal-row td {
    background: #CBEBF9;
    font-weight: 700;
  }
  .sub-label {
    text-align: center;
    color: #000;
  }
  .sub-val {
    color: #FF0000;
  }
  .grand-row td {
    background: #fff;
    font-weight: 700;
    font-size: 11.5pt;
    padding: 7px 8px;
  }
  .grand-val {
    color: #FF0000;
  }
  .sig-block {
    margin-top: 14px;
    width: 50%;
    margin-left: auto;
    text-align: center;
    font-size: 11pt;
    line-height: 1.9;
    page-break-inside: avoid;
  }
</style>
</head>
<body>
  <div class="doc-title">បញ្ជី រាយឈ្មោះទំនិញ និងសេវាកម្ម</div>
  <table>
    <colgroup>
      <col style="width: 6%;" />
      <col style="width: 44%;" />
      <col style="width: 22%;" />
      <col style="width: 28%;" />
    </colgroup>
    <thead>
      <tr class="header-row">
        <th>ល.រ</th>
        <th>ឈ្មោះទំនិញ</th>
        <th>តម្លៃ សរុប ($)</th>
        <th>ផ្សេងៗ</th>
      </tr>
    </thead>
    <tbody>
      ${rowsHtml}
      <tr class="grand-row">
        <td colspan="2" class="sub-label">សរុបរួម</td>
        <td class="col-price grand-val">${formatUsdCell(grandTotal)}</td>
        <td></td>
      </tr>
    </tbody>
  </table>
  <div class="sig-block">
    <div>ភ្នំពេញថ្ងៃទី............ខែ................ឆ្នាំ ${escapeHtml(khmerYear)}</div>
    <div>ហត្ថលេខាអ្នកធ្វើតារាង</div>
  </div>
</body>
</html>`;
}

function generateMonthPdfBuffer(monthData, options = {}) {
  return new Promise((resolve, reject) => {
    const browserPath = findChromiumBrowser();
    if (!browserPath) {
      return reject(new Error('Chrome or Edge is required on this PC to generate PDF files.'));
    }

    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pettycash-pdf-'));
    const htmlPath = path.join(tmpDir, 'report.html');
    const pdfPath = path.join(tmpDir, 'report.pdf');
    const html = buildReportHtml(monthData, options);
    fs.writeFileSync(htmlPath, html, 'utf8');

    const fileUrl = 'file:///' + htmlPath.replace(/\\/g, '/');
    const args = [
      '--headless=new',
      '--disable-gpu',
      '--no-sandbox',
      '--no-pdf-header-footer',
      `--print-to-pdf=${pdfPath}`,
      fileUrl
    ];

    execFile(browserPath, args, { timeout: 30000 }, (err) => {
      try {
        if (err || !fs.existsSync(pdfPath)) {
          return reject(err || new Error('Failed to render PDF'));
        }
        const buffer = fs.readFileSync(pdfPath);
        resolve(buffer);
      } finally {
        fs.rmSync(tmpDir, { recursive: true, force: true });
      }
    });
  });
}

module.exports = {
  buildReportHtml,
  generateMonthPdfBuffer
};

// Client-side Excel (.xlsx) and Printable PDF generator for GitHub Pages / static mobile hosting
(function (global) {
  const KHMER_DIGITS = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];
  const KHMER_MONTHS = [
    'មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា',
    'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'
  ];
  const SHORT_EN_MONTHS = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
  ];
  const THIN_BORDER = {
    top: { style: 'thin', color: { argb: 'FF000000' } },
    left: { style: 'thin', color: { argb: 'FF000000' } },
    bottom: { style: 'thin', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FF000000' } }
  };
  const USD_NUM_FMT = '"$ "* #,##0.00;("$ "* #,##0.00);"$ "* "-"??;_(@_)';

  function toKhmerDigits(val) {
    return String(val).replace(/\d/g, (d) => KHMER_DIGITS[Number(d)]);
  }

  function computeUsd(item, defaultRate) {
    const amount = Number(item.amount) || 0;
    if (item.currency === 'USD') {
      return Math.round(amount * 100) / 100;
    }
    const rate = Number(item.exchangeRate) || Number(defaultRate) || 4000;
    if (rate <= 0) return 0;
    return Math.round((amount / rate) * 100) / 100;
  }

  function applyRowBorder(row, colCount = 4) {
    for (let c = 1; c <= colCount; c++) {
      row.getCell(c).border = THIN_BORDER;
    }
  }

  async function downloadExcelClient(monthData, options = {}) {
    if (typeof global.ExcelJS === 'undefined') {
      throw new Error('ExcelJS library failed to load. Please check your internet connection.');
    }
    const { year, month, exchangeRate = 4000, days = {} } = monthData;
    const includeEmptyDays = Boolean(options.includeEmptyDays);
    const khmerMonth = KHMER_MONTHS[month - 1];
    const khmerYear = toKhmerDigits(year);
    const sheetName = `${SHORT_EN_MONTHS[month - 1]} ${year}`;

    const workbook = new global.ExcelJS.Workbook();
    workbook.creator = 'Petty Cash Quick Input';
    workbook.modified = new Date();

    const worksheet = workbook.addWorksheet(sheetName, {
      views: [{ showGridLines: true }]
    });

    worksheet.pageSetup = {
      paperSize: 9,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
      printTitlesRow: '1:2',
      margins: {
        left: 0.55,
        right: 0.55,
        top: 0.6,
        bottom: 0.6,
        header: 0.25,
        footer: 0.25
      }
    };
    worksheet.views = [{ state: 'frozen', ySplit: 2, showGridLines: true }];

    worksheet.columns = [
      { key: 'no', width: 6 },
      { key: 'product', width: 42 },
      { key: 'price', width: 20 },
      { key: 'note', width: 26 }
    ];

    // Row 1: Title (no border)
    const titleRow = worksheet.addRow(['បញ្ជី រាយឈ្មោះទំនិញ និងសេវាកម្ម', '', '', '']);
    worksheet.mergeCells('A1:D1');
    titleRow.height = 42;
    const titleCell = titleRow.getCell(1);
    titleCell.font = { name: 'Khmer OS Muol Light', size: 16, bold: false, color: { argb: 'FF000000' } };
    titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

    // Row 2: Headers
    const headerRow = worksheet.addRow(['ល.រ', 'ឈ្មោះទំនិញ', 'តម្លៃ សរុប ($)', 'ផ្សេងៗ']);
    headerRow.height = 28;
    for (let c = 1; c <= 4; c++) {
      const cell = headerRow.getCell(c);
      cell.font = { name: 'Khmer OS Muol Light', size: 10.5, bold: false, color: { argb: 'FF000000' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
    applyRowBorder(headerRow, 4);

    const daysInMonth = new Date(year, month, 0).getDate();
    let itemIndex = 0;
    const subtotalCells = [];
    let grandTotal = 0;

    for (let d = 1; d <= daysInMonth; d++) {
      const dayKey = String(d).padStart(2, '0');
      const items = Array.isArray(days[dayKey])
        ? days[dayKey].filter((it) => it && (it.product || Number(it.amount)))
        : [];

      if (items.length === 0 && !includeEmptyDays) continue;

      const khmerDay = toKhmerDigits(dayKey);
      const bannerRow = worksheet.addRow([`ថ្ងៃទី ${khmerDay} ខែ ${khmerMonth} ឆ្នាំ ${khmerYear}`, '', '', '']);
      const bannerRowNum = bannerRow.number;
      worksheet.mergeCells(`A${bannerRowNum}:D${bannerRowNum}`);
      bannerRow.height = 24;
      for (let c = 1; c <= 4; c++) {
        bannerRow.getCell(c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFCE4D6' }
        };
      }
      const bannerCell = bannerRow.getCell(1);
      bannerCell.font = { name: 'Khmer OS Siemreap', size: 11, bold: false, color: { argb: 'FFFF0000' } };
      bannerCell.alignment = { horizontal: 'center', vertical: 'middle' };
      applyRowBorder(bannerRow, 4);

      const firstItemRowNum = bannerRowNum + 1;
      let dailyTotal = 0;

      if (items.length === 0) {
        const emptyRow = worksheet.addRow(['', '', 0, '']);
        emptyRow.height = 22;
        emptyRow.getCell(3).numFmt = USD_NUM_FMT;
        applyRowBorder(emptyRow, 4);
      } else {
        for (const item of items) {
          itemIndex += 1;
          const usd = computeUsd(item, exchangeRate);
          dailyTotal = Math.round((dailyTotal + usd) * 100) / 100;

          const itemRow = worksheet.addRow([itemIndex, item.product || '', usd, item.note || '']);
          itemRow.height = 23;

          itemRow.getCell(1).font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
          itemRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

          itemRow.getCell(2).font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
          itemRow.getCell(2).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

          itemRow.getCell(3).font = { name: 'Arial', size: 11, color: { argb: 'FF000000' } };
          itemRow.getCell(3).numFmt = USD_NUM_FMT;
          itemRow.getCell(3).alignment = { vertical: 'middle' };

          itemRow.getCell(4).font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
          itemRow.getCell(4).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

          applyRowBorder(itemRow, 4);
        }
      }

      const lastItemRowNum = worksheet.lastRow.number;
      const subRow = worksheet.addRow(['សរុប', '', null, '']);
      const subRowNum = subRow.number;
      worksheet.mergeCells(`A${subRowNum}:B${subRowNum}`);
      subRow.height = 23;
      for (let c = 1; c <= 4; c++) {
        subRow.getCell(c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFCBEBF9' }
        };
      }
      subRow.getCell(1).font = { name: 'Khmer OS Siemreap', size: 11, bold: true, color: { argb: 'FF000000' } };
      subRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

      const subVal = subRow.getCell(3);
      subVal.value = { formula: `SUM(C${firstItemRowNum}:C${lastItemRowNum})`, result: dailyTotal };
      subVal.font = { name: 'Arial', size: 11, bold: true, color: { argb: 'FFFF0000' } };
      subVal.numFmt = USD_NUM_FMT;
      subVal.alignment = { vertical: 'middle' };
      applyRowBorder(subRow, 4);

      subtotalCells.push(`C${subRowNum}`);
      grandTotal = Math.round((grandTotal + dailyTotal) * 100) / 100;
    }

    // Grand Total
    const grandRow = worksheet.addRow(['សរុបរួម', '', null, '']);
    const grandRowNum = grandRow.number;
    worksheet.mergeCells(`A${grandRowNum}:B${grandRowNum}`);
    grandRow.height = 28;
    grandRow.getCell(1).font = { name: 'Khmer OS Siemreap', size: 12, bold: true, color: { argb: 'FF000000' } };
    grandRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

    const grandVal = grandRow.getCell(3);
    grandVal.value = subtotalCells.length > 0
      ? { formula: `SUM(${subtotalCells.join(',')})`, result: grandTotal }
      : 0;
    grandVal.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFF0000' } };
    grandVal.numFmt = USD_NUM_FMT;
    grandVal.alignment = { vertical: 'middle' };
    applyRowBorder(grandRow, 4);

    // Signature block
    const spacerRow = worksheet.addRow(['', '', '', '']);
    spacerRow.height = 12;

    const sigDateRow = worksheet.addRow(['', '', `ភ្នំពេញថ្ងៃទី............ខែ................ឆ្នាំ ${khmerYear}`, '']);
    worksheet.mergeCells(`C${sigDateRow.number}:D${sigDateRow.number}`);
    sigDateRow.height = 24;
    sigDateRow.getCell(3).font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
    sigDateRow.getCell(3).alignment = { horizontal: 'center', vertical: 'middle' };

    const sigTitleRow = worksheet.addRow(['', '', 'ហត្ថលេខាអ្នកធ្វើតារាង', '']);
    worksheet.mergeCells(`C${sigTitleRow.number}:D${sigTitleRow.number}`);
    sigTitleRow.height = 24;
    sigTitleRow.getCell(3).font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
    sigTitleRow.getCell(3).alignment = { horizontal: 'center', vertical: 'middle' };

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const mm = String(month).padStart(2, '0');
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Petty_Cash_${year}-${mm}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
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
    if (num === 0) return '<span class="cur-sym">$</span><span class="cur-val">-</span>';
    const f = num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return `<span class="cur-sym">$</span><span class="cur-val">${f}</span>`;
  }

  function buildReportInnerHtml(monthData, options = {}) {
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
      rowsHtml += `<tr class="date-banner"><td colspan="4">ថ្ងៃទី ${khmerDay} ខែ ${khmerMonth} ឆ្នាំ ${khmerYear}</td></tr>`;

      let dailyTotal = 0;
      if (items.length === 0) {
        rowsHtml += `<tr><td class="col-no"></td><td class="col-prod"></td><td class="col-price">${formatUsdCell(0)}</td><td class="col-note"></td></tr>`;
      } else {
        for (const item of items) {
          itemIndex += 1;
          const usd = computeUsd(item, exchangeRate);
          dailyTotal = Math.round((dailyTotal + usd) * 100) / 100;
          rowsHtml += `<tr>
            <td class="col-no">${itemIndex}</td>
            <td class="col-prod">${escapeHtml(item.product || '')}</td>
            <td class="col-price">${formatUsdCell(usd)}</td>
            <td class="col-note">${escapeHtml(item.note || '')}</td>
          </tr>`;
        }
      }
      grandTotal = Math.round((grandTotal + dailyTotal) * 100) / 100;
      rowsHtml += `<tr class="subtotal-row">
        <td colspan="2" class="sub-label">សរុប</td>
        <td class="col-price sub-val">${formatUsdCell(dailyTotal)}</td>
        <td></td>
      </tr>`;
    }

    return `
<div class="pdf-report-root">
  <style>
    .pdf-report-root {
      font-family: 'Khmer OS Siemreap', 'Siemreap', 'Khmer Sangam MN', Arial, sans-serif;
      color: #000000;
      background: #ffffff;
      width: 100%;
      box-sizing: border-box;
    }
    .pdf-report-root * { box-sizing: border-box; }
    .pdf-report-root .doc-title {
      font-family: 'Khmer OS Muol Light', 'Moul', sans-serif;
      font-size: 16pt;
      font-weight: 400;
      text-align: center;
      margin: 0 0 12px 0;
      padding: 4px 0;
      line-height: 1.65;
      color: #000000;
    }
    .pdf-report-root table {
      width: 100%;
      border-collapse: collapse;
      table-layout: fixed;
      font-size: 10.5pt;
    }
    .pdf-report-root th,
    .pdf-report-root td {
      border: 1px solid #000000;
      padding: 5px 8px;
      vertical-align: middle;
      line-height: 1.55;
      word-wrap: break-word;
    }
    .pdf-report-root .header-row th {
      font-family: 'Khmer OS Muol Light', 'Moul', sans-serif;
      font-size: 10pt;
      font-weight: 400;
      text-align: center;
      padding: 7px 6px;
      background: #ffffff;
      color: #000000;
    }
    .pdf-report-root .col-no { text-align: center; }
    .pdf-report-root .col-prod { text-align: left; }
    .pdf-report-root .col-price { font-family: Arial, sans-serif; }
    .pdf-report-root .col-note { text-align: left; }
    .pdf-report-root .cur-sym { float: left; }
    .pdf-report-root .cur-val { float: right; }
    .pdf-report-root .date-banner td {
      background: #FCE4D6;
      color: #FF0000;
      text-align: center;
      padding: 5px 8px;
    }
    .pdf-report-root .subtotal-row td {
      background: #CBEBF9;
      font-weight: 700;
    }
    .pdf-report-root .sub-label { text-align: center; color: #000000; }
    .pdf-report-root .sub-val,
    .pdf-report-root .grand-val { color: #FF0000; }
    .pdf-report-root .grand-row td {
      background: #ffffff;
      font-weight: 700;
      font-size: 11pt;
      padding: 7px 8px;
    }
    .pdf-report-root .sig-block {
      margin-top: 16px;
      width: 52%;
      margin-left: auto;
      text-align: center;
      font-size: 10.5pt;
      line-height: 1.9;
      page-break-inside: avoid;
      color: #000000;
    }
  </style>
  <div class="doc-title">បញ្ជី រាយឈ្មោះទំនិញ និងសេវាកម្ម</div>
  <table>
    <colgroup>
      <col style="width: 7%;" /><col style="width: 44%;" />
      <col style="width: 23%;" /><col style="width: 26%;" />
    </colgroup>
    <thead>
      <tr class="header-row">
        <th>ល.រ</th><th>ឈ្មោះទំនិញ</th><th>តម្លៃ សរុប ($)</th><th>ផ្សេងៗ</th>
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
    <div>ភ្នំពេញថ្ងៃទី............ខែ................ឆ្នាំ ${khmerYear}</div>
    <div>ហត្ថលេខាអ្នកធ្វើតារាង</div>
  </div>
</div>`;
  }

  function buildReportHtmlClient(monthData, options = {}) {
    const { year, month } = monthData;
    return `<!DOCTYPE html>
<html lang="km">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Petty_Cash_${year}-${String(month).padStart(2, '0')}</title>
<link href="https://fonts.googleapis.com/css2?family=Moul&family=Siemreap&display=swap" rel="stylesheet" />
<style>
  @page { size: A4 portrait; margin: 15mm 14mm; }
  body {
    margin: 0;
    padding: 18px 16px;
    background: #fff;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  @media print { body { padding: 0; } }
</style>
</head>
<body>${buildReportInnerHtml(monthData, options)}</body>
</html>`;
  }

  async function downloadPdfClient(monthData, options = {}, filename = 'Petty_Cash.pdf') {
    if (typeof global.htmlToImage === 'undefined' || !global.jspdf || !global.jspdf.jsPDF) {
      throw new Error('PDF libraries are still loading. Please try again in a second.');
    }
    if (document.fonts && document.fonts.ready) {
      await document.fonts.ready;
    }

    // Render in an A4-proportioned container using SVG foreignObject (html-to-image)
    // so the browser's native Khmer shaping (CoreText / HarfBuzz) stays 100% intact!
    const host = document.createElement('div');
    host.style.position = 'fixed';
    host.style.left = '-10000px';
    host.style.top = '0';
    host.style.width = '720px';
    host.style.padding = '4px';
    host.style.background = '#ffffff';
    host.style.zIndex = '-1';
    host.innerHTML = buildReportInnerHtml(monthData, options);
    document.body.appendChild(host);

    const target = host.querySelector('.pdf-report-root');

    try {
      // iOS Safari needs a tiny settle frame + warm-up pass for embedded web fonts
      await new Promise((r) => setTimeout(r, 80));
      let dataUrl;
      try {
        // Warm-up call ensures fonts are painted in Safari foreignObject
        await global.htmlToImage.toPng(target, {
          pixelRatio: 2,
          backgroundColor: '#ffffff',
          cacheBust: true
        });
        dataUrl = await global.htmlToImage.toPng(target, {
          pixelRatio: 2,
          backgroundColor: '#ffffff',
          cacheBust: true
        });
      } catch {
        // Fallback without external font embedding if CORS blocks a font sheet
        dataUrl = await global.htmlToImage.toPng(target, {
          pixelRatio: 2,
          backgroundColor: '#ffffff',
          skipFonts: true
        });
      }

      const img = new Image();
      await new Promise((resolve, reject) => {
        img.onload = resolve;
        img.onerror = reject;
        img.src = dataUrl;
      });

      const { jsPDF } = global.jspdf;
      const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      const pageWidth = 210;
      const pageHeight = 297;
      const marginX = 13;
      const marginY = 14;
      const usableW = pageWidth - marginX * 2;
      const usableH = pageHeight - marginY * 2;

      const totalImgH = (img.height * usableW) / img.width;

      if (totalImgH <= usableH) {
        pdf.addImage(dataUrl, 'PNG', marginX, marginY, usableW, totalImgH, undefined, 'FAST');
      } else {
        // Slice cleanly across multiple A4 pages when the month has many items
        const pxPerMm = img.width / usableW;
        const sliceHeightPx = Math.floor(usableH * pxPerMm);
        let offsetPx = 0;
        let pageIdx = 0;

        while (offsetPx < img.height) {
          const curSliceH = Math.min(sliceHeightPx, img.height - offsetPx);
          const sliceCanvas = document.createElement('canvas');
          sliceCanvas.width = img.width;
          sliceCanvas.height = curSliceH;
          const ctx = sliceCanvas.getContext('2d');
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
          ctx.drawImage(img, 0, offsetPx, img.width, curSliceH, 0, 0, img.width, curSliceH);

          const sliceUrl = sliceCanvas.toDataURL('image/png');
          const sliceHmm = curSliceH / pxPerMm;
          if (pageIdx > 0) pdf.addPage();
          pdf.addImage(sliceUrl, 'PNG', marginX, marginY, usableW, sliceHmm, undefined, 'FAST');

          offsetPx += curSliceH;
          pageIdx += 1;
        }
      }

      pdf.save(filename);
    } finally {
      host.remove();
    }
  }

  global.ClientExport = {
    downloadExcelClient,
    buildReportHtmlClient,
    downloadPdfClient
  };
})(window);

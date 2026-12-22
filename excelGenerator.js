const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const KHMER_DIGITS = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];

const KHMER_MONTHS = [
  'មករា',     // 1 - January
  'កុម្ភៈ',    // 2 - February
  'មីនា',     // 3 - March
  'មេសា',     // 4 - April
  'ឧសភា',     // 5 - May
  'មិថុនា',    // 6 - June
  'កក្កដា',    // 7 - July
  'សីហា',     // 8 - August
  'កញ្ញា',    // 9 - September
  'តុលា',     // 10 - October
  'វិច្ឆិកា',   // 11 - November
  'ធ្នូ'       // 12 - December
];

const SHORT_EN_MONTHS = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
];

function toKhmerDigits(value) {
  return String(value).replace(/\d/g, (d) => KHMER_DIGITS[Number(d)]);
}

function getSheetName(year, month) {
  return `${SHORT_EN_MONTHS[month - 1]} ${year}`;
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

const THIN_BORDER = {
  top: { style: 'thin', color: { argb: 'FF000000' } },
  left: { style: 'thin', color: { argb: 'FF000000' } },
  bottom: { style: 'thin', color: { argb: 'FF000000' } },
  right: { style: 'thin', color: { argb: 'FF000000' } }
};

const USD_NUM_FMT = '"$ "* #,##0.00;("$ "* #,##0.00);"$ "* "-"??;_(@_)';

function applyRowBorder(row, colCount = 4) {
  for (let c = 1; c <= colCount; c++) {
    row.getCell(c).border = THIN_BORDER;
  }
}

function populateMonthWorksheet(worksheet, monthData, options = {}) {
  const { year, month, exchangeRate = 4000, days = {} } = monthData;
  const includeEmptyDays = Boolean(options.includeEmptyDays);
  const khmerMonth = KHMER_MONTHS[month - 1];
  const khmerYear = toKhmerDigits(year);

  // Page setup for clean A4 Portrait printing matching user's format
  worksheet.pageSetup = {
    paperSize: 9, // A4
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    printTitlesRow: '1:2', // Repeat title & headers on every printed page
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

  // Column widths matching the screenshot proportions
  worksheet.columns = [
    { key: 'no', width: 6 },
    { key: 'product', width: 42 },
    { key: 'price', width: 20 },
    { key: 'note', width: 26 }
  ];

  // Row 1: Title (NO border around title, matching user's print format)
  const titleRow = worksheet.addRow(['បញ្ជី រាយឈ្មោះទំនិញ និងសេវាកម្ម', '', '', '']);
  worksheet.mergeCells('A1:D1');
  titleRow.height = 42;
  const titleCell = titleRow.getCell(1);
  titleCell.font = { name: 'Khmer OS Muol Light', size: 16, bold: false, color: { argb: 'FF000000' } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  // Row 2: Column Headers (bordered table starts here, Khmer OS Muol Light)
  const headerRow = worksheet.addRow(['ល.រ', 'ឈ្មោះទំនិញ', 'តម្លៃ សរុប ($)', 'ផ្សេងៗ']);
  headerRow.height = 28;
  for (let c = 1; c <= 4; c++) {
    const cell = headerRow.getCell(c);
    cell.font = { name: 'Khmer OS Muol Light', size: 10.5, bold: false, color: { argb: 'FF000000' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  applyRowBorder(headerRow, 4);

  // Determine days to render
  const daysInMonth = new Date(year, month, 0).getDate();
  let itemIndex = 0;
  const subtotalCells = [];
  let grandTotal = 0;

  for (let d = 1; d <= daysInMonth; d++) {
    const dayKey = String(d).padStart(2, '0');
    const items = Array.isArray(days[dayKey]) ? days[dayKey].filter((it) => it && (it.product || Number(it.amount))) : [];

    if (items.length === 0 && !includeEmptyDays) {
      continue;
    }

    // Date Banner Row
    const khmerDay = toKhmerDigits(dayKey);
    const dateBannerText = `ថ្ងៃទី ${khmerDay} ខែ ${khmerMonth} ឆ្នាំ ${khmerYear}`;
    const bannerRow = worksheet.addRow([dateBannerText, '', '', '']);
    const bannerRowNum = bannerRow.number;
    worksheet.mergeCells(`A${bannerRowNum}:D${bannerRowNum}`);
    bannerRow.height = 24;
    for (let c = 1; c <= 4; c++) {
      const cell = bannerRow.getCell(c);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFFCE4D6' } // Soft peach matching screenshot
      };
    }
    const bannerCell = bannerRow.getCell(1);
    bannerCell.font = { name: 'Khmer OS Siemreap', size: 11, bold: false, color: { argb: 'FFFF0000' } };
    bannerCell.alignment = { horizontal: 'center', vertical: 'middle' };
    applyRowBorder(bannerRow, 4);

    // Item Rows
    const firstItemRowNum = bannerRowNum + 1;
    let dailyTotal = 0;

    if (items.length === 0) {
      // Empty placeholder row when includeEmptyDays is true
      const emptyRow = worksheet.addRow(['', '', 0, '']);
      emptyRow.height = 22;
      emptyRow.getCell(3).numFmt = USD_NUM_FMT;
      applyRowBorder(emptyRow, 4);
    } else {
      for (const item of items) {
        itemIndex += 1;
        const usd = computeUsd(item, exchangeRate);
        dailyTotal = Math.round((dailyTotal + usd) * 100) / 100;

        const itemRow = worksheet.addRow([
          itemIndex,
          item.product || '',
          usd,
          item.note || ''
        ]);
        itemRow.height = 23;

        const cNo = itemRow.getCell(1);
        cNo.font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
        cNo.alignment = { horizontal: 'center', vertical: 'middle' };

        const cProd = itemRow.getCell(2);
        cProd.font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
        cProd.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

        const cPrice = itemRow.getCell(3);
        cPrice.font = { name: 'Arial', size: 11, color: { argb: 'FF000000' } };
        cPrice.numFmt = USD_NUM_FMT;
        cPrice.alignment = { vertical: 'middle' };

        const cNote = itemRow.getCell(4);
        cNote.font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
        cNote.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

        applyRowBorder(itemRow, 4);
      }
    }

    const lastItemRowNum = worksheet.lastRow.number;

    // Daily Subtotal Row
    const subRow = worksheet.addRow(['សរុប', '', null, '']);
    const subRowNum = subRow.number;
    worksheet.mergeCells(`A${subRowNum}:B${subRowNum}`);
    subRow.height = 23;

    for (let c = 1; c <= 4; c++) {
      subRow.getCell(c).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFCBEBF9' } // Light sky blue matching screenshot
      };
    }

    const subLabel = subRow.getCell(1);
    subLabel.font = { name: 'Khmer OS Siemreap', size: 11, bold: true, color: { argb: 'FF000000' } };
    subLabel.alignment = { horizontal: 'center', vertical: 'middle' };

    const subVal = subRow.getCell(3);
    subVal.value = {
      formula: `SUM(C${firstItemRowNum}:C${lastItemRowNum})`,
      result: dailyTotal
    };
    subVal.font = { name: 'Arial', size: 11, bold: true, color: { argb: 'FFFF0000' } };
    subVal.numFmt = USD_NUM_FMT;
    subVal.alignment = { vertical: 'middle' };

    applyRowBorder(subRow, 4);

    subtotalCells.push(`C${subRowNum}`);
    grandTotal = Math.round((grandTotal + dailyTotal) * 100) / 100;
  }

  // Grand Total Row (សរុបរួម)
  const grandRow = worksheet.addRow(['សរុបរួម', '', null, '']);
  const grandRowNum = grandRow.number;
  worksheet.mergeCells(`A${grandRowNum}:B${grandRowNum}`);
  grandRow.height = 28;

  const grandLabel = grandRow.getCell(1);
  grandLabel.font = { name: 'Khmer OS Siemreap', size: 12, bold: true, color: { argb: 'FF000000' } };
  grandLabel.alignment = { horizontal: 'center', vertical: 'middle' };

  const grandVal = grandRow.getCell(3);
  if (subtotalCells.length > 0) {
    grandVal.value = {
      formula: `SUM(${subtotalCells.join(',')})`,
      result: grandTotal
    };
  } else {
    grandVal.value = 0;
  }
  grandVal.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFF0000' } };
  grandVal.numFmt = USD_NUM_FMT;
  grandVal.alignment = { vertical: 'middle' };

  applyRowBorder(grandRow, 4);

  // Spacer + Signature Block (matching bottom screenshot)
  const spacerRow = worksheet.addRow(['', '', '', '']);
  spacerRow.height = 12;

  const sigDateRow = worksheet.addRow(['', '', `ភ្នំពេញថ្ងៃទី............ខែ................ឆ្នាំ ${khmerYear}`, '']);
  const sigDateRowNum = sigDateRow.number;
  worksheet.mergeCells(`C${sigDateRowNum}:D${sigDateRowNum}`);
  sigDateRow.height = 24;
  const sigDateCell = sigDateRow.getCell(3);
  sigDateCell.font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
  sigDateCell.alignment = { horizontal: 'center', vertical: 'middle' };

  const sigTitleRow = worksheet.addRow(['', '', 'ហត្ថលេខាអ្នកធ្វើតារាង', '']);
  const sigTitleRowNum = sigTitleRow.number;
  worksheet.mergeCells(`C${sigTitleRowNum}:D${sigTitleRowNum}`);
  sigTitleRow.height = 24;
  const sigTitleCell = sigTitleRow.getCell(3);
  sigTitleCell.font = { name: 'Khmer OS Siemreap', size: 11, color: { argb: 'FF000000' } };
  sigTitleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  return {
    itemCount: itemIndex,
    grandTotal
  };
}

function resolveTargetExcelPath(monthData, settings, outputDir) {
  const { year, month } = monthData;
  const mode = settings.excelMode || 'yearly';

  if (settings.customExcelPath && settings.customExcelPath.trim()) {
    return path.resolve(settings.customExcelPath.trim());
  }

  if (mode === 'monthly') {
    const mm = String(month).padStart(2, '0');
    return path.join(outputDir, `Petty_Cash_${year}-${mm}.xlsx`);
  }

  return path.join(outputDir, `Petty_Cash_${year}.xlsx`);
}

async function syncMonthToExcel(monthData, settings, outputDir) {
  const targetPath = resolveTargetExcelPath(monthData, settings, outputDir);
  const targetDir = path.dirname(targetPath);
  fs.mkdirSync(targetDir, { recursive: true });

  const sheetName = getSheetName(monthData.year, monthData.month);
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Petty Cash Quick Input';
  workbook.modified = new Date();

  const mode = settings.excelMode || 'yearly';
  const preserveOtherSheets = mode === 'yearly' || Boolean(settings.customExcelPath && settings.customExcelPath.trim());

  if (preserveOtherSheets && fs.existsSync(targetPath)) {
    try {
      await workbook.xlsx.readFile(targetPath);
    } catch (err) {
      if (err.code === 'EBUSY' || err.code === 'EPERM') {
        const lockErr = new Error('Excel file is currently open. Please close Microsoft Excel and try again.');
        lockErr.code = 'FILE_LOCKED';
        lockErr.targetPath = targetPath;
        throw lockErr;
      }
      throw err;
    }

    const existing = workbook.getWorksheet(sheetName);
    if (existing) {
      workbook.removeWorksheet(existing.id);
    }
  }

  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ showGridLines: true }]
  });

  const stats = populateMonthWorksheet(worksheet, monthData, {
    includeEmptyDays: settings.includeEmptyDays
  });

  try {
    await workbook.xlsx.writeFile(targetPath);
  } catch (err) {
    if (err.code === 'EBUSY' || err.code === 'EPERM') {
      const lockErr = new Error('Excel file is currently open. Please close Microsoft Excel and try again.');
      lockErr.code = 'FILE_LOCKED';
      lockErr.targetPath = targetPath;
      throw lockErr;
    }
    throw err;
  }

  return {
    targetPath,
    sheetName,
    ...stats
  };
}

async function buildMonthBuffer(monthData, settings) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Petty Cash Quick Input';
  workbook.modified = new Date();

  const sheetName = getSheetName(monthData.year, monthData.month);
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ showGridLines: true }]
  });

  populateMonthWorksheet(worksheet, monthData, {
    includeEmptyDays: settings.includeEmptyDays
  });

  return workbook.xlsx.writeBuffer();
}

module.exports = {
  KHMER_MONTHS,
  SHORT_EN_MONTHS,
  toKhmerDigits,
  getSheetName,
  computeUsd,
  resolveTargetExcelPath,
  syncMonthToExcel,
  buildMonthBuffer
};

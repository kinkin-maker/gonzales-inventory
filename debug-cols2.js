const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

async function test() {
  // Test: ALL columns in sheet.columns, including beyond first few
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('TEST');

  // Define ALL 9 columns upfront
  sheet.columns = [
    { width: 12, customWidth: true },
    { width: 16, customWidth: true },
    { width: 38, customWidth: true },
    { width: 16, customWidth: true },
    { width: 10, customWidth: true },
    { width: 12, customWidth: true },
    { width: 12, customWidth: true },
    { width: 12, customWidth: true },
    { width: 24, customWidth: true }
  ];

  sheet.addRow(['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']);

  // Set freeze panes AFTER adding row
  sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }];

  const testFile = path.join(__dirname, 'test-all-cols.xlsx');
  await wb.xlsx.writeFile(testFile);

  const zip = new AdmZip(testFile);
  const xml = zip.readAsText('xl/worksheets/sheet1.xml');

  const colsMatch = xml.match(/<cols>[\s\S]*?<\/cols>/);
  console.log('COLS:', colsMatch ? colsMatch[0] : 'MISSING');

  const viewMatch = xml.match(/<sheetView[^>]*>/);
  console.log('SHEETVIEW:', viewMatch ? viewMatch[0] : 'MISSING');

  fs.unlinkSync(testFile);
}

test().catch(console.error);
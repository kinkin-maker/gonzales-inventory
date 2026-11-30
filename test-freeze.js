const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

const wb = new ExcelJS.Workbook();
const sheet = wb.addWorksheet('TEST');
sheet.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];
sheet.addRow(['A', 'B', 'C']);
// Try setting views at the END with more properties
sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2', tabSelected: true, showGridLines: true }];

const testFile = path.join(__dirname, 'test-end.xlsx');
wb.xlsx.writeFile(testFile).then(() => {
  const zip = new AdmZip(testFile);
  const xml = zip.readAsText('xl/worksheets/sheet1.xml');
  const viewMatch = xml.match(/<sheetView[^>]*>/);
  console.log('SHEETVIEW:', viewMatch ? viewMatch[0] : 'MISSING');
  fs.unlinkSync(testFile);
});
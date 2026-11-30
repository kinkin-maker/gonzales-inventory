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

const testFile = path.join(__dirname, 'test-cols.xlsx');
wb.xlsx.writeFile(testFile).then(() => {
  const zip = new AdmZip(testFile);
  const xml = zip.readAsText('xl/worksheets/sheet1.xml');
  const colsMatch = xml.match(/<cols>[\s\S]*?<\/cols>/);
  console.log('COLS:', colsMatch ? colsMatch[0] : 'MISSING');
  fs.unlinkSync(testFile);
});
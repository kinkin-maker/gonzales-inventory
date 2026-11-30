const ExcelJS = require('exceljs');

const wb = new ExcelJS.Workbook();
const sheet = wb.addWorksheet('TEST');
sheet.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];
sheet.addRow(['A', 'B', 'C']);
// Try the CORRECT way: set view on sheet after all data, with proper properties
sheet.views = [{
  state: 'frozen',
  xSplit: 0,
  ySplit: 1,
  topLeftCell: 'A2',
  activeCell: 'A2',
  showGridLines: true,
  showRowColHeaders: true
}];

wb.xlsx.writeFile('data/test-exceljs-freeze.xlsx').then(() => {
  const wb2 = new ExcelJS.Workbook();
  wb2.xlsx.readFile('data/test-exceljs-freeze.xlsx').then(() => {
    const s = wb2.getWorksheet('TEST');
    console.log('Views:', JSON.stringify(s.views));
  });
});
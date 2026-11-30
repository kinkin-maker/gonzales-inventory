const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

const file = path.join(__dirname, 'data', 'GonzalesInventory.xlsx');
const zip = new AdmZip(file);
const sheets = ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet4.xml', 'xl/worksheets/sheet5.xml', 'xl/worksheets/sheet6.xml'];

for (const sheet of sheets) {
  if (zip.getEntry(sheet)) {
    const xml = zip.readAsText(sheet);
    console.log('===', sheet, '===');
    const colsMatch = xml.match(/<cols>[\s\S]*?<\/cols>/);
    console.log('COLS:', colsMatch ? colsMatch[0] : 'MISSING');
    const viewMatch = xml.match(/<sheetViews>[\s\S]*?<\/sheetViews>/);
    console.log('SHEETVIEWS:', viewMatch ? viewMatch[0] : 'MISSING');
    console.log('');
  }
}
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

// Test 1: columns set before any rows
console.log('=== Test 1: columns before rows ===');
const wb1 = new ExcelJS.Workbook();
const s1 = wb1.addWorksheet('TEST1');
s1.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];
s1.addRow(['A', 'B', 'C']);

const f1 = path.join(__dirname, 'test1.xlsx');
wb1.xlsx.writeFile(f1).then(() => {
  const zip1 = new AdmZip(f1);
  const xml1 = zip1.readAsText('xl/worksheets/sheet1.xml');
  const c1 = xml1.match(/<cols>[\s\S]*?<\/cols>/);
  console.log('Test 1 COLS:', c1 ? c1[0] : 'MISSING');
  fs.unlinkSync(f1);

  // Test 2: getColumn after addRow
  console.log('\n=== Test 2: getColumn after rows ===');
  const wb2 = new ExcelJS.Workbook();
  const s2 = wb2.addWorksheet('TEST2');
  s2.addRow(['A', 'B', 'C']);
  s2.getColumn(1).width = 12; s2.getColumn(1).customWidth = true;
  s2.getColumn(2).width = 16; s2.getColumn(2).customWidth = true;
  s2.getColumn(3).width = 38; s2.getColumn(3).customWidth = true;

  const f2 = path.join(__dirname, 'test2.xlsx');
  wb2.xlsx.writeFile(f2).then(() => {
    const zip2 = new AdmZip(f2);
    const xml2 = zip2.readAsText('xl/worksheets/sheet1.xml');
    const c2 = xml2.match(/<cols>[\s\S]*?<\/cols>/);
    console.log('Test 2 COLS:', c2 ? c2[0] : 'MISSING');
    fs.unlinkSync(f2);

    // Test 3: columns set, then addRow, then modify columns
    console.log('\n=== Test 3: columns before rows, then modify ===');
    const wb3 = new ExcelJS.Workbook();
    const s3 = wb3.addWorksheet('TEST3');
    s3.columns = [
      { width: 12, customWidth: true },
      { width: 16, customWidth: true }
    ];
    s3.addRow(['A', 'B']);
    s3.getColumn(1).width = 20; s3.getColumn(1).customWidth = true;

    const f3 = path.join(__dirname, 'test3.xlsx');
    wb3.xlsx.writeFile(f3).then(() => {
      const zip3 = new AdmZip(f3);
      const xml3 = zip3.readAsText('xl/worksheets/sheet1.xml');
      const c3 = xml3.match(/<cols>[\s\S]*?<\/cols>/);
      console.log('Test 3 COLS:', c3 ? c3[0] : 'MISSING');
      fs.unlinkSync(f3);
    });
  });
});
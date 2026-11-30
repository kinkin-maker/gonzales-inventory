const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const AdmZip = require('adm-zip');

// Create a simple test workbook
const wb = new ExcelJS.Workbook();

// Test 1: Set columns before adding rows
const sheet1 = wb.addWorksheet('Test1');
sheet1.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];
sheet1.addRow(['A', 'B', 'C']);
sheet1.addRow([1, 2, 3]);

// Test 2: Set columns after adding rows
const sheet2 = wb.addWorksheet('Test2');
sheet2.addRow(['A', 'B', 'C']);
sheet2.addRow([1, 2, 3]);
sheet2.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];

// Test 3: Use column property (alternative API)
const sheet3 = wb.addWorksheet('Test3');
sheet3.getColumn(1).width = 12;
sheet3.getColumn(2).width = 16;
sheet3.getColumn(3).width = 38;
sheet3.addRow(['A', 'B', 'C']);
sheet3.addRow([1, 2, 3]);

// Test 4: Set columns with key property
const sheet4 = wb.addWorksheet('Test4');
sheet4.columns = [
  { key: 'a', width: 12 },
  { key: 'b', width: 16 },
  { key: 'c', width: 38 }
];
sheet4.addRow({ a: 'A', b: 'B', c: 'C' });
sheet4.addRow({ a: 1, b: 2, c: 3 });

const outputPath = path.join(__dirname, 'test_columns.xlsx');
wb.xlsx.writeFile(outputPath).then(() => {
  console.log('Test workbook saved to:', outputPath);

  // Unzip and inspect the XML
  const zip = new AdmZip(outputPath);
  const entries = zip.getEntries();

  console.log('\n=== ZIP Contents ===');
  entries.forEach(entry => {
    console.log(entry.entryName);
  });

  // Look at sheet XML files
  entries.forEach(entry => {
    if (entry.entryName.startsWith('xl/worksheets/sheet') && entry.entryName.endsWith('.xml')) {
      const xml = entry.getData().toString('utf8');
      console.log('\n=== ' + entry.entryName + ' ===');
      console.log(xml);
    }
  });

  // Also check the workbook.xml for sheet definitions
  const workbookXml = zip.readAsText('xl/workbook.xml');
  console.log('\n=== xl/workbook.xml ===');
  console.log(workbookXml);

}).catch(err => {
  console.error('Error:', err);
});
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');

// Test 1: Try with workbook.views
const wb1 = new ExcelJS.Workbook();
const s1 = wb1.addWorksheet('TEST1');
s1.columns = [
  { width: 12, customWidth: true },
  { width: 16, customWidth: true },
  { width: 38, customWidth: true }
];
s1.addRow(['A', 'B', 'C']);
s1.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }];
// Also set workbook view
wb1.views = [{ xWindow: 0, yWindow: 0, windowWidth: 20000, windowHeight: 15000 }];

const f1 = path.join(__dirname, 'test-wb1.xlsx');
wb1.xlsx.writeFile(f1).then(() => {
  const zip1 = new AdmZip(f1);
  const xml1 = zip1.readAsText('xl/worksheets/sheet1.xml');
  const v1 = xml1.match(/<sheetView[^>]*>/);
  console.log('Test 1 (wb.views):', v1 ? v1[0] : 'MISSING');
  fs.unlinkSync(f1);

  // Test 2: Set tabSelected and showGridLines on the sheet view
  const wb2 = new ExcelJS.Workbook();
  const s2 = wb2.addWorksheet('TEST2');
  s2.columns = [
    { width: 12, customWidth: true },
    { width: 16, customWidth: true }
  ];
  s2.addRow(['A', 'B']);
  s2.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2', tabSelected: true, showGridLines: true, showRowColHeaders: true }];

  const f2 = path.join(__dirname, 'test-wb2.xlsx');
  wb2.xlsx.writeFile(f2).then(() => {
    const zip2 = new AdmZip(f2);
    const xml2 = zip2.readAsText('xl/worksheets/sheet1.xml');
    const v2 = xml2.match(/<sheetView[^>]*>/);
    console.log('Test 2 (detailed view):', v2 ? v2[0] : 'MISSING');
    fs.unlinkSync(f2);

    // Test 3: Set views AFTER saving? No, try with sheetState
    const wb3 = new ExcelJS.Workbook();
    const s3 = wb3.addWorksheet('TEST3');
    s3.columns = [
      { width: 12, customWidth: true }
    ];
    s3.addRow(['A']);
    s3.sheetState = 'visible';
    s3.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }];

    const f3 = path.join(__dirname, 'test-wb3.xlsx');
    wb3.xlsx.writeFile(f3).then(() => {
      const zip3 = new AdmZip(f3);
      const xml3 = zip3.readAsText('xl/worksheets/sheet1.xml');
      const v3 = xml3.match(/<sheetView[^>]*>/);
      console.log('Test 3 (sheetState):', v3 ? v3[0] : 'MISSING');
      fs.unlinkSync(f3);

      // Test 4: Check if we need to set the view on the workbook's workbookView
      const wb4 = new ExcelJS.Workbook();
      const s4 = wb4.addWorksheet('TEST4');
      s4.columns = [
        { width: 12, customWidth: true }
      ];
      s4.addRow(['A']);
      s4.views = [{ state: 'frozen', xSplit: 0, ySplit: 1, activeCell: 'A2' }];
      // Set workbook view
      wb4.workbookViews = [{ xWindow: 240, yWindow: 105, windowWidth: 19020, windowHeight: 11340, firstSheet: 0, activeTab: 0 }];

      const f4 = path.join(__dirname, 'test-wb4.xlsx');
      wb4.xlsx.writeFile(f4).then(() => {
        const zip4 = new AdmZip(f4);
        const xml4 = zip4.readAsText('xl/worksheets/sheet1.xml');
        const v4 = xml4.match(/<sheetView[^>]*>/);
        console.log('Test 4 (wb.workbookViews):', v4 ? v4[0] : 'MISSING');
        fs.unlinkSync(f4);

        // Test 5: Try with xlsx library to see if it's ExcelJS issue
        console.log('\nAll tests done. Check output above.');
      });
    });
  });
});
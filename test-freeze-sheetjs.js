const XLSX = require('xlsx');

const wb = XLSX.readFile('data/GonzalesInventory.xlsx');
const ws = wb.Sheets['ITEM_MASTER'];
console.log('Before write:');
console.log('  !freeze:', ws['!freeze']);
console.log('  !cols:', ws['!cols']?.length);

// Try setting freeze properly
ws['!freeze'] = { xSplit: 0, ySplit: 1, topLeftCell: 'A2', activeCell: 'A2' };
ws['!cols'] = [12,16,38,16,10,12,12,12,24].map(w => ({ wch: w }));

XLSX.writeFile(wb, 'data/test-freeze.xlsx');
const wb2 = XLSX.readFile('data/test-freeze.xlsx');
const ws2 = wb2.Sheets['ITEM_MASTER'];
console.log('After write/read:');
console.log('  !freeze:', ws2['!freeze']);
console.log('  !cols:', ws2['!cols']?.length);
const XLSX = require('xlsx');

const wb = XLSX.readFile('data/GonzalesInventory.xlsx');
console.log('Sheets:', wb.SheetNames);
wb.SheetNames.forEach(name => {
  const ws = wb.Sheets[name];
  console.log(name + ':', '!freeze=' + JSON.stringify(ws['!freeze']), '!cols=' + JSON.stringify(ws['!cols']?.length));
});
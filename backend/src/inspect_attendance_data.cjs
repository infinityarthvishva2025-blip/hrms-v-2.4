const xlsx = require('xlsx');
const workbook = xlsx.readFile('C:\\Users\\kk\\Desktop\\Madhav More\\2026\\april\\HRMS\\hrms-v-2.3\\hrms-v-2.3\\backend\\src\\attendance1.xlsx');
const sheet = workbook.Sheets[workbook.SheetNames[0]];
const data = xlsx.utils.sheet_to_json(sheet, { raw: true });

console.log('Total Rows:', data.length);
console.log('Sample Data (First 10 Rows):');
data.slice(0, 10).forEach((row, i) => {
    console.log(`Row ${i + 1}: Emp_Code=${row.Emp_Code}, Date=${row.Date}, InTime=${row.InTime}, OutTime=${row.OutTime}`);
});

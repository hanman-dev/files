const fs = require("fs");
const { Workbook } = require("./../han-xlsx-core/dist/han-xlsx-core.cjs.cjs");

const wb = new Workbook();
const ws = wb.addWorksheet("Test");

ws.getCell("A1").setString("A");
ws.getCell("B1").setNumber(1);
ws.getCell("A2").setString("B");
ws.getCell("B2").setNumber(2);

const buf = wb.build();
fs.writeFileSync("minimal.xlsx", Buffer.from(buf));
console.log("Saved minimal.xlsx");

// Try ExcelJS to read it back
try {
  const ExcelJS = require("exceljs");
  const workbook2 = new ExcelJS.Workbook();
  workbook2.xlsx.loadFileSync("minimal.xlsx");
  console.log("ExcelJS loaded successfully");
  console.log("Sheets:", workbook2.worksheets.length);
  const ws2 = workbook2.getWorksheet(1);
  console.log("Row 1:", ws2.getCell("A1").value, ws2.getCell("B1").value);
  console.log("Row 2:", ws2.getCell("A2").value, ws2.getCell("B2").value);
} catch (e) {
  console.log("ExcelJS error:", e.message);
}

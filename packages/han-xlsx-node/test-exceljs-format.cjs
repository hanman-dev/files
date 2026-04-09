const fs = require("fs");
const ExcelJS = require("exceljs");
const { unzipSync } = require("fflate");

async function main() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Test");

  ws.getCell("A1").value = "Text";
  ws.getCell("A2").value = 123;
  ws.getCell("A3").value = 3.14159;
  ws.getCell("A4").value = true;
  ws.getCell("A5").value = false;
  ws.getCell("A6").value = new Date(2024, 0, 15);

  await wb.xlsx.writeFile("exceljs-test.xlsx");
  console.log("Created exceljs-test.xlsx");

  // Read it back to see the XML
  const ref = unzipSync(fs.readFileSync("exceljs-test.xlsx"));
  console.log("\n=== sheet1.xml ===");
  console.log(Buffer.from(ref["xl/worksheets/sheet1.xml"]).toString("utf8"));
}

main();

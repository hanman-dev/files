// Generate a chart with ExcelJS to compare drawing.xml structure
const ExcelJS = require("exceljs");
const fs = require("fs");

async function generateWithExcelJS() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Sheet1");

  // Add data
  sheet.addRow(["Month", "Sales", "Profit"]);
  sheet.addRow(["Jan", 1000, 200]);
  sheet.addRow(["Feb", 1200, 250]);
  sheet.addRow(["Mar", 1400, 300]);

  // Add chart
  const chart = sheet.addChart("bar", {
    title: "Sales Chart",
    position: {
      anchor: "F2", // Changed from fromCell/toCell
    },
  });

  chart.addSeries({
    name: "Sales",
    categories: "A2:A4",
    values: "B2:B4",
  });

  await workbook.xlsx.writeFile("exceljs-chart.xlsx");
  console.log("Created exceljs-chart.xlsx");

  // Extract drawing1.xml
  const content = fs.readFileSync("exceljs-chart.xlsx");
  const AdmZip = require("adm-zip");
  const zip = new AdmZip(content);
  const drawingEntry = zip.getEntry("xl/drawings/drawing1.xml");
  if (drawingEntry) {
    fs.writeFileSync(
      "exceljs-drawing1.xml",
      drawingEntry.getData().toString("utf8"),
    );
    console.log("Saved drawing1.xml");
  }
}

generateWithExcelJS().catch(console.error);

// Generate a chart with ExcelJS to compare drawing.xml structure
import ExcelJS from "exceljs";
import { readFileSync, writeFileSync } from "fs";
import { unzipSync } from "fflate";

async function generateWithExcelJS() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Sheet1");

  // Add data
  sheet.addRow(["Month", "Sales", "Profit"]);
  sheet.addRow(["Jan", 1000, 200]);
  sheet.addRow(["Feb", 1200, 250]);
  sheet.addRow(["Mar", 1400, 300]);

  // Add chart using the chart collection
  const chart = sheet.addChart("bar", {
    title: "Sales Chart",
    position: {
      anchor: "F2",
    },
  });

  chart.addSeries({
    name: "Sales",
    categories: "A2:A4",
    values: "B2:B4",
  });

  await workbook.xlsx.writeFile("exceljs-chart.xlsx");
  console.log("Created exceljs-chart.xlsx");

  // Extract drawing1.xml using fflate
  const buf = readFileSync("exceljs-chart.xlsx");
  const unzipped = unzipSync(buf);
  if (unzipped["xl/drawings/drawing1.xml"]) {
    writeFileSync("exceljs-drawing1.xml", unzipped["xl/drawings/drawing1.xml"]);
    console.log("Saved drawing1.xml");
  }
}

generateWithExcelJS().catch((e) => {
  console.error("Error:", e);
  // Try commonjs version
  console.log("Trying CommonJS...");
});

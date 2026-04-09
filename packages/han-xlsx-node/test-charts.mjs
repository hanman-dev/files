// Quick test for multiple sheets with charts
// Using relative imports to avoid module resolution issues
import {
  Workbook,
  Chart,
  Style,
} from "../han-xlsx-core/dist/han-xlsx-core.es.js";
import { writeFileSync } from "fs";

const wb = new Workbook();

// Sheet 1 with data and chart
const ws1 = wb.addWorksheet("Sheet1");

// Add header row
ws1.addRow(["Month", "Sales", "Profit"]);

// Add data rows
ws1.addRow(["Jan", 1000, 200]);
ws1.addRow(["Feb", 1200, 250]);
ws1.addRow(["Mar", 1400, 300]);
ws1.addRow(["Apr", 1600, 350]);
ws1.addRow(["May", 1800, 400]);

// Add chart to sheet1 using addChartWithConfig
ws1.addChartWithConfig({
  type: "bar",
  title: "Sales Chart - Sheet 1",
  position: { fromCell: "F2", toCell: "L15" },
  series: [
    { name: "Sales", categories: "A2:A6", values: "B2:B6" },
    { name: "Profit", categories: "A2:A6", values: "C2:C6" },
  ],
});

// Sheet 2 with data and chart
const ws2 = wb.addWorksheet("Sheet2");

// Add headers
ws2.addRow(["Product", "Q1", "Q2", "Q3", "Q4"]);

// Add data rows
ws2.addRow(["Widget A", 100, 150, 200, 180]);
ws2.addRow(["Widget B", 80, 90, 120, 140]);
ws2.addRow(["Widget C", 60, 70, 80, 100]);

// Add chart to sheet2
ws2.addChartWithConfig({
  type: "line",
  title: "Product Trends - Sheet 2",
  position: { fromCell: "H2", toCell: "N12" },
  series: [
    { name: "Q1", categories: "A2:A4", values: "B2:B4" },
    { name: "Q2", categories: "A2:A4", values: "C2:C4" },
    { name: "Q3", categories: "A2:A4", values: "D2:D4" },
    { name: "Q4", categories: "A2:A4", values: "E2:E4" },
  ],
});

// Build and save
const buffer = wb.build();
const timestamp = Date.now();
writeFileSync(`multi-chart-${timestamp}.xlsx`, Buffer.from(buffer));

console.log("File created:", `multi-chart-${timestamp}.xlsx`);
console.log("Stats:", wb.stats);

// ============================================
// Test: Generate Excel with Chart
// ============================================

const path = require("path");

// Use absolute path to core built file
const {
  Workbook,
  Chart,
} = require("C:/workspace/own/han-documents/packages/han-xlsx-core/dist/han-xlsx-core.cjs.js");

// Import ChartType from types
const ChartType = { BAR: "bar", LINE: "line", PIE: "pie" };

const workbook = new Workbook();

// Add a worksheet with data
const sheet = workbook.addWorksheet("Ventas");

// Add header
sheet.addRow(["Mes", "Cantidad", "Ventas"]);

// Add data
sheet.addRow(["Enero", 120, 1500]);
sheet.addRow(["Febrero", 180, 2200]);
sheet.addRow(["Marzo", 150, 1800]);
sheet.addRow(["Abril", 200, 2500]);
sheet.addRow(["Mayo", 170, 2100]);
sheet.addRow(["Junio", 220, 2800]);

// Add Bar Chart
const chart = sheet.addChart("bar");
chart.setTitle("Ventas Mensuales");
chart.addSeries({
  name: "Cantidad",
  categories: "A2:A7",
  values: "B2:B7",
});
chart.setPosition("F2", "L15");

// Build and save
const buffer = workbook.build();

const fs = require("fs");
fs.writeFileSync(
  "C:/workspace/own/han-documents/packages/han-xlsx-node/test-chart-fixed.xlsx",
  Buffer.from(buffer),
);

console.log("✅ Excel with Chart generated: test-chart.xlsx");
console.log(`   Size: ${buffer.byteLength} bytes`);

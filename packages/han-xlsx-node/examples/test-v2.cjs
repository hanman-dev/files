// ============================================
// Test: Generate Excel with Chart - Fixed Theme
// ============================================

const {
  Workbook,
} = require("C:/workspace/own/han-documents/packages/han-xlsx-core/dist/han-xlsx-core.cjs.cjs");

const workbook = new Workbook();
const sheet = workbook.addWorksheet("Ventas");

// Add data
sheet.addRow(["Mes", "Cantidad", "Ventas"]);
sheet.addRow(["Enero", 120, 1500]);
sheet.addRow(["Febrero", 180, 2200]);
sheet.addRow(["Marzo", 150, 1800]);
sheet.addRow(["Abril", 200, 2500]);

// Add chart
const chart = sheet.addChart("bar");
chart.setTitle("Ventas Mensuales");
chart.addSeries({
  name: "Cantidad",
  categories: "A2:A5",
  values: "B2:B5",
});
chart.setPosition("E2", "K15");

// Build
const buffer = workbook.build();

const fs = require("fs");
fs.writeFileSync(
  "C:/workspace/own/han-documents/packages/han-xlsx-node/test-v2.xlsx",
  Buffer.from(buffer),
);

console.log("✅ Excel v2 generated: test-v2.xlsx");
console.log("   Size:", buffer.byteLength, "bytes");

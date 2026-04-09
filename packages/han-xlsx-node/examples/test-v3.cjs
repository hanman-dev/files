// ============================================
// Test: Generate Excel with Theme Fixed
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

// Add chart
const chart = sheet.addChart("bar");
chart.setTitle("Ventas");
chart.addSeries({
  name: "Cantidad",
  categories: "A2:A3",
  values: "B2:B3",
});
chart.setPosition("E2", "H12");

const buffer = workbook.build();

const fs = require("fs");
fs.writeFileSync(
  "C:/workspace/own/han-documents/packages/han-xlsx-node/test-fixed-v3.xlsx",
  Buffer.from(buffer),
);

console.log("✅ Excel v3 generated: test-fixed-v3.xlsx");
console.log("   Size:", buffer.byteLength, "bytes");

// ============================================
// Test: Generate Basic Excel - Direct Core Import
// ============================================

const path = require("path");

// Use absolute path to core built file
const {
  Workbook,
} = require("C:/workspace/own/han-documents/packages/han-xlsx-core/dist/han-xlsx-core.cjs.cjs");

const workbook = new Workbook();

// Add a worksheet
const sheet = workbook.addWorksheet("Ventas");

// Add header row
sheet.addRow(["Producto", "Cantidad", "Precio", "Total"]);

// Add data rows
sheet.addRow(["Manzana", 100, 0.5, 50]);
sheet.addRow(["Naranja", 200, 0.3, 60]);
sheet.addRow(["Banano", 150, 0.4, 60]);
sheet.addRow(["Uva", 80, 1.2, 96]);
sheet.addRow(["Sandía", 50, 2.0, 100]);

// Build and save
const buffer = workbook.build();

const fs = require("fs");
fs.writeFileSync(
  "C:/workspace/own/han-documents/packages/han-xlsx-node/test-basic-new.xlsx",
  Buffer.from(buffer),
);

console.log("✅ Basic Excel generated: test-basic.xlsx");
console.log(`   Size: ${buffer.byteLength} bytes`);

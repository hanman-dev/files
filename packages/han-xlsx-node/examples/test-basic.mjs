// ============================================
// Test: Generate Basic Excel
// ============================================

import { XlsxBuilder } from "@hannndler/xlsx-node";
import { writeFileSync } from "fs";

const builder = new XlsxBuilder();

// Add a worksheet
const sheet = builder.addWorksheet("Ventas");

// Add header row
sheet.addRow(["Producto", "Cantidad", "Precio", "Total"]);

// Add data rows
sheet.addRow(["Manzana", 100, 0.5, 50]);
sheet.addRow(["Naranja", 200, 0.3, 60]);
sheet.addRow(["Banano", 150, 0.4, 60]);
sheet.addRow(["Uva", 80, 1.2, 96]);
sheet.addRow(["Sandía", 50, 2.0, 100]);

// Build and save
const buffer = builder.build();
writeFileSync("./test-basic.xlsx", Buffer.from(buffer));

console.log("✅ Basic Excel generated: test-basic.xlsx");
console.log(`   Size: ${buffer.byteLength} bytes`);

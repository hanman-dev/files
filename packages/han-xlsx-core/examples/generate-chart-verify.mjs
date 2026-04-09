/**
 * Genera un .xlsx de verificación con gráfico de columnas (bar + barDir col).
 *
 * Usa siempre: pnpm run example:chart  (compila el paquete y luego genera el xlsx).
 * Si ejecutas solo `node examples/...`, el dist puede estar viejo y Excel romperá el drawing.
 */

import { writeFileSync } from "node:fs";
import { fileURLToPath, pathToFileURL } from "node:url";
import { dirname, join } from "node:path";

const here = dirname(fileURLToPath(import.meta.url));
const distPath = join(here, "..", "dist", "han-xlsx-core.es.js");
const { Workbook } = await import(pathToFileURL(distPath).href);

const workbook = new Workbook();
const sheet = workbook.addWorksheet("Ventas Q1");

sheet.addRow(["Mes", "Cantidad", "Meta"]);
sheet.addRow(["Enero", 120, 100]);
sheet.addRow(["Febrero", 180, 150]);
sheet.addRow(["Marzo", 150, 160]);
sheet.addRow(["Abril", 200, 180]);
sheet.addRow(["Mayo", 170, 175]);
sheet.addRow(["Junio", 220, 200]);

const chart = sheet.addChart("bar");
chart.setTitle("Cantidad vs meta por mes");
chart.setBarDirection("col");
chart.setBarGrouping("clustered");
chart.addSeries({
  name: "Cantidad",
  nameRef: "B1",
  categories: "A2:A7",
  values: "B2:B7",
});
chart.addSeries({
  name: "Meta",
  nameRef: "C1",
  categories: "A2:A7",
  values: "C2:C7",
});
chart.setPosition("E2", "N20");

const buffer = workbook.build();
const outPath = join(here, "chart-verify.xlsx");
try {
  writeFileSync(outPath, Buffer.from(buffer));
} catch (e) {
  if (e && e.code === "EBUSY") {
    const alt = join(here, "chart-verify-built.xlsx");
    writeFileSync(alt, Buffer.from(buffer));
    console.warn("chart-verify.xlsx estaba bloqueado; se escribió:", alt);
    process.exit(0);
  }
  throw e;
}

console.log("Archivo generado:", outPath);
console.log("Tamaño:", buffer.byteLength, "bytes");
console.log("Abre el .xlsx en Excel o LibreOffice para comprobar el gráfico.");

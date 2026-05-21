import { describe, it, expect } from "vitest";
import { unzipSync, strFromU8 } from "fflate";
import { Workbook } from "../models/workbook.js";
import { ChartXform } from "./chart-xform.js";
import { Chart } from "../models/chart.js";

function chartXmlFromWorkbook(wb: Workbook): string {
  const buf = wb.build();
  const files = unzipSync(new Uint8Array(buf));
  const raw = files["xl/charts/chart1.xml"];
  if (!raw) throw new Error("missing xl/charts/chart1.xml");
  return strFromU8(raw);
}

function drawingXmlFromWorkbook(wb: Workbook): string {
  const buf = wb.build();
  const files = unzipSync(new Uint8Array(buf));
  const raw = files["xl/drawings/drawing1.xml"];
  if (!raw) throw new Error("missing xl/drawings/drawing1.xml");
  return strFromU8(raw);
}

function drawingRelsFromWorkbook(wb: Workbook): string {
  const buf = wb.build();
  const files = unzipSync(new Uint8Array(buf));
  const raw = files["xl/drawings/_rels/drawing1.xml.rels"];
  if (!raw) throw new Error("missing xl/drawings/_rels/drawing1.xml.rels");
  return strFromU8(raw);
}

function sheet1XmlFromWorkbook(wb: Workbook): string {
  const buf = wb.build();
  const files = unzipSync(new Uint8Array(buf));
  const raw = files["xl/worksheets/sheet1.xml"];
  if (!raw) throw new Error("missing xl/worksheets/sheet1.xml");
  return strFromU8(raw);
}

describe("ChartXform / workbook con gráfico", () => {
  it("genera XML con c:pt idx= (no atributo val en puntos)", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("Datos");
    sheet.addRow(["Mes", "Q"]);
    sheet.addRow(["Ene", 10]);
    sheet.addRow(["Feb", 20]);
    const chart = sheet.addChart("bar");
    chart.setTitle("Ventas");
    chart.addSeries({
      name: "Q",
      categories: "A2:A3",
      values: "B2:B3",
    });
    chart.setPosition("D2", "H12");

    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toMatch(/idx="0"/);
    // Apertura c:pt debe usar idx=, nunca val= ([^>] limita al tag de apertura)
    expect(xml).not.toMatch(/<c:pt(?![a-zA-Z])[^>]*\bval="/);
    expect(xml).toMatch(/<c:pt(?![a-zA-Z])[^>]*\bidx="/);
    expect(xml).toContain("c:crossAx");
    expect(xml).toContain("c:plotVisOnly");

    const drawing = drawingXmlFromWorkbook(wb);
    expect(drawing).not.toMatch(/<xdr:col[^>]*\bval="/);
    expect(drawing).not.toMatch(/<xdr:row[^>]*\bval="/);
    expect(drawing).toMatch(/<xdr:graphicFrame[^>]*macro="/);
    // D2 → col 3 (0-based), fila 0-based 1 (tags pueden partirse en varias líneas)
    expect(drawing).toMatch(
      /<xdr:from[\s\S]*?<xdr:col[\s\S]*?>[\s\S]*?3[\s\S]*?<\/xdr:col>[\s\S]*?<xdr:row[\s\S]*?>[\s\S]*?1[\s\S]*?<\/xdr:row>/,
    );

    const rels = drawingRelsFromWorkbook(wb);
    expect(rels).toContain("../charts/chart1.xml");

    const sheetXml = sheet1XmlFromWorkbook(wb);
    expect((sheetXml.match(/<sheetViews/g) ?? []).length).toBe(1);
    expect(sheetXml.indexOf("pageMargins")).toBeLessThan(
      sheetXml.indexOf("drawing"),
    );
  });

  it("nameRef emite strRef con fórmula de hoja", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("T");
    sheet.addRow(["Cat", "Serie"]);
    sheet.addRow(["a", 1]);
    sheet.addRow(["b", 2]);
    const chart = sheet.addChart("line");
    chart.addSeries({
      name: "Serie",
      nameRef: "B1",
      categories: "A2:A3",
      values: "B2:B3",
    });
    chart.setPosition("D1", "H8");

    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toMatch(/c:strRef/);
    expect(xml).toContain("T!$B$1");
    expect(xml).toMatch(/c:strCache/);
  });

  it("categoryLabels y valueNumbers explícitos aparecen en caches", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("X");
    const chart = sheet.addChart("bar");
    chart.addSeries({
      name: "S",
      categories: "A1:A2",
      values: "B1:B2",
      categoryLabels: ["uno", "dos"],
      valueNumbers: [5, 7],
      valueFormatCode: "#,##0.00",
    });
    chart.setPosition("D1", "H8");

    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("uno");
    expect(xml).toContain("dos");
    expect(xml).toMatch(/>\s*5\s*</); // c:v con número 5
    expect(xml).toMatch(/>\s*7\s*</);
    expect(xml).toContain("#,##0.00");
  });

  it("sin Worksheet, ChartXform rellena caches desde categoryLabels/valueNumbers", () => {
    const chart = new Chart(1, "pie");
    chart.addSeries({
      name: "P",
      categories: "A1:A3",
      values: "B1:B3",
      categoryLabels: ["x", "y", "z"],
      valueNumbers: [1, 2, 3],
    });
    const xform = new ChartXform([chart], "Hoja1");
    const xml = xform.generate();
    expect(xml.length).toBeGreaterThan(100);
    expect(xml).toMatch(/idx="0"/);
    expect(xml).toContain("x");
    expect(xml).toMatch(/c:pieChart/);
  });

  it("ChartType acepta todos los tipos nuevos (compilación)", () => {
    const types: import("../models/types.js").ChartType[] = [
      "bar3D", "line3D", "pie3D", "area", "scatter", "radar", "radarFilled",
    ];
    expect(types.length).toBe(7);
  });

  it("bar3D genera c:bar3DChart con serAx", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("bar3D");
    chart.addSeries({ name: "S", categories: "A1:A2", values: "B1:B2",
      categoryLabels: ["x", "y"], valueNumbers: [1, 2] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:bar3DChart");
    expect(xml).toContain("c:serAx");
  });

  it("line3D genera c:line3DChart con serAx", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("line3D");
    chart.addSeries({ name: "S", categories: "A1:A2", values: "B1:B2",
      categoryLabels: ["x", "y"], valueNumbers: [3, 4] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:line3DChart");
    expect(xml).toContain("c:serAx");
  });

  it("pie3D genera c:pie3DChart sin ejes", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("pie3D");
    chart.addSeries({ name: "S", categories: "A1:A2", values: "B1:B2",
      categoryLabels: ["x", "y"], valueNumbers: [5, 6] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:pie3DChart");
    expect(xml).not.toContain("c:catAx");
    expect(xml).not.toContain("c:valAx");
  });

  it("area genera c:areaChart con ejes", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("area");
    chart.addSeries({ name: "S", categories: "A1:A3", values: "B1:B3",
      categoryLabels: ["a", "b", "c"], valueNumbers: [1, 2, 3] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:areaChart");
    expect(xml).toContain("c:catAx");
    expect(xml).toContain("c:valAx");
  });

  it("scatter genera c:scatterChart con dos valAx", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("scatter");
    chart.addSeries({
      name: "S",
      categories: "A1:A3",
      values: "B1:B3",
      xNumbers: [1, 2, 3],
      valueNumbers: [4, 5, 6],
    });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:scatterChart");
    expect(xml).toContain("c:xVal");
    expect(xml).toContain("c:yVal");
    expect((xml.match(/c:valAx/g) ?? []).length).toBeGreaterThanOrEqual(2);
  });

  it("scatter con bubbleSizes genera c:bubbleChart", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("scatter");
    chart.addSeries({
      name: "S",
      categories: "A1:A3",
      values: "B1:B3",
      xNumbers: [1, 2, 3],
      valueNumbers: [4, 5, 6],
      bubbleSizes: "C1:C3",
      bubbleSizeNumbers: [10, 20, 30],
    });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:bubbleChart");
    expect(xml).toContain("c:bubbleSize");
    expect(xml).toContain("c:xVal");
    expect(xml).toContain("c:yVal");
  });

  it("radar genera c:radarChart con radarStyle marker", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("radar");
    chart.addSeries({ name: "S", categories: "A1:A3", values: "B1:B3",
      categoryLabels: ["a", "b", "c"], valueNumbers: [1, 2, 3] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:radarChart");
    expect(xml).toMatch(/radarStyle[^/]*val="marker"/);
  });

  it("radarFilled genera c:radarChart con radarStyle filled", () => {
    const wb = new Workbook();
    const sheet = wb.addWorksheet("D");
    const chart = sheet.addChart("radarFilled");
    chart.addSeries({ name: "S", categories: "A1:A3", values: "B1:B3",
      categoryLabels: ["a", "b", "c"], valueNumbers: [1, 2, 3] });
    chart.setPosition("D1", "K12");
    const xml = chartXmlFromWorkbook(wb);
    expect(xml).toContain("c:radarChart");
    expect(xml).toMatch(/radarStyle[^/]*val="filled"/);
  });
});

# Chart Types Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Implement the 6 missing chart types (bar3D, line3D, pie3D, area, scatter/bubble, radar, radarFilled) in the core OOXML engine so every value in `ChartType` produces valid XML.

**Architecture:** Each chart type maps to a private `_generate*` method in `ChartXform` that emits the corresponding OOXML element (`c:bar3DChart`, `c:scatterChart`, etc.). Scatter auto-detects bubble mode based on whether any series carries `bubbleSizes` data. Radar/radarFilled share one method with a style parameter. 3D charts add a `c:serAx` (series/depth axis).

**Tech Stack:** TypeScript 5, vitest, fflate (unzip in tests), DrawingML / OOXML spec (ECMA-376).

---

## File Map

| File | Change |
|------|--------|
| `packages/han-xlsx-core/src/models/types.ts` | Add `"radarFilled"` to `ChartType`; add `xNumbers`, `bubbleSizes`, `bubbleSizeNumbers` to `IChartSeries`; add `scatterStyle` to `IChartConfig` |
| `packages/han-xlsx-core/src/models/chart.ts` | Add `_scatterStyle` field + getter + setter + include in `toConfig()` |
| `packages/han-xlsx-core/src/xform/chart-xform.ts` | Add `AXIS_SER` constant; refactor dispatch to `switch`; add 8 new private methods |
| `packages/han-xlsx-core/src/xform/chart-xform.test.ts` | Add one test per new chart type (7 tests) |

---

## Task 1 — Extend types and Chart model

**Files:**
- Modify: `packages/han-xlsx-core/src/models/types.ts`
- Modify: `packages/han-xlsx-core/src/models/chart.ts`

- [ ] **Step 1: Write a failing type-check test**

Add at the bottom of `packages/han-xlsx-core/src/xform/chart-xform.test.ts`:

```typescript
it("ChartType acepta todos los tipos nuevos (compilación)", () => {
  const types: import("../models/types.js").ChartType[] = [
    "bar3D", "line3D", "pie3D", "area", "scatter", "radar", "radarFilled",
  ];
  expect(types.length).toBe(7);
});
```

- [ ] **Step 2: Run test — debe fallar con error de tipo**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: TypeScript error — `"radarFilled"` no existe en `ChartType`.

- [ ] **Step 3: Actualizar `ChartType` en `types.ts`**

Reemplazar el tipo actual:

```typescript
export type ChartType =
  | "bar"
  | "bar3D"
  | "line"
  | "line3D"
  | "pie"
  | "pie3D"
  | "area"
  | "scatter"
  | "radar"
  | "radarFilled";
```

- [ ] **Step 4: Agregar campos a `IChartSeries` en `types.ts`**

Después de `valueFormatCode?`:

```typescript
/** Valores X numéricos para scatter (cache; alineados con el rango `categories`). */
xNumbers?: number[];
/** Rango A1 de tamaños de burbuja (ej. "C1:C10"). Solo para tipo scatter con bubble. */
bubbleSizes?: string;
/** Cache de tamaños de burbuja inline. Deben alinearse con `bubbleSizes`. */
bubbleSizeNumbers?: number[];
```

- [ ] **Step 5: Agregar `scatterStyle` a `IChartConfig` en `types.ts`**

Después de `showPercent?`:

```typescript
/** Estilo visual del scatter. Default: "lineMarker". */
scatterStyle?: "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker";
```

- [ ] **Step 6: Agregar `_scatterStyle` a `chart.ts`**

En los campos privados (junto a `_barDirection`):

```typescript
private _scatterStyle: "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker" =
  "lineMarker";
```

Getter (en la sección de getters):

```typescript
get scatterStyle(): "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker" {
  return this._scatterStyle;
}
```

Setter (en la sección de Configuration):

```typescript
setScatterStyle(
  style: "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker",
): this {
  this._scatterStyle = style;
  return this;
}
```

En `toConfig()`, agregar la propiedad:

```typescript
scatterStyle: this._scatterStyle,
```

- [ ] **Step 7: Correr tests — deben pasar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: PASS (el nuevo test compila y pasa).

- [ ] **Step 8: Commit**

```bash
git add packages/han-xlsx-core/src/models/types.ts packages/han-xlsx-core/src/models/chart.ts packages/han-xlsx-core/src/xform/chart-xform.test.ts
git commit -m "feat(core): extend ChartType, IChartSeries and Chart model for new chart types"
```

---

## Task 2 — Helpers y tipos 3D (bar3D, line3D, pie3D)

**Files:**
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.ts`
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.test.ts`

- [ ] **Step 1: Escribir tests fallidos para los 3 tipos 3D**

Agregar al describe existente en `chart-xform.test.ts`:

```typescript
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
```

- [ ] **Step 2: Correr tests — deben fallar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: FAIL — `c:bar3DChart` no aparece en el XML (el `if/else` del xform no cubre tipos 3D).

- [ ] **Step 3: Agregar constante AXIS_SER en `chart-xform.ts`**

Junto a `AXIS_CAT` y `AXIS_VAL` al inicio del archivo:

```typescript
const AXIS_SER = 918140144;
```

- [ ] **Step 4: Agregar método `_generateSeriesAxis` en `chart-xform.ts`**

Después de `_generateValueAxis`:

```typescript
private _generateSeriesAxis(
  xml: XmlBuilder,
  axId: number,
  crossAxId: number,
): void {
  xml.openElement("c:serAx");
  xml.selfClosingElement("c:axId", { val: String(axId) });
  xml.openElement("c:scaling");
  xml.selfClosingElement("c:orientation", { val: "minMax" });
  xml.closeElement("c:scaling");
  xml.selfClosingElement("c:delete", { val: "0" });
  xml.selfClosingElement("c:axPos", { val: "b" });
  xml.selfClosingElement("c:tickLblPos", { val: "none" });
  xml.selfClosingElement("c:crossAx", { val: String(crossAxId) });
  xml.closeElement("c:serAx");
}
```

- [ ] **Step 5: Agregar `_generateBar3DChart` en `chart-xform.ts`**

Después de `_generateBarChart`:

```typescript
private _generateBar3DChart(xml: XmlBuilder, chart: Chart): void {
  xml.openElement("c:bar3DChart");
  xml.selfClosingElement("c:barDir", { val: chart.barDirection });
  xml.selfClosingElement("c:grouping", { val: chart.barGrouping });
  xml.selfClosingElement("c:varyColors", { val: "0" });
  xml.selfClosingElement("c:shape", { val: "box" });

  for (let i = 0; i < chart.series.length; i++) {
    const series = chart.series[i];
    xml.openElement("c:ser");
    xml.selfClosingElement("c:idx", { val: String(i) });
    xml.selfClosingElement("c:order", { val: String(i) });
    this._generateSeriesTitle(xml, series);
    if (series.color) {
      xml.openElement("c:spPr");
      xml.openElement("a:solidFill");
      xml.selfClosingElement("a:srgbClr", { val: series.color });
      xml.closeElement("a:solidFill");
      xml.closeElement("c:spPr");
    }
    this._writeCategoryStrRef(xml, series);
    this._writeNumRefVal(xml, series);
    xml.closeElement("c:ser");
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showVal", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_SER) });
  xml.closeElement("c:bar3DChart");

  const col = chart.barDirection === "col";
  this._generateCategoryAxis(xml, col ? "b" : "l", AXIS_CAT, AXIS_VAL);
  this._generateValueAxis(xml, col ? "l" : "b", AXIS_VAL, AXIS_CAT);
  this._generateSeriesAxis(xml, AXIS_SER, AXIS_CAT);
}
```

- [ ] **Step 6: Agregar `_generateLine3DChart` en `chart-xform.ts`**

Después de `_generateLineChart`:

```typescript
private _generateLine3DChart(xml: XmlBuilder, chart: Chart): void {
  xml.openElement("c:line3DChart");
  xml.selfClosingElement("c:grouping", { val: "standard" });

  for (let i = 0; i < chart.series.length; i++) {
    const series = chart.series[i];
    xml.openElement("c:ser");
    xml.selfClosingElement("c:idx", { val: String(i) });
    xml.selfClosingElement("c:order", { val: String(i) });
    this._generateSeriesTitle(xml, series);
    this._writeCategoryStrRef(xml, series);
    this._writeNumRefVal(xml, series);
    xml.closeElement("c:ser");
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showVal", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_SER) });
  xml.closeElement("c:line3DChart");

  this._generateCategoryAxis(xml, "b", AXIS_CAT, AXIS_VAL);
  this._generateValueAxis(xml, "l", AXIS_VAL, AXIS_CAT);
  this._generateSeriesAxis(xml, AXIS_SER, AXIS_CAT);
}
```

- [ ] **Step 7: Agregar `_generatePie3DChart` en `chart-xform.ts`**

Después de `_generatePieChart`:

```typescript
private _generatePie3DChart(xml: XmlBuilder, chart: Chart): void {
  xml.openElement("c:pie3DChart");
  xml.selfClosingElement("c:varyColors", { val: "1" });

  for (let i = 0; i < chart.series.length; i++) {
    const series = chart.series[i];
    xml.openElement("c:ser");
    xml.selfClosingElement("c:idx", { val: String(i) });
    xml.selfClosingElement("c:order", { val: String(i) });
    this._generateSeriesTitle(xml, series);
    this._writeCategoryStrRef(xml, series);
    this._writeNumRefVal(xml, series);
    xml.closeElement("c:ser");
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showPercent", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.closeElement("c:pie3DChart");
  // Pie charts have no axes
}
```

- [ ] **Step 8: Actualizar dispatch en `generate()` — reemplazar if/else por switch**

Reemplazar el bloque actual (líneas 66-73) por:

```typescript
switch (chart.type) {
  case "bar":        this._generateBarChart(xml, chart);         break;
  case "bar3D":      this._generateBar3DChart(xml, chart);       break;
  case "line":       this._generateLineChart(xml, chart);        break;
  case "line3D":     this._generateLine3DChart(xml, chart);      break;
  case "pie":        this._generatePieChart(xml, chart);         break;
  case "pie3D":      this._generatePie3DChart(xml, chart);       break;
  case "area":       this._generateAreaChart(xml, chart);        break;
  case "scatter":    this._generateScatterChart(xml, chart);     break;
  case "radar":      this._generateRadarChart(xml, chart, "marker");  break;
  case "radarFilled": this._generateRadarChart(xml, chart, "filled"); break;
}
```

(Los métodos `area`, `scatter` y `radar` se agregan en tareas posteriores; TypeScript los marcará como error hasta entonces.)

- [ ] **Step 9: Correr tests — deben pasar los 3D**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: Los 3 nuevos tests pasan. Los tests de `area`, `scatter`, `radar` no existen aún.

- [ ] **Step 10: Commit**

```bash
git add packages/han-xlsx-core/src/xform/chart-xform.ts packages/han-xlsx-core/src/xform/chart-xform.test.ts
git commit -m "feat(core): implement bar3D, line3D, pie3D chart types"
```

---

## Task 3 — Area chart

**Files:**
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.ts`
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.test.ts`

- [ ] **Step 1: Escribir test fallido**

```typescript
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
```

- [ ] **Step 2: Correr test — debe fallar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: FAIL — TypeScript error: `_generateAreaChart` no existe aún.

- [ ] **Step 3: Agregar `_generateAreaChart` en `chart-xform.ts`**

Después de `_generatePie3DChart`:

```typescript
private _generateAreaChart(xml: XmlBuilder, chart: Chart): void {
  const grouping =
    chart.barGrouping === "percentStacked"
      ? "percentStacked"
      : chart.barGrouping === "stacked"
        ? "stacked"
        : "standard";

  xml.openElement("c:areaChart");
  xml.selfClosingElement("c:grouping", { val: grouping });

  for (let i = 0; i < chart.series.length; i++) {
    const series = chart.series[i];
    xml.openElement("c:ser");
    xml.selfClosingElement("c:idx", { val: String(i) });
    xml.selfClosingElement("c:order", { val: String(i) });
    this._generateSeriesTitle(xml, series);
    if (series.color) {
      xml.openElement("c:spPr");
      xml.openElement("a:solidFill");
      xml.selfClosingElement("a:srgbClr", { val: series.color });
      xml.closeElement("a:solidFill");
      xml.closeElement("c:spPr");
    }
    this._writeCategoryStrRef(xml, series);
    this._writeNumRefVal(xml, series);
    xml.closeElement("c:ser");
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showVal", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });
  xml.closeElement("c:areaChart");

  this._generateCategoryAxis(xml, "b", AXIS_CAT, AXIS_VAL);
  this._generateValueAxis(xml, "l", AXIS_VAL, AXIS_CAT);
}
```

- [ ] **Step 4: Correr test — debe pasar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add packages/han-xlsx-core/src/xform/chart-xform.ts packages/han-xlsx-core/src/xform/chart-xform.test.ts
git commit -m "feat(core): implement area chart type"
```

---

## Task 4 — Scatter y Bubble chart

**Files:**
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.ts`
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.test.ts`

- [ ] **Step 1: Escribir tests fallidos**

```typescript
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
```

- [ ] **Step 2: Correr tests — deben fallar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: FAIL — TypeScript error: `_generateScatterChart` no existe.

- [ ] **Step 3: Agregar helper `_writeXValNumRef` en `chart-xform.ts`**

Después de `_writeNumRefVal`:

```typescript
private _writeXValNumRef(xml: XmlBuilder, series: IChartSeries): void {
  const rangeA1 = series.categories;
  xml.openElement("c:xVal");
  xml.openElement("c:numRef");
  xml.openElement("c:f");
  xml.text(this._sheetFormula(rangeA1));
  xml.closeElement("c:f");
  xml.openElement("c:numCache");
  xml.openElement("c:formatCode");
  xml.text("General");
  xml.closeElement("c:formatCode");
  const nums = series.xNumbers ?? this._readValueNumbers(rangeA1);
  const count = nums?.length ?? countPointsInRange(rangeA1);
  xml.selfClosingElement("c:ptCount", { val: String(count) });
  if (nums) {
    for (let i = 0; i < nums.length; i++) {
      xml.openElement("c:pt", { idx: String(i) });
      xml.openElement("c:v");
      xml.text(String(nums[i] ?? 0));
      xml.closeElement("c:v");
      xml.closeElement("c:pt");
    }
  }
  xml.closeElement("c:numCache");
  xml.closeElement("c:numRef");
  xml.closeElement("c:xVal");
}
```

- [ ] **Step 4: Agregar helper `_writeYValNumRef` en `chart-xform.ts`**

Después de `_writeXValNumRef`:

```typescript
private _writeYValNumRef(xml: XmlBuilder, series: IChartSeries): void {
  const rangeA1 = series.values;
  const formatCode = series.valueFormatCode ?? "General";
  xml.openElement("c:yVal");
  xml.openElement("c:numRef");
  xml.openElement("c:f");
  xml.text(this._sheetFormula(rangeA1));
  xml.closeElement("c:f");
  xml.openElement("c:numCache");
  xml.openElement("c:formatCode");
  xml.text(formatCode);
  xml.closeElement("c:formatCode");
  const nums = series.valueNumbers ?? this._readValueNumbers(rangeA1);
  const count = nums?.length ?? countPointsInRange(rangeA1);
  xml.selfClosingElement("c:ptCount", { val: String(count) });
  if (nums) {
    for (let i = 0; i < nums.length; i++) {
      xml.openElement("c:pt", { idx: String(i) });
      xml.openElement("c:v");
      xml.text(String(nums[i] ?? 0));
      xml.closeElement("c:v");
      xml.closeElement("c:pt");
    }
  }
  xml.closeElement("c:numCache");
  xml.closeElement("c:numRef");
  xml.closeElement("c:yVal");
}
```

- [ ] **Step 5: Agregar helper `_writeBubbleSize` en `chart-xform.ts`**

Después de `_writeYValNumRef`:

```typescript
private _writeBubbleSize(xml: XmlBuilder, series: IChartSeries): void {
  const rangeA1 = series.bubbleSizes ?? series.values;
  const nums = series.bubbleSizeNumbers;
  xml.openElement("c:bubbleSize");
  xml.openElement("c:numRef");
  xml.openElement("c:f");
  xml.text(this._sheetFormula(rangeA1));
  xml.closeElement("c:f");
  if (nums) {
    xml.openElement("c:numCache");
    xml.openElement("c:formatCode");
    xml.text("General");
    xml.closeElement("c:formatCode");
    xml.selfClosingElement("c:ptCount", { val: String(nums.length) });
    for (let i = 0; i < nums.length; i++) {
      xml.openElement("c:pt", { idx: String(i) });
      xml.openElement("c:v");
      xml.text(String(nums[i]));
      xml.closeElement("c:v");
      xml.closeElement("c:pt");
    }
    xml.closeElement("c:numCache");
  }
  xml.closeElement("c:numRef");
  xml.closeElement("c:bubbleSize");
}
```

- [ ] **Step 6: Agregar `_generateScatterChart` en `chart-xform.ts`**

Después de `_generateAreaChart`:

```typescript
private _generateScatterChart(xml: XmlBuilder, chart: Chart): void {
  const isBubble = chart.series.some(
    (s) => s.bubbleSizes !== undefined || s.bubbleSizeNumbers !== undefined,
  );

  if (isBubble) {
    xml.openElement("c:bubbleChart");
    xml.selfClosingElement("c:varyColors", { val: "0" });

    for (let i = 0; i < chart.series.length; i++) {
      const series = chart.series[i];
      xml.openElement("c:ser");
      xml.selfClosingElement("c:idx", { val: String(i) });
      xml.selfClosingElement("c:order", { val: String(i) });
      this._generateSeriesTitle(xml, series);
      this._writeXValNumRef(xml, series);
      this._writeYValNumRef(xml, series);
      this._writeBubbleSize(xml, series);
      xml.closeElement("c:ser");
    }
  } else {
    xml.openElement("c:scatterChart");
    xml.selfClosingElement("c:scatterStyle", { val: chart.scatterStyle });

    for (let i = 0; i < chart.series.length; i++) {
      const series = chart.series[i];
      xml.openElement("c:ser");
      xml.selfClosingElement("c:idx", { val: String(i) });
      xml.selfClosingElement("c:order", { val: String(i) });
      this._generateSeriesTitle(xml, series);
      this._writeXValNumRef(xml, series);
      this._writeNumRefVal(xml, series);
      xml.closeElement("c:ser");
    }
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showVal", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });

  if (isBubble) {
    xml.closeElement("c:bubbleChart");
  } else {
    xml.closeElement("c:scatterChart");
  }

  // Both axes are value axes for scatter/bubble
  this._generateValueAxis(xml, "b", AXIS_CAT, AXIS_VAL);
  this._generateValueAxis(xml, "l", AXIS_VAL, AXIS_CAT);
}
```

- [ ] **Step 7: Correr tests — deben pasar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: PASS.

- [ ] **Step 8: Commit**

```bash
git add packages/han-xlsx-core/src/xform/chart-xform.ts packages/han-xlsx-core/src/xform/chart-xform.test.ts
git commit -m "feat(core): implement scatter and bubble chart types"
```

---

## Task 5 — Radar y RadarFilled chart

**Files:**
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.ts`
- Modify: `packages/han-xlsx-core/src/xform/chart-xform.test.ts`

- [ ] **Step 1: Escribir tests fallidos**

```typescript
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
```

- [ ] **Step 2: Correr tests — deben fallar**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: FAIL — TypeScript error: `_generateRadarChart` no existe.

- [ ] **Step 3: Agregar `_generateRadarChart` en `chart-xform.ts`**

Después de `_generateScatterChart`:

```typescript
private _generateRadarChart(
  xml: XmlBuilder,
  chart: Chart,
  style: "marker" | "filled",
): void {
  xml.openElement("c:radarChart");
  xml.selfClosingElement("c:radarStyle", { val: style });
  xml.selfClosingElement("c:varyColors", { val: "0" });

  for (let i = 0; i < chart.series.length; i++) {
    const series = chart.series[i];
    xml.openElement("c:ser");
    xml.selfClosingElement("c:idx", { val: String(i) });
    xml.selfClosingElement("c:order", { val: String(i) });
    this._generateSeriesTitle(xml, series);
    this._writeCategoryStrRef(xml, series);
    this._writeNumRefVal(xml, series);
    xml.closeElement("c:ser");
  }

  if (chart.showDataLabels) {
    xml.openElement("c:dLbls");
    xml.selfClosingElement("c:showVal", { val: "1" });
    xml.closeElement("c:dLbls");
  }

  xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
  xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });
  xml.closeElement("c:radarChart");

  this._generateCategoryAxis(xml, "b", AXIS_CAT, AXIS_VAL);
  this._generateValueAxis(xml, "l", AXIS_VAL, AXIS_CAT);
}
```

- [ ] **Step 4: Correr tests — deben pasar todos**

```
pnpm --filter @hannndler/xlsx-core test
```

Expected: PASS — todos los tests de la suite.

- [ ] **Step 5: Correr suite completa del monorepo**

```
pnpm verify
```

Expected: PASS lint + type-check + test + build + publint en los 3 paquetes.

- [ ] **Step 6: Commit final**

```bash
git add packages/han-xlsx-core/src/xform/chart-xform.ts packages/han-xlsx-core/src/xform/chart-xform.test.ts
git commit -m "feat(core): implement radar and radarFilled chart types — completes all ChartType variants"
```

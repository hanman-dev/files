// ============================================
// Chart XML Generator (DrawingML)
// Alineado con la estructura de xlsx-chart / Excel (ref-output chart1.xml)
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";
import type { Chart } from "../models/chart.js";
import type { IChartSeries } from "../models/types.js";
import type { Worksheet } from "../models/worksheet.js";
import type { Cell } from "../models/cell.js";
import {
  parseCellAddress,
  formatCellAddress,
  columnIndexToLetter,
} from "../utils/unit-converter.js";

/** IDs de eje únicos dentro de un chart part (deben coincidir entre barChart/lineChart y catAx/valAx). */
const AXIS_CAT = 918133903;
const AXIS_VAL = 918140143;
const AXIS_SER = 918140144;

export class ChartXform {
  private _charts: Chart[];
  private _sheetName: string;
  private _worksheet?: Worksheet;

  constructor(charts: Chart[], sheetName: string, worksheet?: Worksheet) {
    this._charts = charts;
    this._sheetName = sheetName;
    this._worksheet = worksheet;
  }

  generate(): string {
    if (this._charts.length === 0) {
      return "";
    }

    const chart = this._charts[0];

    const xml = new XmlBuilder();
    xml.declaration();

    xml.openElement("c:chartSpace", {
      "xmlns:c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "xmlns:r":
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    });

    xml.selfClosingElement("c:date1904", { val: "0" });
    xml.selfClosingElement("c:lang", { val: "en-US" });
    xml.selfClosingElement("c:roundedCorners", { val: "0" });

    xml.openElement("c:chart");

    // Orden CT_Chart (ECMA / Excel): título y autoTitleDeleted antes de plotArea.
    if (chart.title) {
      this._generateChartTitle(xml, chart.title);
      xml.selfClosingElement("c:autoTitleDeleted", { val: "0" });
    } else {
      xml.selfClosingElement("c:autoTitleDeleted", { val: "1" });
    }

    xml.openElement("c:plotArea");
    xml.selfClosingElement("c:layout");

    switch (chart.type) {
      case "bar":        this._generateBarChart(xml, chart);   break;
      case "bar3D":      this._generateBar3DChart(xml, chart); break;
      case "line":       this._generateLineChart(xml, chart);  break;
      case "line3D":     this._generateLine3DChart(xml, chart); break;
      case "pie":        this._generatePieChart(xml, chart);   break;
      case "pie3D":      this._generatePie3DChart(xml, chart); break;
      case "area":       this._generateAreaChart(xml, chart);  break;
      case "scatter":    this._generateScatterChart(xml, chart); break;
      case "radar":       this._generateRadarChart(xml, chart, "marker"); break;
      case "radarFilled": this._generateRadarChart(xml, chart, "filled"); break;
    }

    xml.closeElement("c:plotArea");

    if (chart.showLegend) {
      xml.openElement("c:legend");
      xml.selfClosingElement("c:legendPos", { val: "r" });
      xml.selfClosingElement("c:layout");
      xml.closeElement("c:legend");
    }

    xml.selfClosingElement("c:plotVisOnly", { val: "1" });
    xml.selfClosingElement("c:dispBlanksAs", { val: "gap" });
    xml.selfClosingElement("c:showDLblsOverMax", { val: "0" });

    xml.closeElement("c:chart");

    xml.openElement("c:printSettings");
    xml.selfClosingElement("c:headerFooter");
    xml.selfClosingElement("c:pageMargins", {
      b: "0.75",
      l: "0.7",
      r: "0.7",
      t: "0.75",
      header: "0.3",
      footer: "0.3",
    });
    xml.selfClosingElement("c:pageSetup");
    xml.closeElement("c:printSettings");

    xml.closeElement("c:chartSpace");

    return xml.toString();
  }

  private _sheetFormula(rangeA1: string): string {
    const q = quoteSheetNameForFormula(this._sheetName);
    const abs = toAbsoluteA1Range(rangeA1);
    return `${q}!${abs}`;
  }

  private _generateChartTitle(xml: XmlBuilder, title: string): void {
    xml.openElement("c:title");
    xml.openElement("c:tx");
    xml.openElement("c:rich");
    xml.selfClosingElement("a:bodyPr");
    xml.selfClosingElement("a:lstStyle");
    xml.openElement("a:p");
    xml.openElement("a:pPr");
    xml.selfClosingElement("a:defRPr");
    xml.closeElement("a:pPr");
    xml.openElement("a:r");
    xml.selfClosingElement("a:rPr", { lang: "en-US" });
    xml.openElement("a:t");
    xml.text(title);
    xml.closeElement("a:t");
    xml.closeElement("a:r");
    xml.closeElement("a:p");
    xml.closeElement("c:rich");
    xml.closeElement("c:tx");
    xml.selfClosingElement("c:layout");
    xml.selfClosingElement("c:overlay", { val: "0" });
    xml.closeElement("c:title");
  }

  /**
   * Título de serie: `nameRef` → strRef + strCache (xlsx-chart); si no, `name` → c:v literal.
   */
  private _generateSeriesTitle(xml: XmlBuilder, series: IChartSeries): void {
    if (series.nameRef) {
      const addr = stripDollarsFromA1(series.nameRef);
      xml.openElement("c:tx");
      xml.openElement("c:strRef");
      xml.openElement("c:f");
      xml.text(this._sheetFormula(addr));
      xml.closeElement("c:f");
      xml.openElement("c:strCache");
      xml.selfClosingElement("c:ptCount", { val: "1" });
      const label =
        series.name ??
        (this._worksheet
          ? cellToChartString(this._worksheet.getCell(addr))
          : "");
      xml.openElement("c:pt", { idx: "0" });
      xml.openElement("c:v");
      xml.text(label);
      xml.closeElement("c:v");
      xml.closeElement("c:pt");
      xml.closeElement("c:strCache");
      xml.closeElement("c:strRef");
      xml.closeElement("c:tx");
      return;
    }
    if (!series.name) return;
    xml.openElement("c:tx");
    xml.openElement("c:v");
    xml.text(series.name);
    xml.closeElement("c:v");
    xml.closeElement("c:tx");
  }

  /** Categorías: c:cat → strRef con fórmula de hoja y strCache (ptCount + c:pt idx=… como en xlsx-chart). */
  private _writeCategoryStrRef(xml: XmlBuilder, series: IChartSeries): void {
    const rangeA1 = series.categories;
    xml.openElement("c:cat");
    xml.openElement("c:strRef");
    xml.openElement("c:f");
    xml.text(this._sheetFormula(rangeA1));
    xml.closeElement("c:f");
    xml.openElement("c:strCache");
    const labels =
      series.categoryLabels ?? this._readCategoryLabels(rangeA1);
    const count = labels?.length ?? countPointsInRange(rangeA1);
    xml.selfClosingElement("c:ptCount", { val: String(count) });
    if (labels) {
      for (let i = 0; i < labels.length; i++) {
        xml.openElement("c:pt", { idx: String(i) });
        xml.openElement("c:v");
        xml.text(labels[i] ?? "");
        xml.closeElement("c:v");
        xml.closeElement("c:pt");
      }
    }
    xml.closeElement("c:strCache");
    xml.closeElement("c:strRef");
    xml.closeElement("c:cat");
  }

  private _writeNumRefVal(xml: XmlBuilder, series: IChartSeries): void {
    const rangeA1 = series.values;
    const formatCode = series.valueFormatCode ?? "General";
    xml.openElement("c:val");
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
    xml.closeElement("c:val");
  }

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

  private _readCategoryLabels(rangeA1: string): string[] | undefined {
    if (!this._worksheet) return undefined;
    try {
      return readRangeAsStrings(this._worksheet, rangeA1);
    } catch {
      return undefined;
    }
  }

  private _readValueNumbers(rangeA1: string): number[] | undefined {
    if (!this._worksheet) return undefined;
    try {
      return readRangeAsNumbers(this._worksheet, rangeA1);
    } catch {
      return undefined;
    }
  }

  private _generateBarChart(xml: XmlBuilder, chart: Chart): void {
    xml.openElement("c:barChart");
    xml.selfClosingElement("c:barDir", { val: chart.barDirection });
    xml.selfClosingElement("c:grouping", { val: chart.barGrouping });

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

    xml.closeElement("c:barChart");

    const col = chart.barDirection === "col";
    this._generateCategoryAxis(xml, col ? "b" : "l", AXIS_CAT, AXIS_VAL);
    this._generateValueAxis(xml, col ? "l" : "b", AXIS_VAL, AXIS_CAT);
  }

  private _generateLineChart(xml: XmlBuilder, chart: Chart): void {
    xml.openElement("c:lineChart");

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

    xml.selfClosingElement("c:axId", { val: String(AXIS_CAT) });
    xml.selfClosingElement("c:axId", { val: String(AXIS_VAL) });

    xml.closeElement("c:lineChart");

    this._generateCategoryAxis(xml, "b", AXIS_CAT, AXIS_VAL);
    this._generateValueAxis(xml, "l", AXIS_VAL, AXIS_CAT);
  }

  private _generatePieChart(xml: XmlBuilder, chart: Chart): void {
    xml.openElement("c:pieChart");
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

    xml.closeElement("c:pieChart");
  }

  private _generateCategoryAxis(
    xml: XmlBuilder,
    axPos: "b" | "l",
    axId: number,
    crossAxId: number,
  ): void {
    xml.openElement("c:catAx");
    xml.selfClosingElement("c:axId", { val: String(axId) });
    xml.openElement("c:scaling");
    xml.selfClosingElement("c:orientation", { val: "minMax" });
    xml.closeElement("c:scaling");
    xml.selfClosingElement("c:axPos", { val: axPos });
    xml.selfClosingElement("c:tickLblPos", { val: "nextTo" });
    xml.selfClosingElement("c:crossAx", { val: String(crossAxId) });
    xml.selfClosingElement("c:crosses", { val: "autoZero" });
    xml.selfClosingElement("c:auto", { val: "1" });
    xml.selfClosingElement("c:lblAlgn", { val: "ctr" });
    xml.selfClosingElement("c:lblOffset", { val: "100" });
    xml.closeElement("c:catAx");
  }

  private _generateValueAxis(
    xml: XmlBuilder,
    axPos: "b" | "l",
    axId: number,
    crossAxId: number,
  ): void {
    xml.openElement("c:valAx");
    xml.selfClosingElement("c:axId", { val: String(axId) });
    xml.openElement("c:scaling");
    xml.selfClosingElement("c:orientation", { val: "minMax" });
    xml.closeElement("c:scaling");
    xml.selfClosingElement("c:axPos", { val: axPos });
    xml.selfClosingElement("c:majorGridlines");
    xml.selfClosingElement("c:numFmt", {
      formatCode: "General",
      sourceLinked: "1",
    });
    xml.selfClosingElement("c:tickLblPos", { val: "nextTo" });
    xml.selfClosingElement("c:crossAx", { val: String(crossAxId) });
    xml.selfClosingElement("c:crosses", { val: "autoZero" });
    xml.selfClosingElement("c:crossBetween", { val: "between" });
    xml.closeElement("c:valAx");
  }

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
        this._writeYValNumRef(xml, series);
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
    // No axes for pie charts
  }
}

// --- Fórmulas de hoja (como xlsx-chart: Sheet!$A$2:$A$5) ---

function stripDollarsFromA1(ref: string): string {
  return ref.replace(/\$/g, "").trim();
}

function quoteSheetNameForFormula(name: string): string {
  if (!name) return "''";
  const needsQuote = /[^A-Za-z0-9_.]/.test(name) || /^\d/.test(name);
  if (!needsQuote) return name;
  return `'${name.replace(/'/g, "''")}'`;
}

function toAbsoluteA1Range(range: string): string {
  const n = range.replace(/\$/g, "");
  const parts = n.split(":");
  if (parts.length === 1) {
    const { col, row } = parseCellAddress(parts[0]);
    return `$${columnIndexToLetter(col)}$${row}`;
  }
  const a = parseCellAddress(parts[0]);
  const b = parseCellAddress(parts[1]);
  return `$${columnIndexToLetter(a.col)}$${a.row}:$${columnIndexToLetter(b.col)}$${b.row}`;
}

function parseA1RangeBounds(
  range: string,
): { c1: number; r1: number; c2: number; r2: number } {
  const n = range.replace(/\$/g, "");
  const parts = n.split(":");
  if (parts.length === 1) {
    const { col, row } = parseCellAddress(parts[0]);
    return { c1: col, r1: row, c2: col, r2: row };
  }
  const a = parseCellAddress(parts[0]);
  const b = parseCellAddress(parts[1]);
  return {
    c1: Math.min(a.col, b.col),
    r1: Math.min(a.row, b.row),
    c2: Math.max(a.col, b.col),
    r2: Math.max(a.row, b.row),
  };
}

function countPointsInRange(range: string): number {
  const { c1, r1, c2, r2 } = parseA1RangeBounds(range);
  const cols = c2 - c1 + 1;
  const rows = r2 - r1 + 1;
  return cols * rows;
}

function cellToChartString(cell: Cell): string {
  const v = cell.value;
  if (v.value === null || v.value === undefined) return "";
  switch (v.type) {
    case "number":
      return String(v.value);
    case "string":
      return String(v.value);
    case "boolean":
      return v.value ? "TRUE" : "FALSE";
    case "formula":
      return "";
    default:
      return "";
  }
}

function cellToChartNumber(cell: Cell): number {
  const v = cell.value;
  if (v.type === "number" && typeof v.value === "number") return v.value;
  if (v.type === "string" && v.value !== null) {
    const n = parseFloat(String(v.value));
    return Number.isFinite(n) ? n : 0;
  }
  if (v.type === "boolean" && typeof v.value === "boolean")
    return v.value ? 1 : 0;
  return 0;
}

function readRangeAsStrings(ws: Worksheet, range: string): string[] {
  const { c1, r1, c2, r2 } = parseA1RangeBounds(range);
  const out: string[] = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const addr = formatCellAddress(c, r);
      out.push(cellToChartString(ws.getCell(addr)));
    }
  }
  return out;
}

function readRangeAsNumbers(ws: Worksheet, range: string): number[] {
  const { c1, r1, c2, r2 } = parseA1RangeBounds(range);
  const out: number[] = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const addr = formatCellAddress(c, r);
      out.push(cellToChartNumber(ws.getCell(addr)));
    }
  }
  return out;
}

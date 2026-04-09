// ============================================
// XLSX Core - Main Entry Point
// ============================================

// Models
export { Workbook } from "./models/workbook.js";
export { Worksheet } from "./models/worksheet.js";
export { Row } from "./models/row.js";
export { Column } from "./models/column.js";
export { Cell } from "./models/cell.js";
export { Chart } from "./models/chart.js";
export { Style, StyleManager } from "./models/style.js";

// Types
export type {
  CellValueType,
  ICellValue,
  ErrorValue,
  IFontStyle,
  IFillStyle,
  IBorderStyle,
  IBorderSides,
  IAlignmentStyle,
  INumberFormat,
  IStyleConfig,
  ChartType,
  IChartPosition,
  IChartSeries,
  IChartConfig,
  IWorksheetConfig,
  IMergeCell,
  IColumnConfig,
  IRowConfig,
  IDocumentMetadata,
  IWorkbookConfig,
  IBuildOptions,
  IBuildStats,
  IXmlPart,
  IRelationship,
} from "./models/types.js";

// Main Builder class
import { Workbook } from "./models/workbook.js";
import type { IWorkbookConfig, IBuildOptions } from "./models/types.js";

export class XlsxBuilder {
  private _workbook: Workbook;

  constructor(config?: IWorkbookConfig) {
    this._workbook = new Workbook(config);
  }

  // Workbook operations
  get workbook(): Workbook {
    return this._workbook;
  }

  addWorksheet(
    name: string,
    config?: Partial<import("./models/types.js").IWorksheetConfig>,
  ): import("./models/worksheet.js").Worksheet {
    return this._workbook.addWorksheet(name, config);
  }

  getWorksheet(
    name: string,
  ): import("./models/worksheet.js").Worksheet | undefined {
    return this._workbook.getWorksheet(name);
  }

  setMetadata(meta: import("./models/types.js").IDocumentMetadata): this {
    this._workbook.setMetadata(meta);
    return this;
  }

  // Build operations
  build(options?: IBuildOptions): ArrayBuffer {
    return this._workbook.build(options);
  }
}

// Default export
export { Workbook as default };

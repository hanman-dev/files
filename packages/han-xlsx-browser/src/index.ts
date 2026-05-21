// ============================================
// XLSX Browser Wrapper
// ============================================

import {
  XlsxBuilder as CoreBuilder,
  Workbook,
  Worksheet,
  Cell,
  Chart,
  Style,
  StyleManager,
} from "@hannndler/xlsx-core";
import type { IWorkbookConfig, IBuildOptions } from "@hannndler/xlsx-core";
import saveAs from "file-saver";

/** Clase base del core (sin APIs de navegador). Útil para tipos o composición. */
export { XlsxBuilder as XlsxBuilderCore } from "@hannndler/xlsx-core";

// Re-export all core types and classes
export {
  Workbook,
  Worksheet,
  Cell,
  Chart,
  Style,
  StyleManager,
} from "@hannndler/xlsx-core";
export type {
  CellValueType,
  ICellValue,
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
  IDocumentMetadata,
  IWorkbookConfig,
  IBuildOptions,
  IBuildStats,
} from "@hannndler/xlsx-core";

// Extended Builder with Browser methods
export class XlsxBuilder extends CoreBuilder {
  // ============================================
  // Browser specific methods
  // ============================================

  /**
   * Download the workbook in the browser
   */
  saveAs(fileName: string = "workbook.xlsx", options?: IBuildOptions): void {
    const buffer = this.build(options);
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, fileName);
  }

  /**
   * Get the workbook as a Blob
   */
  toBlob(options?: IBuildOptions): Blob {
    const buffer = this.build(options);
    return new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }

  /**
   * Get the workbook as a URL for use in <img> tags or downloads
   */
  toURL(options?: IBuildOptions): string {
    const blob = this.toBlob(options);
    return URL.createObjectURL(blob);
  }

  /**
   * Clean up URL created with toURL()
   */
  revokeURL(url: string): void {
    URL.revokeObjectURL(url);
  }
}

// Default export
export { XlsxBuilder as default };

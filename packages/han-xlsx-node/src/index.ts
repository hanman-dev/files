// ============================================
// XLSX Node.js Wrapper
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

// Extended Builder with Node.js methods
export class XlsxBuilder extends CoreBuilder {
  // ============================================
  // Node.js specific methods
  // ============================================

  /**
   * Save the workbook to a file path
   */
  async saveToPath(filePath: string, options?: IBuildOptions): Promise<void> {
    const buffer = this.build(options);
    await this._writeFile(filePath, buffer);
  }

  /**
   * Get the workbook as a Node.js Buffer
   */
  toBuffer(options?: IBuildOptions): Buffer {
    const arrayBuffer = this.build(options);
    return Buffer.from(arrayBuffer);
  }

  /**
   * Get a writable stream for the workbook
   */
  toStream(options?: IBuildOptions): NodeJS.WritableStream {
    const buffer = this.build(options);
    const { Writable } = require("stream");

    const stream = Writable.from(async (chunk, encoding, callback) => {
      try {
        // This is a simplified implementation
        // For true streaming, we'd need to stream from the ZIP directly
        callback();
      } catch (err) {
        callback(err);
      }
    });

    // Write the buffer to the stream immediately
    setImmediate(() => {
      stream.write(Buffer.from(buffer));
      stream.end();
    });

    return stream;
  }

  /**
   * Write ArrayBuffer to file
   */
  private async _writeFile(
    filePath: string,
    buffer: ArrayBuffer,
  ): Promise<void> {
    const fs = await import("fs/promises");
    const path = await import("path");

    // Create directory if it doesn't exist
    const dir = path.dirname(filePath);
    await fs.mkdir(dir, { recursive: true });

    // Write file
    const nodeBuffer = Buffer.from(buffer);
    await fs.writeFile(filePath, nodeBuffer);
  }
}

// Default export
export { XlsxBuilder as default };

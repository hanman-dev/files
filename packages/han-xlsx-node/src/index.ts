// ============================================
// XLSX Node.js Wrapper
// ============================================

import { Readable } from "node:stream";
import {
  XlsxBuilder as CoreBuilder,
  Workbook,
  Worksheet,
  Cell,
  Chart,
  Style,
  StyleManager,
} from "@hannndler/xlsx-core";
import type { IBuildOptions } from "@hannndler/xlsx-core";

/** Clase base del core (sin APIs de Node). Útil para tipos o composición. */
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

// Extended Builder with Node.js methods
export class XlsxBuilder extends CoreBuilder {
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
   * Stream de lectura con el .xlsx ya generado en memoria.
   * (Streaming real del ZIP requeriría soporte en el core.)
   */
  toReadableStream(options?: IBuildOptions): Readable {
    const buf = Buffer.from(this.build(options));
    return Readable.from([buf]);
  }

  /**
   * @deprecated Usar {@link toReadableStream}. El XLSX no es un `WritableStream`.
   */
  toStream(options?: IBuildOptions): Readable {
    return this.toReadableStream(options);
  }

  private async _writeFile(
    filePath: string,
    buffer: ArrayBuffer,
  ): Promise<void> {
    const fs = await import("fs/promises");
    const path = await import("path");

    const dir = path.dirname(filePath);
    await fs.mkdir(dir, { recursive: true });

    const nodeBuffer = Buffer.from(buffer);
    await fs.writeFile(filePath, nodeBuffer);
  }
}

export { XlsxBuilder as default };

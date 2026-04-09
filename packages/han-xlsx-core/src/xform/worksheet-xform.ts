// ============================================
// Worksheet XML Generator
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";
import type { Worksheet } from "../models/worksheet.js";
import type { StyleManager } from "../models/style.js";
import { columnIndexToLetter } from "../utils/unit-converter.js";

export class WorksheetXform {
  private _worksheet: Worksheet;
  private _styleManager: StyleManager;
  private _sharedStrings: string[];

  constructor(
    worksheet: Worksheet,
    styleManager: StyleManager,
    sharedStrings: string[],
  ) {
    this._worksheet = worksheet;
    this._styleManager = styleManager;
    this._sharedStrings = sharedStrings;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    xml.openElement("worksheet", {
      xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "xmlns:r":
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    });

    // sheetPr solo si hay color de pestaña (tabColor vacío no es válido en muchos lectores)
    if (this._worksheet.tabColor) {
      xml.openElement("sheetPr");
      xml.openElement("tabColor");
      xml.openElement("rgbColor", { val: this._worksheet.tabColor });
      xml.closeElement("rgbColor");
      xml.closeElement("tabColor");
      xml.closeElement("sheetPr");
    }

    // Dimensions
    const range = this._worksheet.usedRange;
    xml.openElement("dimension", {
      ref: `${columnIndexToLetter(range.fromCol)}${range.fromRow}:${columnIndexToLetter(range.toCol)}${range.toRow}`,
    });
    xml.closeElement("dimension");

    // Un solo sheetViews (maxOccurs=1). showGridLines en sheetView, no un segundo bloque al final.
    xml.openElement("sheetViews");
    const sheetViewAttrs: Record<string, string> = { workbookViewId: "0" };
    if (!this._worksheet.showGridLines) {
      sheetViewAttrs.showGridLines = "0";
    }
    xml.openElement("sheetView", sheetViewAttrs);
    if (this._worksheet.zoom) {
      xml.selfClosingElement("zoom", { scale: String(this._worksheet.zoom) });
    }

    // Freeze panes
    if (this._worksheet.freezePanes) {
      const { row, col } = this._worksheet.freezePanes;
      xml.openElement("pane", {
        xSplit: col > 0 ? String(col) : "0",
        ySplit: row > 0 ? String(row) : "0",
        topLeftCell: columnIndexToLetter(col) + String(row + 1),
        activePane:
          col > 0 && row > 0
            ? "bottomRight"
            : row > 0
              ? "bottomLeft"
              : "topRight",
        state: "frozen",
      });
      xml.closeElement("pane");
    }

    xml.closeElement("sheetView");
    xml.closeElement("sheetViews");

    // Sheet format properties
    xml.openElement("sheetFormatPr", {
      defaultRowHeight: String(this._worksheet.defaultRowHeight),
      defaultColWidth: String(this._worksheet.defaultColWidth),
    });
    xml.closeElement("sheetFormatPr");

    // Columns
    if (this._worksheet.columns.size > 0) {
      xml.openElement("cols");
      for (const col of this._worksheet.columns.values()) {
        if (col.width) {
          xml.selfClosingElement("col", {
            min: String(col.index + 1),
            max: String(col.index + 1),
            width: String(col.width),
            customWidth: "1",
          });
        }
      }
      xml.closeElement("cols");
    }

    // Sheet data (rows and cells)
    xml.openElement("sheetData");

    for (const row of this._worksheet.rows.values()) {
      const rowAttrs: Record<string, string> = { r: String(row.rowNumber) };
      if (row.height !== undefined && row.height !== null) {
        rowAttrs.ht = String(row.height);
        rowAttrs.customHeight = "1";
      }
      xml.openElement("row", rowAttrs);

      for (const [colIndex, cell] of row.cells) {
        const colLetter = columnIndexToLetter(colIndex);
        const cellRef = `${colLetter}${row.rowNumber}`;

        // Build cell attributes - ONLY add t attribute for non-number types
        // Numbers should NOT have a type attribute in Excel
        const cellAttrs: Record<string, string> = { r: cellRef };
        if (cell.value.type === "string" && cell.value.value) {
          cellAttrs.t = "s"; // Shared string
        } else if (cell.value.type === "boolean") {
          cellAttrs.t = "b"; // Boolean
        } else if (cell.value.type === "error") {
          cellAttrs.t = "e"; // Error
        }

        // Apply style if present (especially for number formats)
        // Note: cellXfs starts with default style at index 0, so add 1 to style index
        if (cell.style) {
          const styleId = this._styleManager.addStyle(cell.style);
          cellAttrs.s = String(styleId + 1); // +1 because cellXfs has default at index 0
        }

        xml.openElement("c", cellAttrs);

        // Value - use TEXT CONTENT not attribute
        if (cell.value.type === "string" && cell.value.value) {
          // Check if it's in shared strings
          const ssIndex = this._sharedStrings.indexOf(
            cell.value.value as string,
          );
          let ssIdx: number;
          if (ssIndex >= 0) {
            ssIdx = ssIndex;
          } else {
            // Add to shared strings
            ssIdx = this._sharedStrings.length;
            this._sharedStrings.push(cell.value.value as string);
          }
          xml.openElement("v");
          xml.text(String(ssIdx));
          xml.closeElement("v");
        } else if (cell.value.type === "number") {
          xml.openElement("v");
          xml.text(String(cell.value.value));
          xml.closeElement("v");
        } else if (cell.value.type === "boolean") {
          xml.openElement("v");
          xml.text(cell.value.value ? "1" : "0");
          xml.closeElement("v");
        } else if (cell.value.type === "formula") {
          xml.openElement("f", { eq: cell.value.formula });
          xml.text(cell.value.formula || "");
          xml.closeElement("f");
        } else if (cell.value.type === "error" && cell.value.value) {
          xml.openElement("v");
          xml.text((cell.value.value as { code: string }).code || "");
          xml.closeElement("v");
        }

        // Style is already applied via cellAttrs.s above
        xml.closeElement("c");
      }

      xml.closeElement("row");
    }

    xml.closeElement("sheetData");

    // Merge cells
    if (this._worksheet.mergeCells.length > 0) {
      xml.openElement("mergeCells");
      for (const merge of this._worksheet.mergeCells) {
        xml.selfClosingElement("mergeCell", {
          ref: `${merge.start}:${merge.end}`,
        });
      }
      xml.closeElement("mergeCells");
    }

    // Auto filter
    if (this._worksheet.autoFilter) {
      xml.openElement("autoFilter", {
        ref: `${this._worksheet.autoFilter.from}:${this._worksheet.autoFilter.to}`,
      });
      xml.closeElement("autoFilter");
    }

    // OOXML: pageMargins y pageSetup van *antes* de drawing (orden estricto, ver xlsx-chart ref-output).
    const hasChart = this._worksheet.charts.length > 0;
    if (this._worksheet.pageMargins) {
      const m = this._worksheet.pageMargins;
      xml.openElement("pageMargins", {
        left: String(m.left),
        right: String(m.right),
        top: String(m.top),
        bottom: String(m.bottom),
        header: String(m.header),
        footer: String(m.footer),
      });
      xml.closeElement("pageMargins");
    } else if (hasChart) {
      xml.openElement("pageMargins", {
        left: "0.7",
        right: "0.7",
        top: "0.75",
        bottom: "0.75",
        header: "0.3",
        footer: "0.3",
      });
      xml.closeElement("pageMargins");
    }

    if (this._worksheet.pageOrientation) {
      xml.selfClosingElement("pageSetup", {
        orientation: this._worksheet.pageOrientation,
      });
    }

    if (hasChart) {
      xml.selfClosingElement("drawing", {
        "r:id": "rId1",
        "xmlns:r":
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      });
    }

    // Close worksheet
    xml.closeElement("worksheet");

    return xml.toString();
  }
}

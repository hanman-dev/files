// ============================================
// Workbook XML Generator
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";
import type { Worksheet } from "../models/worksheet.js";
import type { IDocumentMetadata } from "../models/types.js";

export class WorkbookXform {
  private _worksheets: Map<string, Worksheet>;
  private _metadata: IDocumentMetadata;

  constructor(worksheets: Map<string, Worksheet>, metadata: IDocumentMetadata) {
    this._worksheets = worksheets;
    this._metadata = metadata;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    xml.openElement("workbook", {
      xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "xmlns:r":
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    });

    // Workbook properties
    xml.openElement("workbookPr");
    xml.selfClosingElement("absPath", { url: "" });
    xml.closeElement("workbookPr");

    // Workbook view
    xml.openElement("bookViews");
    xml.openElement("workbookView");
    xml.closeElement("workbookView");
    xml.closeElement("bookViews");

    // Sheets
    xml.openElement("sheets");

    let sheetIndex = 1;
    for (const [name, worksheet] of this._worksheets) {
      xml.selfClosingElement("sheet", {
        name: name,
        sheetId: String(sheetIndex),
        "r:id": `rId${sheetIndex}`,
      });
      sheetIndex++;
    }

    xml.closeElement("sheets");

    // Close workbook
    xml.closeElement("workbook");

    return xml.toString();
  }
}

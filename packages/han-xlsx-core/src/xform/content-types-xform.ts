// ============================================
// Content Types XML Generator
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";
import type { Worksheet } from "../models/worksheet.js";

export class ContentTypesXform {
  private _worksheetCount: number;
  private _worksheets: Map<string, Worksheet>;

  constructor(worksheets: Map<string, Worksheet>) {
    this._worksheetCount = worksheets.size;
    this._worksheets = worksheets;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    // Open Types element
    xml.openElement("Types", {
      xmlns: "http://schemas.openxmlformats.org/package/2006/content-types",
    });

    // Default extensions
    xml.selfClosingElement("Default", {
      Extension: "bin",
      ContentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
    });
    xml.selfClosingElement("Default", {
      Extension: "rels",
      ContentType: "application/vnd.openxmlformats-package.relationships+xml",
    });
    xml.selfClosingElement("Default", {
      Extension: "xml",
      ContentType: "application/xml",
    });

    // Workbook
    xml.selfClosingElement("Override", {
      PartName: "/xl/workbook.xml",
      ContentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    });

    // Worksheets
    for (let i = 1; i <= this._worksheetCount; i++) {
      xml.selfClosingElement("Override", {
        PartName: `/xl/worksheets/sheet${i}.xml`,
        ContentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
      });
    }

    // Theme
    xml.selfClosingElement("Override", {
      PartName: "/xl/theme/theme1.xml",
      ContentType: "application/vnd.openxmlformats-officedocument.theme+xml",
    });

    // Styles
    xml.selfClosingElement("Override", {
      PartName: "/xl/styles.xml",
      ContentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
    });

    // Shared Strings
    xml.selfClosingElement("Override", {
      PartName: "/xl/sharedStrings.xml",
      ContentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
    });

    // Drawings and Charts (per worksheet)
    let wsIndex = 1;
    for (const worksheet of this._worksheets.values()) {
      if (worksheet.charts.length > 0) {
        xml.selfClosingElement("Override", {
          PartName: `/xl/drawings/drawing${wsIndex}.xml`,
          ContentType:
            "application/vnd.openxmlformats-officedocument.drawing+xml",
        });

        xml.selfClosingElement("Override", {
          PartName: `/xl/charts/chart${wsIndex}.xml`,
          ContentType:
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        });
      }
      wsIndex++;
    }

    // Document properties
    xml.selfClosingElement("Override", {
      PartName: "/docProps/core.xml",
      ContentType: "application/vnd.openxmlformats-package.core-properties+xml",
    });
    xml.selfClosingElement("Override", {
      PartName: "/docProps/app.xml",
      ContentType:
        "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    });

    // Close Types
    xml.closeElement("Types");

    return xml.toString();
  }
}

// ============================================
// Style XML Generator - Full support for all number formats
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";
import type { StyleManager } from "../models/style.js";

// Excel built-in number format IDs
const BUILTIN_FORMATS: Record<string, number> = {
  General: 0,
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 5,
  "0.00%": 6,
  "0.00E+00": 7,
  "mm/dd/yyyy": 9,
  "d-mmm-yy": 10,
  "d-mmm": 11,
  "mmm-yy": 12,
  "h:mm:ss AM/PM": 13,
  "h:mm": 14,
  "h:mm:ss": 15,
  "m/d/yy h:mm": 16,
  "#,##0_);(#,##0)": 17,
  "#,##0_);[Red](#,##0)": 18,
  "#,##0.00_);(#,##0.00)": 19,
  "#,##0.00_);[Red](#,##0.00)": 20,
  "mm:ss": 21,
  "[h]:mm:ss": 22,
  "mmss.0": 23,
  "##0.0E+0": 24,
  "@": 25,
};

// Custom format start ID
const CUSTOM_FORMAT_START = 164;

export class StyleXform {
  private _styleManager: StyleManager;
  private _numFmtIdMap: Map<string, number> = new Map();
  private _nextCustomId: number = CUSTOM_FORMAT_START;

  constructor(styleManager: StyleManager) {
    this._styleManager = styleManager;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    // Build numFmtId map from styles first
    this.buildNumFmtIdMap();

    // Get custom formats
    const customFormats = this.getCustomFormats();

    xml.openElement("styleSheet", {
      xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
      "mc:Ignorable": "x14ac x16r2",
      "xmlns:x14ac":
        "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
      "xmlns:x16r2":
        "http://schemas.microsoft.com/office/spreadsheetml/2015/02/ext",
    });

    // numFmts section
    if (customFormats.length > 0) {
      xml.openElement("numFmts", { count: String(customFormats.length) });
      for (const fmt of customFormats) {
        xml.selfClosingElement("numFmt", {
          numFmtId: String(fmt.id),
          formatCode: this.escapeXml(fmt.formatCode),
        });
      }
      xml.closeElement("numFmts");
    }

    // Fonts
    xml.openElement("fonts", { count: "1", "x14ac:knownFonts": "1" });
    xml.openElement("font");
    xml.openElement("sz", { val: "11" });
    xml.closeElement("sz");
    xml.openElement("name", { val: "Calibri" });
    xml.closeElement("name");
    xml.closeElement("font");
    xml.closeElement("fonts");

    // Fills
    xml.openElement("fills", { count: "2" });
    xml.openElement("fill");
    xml.selfClosingElement("patternFill", { patternType: "none" });
    xml.closeElement("fill");
    xml.openElement("fill");
    xml.selfClosingElement("patternFill", { patternType: "gray125" });
    xml.closeElement("fill");
    xml.closeElement("fills");

    // Borders
    xml.openElement("borders", { count: "1" });
    xml.openElement("border");
    xml.selfClosingElement("left");
    xml.selfClosingElement("right");
    xml.selfClosingElement("top");
    xml.selfClosingElement("bottom");
    xml.selfClosingElement("diagonal");
    xml.closeElement("border");
    xml.closeElement("borders");

    // Cell Style XFs
    xml.openElement("cellStyleXfs", { count: "1" });
    xml.openElement("xf", {
      numFmtId: "0",
      fontId: "0",
      fillId: "0",
      borderId: "0",
    });
    xml.closeElement("xf");
    xml.closeElement("cellStyleXfs");

    // Cell XFs
    const styles = this._styleManager.styles;
    const cellXfsCount = Math.max(1, styles.size);

    xml.openElement("cellXfs", { count: String(cellXfsCount) });

    // Default style
    xml.openElement("xf", {
      numFmtId: "0",
      fontId: "0",
      fillId: "0",
      borderId: "0",
      xfId: "0",
    });
    xml.closeElement("xf");

    // Generate styles
    for (let i = 0; i < styles.size; i++) {
      const style = styles.get(i);
      if (style) {
        this.renderStyleXml(xml, style);
      }
    }

    xml.closeElement("cellXfs");
    xml.closeElement("styleSheet");

    return xml.toString();
  }

  private buildNumFmtIdMap(): void {
    const styles = this._styleManager.styles;
    for (const style of styles.values()) {
      if (style.numberFormat && style.numberFormat.formatCode) {
        this.getNumFmtId(style.numberFormat.formatCode);
      }
    }
  }

  private escapeXml(str: string): string {
    return str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  private getCustomFormats(): Array<{ id: number; formatCode: string }> {
    const customFormats: Array<{ id: number; formatCode: string }> = [];
    for (const [formatCode, id] of this._numFmtIdMap.entries()) {
      if (id >= CUSTOM_FORMAT_START) {
        customFormats.push({ id, formatCode });
      }
    }
    return customFormats.sort((a, b) => a.id - b.id);
  }

  private renderStyleXml(xml: XmlBuilder, style: any): void {
    let numFmtId = "0";
    if (style.numberFormat && style.numberFormat.formatCode) {
      numFmtId = String(this.getNumFmtId(style.numberFormat.formatCode));
    }

    xml.openElement("xf", {
      numFmtId,
      fontId: "0",
      fillId: "0",
      borderId: "0",
      xfId: "0",
    });

    if (style.font) {
      xml.openElement("font");
      if (style.font.name) {
        xml.openElement("name", { val: style.font.name });
        xml.closeElement("name");
      }
      if (style.font.size) {
        xml.openElement("sz", { val: String(style.font.size) });
        xml.closeElement("sz");
      }
      if (style.font.bold) xml.selfClosingElement("b");
      if (style.font.italic) xml.selfClosingElement("i");
      if (style.font.underline) xml.selfClosingElement("u");
      if (style.font.color) {
        xml.openElement("color", { rgb: style.font.color });
        xml.closeElement("color");
      }
      xml.closeElement("font");
    }

    if (style.fill) {
      xml.openElement("fill");
      xml.openElement("patternFill", {
        patternType: style.fill.type || "solid",
      });
      if (style.fill.fgColor) {
        xml.selfClosingElement("fgColor", { rgb: style.fill.fgColor });
      }
      if (style.fill.bgColor) {
        xml.selfClosingElement("bgColor", { rgb: style.fill.bgColor });
      }
      xml.closeElement("patternFill");
      xml.closeElement("fill");
    }

    if (style.border) {
      xml.openElement("border");
      xml.selfClosingElement("left", {
        style: style.border.left?.style || "thin",
      });
      xml.selfClosingElement("right", {
        style: style.border.right?.style || "thin",
      });
      xml.selfClosingElement("top", {
        style: style.border.top?.style || "thin",
      });
      xml.selfClosingElement("bottom", {
        style: style.border.bottom?.style || "thin",
      });
      xml.selfClosingElement("diagonal");
      xml.closeElement("border");
    }

    if (style.alignment) {
      const attrs: Record<string, string> = {};
      if (style.alignment.horizontal)
        attrs.horizontal = style.alignment.horizontal;
      if (style.alignment.vertical) attrs.vertical = style.alignment.vertical;
      if (style.alignment.wrapText) attrs.wrapText = "1";
      if (style.alignment.rotation !== undefined)
        attrs.rotation = String(style.alignment.rotation);
      xml.selfClosingElement("alignment", attrs);
    }

    xml.closeElement("xf");
  }

  getNumFmtId(formatCode: string): number {
    if (this._numFmtIdMap.has(formatCode)) {
      return this._numFmtIdMap.get(formatCode)!;
    }
    if (BUILTIN_FORMATS[formatCode] !== undefined) {
      this._numFmtIdMap.set(formatCode, BUILTIN_FORMATS[formatCode]);
      return BUILTIN_FORMATS[formatCode];
    }
    const id = this._nextCustomId++;
    this._numFmtIdMap.set(formatCode, id);
    return id;
  }
}

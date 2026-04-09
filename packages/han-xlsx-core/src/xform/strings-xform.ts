// ============================================
// Shared Strings XML Generator
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";

export class StringsXform {
  private _strings: string[];

  constructor(strings: string[]) {
    this._strings = strings;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    xml.openElement("sst", {
      xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      count: String(this._strings.length),
      uniqueCount: String(this._strings.length),
    });

    for (const str of this._strings) {
      xml.openElement("si");
      xml.openElement("t");
      xml.text(str);
      xml.closeElement("t");
      xml.closeElement("si");
    }

    xml.closeElement("sst");

    return xml.toString();
  }
}

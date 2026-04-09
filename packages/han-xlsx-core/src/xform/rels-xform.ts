// ============================================
// Relationships XML Generator
// ============================================

import { XmlBuilder } from "../utils/xml-builder.js";

interface RelationshipDef {
  id: string;
  type: string;
  target: string;
}

export class RelsXform {
  private _relationships: RelationshipDef[] = [];

  addRelationship(id: string, type: string, target: string): this {
    this._relationships.push({ id, type, target });
    return this;
  }

  generate(): string {
    const xml = new XmlBuilder();
    xml.declaration();

    xml.openElement("Relationships", {
      xmlns: "http://schemas.openxmlformats.org/package/2006/relationships",
    });

    for (const rel of this._relationships) {
      xml.selfClosingElement("Relationship", {
        Id: rel.id,
        Type: rel.type,
        Target: rel.target,
      });
    }

    xml.closeElement("Relationships");

    return xml.toString();
  }

  reset(): this {
    this._relationships = [];
    return this;
  }
}

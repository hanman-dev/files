// ============================================
// Drawing XML Generator (Chart positioning)
// ============================================
// Formato compacto en una línea, igual que Excel / xlsx-chart ref-output.
// Evita saltos de línea raros del XmlBuilder que algunas versiones de Excel
// rechazan al validar SpreadsheetDrawing.

import type { Chart } from "../models/chart.js";
import { parseCellAddress } from "../utils/unit-converter.js";

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/"/g, "&quot;");
}

export class DrawingXform {
  private _charts: Chart[];
  private _chartIndex: number;

  constructor(charts: Chart[], chartIndex: number = 1) {
    this._charts = charts;
    this._chartIndex = chartIndex;
  }

  generate(): string {
    if (this._charts.length === 0) {
      return "";
    }

    const chart = this._charts[0];
    const cellFrom = parseCellAddress(chart.position.fromCell);
    const cellTo = parseCellAddress(chart.position.toCell);
    const fromCol = cellFrom.col;
    const fromRow = cellFrom.row - 1;
    const toCol = cellTo.col;
    const toRow = cellTo.row - 1;

    const id = this._chartIndex + 1;
    const name = escapeXmlAttr(`Chart ${this._chartIndex}`);

    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<xdr:twoCellAnchor>` +
      `<xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${toCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
      `<xdr:graphicFrame macro="">` +
      `<xdr:nvGraphicFramePr>` +
      `<xdr:cNvPr id="${id}" name="${name}"/>` +
      `<xdr:cNvGraphicFramePr/>` +
      `</xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>` +
      `</a:graphicData></a:graphic>` +
      `</xdr:graphicFrame>` +
      `<xdr:clientData/>` +
      `</xdr:twoCellAnchor>` +
      `</xdr:wsDr>`
    );
  }
}

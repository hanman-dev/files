// ============================================
// Row Model
// ============================================

import type { IStyleConfig } from "./types.js";
import { Cell } from "./cell.js";

export class Row {
  private _cells: Map<number, Cell> = new Map();
  private _rowNumber: number;
  private _height?: number;
  private _hidden: boolean = false;
  private _style?: IStyleConfig;
  private _outlineLevel?: number;
  private _collapsed?: boolean;

  constructor(rowNumber: number) {
    this._rowNumber = rowNumber;
  }

  // ============================================
  // Getters
  // ============================================

  get rowNumber(): number {
    return this._rowNumber;
  }

  get cells(): Map<number, Cell> {
    return this._cells;
  }

  get height(): number | undefined {
    return this._height;
  }

  get hidden(): boolean {
    return this._hidden;
  }

  get style(): IStyleConfig | undefined {
    return this._style;
  }

  get outlineLevel(): number | undefined {
    return this._outlineLevel;
  }

  get collapsed(): boolean | undefined {
    return this._collapsed;
  }

  // ============================================
  // Cell Access
  // ============================================

  getCell(colIndex: number): Cell {
    let cell = this._cells.get(colIndex);
    if (!cell) {
      cell = new Cell(this, colIndex);
      this._cells.set(colIndex, cell);
    }
    return cell;
  }

  getCellByAddress(address: string): Cell | undefined {
    const col = this.addressToColumn(address);
    const row = this.addressToRow(address);
    if (row === this._rowNumber && col !== null) {
      return this.getCell(col);
    }
    return undefined;
  }

  private addressToColumn(address: string): number | null {
    const match = address.match(/^([A-Z]+)(\d+)$/);
    if (!match) return null;
    const colStr = match[1];
    let col = 0;
    for (let i = 0; i < colStr.length; i++) {
      col = col * 26 + (colStr.charCodeAt(i) - 64);
    }
    return col - 1; // Convert to 0-indexed
  }

  private addressToRow(address: string): number | null {
    const match = address.match(/^([A-Z]+)(\d+)$/);
    if (!match) return null;
    return parseInt(match[2], 10);
  }

  // ============================================
  // Row Configuration
  // ============================================

  setHeight(height: number): this {
    this._height = height;
    return this;
  }

  setHidden(hidden: boolean): this {
    this._hidden = hidden;
    return this;
  }

  setStyle(style: IStyleConfig): this {
    this._style = style;
    return this;
  }

  setOutlineLevel(level: number): this {
    this._outlineLevel = level;
    return this;
  }

  setCollapsed(collapsed: boolean): this {
    this._collapsed = collapsed;
    return this;
  }

  // ============================================
  // Value Helpers
  // ============================================

  setValues(values: (string | number | boolean | null)[]): this {
    values.forEach((value, index) => {
      const cell = this.getCell(index);
      if (value === null || value === undefined) {
        cell.setString("");
      } else if (typeof value === "string") {
        cell.setString(value);
      } else if (typeof value === "number") {
        cell.setNumber(value);
      } else if (typeof value === "boolean") {
        cell.setBoolean(value);
      }
    });
    return this;
  }
}

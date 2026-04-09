// ============================================
// Cell Model
// ============================================

import type { ICellValue, IStyleConfig } from "./types.js";
import { Row } from "./row.js";

export class Cell {
  private _value: ICellValue;
  private _style: IStyleConfig | undefined;
  private _row: Row | undefined;
  private _col: number;
  private _address: string;

  constructor(row: import("./row.js").Row, colIndex: number) {
    this._row = row;
    this._col = colIndex;
    this._address = this.calculateAddress();
    this._value = { type: "string", value: null };
  }

  private calculateAddress(): string {
    if (!this._row) return "";
    const colLetter = this.columnToLetter(this._col);
    const rowNum = this._row.rowNumber;
    return `${colLetter}${rowNum}`;
  }

  private columnToLetter(col: number): string {
    let letter = "";
    let n = col;
    while (n >= 0) {
      letter = String.fromCharCode((n % 26) + 65) + letter;
      n = Math.floor(n / 26) - 1;
    }
    return letter;
  }

  // ============================================
  // Getters
  // ============================================

  get address(): string {
    return this._address;
  }

  get column(): number {
    return this._col;
  }

  get rowNumber(): number {
    return this._row?.rowNumber ?? 0;
  }

  get value(): ICellValue {
    return this._value;
  }

  get style(): IStyleConfig | undefined {
    return this._style;
  }

  // ============================================
  // Value Setters
  // ============================================

  setString(value: string): this {
    this._value = { type: "string", value };
    return this;
  }

  setNumber(value: number): this {
    this._value = { type: "number", value };
    return this;
  }

  setBoolean(value: boolean): this {
    this._value = { type: "boolean", value };
    return this;
  }

  setError(code: string): this {
    this._value = { type: "error", value: { code } };
    return this;
  }

  setFormula(formula: string): this {
    this._value = { type: "formula", value: "", formula };
    return this;
  }

  setDate(value: Date): this {
    // Excel date is days since 1900-01-00 (Excel treats 1900 as leap year)
    const excelEpoch = new Date(1899, 11, 30);
    const days = Math.floor(
      (value.getTime() - excelEpoch.getTime()) / (1000 * 60 * 60 * 24),
    );
    this._value = { type: "number", value: days };
    return this;
  }

  // ============================================
  // Style
  // ============================================

  setStyle(style: IStyleConfig): this {
    this._style = style;
    return this;
  }

  setFont(options: IStyleConfig["font"]): this {
    this._style = { ...this._style, font: options };
    return this;
  }

  setFill(color: string): this {
    this._style = {
      ...this._style,
      fill: { type: "solid", fgColor: color },
    };
    return this;
  }

  setBorder(style: NonNullable<IStyleConfig["border"]>): this {
    this._style = { ...this._style, border: style };
    return this;
  }

  setAlignment(alignment: NonNullable<IStyleConfig["alignment"]>): this {
    this._style = { ...this._style, alignment };
    return this;
  }

  setNumberFormat(format: string): this {
    this._style = {
      ...this._style,
      numberFormat: { formatCode: format },
    };
    return this;
  }
}

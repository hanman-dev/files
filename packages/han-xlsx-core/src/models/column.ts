// ============================================
// Column Model
// ============================================

import type { IStyleConfig } from "./types.js";

export class Column {
  private _index: number;
  private _width?: number;
  private _hidden: boolean = false;
  private _style?: IStyleConfig;
  private _outlineLevel?: number;
  private _collapsed?: boolean;

  constructor(colIndex: number) {
    this._index = colIndex;
  }

  // ============================================
  // Getters
  // ============================================

  get index(): number {
    return this._index;
  }

  get letter(): string {
    return this.columnToLetter(this._index);
  }

  get width(): number | undefined {
    return this._width;
  }

  set width(value: number) {
    this._width = value;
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
  // Helpers
  // ============================================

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
  // Configuration
  // ============================================

  setWidth(width: number): this {
    this._width = width;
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
}

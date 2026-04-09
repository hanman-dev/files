// ============================================
// Style Model
// ============================================

import type {
  IStyleConfig,
  IFontStyle,
  IFillStyle,
  IBorderSides,
  IAlignmentStyle,
  INumberFormat,
} from "./types.js";

export class Style implements IStyleConfig {
  font?: IFontStyle;
  fill?: IFillStyle;
  border?: IBorderSides;
  alignment?: IAlignmentStyle;
  numberFormat?: INumberFormat;
  protection?: {
    locked?: boolean;
    hidden?: boolean;
  };

  constructor(config?: IStyleConfig) {
    if (config) {
      this.font = config.font ? { ...config.font } : undefined;
      this.fill = config.fill ? { ...config.fill } : undefined;
      this.border = config.border ? { ...config.border } : undefined;
      this.alignment = config.alignment ? { ...config.alignment } : undefined;
      this.numberFormat = config.numberFormat
        ? { ...config.numberFormat }
        : undefined;
      this.protection = config.protection
        ? { ...config.protection }
        : undefined;
    }
  }

  // ============================================
  // Fluent API
  // ============================================

  setFont(options: IFontStyle): this {
    this.font = { ...this.font, ...options };
    return this;
  }

  setFill(
    fgColor: string,
    type: "solid" | "gradient" | "pattern" = "solid",
  ): this {
    this.fill = { type, fgColor };
    return this;
  }

  setBorder(border: IBorderSides): this {
    this.border = border;
    return this;
  }

  setAlignment(alignment: IAlignmentStyle): this {
    this.alignment = alignment;
    return this;
  }

  setNumberFormat(formatCode: string): this {
    this.numberFormat = { formatCode };
    return this;
  }

  // ============================================
  // Predefined Styles
  // ============================================

  static header(): Style {
    return new Style({
      font: { bold: true, size: 12, name: "Arial" },
      fill: { type: "solid", fgColor: "D9D9D9" },
      alignment: { horizontal: "center", vertical: "center" },
    });
  }

  static currency(): Style {
    return new Style({
      numberFormat: { formatCode: "#,##0.00" },
    });
  }

  static percentage(): Style {
    return new Style({
      numberFormat: { formatCode: "0%" },
    });
  }

  static date(): Style {
    return new Style({
      numberFormat: { formatCode: "yyyy-mm-dd" },
    });
  }
}

// ============================================
// Style Manager (for shared styles)
// ============================================

export class StyleManager {
  private _styles: Map<number, IStyleConfig> = new Map();
  private _styleByConfig: Map<string, number> = new Map();

  addStyle(config: IStyleConfig): number {
    const key = this.hashConfig(config);
    let index = this._styleByConfig.get(key);
    if (index !== undefined) {
      return index;
    }
    index = this._styles.size;
    this._styles.set(index, config);
    this._styleByConfig.set(key, index);
    return index;
  }

  getStyle(index: number): IStyleConfig | undefined {
    return this._styles.get(index);
  }

  get styles(): Map<number, IStyleConfig> {
    return this._styles;
  }

  private hashConfig(config: IStyleConfig): string {
    return JSON.stringify(config);
  }
}

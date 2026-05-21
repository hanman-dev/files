// ============================================
// TypeScript Interfaces for XLSX Core Models
// ============================================

// ============================================
// Cell Types
// ============================================

export type CellValueType =
  | "string"
  | "number"
  | "boolean"
  | "error"
  | "formula"
  | "inline"
  | "sharedString";

export interface ICellValue {
  type: CellValueType;
  value: string | number | boolean | ErrorValue | null;
  formula?: string;
  sharedStringIndex?: number;
}

export interface ErrorValue {
  code: string; // e.g., '#DIV/0!', '#N/A', '#REF!'
}

// ============================================
// Style Types
// ============================================

export interface IFontStyle {
  name?: string; // Font family (e.g., 'Arial', 'Calibri')
  size?: number; // Font size in points
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string; // Hex color (e.g., 'FF0000' for red)
}

export interface IFillStyle {
  type?: "solid" | "gradient" | "pattern";
  fgColor?: string; // Foreground color (hex)
  bgColor?: string; // Background color (hex)
  pattern?: string; // Pattern type for fills
}

export interface IBorderStyle {
  style?: "thin" | "medium" | "thick" | "double" | "hair" | "dash" | "dot";
  color?: string; // Border color (hex)
}

export interface IBorderSides {
  left?: IBorderStyle;
  right?: IBorderStyle;
  top?: IBorderStyle;
  bottom?: IBorderStyle;
}

export interface IAlignmentStyle {
  horizontal?:
    | "left"
    | "center"
    | "right"
    | "fill"
    | "justify"
    | "centerContinuous"
    | "distributed";
  vertical?: "top" | "center" | "bottom" | "justify" | "distributed";
  wrapText?: boolean;
  rotation?: number; // -90 to 90
  indent?: number;
}

export interface INumberFormat {
  formatCode: string; // e.g., '#,##0.00', 'yyyy-mm-dd', '0%'
  id?: number; // Internal format ID
}

// Predefined number formats for Excel
export const NumberFormats = {
  // General
  GENERAL: "General",
  TEXT: "@",

  // Numbers
  NUMBER: "0",
  NUMBER_DEC: "0.00",
  NUMBER_COMMA: "#,##0",
  NUMBER_COMMA_DEC: "#,##0.00",
  NUMBER_PERCENT: "0%",
  NUMBER_PERCENT_DEC: "0.00%",
  NUMBER_SCIENTIFIC: "0.00E+00",
  NUMBER_FRACTION: "# ?/?",

  // Currency
  CURRENCY: "$#,##0.00",
  CURRENCY_SIMPLE: "$#,##0",
  CURRENCY_EURO: "€#,##0.00",
  CURRENCY_YEN: "¥#,##0",

  // Date/Time
  DATE_SHORT: "m/d/yyyy",
  DATE_LONG: "mmmm d, yyyy",
  DATE_DMY: "dd/mm/yyyy",
  DATE_MDY: "mm/dd/yyyy",
  DATE_DAY: "d",
  DATE_MONTH: "mmmm",
  DATE_YEAR: "yyyy",
  TIME: "h:mm:ss AM/PM",
  TIME_24: "h:mm",
  TIME_SECONDS: "h:mm:ss",
  DATETIME: "m/d/yyyy h:mm",
  DATETIME_SHORT: "mm/dd/yy h:mm",

  // Special
  PHONE: "[<=9999999]###-####;(###) ###-####",
  SSN: "000-00-0000",
  ZIP: "00000",
  ZIP_EXT: "00000-0000",
} as const;

// Type for accessing predefined formats
export type NumberFormatKey = keyof typeof NumberFormats;

export interface IStyleConfig {
  font?: IFontStyle;
  fill?: IFillStyle;
  border?: IBorderSides;
  alignment?: IAlignmentStyle;
  numberFormat?: INumberFormat;
  protection?: {
    locked?: boolean;
    hidden?: boolean;
  };
}

// ============================================
// Chart Types
// ============================================

export type ChartType =
  | "bar"
  | "bar3D"
  | "line"
  | "line3D"
  | "pie"
  | "pie3D"
  | "area"
  | "scatter"
  | "radar"
  | "radarFilled";

/**
 * Rectángulo del gráfico en la hoja (anclaje de dos celdas, como en Excel).
 * - `fromCell`: esquina superior izquierda del área del gráfico (ej. `'E2'`).
 * - `toCell`: esquina inferior derecha (ej. `'N20'`). Debe ser ≥ from en fila y columna.
 *
 * Puedes colocar el gráfico donde quieras: a la derecha de los datos, debajo, superpuesto, etc.
 * No está ligado al rango de series; son independientes.
 *
 * Si no llamas a `setPosition`, el valor por defecto del modelo es `A1`:`E10` (zona superior izquierda).
 */
export interface IChartPosition {
  fromCell: string;
  toCell: string;
}

export interface IChartSeries {
  /** Nombre visible de la serie (texto literal en c:tx/c:v si no hay `nameRef`). */
  name?: string;
  /**
   * Celda A1 del título de la serie (ej. `B1` o `$B$1`).
   * Si está definida, se emite `c:strRef` con fórmula de hoja + `strCache` (como xlsx-chart).
   */
  nameRef?: string;
  categories: string; // Range for categories (e.g., 'A1:A10')
  values: string; // Range for values (e.g., 'B1:B10')
  color?: string; // Series color (hex)
  /**
   * Etiquetas para `strCache` sin leer la hoja (p. ej. `build()` sin modelo completo en memoria).
   * Deben coincidir en longitud con el rango `categories`.
   */
  categoryLabels?: string[];
  /**
   * Valores para `numCache` sin leer la hoja. Deben alinearse con el rango `values`.
   */
  valueNumbers?: number[];
  /** Código de formato en `numCache` (ej. `#,##0.00`). Por defecto `General`. */
  valueFormatCode?: string;
  /** Valores X numéricos para scatter (cache; alineados con el rango `categories`). */
  xNumbers?: number[];
  /** Rango A1 de tamaños de burbuja (ej. "C1:C10"). Solo para tipo scatter con bubble. */
  bubbleSizes?: string;
  /** Cache de tamaños de burbuja inline. Deben alinearse con `bubbleSizes`. */
  bubbleSizeNumbers?: number[];
}

export type ScatterStyle = "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker";

export interface IChartConfig {
  type: ChartType;
  title?: string;
  series: IChartSeries[];
  position: IChartPosition;
  showLegend?: boolean;
  showDataLabels?: boolean;
  // Axis configuration
  xAxisTitle?: string;
  yAxisTitle?: string;
  // Bar/Column specific
  barDirection?: "col" | "bar";
  barGrouping?: "clustered" | "stacked" | "percentStacked";
  // Pie specific
  showPercent?: boolean;
  /** Estilo visual del scatter. Default: "lineMarker". */
  scatterStyle?: ScatterStyle;
}

// ============================================
// Worksheet Types
// ============================================

export interface IWorksheetConfig {
  name: string;
  tabColor?: string;
  defaultRowHeight?: number;
  defaultColWidth?: number;
  hidden?: boolean;
  protected?: boolean;
  protectionPassword?: string;
  showGridLines?: boolean;
  showRowColHeaders?: boolean;
  zoom?: number;
}

export interface IMergeCell {
  start: string; // e.g., 'A1'
  end: string; // e.g., 'C3'
}

export interface IColumnConfig {
  index: number;
  width?: number;
  hidden?: boolean;
  style?: IStyleConfig;
}

export interface IRowConfig {
  index: number;
  height?: number;
  hidden?: boolean;
  style?: IStyleConfig;
}

// ============================================
// Workbook Types
// ============================================

export interface IDocumentMetadata {
  title?: string;
  subject?: string;
  author?: string;
  keywords?: string;
  category?: string;
  description?: string;
  company?: string;
  manager?: string;
  created?: Date;
  modified?: Date;
}

export interface IWorkbookConfig {
  metadata?: IDocumentMetadata;
  defaultWorksheetConfig?: Partial<IWorksheetConfig>;
}

// ============================================
// Build Output
// ============================================

export interface IBuildOptions {
  compressionLevel?: number; // 0-9 (default: 6)
  includeStyles?: boolean;
}

export interface IBuildStats {
  totalWorksheets: number;
  totalCells: number;
  buildTime: number;
  fileSize: number;
}

// ============================================
// XML Part Definitions (Internal)
// ============================================

export interface IXmlPart {
  path: string;
  content: string;
}

export interface IRelationship {
  id: string; // rId1, rId2, etc.
  type: string; // Relationship type URL
  target: string; // Target path (relative)
}

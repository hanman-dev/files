// ============================================
// Worksheet Model
// ============================================

import type {
  IWorksheetConfig,
  IMergeCell,
  ChartType,
  IChartSeries,
  IChartConfig,
} from "./types.js";
import { Row } from "./row.js";
import { Column } from "./column.js";
import { Chart } from "./chart.js";
import { Cell } from "./cell.js";

export class Worksheet {
  private _id: number;
  private _name: string;
  private _rows: Map<number, Row> = new Map();
  private _columns: Map<number, Column> = new Map();
  private _charts: Chart[] = [];
  private _mergeCells: IMergeCell[] = [];
  private _defaultRowHeight: number = 20;
  private _defaultColWidth: number = 10;
  private _tabColor?: string;
  private _hidden: boolean = false;
  private _protected: boolean = false;
  private _protectionPassword?: string;
  private _showGridLines: boolean = true;
  private _showRowColHeaders: boolean = true;
  private _zoom?: number;
  private _autoFilter?: { from: string; to: string };
  private _printTitlesRow?: string;
  private _printTitlesColumn?: string;
  private _freezePanes?: { row: number; col: number };
  private _pageOrientation?: "portrait" | "landscape";
  private _pageMargins?: {
    left: number;
    right: number;
    top: number;
    bottom: number;
    header: number;
    footer: number;
  };

  constructor(id: number, name: string, config?: Partial<IWorksheetConfig>) {
    this._id = id;
    this._name = name;

    if (config) {
      this._defaultRowHeight = config.defaultRowHeight ?? 20;
      this._defaultColWidth = config.defaultColWidth ?? 10;
      this._tabColor = config.tabColor;
      this._hidden = config.hidden ?? false;
      this._protected = config.protected ?? false;
      this._protectionPassword = config.protectionPassword;
      this._showGridLines = config.showGridLines ?? true;
      this._showRowColHeaders = config.showRowColHeaders ?? true;
      this._zoom = config.zoom;
    }
  }

  // ============================================
  // Getters
  // ============================================

  get id(): number {
    return this._id;
  }

  get name(): string {
    return this._name;
  }

  get rows(): Map<number, Row> {
    return this._rows;
  }

  get columns(): Map<number, Column> {
    return this._columns;
  }

  get charts(): Chart[] {
    return this._charts;
  }

  get mergeCells(): IMergeCell[] {
    return this._mergeCells;
  }

  get defaultRowHeight(): number {
    return this._defaultRowHeight;
  }

  get defaultColWidth(): number {
    return this._defaultColWidth;
  }

  get tabColor(): string | undefined {
    return this._tabColor;
  }

  get hidden(): boolean {
    return this._hidden;
  }

  get protected(): boolean {
    return this._protected;
  }

  get showGridLines(): boolean {
    return this._showGridLines;
  }

  get showRowColHeaders(): boolean {
    return this._showRowColHeaders;
  }

  get zoom(): number | undefined {
    return this._zoom;
  }

  get autoFilter(): { from: string; to: string } | undefined {
    return this._autoFilter;
  }

  get freezePanes(): { row: number; col: number } | undefined {
    return this._freezePanes;
  }

  get pageOrientation(): "portrait" | "landscape" | undefined {
    return this._pageOrientation;
  }

  get pageMargins():
    | {
        left: number;
        right: number;
        top: number;
        bottom: number;
        header: number;
        footer: number;
      }
    | undefined {
    return this._pageMargins;
  }

  // ============================================
  // Row Operations
  // ============================================

  getRow(rowNumber: number): Row {
    let row = this._rows.get(rowNumber);
    if (!row) {
      row = new Row(rowNumber);
      this._rows.set(rowNumber, row);
    }
    return row;
  }

  addRow(values?: (string | number | boolean | null)[]): Row {
    const rowNumber = this._rows.size + 1;
    const row = new Row(rowNumber);
    this._rows.set(rowNumber, row);

    if (values) {
      row.setValues(values);
    }

    return row;
  }

  // ============================================
  // Cell Access (convenience)
  // ============================================

  getCell(address: string): Cell {
    const { col, row } = this.parseAddress(address);
    const rowObj = this.getRow(row);
    return rowObj.getCell(col);
  }

  private parseAddress(address: string): { col: number; row: number } {
    const match = address.match(/^([A-Z]+)(\d+)$/);
    if (!match) {
      throw new Error(`Invalid cell address: ${address}`);
    }

    const colStr = match[1];
    const rowNum = parseInt(match[2], 10);

    let col = 0;
    for (let i = 0; i < colStr.length; i++) {
      col = col * 26 + (colStr.charCodeAt(i) - 64);
    }

    return { col: col - 1, row: rowNum };
  }

  // ============================================
  // Column Operations
  // ============================================

  getColumn(colIndex: number): Column {
    let col = this._columns.get(colIndex);
    if (!col) {
      col = new Column(colIndex);
      this._columns.set(colIndex, col);
    }
    return col;
  }

  setColumnWidth(colIndex: number, width: number): this {
    this.getColumn(colIndex).setWidth(width);
    return this;
  }

  // ============================================
  // Merge Cells
  // ============================================

  addMerge(fromCell: string, toCell: string): this {
    this._mergeCells.push({ start: fromCell, end: toCell });
    return this;
  }

  removeMerge(fromCell: string, toCell: string): this {
    this._mergeCells = this._mergeCells.filter(
      (m) => !(m.start === fromCell && m.end === toCell),
    );
    return this;
  }

  // ============================================
  // Chart Operations
  // ============================================

  addChart(type: ChartType): Chart {
    const chartId = this._charts.length + 1;
    const chart = new Chart(chartId, type);
    this._charts.push(chart);
    return chart;
  }

  addChartWithConfig(config: IChartConfig): Chart {
    const chartId = this._charts.length + 1;
    const chart = new Chart(chartId, config.type);
    if (config.title) chart.setTitle(config.title);
    if (config.series) config.series.forEach((s) => chart.addSeries(s));
    if (config.position)
      chart.setPosition(config.position.fromCell, config.position.toCell);
    if (config.showLegend !== undefined) chart.setShowLegend(config.showLegend);
    if (config.showDataLabels !== undefined)
      chart.setShowDataLabels(config.showDataLabels);
    if (config.xAxisTitle) chart.setXAxisTitle(config.xAxisTitle);
    if (config.yAxisTitle) chart.setYAxisTitle(config.yAxisTitle);
    if (config.barDirection) chart.setBarDirection(config.barDirection);
    if (config.barGrouping) chart.setBarGrouping(config.barGrouping);
    if (config.showPercent !== undefined)
      chart.setShowPercent(config.showPercent);
    this._charts.push(chart);
    return chart;
  }

  addChartWithSeries(
    type: ChartType,
    series: IChartSeries[],
    fromCell: string,
    toCell: string,
  ): Chart {
    const chart = this.addChart(type);
    series.forEach((s) => chart.addSeries(s));
    chart.setPosition(fromCell, toCell);
    return chart;
  }

  // ============================================
  // Auto Filter
  // ============================================

  setAutoFilter(fromCell: string, toCell: string): this {
    this._autoFilter = { from: fromCell, to: toCell };
    return this;
  }

  // ============================================
  // Print Titles
  // ============================================

  setPrintTitles(rowRange?: string, colRange?: string): this {
    this._printTitlesRow = rowRange;
    this._printTitlesColumn = colRange;
    return this;
  }

  // ============================================
  // Configuration
  // ============================================

  setName(name: string): this {
    this._name = name;
    return this;
  }

  setTabColor(color: string): this {
    this._tabColor = color;
    return this;
  }

  setZoom(zoom: number): this {
    this._zoom = Math.max(10, Math.min(400, zoom));
    return this;
  }

  setHidden(hidden: boolean): this {
    this._hidden = hidden;
    return this;
  }

  setProtected(password?: string): this {
    this._protected = true;
    this._protectionPassword = password;
    return this;
  }

  // ============================================
  // Freeze Panes
  // ============================================

  setFreezePanes(row: number, col: number = 0): this {
    this._freezePanes = { row, col };
    return this;
  }

  // ============================================
  // Page Setup
  // ============================================

  setPageOrientation(orientation: "portrait" | "landscape"): this {
    this._pageOrientation = orientation;
    return this;
  }

  setPageMargins(
    left: number = 0.75,
    right: number = 0.75,
    top: number = 0.75,
    bottom: number = 0.75,
    header: number = 0.3,
    footer: number = 0.3,
  ): this {
    this._pageMargins = { left, right, top, bottom, header, footer };
    return this;
  }

  // ============================================
  // Serialization helpers
  // ============================================

  get usedRange(): {
    fromCol: number;
    fromRow: number;
    toCol: number;
    toRow: number;
  } {
    let maxCol = 0;
    let maxRow = 0;

    for (const row of this._rows.values()) {
      maxRow = Math.max(maxRow, row.rowNumber);
      for (const cell of row.cells.values()) {
        maxCol = Math.max(maxCol, cell.column);
      }
    }

    return { fromCol: 0, fromRow: 1, toCol: maxCol, toRow: maxRow };
  }
}

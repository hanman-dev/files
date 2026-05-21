// ============================================
// Chart Model
// ============================================

import type {
  ChartType,
  IChartSeries,
  IChartPosition,
  IChartConfig,
} from "./types.js";

export class Chart {
  private _id: number;
  private _type: ChartType;
  private _title: string = "";
  private _series: IChartSeries[] = [];
  private _position: IChartPosition = { fromCell: "A1", toCell: "E10" };
  private _showLegend: boolean = true;
  private _showDataLabels: boolean = false;
  private _xAxisTitle?: string;
  private _yAxisTitle?: string;
  private _barDirection: "col" | "bar" = "col";
  private _scatterStyle: "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker" =
    "lineMarker";
  private _barGrouping: "clustered" | "stacked" | "percentStacked" =
    "clustered";
  private _showPercent: boolean = false;

  constructor(id: number, type: ChartType) {
    this._id = id;
    this._type = type;
  }

  // ============================================
  // Getters
  // ============================================

  get id(): number {
    return this._id;
  }

  get type(): ChartType {
    return this._type;
  }

  get title(): string {
    return this._title;
  }

  get series(): IChartSeries[] {
    return this._series;
  }

  get position(): IChartPosition {
    return this._position;
  }

  get showLegend(): boolean {
    return this._showLegend;
  }

  get showDataLabels(): boolean {
    return this._showDataLabels;
  }

  get xAxisTitle(): string | undefined {
    return this._xAxisTitle;
  }

  get yAxisTitle(): string | undefined {
    return this._yAxisTitle;
  }

  get barDirection(): "col" | "bar" {
    return this._barDirection;
  }

  get barGrouping(): "clustered" | "stacked" | "percentStacked" {
    return this._barGrouping;
  }

  get showPercent(): boolean {
    return this._showPercent;
  }

  get scatterStyle(): "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker" {
    return this._scatterStyle;
  }

  // ============================================
  // Configuration
  // ============================================

  setTitle(title: string): this {
    this._title = title;
    return this;
  }

  addSeries(series: IChartSeries): this {
    this._series.push(series);
    return this;
  }

  /**
   * Define el rectángulo del gráfico en la hoja (`fromCell` = arriba-izquierda, `toCell` = abajo-derecha).
   * Ej.: datos en `A1:C10` y gráfico a la derecha → `setPosition('E2', 'M15')`.
   */
  setPosition(fromCell: string, toCell: string): this {
    this._position = { fromCell, toCell };
    return this;
  }

  /** Misma semántica que `setPosition`, pero con objeto (útil con `IChartConfig`). */
  setPositionRect(position: IChartPosition): this {
    return this.setPosition(position.fromCell, position.toCell);
  }

  setShowLegend(show: boolean): this {
    this._showLegend = show;
    return this;
  }

  setShowDataLabels(show: boolean): this {
    this._showDataLabels = show;
    return this;
  }

  setXAxisTitle(title: string): this {
    this._xAxisTitle = title;
    return this;
  }

  setYAxisTitle(title: string): this {
    this._yAxisTitle = title;
    return this;
  }

  setBarDirection(dir: "col" | "bar"): this {
    this._barDirection = dir;
    return this;
  }

  setBarGrouping(grouping: "clustered" | "stacked" | "percentStacked"): this {
    this._barGrouping = grouping;
    return this;
  }

  setShowPercent(show: boolean): this {
    this._showPercent = show;
    return this;
  }

  setScatterStyle(
    style: "marker" | "line" | "lineMarker" | "smooth" | "smoothMarker",
  ): this {
    this._scatterStyle = style;
    return this;
  }

  // ============================================
  // Export
  // ============================================

  toConfig(): IChartConfig {
    return {
      type: this._type,
      title: this._title,
      series: [...this._series],
      position: { ...this._position },
      showLegend: this._showLegend,
      showDataLabels: this._showDataLabels,
      xAxisTitle: this._xAxisTitle,
      yAxisTitle: this._yAxisTitle,
      barDirection: this._barDirection,
      barGrouping: this._barGrouping,
      showPercent: this._showPercent,
      scatterStyle: this._scatterStyle,
    };
  }
}

// ============================================
// Relationship Manager - Track rId references
// ============================================

export type RelationshipType =
  | "worksheet"
  | "sharedStrings"
  | "styles"
  | "theme"
  | "drawing"
  | "chart"
  | "printerSettings"
  | "officeDocument";

const RELATIONSHIP_URLS: Record<RelationshipType, string> = {
  worksheet:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
  sharedStrings:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
  styles:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  theme:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  drawing:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
  chart:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
  printerSettings:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings",
  officeDocument:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
};

export interface Relationship {
  id: string;
  type: RelationshipType;
  target: string;
}

export class RelationshipManager {
  private _relationships: Map<string, Relationship[]> = new Map();
  private _counters: Map<string, number> = new Map();

  // ============================================
  // Sheet-level relationships
  // ============================================

  addWorksheet(sheetId: number, sheetName: string): void {
    this._initCounter(`sheet_${sheetId}`);
    // Sheet already has relationship in workbook.xml.rels
  }

  addDrawingToSheet(sheetId: number, drawingNum: number): string {
    const key = `sheet_${sheetId}`;
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "drawing",
      target: `../drawings/drawing${drawingNum}.xml`,
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  // ============================================
  // Workbook-level relationships
  // ============================================

  addWorksheetToWorkbook(sheetId: number, sheetName: string): string {
    const key = "workbook";
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "worksheet",
      target: `worksheets/sheet${sheetId}.xml`,
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  addSharedStrings(): string {
    const key = "workbook";
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "sharedStrings",
      target: "sharedStrings.xml",
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  addStyles(): string {
    const key = "workbook";
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "styles",
      target: "styles.xml",
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  addTheme(): string {
    const key = "workbook";
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "theme",
      target: "theme/theme1.xml",
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  // ============================================
  // Drawing relationships
  // ============================================

  addChartToDrawing(drawingNum: number, chartNum: number): string {
    const key = `drawing_${drawingNum}`;
    this._initCounter(key);
    const id = this._nextId(key);
    const rel: Relationship = {
      id: `rId${id}`,
      type: "chart",
      target: `../charts/chart${chartNum}.xml`,
    };
    this._getOrCreate(key).push(rel);
    return rel.id;
  }

  // ============================================
  // Getters
  // ============================================

  getRelationships(key: string): Relationship[] {
    return this._getOrCreate(key);
  }

  getRelationshipURL(type: RelationshipType): string {
    return RELATIONSHIP_URLS[type];
  }

  // ============================================
  // Private
  // ============================================

  private _initCounter(key: string): void {
    if (!this._counters.has(key)) {
      this._counters.set(key, 0);
    }
  }

  private _nextId(key: string): number {
    const current = this._counters.get(key) || 0;
    this._counters.set(key, current + 1);
    return current + 1;
  }

  private _getOrCreate(key: string): Relationship[] {
    if (!this._relationships.has(key)) {
      this._relationships.set(key, []);
    }
    return this._relationships.get(key)!;
  }
}

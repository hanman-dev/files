// ============================================
// Workbook Model - Main orchestrator
// ============================================

import type {
  IDocumentMetadata,
  IWorkbookConfig,
  IBuildOptions,
  IBuildStats,
  IXmlPart,
  IRelationship,
} from "./types.js";
import { Worksheet } from "./worksheet.js";
import { StyleManager } from "./style.js";
import { RelationshipManager } from "../utils/relationship-manager.js";
import { ContentTypesXform } from "../xform/content-types-xform.js";
import { RelsXform } from "../xform/rels-xform.js";
import { WorkbookXform } from "../xform/workbook-xform.js";
import { StringsXform } from "../xform/strings-xform.js";
import { StyleXform } from "../xform/style-xform.js";
import { WorksheetXform } from "../xform/worksheet-xform.js";
import { ChartXform } from "../xform/chart-xform.js";
import { DrawingXform } from "../xform/drawing-xform.js";
import { Packager } from "../packager/index.js";

export class Workbook {
  private _worksheets: Map<string, Worksheet> = new Map();
  private _currentWorksheet: Worksheet | undefined;
  private _metadata: IDocumentMetadata = {};
  private _styleManager: StyleManager = new StyleManager();
  private _relationshipManager: RelationshipManager = new RelationshipManager();
  private _sharedStrings: string[] = [];
  private _buildStats: IBuildStats = {
    totalWorksheets: 0,
    totalCells: 0,
    buildTime: 0,
    fileSize: 0,
  };
  private _chartId: number = 0;
  private _drawingId: number = 0;

  constructor(config?: IWorkbookConfig) {
    if (config?.metadata) {
      this._metadata = config.metadata;
    }
  }

  // ============================================
  // Getters
  // ============================================

  get worksheets(): Map<string, Worksheet> {
    return this._worksheets;
  }

  get currentWorksheet(): Worksheet | undefined {
    return this._currentWorksheet;
  }

  get metadata(): IDocumentMetadata {
    return this._metadata;
  }

  get stats(): IBuildStats {
    return this._buildStats;
  }

  // ============================================
  // Worksheet Operations
  // ============================================

  addWorksheet(
    name: string,
    config?: Partial<import("./types.js").IWorksheetConfig>,
  ): Worksheet {
    if (this._worksheets.has(name)) {
      throw new Error(`Worksheet "${name}" already exists`);
    }

    const id = this._worksheets.size + 1;
    const worksheet = new Worksheet(id, name, config);
    this._worksheets.set(name, worksheet);
    this._currentWorksheet = worksheet;

    // Register the worksheet relationship
    this._relationshipManager.addWorksheet(id, name);

    return worksheet;
  }

  getWorksheet(name: string): Worksheet | undefined {
    return this._worksheets.get(name);
  }

  removeWorksheet(name: string): boolean {
    const removed = this._worksheets.delete(name);
    if (removed && this._currentWorksheet?.name === name) {
      this._currentWorksheet = undefined;
    }
    return removed;
  }

  setCurrentWorksheet(name: string): boolean {
    const worksheet = this._worksheets.get(name);
    if (worksheet) {
      this._currentWorksheet = worksheet;
      return true;
    }
    return false;
  }

  // ============================================
  // Metadata
  // ============================================

  setMetadata(metadata: IDocumentMetadata): this {
    this._metadata = { ...this._metadata, ...metadata };
    return this;
  }

  setTitle(title: string): this {
    this._metadata.title = title;
    return this;
  }

  setAuthor(author: string): this {
    this._metadata.author = author;
    return this;
  }

  setSubject(subject: string): this {
    this._metadata.subject = subject;
    return this;
  }

  // ============================================
  // Shared Strings (for repeated strings)
  // ============================================

  addSharedString(value: string): number {
    let index = this._sharedStrings.indexOf(value);
    if (index === -1) {
      index = this._sharedStrings.length;
      this._sharedStrings.push(value);
    }
    return index;
  }

  // ============================================
  // Build - Generate XLSX
  // ============================================

  build(options: IBuildOptions = {}): ArrayBuffer {
    const startTime = Date.now();

    try {
      const parts: IXmlPart[] = [];

      // 1. Content Types
      const contentTypesXform = new ContentTypesXform(this._worksheets);
      parts.push({
        path: "[Content_Types].xml",
        content: contentTypesXform.generate(),
      });

      // 2. Root .rels
      const rootRels = new RelsXform();
      rootRels.addRelationship(
        "rId1",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        "xl/workbook.xml",
      );
      parts.push({
        path: "_rels/.rels",
        content: rootRels.generate(),
      });

      // 3. xl/_rels/workbook.xml.rels
      const workbookRels = new RelsXform();

      // Add worksheet relationships dynamically based on actual sheets
      let sheetIndex = 1;
      for (const [name, worksheet] of this._worksheets) {
        workbookRels.addRelationship(
          `rId${sheetIndex}`,
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
          `worksheets/sheet${sheetIndex}.xml`,
        );
        sheetIndex++;
      }

      // Add other relationships
      workbookRels.addRelationship(
        `rId${sheetIndex}`,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
        "theme/theme1.xml",
      );
      sheetIndex++;
      workbookRels.addRelationship(
        `rId${sheetIndex}`,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        "styles.xml",
      );
      sheetIndex++;
      workbookRels.addRelationship(
        `rId${sheetIndex}`,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
        "sharedStrings.xml",
      );
      parts.push({
        path: "xl/_rels/workbook.xml.rels",
        content: workbookRels.generate(),
      });

      // 4. xl/workbook.xml
      const workbookXform = new WorkbookXform(this._worksheets, this._metadata);
      parts.push({
        path: "xl/workbook.xml",
        content: workbookXform.generate(),
      });

      // 5. xl/theme/theme1.xml (minimal theme) - BEFORE styles
      parts.push({
        path: "xl/theme/theme1.xml",
        content: this.loadTheme(),
      });

      // 6. Worksheets, Drawings, Charts FIRST (this populates _sharedStrings and adds styles)
      let wsIndex = 1;
      for (const worksheet of this._worksheets.values()) {
        // Worksheet XML
        const worksheetXform = new WorksheetXform(
          worksheet,
          this._styleManager,
          this._sharedStrings,
        );
        parts.push({
          path: `xl/worksheets/sheet${wsIndex}.xml`,
          content: worksheetXform.generate(),
        });

        // Worksheet relationships
        const wsRels = new RelsXform();
        const hasDrawing = worksheet.charts.length > 0;
        if (hasDrawing) {
          wsRels.addRelationship(
            "rId1",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
            `../drawings/drawing${wsIndex}.xml`,
          );
        }
        parts.push({
          path: `xl/worksheets/_rels/sheet${wsIndex}.xml.rels`,
          content: wsRels.generate(),
        });

        // Drawings and Charts
        if (hasDrawing) {
          // drawingN.xml
          const drawingXform = new DrawingXform(worksheet.charts, wsIndex);
          parts.push({
            path: `xl/drawings/drawing${wsIndex}.xml`,
            content: drawingXform.generate(),
          });

          // drawing1.xml.rels
          const drawingRels = new RelsXform();
          drawingRels.addRelationship(
            "rId1",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
            `../charts/chart${wsIndex}.xml`,
          );
          parts.push({
            path: `xl/drawings/_rels/drawing${wsIndex}.xml.rels`,
            content: drawingRels.generate(),
          });

          // chart1.xml
          const chartXform = new ChartXform(
            worksheet.charts,
            worksheet.name,
            worksheet,
          );
          const chartXml = chartXform.generate();
          parts.push({
            path: `xl/charts/chart${wsIndex}.xml`,
            content: chartXml,
          });
        }

        wsIndex++;
      }

      // 7. xl/styles.xml - AFTER worksheets (styles now populated)
      const styleXform = new StyleXform(this._styleManager);
      parts.push({
        path: "xl/styles.xml",
        content: styleXform.generate(),
      });

      // 8. xl/sharedStrings.xml - AFTER worksheets (now populated)
      const stringsXform = new StringsXform(this._sharedStrings);
      parts.push({
        path: "xl/sharedStrings.xml",
        content: stringsXform.generate(),
      });

      // 9. Document Properties (docProps)
      const now = new Date().toISOString();
      parts.push({
        path: "docProps/core.xml",
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>Han Documents</dc:creator>
  <cp:lastModifiedBy>Han Documents</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>
</cp:coreProperties>`,
      });

      parts.push({
        path: "docProps/app.xml",
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Han Documents</Application>
  <AppVersion>1.0</AppVersion>
</Properties>`,
      });

      // Pack into ZIP
      const packager = new Packager(options.compressionLevel ?? 6);
      const buffer = packager.pack(parts);

      // Update stats
      this._buildStats.totalWorksheets = this._worksheets.size;
      this._buildStats.buildTime = Date.now() - startTime;
      this._buildStats.fileSize = buffer.byteLength;

      return buffer;
    } catch (error) {
      throw new Error(`Failed to build XLSX: ${error}`);
    }
  }

  private _hasCharts(): boolean {
    for (const worksheet of this._worksheets.values()) {
      if (worksheet.charts.length > 0) return true;
    }
    return false;
  }

  private loadTheme(): string {
    // Use the embedded complete Office theme - matching Excel's exact format
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme 2007 - 2010">
<a:themeElements>
<a:clrScheme name="Office 2007 - 2010">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2>
<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
<a:accent2><a:srgbClr val="C0504D"/></a:accent2>
<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
<a:accent4><a:srgbClr val="8064A2"/></a:accent4>
<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
<a:accent6><a:srgbClr val="F79646"/></a:accent6>
<a:hlink><a:srgbClr val="0000FF"/></a:hlink>
<a:folHlink><a:srgbClr val="800080"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Office 2007 - 2010">
<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Office 2007 - 2010">
<a:fillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:gs><a:gs pos="35000"><a:schemeClr val="phClr"><a:tint val="37000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill>
<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="51000"/></a:schemeClr></a:gs><a:gs pos="80000"><a:schemeClr val="phClr"><a:shade val="93000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="94000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill>
</a:fillStyleLst>
<a:lnStyleLst>
<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="38100" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
</a:lnStyleLst>
<a:effectStyleLst>
<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>
<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>
<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d></a:effectStyle>
</a:effectStyleLst>
<a:bgFillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="40000"/></a:schemeClr></a:gs><a:gs pos="40000"><a:schemeClr val="phClr"><a:tint val="45000"/><a:shade val="99000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="20000"/></a:schemeClr></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="-80000" r="50000" b="180000"/></a:path></a:gradFill>
<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="80000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="30000"/></a:schemeClr></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>
</a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
<a:objectDefaults/>
<a:extraClrSchemeLst/>
</a:theme>`;
  }
}

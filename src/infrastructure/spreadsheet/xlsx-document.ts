import JSZip from "jszip";
import {
  WorkbookData,
  SheetData,
  cellKey,
  a1ToCoord,
  evaluateSheetFormulas,
  defaultXlsxService,
  formatCellValue,
  CellStyle,
} from "../../domain/spreadsheet";
import { XlsxStyleService } from "../../domain/spreadsheet/services/xlsx-style-service";
import {
  mergeContentTypeOverrides,
  XlsxPackageContext,
  worksheetContentType,
} from "../../domain/spreadsheet/services/xlsx-package";
import { parseVbaProject, VbaProject } from "../../domain/spreadsheet/services/vba-project";

export class XlsxDocument {
  private zip: JSZip;
  private workbookData: WorkbookData;
  private styleService: XlsxStyleService;
  private originalWsDocs: Map<string, Document>;
  private originalWorkbookXml?: string;
  private originalRelsXml?: string;
  private packageParts: Set<string>;
  private vbaProject: VbaProject | null = null;
  private macroEnabled = false;

  private constructor(
    zip: JSZip,
    workbookData: WorkbookData,
    styleService: XlsxStyleService,
    originalWsDocs: Map<string, Document>,
    packageContext: XlsxPackageContext = {},
    vbaProject: VbaProject | null = null,
    macroEnabled = false
  ) {
    this.zip = zip;
    this.workbookData = workbookData;
    this.styleService = styleService;
    this.originalWsDocs = originalWsDocs;
    this.originalWorkbookXml = packageContext.workbookXml;
    this.originalRelsXml = packageContext.relationshipsXml;
    this.packageParts = packageContext.knownParts ?? new Set<string>();
    this.vbaProject = vbaProject;
    this.macroEnabled = macroEnabled;
  }

  static async load(bytes: ArrayBuffer): Promise<XlsxDocument> {
    const zip = await JSZip.loadAsync(bytes);
    const parser =
      typeof DOMParser !== "undefined"
        ? new DOMParser()
        : new (globalThis as any).DOMParser();

    // 0. Parse Styles Table
    let styleService = new XlsxStyleService();
    const stylesFile = zip.file("xl/styles.xml");
    if (stylesFile) {
      const stylesXml = await stylesFile.async("text");
      styleService = new XlsxStyleService(stylesXml);
    }

    // 1. Shared Strings Table
    const sharedStrings: string[] = [];
    const sstFile = zip.file("xl/sharedStrings.xml");
    if (sstFile) {
      const sstXml = await sstFile.async("text");
      const sstDoc = parser.parseFromString(sstXml, "application/xml");
      const siNodes = sstDoc.getElementsByTagName("si");
      for (let i = 0; i < siNodes.length; i++) {
        const tNodes = siNodes[i].getElementsByTagName("t");
        let text = "";
        for (let j = 0; j < tNodes.length; j++) {
          text += tNodes[j].textContent || "";
        }
        sharedStrings.push(text);
      }
    }

    // 2. Workbook.xml: Sheets & Relationships
    const wbFile = zip.file("xl/workbook.xml");
    if (!wbFile) {
      throw new Error("Invalid .xlsx: xl/workbook.xml not found.");
    }
    const wbXml = await wbFile.async("text");
    const wbDoc = parser.parseFromString(wbXml, "application/xml");

    // Rel map
    const relsFile = zip.file("xl/_rels/workbook.xml.rels");
    const relMap: Record<string, string> = {};
    const relTypes: Record<string, string> = {};
    let relsXmlText: string | undefined;
    if (relsFile) {
      relsXmlText = await relsFile.async("text");
      const relsDoc = parser.parseFromString(relsXmlText, "application/xml");
      const relNodes = relsDoc.getElementsByTagName("Relationship");
      for (let i = 0; i < relNodes.length; i++) {
        const id = relNodes[i].getAttribute("Id");
        const target = relNodes[i].getAttribute("Target");
        const type = relNodes[i].getAttribute("Type");
        if (id && target) relMap[id] = target.replace(/^xl\//, "").replace(/^\//, "");
        if (id && type) relTypes[id] = type;
      }
    }

    const contentTypesFile = zip.file("[Content_Types].xml");
    const contentTypesXml = contentTypesFile ? await contentTypesFile.async("text") : undefined;
    const packageParts = new Set<string>();
    for (const entry of Object.keys(zip.files)) {
      if (!zip.files[entry].dir) packageParts.add(entry);
    }

    const sheetNodes = wbDoc.getElementsByTagName("sheet");
    const sheets: SheetData[] = [];
    const originalWsDocs = new Map<string, Document>();

    for (let i = 0; i < sheetNodes.length; i++) {
      const sNode = sheetNodes[i];
      const name = sNode.getAttribute("name") || `Sheet${i + 1}`;
      const rId = sNode.getAttribute("r:id") || sNode.getAttribute("id") || `rId${i + 1}`;
      let targetPath = relMap[rId] || `worksheets/sheet${i + 1}.xml`;
      if (!targetPath.startsWith("xl/")) targetPath = `xl/${targetPath}`;
      const isChartsheet =
        /(^|\/)chartsheets\//i.test(targetPath) || /\/chartsheet$/i.test(relTypes[rId] || "");

      const wsFile = zip.file(targetPath);
      if (!wsFile) continue;

      const wsXml = await wsFile.async("text");
      const wsDoc = parser.parseFromString(wsXml, "application/xml");
      if (!isChartsheet) originalWsDocs.set(targetPath, wsDoc);

      const sheetData: SheetData = {
        id: `sheet_${i + 1}`,
        name,
        cells: {},
        rowCount: 40,
        colCount: 26,
        colWidths: {},
        rowHeights: {},
        merges: [],
        partPath: targetPath,
      };
      if (isChartsheet) sheetData.chartsheet = true;

      // Col widths
      const colNodes = wsDoc.getElementsByTagName("col");
      for (let c = 0; c < colNodes.length; c++) {
        const col = colNodes[c];
        const min = parseInt(col.getAttribute("min") || "1", 10) - 1;
        const max = parseInt(col.getAttribute("max") || "1", 10) - 1;
        const width = parseFloat(col.getAttribute("width") || "10");
        const pxWidth = Math.round(width * 8.5);
        for (let idx = min; idx <= max; idx++) {
          sheetData.colWidths[idx] = pxWidth;
        }
      }

      // Rows & Cells
      const rowNodes = wsDoc.getElementsByTagName("row");
      let maxRow = 0;
      let maxCol = 0;

      for (let r = 0; r < rowNodes.length; r++) {
        const rowEl = rowNodes[r];
        const rowIdx = parseInt(rowEl.getAttribute("r") || String(r + 1), 10) - 1;
        if (rowIdx > maxRow) maxRow = rowIdx;

        const ht = rowEl.getAttribute("ht");
        if (ht) {
          sheetData.rowHeights[rowIdx] = Math.round(parseFloat(ht) * 1.33);
        }

        const cNodes = rowEl.getElementsByTagName("c");
        for (let j = 0; j < cNodes.length; j++) {
          const cEl = cNodes[j];
          const a1Ref = cEl.getAttribute("r");
          if (!a1Ref) continue;
          const coord = a1ToCoord(a1Ref);
          if (!coord) continue;

          if (coord.col > maxCol) maxCol = coord.col;

          const cellType = cEl.getAttribute("t"); // "s" (shared string), "b" (boolean), "str" (formula string)
          const sAttr = cEl.getAttribute("s");
          let style: CellStyle | undefined;
          let rawStyleIndex: number | undefined;

          if (sAttr !== null) {
            rawStyleIndex = parseInt(sAttr, 10);
            const resolved = styleService.getStyle(rawStyleIndex);
            if (resolved && Object.keys(resolved).length > 0) {
              style = resolved;
            }
          }

          const fEl = cEl.getElementsByTagName("f")[0];
          const vEl = cEl.getElementsByTagName("v")[0];

          let formula: string | undefined;
          let value: string | number | boolean | null = null;

          if (fEl && fEl.textContent) {
            formula = `=${fEl.textContent.trim()}`;
          }

          if (vEl && vEl.textContent !== null) {
            const rawVal = vEl.textContent;
            if (cellType === "s") {
              const strIdx = parseInt(rawVal, 10);
              value = sharedStrings[strIdx] ?? "";
            } else if (cellType === "b") {
              value = rawVal === "1";
            } else {
              const num = Number(rawVal);
              value = isNaN(num) ? rawVal : num;
            }
          } else {
            const tEl = cEl.getElementsByTagName("t")[0];
            if (tEl && tEl.textContent !== null) {
              value = tEl.textContent;
            }
          }

          let formatted: string | undefined;
          if (value !== null && value !== undefined && value !== "") {
            formatted = formatCellValue(value, style?.numberFormat);
          }

          sheetData.cells[cellKey(coord.row, coord.col)] = {
            value,
            formula,
            formatted,
            style,
            rawStyleIndex,
          };
        }
      }

      // Merges
      const mergeNodes = wsDoc.getElementsByTagName("mergeCell");
      for (let m = 0; m < mergeNodes.length; m++) {
        const ref = mergeNodes[m].getAttribute("ref");
        if (ref) {
          const [startA1, endA1] = ref.split(":");
          const start = a1ToCoord(startA1);
          const end = endA1 ? a1ToCoord(endA1) : start;
          if (start && end) {
            sheetData.merges?.push({
              startRow: start.row,
              startCol: start.col,
              endRow: end.row,
              endCol: end.col,
            });
          }
        }
      }

      sheetData.rowCount = Math.max(40, maxRow + 10);
      sheetData.colCount = Math.max(26, maxCol + 5);

      evaluateSheetFormulas(sheetData);
      sheets.push(sheetData);
    }

    if (!sheets.length) {
      sheets.push({
        id: "sheet1",
        name: "Sheet1",
        cells: {},
        rowCount: 40,
        colCount: 26,
        colWidths: {},
        rowHeights: {},
      });
    }

    // 3. Macro-enabled parts: read the VBA project (never executed) and keep
    // the package context needed to write every foreign part back untouched.
    let vbaProject: VbaProject | null = null;
    let macroEnabled = false;
    const vbaFile = zip.file("xl/vbaProject.bin");
    if (vbaFile) {
      macroEnabled = true;
      try {
        const vbaBytes = await vbaFile.async("uint8array");
        vbaProject = parseVbaProject(vbaBytes);
        if (vbaProject.parseError) {
          console.warn("Office Suite: could not read the VBA project:", vbaProject.parseError);
        }
      } catch (err) {
        vbaProject = { modules: [], parseError: (err as Error).message };
        console.warn("Office Suite: could not read the VBA project:", err);
      }
    }
    if (!macroEnabled && contentTypesXml) {
      macroEnabled = contentTypesXml.includes("macroEnabled");
    }

    return new XlsxDocument(
      zip,
      {
        sheets,
        activeSheetIndex: 0,
      },
      styleService,
      originalWsDocs,
      {
        workbookXml: wbXml,
        relationshipsXml: relsXmlText,
        knownParts: packageParts,
      },
      vbaProject,
      macroEnabled
    );
  }

  getWorkbookData(): WorkbookData {
    return this.workbookData;
  }

  /** True when the workbook is macro-enabled (.xlsm) or carries a VBA part. */
  isMacroEnabled(): boolean {
    return this.macroEnabled;
  }

  /** Parsed VBA project, or null when the file has none. Never executes code. */
  getVbaProject(): VbaProject | null {
    return this.vbaProject;
  }

  static createEmpty(): XlsxDocument {
    const zip = new JSZip();
    const sheet: SheetData = {
      id: "sheet1",
      name: "Sheet1",
      cells: {},
      rowCount: 50,
      colCount: 26,
      colWidths: {},
      rowHeights: {},
    };
    return new XlsxDocument(
      zip,
      {
        sheets: [sheet],
        activeSheetIndex: 0,
      },
      new XlsxStyleService(),
      new Map<string, Document>()
    );
  }

  async save(data: WorkbookData): Promise<ArrayBuffer> {
    this.workbookData = data;
    const zip = this.zip;

    const bundle = defaultXlsxService.buildXmlBundle(
      data,
      this.styleService,
      this.originalWsDocs,
      {
        workbookXml: this.originalWorkbookXml,
        relationshipsXml: this.originalRelsXml,
        knownParts: this.packageParts,
      }
    );

    // 1. Worksheets (sheet parts only; chart sheets are left untouched)
    for (const ws of bundle.worksheets) {
      zip.file(ws.path, ws.xml);
      this.packageParts.add(ws.path);
    }

    // Remember the part chosen for every sheet so later saves stay stable
    // (a sheet added in the editor must not get a fresh part each save).
    data.sheets.forEach((sheet, index) => {
      const assignment = bundle.sheetAssignments[index];
      if (!assignment) return;
      sheet.partPath = assignment.partPath;
      if (assignment.chartsheet) sheet.chartsheet = true;
    });

    // 2. Shared Strings
    zip.file("xl/sharedStrings.xml", bundle.sharedStringsXml);

    // 3. Workbook
    zip.file("xl/workbook.xml", bundle.workbookXml);
    this.originalWorkbookXml = bundle.workbookXml;

    // 4. Relationships
    zip.file("xl/_rels/workbook.xml.rels", bundle.relationshipsXml);
    this.originalRelsXml = bundle.relationshipsXml;

    // 5. Styles
    zip.file("xl/styles.xml", bundle.stylesXml);

    // 6. Base Content_Types and relationships if missing
    const existingContentTypes = zip.file("[Content_Types].xml");
    if (!existingContentTypes) {
      zip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
      );
    }

    // 7. Content-type overrides for parts this save created (e.g. a sheet the
    //    user added to an .xlsm) so the package stays valid. Shared strings and
    //    styles are always written, but the original may have had neither.
    const contentTypesFile = zip.file("[Content_Types].xml");
    if (contentTypesFile) {
      const current = await contentTypesFile.async("text");
      const merged = mergeContentTypeOverrides(
        current,
        [
          ...bundle.newParts,
          {
            path: "xl/sharedStrings.xml",
            contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
          },
          {
            path: "xl/styles.xml",
            contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
          },
        ]
      );
      if (merged && merged !== current) zip.file("[Content_Types].xml", merged);
    }

    if (!zip.file("_rels/.rels")) {
      zip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
      );
    }

    return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
  }
}

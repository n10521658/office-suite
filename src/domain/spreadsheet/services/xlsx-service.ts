import { WorkbookData } from "../models/workbook";
import { coordToA1 } from "../models/coordinates";
import { evaluateSheetFormulas } from "../formula/formula-engine";
import { escapeXml } from "../../../core/utils/xml";
import { CellValue } from "../models/cell";
import { XlsxStyleService } from "./xlsx-style-service";
import {
  buildWorkbookRelationships,
  buildWorkbookXml,
  planPackage,
  worksheetContentType,
  XlsxPackageContext,
} from "./xlsx-package";

export interface SerializedXlsxXmls {
  worksheets: { path: string; xml: string }[];
  sharedStringsXml: string;
  workbookXml: string;
  relationshipsXml: string;
  stylesXml: string;
  /** Parts created by this save that need a content-type override. */
  newParts: { path: string; contentType: string }[];
  /** Part path chosen for each sheet of the workbook (index-aligned). */
  sheetAssignments: { partPath: string; chartsheet: boolean }[];
}

export class XlsxService {
  buildXmlBundle(
    data: WorkbookData,
    styleService: XlsxStyleService = new XlsxStyleService(),
    originalDocs?: Map<string, Document>,
    packageContext?: XlsxPackageContext
  ): SerializedXlsxXmls {
    const context: XlsxPackageContext = packageContext ?? {};
    const plan = planPackage(data, context);
    // 1. Collect all shared strings
    const stringMap = new Map<string, number>();
    const sharedStrings: string[] = [];

    const getStringIndex = (text: string): number => {
      if (stringMap.has(text)) return stringMap.get(text)!;
      const idx = sharedStrings.length;
      stringMap.set(text, idx);
      sharedStrings.push(text);
      return idx;
    };

    // 2. Build Worksheets XML
    const worksheets: { path: string; xml: string }[] = [];

    const parser =
      typeof DOMParser !== "undefined"
        ? new DOMParser()
        : new (globalThis as any).DOMParser();
    const serializer =
      typeof XMLSerializer !== "undefined"
        ? new XMLSerializer()
        : new (globalThis as any).XMLSerializer();

    for (let sIdx = 0; sIdx < data.sheets.length; sIdx++) {
      const sheet = data.sheets[sIdx];
      const planEntry = plan.sheets[sIdx];
      // Chart sheets are not cell grids - leave the original part untouched.
      if (planEntry.chartsheet) continue;
      evaluateSheetFormulas(sheet);

      // Group cells by row
      const rowMap = new Map<
        number,
        { col: number; val: CellValue; formula?: string; styleIdx?: number }[]
      >();
      for (const key in sheet.cells) {
        const [r, c] = key.split(",").map((n) => parseInt(n, 10));
        const cell = sheet.cells[key];
        if (
          cell &&
          (cell.value !== undefined ||
            cell.formula ||
            (cell.style && Object.keys(cell.style).length > 0) ||
            cell.rawStyleIndex !== undefined)
        ) {
          const styleIdx = styleService.getOrCreateStyleIndex(cell.style, cell.rawStyleIndex);
          if (!rowMap.has(r)) rowMap.set(r, []);
          rowMap.get(r)!.push({
            col: c,
            val: cell.value,
            formula: cell.formula,
            styleIdx,
          });
        }
      }

      const sortedRows = Array.from(rowMap.keys()).sort((a, b) => a - b);
      let sheetDataXml = `<sheetData>`;

      for (const r of sortedRows) {
        const cols = rowMap.get(r)!.sort((a, b) => a.col - b.col);
        const rowHt = sheet.rowHeights[r];
        const htAttr = rowHt ? ` ht="${(rowHt / 1.33).toFixed(1)}" customHeight="1"` : "";
        sheetDataXml += `<row r="${r + 1}"${htAttr}>`;

        for (const cellItem of cols) {
          const a1 = coordToA1(r, cellItem.col);
          const fXml = cellItem.formula
            ? `<f>${escapeXml(cellItem.formula.replace(/^=/, ""))}</f>`
            : "";
          const sAttr =
            cellItem.styleIdx !== undefined && cellItem.styleIdx !== 0
              ? ` s="${cellItem.styleIdx}"`
              : "";

          if (typeof cellItem.val === "string" && !cellItem.formula) {
            const strIdx = getStringIndex(cellItem.val);
            sheetDataXml += `<c r="${a1}"${sAttr} t="s">${fXml}<v>${strIdx}</v></c>`;
          } else if (typeof cellItem.val === "boolean") {
            sheetDataXml += `<c r="${a1}"${sAttr} t="b">${fXml}<v>${cellItem.val ? 1 : 0}</v></c>`;
          } else if (typeof cellItem.val === "number") {
            sheetDataXml += `<c r="${a1}"${sAttr}>${fXml}<v>${cellItem.val}</v></c>`;
          } else if (cellItem.val !== null && cellItem.val !== undefined) {
            sheetDataXml += `<c r="${a1}"${sAttr}>${fXml}<v>${escapeXml(String(cellItem.val))}</v></c>`;
          } else if (cellItem.formula) {
            sheetDataXml += `<c r="${a1}"${sAttr}>${fXml}</c>`;
          } else if (cellItem.styleIdx !== undefined && cellItem.styleIdx !== 0) {
            sheetDataXml += `<c r="${a1}"${sAttr}/>`;
          }
        }
        sheetDataXml += `</row>`;
      }
      sheetDataXml += `</sheetData>`;

      // Column widths XML
      let colsXml = "";
      const colIndices = Object.keys(sheet.colWidths).map((k) => parseInt(k, 10));
      if (colIndices.length > 0) {
        colsXml = `<cols>`;
        for (const c of colIndices) {
          const w = (sheet.colWidths[c] / 8.5).toFixed(2);
          colsXml += `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`;
        }
        colsXml += `</cols>`;
      }

      // Merges XML
      let mergesXml = "";
      if (sheet.merges && sheet.merges.length > 0) {
        mergesXml = `<mergeCells count="${sheet.merges.length}">`;
        for (const m of sheet.merges) {
          const ref = `${coordToA1(m.startRow, m.startCol)}:${coordToA1(m.endRow, m.endCol)}`;
          mergesXml += `<mergeCell ref="${ref}"/>`;
        }
        mergesXml += `</mergeCells>`;
      }

      const targetPath = planEntry.partPath;
      const origDoc = originalDocs?.get(targetPath);

      let finalWsXml: string;
      if (origDoc) {
        // Parse fragments in the worksheet's namespace; otherwise they are saved with
        // xmlns="", which takes the cells out of the SpreadsheetML namespace.
        const ns = origDoc.documentElement.namespaceURI;
        const parseFragment = (xml: string): Element =>
          parser.parseFromString(
            ns ? xml.replace(/^<\w+/, (tag) => `${tag} xmlns="${ns}"`) : xml,
            "application/xml"
          ).documentElement;

        // Update sheetData in existing DOM
        const newSheetData = parseFragment(sheetDataXml);
        const oldSheetData = origDoc.getElementsByTagName("sheetData")[0];
        if (oldSheetData && oldSheetData.parentNode) {
          const imported = origDoc.importNode(newSheetData, true);
          oldSheetData.parentNode.replaceChild(imported, oldSheetData);
        }

        // Update cols
        if (colsXml) {
          const parsedCols = parseFragment(colsXml);
          const oldCols = origDoc.getElementsByTagName("cols")[0];
          if (oldCols && oldCols.parentNode) {
            oldCols.parentNode.replaceChild(origDoc.importNode(parsedCols, true), oldCols);
          } else {
            const curSheetData = origDoc.getElementsByTagName("sheetData")[0];
            if (curSheetData && curSheetData.parentNode) {
              curSheetData.parentNode.insertBefore(origDoc.importNode(parsedCols, true), curSheetData);
            }
          }
        }

        // Update mergeCells
        if (mergesXml) {
          const parsedMerges = parseFragment(mergesXml);
          const oldMerges = origDoc.getElementsByTagName("mergeCells")[0];
          if (oldMerges && oldMerges.parentNode) {
            oldMerges.parentNode.replaceChild(origDoc.importNode(parsedMerges, true), oldMerges);
          } else {
            const curSheetData = origDoc.getElementsByTagName("sheetData")[0];
            if (curSheetData && curSheetData.parentNode) {
              if (curSheetData.nextSibling) {
                curSheetData.parentNode.insertBefore(origDoc.importNode(parsedMerges, true), curSheetData.nextSibling);
              } else {
                curSheetData.parentNode.appendChild(origDoc.importNode(parsedMerges, true));
              }
            }
          }
        }

        finalWsXml = serializer.serializeToString(origDoc);
        if (!finalWsXml.startsWith("<?xml")) {
          finalWsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + finalWsXml;
        }
      } else {
        finalWsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${colsXml}
  ${sheetDataXml}
  ${mergesXml}
</worksheet>`;
      }

      worksheets.push({
        path: targetPath,
        xml: finalWsXml,
      });
    }

    // 3. Write Shared Strings XML
    let sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">`;
    for (const str of sharedStrings) {
      sstXml += `<si><t>${escapeXml(str)}</t></si>`;
    }
    sstXml += `</sst>`;

    // 4. Write Workbook XML
    //    The original <workbook> document is reused so fileVersion, workbookPr,
    //    bookViews, definedNames, calcPr, pivotCaches, extLst and the mc: /
    //    x15 / xr namespace declarations all survive. Only <sheets> is rebuilt.
    const wbXml = buildWorkbookXml(data, plan, context.workbookXml);

    // 5. Write Relationships
    //    Merge-preserving: unmatched relationships (vbaProject, calcChain,
    //    theme, externalLink, pivotCacheDefinition, customXml, ...) keep their
    //    original ids; only worksheet/sharedStrings/styles entries are touched.
    const relsXml = buildWorkbookRelationships(plan, context.relationshipsXml);

    // 6. Styles XML
    const stylesXml = styleService.toXml();

    const newParts = plan.sheets
      .filter((entry) => entry.isNew && !entry.chartsheet)
      .map((entry) => ({ path: entry.partPath, contentType: worksheetContentType() }));

    return {
      worksheets,
      sharedStringsXml: sstXml,
      workbookXml: wbXml,
      relationshipsXml: relsXml,
      stylesXml,
      newParts,
      sheetAssignments: plan.sheets.map((entry) => ({
        partPath: entry.partPath,
        chartsheet: entry.chartsheet,
      })),
    };
  }
}

export const defaultXlsxService = new XlsxService();

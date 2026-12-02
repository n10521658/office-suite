import { CellRange, a1ToCoord, coordToA1 } from "../models/coordinates";
import { decodeLinkText } from "../../links/link-text";

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;

export interface SheetLinkTarget {
  /** Index of the linked sheet, or null to stay on the current one. */
  sheetIndex: number | null;
  ranges: CellRange[];
}

/** Parse "A1", "$A$1:B2", "A:C" or "3:5". Reversed corners are put in order. */
export function parseCellRange(text: string): CellRange | null {
  const parts = text.replace(/\$/g, "").trim().toUpperCase().split(":").map((p) => p.trim());
  if (parts.length > 2) return null;
  const [first, last = first] = parts;

  let startRow: number, startCol: number, endRow: number, endCol: number;
  const start = a1ToCoord(first);
  const end = a1ToCoord(last);
  if (start && end) {
    ({ row: startRow, col: startCol } = start);
    ({ row: endRow, col: endCol } = end);
  } else if (parts.length === 2 && /^[A-Z]+$/.test(first) && /^[A-Z]+$/.test(last)) {
    startRow = 0;
    endRow = MAX_ROWS - 1;
    startCol = a1ToCoord(`${first}1`)!.col;
    endCol = a1ToCoord(`${last}1`)!.col;
  } else if (parts.length === 2 && /^\d+$/.test(first) && /^\d+$/.test(last)) {
    startRow = parseInt(first, 10) - 1;
    endRow = parseInt(last, 10) - 1;
    startCol = 0;
    endCol = MAX_COLS - 1;
  } else {
    return null;
  }

  const range = {
    startRow: Math.min(startRow, endRow),
    startCol: Math.min(startCol, endCol),
    endRow: Math.max(startRow, endRow),
    endCol: Math.max(startCol, endCol),
  };
  if (range.startRow < 0 || range.endRow >= MAX_ROWS || range.endCol >= MAX_COLS) return null;
  return range;
}

/** Parse a comma-separated list such as "A1:B2,C3:D4". Null if any part is not a range. */
export function parseCellRanges(text: string): CellRange[] | null {
  const ranges: CellRange[] = [];
  for (const part of text.split(",")) {
    const range = parseCellRange(part);
    if (!range) return null;
    ranges.push(range);
  }
  return ranges;
}

/**
 * Resolve "Sheet", "Sheet#A1:B2,C3:D4" or "A1:B2" against a workbook's sheet names.
 * A sheet name wins over a cell address, so a sheet called "Q1" stays linkable.
 * Returns null when the link names no known sheet or has an invalid address.
 */
export function parseSheetLink(subpath: string, sheetNames: string[]): SheetLinkTarget | null {
  const fold = (name: string) => name.normalize("NFC").replace(/\s+/g, " ").trim().toLowerCase();
  const names = sheetNames.map(fold);
  const findSheet = (name: string): number => {
    const exact = names.indexOf(fold(name));
    return exact >= 0 ? exact : names.indexOf(fold(decodeLinkText(name)));
  };

  const whole = findSheet(subpath);
  if (whole >= 0) return { sheetIndex: whole, ranges: [] };

  const split = subpath.lastIndexOf("#");
  const ranges = parseCellRanges(decodeLinkText(subpath.slice(split + 1)));
  if (!ranges) return null;
  if (split < 0) return { sheetIndex: null, ranges };

  const sheetIndex = findSheet(subpath.slice(0, split));
  return sheetIndex >= 0 ? { sheetIndex, ranges } : null;
}

/** Clip ranges to the sheet's grid, dropping those entirely outside it. */
export function clipRanges(ranges: CellRange[], rowCount: number, colCount: number): CellRange[] {
  return ranges
    .filter((r) => r.startRow < rowCount && r.startCol < colCount)
    .map((r) => ({
      ...r,
      endRow: Math.min(r.endRow, rowCount - 1),
      endCol: Math.min(r.endCol, colCount - 1),
    }));
}

/** Format ranges as "A1:B2,C3". */
export function formatCellRanges(ranges: CellRange[]): string {
  return ranges
    .map((r) => {
      const start = coordToA1(Math.min(r.startRow, r.endRow), Math.min(r.startCol, r.endCol));
      const end = coordToA1(Math.max(r.startRow, r.endRow), Math.max(r.startCol, r.endCol));
      return start === end ? start : `${start}:${end}`;
    })
    .join(",");
}

/** Build the part of a link after the file name. Omit the sheet name for CSV/TSV files. */
export function formatSheetLink(sheetName: string | null, ranges: CellRange[]): string {
  const address = formatCellRanges(ranges);
  if (sheetName === null) return `#${address}`;
  return `#${sheetName.replace(/%/g, "%25").replace(/\|/g, "%7C")}#${address}`;
}

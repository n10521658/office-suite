/**
 * Reader for legacy Excel 97-2003 workbooks (.xls): BIFF8 records ([MS-XLS]) in
 * a compound file. Reads values, number formats, cell styles, sizes, merges and
 * the VBA project.
 *
 * Formulas are stored as compiled tokens, which are not decoded: cells show the
 * result Excel saved. `CellData.formula` must stay unset, because the formula
 * engine would otherwise replace that result.
 */

import { CellData, CellStyle, CellValue } from "../models/cell";
import { cellKey } from "../models/coordinates";
import { SheetData, WorkbookData, createDefaultSheet } from "../models/workbook";
import { openCfb } from "./cfb-reader";
import { parseCSV } from "./csv-service";
import {
  BUILTIN_NUMBER_FORMATS,
  formatExcelNumber,
  formatShortDate,
} from "./excel-number-format";
import { VbaProject, parseVbaProject } from "./vba-project";

const BIFF8 = 0x0600;
const MAX_COLUMNS = 256;
/** Styled blank cells can run to the sheet's last row, so they extend the grid only this far past the data. */
const MAX_BLANK_ROWS = 100;
const MAX_BLANK_COLUMNS = 10;

const REC = {
  FORMULA: 0x06,
  EOF: 0x0a,
  DATEMODE: 0x22,
  FILEPASS: 0x2f,
  FONT: 0x31,
  CONTINUE: 0x3c,
  COLINFO: 0x7d,
  BOUNDSHEET: 0x85,
  PALETTE: 0x92,
  MULRK: 0xbd,
  MULBLANK: 0xbe,
  RSTRING: 0xd6,
  XF: 0xe0,
  MERGEDCELLS: 0xe5,
  SST: 0xfc,
  LABELSST: 0xfd,
  BLANK: 0x201,
  NUMBER: 0x203,
  LABEL: 0x204,
  BOOLERR: 0x205,
  STRING: 0x207,
  ROW: 0x208,
  RK: 0x27e,
  FORMAT: 0x41e,
  BOF: 0x809,
};

const OLD_VERSION =
  "This workbook is from Excel 95 or earlier. Save it again in Excel as .xlsx to open it here.";

const ERRORS: Record<number, string> = {
  0x00: "#NULL!",
  0x07: "#DIV/0!",
  0x0f: "#VALUE!",
  0x17: "#REF!",
  0x1d: "#NAME?",
  0x24: "#NUM!",
  0x2a: "#N/A",
};

/** Colours 8 to 63 of a workbook that has no PALETTE record. */
const DEFAULT_PALETTE = (
  "000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff " +
  "800000 008000 000080 808000 800080 008080 c0c0c0 808080 " +
  "9999ff 993366 ffffcc ccffff 660066 ff8080 0066cc ccccff " +
  "000080 ff00ff ffff00 00ffff 800080 800000 008080 0000ff " +
  "00ccff ccffff ccffcc ffff99 99ccff ff99cc cc99ff ffcc99 " +
  "3366ff 33cccc 99cc00 ffcc00 ff9900 ff6600 666699 969696 " +
  "003366 339966 003300 333300 993300 993366 333399 333333"
)
  .split(" ")
  .map((hex) => `#${hex}`);

const BORDER_STYLES: Record<number, string> = {
  1: "1px solid",
  2: "2px solid",
  3: "1px dashed",
  4: "1px dotted",
  5: "3px solid",
  6: "3px double",
  7: "1px dotted",
  8: "2px dashed",
  9: "1px dashed",
  10: "2px dashed",
  11: "1px dashed",
  12: "2px dashed",
  13: "2px dashed",
};

export interface XlsFile {
  workbook: WorkbookData;
  /** Null when the workbook has no macros. Never executed. */
  vbaProject: VbaProject | null;
}

interface BiffRecord {
  type: number;
  data: DataView;
}

interface XlsFont {
  style: CellStyle;
  colorIndex: number;
}

interface XlsFormat {
  style?: CellStyle;
  formatId: number;
}

interface SheetEntry {
  name: string;
  offset: number;
  type: number;
}

interface Globals {
  sheets: SheetEntry[];
  strings: string[];
  numberFormats: Map<number, string>;
  xfs: XlsFormat[];
  date1904: boolean;
}

/** Many exports named .xls are really .xlsx packages, which need the .xlsx reader. */
export function isZipPackage(bytes: Uint8Array): boolean {
  return bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;
}

/** Text of a delimited export named .xls, or null when the bytes are something else. */
function decodeText(bytes: Uint8Array): string | null {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes);
  if (!bytes.length || bytes.subarray(0, 4096).some((b) => b < 9 || (b > 13 && b < 32))) return null;
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder("windows-1252").decode(bytes);
  }
}

/** Parse an .xls file. Throws an Error with a readable message when it cannot be opened. */
export function parseXls(bytes: Uint8Array): XlsFile {
  if (bytes[0] !== 0xd0 || bytes[1] !== 0xcf) {
    const text = decodeText(bytes);
    if (text === null || /^\s*</.test(text)) {
      throw new Error("This is not an Excel 97-2003 workbook. It may be another format named .xls.");
    }
    // The first line is often a title without delimiters, so it cannot show which one is used.
    return { workbook: parseCSV(text, text.includes("\t") ? "\t" : undefined, true), vbaProject: null };
  }
  const cfb = openCfb(bytes);
  if (!cfb.hasStream("Workbook")) {
    throw new Error(OLD_VERSION);
  }

  let workbook: WorkbookData;
  try {
    workbook = parseWorkbookStream(cfb.readStream("Workbook"));
  } catch (err) {
    if (err instanceof RangeError) throw new Error("The workbook is damaged.");
    throw err;
  }

  const hasMacros = cfb.listStreams().some((s) => /(^|\/)vba\/dir$/i.test(s.path));
  return { workbook, vbaProject: hasMacros ? parseVbaProject(bytes) : null };
}

function parseWorkbookStream(stream: Uint8Array): WorkbookData {
  const globals = readGlobals(stream);
  const sheets = globals.sheets
    .filter((entry) => entry.type !== 6) // VBA modules from Excel 95
    .map((entry, index) => readSheet(stream, entry, index, globals));
  return { sheets: sheets.length ? sheets : [createDefaultSheet()], activeSheetIndex: 0 };
}

/** Records of the substream at `offset`, leaving out embedded charts. */
function* substream(stream: Uint8Array, offset: number): Generator<BiffRecord> {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  let depth = 0;
  let pos = offset;
  while (pos + 4 <= stream.length) {
    const type = view.getUint16(pos, true);
    const length = view.getUint16(pos + 2, true);
    pos += 4;
    if (pos + length > stream.length) throw new RangeError("Truncated record");
    const data = new DataView(stream.buffer, stream.byteOffset + pos, length);
    pos += length;

    if (type === REC.BOF) {
      if (depth === 0 && data.getUint16(0, true) !== BIFF8) {
        throw new Error(OLD_VERSION);
      }
      depth++;
    } else if (depth === 0) {
      throw new RangeError("Substream does not start with BOF");
    } else if (type === REC.EOF) {
      if (--depth === 0) return;
    } else if (depth === 1) {
      yield { type, data };
    }
  }
}

/** Reads strings from a record and the CONTINUE records after it. */
class StringReader {
  private segment = 0;
  private pos: number;

  constructor(private segments: DataView[], start: number) {
    this.pos = start;
  }

  private byte(): number {
    while (this.pos >= this.segments[this.segment].byteLength) this.nextSegment();
    return this.segments[this.segment].getUint8(this.pos++);
  }

  private nextSegment(): void {
    if (this.segment + 1 >= this.segments.length) throw new RangeError("String runs past its record");
    this.segment++;
    this.pos = 0;
  }

  private u16(): number {
    return this.byte() | (this.byte() << 8);
  }

  private skip(count: number): void {
    while (count > 0) {
      const available = this.segments[this.segment].byteLength - this.pos;
      if (count <= available) {
        this.pos += count;
        return;
      }
      count -= available;
      this.nextSegment();
    }
  }

  read(lengthBytes: 1 | 2 = 2): string {
    const length = lengthBytes === 1 ? this.byte() : this.u16();
    const flags = this.byte();
    const runs = flags & 0x08 ? this.u16() : 0;
    const phonetic = flags & 0x04 ? this.u16() + this.u16() * 0x10000 : 0;

    let wide = (flags & 1) === 1;
    const units: number[] = [];
    while (units.length < length) {
      if (this.pos >= this.segments[this.segment].byteLength) {
        // Characters that continue in a new record start with a fresh width flag.
        this.nextSegment();
        wide = (this.byte() & 1) === 1;
        continue;
      }
      units.push(wide ? this.u16() : this.byte());
    }
    this.skip(runs * 4 + phonetic);

    let text = "";
    for (let i = 0; i < units.length; i += 4096) {
      text += String.fromCharCode(...units.slice(i, i + 4096));
    }
    return text;
  }
}

function readString(data: DataView, offset: number, lengthBytes: 1 | 2 = 2): string {
  return new StringReader([data], offset).read(lengthBytes);
}

function readGlobals(stream: Uint8Array): Globals {
  const sheets: SheetEntry[] = [];
  const fonts: XlsFont[] = [];
  const xfRecords: DataView[] = [];
  const numberFormats = new Map(Object.entries(BUILTIN_NUMBER_FORMATS).map(([id, code]) => [Number(id), code]));
  const palette = [...DEFAULT_PALETTE];
  const sst: DataView[] = [];
  let date1904 = false;
  let previous = 0;

  for (const { type, data } of substream(stream, 0)) {
    switch (type) {
      case REC.FILEPASS:
        throw new Error("This workbook is password-protected. Remove the password in Excel to open it here.");
      case REC.DATEMODE:
        date1904 = data.getUint16(0, true) === 1;
        break;
      case REC.BOUNDSHEET:
        sheets.push({ offset: data.getUint32(0, true), type: data.getUint8(5), name: readString(data, 6, 1) });
        break;
      case REC.FONT:
        fonts.push(readFont(data));
        break;
      case REC.FORMAT:
        numberFormats.set(data.getUint16(0, true), readString(data, 2));
        break;
      case REC.XF:
        xfRecords.push(data);
        break;
      case REC.PALETTE:
        for (let i = 0; i < Math.min(data.getUint16(0, true), palette.length); i++) {
          palette[i] = `#${[0, 1, 2]
            .map((c) => data.getUint8(2 + i * 4 + c).toString(16).padStart(2, "0"))
            .join("")}`;
        }
        break;
      case REC.SST:
        sst.push(data);
        break;
      case REC.CONTINUE:
        if (previous === REC.SST) sst.push(data);
        break;
    }
    if (type !== REC.CONTINUE) previous = type;
  }

  const strings: string[] = [];
  if (sst.length) {
    const reader = new StringReader(sst, 8);
    const count = sst[0].getUint32(4, true);
    for (let i = 0; i < count; i++) strings.push(reader.read());
  }

  return {
    sheets,
    strings,
    numberFormats,
    xfs: xfRecords.map((data) => readXf(data, fonts, palette)),
    date1904,
  };
}

function readFont(data: DataView): XlsFont {
  const flags = data.getUint16(2, true);
  const style: CellStyle = {
    fontSize: data.getUint16(0, true) / 20,
    fontFamily: readString(data, 14, 1),
  };
  if (data.getUint16(6, true) >= 600) style.bold = true;
  if (flags & 0x02) style.italic = true;
  if (flags & 0x08) style.strike = true;
  if (data.getUint8(10) !== 0) style.underline = true;
  return { style, colorIndex: data.getUint16(4, true) };
}

function readXf(data: DataView, fonts: XlsFont[], palette: string[]): XlsFormat {
  // Indexes 64 and above are the automatic colours, which are left to the theme.
  const color = (index: number): string | undefined => (index < 8 ? palette[index] : palette[index - 8]);

  // There is no font 4: the list skips that index.
  const fontIndex = data.getUint16(0, true);
  const font = fonts[fontIndex > 4 ? fontIndex - 1 : fontIndex];
  const style: CellStyle = { ...font?.style };
  const fontColor = font && color(font.colorIndex);
  if (fontColor) style.color = fontColor;

  const alignment = data.getUint8(6);
  const horizontal = alignment & 0x07;
  if (horizontal === 1) style.align = "left";
  else if (horizontal === 2 || horizontal === 6) style.align = "center";
  else if (horizontal === 3) style.align = "right";
  style.verticalAlign = (["top", "middle", "bottom"] as const)[(alignment >> 4) & 0x07];
  if (alignment & 0x08) style.wrap = true;

  const lines = data.getUint32(10, true);
  const more = data.getUint32(14, true);
  const border = (line: number, colorIndex: number): string | undefined =>
    BORDER_STYLES[line] && `${BORDER_STYLES[line]} ${color(colorIndex) ?? "#000000"}`;
  style.borderLeft = border(lines & 0x0f, (lines >>> 16) & 0x7f);
  style.borderRight = border((lines >>> 4) & 0x0f, (lines >>> 23) & 0x7f);
  style.borderTop = border((lines >>> 8) & 0x0f, more & 0x7f);
  style.borderBottom = border((lines >>> 12) & 0x0f, (more >>> 7) & 0x7f);

  const pattern = more >>> 26;
  const fill = data.getUint16(18, true);
  if (pattern === 1) style.background = color(fill & 0x7f);
  else if (pattern > 1) style.background = color((fill >>> 7) & 0x7f);

  return { style, formatId: data.getUint16(2, true) };
}

function decodeRk(rk: number): number {
  let value: number;
  if (rk & 0x02) {
    value = rk >> 2;
  } else {
    const buffer = new DataView(new ArrayBuffer(8));
    buffer.setInt32(4, rk & ~0x03, true);
    value = buffer.getFloat64(0, true);
  }
  return rk & 0x01 ? value / 100 : value;
}

function readSheet(stream: Uint8Array, entry: SheetEntry, index: number, globals: Globals): SheetData {
  const sheet = createDefaultSheet(`sheet_${index + 1}`, entry.name);
  if (entry.type !== 0) {
    // Chart sheets have no cells. Excel 4 macro sheets are not shown.
    if (entry.type === 2) sheet.chartsheet = true;
    return sheet;
  }

  let maxRow = 0;
  let maxCol = 0;
  let blankRow = 0;
  let blankCol = 0;
  const setCell = (row: number, col: number, xfIndex: number, value: CellValue): void => {
    if (col >= MAX_COLUMNS) return;
    const xf = globals.xfs[xfIndex];
    const cell: CellData = { value, style: xf?.style };
    if (typeof value === "number") cell.formatted = formatNumber(value, xf?.formatId ?? 0, globals);
    else if (typeof value === "boolean") cell.formatted = value ? "TRUE" : "FALSE";
    else if (value !== null) cell.formatted = String(value);
    sheet.cells[cellKey(row, col)] = cell;
    if (value === null) {
      blankRow = Math.max(blankRow, row);
      blankCol = Math.max(blankCol, col);
    } else {
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
    }
  };

  /** A formula whose text result follows in a STRING record. */
  let pending: { row: number; col: number; xf: number } | null = null;
  let pendingText: DataView[] = [];
  const finishPending = (): void => {
    if (pending && pendingText.length) {
      setCell(pending.row, pending.col, pending.xf, new StringReader(pendingText, 0).read());
      pending = null;
    }
    pendingText = [];
  };

  for (const { type, data } of substream(stream, entry.offset)) {
    if (type === REC.CONTINUE) {
      if (pendingText.length) pendingText.push(data);
      continue;
    }
    finishPending();
    const u16 = (offset: number): number => data.getUint16(offset, true);

    switch (type) {
      case REC.NUMBER:
        setCell(u16(0), u16(2), u16(4), data.getFloat64(6, true));
        break;
      case REC.RK:
        setCell(u16(0), u16(2), u16(4), decodeRk(data.getInt32(6, true)));
        break;
      case REC.MULRK:
        for (let i = 0; 4 + i * 6 + 6 <= data.byteLength - 2; i++) {
          setCell(u16(0), u16(2) + i, u16(4 + i * 6), decodeRk(data.getInt32(6 + i * 6, true)));
        }
        break;
      case REC.BLANK:
        setCell(u16(0), u16(2), u16(4), null);
        break;
      case REC.MULBLANK:
        for (let i = 0; 4 + i * 2 + 2 <= data.byteLength - 2; i++) {
          setCell(u16(0), u16(2) + i, u16(4 + i * 2), null);
        }
        break;
      case REC.LABELSST:
        setCell(u16(0), u16(2), u16(4), globals.strings[data.getUint32(6, true)] ?? "");
        break;
      case REC.LABEL:
      case REC.RSTRING:
        setCell(u16(0), u16(2), u16(4), readString(data, 6));
        break;
      case REC.BOOLERR:
        setCell(u16(0), u16(2), u16(4), boolOrError(data.getUint8(6), data.getUint8(7) === 1));
        break;
      case REC.FORMULA: {
        pending = null;
        const [row, col, xf] = [u16(0), u16(2), u16(4)];
        if (u16(12) !== 0xffff) {
          setCell(row, col, xf, data.getFloat64(6, true));
          break;
        }
        const kind = data.getUint8(6);
        if (kind === 1 || kind === 2) {
          setCell(row, col, xf, boolOrError(data.getUint8(8), kind === 2));
        } else {
          setCell(row, col, xf, "");
          if (kind === 0) pending = { row, col, xf };
        }
        break;
      }
      case REC.STRING:
        pendingText = [data];
        break;
      case REC.ROW: {
        const height = u16(6) & 0x7fff;
        if (height) sheet.rowHeights[u16(0)] = Math.round((height / 20) * 1.33);
        break;
      }
      case REC.COLINFO: {
        const width = Math.round((u16(4) / 256) * 8.5);
        for (let col = u16(0); col <= Math.min(u16(2), MAX_COLUMNS - 1); col++) sheet.colWidths[col] = width;
        break;
      }
      case REC.MERGEDCELLS:
        for (let i = 0; i < u16(0); i++) {
          const at = 2 + i * 8;
          sheet.merges?.push({
            startRow: u16(at),
            endRow: u16(at + 2),
            startCol: u16(at + 4),
            endCol: u16(at + 6),
          });
        }
        break;
    }
  }
  finishPending();

  maxRow = Math.max(maxRow, Math.min(blankRow, maxRow + MAX_BLANK_ROWS));
  maxCol = Math.max(maxCol, Math.min(blankCol, maxCol + MAX_BLANK_COLUMNS));
  sheet.rowCount = Math.max(40, maxRow + 10);
  sheet.colCount = Math.max(26, maxCol + 5);
  return sheet;
}

function boolOrError(value: number, isError: boolean): CellValue {
  return isError ? ERRORS[value] ?? "#ERROR!" : value !== 0;
}

function formatNumber(value: number, formatId: number, globals: Globals): string {
  const code = globals.numberFormats.get(formatId);
  if (code === undefined && (formatId === 14 || formatId === 22)) {
    return formatShortDate(value, globals.date1904, formatId === 22);
  }
  return formatExcelNumber(value, code, globals.date1904);
}

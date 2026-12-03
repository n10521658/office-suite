import assert from "node:assert/strict";
import { parseCSV, parseSheetLink, parseVbaLink, parseXls } from "../src/domain/spreadsheet";
import { formatExcelNumber } from "../src/domain/spreadsheet/services/excel-number-format";

const u16 = (v: number) => [v & 0xff, (v >> 8) & 0xff];
const u32 = (v: number) => [...u16(v & 0xffff), ...u16(v >>> 16)];
const ascii = (text: string) => [...text].map((c) => c.charCodeAt(0));
const f64 = (v: number) => [...new Uint8Array(new Float64Array([v]).buffer)];
const rec = (type: number, ...data: number[]) => [...u16(type), ...u16(data.length), ...data];
const bof = (kind: number, version = 0x600) => rec(0x809, ...u16(version), ...u16(kind), ...new Array(12).fill(0));
const cell = (row: number, col: number, xf: number) => [...u16(row), ...u16(col), ...u16(xf)];

/** A compound file whose streams all use regular 512-byte sectors. */
function buildCfb(streams: Record<string, number[]>): Uint8Array {
  const FREE = 0xffffffff;
  const END = 0xfffffffe;
  interface Node { name: string; data?: number[]; children: number[]; start: number }
  const nodes: Node[] = [{ name: "Root Entry", children: [], start: END }];
  for (const [path, data] of Object.entries(streams)) {
    let parent = 0;
    for (const [i, name] of path.split("/").entries()) {
      const isStream = i === path.split("/").length - 1;
      let index = nodes[parent].children.find((c) => nodes[c].name === name);
      if (index === undefined) {
        index = nodes.length;
        nodes.push({ name, data: isStream ? data : undefined, children: [], start: END });
        nodes[parent].children.push(index);
      }
      parent = index;
    }
  }

  // Sector 0 is the FAT, then the directory, then the streams.
  const fat: number[] = [0xfffffffd];
  const body: number[] = [];
  const add = (data: number[]): number => {
    const start = fat.length;
    const count = Math.ceil(data.length / 512);
    for (let i = 0; i < count; i++) fat.push(i === count - 1 ? END : start + i + 1);
    for (const byte of data) body.push(byte);
    while (body.length % 512) body.push(0);
    return start;
  };
  const directorySize = Math.ceil(nodes.length / 4) * 512;
  add(new Array(directorySize).fill(0));
  for (const node of nodes) if (node.data) node.start = add(node.data);

  const siblingOf = new Map<number, number>();
  for (const node of nodes) node.children.forEach((c, i) => siblingOf.set(c, node.children[i + 1] ?? FREE));
  const directory = nodes.flatMap((node, i) => {
    const name = [...node.name].flatMap((c) => u16(c.charCodeAt(0)));
    return [
      ...name, ...new Array(64 - name.length).fill(0), ...u16(name.length + 2),
      i === 0 ? 5 : node.data ? 2 : 1, 1,
      ...u32(FREE), ...u32(siblingOf.get(i) ?? FREE), ...u32(node.children[0] ?? FREE),
      ...new Array(36).fill(0), ...u32(node.start), ...u32(node.data?.length ?? 0), ...u32(0),
    ];
  });
  directory.forEach((byte, i) => (body[i] = byte));

  while (fat.length < 128) fat.push(FREE);
  assert.equal(fat.length, 128, "fixture fits one FAT sector");
  const header = [
    0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...new Array(16).fill(0),
    ...u16(0x3e), ...u16(3), ...u16(0xfffe), ...u16(9), ...u16(6), ...new Array(10).fill(0),
    ...u32(1), ...u32(1), ...u32(0), ...u32(1 /* no mini stream */), ...u32(END), ...u32(0), ...u32(END), ...u32(0),
    ...u32(0), ...new Array(108).fill(u32(FREE)).flat(),
  ];
  return new Uint8Array([...header, ...fat.flatMap(u32), ...body]);
}

/** A VBA compressed container that holds only literal tokens. */
function vbaContainer(data: number[]): number[] {
  const tokens: number[] = [];
  for (let i = 0; i < data.length; i += 8) tokens.push(0, ...data.slice(i, i + 8));
  return [1, ...u16(0xb000 | (tokens.length - 1)), ...tokens];
}

function vbaStreams(): Record<string, number[]> {
  const sized = (id: number, data: number[]) => [...u16(id), ...u32(data.length), ...data];
  const dir = [
    ...sized(0x03, u16(1252)), ...sized(0x04, ascii("VBAProject")),
    ...sized(0x0f, u16(1)), ...sized(0x13, u16(0)),
    ...sized(0x19, ascii("Module1")), ...sized(0x1a, ascii("Module1")), ...sized(0x32, []),
    ...sized(0x1c, []), ...sized(0x48, []), ...sized(0x31, u32(0)),
    ...u16(0x21), ...u32(0), ...u16(0x2b), ...u32(0),
  ];
  return {
    "_VBA_PROJECT_CUR/VBA/dir": vbaContainer(dir),
    "_VBA_PROJECT_CUR/VBA/Module1": vbaContainer(ascii("Sub A()\r\nEnd Sub\r\n")),
  };
}

function buildWorkbook(extraGlobals: number[] = []): number[] {
  const font = (bold: boolean, colorIndex: number) =>
    rec(0x31, ...u16(200), ...u16(0), ...u16(colorIndex), ...u16(bold ? 700 : 400), 0, 0, 0, 0, 0, 0, 5, 0, ...ascii("Arial"));
  const xf = (fontIndex: number, format: number, borders = 0, fill = 0, colors = 0) =>
    rec(0xe0, ...u16(fontIndex), ...u16(format), ...u16(0), 0x20 | 2, 0, 0, 0, ...u32(borders), ...u32(fill), ...u16(colors));

  const globals = (offsets: number[]) => [
    ...bof(5),
    ...extraGlobals,
    ...rec(0x22, ...u16(0)),
    // Font indexes are 0, 1, 2, 3, 5.
    ...font(false, 0x7fff), ...font(false, 0x7fff), ...font(false, 0x7fff), ...font(false, 0x7fff), ...font(true, 10),
    ...rec(0x41e, ...u16(164), ...u16(10), 0, ...ascii("dd/mm/yyyy")),
    ...xf(0, 0),
    ...xf(5, 164, 1 << 8, (1 << 26) | 8, 13),
    ...rec(0x85, ...u32(offsets[0]), 0, 0, 5, 0, ...ascii("First")),
    ...rec(0x85, ...u32(offsets[1]), 0, 0, 2, 1, ...u16(0x416), ...u16(0x31)),
    // "plain", a rich string, then one that changes to 16-bit characters in its CONTINUE.
    ...rec(0xfc, ...u32(3), ...u32(3), ...u16(5), 0, ...ascii("plain"),
      ...u16(4), 8, ...u16(1), ...ascii("rich"), 1, 2, 3, 4, ...u16(5), 0, ...ascii("abc")),
    ...rec(0x3c, 1, ...u16(0x20ac), ...u16(0x64)),
    ...rec(0x0a),
  ];

  const first = [
    ...bof(0x10),
    ...rec(0x7d, ...u16(1), ...u16(2), ...u16(2560), ...u16(0), ...u16(0), ...u16(0)),
    ...rec(0x208, ...u16(3), ...u16(0), ...u16(1), ...u16(600), ...u32(0), ...u32(0)),
    ...rec(0xfd, ...cell(0, 0, 0), ...u32(0)),
    ...rec(0xfd, ...cell(0, 1, 0), ...u32(1)),
    ...rec(0xfd, ...cell(0, 2, 0), ...u32(2)),
    ...rec(0x203, ...cell(1, 0, 1), ...f64(45580)),
    ...rec(0x27e, ...cell(1, 1, 0), ...u32((-1234 << 2) | 3)),
    ...rec(0xbd, ...u16(2), ...u16(0), ...u16(0), ...u32((7 << 2) | 2), ...u16(0), ...u32(0x3ff80000), ...u16(1)),
    ...rec(0xbe, ...u16(3), ...u16(0), ...u16(1), ...u16(1), ...u16(1)),
    ...rec(0x205, ...cell(4, 0, 0), 0x2a, 1),
    ...rec(0x205, ...cell(4, 1, 0), 1, 0),
    ...rec(0x06, ...cell(5, 0, 0), ...f64(2.5), ...u16(0), ...u32(0), ...u16(0)),
    ...rec(0x06, ...cell(5, 1, 0), 0, 0, 0, 0, 0, 0, 0xff, 0xff, ...u16(0), ...u32(0), ...u16(0)),
    ...rec(0x207, ...u16(4), 0, ...ascii("text")),
    ...rec(0x06, ...cell(5, 2, 0), 2, 0, 0x07, 0, 0, 0, 0xff, 0xff, ...u16(0), ...u32(0), ...u16(0)),
    // An embedded chart, whose cells must be ignored.
    ...bof(0x20), ...rec(0x203, ...cell(0, 0, 0), ...f64(99)), ...rec(0x0a),
    ...rec(0xe5, ...u16(1), ...u16(6), ...u16(7), ...u16(0), ...u16(2)),
    ...rec(0x0a),
  ];
  const second = [...bof(0x10), ...rec(0x204, ...cell(49, 30, 0), ...u16(3), 0, ...ascii("far")), ...rec(0x0a)];

  const size = globals([0, 0]).length;
  // Sheets are stored in the opposite order to their tabs.
  return [...globals([size + second.length, size]), ...second, ...first];
}

function testNumberFormats(): void {
  const cases: Array<[number, string, string]> = [
    [1234567.891, "#,##0", "1,234,568"],
    [1234.5, "#,##0.000", "1,234.500"],
    [0.256, "0.0%", "25.6%"],
    [1.005, "0.00", "1.01"],
    [-0.001, "0.0", "0.0"],
    [-5, "#,##0;(#,##0)", "(5)"],
    [0, '0;-0;"nil"', "nil"],
    [0.5, "#.##", ".5"],
    [1500, '0.0,"k"', "1.5k"],
    [7, "000", "007"],
    [12345, "0.00E+00", "1.23E+04"],
    [-1234.5, "[$£-809]#,##0.00", "-£1,234.50"],
    [-3, '_-"$"* #,##0.00_-;[Red]-"$"* #,##0.00_-', "-$3.00 "],
    [0.1 + 0.2, "General", "0.3"],
    [0.5, "# ?/?", "0.5"],
    [45580, "dd/mm/yyyy", "15/10/2024"],
    [45580, "[$-F800]dddd, mmmm dd, yyyy", "Tuesday, October 15, 2024"],
    [45580.75, "d-mmm-yy h:mm AM/PM", "15-Oct-24 6:00 PM"],
    [45580.999999, "hh:mm:ss", "00:00:00"],
    [1.5, "[h]:mm", "36:00"],
    [0.0007, "mm:ss.0", "01:00.5"],
    [1, "d/m/yyyy", "1/1/1900"],
    [-1, "dd/mm/yyyy", "-1"],
  ];
  for (const [value, code, expected] of cases) assert.equal(formatExcelNumber(value, code), expected, `${value} ${code}`);
  assert.equal(formatExcelNumber(0, "yyyy-mm-dd", true), "1904-01-01");
}

export function runXlsTestSuite(): void {
  console.log("--- Legacy .xls ---");
  testNumberFormats();
  console.log("✓ Excel number formats");

  const { workbook, vbaProject } = parseXls(buildCfb({ Workbook: buildWorkbook(), ...vbaStreams() }));
  const [first, second] = workbook.sheets;
  assert.deepEqual(workbook.sheets.map((s) => s.name), ["First", "Ж1"]);
  const values = Object.fromEntries(Object.entries(first.cells).map(([key, c]) => [key, c.value]));
  assert.deepEqual(values, {
    "0,0": "plain", "0,1": "rich", "0,2": "abc€d",
    "1,0": 45580, "1,1": -12.34,
    "2,0": 7, "2,1": 1.5,
    "3,0": null, "3,1": null,
    "4,0": "#N/A", "4,1": true,
    "5,0": 2.5, "5,1": "text", "5,2": "#DIV/0!",
  });
  assert.equal(first.cells["1,0"].formatted, "15/10/2024");
  const style = first.cells["3,0"].style;
  assert.equal(style?.bold, true);
  assert.equal(style?.color, "#ff0000");
  assert.equal(style?.background, "#ffff00");
  assert.equal(style?.borderTop, "1px solid #000000");
  assert.equal(style?.align, "center");
  assert.deepEqual(first.merges, [{ startRow: 6, endRow: 7, startCol: 0, endCol: 2 }]);
  assert.equal(first.colWidths[2], 85);
  assert.equal(first.rowHeights[3], 40);
  assert.ok(second.cells["49,30"] && second.rowCount >= 50 && second.colCount >= 31);
  console.log("✓ values, styles, sizes, merges and sheets");

  assert.equal(parseSheetLink("Ж1#A1:B2", workbook.sheets.map((s) => s.name))?.sheetIndex, 1);
  assert.equal(vbaProject?.modules[0].code, "Sub A()\nEnd Sub\n");
  assert.equal(parseVbaLink("Module1.bas#1:2", vbaProject!.modules)?.moduleIndex, 0);
  assert.equal(parseXls(buildCfb({ Workbook: buildWorkbook() })).vbaProject, null);
  console.log("✓ sheet and VBA links resolve");

  const sap = "Title\r\nItem\tSize\r\nPipe\t6\" long\r\nNext\t7\r\n";
  const utf16 = new Uint8Array([0xff, 0xfe, ...[...sap].flatMap((c) => u16(c.charCodeAt(0)))]);
  for (const bytes of [utf16, new Uint8Array(ascii(sap))]) {
    const cells = parseXls(bytes).workbook.sheets[0].cells;
    assert.equal(cells["0,0"].value, "Title");
    assert.equal(cells["2,1"].value, '6" long');
    assert.equal(cells["3,1"].value, 7);
  }
  // Editable .csv files keep their existing quote handling.
  assert.equal(parseCSV('a, "b,c"').sheets[0].cells["0,1"].value, " b,c");
  console.log("✓ text exports named .xls open as delimited text");

  const styledBlanks = [...bof(5), ...rec(0x85, ...u32(0), 0, 0, 1, 0, 0x41), ...rec(0x0a)];
  const at = styledBlanks.length;
  styledBlanks.splice(styledBlanks.length - 4 - 9, 4, ...u32(at));
  const blanks = [...styledBlanks, ...bof(0x10), ...rec(0x201, ...cell(65535, 255, 0)), ...rec(0x0a)];
  const blankSheet = parseXls(buildCfb({ Workbook: blanks })).workbook.sheets[0];
  assert.deepEqual([blankSheet.rowCount, blankSheet.colCount], [110, 26]);

  assert.throws(() => parseXls(new Uint8Array([0x09, 0, 4, 0])), /not an Excel 97-2003/);
  assert.throws(() => parseXls(new Uint8Array(ascii("<html>"))), /not an Excel 97-2003/);
  assert.throws(() => parseXls(buildCfb({ Book: [1] })), /Excel 95/);
  assert.throws(() => parseXls(buildCfb({ Workbook: bof(5, 0x500) })), /Excel 95/);
  assert.throws(() => parseXls(buildCfb({ Workbook: buildWorkbook(rec(0x2f, 0, 0)) })), /password/);
  const whole = buildWorkbook();
  for (let length = 1; length < whole.length; length += 7) {
    try {
      parseXls(buildCfb({ Workbook: whole.slice(0, length) }));
    } catch (err) {
      assert.match((err as Error).message, /damaged/, `truncated at ${length}`);
    }
  }
  console.log("✓ unsupported, encrypted and damaged files give clear errors");
}

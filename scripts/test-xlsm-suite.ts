import fs from "fs";
import path from "path";
import JSZip from "jszip";
if (typeof DOMParser === "undefined") {
  const xmldom = require("@xmldom/xmldom");
  (globalThis as any).DOMParser = xmldom.DOMParser;
  (globalThis as any).XMLSerializer = xmldom.XMLSerializer;
}

import { XlsxDocument } from "../src/infrastructure/spreadsheet/xlsx-document";
import { cellKey } from "../src/domain/spreadsheet";
import { parseVbaProject } from "../src/domain/spreadsheet/services/vba-project";
import { decompressVbaContainer, parseVbaDir } from "../src/domain/spreadsheet/services/ms-ovba";

/**
 * Locate the macro-enabled sample workbook. It is a real Excel-produced file
 * and is intentionally not committed, so the suite skips the fixture-backed
 * checks when it is missing.
 */
function findFixture(): string | undefined {
  const candidates = [
    process.env.OFFICE_SUITE_XLSM,
    path.resolve(__dirname, "..", "..", "_xlsm-fixture", "weekly-plan.xlsm"),
    path.resolve(__dirname, "..", "_xlsm-fixture", "weekly-plan.xlsm"),
    path.resolve(__dirname, "fixtures", "weekly-plan.xlsm"),
    "C:\\Users\\Clinton\\p\\Weekly Plan WC 260914.xlsm",
  ];
  for (const candidate of candidates) {
    if (!candidate) continue;
    try {
      if (fs.statSync(candidate).isFile()) return candidate;
    } catch {
      // keep looking
    }
  }
  return undefined;
}

function bytes(...values: number[]): Uint8Array {
  return new Uint8Array(values);
}

function chunk(field: number, compressed: boolean, payload: number[]): number[] {
  const header = (field & 0x0fff) | (0b011 << 12) | (compressed ? 0x8000 : 0);
  return [header & 0xff, (header >> 8) & 0xff, ...payload];
}

function ascii(text: string): number[] {
  return Array.from(text).map((ch) => ch.charCodeAt(0));
}

function expectEqual(actual: unknown, expected: unknown, label: string): void {
  if (actual !== expected) {
    throw new Error(`${label}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
  }
}

function expectContains(haystack: string, needle: string, label: string): void {
  if (!haystack.includes(needle)) {
    throw new Error(`${label}: expected to contain ${JSON.stringify(needle)}`);
  }
}

function expectThrows(fn: () => void, label: string): void {
  let threw = false;
  try {
    fn();
  } catch {
    threw = true;
  }
  if (!threw) throw new Error(`${label}: expected an error to be thrown`);
}

function decodeText(bytesOut: Uint8Array): string {
  return Buffer.from(bytesOut).toString("utf8");
}

function assertXmlWellFormed(xml: string, label: string): void {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const errors = doc.getElementsByTagName("parsererror");
  if (errors.length > 0) {
    throw new Error(`${label} is not well-formed XML: ${errors[0].textContent}`);
  }
}

// --- 1. MS-OVBA decompressor unit vectors --------------------------------

function testDecompressorVectors(): void {
  console.log("--- MS-OVBA decompression vectors ---");

  // Literal-only chunk: flag byte 0x00 then 5 bytes, chunk size = 5 + 1.
  const hello = new Uint8Array([0x01, ...chunk(5, true, [0x00, ...ascii("Hello")])]);
  expectEqual(decodeText(decompressVbaContainer(hello)), "Hello", "literal chunk");
  console.log('✓ literal-only chunk decompresses to "Hello"');

  // Copy token inside one chunk: "abc" then copy(offset 3, length 6).
  const copyToken = 0x2003; // offset field 2 (+1 = 3 back), length 3 (+3 = 6)
  const abc = new Uint8Array([
    0x01,
    ...chunk(5, true, [0x08, ...ascii("abc"), copyToken & 0xff, (copyToken >> 8) & 0xff]),
  ]);
  expectEqual(decodeText(decompressVbaContainer(abc)), "abcabcabc", "copy token chunk");
  console.log('✓ copy token resolves against the 4096-byte window ("abcabcabc")');

  // Copy token referencing data from the previous chunk.
  const crossChunk = new Uint8Array([
    0x01,
    ...chunk(4, true, [0x00, ...ascii("abcd")]),
    ...chunk(2, true, [0x01, 0x01, 0x30]), // copy(offset 4, length 4)
  ]);
  expectEqual(decodeText(decompressVbaContainer(crossChunk)), "abcdabcd", "cross chunk copy");
  console.log('✓ copy token can reference bytes from a previous chunk ("abcdabcd")');

  // Raw (uncompressed) chunk: 4098 declared bytes = 2 header + 4096 payload.
  const rawPayload = new Array(4096).fill(0x41);
  const rawChunk = new Uint8Array([0x01, ...chunk(0xfff, false, rawPayload)]);
  const rawOut = decompressVbaContainer(rawChunk);
  expectEqual(rawOut.length, 4096, "raw chunk length");
  expectEqual(rawOut[0], 0x41, "raw chunk first byte");
  console.log("✓ uncompressed (raw) chunk passes 4096 bytes through untouched");

  // Corrupt / hostile inputs must raise rather than loop or over-read.
  expectThrows(() => decompressVbaContainer(bytes(0x02, 0x00, 0x00)), "bad container signature");
  expectThrows(() => decompressVbaContainer(bytes(0x01, 0x00, 0x00)), "bad chunk signature");
  expectThrows(() => decompressVbaContainer(bytes(0x01, 0x01, 0x80, 0x01, 0x00)), "truncated chunk");
  expectThrows(() => decompressVbaContainer(hello, 4), "output size cap");
  expectEqual(decompressVbaContainer(new Uint8Array(0)).length, 0, "empty input");
  console.log("✓ corrupt inputs raise instead of looping, and the output cap is enforced");
}

// --- 2. dir record parser ----------------------------------------------

function u16(value: number): number[] {
  return [value & 0xff, (value >> 8) & 0xff];
}

function u32(value: number): number[] {
  return [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff, (value >> 24) & 0xff];
}

function utf16(text: string): number[] {
  const out: number[] = [];
  for (const ch of text) out.push(...u16(ch.charCodeAt(0)));
  return out;
}

function sizedRecord(id: number, data: number[]): number[] {
  return [...u16(id), ...u32(data.length), ...data];
}

function buildSyntheticDir(): Uint8Array {
  const streamName = "Test1";
  const data = [
    ...sizedRecord(0x0003, u16(1252)), // PROJECTCODEPAGE
    ...sizedRecord(0x0004, ascii("VBAProject")), // PROJECTNAME
    ...u16(0x000f), ...u32(2), ...u16(1), // PROJECTMODULES, count = 1
    ...u16(0x0013), ...u32(2), ...u16(0x1234), // project cookie
    // MODULE record
    ...sizedRecord(0x0019, ascii(streamName)), // MODULENAME
    ...sizedRecord(0x001a, ascii(streamName)), // MODULESTREAMNAME
    ...sizedRecord(0x0032, utf16(streamName)), // unicode stream name
    ...sizedRecord(0x001c, []), // MODULEDOCSTRING
    ...sizedRecord(0x0048, []), // unicode doc string
    ...u16(0x0031), ...u32(4), ...u32(16), // MODULEOFFSET = 16
    ...u16(0x0021), ...u32(0), // MODULETYPE = procedural (no size field)
    ...u16(0x002b), ...u32(0), // MODULE terminator
  ];
  return new Uint8Array(data);
}

function testDirParser(): void {
  console.log("--- VBA dir record parser ---");
  const dir = parseVbaDir(buildSyntheticDir());
  expectEqual(dir.codePage, 1252, "codepage");
  expectEqual(dir.projectName, "VBAProject", "project name");
  expectEqual(dir.modules.length, 1, "module count");
  const module = dir.modules[0];
  expectEqual(module.name, "Test1", "module name");
  expectEqual(module.streamName, "Test1", "module stream name");
  expectEqual(module.textOffset, 16, "module text offset");
  expectEqual(module.moduleType, "standard", "module type");
  expectEqual(module.readOnly, false, "module read-only flag");
  console.log("✓ synthetic dir stream yields code page, project name and module metadata");

  // A record stream without PROJECTMODULES must be rejected.
  expectThrows(() => parseVbaDir(new Uint8Array([0, 0, 0, 0])), "missing PROJECTMODULES");
  console.log("✓ dir stream without PROJECTMODULES is rejected");
}

function testHostileProject(): void {
  console.log("--- hostile / corrupt vbaProject.bin ---");
  const random = new Uint8Array(1024);
  for (let i = 0; i < random.length; i++) random[i] = (i * 37 + 11) & 0xff;
  const randomResult = parseVbaProject(random);
  expectEqual(randomResult.modules.length, 0, "random bytes module count");
  if (!randomResult.parseError) throw new Error("random bytes should produce a parseError");
  console.log(`✓ random bytes produce a parse error, no throw: "${randomResult.parseError}"`);

  const headerOnly = new Uint8Array(512);
  headerOnly.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  const emptySectors = parseVbaProject(headerOnly);
  if (!emptySectors.parseError) throw new Error("header-only CFB should produce a parse error");
  console.log(`✓ truncated CFB produces a parse error, no throw: "${emptySectors.parseError}"`);

  const empty = parseVbaProject(new Uint8Array(0));
  if (!empty.parseError) throw new Error("empty vbaProject should produce a parse error");
  console.log("✓ empty vbaProject.bin produces a parse error");
}

// --- 3. Real workbook ---------------------------------------------------

interface FixtureInfo {
  bytes: Uint8Array;
  vbaBytes: Uint8Array;
  vbaModules: Array<{ name: string; type: string; lines: number }>;
}

async function testRealWorkbook(fixturePath: string): Promise<FixtureInfo> {
  console.log("--- real macro-enabled workbook ---");
  const buffer = fs.readFileSync(fixturePath);
  const zip = await JSZip.loadAsync(buffer);
  const vbaFile = zip.file("xl/vbaProject.bin");
  if (!vbaFile) throw new Error("fixture has no xl/vbaProject.bin");
  const vbaBytes = await vbaFile.async("uint8array");

  const project = parseVbaProject(vbaBytes);
  if (project.parseError) throw new Error(`VBA parse error: ${project.parseError}`);
  if (project.modules.length === 0) throw new Error("no VBA modules were found");

  const modules = project.modules.map((module) => ({
    name: module.name,
    type: module.type,
    lines: module.lineCount,
    code: module.code,
  }));
  console.log(`✓ parsed ${modules.length} VBA modules from ${path.basename(fixturePath)}`);
  for (const module of modules) {
    console.log(`   ${module.name.padEnd(14)} ${module.type.padEnd(9)} ${module.lines} lines`);
  }

  const standard = modules.find((module) => module.name === "Module1");
  if (!standard) throw new Error("expected a standard module named Module1");
  expectEqual(standard.type, "standard", "Module1 type");
  if (!/Sub\s+Goalseek\s*\(/i.test(standard.code)) {
    throw new Error(`Module1 source should contain "Sub Goalseek()": ${standard.code.slice(0, 120)}`);
  }
  if (standard.lines < 5) throw new Error(`Module1 should have real code, got ${standard.lines} lines`);

  const thisWorkbook = modules.find((module) => module.name === "ThisWorkbook");
  if (!thisWorkbook) throw new Error("expected a ThisWorkbook module");
  expectEqual(thisWorkbook.type, "document", "ThisWorkbook type");
  expectContains(thisWorkbook.code, "Attribute VB_Name", "ThisWorkbook source");

  const sheetModules = modules.filter((module) => module.type === "document" && /^Sheet\d+$/.test(module.name));
  if (sheetModules.length === 0) throw new Error("expected worksheet class modules (SheetN)");
  const withCode = modules.filter((module) => module.code.includes("Private Sub") || module.code.includes("Public Sub"));
  if (withCode.length === 0) throw new Error("expected at least one module with a procedure");
  console.log(
    `✓ found ${sheetModules.length} worksheet class modules and ${withCode.length} module(s) declaring procedures`
  );

  const truncated = parseVbaProject(vbaBytes.subarray(0, 600));
  if (!truncated.parseError) throw new Error("truncated vbaProject should produce a parse error");
  console.log(`✓ truncated real vbaProject reports an error instead of crashing: "${truncated.parseError}"`);

  return {
    bytes: new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.length),
    vbaBytes,
    vbaModules: modules.map((module) => ({ name: module.name, type: module.type, lines: module.lines })),
  };
}

async function testSavePreservesVba(fixture: FixtureInfo): Promise<void> {
  console.log("--- save round-trip keeps the VBA project ---");
  const doc = await XlsxDocument.load(fixture.bytes.buffer.slice(
    fixture.bytes.byteOffset,
    fixture.bytes.byteOffset + fixture.bytes.byteLength
  ) as ArrayBuffer);
  const data = doc.getWorkbookData();
  const sheetCountBefore = data.sheets.length;

  // Edit a cell, exactly like the grid does.
  const firstSheet = data.sheets[0];
  firstSheet.cells[cellKey(0, 0)] = { value: "Office Suite macro test" };

  const saved = await doc.save(data);
  const zip = await JSZip.loadAsync(saved);

  const vba = zip.file("xl/vbaProject.bin");
  if (!vba) throw new Error("xl/vbaProject.bin was dropped by save()");
  const savedVba = await vba.async("uint8array");
  if (savedVba.length !== fixture.vbaBytes.length) {
    throw new Error(`vbaProject.bin size changed: ${fixture.vbaBytes.length} -> ${savedVba.length}`);
  }
  for (let i = 0; i < savedVba.length; i++) {
    if (savedVba[i] !== fixture.vbaBytes[i]) throw new Error(`vbaProject.bin byte ${i} changed`);
  }
  console.log(`✓ xl/vbaProject.bin is byte-identical (${savedVba.length} bytes)`);

  const relsXml = await zip.file("xl/_rels/workbook.xml.rels")!.async("text");
  const workbookXml = await zip.file("xl/workbook.xml")!.async("text");
  const contentTypesXml = await zip.file("[Content_Types].xml")!.async("text");
  assertXmlWellFormed(workbookXml, "xl/workbook.xml");
  assertXmlWellFormed(relsXml, "xl/_rels/workbook.xml.rels");
  assertXmlWellFormed(contentTypesXml, "[Content_Types].xml");
  console.log("✓ workbook.xml, workbook.xml.rels and [Content_Types].xml are well-formed");

  expectContains(relsXml, "vbaProject", "workbook relationships vbaProject entry");
  expectContains(relsXml, "relationships/vbaProject", "vbaProject relationship type");
  expectContains(contentTypesXml, "vnd.ms-office.vbaProject", "vbaProject content type");
  expectContains(contentTypesXml, "macroEnabled.main+xml", "macro-enabled workbook content type");
  console.log("✓ vbaProject relationship and macro-enabled content types survive");

  for (const element of ["fileVersion", "workbookPr", "bookViews", "definedNames", "calcPr", "pivotCaches", "extLst"]) {
    expectContains(workbookXml, `<${element}`, `workbook.xml <${element}>`);
  }
  console.log("✓ workbook.xml keeps fileVersion, workbookPr, bookViews, definedNames, calcPr, pivotCaches, extLst");

  // Every <sheet> r:id must resolve to an existing relationship and part.
  const sheetTags = workbookXml.match(/<sheet\b[^>]*>/g) || [];
  if (sheetTags.length !== sheetCountBefore) {
    throw new Error(`workbook.xml has ${sheetTags.length} sheets, expected ${sheetCountBefore}`);
  }
  const relTargets = new Map<string, string>();
  const relPattern = /<Relationship\b[^>]*>/g;
  let relMatch: RegExpExecArray | null;
  while ((relMatch = relPattern.exec(relsXml))) {
    const tag = relMatch[0];
    const id = /Id="([^"]+)"/.exec(tag)?.[1];
    const target = /Target="([^"]+)"/.exec(tag)?.[1];
    if (id && target) relTargets.set(id, target);
  }
  for (const tag of sheetTags) {
    const rid = /r:id="([^"]+)"/.exec(tag)?.[1];
    if (!rid) throw new Error(`sheet tag without r:id: ${tag}`);
    const target = relTargets.get(rid);
    if (!target) throw new Error(`sheet r:id ${rid} has no relationship`);
    const zipPath = target.startsWith("/") ? target.slice(1) : `xl/${target}`;
    if (!zip.file(zipPath)) throw new Error(`sheet relationship ${rid} points at missing part ${zipPath}`);
  }
  for (const [, target] of relTargets) {
    if (target.includes("vbaProject.bin") && !zip.file("xl/vbaProject.bin")) {
      throw new Error("vbaProject relationship target is missing");
    }
  }
  console.log(`✓ all ${sheetTags.length} <sheet> relationships resolve to existing parts`);

  // Reload: the edit must be readable and macros must still be there.
  const reloaded = await XlsxDocument.load(saved);
  const reloadedData = reloaded.getWorkbookData();
  expectEqual(reloadedData.sheets[0].cells[cellKey(0, 0)]?.value, "Office Suite macro test", "edited cell after reload");
  const reloadedProject = reloaded.getVbaProject();
  if (!reloadedProject || reloadedProject.modules.length !== fixture.vbaModules.length) {
    throw new Error("reloaded document lost its VBA project");
  }
  console.log(`✓ reloaded document still exposes ${reloadedProject.modules.length} VBA modules`);
}

async function testAddingSheetKeepsPackageValid(fixture: FixtureInfo): Promise<void> {
  console.log("--- adding a sheet to an .xlsm keeps the package valid ---");
  const doc = await XlsxDocument.load(fixture.bytes.buffer.slice(
    fixture.bytes.byteOffset,
    fixture.bytes.byteOffset + fixture.bytes.byteLength
  ) as ArrayBuffer);
  const data = doc.getWorkbookData();
  data.sheets.push({
    id: "sheet_new",
    name: "Added By Office Suite",
    cells: { [cellKey(0, 0)]: { value: "new sheet" } },
    rowCount: 20,
    colCount: 10,
    colWidths: {},
    rowHeights: {},
  });

  const saved = await doc.save(data);
  const zip = await JSZip.loadAsync(saved);
  const workbookXml = await zip.file("xl/workbook.xml")!.async("text");
  const relsXml = await zip.file("xl/_rels/workbook.xml.rels")!.async("text");
  const contentTypesXml = await zip.file("[Content_Types].xml")!.async("text");
  assertXmlWellFormed(workbookXml, "xl/workbook.xml (sheet added)");
  assertXmlWellFormed(relsXml, "xl/_rels/workbook.xml.rels (sheet added)");
  assertXmlWellFormed(contentTypesXml, "[Content_Types].xml (sheet added)");

  expectContains(workbookXml, 'name="Added By Office Suite"', "new sheet entry");
  const newSheetTag = (workbookXml.match(/<sheet\b[^>]*Added By Office Suite[^>]*>/) || [])[0];
  if (!newSheetTag) throw new Error("new <sheet> tag not found");
  const newRid = /r:id="([^"]+)"/.exec(newSheetTag)?.[1];
  if (!newRid) throw new Error("new <sheet> tag has no r:id");

  // Find the relationship for the new sheet and check the part + content type.
  const relTag = (relsXml.match(new RegExp(`<Relationship\\b[^>]*Id="${newRid}"[^>]*>`)) || [])[0];
  if (!relTag) throw new Error(`no relationship added for ${newRid}`);
  const target = /Target="([^"]+)"/.exec(relTag)?.[1];
  if (!target) throw new Error("new relationship has no target");
  const partPath = `xl/${target}`;
  if (!zip.file(partPath)) throw new Error(`new worksheet part ${partPath} was not written`);
  expectContains(contentTypesXml, `/xl/${target}`, "content type override for the new sheet");
  if (!zip.file("xl/vbaProject.bin")) throw new Error("vbaProject.bin lost when adding a sheet");
  console.log(`✓ new sheet written to ${partPath}, r:id ${newRid}, content-type override added, macros kept`);

  // Re-parse to prove the workbook is still loadable end to end.
  const reloaded = await XlsxDocument.load(saved);
  const names = reloaded.getWorkbookData().sheets.map((sheet) => sheet.name);
  if (!names.includes("Added By Office Suite")) {
    throw new Error(`reloaded workbook is missing the added sheet: ${names.join(", ")}`);
  }
  if (names.length !== data.sheets.length) {
    throw new Error(`reloaded workbook has ${names.length} sheets, expected ${data.sheets.length}`);
  }
  console.log(`✓ reloaded workbook has ${names.length} sheets including the added one`);
}

// --- entry point --------------------------------------------------------

export async function runXlsmTestSuite(): Promise<void> {
  console.log("=== RUNNING XLSM MACRO-ENABLED WORKBOOK TEST SUITE ===");

  testDecompressorVectors();
  testDirParser();
  testHostileProject();

  const fixturePath = findFixture();
  if (!fixturePath) {
    console.log("⚠ No .xlsm fixture found - skipping real workbook checks.");
    console.log("  Set OFFICE_SUITE_XLSM to a macro-enabled workbook to enable them.");
    console.log("=== XLSM SUITE FINISHED (fixture checks skipped) ===");
    return;
  }

  console.log(`Using fixture: ${fixturePath}`);
  const fixture = await testRealWorkbook(fixturePath);
  await testSavePreservesVba(fixture);
  await testAddingSheetKeepsPackageValid(fixture);

  console.log("==================================================");
  console.log("🎉 ALL XLSM / VBA TESTS PASSED 100%! 🎉");
  console.log("==================================================");
}

// Allow direct CLI execution
if (require.main === module) {
  runXlsmTestSuite().catch((err) => {
    console.error("XLSM Test Failed:", err);
    process.exit(1);
  });
}

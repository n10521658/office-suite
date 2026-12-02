import assert from "node:assert/strict";
import { docxSchema, parseDocxLink, formatDocxLink } from "../src/domain/docx";
import { PptxSlide, parseSlideLink } from "../src/domain/pptx";
import { clipRanges, formatSheetLink, parseCellRanges, parseSheetLink, parseVbaLink, formatVbaLink, VbaModule } from "../src/domain/spreadsheet";
import { normalizeSettings } from "../src/settings/office-settings";
import { subpathFromState } from "../src/domain/links/link-text";

const range = (startRow: number, startCol: number, endRow: number, endCol: number) => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

function testSheets(): void {
  const names = ["Sheet1", "Q1", "My Data", "A#B", "x|y 100%"];
  assert.deepEqual(parseSheetLink("my data#A1:B2,C3:D4", names), {
    sheetIndex: 2,
    ranges: [range(0, 0, 1, 1), range(2, 2, 3, 3)],
  });
  assert.deepEqual(parseSheetLink("Sheet1", names), { sheetIndex: 0, ranges: [] });
  assert.deepEqual(parseSheetLink("Q1", names), { sheetIndex: 1, ranges: [] });
  assert.deepEqual(parseSheetLink("Q2", names), { sheetIndex: null, ranges: [range(1, 16, 1, 16)] });
  assert.deepEqual(parseSheetLink("A#B#$B$2 : A1", names), { sheetIndex: 3, ranges: [range(0, 0, 1, 1)] });
  for (const bad of ["Nope#A1", "Sheet1#A1,oops", "Sheet1#A0", "Sheet9", "Sheet1#"]) {
    assert.equal(parseSheetLink(bad, names), null, bad);
  }
  assert.deepEqual(clipRanges(parseCellRanges("B:C,2:3,Z99")!, 40, 10), [range(0, 1, 39, 2), range(1, 0, 2, 9)]);

  const ranges = [range(1, 1, 0, 0), range(4, 2, 4, 2)];
  assert.equal(formatSheetLink("My Data", ranges), "#My Data#A1:B2,C5");
  assert.equal(formatSheetLink(null, ranges), "#A1:B2,C5");
  names.forEach((name, i) => {
    assert.equal(parseSheetLink(formatSheetLink(name, ranges).slice(1), names)?.sheetIndex, i, name);
  });
}

function testVba(): void {
  const module = (name: string, type: string) => ({ name, type, code: "", lineCount: 0 }) as unknown as VbaModule;
  const modules = [module("b101_Close", "standard"), module("Sheet1", "document"), module("Form", "form")];
  assert.deepEqual(parseVbaLink("B101_close.bas#1:2,5,9:7", modules), {
    moduleIndex: 0,
    lines: [{ start: 1, end: 2 }, { start: 5, end: 5 }, { start: 7, end: 9 }],
  });
  assert.deepEqual(parseVbaLink("Sheet1.bas", modules), { moduleIndex: 1, lines: [] });
  for (const bad of ["Sheet1#3:5", "Sheet1.cls#0", "Sheet1.cls#A1", "Sheet1.cls#", "None.bas#1"]) {
    assert.equal(parseVbaLink(bad, modules), null, bad);
  }
  // A worksheet and its module share a name; only the extension selects the module.
  assert.equal(parseSheetLink("Sheet1#3:5", ["Sheet1"])?.sheetIndex, 0);
  assert.equal(parseSheetLink("Sheet1.cls#3:5", ["Sheet1"]), null);
  modules.forEach((m, i) => {
    const link = formatVbaLink(m, [{ start: 3, end: 5 }, { start: 8, end: 8 }]);
    assert.ok(link.endsWith("#3:5,8"));
    assert.equal(parseVbaLink(link.slice(1), modules)?.moduleIndex, i);
  });
  assert.equal(formatVbaLink(modules[1], []), "#Sheet1.cls");
}

function testDocx(): void {
  const { heading, paragraph, hard_break, doc: docType } = docxSchema.nodes;
  const t = (text: string, bold = false) =>
    docxSchema.text(text, bold ? [docxSchema.marks.bold.create()] : []);
  const h = (level: number, text: string) => heading.create({ level }, t(text));
  const p = (...content: ReturnType<typeof t>[]) => paragraph.create(null, content);
  const doc = docType.create(null, [
    h(1, "Intro"),
    h(2, "Scope"),
    p(t("Alpha  "), t("beta", true), hard_break.create(), t("gamma [1]")),
    p(),
    h(1, "Method: A|B"),
    h(2, "Scope"),
    p(t("Fake heading", true)),
    p(t("beta")),
  ]);
  const selected = (link: string) => {
    const target = parseDocxLink(link, doc);
    return target && doc.textBetween(target.from, target.to, " ", "/");
  };
  const block = (link: string) => parseDocxLink(link, doc)?.blockPos;

  assert.equal(selected("intro"), "Intro");
  assert.equal(selected("Method A B"), "Method: A|B");
  assert.notEqual(block("Method: A B#Scope"), undefined);
  assert.notEqual(block("Method: A B#Scope"), block("Scope"));
  assert.equal(block("Intro#Scope"), block("Scope"));
  assert.equal(block("Intro#Missing"), undefined);
  assert.equal(selected("Fake heading"), "Fake heading");
  assert.equal(selected("p=4"), "Method: A|B");
  assert.equal(selected("p=99"), null);
  assert.equal(selected("text=alpha BETA gamma"), "Alpha  beta/gamma");
  assert.equal(selected("text="), null);

  // Every copied link leads back to the block it was copied from.
  doc.descendants((node, pos) => {
    if (!node.isTextblock || !node.content.size) return true;
    const end = pos + 1 + node.content.size;
    for (const [from, to] of [[pos + 1, pos + 1], [pos + 1, end]]) {
      const link = formatDocxLink(doc, from, to);
      assert.ok(link);
      assert.equal(block(link.slice(1)), pos, link);
    }
    return false;
  });
}

function testSlides(): void {
  const slide = (index: number, title: string): PptxSlide =>
    ({ index, title, elements: [{ id: `el${index}`, name: "Title 1" }] }) as unknown as PptxSlide;
  const slides = [slide(0, "Welcome"), slide(1, "C# tips"), slide(2, "2024")];
  assert.deepEqual(parseSlideLink("slide=3", slides), { slideIndex: 2, elementId: null });
  assert.equal(parseSlideLink("2", slides)?.slideIndex, 1);
  assert.equal(parseSlideLink("2024", slides)?.slideIndex, 2);
  assert.deepEqual(parseSlideLink("C# tips", slides), { slideIndex: 1, elementId: null });
  assert.deepEqual(parseSlideLink("slide=1#title 1", slides), { slideIndex: 0, elementId: "el0" });
  assert.deepEqual(parseSlideLink("Welcome#Nope", slides), { slideIndex: 0, elementId: undefined });
  for (const bad of ["slide=0", "slide=4", "Missing"]) assert.equal(parseSlideLink(bad, slides), null, bad);
}

export function runDeepLinkTestSuite(): void {
  assert.equal(subpathFromState({ subpath: "#Sheet1#A1" }), "Sheet1#A1");
  assert.equal(subpathFromState({ focus: true }), null);
  assert.equal(normalizeSettings({ readOnly: true }).readOnly, true);
  assert.equal(normalizeSettings({}).readOnly, false);
  testSheets();
  testVba();
  testDocx();
  testSlides();
  console.log("✓ Deep links resolve in spreadsheets, Word documents and presentations");
}

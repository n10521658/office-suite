/**
 * Package-level (OPC) plumbing for the spreadsheet writer.
 *
 * A workbook must survive a save/load round-trip even when it carries parts the
 * editor does not model: a VBA project, a calc chain, pivot caches, external
 * links, custom XML, chart sheets, macrosheets... The functions here rebuild
 * only the parts the spreadsheet writer owns (the `<sheets>` list, the worksheet
 * cells and the relationships for worksheets / shared strings / styles) and
 * leave every other part, relationship and content-type override untouched.
 */

import { SheetData, WorkbookData } from "../models/workbook";

export const RELATIONSHIP_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const PACKAGE_RELATIONSHIPS_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const CONTENT_TYPES_NS =
  "http://schemas.openxmlformats.org/package/2006/content-types";
const XMLNS_NS = "http://www.w3.org/2000/xmlns/";

const REL_TYPE_WORKSHEET = `${RELATIONSHIP_NS}/worksheet`;
const REL_TYPE_CHARTSHEET = `${RELATIONSHIP_NS}/chartsheet`;
const REL_TYPE_SHARED_STRINGS = `${RELATIONSHIP_NS}/sharedStrings`;
const REL_TYPE_STYLES = `${RELATIONSHIP_NS}/styles`;

const CONTENT_TYPE_WORKSHEET =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/** Parts of the loaded package that the writer must preserve. */
export interface XlsxPackageContext {
  workbookXml?: string;
  relationshipsXml?: string;
  knownParts?: Set<string>;
}

export interface SheetPackagePlan {
  /** Part that backs the sheet, e.g. `xl/worksheets/sheet3.xml`. */
  partPath: string;
  /** Relationship id used by `<sheet r:id="...">`. */
  relationshipId: string;
  /** Chart sheets are preserved verbatim and never rewritten as worksheets. */
  chartsheet: boolean;
  /** True when the part is created by this save (needs a content type). */
  isNew: boolean;
  /** Original `<sheet>` element, reused to keep sheetId / state attributes. */
  originalElement?: Element;
}

export interface PackagePlan {
  sheets: SheetPackagePlan[];
  /** Sheet elements found in the original workbook but not in the model. */
  unclaimedSheets: Element[];
}

export interface NewPackagePart {
  path: string;
  contentType: string;
}

function createParser(): DOMParser {
  return typeof DOMParser !== "undefined"
    ? new DOMParser()
    : new (globalThis as any).DOMParser();
}

function createSerializer(): XMLSerializer {
  return typeof XMLSerializer !== "undefined"
    ? new XMLSerializer()
    : new (globalThis as any).XMLSerializer();
}

export function parsePackageXml(xml: string): Document {
  return createParser().parseFromString(xml, "application/xml");
}

export function serializePackageXml(doc: Document): string {
  let xml = createSerializer().serializeToString(doc);
  if (!xml.startsWith("<?xml")) {
    xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml;
  }
  return xml;
}

function childElements(parent: Element, tagName: string): Element[] {
  const result: Element[] = [];
  const children = parent.childNodes;
  for (let i = 0; i < children.length; i++) {
    const node = children[i] as Element;
    if (node.nodeType === 1 && node.tagName === tagName) result.push(node);
  }
  return result;
}

function relationsIdOf(element: Element): string {
  return (
    element.getAttribute("r:id") ||
    (element.getAttributeNS ? element.getAttributeNS(RELATIONSHIP_NS, "id") : "") ||
    element.getAttribute("id") ||
    ""
  );
}

/** Normalise a relationship target to a package part path. */
export function normalizePartPath(target: string): string {
  if (!target) return "";
  if (target.startsWith("/")) return target.slice(1);
  if (target.startsWith("xl/")) return target;
  if (target.startsWith("../")) return target.slice(3);
  return `xl/${target}`;
}

function maxRelationshipId(ids: Iterable<string>): number {
  let max = 0;
  for (const id of ids) {
    const match = /^rId(\d+)$/.exec(id);
    if (match) max = Math.max(max, parseInt(match[1], 10));
  }
  return max;
}

interface OriginalSheetInfo {
  element: Element;
  partPath: string;
  relationshipId: string;
}

function readOriginalSheets(
  workbookXml: string | undefined,
  relationshipsXml: string | undefined
): OriginalSheetInfo[] {
  if (!workbookXml) return [];
  const doc = parsePackageXml(workbookXml);
  const root = doc.documentElement;
  if (!root) return [];
  const targets = new Map<string, string>();
  if (relationshipsXml) {
    const relDoc = parsePackageXml(relationshipsXml);
    const nodes = relDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < nodes.length; i++) {
      const id = nodes[i].getAttribute("Id");
      const target = nodes[i].getAttribute("Target");
      if (id && target) targets.set(id, normalizePartPath(target));
    }
  }
  const result: OriginalSheetInfo[] = [];
  for (const sheets of childElements(root, "sheets")) {
    for (const element of childElements(sheets, "sheet")) {
      const relationshipId = relationsIdOf(element);
      result.push({
        element,
        relationshipId,
        partPath: targets.get(relationshipId) || "",
      });
    }
  }
  return result;
}

/**
 * Decide which package part and relationship id each model sheet uses. Parts
 * and ids from the original package are reused so unrelated relationships (the
 * VBA project, calc chain, ...) keep their stable ids.
 */
export function planPackage(data: WorkbookData, context: XlsxPackageContext): PackagePlan {
  const knownParts = context.knownParts ?? new Set<string>();
  const originals = readOriginalSheets(context.workbookXml, context.relationshipsXml);
  const knownIds = new Set<string>();
  if (context.relationshipsXml) {
    const relDoc = parsePackageXml(context.relationshipsXml);
    const nodes = relDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < nodes.length; i++) {
      const id = nodes[i].getAttribute("Id");
      if (id) knownIds.add(id);
    }
  }
  for (const sheet of originals) if (sheet.relationshipId) knownIds.add(sheet.relationshipId);

  let nextRelationship = maxRelationshipId(knownIds) + 1;
  const allocateRelationshipId = (): string => {
    let id = `rId${nextRelationship++}`;
    while (knownIds.has(id)) id = `rId${nextRelationship++}`;
    knownIds.add(id);
    return id;
  };

  const usedParts = new Set<string>(knownParts);
  let nextSheetPart = 1;
  const allocatePartPath = (): string => {
    let path = `xl/worksheets/sheet${nextSheetPart}.xml`;
    while (usedParts.has(path)) path = `xl/worksheets/sheet${++nextSheetPart}.xml`;
    usedParts.add(path);
    return path;
  };

  const byPartPath = new Map<string, OriginalSheetInfo>();
  for (const sheet of originals) if (sheet.partPath) byPartPath.set(sheet.partPath, sheet);

  const claimed = new Set<Element>();
  const sheets: SheetPackagePlan[] = data.sheets.map((sheet: SheetData) => {
    const original = sheet.partPath ? byPartPath.get(sheet.partPath) : undefined;
    let partPath = sheet.partPath || "";
    let relationshipId = "";
    if (original && !claimed.has(original.element)) {
      claimed.add(original.element);
      relationshipId = original.relationshipId;
    }
    if (!partPath) partPath = allocatePartPath();
    if (!relationshipId) relationshipId = allocateRelationshipId();
    return {
      partPath,
      relationshipId,
      chartsheet: sheet.chartsheet === true,
      isNew: !knownParts.has(partPath),
      originalElement: original && claimed.has(original.element) ? original.element : undefined,
    };
  });

  const unclaimedSheets = originals
    .filter((original) => !claimed.has(original.element))
    .map((original) => original.element);

  return { sheets, unclaimedSheets };
}

/**
 * Rebuild `<sheets>` inside the original workbook document. Only that list is
 * touched: fileVersion, workbookPr, bookViews, definedNames, calcPr,
 * pivotCaches, extLst and every other child stay exactly as they were.
 */
export function buildWorkbookXml(
  data: WorkbookData,
  plan: PackagePlan,
  originalXml?: string
): string {
  if (!originalXml) {
    let sheetsXml = "<sheets>";
    for (let i = 0; i < data.sheets.length; i++) {
      const planEntry = plan.sheets[i];
      sheetsXml += `<sheet name="${escapeXmlAttribute(data.sheets[i].name)}" sheetId="${
        i + 1
      }" r:id="${planEntry.relationshipId}"/>`;
    }
    sheetsXml += "</sheets>";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${RELATIONSHIP_NS}">
  ${sheetsXml}
</workbook>`;
  }

  const doc = parsePackageXml(originalXml);
  const root = doc.documentElement;
  if (!root) throw new Error("Invalid xl/workbook.xml: no root element.");
  if (!root.getAttribute("xmlns:r")) {
    root.setAttributeNS(XMLNS_NS, "xmlns:r", RELATIONSHIP_NS);
  }

  let sheetsElement = childElements(root, "sheets")[0];
  if (!sheetsElement) {
    sheetsElement = doc.createElementNS(root.namespaceURI || null, "sheets");
    insertSheetsElement(root, sheetsElement);
  } else {
    while (sheetsElement.firstChild) sheetsElement.removeChild(sheetsElement.firstChild);
  }

  let nextSheetId =
    plan.sheets.reduce((max, entry) => {
      if (!entry.originalElement) return max;
      const value = parseInt(entry.originalElement.getAttribute("sheetId") || "0", 10);
      return Number.isFinite(value) ? Math.max(max, value) : max;
    }, 0) + 1;

  data.sheets.forEach((sheet, index) => {
    const planEntry = plan.sheets[index];
    let element = planEntry.originalElement;
    if (element) {
      element.setAttribute("name", sheet.name);
      element.setAttribute("r:id", planEntry.relationshipId);
    } else {
      element = doc.createElementNS(root.namespaceURI || null, "sheet");
      element.setAttribute("name", sheet.name);
      element.setAttribute("sheetId", String(nextSheetId++));
      element.setAttributeNS(RELATIONSHIP_NS, "r:id", planEntry.relationshipId);
    }
    element.parentNode?.removeChild(element);
    sheetsElement.appendChild(element);
  });

  // Keep original sheet entries that the model does not know about (e.g. a
  // sheet whose part is missing) so saving cannot silently drop them.
  for (const element of plan.unclaimedSheets) {
    element.parentNode?.removeChild(element);
    sheetsElement.appendChild(element);
  }

  return serializePackageXml(doc);
}

function insertSheetsElement(root: Element, sheetsElement: Element): void {
  const successors = [
    "functionGroups",
    "externalReferences",
    "definedNames",
    "calcPr",
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects",
    "extLst",
  ];
  const children = root.childNodes;
  for (let i = 0; i < children.length; i++) {
    const node = children[i] as Element;
    if (node.nodeType === 1 && successors.includes(node.tagName)) {
      root.insertBefore(sheetsElement, node);
      return;
    }
  }
  root.appendChild(sheetsElement);
}

class RelationshipEditor {
  private doc: Document;
  private root: Element;
  private usedIds = new Set<string>();
  private nextId: number;

  constructor(originalXml: string | undefined, reservedIds: string[]) {
    if (originalXml) {
      this.doc = parsePackageXml(originalXml);
      this.root = this.doc.documentElement;
      if (!this.root) throw new Error("Invalid xl/_rels/workbook.xml.rels: no root element.");
      const nodes = this.root.getElementsByTagName("Relationship");
      for (let i = 0; i < nodes.length; i++) {
        const id = nodes[i].getAttribute("Id");
        if (id) this.usedIds.add(id);
      }
    } else {
      this.doc = createParser().parseFromString("<Relationships/>", "application/xml");
      this.root = this.doc.documentElement;
      this.root.setAttributeNS(XMLNS_NS, "xmlns", PACKAGE_RELATIONSHIPS_NS);
    }
    for (const id of reservedIds) this.usedIds.add(id);
    this.nextId = maxRelationshipId(this.usedIds) + 1;
  }

  find(id: string): Element | undefined {
    const nodes = this.root.getElementsByTagName("Relationship");
    for (let i = 0; i < nodes.length; i++) {
      if (nodes[i].getAttribute("Id") === id) return nodes[i];
    }
    return undefined;
  }

  findByType(type: string): Element | undefined {
    const nodes = this.root.getElementsByTagName("Relationship");
    for (let i = 0; i < nodes.length; i++) {
      if (nodes[i].getAttribute("Type") === type) return nodes[i];
    }
    return undefined;
  }

  allocateId(): string {
    let id = `rId${this.nextId++}`;
    while (this.usedIds.has(id)) id = `rId${this.nextId++}`;
    this.usedIds.add(id);
    return id;
  }

  ensure(id: string, type: string, target: string): void {
    const existing = this.find(id);
    if (existing) {
      if (existing.getAttribute("Target") !== target) existing.setAttribute("Target", target);
      return;
    }
    const element = this.doc.createElementNS(PACKAGE_RELATIONSHIPS_NS, "Relationship");
    element.setAttribute("Id", id);
    element.setAttribute("Type", type);
    element.setAttribute("Target", target);
    this.root.appendChild(element);
  }

  ensureType(type: string, target: string): void {
    const existing = this.findByType(type);
    if (existing) return;
    this.ensure(this.allocateId(), type, target);
  }

  toXml(): string {
    return serializePackageXml(this.doc);
  }
}

/**
 * Rebuild `xl/_rels/workbook.xml.rels`, adding only what the writer owns:
 * worksheet relationships for the model sheets and, when missing, the shared
 * strings / styles relationships. Every other relationship is preserved with
 * its original id (the VBA project relationship in particular).
 */
export function buildWorkbookRelationships(plan: PackagePlan, originalXml?: string): string {
  const reserved = plan.sheets.map((entry) => entry.relationshipId);
  const editor = new RelationshipEditor(originalXml, reserved);

  for (const entry of plan.sheets) {
    const type = entry.chartsheet ? REL_TYPE_CHARTSHEET : REL_TYPE_WORKSHEET;
    const existing = editor.find(entry.relationshipId);
    if (existing) {
      // Reused relationship: keep its id and type, only fix the target.
      const target = existing.getAttribute("Target") || "";
      if (normalizePartPath(target) !== entry.partPath) {
        existing.setAttribute("Target", relativeTarget(entry.partPath));
      }
      continue;
    }
    editor.ensure(entry.relationshipId, type, relativeTarget(entry.partPath));
  }

  editor.ensureType(REL_TYPE_SHARED_STRINGS, "sharedStrings.xml");
  editor.ensureType(REL_TYPE_STYLES, "styles.xml");
  return editor.toXml();
}

function relativeTarget(partPath: string): string {
  return partPath.startsWith("xl/") ? partPath.slice(3) : partPath;
}

/** Add content-type overrides for parts this save created. */
export function mergeContentTypeOverrides(
  originalXml: string | undefined,
  parts: NewPackagePart[]
): string | undefined {
  if (!parts.length) return originalXml;
  if (!originalXml) {
    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${CONTENT_TYPES_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>`;
    for (const part of parts) {
      xml += `\n  <Override PartName="/${part.path}" ContentType="${part.contentType}"/>`;
    }
    return `${xml}\n</Types>`;
  }

  const doc = parsePackageXml(originalXml);
  const root = doc.documentElement;
  if (!root) throw new Error("Invalid [Content_Types].xml: no root element.");
  const existing = new Set<string>();
  const nodes = root.getElementsByTagName("Override");
  for (let i = 0; i < nodes.length; i++) {
    const partName = nodes[i].getAttribute("PartName");
    if (partName) existing.add(partName.replace(/^\//, "").toLowerCase());
  }
  let added = false;
  for (const part of parts) {
    if (existing.has(part.path.toLowerCase())) continue;
    const element = doc.createElementNS(CONTENT_TYPES_NS, "Override");
    element.setAttribute("PartName", `/${part.path}`);
    element.setAttribute("ContentType", part.contentType);
    root.appendChild(element);
    added = true;
  }
  return added ? serializePackageXml(doc) : originalXml;
}

export function worksheetContentType(): string {
  return CONTENT_TYPE_WORKSHEET;
}

function escapeXmlAttribute(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

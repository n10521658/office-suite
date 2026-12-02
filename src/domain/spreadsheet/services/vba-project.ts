/**
 * Reads the VBA project stored in a macro-enabled Office file
 * (`xl/vbaProject.bin`, an OLE2/CFB container holding a `VBA` storage).
 *
 * The project is parsed natively: no external tools, no macro execution, no
 * evaluation of any kind. Module source is only decoded into a string.
 *
 * Layout handled here (MS-OVBA 2.3.4):
 *   <root>/VBA/dir             compressed project + module directory
 *   <root>/VBA/<ModuleStream>  per-module performance cache + source
 */

import { CfbReader } from "./cfb-reader";
import {
  decompressVbaContainer,
  decodeMbcs,
  parseVbaDir,
  VbaModuleRecord,
} from "./ms-ovba";

export type VbaModuleType = "standard" | "class" | "document" | "form" | "unknown";

export interface VbaModule {
  /** Module name as shown in the VBA editor. */
  name: string;
  /** Name of the CFB stream that holds the source. */
  streamName: string;
  type: VbaModuleType;
  /** Module source with trailing padding removed. Empty when unreadable. */
  code: string;
  lineCount: number;
  docString?: string;
}

export interface VbaProject {
  modules: VbaModule[];
  /** Set when the project could not be read; `modules` is then empty. */
  parseError?: string;
}

const DOCUMENT_MODULE_NAME = /^(thisworkbook|thisdocument|sheet\d+|chart\d+|dialog\d*|worksheets?|workbook)$/i;
const FORM_MODULE_NAME = /^userform/i;

/**
 * Parse a `vbaProject.bin` payload. Never throws: an unreadable or hostile
 * container comes back as `{ modules: [], parseError }`.
 */
export function parseVbaProject(bytes: Uint8Array): VbaProject {
  if (!bytes || bytes.length === 0) {
    return { modules: [], parseError: "The VBA project part is empty." };
  }

  let reader: CfbReader;
  try {
    reader = CfbReader.open(bytes);
  } catch (err) {
    return { modules: [], parseError: describeError(err) };
  }

  try {
    const dirPath = findDirStream(reader);
    if (!dirPath) {
      return { modules: [], parseError: "The VBA project has no VBA/dir stream." };
    }
    const dirData = decompressVbaContainer(reader.readStream(dirPath));
    const dir = parseVbaDir(dirData);
    const modules = dir.modules.map((record) => buildModule(reader, record, dir.codePage));
    return { modules };
  } catch (err) {
    return { modules: [], parseError: describeError(err) };
  }
}

function findDirStream(reader: CfbReader): string | undefined {
  for (const stream of reader.listStreams()) {
    const path = stream.path.toLowerCase();
    if (path === "vba/dir" || path.endsWith("/vba/dir")) return stream.path;
  }
  return undefined;
}

function buildModule(reader: CfbReader, record: VbaModuleRecord, codePage: number): VbaModule {
  const code = readModuleSource(reader, record, codePage);
  const module: VbaModule = {
    name: record.name || record.streamName || "(unnamed)",
    streamName: record.streamName || record.name,
    type: classifyModule(record),
    code,
    lineCount: countLines(code),
  };
  if (record.docString) module.docString = record.docString;
  return module;
}

function classifyModule(record: VbaModuleRecord): VbaModuleType {
  if (!record.name) return "unknown";
  if (record.moduleType === "standard") return "standard";
  const name = record.streamName || record.name;
  if (FORM_MODULE_NAME.test(name)) return "form";
  if (DOCUMENT_MODULE_NAME.test(name)) return "document";
  return "class";
}

function readModuleSource(reader: CfbReader, record: VbaModuleRecord, codePage: number): string {
  const streamPath = findModuleStream(reader, record);
  if (!streamPath) return "";

  let raw: Uint8Array;
  try {
    raw = reader.readStream(streamPath);
  } catch {
    return "";
  }

  const offset = Math.min(Math.max(record.textOffset | 0, 0), raw.length);
  const body = raw.subarray(offset);
  if (!body.length) return "";

  if (body[0] === 0x01) {
    // Compressed container. A malformed stream is reported as "no source"
    // rather than failing the whole project.
    try {
      const source = decompressVbaContainer(body);
      if (looksLikeBinary(source)) return "";
      return cleanSource(decodeMbcs(source, codePage));
    } catch {
      return "";
    }
  }

  // 0x00 marks an uncompressed container; any other first byte means the
  // producer stored the source as plain text. Only show it when it looks like
  // text - binary designer payloads fall back to "no source".
  const text = body[0] === 0x00 ? body.subarray(1) : body;
  if (looksLikeBinary(text)) return "";
  return cleanSource(decodeMbcs(text, codePage));
}

function findModuleStream(reader: CfbReader, record: VbaModuleRecord): string | undefined {
  const wanted = [record.streamName, record.name].filter((name): name is string => !!name);
  const streams = reader.listStreams();
  for (const name of wanted) {
    const lower = name.toLowerCase();
    const direct = streams.find((stream) => {
      const path = stream.path.toLowerCase();
      return path === `vba/${lower}` || path.endsWith(`/${lower}`);
    });
    if (direct) return direct.path;
  }
  return undefined;
}

/** VBA source streams are text; anything with control bytes is a binary form. */
function looksLikeBinary(bytes: Uint8Array): boolean {
  const sample = Math.min(bytes.length, 512);
  let suspicious = 0;
  for (let i = 0; i < sample; i++) {
    const byte = bytes[i];
    if (byte === 0x00 || byte === 0x1a || byte === 0x09 || byte === 0x0a || byte === 0x0d) continue;
    if (byte < 0x20) suspicious++;
  }
  return suspicious > 8;
}

/** Strip the trailing NUL / 0x1A padding and normalise line endings. */
function cleanSource(text: string): string {
  let end = text.length;
  while (end > 0) {
    const code = text.charCodeAt(end - 1);
    if (code !== 0x00 && code !== 0x1a) break;
    end--;
  }
  return text.slice(0, end).replace(/\r\n/g, "\n").replace(/\r/g, "\n");
}

function countLines(code: string): number {
  if (!code) return 0;
  const lines = code.split("\n").length;
  return code.endsWith("\n") ? lines - 1 : lines;
}

function describeError(err: unknown): string {
  if (err instanceof Error) return err.message;
  return String(err);
}

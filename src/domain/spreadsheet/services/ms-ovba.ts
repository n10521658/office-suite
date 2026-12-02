/**
 * MS-OVBA 2.4.1 decompression plus the subset of the `dir` stream parser that
 * is needed to enumerate VBA modules. Pure TypeScript, no dependencies.
 *
 * The compressed container format (2.4.1.1) is:
 *   [0x01][chunk]...
 * where each chunk is a 2-byte header (12-bit size, 3-bit signature 0b011,
 * 1-bit "compressed" flag) followed by either raw bytes or a token sequence.
 * A token sequence is a flag byte plus up to 8 tokens; a token is either a
 * literal byte or a 2-byte copy token that references the already decompressed
 * output. The copy token's offset/length bit split depends on how much of the
 * current chunk has been decompressed already (2.4.1.3.19.1).
 */

/** Hard cap on decompressed output so a hostile stream cannot exhaust memory. */
export const MAX_DECOMPRESSED_BYTES = 8 * 1024 * 1024;

const CHUNK_SIGNATURE = 0b011;
const MAX_COPY_LENGTH = 4098;

class ByteSink {
  private buffer = new Uint8Array(1024);
  private used = 0;

  constructor(private readonly limit: number) {}

  get length(): number {
    return this.used;
  }

  private ensure(extra: number): void {
    if (this.used + extra > this.limit) {
      throw new Error(`Decompressed VBA stream exceeds the ${this.limit} byte limit.`);
    }
    if (this.used + extra <= this.buffer.length) return;
    let capacity = this.buffer.length;
    while (capacity < this.used + extra) capacity *= 2;
    const grown = new Uint8Array(capacity);
    grown.set(this.buffer.subarray(0, this.used));
    this.buffer = grown;
  }

  push(byte: number): void {
    this.ensure(1);
    this.buffer[this.used++] = byte;
  }

  pushBytes(bytes: Uint8Array, from: number, to: number): void {
    this.ensure(to - from);
    this.buffer.set(bytes.subarray(from, to), this.used);
    this.used += to - from;
  }

  at(index: number): number {
    return this.buffer[index];
  }

  toUint8Array(): Uint8Array {
    return this.buffer.slice(0, this.used);
  }
}

/**
 * Decompress an MS-OVBA compressed container. `input` must start with the 0x01
 * container signature; callers that may hold plain text should check the first
 * byte before calling in.
 */
export function decompressVbaContainer(
  input: Uint8Array,
  maxOutputBytes: number = MAX_DECOMPRESSED_BYTES
): Uint8Array {
  if (!input.length) return new Uint8Array(0);
  if (input[0] !== 0x01) {
    throw new Error(`Invalid VBA compressed container signature (0x${input[0].toString(16)}).`);
  }

  const out = new ByteSink(maxOutputBytes);
  const limit = input.length;
  let current = 1;

  while (current + 1 < limit) {
    const chunkStart = current;
    const header = input[current] | (input[current + 1] << 8);
    current += 2;

    const chunkSize = (header & 0x0fff) + 3;
    const signature = (header >> 12) & 0x07;
    const compressed = (header >> 15) & 0x01;
    if (signature !== CHUNK_SIGNATURE) {
      throw new Error(`Invalid VBA compressed chunk signature (0b${signature.toString(2)}).`);
    }
    if (compressed === 0 && chunkSize !== 4098) {
      throw new Error(`Invalid raw VBA chunk size (${chunkSize}).`);
    }

    // The chunk size includes the 2-byte header.
    const chunkEnd = Math.min(limit, chunkStart + chunkSize);
    if (compressed === 0) {
      out.pushBytes(input, current, Math.min(chunkEnd, current + 4096));
      current = Math.min(chunkEnd, current + 4096);
      continue;
    }

    const chunkOutputStart = out.length;
    while (current < chunkEnd) {
      const flagByte = input[current];
      current += 1;
      for (let bit = 0; bit < 8; bit++) {
        if (current >= chunkEnd) break;
        if (((flagByte >> bit) & 0x01) === 0) {
          out.push(input[current]);
          current += 1;
          continue;
        }
        if (current + 1 >= chunkEnd) {
          current = chunkEnd;
          break;
        }
        const token = input[current] | (input[current + 1] << 8);
        current += 2;
        const { lengthMask, offsetShift } = copyTokenMasks(out.length - chunkOutputStart);
        const length = (token & lengthMask) + 3;
        const offset = ((token & ~lengthMask & 0xffff) >> offsetShift) + 1;
        if (length > MAX_COPY_LENGTH) {
          throw new Error(`Invalid VBA copy token length (${length}).`);
        }
        const source = out.length - offset;
        if (offset < 1 || source < 0) {
          throw new Error(`Invalid VBA copy token offset (${offset}).`);
        }
        // Overlapping copies are legal: read one byte at a time.
        for (let i = 0; i < length; i++) out.push(out.at(source + i));
      }
    }
    current = chunkEnd;
  }

  return out.toUint8Array();
}

/**
 * Copy token masks (2.4.1.3.19.1). The offset field grows as the chunk output
 * grows, so the length/offset split has to be recomputed per token.
 */
function copyTokenMasks(decompressedInChunk: number): { lengthMask: number; offsetShift: number } {
  const difference = decompressedInChunk > 0 ? decompressedInChunk : 1;
  const bitCount = Math.max(Math.ceil(Math.log2(difference)), 4);
  const capped = Math.min(bitCount, 16);
  const lengthMask = 0xffff >> capped;
  return { lengthMask, offsetShift: 16 - capped };
}

// ---------------------------------------------------------------------------
// dir stream records
// ---------------------------------------------------------------------------

export interface VbaModuleRecord {
  /** Module name as written in the VBA editor (`MODULENAME`). */
  name: string;
  /** Name of the stream holding the module source (`MODULESTREAMNAME`). */
  streamName: string;
  docString?: string;
  /** Byte offset of the module source inside its stream (`MODULEOFFSET`). */
  textOffset: number;
  /** `0x0021` = procedural/standard module, `0x0022` = document/class/designer. */
  moduleType: "standard" | "documentOrClass";
  readOnly: boolean;
  isPrivate: boolean;
}

export interface VbaDirInfo {
  codePage: number;
  projectName: string;
  modules: VbaModuleRecord[];
}

const RECORD_MODULE_NAME = 0x0019;
const RECORD_MODULE_NAME_UNICODE = 0x0047;
const RECORD_MODULE_STREAM_NAME = 0x001a;
const RECORD_MODULE_STREAM_NAME_UNICODE = 0x0032;
const RECORD_MODULE_DOC_STRING = 0x001c;
const RECORD_MODULE_DOC_STRING_UNICODE = 0x0048;
const RECORD_MODULE_OFFSET = 0x0031;
const RECORD_MODULE_HELP_CONTEXT = 0x001e;
const RECORD_MODULE_COOKIE = 0x002c;
const RECORD_MODULE_TYPE_PROCEDURAL = 0x0021;
const RECORD_MODULE_TYPE_DOCUMENT = 0x0022;
const RECORD_MODULE_READ_ONLY = 0x0025;
const RECORD_MODULE_PRIVATE = 0x0028;
const RECORD_MODULE_TERMINATOR = 0x002b;
const RECORD_PROJECT_COOKIE = 0x0013;

const MAX_MODULES = 512;
const MAX_STRING_BYTES = 64 * 1024;

class ByteReader {
  private offset = 0;

  constructor(private readonly data: Uint8Array) {}

  get position(): number {
    return this.offset;
  }

  get remaining(): number {
    return this.data.length - this.offset;
  }

  u16(): number {
    if (this.remaining < 2) throw new Error("Unexpected end of VBA dir stream.");
    const value = this.data[this.offset] | (this.data[this.offset + 1] << 8);
    this.offset += 2;
    return value;
  }

  u32(): number {
    if (this.remaining < 4) throw new Error("Unexpected end of VBA dir stream.");
    const d = this.data;
    const o = this.offset;
    const value = (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0;
    this.offset += 4;
    return value;
  }

  seek(position: number): void {
    if (position < 0 || position > this.data.length) {
      throw new Error("VBA dir stream position out of range.");
    }
    this.offset = position;
  }

  bytes(count: number): Uint8Array {
    if (count < 0 || count > MAX_STRING_BYTES) {
      throw new Error(`Implausible VBA dir string length (${count}).`);
    }
    if (this.remaining < count) throw new Error("Unexpected end of VBA dir stream.");
    const slice = this.data.subarray(this.offset, this.offset + count);
    this.offset += count;
    return slice;
  }

  skip(count: number): void {
    if (count < 0 || this.remaining < count) throw new Error("Unexpected end of VBA dir stream.");
    this.offset += count;
  }
}

function indexOfPattern(data: Uint8Array, pattern: number[], from = 0): number {
  const last = data.length - pattern.length;
  for (let i = Math.max(0, from); i <= last; i++) {
    let matched = true;
    for (let k = 0; k < pattern.length; k++) {
      if (data[i + k] !== pattern[k]) {
        matched = false;
        break;
      }
    }
    if (matched) return i;
  }
  return -1;
}

/**
 * Parse the decompressed `dir` record stream. Only the module list and the
 * code page are needed, and the records in between (references, constants,
 * help file paths) have nested layouts that are not worth re-implementing, so
 * the `PROJECTMODULES` record is located by its fixed signature instead of
 * walking every preceding record.
 */
export function parseVbaDir(data: Uint8Array): VbaDirInfo {
  const info: VbaDirInfo = { codePage: 0, projectName: "", modules: [] };

  // PROJECTMODULES: Id 0x000F, Size 0x00000002, then the module count.
  const modulesAt = indexOfPattern(data, [0x0f, 0x00, 0x02, 0x00, 0x00, 0x00]);
  if (modulesAt < 0) {
    throw new Error("Malformed VBA dir stream: PROJECTMODULES record not found.");
  }

  // PROJECTCODEPAGE: Id 0x0003, Size 0x00000002, then the code page. It is
  // followed by PROJECTNAME (Id 0x0004), which is decoded with that code page.
  const codePageAt = indexOfPattern(data, [0x03, 0x00, 0x02, 0x00, 0x00, 0x00], 0);
  if (codePageAt >= 0 && codePageAt + 8 <= modulesAt) {
    info.codePage = data[codePageAt + 6] | (data[codePageAt + 7] << 8);
    const nameAt = codePageAt + 8;
    if (nameAt + 6 <= modulesAt && data[nameAt] === 0x04 && data[nameAt + 1] === 0x00) {
      const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
      const nameSize = view.getUint32(nameAt + 2, true);
      if (nameSize > 0 && nameSize <= MAX_STRING_BYTES && nameAt + 6 + nameSize <= modulesAt) {
        info.projectName = decodeMbcs(data.subarray(nameAt + 6, nameAt + 6 + nameSize), info.codePage);
      }
    }
  }

  const reader = new ByteReader(data);
  reader.seek(modulesAt + 6);
  const moduleCount = reader.u16();
  if (moduleCount < 0 || moduleCount > MAX_MODULES) {
    throw new Error(`Implausible VBA module count (${moduleCount}).`);
  }
  // PROJECTMODULES is followed by the project cookie record.
  const cookieId = reader.u16();
  if (cookieId !== RECORD_PROJECT_COOKIE) {
    throw new Error(`Malformed VBA dir stream: expected project cookie, got 0x${cookieId.toString(16)}.`);
  }
  reader.skip(4);
  reader.skip(2);

  for (let i = 0; i < moduleCount; i++) {
    info.modules.push(parseModuleRecord(reader, info.codePage));
  }
  return info;
}

function parseModuleRecord(reader: ByteReader, codePage: number): VbaModuleRecord {
  const id = reader.u16();
  if (id !== RECORD_MODULE_NAME) {
    throw new Error(`Malformed VBA dir stream: expected module name record, got 0x${id.toString(16)}.`);
  }
  const name = decodeMbcs(reader.bytes(reader.u32()), codePage);

  const record: VbaModuleRecord = {
    name,
    streamName: name,
    textOffset: 0,
    moduleType: "standard",
    readOnly: false,
    isPrivate: false,
  };

  let next = reader.u16();
  if (next === RECORD_MODULE_NAME_UNICODE) {
    reader.skip(reader.u32());
    next = reader.u16();
  }
  if (next === RECORD_MODULE_STREAM_NAME) {
    record.streamName = decodeMbcs(reader.bytes(reader.u32()), codePage) || name;
    if (reader.u16() !== RECORD_MODULE_STREAM_NAME_UNICODE) {
      throw new Error("Malformed VBA dir stream: missing module stream name record.");
    }
    reader.skip(reader.u32());
    next = reader.u16();
  }
  if (next === RECORD_MODULE_DOC_STRING) {
    const doc = decodeMbcs(reader.bytes(reader.u32()), codePage);
    if (doc) record.docString = doc;
    if (reader.u16() !== RECORD_MODULE_DOC_STRING_UNICODE) {
      throw new Error("Malformed VBA dir stream: missing module doc string record.");
    }
    reader.skip(reader.u32());
    next = reader.u16();
  }
  if (next === RECORD_MODULE_OFFSET) {
    reader.skip(4);
    record.textOffset = reader.u32();
    next = reader.u16();
  }
  if (next === RECORD_MODULE_HELP_CONTEXT) {
    reader.skip(4 + 4);
    next = reader.u16();
  }
  if (next === RECORD_MODULE_COOKIE) {
    reader.skip(4 + 2);
    next = reader.u16();
  }
  if (next === RECORD_MODULE_TYPE_PROCEDURAL || next === RECORD_MODULE_TYPE_DOCUMENT) {
    record.moduleType = next === RECORD_MODULE_TYPE_PROCEDURAL ? "standard" : "documentOrClass";
    reader.skip(4);
    next = reader.u16();
  }
  if (next === RECORD_MODULE_READ_ONLY) {
    record.readOnly = true;
    reader.skip(4);
    next = reader.u16();
  }
  if (next === RECORD_MODULE_PRIVATE) {
    record.isPrivate = true;
    reader.skip(4);
    next = reader.u16();
  }
  if (next === RECORD_MODULE_TERMINATOR) {
    reader.skip(4);
  }
  // Any other trailing id is left in place; the next module record starts here.

  return record;
}

// ---------------------------------------------------------------------------
// MBCS decoding
// ---------------------------------------------------------------------------

const CP1252_EXTRA: Record<number, number> = {
  0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026,
  0x86: 0x2020, 0x87: 0x2021, 0x88: 0x02c6, 0x89: 0x2030, 0x8a: 0x0160,
  0x8b: 0x2039, 0x8c: 0x0152, 0x8e: 0x017d, 0x91: 0x2018, 0x92: 0x2019,
  0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014,
  0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a, 0x9c: 0x0153,
  0x9e: 0x017e, 0x9f: 0x0178,
};

/**
 * Decode an MBCS string from the VBA project. Module and stream names are
 * ASCII in practice; when they are not, prefer UTF-8 and fall back to
 * Windows-1252/latin-1 so odd bytes never throw.
 */
export function decodeMbcs(bytes: Uint8Array, codePage = 0): string {
  if (!bytes.length) return "";
  if (codePage === 1200) return decodeUtf16Le(bytes);
  const utf8 = decodeUtf8Strict(bytes);
  if (utf8 !== undefined) return utf8;
  return decodeLatin1(bytes);
}

export function decodeUtf16Le(bytes: Uint8Array): string {
  let out = "";
  for (let i = 0; i + 1 < bytes.length; i += 2) {
    out += String.fromCharCode(bytes[i] | (bytes[i + 1] << 8));
  }
  return out;
}

function decodeUtf8Strict(bytes: Uint8Array): string | undefined {
  let out = "";
  let i = 0;
  while (i < bytes.length) {
    const first = bytes[i];
    if (first < 0x80) {
      out += String.fromCharCode(first);
      i += 1;
      continue;
    }
    let extra: number;
    let code: number;
    if (first >= 0xc2 && first <= 0xdf) {
      extra = 1;
      code = first & 0x1f;
    } else if (first >= 0xe0 && first <= 0xef) {
      extra = 2;
      code = first & 0x0f;
    } else if (first >= 0xf0 && first <= 0xf4) {
      extra = 3;
      code = first & 0x07;
    } else {
      return undefined;
    }
    if (i + extra >= bytes.length) return undefined;
    for (let k = 1; k <= extra; k++) {
      const next = bytes[i + k];
      if ((next & 0xc0) !== 0x80) return undefined;
      code = (code << 6) | (next & 0x3f);
    }
    if (code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) return undefined;
    out += String.fromCodePoint(code);
    i += extra + 1;
  }
  return out;
}

function decodeLatin1(bytes: Uint8Array): string {
  let out = "";
  for (let i = 0; i < bytes.length; i++) {
    const byte = bytes[i];
    const mapped = CP1252_EXTRA[byte];
    out += String.fromCharCode(mapped ?? byte);
  }
  return out;
}

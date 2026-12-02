/**
 * Minimal, dependency-free reader for the Compound File Binary (OLE2 / CFB)
 * container format used by Office documents (ECMA-376 Part 2, [MS-CFB]).
 *
 * Only what is needed to reach the VBA project streams is implemented:
 * header, DIFAT/FAT sector chains, the directory tree (storages + streams) and
 * the mini-stream / mini-FAT used for streams smaller than 4096 bytes.
 *
 * The reader is deliberately defensive: every chain walk is bounded, cyclic or
 * out-of-range sector links raise, and no allocation is derived from a length
 * field without a sanity cap. A hostile container therefore surfaces as a
 * thrown Error (caught by the caller) instead of a crash or a hang.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN = 0xfffffffe;
const FREE_SECTOR = 0xffffffff;
/** Sector ids at or above this value are sentinels, not real sector indexes. */
const MAX_REGULAR_SECTOR = 0xfffffffa;

const DIRECTORY_ENTRY_SIZE = 128;
const HEADER_SIZE = 512;
const DEFAULT_MINI_STREAM_CUTOFF = 4096;
const MAX_SECTORS = 1 << 22; // 4M sectors (2 GB at 512 B) - far beyond any workbook
const MAX_DIRECTORY_ENTRIES = 8192;
const MAX_STREAM_BYTES = 32 * 1024 * 1024;
const MAX_TREE_DEPTH = 64;

const ENTRY_TYPE_STORAGE = 1;
const ENTRY_TYPE_STREAM = 2;
const ENTRY_TYPE_ROOT = 5;

export interface CfbStreamInfo {
  /** Full path inside the container, e.g. `VBA/dir`. */
  path: string;
  size: number;
}

interface CfbDirectoryEntry {
  name: string;
  type: number;
  startSector: number;
  size: number;
  leftSibling: number;
  rightSibling: number;
  child: number;
}

function toHex(bytes: Uint8Array, length: number): string {
  const parts: string[] = [];
  for (let i = 0; i < Math.min(length, bytes.length); i++) {
    parts.push(bytes[i].toString(16).padStart(2, "0"));
  }
  return parts.join(" ");
}

export class CfbReader {
  private bytes!: Uint8Array;
  private view!: DataView;
  private sectorSize!: number;
  private miniSectorSize!: number;
  private miniStreamCutoff!: number;
  private fat!: Uint32Array;
  private miniFat!: Uint32Array;
  private miniStream!: Uint8Array;
  private entries!: CfbDirectoryEntry[];
  private streamEntries!: Map<string, CfbDirectoryEntry>;

  /** Parse a CFB container. Throws when the bytes are not a CFB file. */
  static open(bytes: Uint8Array): CfbReader {
    const reader = new CfbReader();
    reader.init(bytes);
    return reader;
  }

  /** All streams in the container, keyed by their full path. */
  listStreams(): CfbStreamInfo[] {
    const result: CfbStreamInfo[] = [];
    for (const [path, entry] of this.streamEntries) {
      result.push({ path, size: entry.size });
    }
    return result.sort((a, b) => a.path.localeCompare(b.path));
  }

  hasStream(path: string): boolean {
    return this.lookup(path) !== undefined;
  }

  /** Read a stream by path (exact match first, then case-insensitive). */
  readStream(path: string): Uint8Array {
    const entry = this.lookup(path);
    if (!entry) throw new Error(`Stream not found in compound file: ${path}`);
    return this.readEntry(entry);
  }

  private lookup(path: string): CfbDirectoryEntry | undefined {
    const exact = this.streamEntries.get(path);
    if (exact) return exact;
    const wanted = path.toLowerCase();
    for (const [key, entry] of this.streamEntries) {
      if (key.toLowerCase() === wanted) return entry;
    }
    return undefined;
  }

  private init(bytes: Uint8Array): void {
    if (bytes.length < HEADER_SIZE) {
      throw new Error("Not a compound file: file is too small for a CFB header.");
    }
    for (let i = 0; i < SIGNATURE.length; i++) {
      if (bytes[i] !== SIGNATURE[i]) {
        throw new Error(`Not a compound file: bad signature (${toHex(bytes, 8)}).`);
      }
    }

    this.bytes = bytes;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    const sectorShift = this.view.getUint16(0x1e, true);
    const miniSectorShift = this.view.getUint16(0x20, true);
    if (sectorShift !== 9 && sectorShift !== 12) {
      throw new Error(`Unsupported compound file sector size (shift ${sectorShift}).`);
    }
    if (miniSectorShift !== 6) {
      throw new Error(`Unsupported compound file mini sector size (shift ${miniSectorShift}).`);
    }
    this.sectorSize = 1 << sectorShift;
    this.miniSectorSize = 1 << miniSectorShift;

    const firstDirectorySector = this.view.getUint32(0x30, true);
    const cutoff = this.view.getUint32(0x38, true);
    this.miniStreamCutoff = cutoff > 0 ? cutoff : DEFAULT_MINI_STREAM_CUTOFF;
    const firstMiniFatSector = this.view.getUint32(0x3c, true);
    const numMiniFatSectors = this.view.getUint32(0x40, true);
    const firstDifatSector = this.view.getUint32(0x44, true);
    const numDifatSectors = this.view.getUint32(0x48, true);

    this.fat = this.readFat(firstDifatSector, numDifatSectors);
    const dirSectors = this.chain(firstDirectorySector, this.fat, "directory");
    this.readDirectory(dirSectors);
    this.miniFat = this.readMiniFat(firstMiniFatSector, numMiniFatSectors);
    this.miniStream = this.readMiniStream();
    this.walkDirectoryTree();
  }

  private sectorOffset(sector: number): number {
    if (!Number.isInteger(sector) || sector < 0 || sector > MAX_REGULAR_SECTOR) {
      throw new Error(`Invalid compound file sector id: ${sector}`);
    }
    const offset = (sector + 1) * this.sectorSize;
    if (offset + this.sectorSize > this.bytes.length) {
      throw new Error(`Compound file sector ${sector} is outside the file.`);
    }
    if (sector > MAX_SECTORS) {
      throw new Error(`Compound file sector id out of range: ${sector}`);
    }
    return offset;
  }

  /** Build the FAT from the DIFAT (header entries + DIFAT sector chain). */
  private readFat(firstDifatSector: number, numDifatSectors: number): Uint32Array {
    const fatSectorIds: number[] = [];
    for (let i = 0; i < 109; i++) {
      const id = this.view.getUint32(0x4c + i * 4, true);
      if (id <= MAX_REGULAR_SECTOR) fatSectorIds.push(id);
    }

    const perSector = this.sectorSize / 4;
    let difatSector = firstDifatSector;
    let walked = 0;
    const maxDifat = Math.min(numDifatSectors + 8, MAX_SECTORS);
    while (difatSector <= MAX_REGULAR_SECTOR && walked++ < maxDifat) {
      const base = this.sectorOffset(difatSector);
      for (let i = 0; i < perSector - 1; i++) {
        const id = this.view.getUint32(base + i * 4, true);
        if (id <= MAX_REGULAR_SECTOR) fatSectorIds.push(id);
      }
      difatSector = this.view.getUint32(base + (perSector - 1) * 4, true);
    }

    const fat = new Uint32Array(fatSectorIds.length * perSector);
    for (let i = 0; i < fatSectorIds.length; i++) {
      const base = this.sectorOffset(fatSectorIds[i]);
      for (let j = 0; j < perSector; j++) {
        fat[i * perSector + j] = this.view.getUint32(base + j * 4, true);
      }
    }
    return fat;
  }

  /** Follow a sector chain, bounded and cycle-safe. */
  private chain(startSector: number, fat: Uint32Array, what: string): number[] {
    const sectors: number[] = [];
    if (startSector === END_OF_CHAIN || startSector === FREE_SECTOR) return sectors;
    const seen = new Set<number>();
    let sector = startSector;
    while (sector !== END_OF_CHAIN && sector !== FREE_SECTOR) {
      if (sector > MAX_REGULAR_SECTOR || !Number.isInteger(sector)) {
        throw new Error(`Corrupt ${what} chain: bad sector id ${sector}.`);
      }
      if (seen.has(sector)) throw new Error(`Corrupt ${what} chain: cycle at sector ${sector}.`);
      if (sectors.length > MAX_SECTORS) throw new Error(`Corrupt ${what} chain: too long.`);
      if (sector >= fat.length) throw new Error(`Corrupt ${what} chain: sector ${sector} has no FAT entry.`);
      seen.add(sector);
      sectors.push(sector);
      sector = fat[sector];
    }
    return sectors;
  }

  private readSectors(sectors: number[], wantedBytes: number): Uint8Array {
    const available = sectors.length * this.sectorSize;
    const size = Math.min(wantedBytes, available);
    const out = new Uint8Array(size);
    for (let i = 0; i < sectors.length; i++) {
      const target = i * this.sectorSize;
      if (target >= size) break;
      const source = this.sectorOffset(sectors[i]);
      out.set(this.bytes.subarray(source, source + Math.min(this.sectorSize, size - target)), target);
    }
    return out;
  }

  private readDirectory(sectors: number[]): void {
    const raw = this.readSectors(sectors, sectors.length * this.sectorSize);
    const count = Math.min(Math.floor(raw.length / DIRECTORY_ENTRY_SIZE), MAX_DIRECTORY_ENTRIES);
    const view = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
    this.entries = [];
    for (let i = 0; i < count; i++) {
      const base = i * DIRECTORY_ENTRY_SIZE;
      const nameLength = view.getUint16(base + 64, true);
      let name = "";
      // The name is UTF-16LE and includes the terminating NUL in nameLength.
      const chars = Math.min(31, Math.max(0, Math.floor(nameLength / 2) - 1));
      for (let c = 0; c < chars; c++) {
        const code = view.getUint16(base + c * 2, true);
        if (code === 0) break;
        name += String.fromCharCode(code);
      }
      const sizeLow = view.getUint32(base + 120, true);
      const sizeHigh = view.getUint32(base + 124, true);
      this.entries.push({
        name,
        type: raw[base + 66],
        startSector: view.getUint32(base + 116, true),
        size: sizeHigh === 0 ? sizeLow : Number.MAX_SAFE_INTEGER,
        leftSibling: view.getUint32(base + 68, true),
        rightSibling: view.getUint32(base + 72, true),
        child: view.getUint32(base + 76, true),
      });
    }
    if (!this.entries.length || this.entries[0].type !== ENTRY_TYPE_ROOT) {
      throw new Error("Compound file has no root directory entry.");
    }
  }

  private readMiniFat(firstSector: number, numSectors: number): Uint32Array {
    if (firstSector > MAX_REGULAR_SECTOR || numSectors === 0) return new Uint32Array(0);
    const sectors = this.chain(firstSector, this.fat, "mini FAT");
    const raw = this.readSectors(sectors, sectors.length * this.sectorSize);
    const count = Math.floor(raw.length / 4);
    const view = new DataView(raw.buffer, raw.byteOffset, raw.byteLength);
    const miniFat = new Uint32Array(count);
    for (let i = 0; i < count; i++) miniFat[i] = view.getUint32(i * 4, true);
    return miniFat;
  }

  private readMiniStream(): Uint8Array {
    const root = this.entries[0];
    if (!root || root.size <= 0) return new Uint8Array(0);
    const size = Math.min(root.size, MAX_STREAM_BYTES);
    const sectors = this.chain(root.startSector, this.fat, "mini stream");
    return this.readSectors(sectors, size);
  }

  /** Walk the directory red-black trees and record every stream path. */
  private walkDirectoryTree(): void {
    this.streamEntries = new Map();
    const visited = new Set<number>();
    const walkSiblings = (index: number, parentPath: string, depth: number): void => {
      if (index === 0xffffffff || index >= this.entries.length || depth > MAX_TREE_DEPTH) return;
      if (visited.has(index)) return;
      visited.add(index);
      const entry = this.entries[index];
      walkSiblings(entry.leftSibling, parentPath, depth + 1);
      walkSiblings(entry.rightSibling, parentPath, depth + 1);
      if (entry.type === ENTRY_TYPE_STREAM) {
        this.streamEntries.set(parentPath ? `${parentPath}/${entry.name}` : entry.name, entry);
      } else if (entry.type === ENTRY_TYPE_STORAGE) {
        const path = parentPath ? `${parentPath}/${entry.name}` : entry.name;
        walkSiblings(entry.child, path, depth + 1);
      }
    };
    walkSiblings(this.entries[0].child, "", 0);
  }

  private readEntry(entry: CfbDirectoryEntry): Uint8Array {
    if (entry.size <= 0) return new Uint8Array(0);
    if (entry.size > MAX_STREAM_BYTES) {
      throw new Error(`Stream "${entry.name}" is too large (${entry.size} bytes).`);
    }
    if (entry.size < this.miniStreamCutoff) {
      const sectors = this.chain(entry.startSector, this.miniFat, `mini stream "${entry.name}"`);
      const size = Math.min(entry.size, sectors.length * this.miniSectorSize);
      const out = new Uint8Array(size);
      for (let i = 0; i < sectors.length; i++) {
        const target = i * this.miniSectorSize;
        if (target >= size) break;
        const source = sectors[i] * this.miniSectorSize;
        if (source + this.miniSectorSize > this.miniStream.length) {
          throw new Error(`Corrupt mini stream: sector ${sectors[i]} is outside the mini stream.`);
        }
        out.set(
          this.miniStream.subarray(source, source + Math.min(this.miniSectorSize, size - target)),
          target
        );
      }
      return out;
    }
    const sectors = this.chain(entry.startSector, this.fat, `stream "${entry.name}"`);
    return this.readSectors(sectors, entry.size);
  }
}

export function openCfb(bytes: Uint8Array): CfbReader {
  return CfbReader.open(bytes);
}

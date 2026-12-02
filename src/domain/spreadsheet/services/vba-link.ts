import { VbaModule, VbaModuleType } from "./vba-project";

/** 1-based, inclusive, in order. Matches the line numbers shown in the Macros panel. */
export interface LineRange {
  start: number;
  end: number;
}

export interface VbaLinkTarget {
  moduleIndex: number;
  lines: LineRange[];
}

const EXTENSIONS: Record<VbaModuleType, string> = {
  standard: "bas",
  class: "cls",
  document: "cls",
  form: "frm",
  unknown: "bas",
};

/** Parse "5", "5:10" or "5:10,12:14". Null if any part is not a line range. */
export function parseLineRanges(text: string): LineRange[] | null {
  const ranges: LineRange[] = [];
  for (const part of text.split(",")) {
    const match = part.trim().match(/^(\d+)(?:\s*:\s*(\d+))?$/);
    if (!match) return null;
    const first = parseInt(match[1], 10);
    const last = match[2] ? parseInt(match[2], 10) : first;
    if (first < 1 || last < 1) return null;
    ranges.push({ start: Math.min(first, last), end: Math.max(first, last) });
  }
  return ranges;
}

/**
 * Resolve "Module1.bas" or "Module1.bas#5:10,12:14". The extension is required, because
 * modules often share a worksheet's name, but .bas, .cls and .frm all match any module type.
 */
export function parseVbaLink(subpath: string, modules: VbaModule[]): VbaLinkTarget | null {
  const match = subpath.match(/^([^#]+)\.(?:bas|cls|frm)\s*(?:#(.*))?$/i);
  if (!match) return null;
  const fold = (name: string) => name.normalize("NFC").trim().toLowerCase();
  const name = fold(match[1]);
  const moduleIndex = modules.findIndex((m) => fold(m.name) === name);
  if (moduleIndex < 0) return null;
  if (match[2] === undefined) return { moduleIndex, lines: [] };
  const lines = parseLineRanges(match[2]);
  return lines && { moduleIndex, lines };
}

/** Build the part of a link after the file name. */
export function formatVbaLink(module: VbaModule, lines: LineRange[]): string {
  const address = lines.map((r) => (r.start === r.end ? `${r.start}` : `${r.start}:${r.end}`)).join(",");
  return `#${module.name}.${EXTENSIONS[module.type]}${address ? `#${address}` : ""}`;
}

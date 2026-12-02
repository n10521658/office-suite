/** Read the `#...` part of a link from the ephemeral state Obsidian passes to a view. */
export function subpathFromState(state: unknown): string | null {
  const subpath = (state as { subpath?: unknown } | null | undefined)?.subpath;
  if (typeof subpath !== "string") return null;
  return subpath.replace(/^#/, "").trim() || null;
}

/** Characters that cannot appear in a wikilink target, so both sides of a comparison drop them. */
export const LINK_UNSAFE_CHARS = /[#|^:[\]\\]/g;

/** Fold case, whitespace and link-unsafe characters so link text can be compared to document text. */
export function normalizeLinkText(text: string): string {
  return text.normalize("NFC").replace(LINK_UNSAFE_CHARS, " ").replace(/\s+/g, " ").trim().toLowerCase();
}

/** Make document text safe to place inside a wikilink target. */
export function toLinkText(text: string): string {
  return text.replace(LINK_UNSAFE_CHARS, " ").replace(/\s+/g, " ").trim();
}

/** Decode `%7C`-style escapes, leaving malformed input as it is. */
export function decodeLinkText(text: string): string {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

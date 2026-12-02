import { Node as PMNode } from "prosemirror-model";
import { LINK_UNSAFE_CHARS, decodeLinkText, normalizeLinkText, toLinkText } from "../../links/link-text";

export interface DocxLinkTarget {
  /** Position before the target paragraph or heading. */
  blockPos: number;
  /** Text range to select. */
  from: number;
  to: number;
}

interface TextBlock {
  node: PMNode;
  pos: number;
  text: string;
}

/** Non-empty paragraphs and headings in document order, including those in lists and tables. */
function textBlocks(doc: PMNode): TextBlock[] {
  const blocks: TextBlock[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const text = node.textBetween(0, node.content.size, " ", " ");
    if (normalizeLinkText(text)) blocks.push({ node, pos, text });
    return false;
  });
  return blocks;
}

function wholeBlock({ node, pos }: TextBlock): DocxLinkTarget {
  return { blockPos: pos, from: pos + 1, to: pos + 1 + node.content.size };
}

/** Find normalized text inside a block and map the match back to document positions. */
function findInBlock(block: TextBlock, wanted: string): DocxLinkTarget | null {
  let text = "";
  const positions: number[] = [];
  block.node.forEach((child, offset) => {
    const raw = child.isText ? child.text ?? "" : " ";
    for (let i = 0; i < raw.length; i++) {
      const folded = raw[i].replace(LINK_UNSAFE_CHARS, " ").replace(/\s/, " ").toLowerCase();
      if (folded === " " && (text === "" || text.endsWith(" "))) continue;
      text += folded;
      for (let j = 0; j < folded.length; j++) positions.push(block.pos + 1 + offset + i);
    }
  });
  const start = text.indexOf(wanted);
  if (start < 0) return null;
  return {
    blockPos: block.pos,
    from: positions[start],
    to: positions[start + wanted.length - 1] + 1,
  };
}

/** Walk "Chapter#Section" so each heading is looked up inside the one before it. */
function findHeading(blocks: TextBlock[], path: string[]): DocxLinkTarget | null {
  const search = (from: number, parentLevel: number, depth: number): DocxLinkTarget | null => {
    for (let i = from; i < blocks.length; i++) {
      const { node, text } = blocks[i];
      if (node.type.name !== "heading") continue;
      const level = Number(node.attrs.level);
      if (level <= parentLevel) return null;
      if (normalizeLinkText(text) !== path[depth]) continue;
      if (depth === path.length - 1) return wholeBlock(blocks[i]);
      const nested = search(i + 1, level, depth + 1);
      if (nested) return nested;
    }
    return null;
  };
  return path.length ? search(0, 0, 0) : null;
}

/**
 * Resolve a link into a Word document:
 * - "Heading" or "Heading#Subheading"
 * - "p=12": the 12th non-empty paragraph, counting headings, list items and table cells
 * - "text=some words": the first place that text appears
 * Text matching no heading falls back to a paragraph with exactly that text, because
 * many Word documents use bold paragraphs instead of heading styles.
 */
export function parseDocxLink(subpath: string, doc: PMNode): DocxLinkTarget | null {
  const blocks = textBlocks(doc);

  const heading = findHeading(blocks, subpath.split("#").map(normalizeLinkText).filter(Boolean));
  if (heading) return heading;

  const numbered = subpath.match(/^p=(\d+)$/i);
  if (numbered) {
    const block = blocks[parseInt(numbered[1], 10) - 1];
    return block ? wholeBlock(block) : null;
  }

  const textMatch = subpath.match(/^text=(.*)$/is);
  if (textMatch) {
    for (const candidate of [textMatch[1], decodeLinkText(textMatch[1])]) {
      const wanted = normalizeLinkText(candidate);
      if (!wanted) continue;
      for (const block of blocks) {
        const found = findInBlock(block, wanted);
        if (found) return found;
      }
    }
    return null;
  }

  const wanted = normalizeLinkText(subpath);
  const block = blocks.find((b) => normalizeLinkText(b.text) === wanted);
  return block ? wholeBlock(block) : null;
}

/**
 * Build the part of a link after the file name for a selection. Prefers the heading or
 * text, which survive edits elsewhere, and uses the paragraph number when those are ambiguous.
 */
export function formatDocxLink(doc: PMNode, from: number, to: number): string | null {
  const blocks = textBlocks(doc);
  const index = blocks.findIndex((b) => from > b.pos && from < b.pos + b.node.nodeSize);
  if (index < 0) return null;
  const block = blocks[index];

  if (from === to || to > block.pos + block.node.nodeSize) {
    if (block.node.type.name === "heading") {
      const link = toLinkText(block.text);
      if (parseDocxLink(link, doc)?.blockPos === block.pos) return `#${link}`;
    }
  } else {
    const link = `text=${toLinkText(doc.textBetween(from, to, " ", " "))}`;
    const target = parseDocxLink(link, doc);
    if (link.length <= 120 && target && target.from >= from && target.to <= to) return `#${link}`;
  }
  return `#p=${index + 1}`;
}

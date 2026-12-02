import { PptxSlide } from "../models/slide";
import { normalizeLinkText } from "../../links/link-text";

export interface SlideLinkTarget {
  slideIndex: number;
  /** The linked shape: null when the link names none, undefined when it names one that is missing. */
  elementId: string | null | undefined;
}

/**
 * Resolve "slide=3", "3" or "Slide title", each optionally followed by "#Shape name"
 * (the name shown in PowerPoint's Selection Pane). Returns null when no slide matches.
 */
export function parseSlideLink(subpath: string, slides: PptxSlide[]): SlideLinkTarget | null {
  const findSlide = (text: string): number => {
    const wanted = normalizeLinkText(text);
    const numbered = wanted.match(/^slide=(\d+)$/);
    const byTitle = numbered || !wanted ? -1 : slides.findIndex((s) => normalizeLinkText(s.title) === wanted);
    if (byTitle >= 0) return byTitle;
    const number = numbered?.[1] ?? wanted.match(/^\d+$/)?.[0];
    const index = number ? parseInt(number, 10) - 1 : -1;
    return index < slides.length ? index : -1;
  };

  const whole = findSlide(subpath);
  if (whole >= 0) return { slideIndex: whole, elementId: null };

  const split = subpath.indexOf("#");
  if (split < 0) return null;
  const slideIndex = findSlide(subpath.slice(0, split));
  if (slideIndex < 0) return null;

  const shapeName = normalizeLinkText(subpath.slice(split + 1));
  const element = slides[slideIndex].elements.find(
    (el) => !el.isLayoutElement && normalizeLinkText(el.name) === shapeName
  );
  return { slideIndex, elementId: element?.id };
}

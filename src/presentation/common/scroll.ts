/**
 * Center an element in its scroll container. Unlike `scrollIntoView`, this never scrolls
 * outer elements, which would shift toolbars and headers out of view.
 */
export function scrollToCenter(container: HTMLElement | null | undefined, el: Element | null | undefined): void {
  if (!container || !el) return;
  const box = container.getBoundingClientRect();
  const target = el.getBoundingClientRect();
  container.scrollTop += target.top - box.top - Math.max(0, (box.height - target.height) / 2);
  container.scrollLeft += target.left - box.left - Math.max(0, (box.width - target.width) / 2);
}

import { Notice } from "obsidian";
import { LineRange, VbaModule, VbaModuleType, VbaProject } from "../../domain/spreadsheet";

import { scrollToCenter } from "../common/scroll";

/**
 * Collapsible "Macros" drawer of the spreadsheet view.
 *
 * It is strictly read-only: module source is displayed and can be copied, but
 * nothing here can run, edit or export a macro.
 */

interface ModuleGroup {
  type: VbaModuleType;
  label: string;
}

const MODULE_GROUPS: ModuleGroup[] = [
  { type: "standard", label: "Standard" },
  { type: "class", label: "Class" },
  { type: "document", label: "Sheet & ThisWorkbook" },
  { type: "form", label: "Forms" },
  { type: "unknown", label: "Other" },
];

const MIN_WIDTH = 240;
const MIN_LIST_HEIGHT = 60;
/** Space kept free beside the panel and below the module list. */
const MIN_REMAINDER = 80;

/** Sizes chosen by dragging, shared by every spreadsheet until Obsidian restarts. */
const panelSize: { width: number | null; listHeight: number | null } = { width: null, listHeight: null };

export interface VbaPanelDelegate {
  onCloseVbaPanel(): void;
  onCopyVbaLink(module: VbaModule, lines: LineRange[]): void;
}

export class VbaPanel {
  private panelEl: HTMLElement | null = null;
  private countEl: HTMLElement | null = null;
  private listEl: HTMLElement | null = null;
  private codePaneEl: HTMLElement | null = null;
  private codeTitleEl: HTMLElement | null = null;
  private codeMetaEl: HTMLElement | null = null;
  private codeEl: HTMLElement | null = null;
  private emptyEl: HTMLElement | null = null;
  private errorEl: HTMLElement | null = null;
  private copyBtnEl: HTMLButtonElement | null = null;

  private project: VbaProject | null = null;
  private macroEnabled = false;
  private isOpen = false;
  private activeIndex = 0;
  private delegate: VbaPanelDelegate | null = null;
  private selectedLines: LineRange[] = [];
  private lineEls: HTMLElement[] = [];

  /** Build the drawer inside the spreadsheet view (hidden until opened). */
  mount(container: HTMLElement, delegate: VbaPanelDelegate): void {
    this.delegate = delegate;
    const panel = container.createDiv({ cls: "sheet-vba-panel is-hidden" });
    panel.setAttribute("role", "complementary");
    panel.setAttribute("aria-label", "Macros");
    this.panelEl = panel;

    const header = panel.createDiv({ cls: "sheet-vba-header" });
    const heading = header.createDiv({ cls: "sheet-vba-heading" });
    heading.createSpan({ cls: "sheet-vba-title", text: "Macros" });
    this.countEl = heading.createSpan({ cls: "sheet-vba-count", text: "" });
    const closeBtn = header.createEl("button", { cls: "sheet-vba-close", text: "×" });
    closeBtn.setAttribute("aria-label", "Close macros panel");
    closeBtn.setAttribute("title", "Close macros panel");
    closeBtn.onclick = () => this.delegate?.onCloseVbaPanel();

    panel.createDiv({
      cls: "sheet-vba-note",
      text: "Read-only — macros are not executed",
    });

    const body = panel.createDiv({ cls: "sheet-vba-body" });
    this.listEl = body.createDiv({ cls: "sheet-vba-list" });

    this.errorEl = body.createDiv({ cls: "sheet-vba-error is-hidden" });

    this.emptyEl = body.createDiv({
      cls: "sheet-vba-empty",
      text: "No macros in this workbook",
    });
    this.emptyEl.addClass("is-hidden");

    const listResizer = body.createDiv({ cls: "sheet-vba-list-resizer" });
    const codePane = body.createDiv({ cls: "sheet-vba-code-pane" });
    this.codePaneEl = codePane;
    const codeHead = codePane.createDiv({ cls: "sheet-vba-code-head" });
    this.codeTitleEl = codeHead.createSpan({ cls: "sheet-vba-code-title", text: "" });
    this.codeMetaEl = codeHead.createSpan({ cls: "sheet-vba-code-meta", text: "" });
    this.copyBtnEl = codeHead.createEl("button", { cls: "sheet-vba-copy", text: "Copy" });
    this.copyBtnEl.setAttribute("aria-label", "Copy this VBA module");
    this.copyBtnEl.onclick = () => void this.copyActiveModule();

    const linkBtn = codeHead.createEl("button", { cls: "sheet-vba-copy", text: "Copy link" });
    linkBtn.setAttribute("title", "Copy a link to this module, or to the lines selected by their numbers");
    linkBtn.onclick = () => {
      const module = this.getActiveModule();
      if (module) this.delegate?.onCopyVbaLink(module, this.selectedLines);
    };

    const scroll = codePane.createDiv({ cls: "sheet-vba-code-scroll" });
    this.codeEl = scroll.createEl("pre", { cls: "sheet-vba-code" });

    const widthResizer = panel.createDiv({ cls: "sheet-vba-resizer" });
    this.bindResizer(
      widthResizer,
      (e) => {
        const max = container.clientWidth - MIN_REMAINDER;
        const width = panel.getBoundingClientRect().right - e.clientX;
        panelSize.width = Math.max(MIN_WIDTH, Math.min(max, width));
      }
    );
    this.bindResizer(
      listResizer,
      (e) => {
        const bounds = body.getBoundingClientRect();
        const height = e.clientY - bounds.top;
        panelSize.listHeight = Math.max(MIN_LIST_HEIGHT, Math.min(bounds.height - MIN_REMAINDER, height));
      }
    );

    this.applySize();
    this.render();
  }

  /** Replace the displayed project (called after a file is loaded). */
  setProject(project: VbaProject | null, macroEnabled: boolean): void {
    this.project = project;
    this.macroEnabled = macroEnabled;
    this.activeIndex = 0;
    this.selectedLines = [];
    if (this.panelEl) this.panelEl.dataset.macroEnabled = macroEnabled ? "true" : "false";
    this.render();
  }

  destroy(): void {
    this.panelEl?.remove();
    this.panelEl = null;
    this.listEl = null;
    this.codeEl = null;
    this.lineEls = [];
  }

  private bindResizer(handle: HTMLElement, resize: (e: PointerEvent) => void): void {
    handle.onpointerdown = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      handle.setPointerCapture(e.pointerId);
    };
    handle.onpointermove = (e) => {
      if (!handle.hasPointerCapture(e.pointerId)) return;
      resize(e);
      this.applySize();
    };
  }

  private applySize(): void {
    if (panelSize.width !== null) this.panelEl?.setCssStyles({ width: `${panelSize.width}px` });
    if (panelSize.listHeight !== null) {
      this.listEl?.setCssStyles({ height: `${panelSize.listHeight}px`, maxHeight: "none" });
    }
  }

  /** Show a module with the given lines highlighted. Returns false if some lines do not exist. */
  showLines(moduleIndex: number, lines: LineRange[]): boolean {
    this.activeIndex = moduleIndex;
    this.render();
    this.selectedLines = lines
      .filter((r) => r.start <= this.lineEls.length)
      .map((r) => ({ start: r.start, end: Math.min(r.end, this.lineEls.length) }));
    this.highlightLines();
    scrollToCenter(this.listEl, this.listEl?.querySelector(".is-active"));
    const first = this.selectedLines[0];
    if (first) {
      const number = this.lineEls[first.start - 1].querySelector(".sheet-vba-ln");
      scrollToCenter(this.codeEl?.parentElement, number);
    }
    return lines.every((r) => r.end <= this.lineEls.length);
  }

  private highlightLines(): void {
    this.lineEls.forEach((el, i) =>
      el.toggleClass("is-selected", this.selectedLines.some((r) => i + 1 >= r.start && i + 1 <= r.end))
    );
  }

  /** Click selects a line, Shift extends the last range, Ctrl/Cmd adds another range. */
  private onLineNumberClick(line: number, e: MouseEvent): void {
    const last = this.selectedLines[this.selectedLines.length - 1];
    if (e.shiftKey && last) {
      const range = { start: Math.min(last.start, line), end: Math.max(last.start, line) };
      this.selectedLines = [...this.selectedLines.slice(0, -1), range];
    } else {
      const range = { start: line, end: line };
      this.selectedLines = e.ctrlKey || e.metaKey ? [...this.selectedLines, range] : [range];
    }
    this.highlightLines();
  }

  isVisible(): boolean {
    return this.isOpen;
  }

  toggle(force?: boolean): void {
    const next = force ?? !this.isOpen;
    this.isOpen = next;
    this.panelEl?.toggleClass("is-hidden", !next);
  }

  /** The module whose source the panel is showing, if any. */
  getActiveModule(): VbaModule | null {
    const modules = this.project?.modules;
    if (!modules || !modules.length) return null;
    return modules[this.activeIndex] ?? modules[0] ?? null;
  }

  async copyActiveModule(): Promise<void> {
    const module = this.getActiveModule();
    if (!module) return;
    if (!module.code) {
      new Notice(`Module ${module.name} has no readable source.`);
      return;
    }
    try {
      await navigator.clipboard.writeText(module.code);
      new Notice(`Copied VBA module ${module.name}`);
    } catch (err) {
      console.warn("Office Suite: clipboard write failed", err);
      new Notice("Could not copy the VBA module to the clipboard.");
    }
  }

  private render(): void {
    if (!this.panelEl || !this.listEl) return;

    const modules = this.project?.modules ?? [];
    const parseError = this.project?.parseError;
    const hasModules = modules.length > 0;

    if (this.countEl) {
      this.countEl.setText(hasModules ? `${modules.length} module${modules.length === 1 ? "" : "s"}` : "");
    }

    this.errorEl?.toggleClass("is-hidden", !parseError);
    if (this.errorEl) {
      this.errorEl.setText(parseError ? `Could not read the VBA project: ${parseError}` : "");
    }

    const showEmpty = !hasModules && !parseError;
    this.emptyEl?.toggleClass("is-hidden", !showEmpty);
    if (this.emptyEl) {
      this.emptyEl.setText("No macros in this workbook");
    }

    this.listEl.empty();
    this.listEl.toggleClass("is-hidden", !hasModules);
    this.codePaneEl?.toggleClass("is-hidden", !hasModules);

    if (!hasModules) {
      this.setCode(null, "");
      return;
    }

    if (this.activeIndex >= modules.length) this.activeIndex = 0;

    for (const group of MODULE_GROUPS) {
      const groupModules = modules.filter((module) => module.type === group.type);
      if (!groupModules.length) continue;
      this.listEl.createDiv({ cls: "sheet-vba-group", text: group.label });
      for (const module of groupModules) {
        const index = modules.indexOf(module);
        const row = this.listEl.createEl("button", {
          cls: `sheet-vba-item${index === this.activeIndex ? " is-active" : ""}`,
        });
        row.setAttribute("title", `${module.name} — ${module.lineCount} lines`);
        row.createSpan({ cls: "sheet-vba-item-name", text: module.name });
        row.createSpan({
          cls: "sheet-vba-item-lines",
          text: module.lineCount ? `${module.lineCount} lines` : "no source",
        });
        row.onclick = () => {
          this.activeIndex = index;
          this.selectedLines = [];
          this.render();
        };
      }
    }

    const active = this.getActiveModule();
    this.setCode(active, active?.code ?? "");
  }

  private setCode(module: VbaModule | null, code: string): void {
    if (this.codeTitleEl) this.codeTitleEl.setText(module ? module.name : "");
    if (this.codeMetaEl) {
      this.codeMetaEl.setText(module ? `${module.lineCount} lines` : "");
    }
    this.copyBtnEl?.toggleClass("is-hidden", !module || !code);
    if (!this.codeEl) return;

    this.codeEl.empty();
    this.codeEl.parentElement?.scrollTo(0, 0);
    this.lineEls = [];
    if (!module) return;

    if (!code) {
      const note = module.type === "form" ? "(binary form)" : "(no source available)";
      this.codeEl.createSpan({ cls: "sheet-vba-code-empty", text: note });
      return;
    }

    // One span per line with a line-number gutter; text is inserted as text
    // nodes only, never as HTML.
    const lines = code.split("\n");
    if (lines.length > 1 && lines[lines.length - 1] === "") lines.pop();
    for (let i = 0; i < lines.length; i++) {
      const row = this.codeEl.createSpan({ cls: "sheet-vba-code-line" });
      const number = row.createSpan({ cls: "sheet-vba-ln", text: String(i + 1) });
      number.onclick = (e) => this.onLineNumberClick(i + 1, e);
      this.lineEls.push(row);
      row.createSpan({ cls: "sheet-vba-src", text: lines[i] });
    }
  }
}

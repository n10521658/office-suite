import { Notice } from "obsidian";
import { VbaModule, VbaModuleType, VbaProject } from "../../domain/spreadsheet";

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
  private onRequestClose: (() => void) | null = null;

  /** Build the drawer inside the spreadsheet view (hidden until opened). */
  mount(container: HTMLElement, onRequestClose: () => void): void {
    this.onRequestClose = onRequestClose;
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
    closeBtn.onclick = () => this.onRequestClose?.();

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

    const codePane = body.createDiv({ cls: "sheet-vba-code-pane" });
    this.codePaneEl = codePane;
    const codeHead = codePane.createDiv({ cls: "sheet-vba-code-head" });
    this.codeTitleEl = codeHead.createSpan({ cls: "sheet-vba-code-title", text: "" });
    this.codeMetaEl = codeHead.createSpan({ cls: "sheet-vba-code-meta", text: "" });
    this.copyBtnEl = codeHead.createEl("button", { cls: "sheet-vba-copy", text: "Copy" });
    this.copyBtnEl.setAttribute("aria-label", "Copy this VBA module");
    this.copyBtnEl.onclick = () => void this.copyActiveModule();

    const scroll = codePane.createDiv({ cls: "sheet-vba-code-scroll" });
    this.codeEl = scroll.createEl("pre", { cls: "sheet-vba-code" });

    this.render();
  }

  /** Replace the displayed project (called after a file is loaded). */
  setProject(project: VbaProject | null, macroEnabled: boolean): void {
    this.project = project;
    this.macroEnabled = macroEnabled;
    this.activeIndex = 0;
    if (this.panelEl) this.panelEl.dataset.macroEnabled = macroEnabled ? "true" : "false";
    this.render();
  }

  destroy(): void {
    this.panelEl?.remove();
    this.panelEl = null;
    this.listEl = null;
    this.codeEl = null;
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
      row.createSpan({ cls: "sheet-vba-ln", text: String(i + 1) });
      row.createSpan({ cls: "sheet-vba-src", text: lines[i] });
    }
  }
}

import {
  SheetData,
  CellCoord,
  CellRange,
  CellData,
  cellKey,
  coordToA1,
  evaluateSheetFormulas,
} from "../../domain/spreadsheet";

import { scrollToCenter } from "../common/scroll";

export interface SpreadsheetGridDelegate {
  onSelectionChange(activeCoord: CellCoord, range: CellRange): void;
  onCellEditFinished(row: number, col: number, rawValue: string): void;
  onColumnResized(colIdx: number, newWidth: number): void;
  onRowResized(rowIdx: number, newHeight: number): void;
  onUndo(): void;
  onRedo(): void;
  onCopy(): void;
  onPaste(): void | Promise<void>;
  onClear(): void;
  onToggleStyle(prop: "bold" | "italic" | "underline"): void;
}

/** Longer sheets keep only this many rows in the page, because every cell costs layout time. */
const MAX_RENDERED_ROWS = 1000;
/** Rows kept above the visible ones when the rendered rows move. */
const ROWS_ABOVE = 400;
const EDGE_PX = 1000;

export class SpreadsheetGrid {
  private container: HTMLElement | null = null;
  private sheetId: string | null = null;
  private firstRenderedRow = 0;
  private renderRowsFrom: (firstRow: number) => void = () => {};
  public tableEl: HTMLTableElement | null = null;

  public activeCell: CellCoord = { row: 0, col: 0 };
  public selectionRange: CellRange = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };
  /** Further ranges selected by a link such as "A1:B2,C3:D4". Cleared by any other selection. */
  private extraRanges: CellRange[] = [];
  public isSelecting = false;
  public isEditing = false;
  public readOnly = false;

  render(container: HTMLElement, sheet: SheetData, delegate: SpreadsheetGridDelegate): void {
    // Keep the same rows when the current sheet is drawn again, for example after an edit.
    const sameSheet = this.container === container && this.sheetId === sheet.id;
    this.container = container;
    this.sheetId = sheet.id;
    container.empty();

    evaluateSheetFormulas(sheet);

    const table = container.createEl("table", { cls: "sheet-table" });
    this.tableEl = table;

    // Header Row (A, B, C...)
    const thead = table.createEl("thead");
    const headerRow = thead.createEl("tr");

    // Top-left corner cell
    const cornerTh = headerRow.createEl("th", { cls: "sheet-corner-header" });
    cornerTh.onclick = () => {
      this.selectAll(sheet);
      delegate.onSelectionChange(this.activeCell, this.selectionRange);
    };

    for (let c = 0; c < sheet.colCount; c++) {
      const th = headerRow.createEl("th", { cls: "sheet-col-header" });
      th.setText(coordToA1(0, c).replace(/\d+/, ""));
      const width = sheet.colWidths[c] || 85;
      th.style.width = `${width}px`;

      // Col resize handle
      const resizer = th.createDiv({ cls: "sheet-col-resizer" });
      this.bindColResizer(resizer, c, sheet, delegate);
    }

    // Body Rows
    const tbody = table.createEl("tbody");
    this.renderRowsFrom = (firstRow) => {
      const start = Math.max(0, Math.min(firstRow, sheet.rowCount - MAX_RENDERED_ROWS));
      const end = Math.min(sheet.rowCount, start + MAX_RENDERED_ROWS);
      this.firstRenderedRow = start;
      tbody.empty();
      this.addSpacer(tbody, sheet, 0, start);
      for (let r = start; r < end; r++) this.renderRow(tbody, r, sheet, delegate);
      this.addSpacer(tbody, sheet, end, sheet.rowCount);
      this.updateSelectionHighlights();
    };
    this.renderRowsFrom(sameSheet ? this.firstRenderedRow : 0);
    container.onscroll = null;
    if (sheet.rowCount > MAX_RENDERED_ROWS) {
      container.onscroll = () => this.followScroll(sheet);
      // The container may still be scrolled from the sheet shown before.
      this.followScroll(sheet);
    }

    window.onmouseup = () => {
      this.isSelecting = false;
    };

    this.bindKeyboardEvents(container, sheet, delegate);
  }

  private renderRow(
    tbody: HTMLElement,
    r: number,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate
  ): void {
    const tr = tbody.createEl("tr");
    const rowHeight = sheet.rowHeights[r] || 24;
    tr.style.height = `${rowHeight}px`;

    // Row Number Header (1, 2, 3...)
    const rowTh = tr.createEl("th", { cls: "sheet-row-header" });
    rowTh.setText(String(r + 1));
    const rowResizer = rowTh.createDiv({ cls: "sheet-row-resizer" });
    this.bindRowResizer(rowResizer, r, sheet, delegate);

    for (let c = 0; c < sheet.colCount; c++) {
      const td = tr.createEl("td", { cls: "sheet-cell" });
      td.dataset.row = String(r);
      td.dataset.col = String(c);

      const width = sheet.colWidths[c] || 85;
      td.style.width = `${width}px`;

      this.applyCellStylesToDOM(td, sheet.cells[cellKey(r, c)]);
      this.renderCellContent(td, sheet.cells[cellKey(r, c)]);

      // Events
      td.onmousedown = (e) => {
        if (e.button !== 0) return;
        this.isSelecting = true;
        this.selectCell(r, c, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      };

      td.onmouseenter = () => {
        if (this.isSelecting) {
          this.expandSelectionTo(r, c);
          delegate.onSelectionChange(this.activeCell, this.selectionRange);
        }
      };

      td.ondblclick = () => {
        this.startInCellEdit(r, c, td, sheet, delegate);
      };
    }
  }

  /** Takes the place of the rows from `from` up to `to`, so the scrollbar matches the whole sheet. */
  private addSpacer(tbody: HTMLElement, sheet: SheetData, from: number, to: number): void {
    if (to <= from) return;
    let height = 0;
    for (let r = from; r < to; r++) height += sheet.rowHeights[r] || 24;
    tbody.createEl("tr").style.height = `${height}px`;
  }

  /** Draw other rows when scrolling nears the end of the rendered ones. */
  private followScroll(sheet: SheetData): void {
    if (this.isEditing || !this.container || !this.tableEl) return;
    const container = this.container;
    const headers = Array.from(this.tableEl.querySelectorAll<HTMLElement>("tbody .sheet-row-header"));
    if (!headers.length) return;
    const box = container.getBoundingClientRect();
    if (!box.height) return; // hidden, so there are no positions to compare
    const top = headers[0].getBoundingClientRect().top;
    const bottom = headers[headers.length - 1].getBoundingClientRect().bottom;
    const lastRow = this.firstRenderedRow + headers.length;
    const nearTop = this.firstRenderedRow > 0 && top > box.top - EDGE_PX;
    const nearBottom = lastRow < sheet.rowCount && bottom < box.bottom + EDGE_PX;
    if (!nearTop && !nearBottom) return;

    const rowTop = (row: number): number | undefined =>
      this.tableEl
        ?.querySelector(`td[data-row="${row}"]`)
        ?.getBoundingClientRect().top;

    // The first visible row, from the page when it is there and otherwise from the saved heights.
    let row = this.firstRenderedRow + headers.findIndex((h) => h.getBoundingClientRect().bottom > box.top);
    if (top > box.bottom || bottom < box.top) {
      let offset = container.scrollTop;
      for (row = 0; row < sheet.rowCount - 1 && offset > 0; row++) offset -= sheet.rowHeights[row] || 24;
    }

    const before = rowTop(row);
    const first = Math.max(0, Math.min(row - ROWS_ABOVE, sheet.rowCount - MAX_RENDERED_ROWS));
    if (first === this.firstRenderedRow) return;
    this.renderRowsFrom(first);
    const after = rowTop(row);
    // Rows can be taller than their saved height, so hold the visible row still.
    if (before !== undefined && after !== undefined) container.scrollTop += after - before;
  }

  renderCellContent(td: HTMLTableCellElement, cell?: CellData): void {
    if (!cell) {
      td.setText("");
      return;
    }
    if (cell.formatted !== undefined && cell.formatted !== null && cell.formatted !== "") {
      td.setText(String(cell.formatted));
    } else if (cell.value !== undefined && cell.value !== null && cell.value !== "") {
      td.setText(String(cell.value));
    } else if (cell.formula) {
      td.setText(String(cell.formula));
    } else {
      td.setText("");
    }
  }

  applyCellStylesToDOM(td: HTMLTableCellElement, cell?: CellData): void {
    if (!cell || !cell.style) return;
    const s = cell.style;
    const styles: Partial<CSSStyleDeclaration> = {};
    if (s.bold) styles.fontWeight = "bold";
    if (s.italic) styles.fontStyle = "italic";
    if (s.underline && s.strike) styles.textDecoration = "underline line-through";
    else if (s.underline) styles.textDecoration = "underline";
    else if (s.strike) styles.textDecoration = "line-through";
    if (s.color) styles.color = s.color;
    if (s.background) styles.backgroundColor = s.background;
    if (s.align) styles.textAlign = s.align;
    if (s.fontSize) styles.fontSize = `${s.fontSize}pt`;
    if (s.fontFamily) styles.fontFamily = s.fontFamily;
    if (s.borderTop) styles.borderTop = s.borderTop;
    if (s.borderBottom) styles.borderBottom = s.borderBottom;
    if (s.borderLeft) styles.borderLeft = s.borderLeft;
    if (s.borderRight) styles.borderRight = s.borderRight;
    td.setCssStyles(styles);
  }

  updateCellDOM(r: number, c: number, sheet: SheetData): void {
    if (!this.tableEl) return;
    const td = this.tableEl.querySelector(`td[data-row="${r}"][data-col="${c}"]`) as HTMLTableCellElement;
    if (td) {
      const cell = sheet.cells[cellKey(r, c)];
      this.renderCellContent(td, cell);
      this.applyCellStylesToDOM(td, cell);
    }
  }

  selectCell(row: number, col: number, sheet: SheetData, extend = false): void {
    row = Math.max(0, Math.min(sheet.rowCount - 1, row));
    col = Math.max(0, Math.min(sheet.colCount - 1, col));

    this.activeCell = { row, col };
    this.extraRanges = [];
    if (!extend) {
      this.selectionRange = { startRow: row, startCol: col, endRow: row, endCol: col };
    } else {
      this.selectionRange.endRow = row;
      this.selectionRange.endCol = col;
    }

    this.updateSelectionHighlights();
  }

  /** Every selected range with its corners in order. */
  getSelectedRanges(): CellRange[] {
    return [this.selectionRange, ...this.extraRanges].map((r) => ({
      startRow: Math.min(r.startRow, r.endRow),
      startCol: Math.min(r.startCol, r.endCol),
      endRow: Math.max(r.startRow, r.endRow),
      endCol: Math.max(r.startCol, r.endCol),
    }));
  }

  /** Select one or more ranges and scroll the first cell into view. */
  selectRanges(ranges: CellRange[]): void {
    if (!ranges.length) return;
    const [first, ...rest] = ranges;
    this.activeCell = { row: first.startRow, col: first.startCol };
    this.selectionRange = { ...first };
    this.extraRanges = rest;
    const last = this.firstRenderedRow + MAX_RENDERED_ROWS;
    if (first.startRow < this.firstRenderedRow || first.startRow >= last) {
      this.renderRowsFrom(first.startRow - ROWS_ABOVE);
    } else {
      this.updateSelectionHighlights();
    }
    scrollToCenter(
      this.container,
      this.tableEl?.querySelector(`td[data-row="${first.startRow}"][data-col="${first.startCol}"]`)
    );
  }

  clearExtraRanges(): void {
    this.extraRanges = [];
  }

  expandSelectionTo(row: number, col: number): void {
    this.extraRanges = [];
    this.selectionRange.endRow = row;
    this.selectionRange.endCol = col;
    this.updateSelectionHighlights();
  }

  selectAll(sheet: SheetData): void {
    this.extraRanges = [];
    this.selectionRange = {
      startRow: 0,
      startCol: 0,
      endRow: sheet.rowCount - 1,
      endCol: sheet.colCount - 1,
    };
    this.updateSelectionHighlights();
  }

  updateSelectionHighlights(): void {
    if (!this.tableEl) return;
    const ranges = this.getSelectedRanges();

    const cells = this.tableEl.querySelectorAll(".sheet-cell");
    cells.forEach((cell) => {
      const r = parseInt((cell as HTMLElement).dataset.row || "0", 10);
      const c = parseInt((cell as HTMLElement).dataset.col || "0", 10);

      const inRange = ranges.some(
        (range) => r >= range.startRow && r <= range.endRow && c >= range.startCol && c <= range.endCol
      );
      const isActive = r === this.activeCell.row && c === this.activeCell.col;

      cell.classList.toggle("sheet-cell-selected", inRange);
      cell.classList.toggle("sheet-cell-active", isActive);
    });
  }

  startInCellEdit(
    row: number,
    col: number,
    td: HTMLTableCellElement,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate,
    initialChar?: string
  ): void {
    if (this.readOnly) return;
    this.isEditing = true;
    const key = cellKey(row, col);
    const cell = sheet.cells[key];
    const initialText =
      initialChar !== undefined
        ? initialChar
        : cell?.formula || (cell?.value !== undefined && cell?.value !== null ? String(cell.value) : "");

    td.empty();
    const input = td.createEl("input", { type: "text", cls: "sheet-cell-editor", value: initialText });
    input.focus();
    if (initialChar === undefined) {
      input.select();
    } else {
      input.setSelectionRange(initialText.length, initialText.length);
    }

    const finishEdit = () => {
      if (!this.isEditing) return;
      this.isEditing = false;
      delegate.onCellEditFinished(row, col, input.value);
    };

    input.onblur = finishEdit;
    input.onkeydown = (e) => {
      e.stopPropagation();
      if (e.key === "Enter") {
        finishEdit();
        this.selectCell(row + 1, col, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Escape") {
        this.isEditing = false;
        this.render(this.container!, sheet, delegate);
      } else if (e.key === "Tab") {
        e.preventDefault();
        finishEdit();
        this.selectCell(row, col + 1, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      }
    };
  }

  private bindKeyboardEvents(
    container: HTMLElement,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate
  ): void {
    container.tabIndex = 0;
    container.onkeydown = (e) => {
      if (this.isEditing) return;

      if (e.key === "ArrowUp") {
        e.preventDefault();
        this.selectCell(this.activeCell.row - 1, this.activeCell.col, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowDown") {
        e.preventDefault();
        this.selectCell(this.activeCell.row + 1, this.activeCell.col, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowLeft") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, this.activeCell.col - 1, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowRight") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, this.activeCell.col + 1, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Tab") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, e.shiftKey ? this.activeCell.col - 1 : this.activeCell.col + 1, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Enter") {
        e.preventDefault();
        this.selectCell(
          e.shiftKey ? this.activeCell.row - 1 : this.activeCell.row + 1,
          this.activeCell.col,
          sheet
        );
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Delete" || e.key === "Backspace") {
        delegate.onClear();
      } else if (e.ctrlKey || e.metaKey) {
        if (e.key === "z" || e.key === "Z") {
          e.preventDefault();
          if (e.shiftKey) delegate.onRedo();
          else delegate.onUndo();
        } else if (e.key === "y" || e.key === "Y") {
          e.preventDefault();
          delegate.onRedo();
        } else if (e.key === "c" || e.key === "C") {
          delegate.onCopy();
        } else if (e.key === "v" || e.key === "V") {
          void delegate.onPaste();
        } else if (e.key === "b" || e.key === "B") {
          e.preventDefault();
          delegate.onToggleStyle("bold");
        } else if (e.key === "i" || e.key === "I") {
          e.preventDefault();
          delegate.onToggleStyle("italic");
        } else if (e.key === "u" || e.key === "U") {
          e.preventDefault();
          delegate.onToggleStyle("underline");
        }
      } else if (e.key === "F2") {
        e.preventDefault();
        const td = this.tableEl?.querySelector(
          `td[data-row="${this.activeCell.row}"][data-col="${this.activeCell.col}"]`
        ) as HTMLTableCellElement;
        if (td) {
          this.startInCellEdit(this.activeCell.row, this.activeCell.col, td, sheet, delegate);
        }
      } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        // Alphanumeric typing -> start edit with initial char
        e.preventDefault();
        const td = this.tableEl?.querySelector(
          `td[data-row="${this.activeCell.row}"][data-col="${this.activeCell.col}"]`
        ) as HTMLTableCellElement;
        if (td) {
          this.startInCellEdit(this.activeCell.row, this.activeCell.col, td, sheet, delegate, e.key);
        }
      }
    };
  }

  private bindColResizer(
    resizer: HTMLElement,
    colIdx: number,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate
  ): void {
    resizer.onmousedown = (e) => {
      if (this.readOnly) return;
      e.preventDefault();
      e.stopPropagation();
      const startX = e.clientX;
      const startWidth = sheet.colWidths[colIdx] || 85;

      const onMouseMove = (moveEv: MouseEvent) => {
        const newWidth = Math.max(30, startWidth + (moveEv.clientX - startX));
        sheet.colWidths[colIdx] = newWidth;
        this.render(this.container!, sheet, delegate);
      };

      const onMouseUp = () => {
        document.removeEventListener("mousemove", onMouseMove);
        document.removeEventListener("mouseup", onMouseUp);
        delegate.onColumnResized(colIdx, sheet.colWidths[colIdx]);
      };

      document.addEventListener("mousemove", onMouseMove);
      document.addEventListener("mouseup", onMouseUp);
    };
  }

  private bindRowResizer(
    resizer: HTMLElement,
    rowIdx: number,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate
  ): void {
    resizer.onmousedown = (e) => {
      if (this.readOnly) return;
      e.preventDefault();
      e.stopPropagation();
      const startY = e.clientY;
      const startHeight = sheet.rowHeights[rowIdx] || 24;

      const onMouseMove = (moveEv: MouseEvent) => {
        const newHeight = Math.max(18, startHeight + (moveEv.clientY - startY));
        sheet.rowHeights[rowIdx] = newHeight;
        this.render(this.container!, sheet, delegate);
      };

      const onMouseUp = () => {
        document.removeEventListener("mousemove", onMouseMove);
        document.removeEventListener("mouseup", onMouseUp);
        delegate.onRowResized(rowIdx, sheet.rowHeights[rowIdx]);
      };

      document.addEventListener("mousemove", onMouseMove);
      document.addEventListener("mouseup", onMouseUp);
    };
  }
}

/**
 * A browser view of the FakeWorkbook that looks and behaves like an Excel sheet: column and row
 * headers, formats, merges, table styles, native-looking checkboxes, dropdown arrows on list
 * validation, IMAGE() cells, charts (as SVG), a name box and a formula bar, sheet tabs.
 *
 * You click, type, pick from dropdowns and toggle checkboxes as in Excel; the fake fires the same
 * events Excel would, so the renderer cannot tell the difference.
 */
import type { FakeWorkbook } from "../fake/fake-workbook";
import { cellAddress, colName, inRange, parseCell, parseRange, type RangeRef } from "../sheet/address";
import type { SheetContent } from "../sheet/model";
import type { BorderEdge, CellSpec, CellValue } from "../sheet/types";
import { chartSvg } from "./chart-svg";

const DEFAULT_W = 64;
const DEFAULT_H = 20;
const pt = (size: number) => (size * 4) / 3;

const TABLE_STYLES: Record<string, { head: string; band: string; line: string }> = {
  TableStyleMedium2: { head: "#4472C4", band: "#D9E1F2", line: "#8EA9DB" },
  TableStyleMedium7: { head: "#70AD47", band: "#E2EFDA", line: "#A9D08E" },
};

const esc = (s: string) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** A value as Excel shows it with a few number formats. */
export function displayValue(value: CellValue | undefined, numberFormat?: string): string {
  if (value === null || value === undefined) return "";
  if (numberFormat?.startsWith(";;;")) return typeof value === "string" && value ? (/"(.*)"/.exec(numberFormat)?.[1] ?? "") : "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") {
    if (numberFormat === "#,##0") return Math.round(value).toLocaleString("en-US");
    if (numberFormat === "#,##0.00") return value.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    if (numberFormat === "yyyy-mm-dd") return new Date(Math.round((value - 25569) * 86400000)).toISOString().slice(0, 10);
    return Number.isInteger(value) ? String(value) : String(+value.toPrecision(10));
  }
  return value;
}

/** Typed text as Excel stores it: numbers, TRUE/FALSE, or text. */
export function parseTypedText(text: string): CellValue {
  const t = text.trim();
  if (t === "") return "";
  if (/^-?\d+(\.\d+)?$/.test(t)) return Number(t);
  if (/^(true|false)$/i.test(t)) return t.toUpperCase() === "TRUE";
  return text;
}

export class GridView {
  sheetName: string;
  private prevValues = new Map<string, unknown>();
  private colX: number[] = [];
  private rowY: number[] = [];
  private editing: { address: string; input: HTMLInputElement } | null = null;
  private frame = 0;
  readonly el: HTMLElement;
  private scroller!: HTMLElement;
  private layer!: HTMLElement;
  private colHead!: HTMLElement;
  private rowHead!: HTMLElement;
  private nameBox!: HTMLElement;
  private formula!: HTMLElement;
  private tabs!: HTMLElement;
  private popup: HTMLElement | null = null;
  /** Flash cells whose value changed (shows streaming writes). */
  flash = true;

  constructor(
    root: HTMLElement,
    private wb: FakeWorkbook,
    private onMessage: (text: string) => void = () => {},
  ) {
    this.sheetName = wb.activeSheet ?? "";
    this.el = root;
    root.classList.add("wb");
    root.innerHTML = `
      <div class="wb-bar"><div class="wb-name" data-testid="name-box"></div><div class="wb-fx">fx</div><div class="wb-formula" data-testid="formula-bar"></div></div>
      <div class="wb-scroll" tabindex="0" data-testid="grid">
        <div class="wb-colhead"><div class="wb-corner"></div><div class="wb-colcells"></div></div>
        <div class="wb-body"><div class="wb-rowhead"></div><div class="wb-layer"></div></div>
      </div>
      <div class="wb-tabs" data-testid="sheet-tabs"></div>`;
    this.scroller = root.querySelector(".wb-scroll")!;
    this.layer = root.querySelector(".wb-layer")!;
    this.colHead = root.querySelector(".wb-colcells")!;
    this.rowHead = root.querySelector(".wb-rowhead")!;
    this.nameBox = root.querySelector(".wb-name")!;
    this.formula = root.querySelector(".wb-formula")!;
    this.tabs = root.querySelector(".wb-tabs")!;
    wb.onChange(() => this.schedule());
    this.layer.addEventListener("mousedown", (e) => this.onMouseDown(e));
    this.layer.addEventListener("dblclick", (e) => this.onDoubleClick(e));
    this.scroller.addEventListener("keydown", (e) => this.onKey(e));
    this.tabs.addEventListener("click", (e) => {
      const name = (e.target as HTMLElement).closest<HTMLElement>("[data-sheet]")?.dataset.sheet;
      if (name) {
        this.sheetName = name;
        this.draw();
      }
    });
    this.schedule();
  }

  schedule(): void {
    if (this.frame) return;
    this.frame = requestAnimationFrame(() => {
      this.frame = 0;
      this.draw();
    });
  }

  private followed: string | null = null;

  private get sheet(): SheetContent | undefined {
    // Follow the workbook's active sheet when it changes (the add-in activates its UI sheet).
    if (this.wb.activeSheet !== this.followed) {
      this.followed = this.wb.activeSheet;
      this.sheetName = this.wb.activeSheet ?? "";
    }
    if (!this.sheetName || !this.wb.sheets.has(this.sheetName)) this.sheetName = this.wb.activeSheet ?? "";
    return this.wb.sheets.get(this.sheetName);
  }

  // ─── Geometry ───

  private measure(sheet: SheetContent): { cols: number; rows: number } {
    let maxCol = 0;
    let maxRow = 0;
    const grow = (r: RangeRef) => {
      maxCol = Math.max(maxCol, r.col2);
      maxRow = Math.max(maxRow, r.row2);
    };
    for (const a of sheet.cells.keys()) grow(parseRange(a));
    for (const c of sheet.charts.values()) grow(parseRange(c.anchor));
    for (const t of sheet.tables.values()) grow(parseRange(t.range));
    const cols = Math.max(maxCol + 3, 16);
    const rows = Math.max(maxRow + 6, 36);
    this.colX = [0];
    for (let c = 0; c < cols; c++) this.colX.push(this.colX[c] + (sheet.colWidths.get(c) ?? DEFAULT_W));
    this.rowY = [0];
    for (let r = 0; r < rows; r++) this.rowY.push(this.rowY[r] + (sheet.rowHeights.get(r) ?? DEFAULT_H));
    return { cols, rows };
  }

  private rect(r: RangeRef) {
    return {
      x: this.colX[r.col] ?? 0,
      y: this.rowY[r.row] ?? 0,
      w: (this.colX[r.col2 + 1] ?? this.colX.at(-1)!) - (this.colX[r.col] ?? 0),
      h: (this.rowY[r.row2 + 1] ?? this.rowY.at(-1)!) - (this.rowY[r.row] ?? 0),
    };
  }

  private cellAt(x: number, y: number): { col: number; row: number } | null {
    const col = this.colX.findIndex((cx, i) => i > 0 && x < cx) - 1;
    const row = this.rowY.findIndex((ry, i) => i > 0 && y < ry) - 1;
    return col < 0 || row < 0 ? null : { col, row };
  }

  private mergeOf(sheet: SheetContent, col: number, row: number): RangeRef {
    for (const m of sheet.merges) {
      const r = parseRange(m);
      if (inRange({ col, row }, r)) return r;
    }
    return { col, row, col2: col, row2: row };
  }

  // ─── Drawing ───

  draw(): void {
    const sheet = this.sheet;
    this.drawTabs();
    if (!sheet) {
      this.layer.innerHTML = "";
      return;
    }
    const { cols, rows } = this.measure(sheet);
    const width = this.colX[cols];
    const height = this.rowY[rows];
    const html: string[] = [];

    if (sheet.gridlines) {
      for (let c = 1; c <= cols; c++) html.push(`<div class="gl v" style="left:${this.colX[c] - 1}px;height:${height}px"></div>`);
      for (let r = 1; r <= rows; r++) html.push(`<div class="gl h" style="top:${this.rowY[r] - 1}px;width:${width}px"></div>`);
    }

    // Table styles under the cells' own formats.
    const tableFormat = new Map<string, { fill?: string; color?: string; bold?: boolean; head?: boolean; line?: string }>();
    for (const t of sheet.tables.values()) {
      const r = parseRange(t.range);
      const style = TABLE_STYLES[t.style] ?? TABLE_STYLES.TableStyleMedium2;
      for (let row = r.row; row <= r.row2; row++) {
        for (let col = r.col; col <= r.col2; col++) {
          const head = row === r.row;
          tableFormat.set(cellAddress(col, row), {
            fill: head ? style.head : (row - r.row) % 2 === 1 ? style.band : "#FFFFFF",
            color: head ? "#FFFFFF" : undefined,
            bold: head,
            head,
            line: style.line,
          });
        }
      }
    }

    const covered = new Set<string>();
    for (const m of sheet.merges) {
      const r = parseRange(m);
      for (let row = r.row; row <= r.row2; row++) {
        for (let col = r.col; col <= r.col2; col++) if (row !== r.row || col !== r.col) covered.add(cellAddress(col, row));
      }
    }

    // Backgrounds and borders, cell by cell.
    const addresses = new Set([...sheet.cells.keys(), ...tableFormat.keys()]);
    for (const address of addresses) {
      const spec = sheet.cells.get(address);
      const tf = tableFormat.get(address);
      const f = spec?.format;
      const fill = f?.fill ?? tf?.fill;
      const borders = f?.borders;
      if (!fill && !borders && !tf) continue;
      const { col, row } = parseCell(address);
      const box = this.rect({ col, row, col2: col, row2: row });
      const css = [`left:${box.x}px;top:${box.y}px;width:${box.w}px;height:${box.h}px`];
      if (fill) css.push(`background:${fill}`);
      const edge = (side: string, b?: BorderEdge) =>
        b ? css.push(`border-${side}:${b.weight === "Thick" ? 3 : b.weight === "Medium" ? 2 : 1}px ${b.style === "Dash" ? "dashed" : b.style === "Dot" ? "dotted" : "solid"} ${b.color}`) : 0;
      edge("top", borders?.top);
      edge("bottom", borders?.bottom ?? (tf?.head ? { color: tf.line! } : undefined));
      edge("left", borders?.left);
      edge("right", borders?.right);
      html.push(`<div class="bg" style="${css.join(";")}"></div>`);
    }

    // Values.
    const changed = new Set<string>();
    for (const [address, spec] of sheet.cells) {
      if (covered.has(address)) continue;
      const shown = spec.formula ?? spec.value;
      if (this.prevValues.has(address) ? this.prevValues.get(address) !== shown : shown != null && shown !== "") changed.add(address);
      this.prevValues.set(address, shown);
      html.push(this.valueHtml(sheet, address, spec, tableFormat.get(address), changed.has(address)));
    }
    for (const address of [...this.prevValues.keys()]) if (!sheet.cells.has(address)) this.prevValues.delete(address);

    for (const [range, v] of sheet.validations) {
      if (v.rule.kind !== "list") continue;
      const r = this.rect(this.mergeOf(sheet, parseRange(range).col, parseRange(range).row));
      html.push(`<div class="dd" data-dd="${range}" style="left:${r.x + r.w - 17}px;top:${r.y + (r.h - 16) / 2}px"></div>`);
    }

    for (const [name, chart] of sheet.charts) {
      const r = this.rect(parseRange(chart.anchor));
      html.push(`<div class="chart" data-chart="${esc(name)}" style="left:${r.x + 2}px;top:${r.y + 2}px;width:${r.w - 4}px;height:${r.h - 4}px">${chartSvg(chart, r.w - 6, r.h - 6)}</div>`);
    }

    const sel = this.wb.selection;
    if (sel && sel.sheet === this.sheetName) {
      const c = parseCell(sel.address);
      const r = this.rect(this.mergeOf(sheet, c.col, c.row));
      html.push(`<div class="sel" style="left:${r.x - 1}px;top:${r.y - 1}px;width:${r.w - 1}px;height:${r.h - 1}px"></div>`);
    }

    this.layer.style.width = `${width}px`;
    this.layer.style.height = `${height}px`;
    this.layer.innerHTML = html.join("");
    if (this.editing) this.layer.append(this.editing.input);
    if (this.popup) this.layer.append(this.popup);

    this.colHead.style.width = `${width}px`;
    this.colHead.innerHTML = Array.from({ length: cols }, (_, c) =>
      `<div style="left:${this.colX[c]}px;width:${this.colX[c + 1] - this.colX[c]}px"${sel && parseCell(sel.address).col === c && sel.sheet === this.sheetName ? ' class="on"' : ""}>${colName(c)}</div>`,
    ).join("");
    this.rowHead.style.height = `${height}px`;
    this.rowHead.innerHTML = Array.from({ length: rows }, (_, r) =>
      `<div style="top:${this.rowY[r]}px;height:${this.rowY[r + 1] - this.rowY[r]}px"${sel && parseCell(sel.address).row === r && sel.sheet === this.sheetName ? ' class="on"' : ""}>${r + 1}</div>`,
    ).join("");
    this.drawBar();
  }

  private valueHtml(sheet: SheetContent, address: string, spec: CellSpec, tf: { color?: string; bold?: boolean } | undefined, changed: boolean): string {
    const { col, row } = parseCell(address);
    const merge = this.mergeOf(sheet, col, row);
    const f = spec.format ?? {};
    let box = this.rect(merge);
    const value = spec.value;
    const image = /^=IMAGE\("((?:[^"]|"")*)"/i.exec(spec.formula ?? "");
    const testid = `data-cell="${address}"`;
    if (image) {
      return `<div class="img" ${testid} style="left:${box.x}px;top:${box.y}px;width:${box.w}px;height:${box.h}px"><img src="${esc(image[1].replace(/""/g, '"'))}" alt="${esc(String(value ?? ""))}"></div>`;
    }
    if (typeof value === "boolean" && this.wb.hasCheckbox(sheet, address)) {
      return `<div class="cb${value ? " on" : ""}" ${testid} data-checkbox="${address}" style="left:${box.x + (box.w - 15) / 2}px;top:${box.y + (box.h - 15) / 2}px;${f.color ? `--cb:${f.color}` : ""}"></div>`;
    }
    const text = displayValue(value, f.numberFormat);
    if (!text) return "";
    const numeric = typeof value === "number";
    const align = f.hAlign ?? (numeric ? "Right" : typeof value === "boolean" ? "Center" : "Left");
    // Unwrapped left-aligned text runs over empty cells to its right, as in Excel.
    if (!f.wrap && align === "Left" && merge.col === merge.col2 && merge.row === merge.row2) {
      let end = col;
      while (end + 1 < this.colX.length - 1 && !hasValue(sheet.cells.get(cellAddress(end + 1, row))) && !this.isCovered(sheet, end + 1, row)) end++;
      box = { ...box, w: this.colX[end + 1] - box.x };
    }
    const css = [
      `left:${box.x}px`,
      `top:${box.y}px`,
      `width:${box.w}px`,
      `height:${box.h}px`,
      `justify-content:${align === "Right" ? "flex-end" : align === "Center" ? "center" : "flex-start"}`,
      `align-items:${f.vAlign === "Top" ? "flex-start" : f.vAlign === "Center" ? "center" : "flex-end"}`,
      `text-align:${align.toLowerCase()}`,
      `font-size:${pt(f.size ?? 11)}px`,
    ];
    const color = f.color ?? tf?.color ?? (spec.link ? "#0563C1" : undefined);
    if (color) css.push(`color:${color}`);
    if (f.bold ?? tf?.bold) css.push("font-weight:700");
    if (f.italic) css.push("font-style:italic");
    const deco = [f.underline || spec.link ? "underline" : "", f.strike ? "line-through" : ""].filter(Boolean).join(" ");
    if (deco) css.push(`text-decoration:${deco}`);
    if (f.font) css.push(`font-family:${f.font === "Consolas" ? "Consolas, 'IBM Plex Mono', monospace" : f.font}`);
    if (f.indent) css.push(`padding-left:${3 + f.indent * 9}px`);
    const cls = `v${f.wrap ? " wrap" : ""}${changed && this.flash ? " flash" : ""}`;
    return `<div class="${cls}" ${testid} style="${css.join(";")}"><span>${esc(text)}</span></div>`;
  }

  private isCovered(sheet: SheetContent, col: number, row: number): boolean {
    const m = this.mergeOf(sheet, col, row);
    return m.col !== m.col2 || m.row !== m.row2;
  }

  private drawTabs(): void {
    this.tabs.innerHTML = [...this.wb.sheets.entries()]
      .map(([name, s]) => `<button data-sheet="${esc(name)}" class="${name === this.sheetName ? "on" : ""}" style="${s.tabColor ? `--tab:${s.tabColor}` : ""}">${esc(name)}</button>`)
      .join("");
  }

  private drawBar(): void {
    const sel = this.wb.selection;
    const sheet = this.sheet;
    if (!sel || !sheet || sel.sheet !== this.sheetName) {
      this.nameBox.textContent = "";
      this.formula.textContent = "";
      return;
    }
    const named = [...this.wb.names.keys()].find((n) => {
      const at = this.wb.resolveName(n);
      return at?.sheet === sel.sheet && at.address === sel.address;
    });
    this.nameBox.textContent = named ?? sel.address;
    const spec = sheet.cells.get(sel.address);
    this.formula.textContent = spec?.formula ?? displayValue(spec?.value ?? null);
  }

  // ─── Interaction ───

  private point(e: MouseEvent) {
    const r = this.layer.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  }

  private onMouseDown(e: MouseEvent): void {
    const target = e.target as HTMLElement;
    if (target.closest(".wb-editor")) return;
    this.closePopup();
    const sheet = this.sheet;
    if (!sheet) return;
    const dd = target.closest<HTMLElement>("[data-dd]");
    if (dd) {
      e.preventDefault();
      this.openDropdown(dd.dataset.dd!);
      return;
    }
    const { x, y } = this.point(e);
    const cell = this.cellAt(x, y);
    if (!cell) return;
    this.commitEdit();
    const m = this.mergeOf(sheet, cell.col, cell.row);
    const address = cellAddress(m.col, m.row);
    this.scroller.focus();
    this.wb.click(address, this.sheetName);
    if (target.closest("[data-checkbox]")) this.wb.toggle(address, this.sheetName);
    this.draw();
  }

  private onDoubleClick(e: MouseEvent): void {
    const sel = this.wb.selection;
    if (!sel || (e.target as HTMLElement).closest("[data-checkbox]")) return;
    const spec = this.sheet?.cells.get(sel.address);
    this.startEdit(sel.address, spec?.formula ?? displayValue(spec?.value ?? null));
  }

  private onKey(e: KeyboardEvent): void {
    if (this.editing) return;
    const sel = this.wb.selection;
    const sheet = this.sheet;
    if (!sel || !sheet) return;
    const c = parseCell(sel.address);
    const move = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0], Tab: [1, 0] }[e.key];
    if (move) {
      e.preventDefault();
      const m = this.mergeOf(sheet, c.col, c.row);
      const col = Math.max(0, move[0] > 0 ? m.col2 + 1 : c.col + move[0]);
      const row = Math.max(0, move[1] > 0 ? m.row2 + 1 : c.row + move[1]);
      const n = this.mergeOf(sheet, col, row);
      // Keyboard moves select; they never press a button cell.
      this.wb.move(cellAddress(n.col, n.row), this.sheetName);
      this.draw();
    } else if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      const spec = sheet.cells.get(sel.address);
      this.startEdit(sel.address, displayValue(spec?.value ?? null));
    } else if (e.key === "Delete" || e.key === "Backspace") {
      this.commit(sel.address, "");
    } else if (e.key === " " && this.wb.hasCheckbox(sheet, sel.address)) {
      e.preventDefault();
      this.wb.toggle(sel.address, this.sheetName);
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      this.startEdit(sel.address, e.key);
    }
  }

  startEdit(address: string, initial: string): void {
    const sheet = this.sheet;
    if (!sheet) return;
    const c = parseCell(address);
    const r = this.rect(this.mergeOf(sheet, c.col, c.row));
    const input = document.createElement("input");
    input.className = "wb-editor";
    input.value = initial;
    input.setAttribute("data-testid", "cell-editor");
    Object.assign(input.style, { left: `${r.x}px`, top: `${r.y}px`, width: `${Math.max(r.w, 90)}px`, height: `${r.h}px` });
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === "Tab") {
        e.preventDefault();
        this.commitEdit();
        this.scroller.focus();
      } else if (e.key === "Escape") {
        this.editing = null;
        input.remove();
        this.scroller.focus();
      }
    });
    input.addEventListener("blur", () => this.commitEdit());
    this.editing = { address, input };
    this.layer.append(input);
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);
  }

  private commitEdit(): void {
    const editing = this.editing;
    if (!editing) return;
    this.editing = null;
    editing.input.remove();
    this.commit(editing.address, editing.input.value);
  }

  /** Type a value into a cell, as a user would (tests and the demo script call this too). */
  commit(address: string, text: string | CellValue): void {
    const value = typeof text === "string" ? parseTypedText(text) : text;
    const ok = this.wb.edit(address, value, this.sheetName);
    if (!ok) {
      const v = this.sheet ? this.wb.validationAt(this.sheet, address) : undefined;
      this.onMessage(v?.error ?? "This value doesn't match the data validation restrictions defined for this cell.");
    }
    this.draw();
  }

  private openDropdown(range: string): void {
    const sheet = this.sheet;
    const v = sheet?.validations.get(range);
    if (!sheet || !v || v.rule.kind !== "list") return;
    const c = parseRange(range);
    const address = cellAddress(c.col, c.row);
    this.wb.click(address, this.sheetName);
    const r = this.rect(this.mergeOf(sheet, c.col, c.row));
    const popup = document.createElement("div");
    popup.className = "wb-popup";
    popup.setAttribute("data-testid", "dropdown");
    Object.assign(popup.style, { left: `${r.x}px`, top: `${r.y + r.h}px`, minWidth: `${r.w}px` });
    for (const item of v.rule.items) {
      const b = document.createElement("button");
      b.textContent = item;
      b.addEventListener("mousedown", (e) => {
        e.preventDefault();
        e.stopPropagation();
        this.closePopup();
        this.commit(address, item);
      });
      popup.append(b);
    }
    this.popup = popup;
    this.draw();
  }

  private closePopup(): void {
    this.popup?.remove();
    this.popup = null;
  }

  /** Pick a dropdown item by its text (tests and the demo script). */
  pick(address: string, item: string): void {
    this.wb.click(address, this.sheetName);
    this.commit(address, item);
  }

  /**
   * Scroll a cell into view and return its box in page coordinates, so a test or the demo
   * recorder can move the real mouse there.
   */
  cellBox(address: string): { x: number; y: number; width: number; height: number } {
    const sheet = this.sheet;
    const c = parseCell(address);
    const r = sheet ? this.rect(this.mergeOf(sheet, c.col, c.row)) : { x: 0, y: 0, w: 0, h: 0 };
    const view = this.scroller.getBoundingClientRect();
    const top = r.y - this.scroller.scrollTop + 22;
    if (top < 22 || top + r.h > view.height - 10) this.scroller.scrollTop = Math.max(0, r.y - view.height / 3);
    const left = r.x - this.scroller.scrollLeft + 40;
    if (left < 40 || left + r.w > view.width - 10) this.scroller.scrollLeft = Math.max(0, r.x - 60);
    const layer = this.layer.getBoundingClientRect();
    return { x: layer.left + r.x, y: layer.top + r.y, width: r.w, height: r.h };
  }

  /** The workbook name or address of a cell holding `text` (first match). */
  find(text: string): string | null {
    return this.wb.find(text, this.sheetName);
  }
}

const hasValue = (spec: CellSpec | undefined) => spec?.value != null && spec.value !== "";

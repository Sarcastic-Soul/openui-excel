/**
 * SheetRenderer: OpenUI Lang in, a live worksheet out.
 *
 *   const renderer = new SheetRenderer({ port: new OfficeWorkbook() });
 *   for await (const chunk of stream) renderer.update(text += chunk, true);
 *   renderer.update(text, false);
 *
 * The language (parsing, streaming, state, expressions, @functions, actions, Query/Mutation) is
 * lang-core's renderer runtime, driven as its headless reference driver does: render, then mount
 * or commit, and render again on every store or query notification.
 *
 * Each render paints the evaluated tree into a WorkbookModel (see canvas.ts and components/),
 * diffs it with what is already in the workbook, and sends only the difference to the port as
 * one batch. Renders that arrive while a batch is in flight are coalesced: the next batch draws
 * the latest tree. Edits to input cells and clicks on button cells come back from the port and go
 * into the runtime the same way react-lang's inputs and buttons do.
 */
import type { ActionEvent, ElementNode, Library, OpenUIError } from "@openuidev/lang-core";
import { isElementNode } from "@openuidev/lang-core";
import {
  createFieldValidator,
  createRendererRuntime,
  type FieldErrors,
  type RendererRuntime,
  type RendererTree,
  type RendererView,
  type ToolProviderInput,
} from "@openuidev/lang-core/runtime";
import { cellValue } from "../components/util";
import { cellAddress, inRange, parseCell, parseRange } from "../sheet/address";
import { excelCoerces, MAX_CELL_TEXT } from "../sheet/coercion";
import { markUnknown, withPlaceholder } from "./placeholders";
import { toExcelFormula, type StateCell } from "../formulas/translate";
import { excelLibrary } from "../library";
import { diffModels, type WorkbookModel } from "../sheet/model";
import type { CellEdit, CellSelection, CellValue, SheetOp, WorkbookPort } from "../sheet/types";
import { Canvas, newDataBands, type Clickable, type Control, type DataBands } from "./canvas";
import { PaintScope, type RenderMemory, type RenderPass } from "./scope";
import { paintStatePanel } from "./state-panel";
import { theme } from "./theme";

export interface SheetRendererOptions {
  port: WorkbookPort;
  /** Defaults to the standard OpenUI library with sheet painters. */
  library?: Library<any, any>;
  toolProvider?: ToolProviderInput;
  /** Restored state: `$`-keys for bindings, other keys for forms. */
  initialState?: Record<string, unknown>;
  onAction?: (event: ActionEvent) => void;
  onError?: (errors: OpenUIError[]) => void;
  onStateUpdate?: (state: Record<string, unknown>) => void;
  /** After each batch reaches the workbook. */
  onApplied?: (info: { ops: SheetOp[]; batch: number }) => void;
  /** Write Excel formulas for expressions that have one (default true). */
  formulas?: boolean;
  /** Show the `$variable` panel beside the UI (default true). */
  statePanel?: boolean;
  sheetName?: string;
  dataSheetName?: string;
  /**
   * Draw unknown components as [Name] and keep their children (default: on for the built-in
   * library, off for a custom one). Off, the runtime
   * sees the text as written and drops them, as the spec's reference renderer does.
   */
  placeholders?: boolean;
  /** Clicks on the same button within this many ms count once (default 250; tests use 0). */
  clickDebounceMs?: number;
}

export const DEFAULT_SHEET = "OpenUI";
export const DEFAULT_DATA_SHEET = "OpenUI Data";

export class SheetRenderer {
  readonly runtime: RendererRuntime;
  readonly sheetName: string;
  readonly dataSheetName: string;
  private readonly port: WorkbookPort;
  private readonly library: Library<any, any>;
  private response: string | null = null;
  private streaming = false;
  private out: { view: RendererView; tree: RendererTree } | null = null;
  private mounted = false;
  private disposed = false;
  /** What the workbook holds now (the last applied model). */
  private applied: WorkbookModel | null = null;
  private controls = new Map<string, Control>();
  private clickables = new Map<string, Clickable>();
  private readonly memory: RenderMemory = { local: new Map(), validators: new Map(), timers: new Map() };
  private readonly bands: DataBands = newDataBands();
  private stateCol = 0;
  private dirty = false;
  private flushing: Promise<void> | null = null;
  private renderQueued = false;
  private readonly known: Set<string>;
  private readonly placeholders: boolean;
  private runtimeErrors: OpenUIError[] = [];
  private unknownErrors: OpenUIError[] = [];
  private unknownKey = "[]";
  private errorOwners = new Map<string, object>();
  private erroredKeys = new Set<string>();
  private formErrors = new Map<string, FieldErrors>();
  private unsubscribe: (() => void)[] = [];
  batches = 0;

  constructor(private readonly options: SheetRendererOptions) {
    this.port = options.port;
    const library = options.library ?? excelLibrary;
    this.known = new Set(Object.keys(library.components));
    // Unknown components become [Name] placeholders instead of vanishing (see placeholders.ts).
    this.placeholders = options.placeholders ?? !options.library;
    this.library = this.placeholders ? withPlaceholder(library) : library;
    this.sheetName = options.sheetName ?? DEFAULT_SHEET;
    this.dataSheetName = options.dataSheetName ?? DEFAULT_DATA_SHEET;
    this.runtime = createRendererRuntime({
      library: this.library,
      initialState: () => this.options.initialState,
      toolProvider: () => this.options.toolProvider,
      callbacks: () => ({
        onAction: (event) => this.options.onAction?.(event),
        onError: (errors) => {
          this.runtimeErrors = errors;
          this.options.onError?.([...errors, ...this.unknownErrors]);
        },
        onStateUpdate: (state) => this.options.onStateUpdate?.(state),
      }),
    });
    this.unsubscribe.push(
      this.runtime.subscribe(() => this.queueRender()),
      this.port.onEdit((edits) => this.handleEdits(edits)),
      this.port.onClick
        ? this.port.onClick((at) => this.handleClick(at, false))
        : this.port.onSelect((at) => this.handleClick(at, true)),
    );
  }

  /** New response text (the whole text so far). `isStreaming` false ends the stream. */
  update(response: string | null, isStreaming: boolean): void {
    if (this.disposed) return;
    this.response = response;
    this.streaming = isStreaming;
    this.render();
  }

  /** Resolves once the workbook shows the latest render. */
  async settled(): Promise<void> {
    for (let i = 0; i < 50; i++) {
      await Promise.resolve();
      if (this.flushing) await this.flushing;
      else if (!this.renderQueued && !this.dirty) {
        await new Promise((r) => setTimeout(r, 0));
        if (!this.flushing && !this.renderQueued && !this.dirty) return;
      }
    }
  }

  get view(): RendererView | null {
    return this.out?.view ?? null;
  }

  get tree(): RendererTree | null {
    return this.out?.tree ?? null;
  }

  /** lang-core's parse result of the last render (meta: errors, unresolved, orphans, incomplete). */
  get parseResult() {
    return this.runtime.getParseResult();
  }

  /** The input cell and button cell maps of the last render (tests and the task pane read them). */
  get cells(): { controls: ReadonlyMap<string, Control>; clickables: ReadonlyMap<string, Clickable> } {
    return { controls: this.controls, clickables: this.clickables };
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    for (const stop of this.unsubscribe) stop();
    for (const t of this.memory.timers.values()) clearTimeout(t);
    this.runtime.unmount();
  }

  // ─── Runtime driving (lang-core's headless reference driver) ───

  private render(): void {
    const rt = this.runtime;
    const text = this.response === null || !this.placeholders ? this.response : markUnknown(this.response, this.known);
    rt.render(text, this.streaming);
    if (!this.mounted) {
      this.mounted = true;
      rt.mount();
    } else {
      rt.commit();
    }
    this.out = rt.render(text, this.streaming);
    this.reportUnknown(text);
    this.requestFlush();
  }

  /**
   * Problems lang-core does not report as errors, reported with them once the stream ends:
   * unknown components (the runtime sees placeholders) and unresolved references (dropped
   * silently otherwise).
   */
  private reportUnknown(text: string | null): void {
    const names = new Set<string>();
    if (!this.streaming && text !== this.response && text !== null) {
      for (const m of text.matchAll(/UnknownComponent\("([A-Za-z0-9_]+)"/g)) names.add(m[1]);
    }
    const unresolved = this.streaming ? [] : (this.runtime.getParseResult()?.meta.unresolved ?? []);
    const errors = [
      ...[...names].map(
        (component): OpenUIError => ({
          source: "parser",
          code: "unknown-component",
          component,
          message: `Unknown component "${component}", drawn as [${component}]`,
        }),
      ),
      ...unresolved.map(
        (ref): OpenUIError => ({
          source: "parser",
          code: "unresolved-reference" as OpenUIError["code"],
          message: `Unresolved reference "${ref}": nothing defines it, so what uses it was left out`,
        }),
      ),
    ];
    const key = JSON.stringify(errors);
    if (key === this.unknownKey) return;
    this.unknownKey = key;
    this.unknownErrors = errors;
    this.options.onError?.([...this.runtimeErrors, ...errors]);
  }

  private queueRender(): void {
    if (this.renderQueued || this.disposed) return;
    this.renderQueued = true;
    queueMicrotask(() => {
      this.renderQueued = false;
      if (!this.disposed && this.response !== null) this.render();
    });
  }

  // ─── Paint, diff, apply ───

  private requestFlush(): void {
    this.dirty = true;
    if (!this.flushing) this.flushing = this.flush().finally(() => (this.flushing = null));
  }

  private async flush(): Promise<void> {
    while (this.dirty && !this.disposed) {
      this.dirty = false;
      const { canvas, effects } = this.paint();
      this.controls = canvas.controls;
      this.clickables = canvas.clickables;
      const ops = diffModels(this.applied, canvas.model);
      if (ops.length) {
        await this.port.apply(ops);
        this.batches++;
        this.options.onApplied?.({ ops, batch: this.batches });
        // Input cells the port checks after a batch for edits made while it was writing.
        this.port.watch?.(this.sheetName, [...this.controls.keys()]);
      }
      this.applied = canvas.model;
      for (const effect of effects) effect();
    }
  }

  private paint(): { canvas: Canvas; effects: (() => void)[] } {
    const canvas = new Canvas(this.sheetName, this.dataSheetName, this.bands);
    const out = this.out;
    const effects: (() => void)[] = [];
    canvas.ui.colWidths.set(0, theme.marginColWidth);
    canvas.ui.rowHeights.set(0, 10);
    for (let c = 1; c <= theme.contentCols; c++) canvas.ui.colWidths.set(c, theme.defaultColWidth);
    if (!out) return { canvas, effects };

    const { view, tree } = out;
    const stateKeys = Object.keys(view.store.getSnapshot()).filter((k) => k.startsWith("$"));
    const stateNames = new Map(stateKeys.map((k) => [k, canvas.uniqueName(k.slice(1), "state_")]));
    const raw = new Map<string, ElementNode>();
    collectElements(this.runtime.getParseResult()?.root, raw);

    const errored = new Set<string>();
    const pass: RenderPass = {
      canvas,
      view,
      tree,
      library: this.library,
      raw,
      stateNames,
      boundVars: new Set(),
      formulas: this.options.formulas ?? true,
      formulaRequests: [],
      memory: this.memory,
      effects,
      invalidate: () => this.requestFlush(),
      renderError: (key, component, error) => {
        errored.add(key);
        this.runtime.setRenderError(this.ownerOf(key), { component, error });
      },
      validatorFor: (form) => this.validatorFor(form),
    };
    for (const v of this.memory.validators.values()) v.seen.clear();

    const root = tree.root;
    if (root) new PaintScope(pass, "root", undefined).paint(root, { col: 1, row: 1, width: theme.contentCols });
    if (!this.streaming && this.response?.trim() && !canvas.model.sheets.get(this.sheetName)?.cells.size) {
      // Nothing valid was left to draw: say why on the sheet instead of leaving it blank.
      const errors = [...this.runtimeErrors, ...this.unknownErrors];
      const why = root ? "every part of the answer was invalid." : "the answer has no valid root.";
      canvas.span({ col: 1, row: 1, width: theme.contentCols }, `Nothing to draw: ${why}`, { bold: true, color: "#9C0006" });
      errors.slice(0, 8).forEach((e, i) =>
        canvas.span({ col: 1, row: 2 + i, width: theme.contentCols }, `${e.statementId ? `${e.statementId}: ` : ""}${e.message}`, { color: theme.muted, size: 10, wrap: false }),
      );
    }

    // Fields that were not drawn this time stop counting for their form's validation.
    for (const entry of this.memory.validators.values()) {
      for (const name of entry.registered) {
        if (entry.seen.has(name)) continue;
        entry.validator.unregisterField(name);
        entry.registered.delete(name);
      }
    }
    for (const key of this.erroredKeys) if (!errored.has(key)) this.runtime.setRenderError(this.ownerOf(key), null);
    this.erroredKeys = errored;

    if (this.options.statePanel ?? true) {
      this.stateCol = Math.max(theme.contentCols + 2, canvas.maxCol + 2);
      paintStatePanel(pass, this.stateCol, stateKeys);
    }
    resolveFormulas(pass);
    normalize(canvas.model);
    return { canvas, effects };
  }

  private ownerOf(key: string): object {
    let owner = this.errorOwners.get(key);
    if (!owner) this.errorOwners.set(key, (owner = {}));
    return owner;
  }

  private validatorFor(form: string) {
    let entry = this.memory.validators.get(form);
    if (!entry) {
      const validator = createFieldValidator({
        get: () => this.formErrors.get(form) ?? {},
        update: (next) => {
          const prev = this.formErrors.get(form) ?? {};
          const value = typeof next === "function" ? next(prev) : next;
          if (value === prev) return;
          this.formErrors.set(form, value);
          this.requestFlush();
        },
      });
      entry = { validator, seen: new Set(), registered: new Set() };
      this.memory.validators.set(form, entry);
    }
    return entry.validator;
  }

  // ─── Events from the workbook ───

  private handleEdits(edits: CellEdit[]): void {
    for (const edit of edits) {
      if (edit.sheet !== this.sheetName && edit.sheet !== this.dataSheetName) continue;
      // Whatever happens, rewrite the cell from the next render: an accepted value comes back
      // normalized (a dropdown label, a date format), anything else is restored.
      this.applied?.sheets.get(edit.sheet)?.cells.delete(edit.address);
      const control = edit.sheet === this.sheetName ? this.controls.get(edit.address) : undefined;
      if (control && !this.out?.view.isStreaming) control.accept(edit.value as CellValue);
    }
    this.requestFlush();
  }

  private lastClick = { address: "", at: 0 };

  private anchorOf(address: string): string {
    const merges = this.applied?.sheets.get(this.sheetName)?.merges;
    if (!merges?.size) return address;
    const cell = parseCell(address);
    for (const m of merges) {
      const r = parseRange(m);
      if (inRange(cell, r)) return cellAddress(r.col, r.row);
    }
    return address;
  }

  private handleClick(selection: CellSelection, bySelection: boolean): void {
    if (selection.sheet !== this.sheetName) return;
    // Excel may report any cell of a merged button: use the merge's top-left cell.
    const at = { ...selection, address: this.anchorOf(selection.address) };
    const clickable = this.clickables.get(at.address);
    if (!clickable) return;
    // A double click or a repeated event is one press.
    const now = Date.now();
    if (this.lastClick.address === at.address && now - this.lastClick.at < (this.options.clickDebounceMs ?? 250)) return;
    this.lastClick = { address: at.address, at: now };
    clickable.run();
    // Without click events, a second press must be a new selection: move it to the margin cell
    // on the same row (column A), which keeps the view where it is.
    if (bySelection) void this.port.select(this.sheetName, `A${at.address.replace(/^[A-Z]+/, "")}`);
  }
}

/**
 * Turn formula requests into formulas. A `$variable` can be read by name only when its named cell
 * holds exactly the runtime value (a dropdown that shows a label instead of the value cannot).
 */
function resolveFormulas(pass: RenderPass): void {
  const { canvas, view } = pass;
  const stateCell = (variable: string): StateCell | undefined => {
    const name = pass.stateNames.get(variable);
    const ref = name ? canvas.model.names.get(name) : undefined;
    if (!name || !ref) return undefined;
    const address = ref.replace(/^.*!/, "").replace(/\$/g, "");
    const value = view.store.get(variable);
    const cell = canvas.ui.cells.get(address);
    return cell && !cell.formula && cell.value === cellValue(value) ? { name, value } : undefined;
  };
  for (const { address, ast } of pass.formulaRequests) {
    const formula = toExcelFormula(ast, stateCell);
    const cell = canvas.ui.cells.get(address);
    if (formula && cell) canvas.ui.cells.set(address, { ...cell, formula });
  }
}

/** Every element of the unevaluated tree by component id (formulas read their props' AST). */
function collectElements(value: unknown, out: Map<string, ElementNode>): void {
  if (Array.isArray(value)) {
    for (const v of value) collectElements(v, out);
    return;
  }
  if (!isElementNode(value)) return;
  if (value.componentId && !out.has(value.componentId)) out.set(value.componentId, value);
  for (const v of Object.values(value.props)) collectElements(v, out);
}

/** Drop empty and undefined format parts so equal cells compare equal. */
function normalize(model: WorkbookModel): void {
  for (const sheet of model.sheets.values()) {
    for (const [address, spec] of sheet.cells) {
      const format = spec.format ? { ...spec.format } : undefined;
      if (format) {
        if (format.borders && !Object.values(format.borders).some(Boolean)) delete format.borders;
        for (const k of Object.keys(format) as (keyof typeof format)[]) if (format[k] === undefined) delete format[k];
      }
      const clean = { ...spec, format };
      // Excel refuses more than 32,767 characters in a cell.
      if (typeof spec.value === "string" && spec.value.length > MAX_CELL_TEXT) clean.value = `${spec.value.slice(0, MAX_CELL_TEXT - 1)}…`;
      // Text Excel would turn into a number, date, error or formula keeps the text format.
      if (typeof spec.value === "string" && !spec.formula && !format?.numberFormat && excelCoerces(spec.value)) {
        clean.format = { ...format, numberFormat: "@" };
      }
      if (!clean.format || !Object.keys(clean.format).length) delete clean.format;
      for (const k of Object.keys(clean) as (keyof typeof clean)[]) if (clean[k] === undefined) delete clean[k];
      sheet.cells.set(address, clean);
    }
  }
}

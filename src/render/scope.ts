/**
 * What a component painter gets: the canvas, the runtime view, its stable key, the form it sits
 * in, and helpers that mirror react-lang's hooks (useStateField, useTriggerAction,
 * useFormValidation, set-default effects) for a sheet.
 */
import type { ActionPlan, ElementNode, Library } from "@openuidev/lang-core";
import { isElementNode, parseStructuredRules, resolveStateField, type StateField } from "@openuidev/lang-core";
import type { FieldValidator, RendererTree, RendererView } from "@openuidev/lang-core/runtime";
import type { CellValue } from "../sheet/types";
import type { Box, Canvas } from "./canvas";

/** A component's sheet renderer: draws `node` at `box`, returns the rows it used. */
export type SheetPainter = (node: ElementNode, box: Box, scope: PaintScope) => number;

/** Lives across renders: UI-only state (open tabs, edited table rows), form validators, timers. */
export interface RenderMemory {
  local: Map<string, unknown>;
  /** Per form: its validator, the fields registered so far, and those drawn this render. */
  validators: Map<string, { validator: FieldValidator; seen: Set<string>; registered: Set<string> }>;
  timers: Map<string, ReturnType<typeof setTimeout>>;
}

/** Shared by every scope of one render. */
export interface RenderPass {
  canvas: Canvas;
  view: RendererView;
  tree: RendererTree;
  library: Library<any, any>;
  /** Unevaluated elements by component id, for formulas. */
  raw: Map<string, ElementNode>;
  /** Workbook names for `$variables`. */
  stateNames: Map<string, string>;
  /** `$variables` whose name a control cell took. */
  boundVars: Set<string>;
  formulas: boolean;
  /** Cells that may become formulas, resolved after painting. */
  formulaRequests: { address: string; ast: unknown }[];
  memory: RenderMemory;
  /** Run after the render is applied (set-default writes, as React runs effects after commit). */
  effects: (() => void)[];
  /** Ask for another render (local UI state changed). */
  invalidate: () => void;
  /** Report a component that threw while painting. */
  renderError: (key: string, component: string, error: unknown) => void;
  validatorFor: (formName: string) => FieldValidator;
}

export class PaintScope {
  constructor(
    readonly pass: RenderPass,
    readonly key: string,
    readonly formName: string | undefined,
  ) {}

  get canvas() {
    return this.pass.canvas;
  }
  get view() {
    return this.pass.view;
  }
  /** While streaming, controls and buttons are disabled (as react-ui disables them). */
  get streaming() {
    return this.view.isStreaming;
  }

  at(suffix: string | number): PaintScope {
    return new PaintScope(this.pass, `${this.key}/${suffix}`, this.formName);
  }

  inForm(formName: string): PaintScope {
    return new PaintScope(this.pass, this.key, formName);
  }

  /** Paint any value in a component position: an element, a list, text, or nothing. */
  paint(value: unknown, box: Box, suffix: string | number = ""): number {
    const scope = suffix === "" ? this : this.at(suffix);
    if (value == null || value === false || value === "") return 0;
    if (Array.isArray(value)) return scope.paintColumn(value, box);
    if (isElementNode(value)) return scope.paintElement(value, box);
    if (typeof value === "object") return 0;
    this.canvas.span(box, String(value));
    return 1;
  }

  /** Children top to bottom, with a blank row around blocks. Returns rows used. */
  paintColumn(children: unknown[], box: Box, gap: "auto" | number = "auto"): number {
    let row = box.row;
    let prevBlock: boolean | null = null;
    children.forEach((child, i) => {
      if (child == null || child === false) return;
      const block = isBlock(child);
      const g = prevBlock === null ? 0 : gap === "auto" ? (block || prevBlock ? 1 : 0) : gap;
      const used = this.paint(child, { ...box, row: row + g }, i);
      if (used === 0) return;
      row += g + used;
      prevBlock = block;
    });
    return row - box.row;
  }

  /** Children side by side in equal column shares, wrapping when they do not fit. */
  paintRow(children: unknown[], box: Box, minWidth = 2): number {
    const items = children.filter((c) => c != null && c !== false);
    if (!items.length) return 0;
    const perRow = Math.max(1, Math.min(items.length, Math.floor(box.width / minWidth)));
    let row = box.row;
    for (let start = 0; start < items.length; start += perRow) {
      const slice = items.slice(start, start + perRow);
      const share = Math.floor(box.width / perRow);
      let height = 0;
      slice.forEach((child, i) => {
        const width = i === perRow - 1 ? box.width - share * i : share;
        height = Math.max(height, this.paint(child, { col: box.col + share * i, row, width }, start + i));
      });
      row += height + (start + perRow < items.length ? 1 : 0);
    }
    return row - box.row;
  }

  /** Paint one element with its library painter, containing any error it throws. */
  paintElement(node: ElementNode, box: Box): number {
    const painter = this.pass.library.components[node.typeName]?.component as SheetPainter | undefined;
    if (!painter) {
      this.canvas.span(box, `[${node.typeName}]`, { italic: true, color: "#8C959F" });
      return 1;
    }
    try {
      return painter(node, box, this);
    } catch (error) {
      this.pass.renderError(this.key, node.typeName, error);
      this.canvas.span(box, `⚠ ${node.typeName} could not be drawn`, { italic: true, color: "#9C0006" });
      return 1;
    }
  }

  // ─── react-lang hooks, for a sheet ───

  /** useStateField: a `$variable` binding or a form field. */
  field<T = unknown>(name: string, bindingValue: unknown, componentType: string): StateField<T> {
    const { view } = this;
    return resolveStateField<T>(
      name,
      bindingValue,
      view.store,
      view.evaluationContext,
      (fieldName) => view.getFieldValue(this.formName, fieldName),
      (fieldName, value) => view.setFieldValue(this.formName, componentType, fieldName, value),
    );
  }

  /** The `$variable` a bindable prop is bound to, if any. */
  boundVar(bindingValue: unknown): string | undefined {
    const v = bindingValue as { __reactive?: string; target?: string } | null;
    return v && typeof v === "object" && v.__reactive === "assign" ? v.target : undefined;
  }

  /** useTriggerAction: run an action as `label`, in this scope's form. */
  trigger(label: string, action: unknown, formName = this.formName): void {
    this.view.triggerAction(label, formName, action as ActionPlan | undefined);
  }

  /** Set a field's default once streaming is done and the field is still empty. */
  applyDefault(name: string, componentType: string, existingValue: unknown, defaultValue: unknown): void {
    const formName = this.formName;
    this.pass.effects.push(() =>
      this.view.applyDefault({ formName, componentType, name, existingValue, defaultValue }),
    );
  }

  /** Register a field with its form's validator (as react-ui inputs do when they have rules). */
  validation(name: string, rules: unknown, getValue: () => unknown): string | undefined {
    if (!this.formName || this.streaming) return undefined;
    const parsed = parseStructuredRules(rules);
    const validator = this.pass.validatorFor(this.formName);
    if (parsed.length) {
      validator.registerField(name, parsed, getValue);
      const entry = this.pass.memory.validators.get(this.formName);
      entry?.seen.add(name);
      entry?.registered.add(name);
    }
    return validator.getFieldError(name);
  }

  /** Check one field now (react-ui does this on blur; a cell edit is the sheet's blur). */
  validateField(name: string, value: unknown, rules: unknown): void {
    if (!this.formName) return;
    const parsed = parseStructuredRules(rules);
    if (parsed.length) this.pass.validatorFor(this.formName).validateField(name, value, parsed);
  }

  /** UI-only state kept across renders under this scope's key. */
  local<T>(name: string, initial: T): [T, (next: T) => void] {
    const id = `${this.key}#${name}`;
    const { local } = this.pass.memory;
    const value = (local.has(id) ? local.get(id) : initial) as T;
    return [
      value,
      (next) => {
        local.set(id, next);
        this.pass.invalidate();
      },
    ];
  }

  /** A one-shot timer under this key (Callout auto-dismiss). */
  timer(name: string, ms: number, run: () => void): void {
    const id = `${this.key}#${name}`;
    const { timers } = this.pass.memory;
    if (timers.has(id)) return;
    timers.set(
      id,
      setTimeout(() => {
        timers.delete(id);
        run();
      }, ms),
    );
  }

  cancelTimer(name: string): void {
    const id = `${this.key}#${name}`;
    clearTimeout(this.pass.memory.timers.get(id));
    this.pass.memory.timers.delete(id);
  }

  /**
   * Ask for the cell at `address` to hold an Excel formula for this prop, when its expression has
   * one (see formulas/translate.ts). Resolved after the whole sheet is drawn, once every
   * `$variable`'s named cell and its content are known.
   */
  liveFormula(node: ElementNode, prop: string, address: string): void {
    if (!this.pass.formulas || !node.componentId) return;
    const raw = this.pass.raw.get(node.componentId);
    if (!raw || raw.typeName !== node.typeName) return;
    const ast = raw.props[prop];
    if (ast && typeof ast === "object" && "k" in (ast as object)) this.pass.formulaRequests.push({ address, ast });
  }

  /** Register a typed-into cell. */
  control(address: string, accept: (value: CellValue) => void): void {
    this.canvas.control({ address, key: this.key, accept });
  }

  /** Register a button cell. Clicks do nothing while streaming. */
  clickable(address: string, label: string, run: () => void): void {
    this.canvas.clickable(address, label, () => {
      if (!this.streaming) run();
    });
  }
}

const BLOCKS = new Set([
  "Table",
  "EditableTable",
  "Form",
  "Card",
  "Tabs",
  "Accordion",
  "Callout",
  "TextCallout",
  "Modal",
  "CodeBlock",
  "Image",
  "ImageBlock",
  "ImageGallery",
  "Steps",
  "BarChart",
  "LineChart",
  "AreaChart",
  "RadarChart",
  "HorizontalBarChart",
  "PieChart",
  "RadialChart",
  "SingleStackedBarChart",
  "ScatterChart",
  "SnippetCardBlock",
  "OverviewCardBlock",
  "ContextCardBlock",
  "CompositeCardBlock",
  "VisualCardBlock",
  "ListBlock",
  "EntityList",
  "Stack",
  "Carousel",
  "MarkDownRenderer",
]);

/** Blocks get a blank row before and after them in a column. */
export const isBlock = (value: unknown) => isElementNode(value) && BLOCKS.has(value.typeName);

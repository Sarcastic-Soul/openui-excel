/**
 * Forms and buttons. Every input is a cell in Excel's "Input" style that you type into:
 * text inputs carry data validation for their rules, selects and radio groups are dropdowns,
 * checkbox and switch items are Excel's native cell checkboxes, a slider is a number cell with a
 * live bar formula beside it. A `$variable` bound to an input names that cell (state_<name>), so
 * other formulas can read it. A button is a styled cell: selecting it runs its action.
 */
import { ACTION_STEPS, type ElementNode } from "@openuidev/lang-core";
import type { Box } from "../render/canvas";
import type { PaintScope, SheetPainter } from "../render/scope";
import { buttonStyles, inputCell, theme } from "../render/theme";
import { cellAddress } from "../sheet/address";
import type { CellFormat, CellValue, ValidationRule, ValidationSpec } from "../sheet/types";
import { buttonStyle, dateFromCell } from "./data";
import { asArray, cellValue, elements, iconOf, str } from "./util";

interface Rules {
  required?: boolean;
  email?: boolean;
  url?: boolean;
  numeric?: boolean;
  min?: number;
  max?: number;
  minLength?: number;
  maxLength?: number;
  pattern?: string;
}

/** The Excel data validation closest to an input's type and rules (Excel allows one per cell). */
function validationFor(type: unknown, rules: Rules | undefined, address: string, placeholder?: string): ValidationSpec | undefined {
  const r = rules ?? {};
  let rule: ValidationRule | undefined;
  let error: string | undefined;
  if (type === "number" || r.numeric || r.min !== undefined || r.max !== undefined) {
    rule = { kind: "decimal", ...(r.min !== undefined ? { min: r.min } : {}), ...(r.max !== undefined ? { max: r.max } : {}) };
    error = r.min !== undefined || r.max !== undefined ? `Enter a number${r.min !== undefined ? ` from ${r.min}` : ""}${r.max !== undefined ? ` up to ${r.max}` : ""}.` : "Enter a number.";
  } else if (r.minLength !== undefined || r.maxLength !== undefined) {
    rule = { kind: "textLength", ...(r.minLength !== undefined ? { min: r.minLength } : {}), ...(r.maxLength !== undefined ? { max: r.maxLength } : {}) };
    error = `Length must be ${r.minLength ?? 0} to ${r.maxLength ?? "any"} characters.`;
  } else if (type === "email" || r.email) {
    rule = { kind: "custom", formula: `=AND(ISNUMBER(SEARCH("@",${address})),ISNUMBER(SEARCH(".",${address})),ISERROR(SEARCH(" ",${address})))` };
    error = "Enter an email address.";
  } else if (type === "url" || r.url) {
    rule = { kind: "custom", formula: `=ISNUMBER(SEARCH("://",${address}))` };
    error = "Enter a URL with its scheme (https://...).";
  }
  if (!rule && !placeholder) return undefined;
  return { rule: rule ?? { kind: "custom", formula: "=TRUE" }, ...(placeholder ? { prompt: placeholder } : {}), ...(error ? { error } : {}) };
}

interface ControlOptions {
  name: string;
  binding: unknown;
  componentType: string;
  display: CellValue;
  toValue: (typed: CellValue) => unknown;
  rules?: unknown;
  validation?: ValidationSpec;
  format?: CellFormat;
  rows?: number;
}

/**
 * One input cell: drawn in the Input style, named, validated, and wired so that typing into it
 * writes the field (a `$variable` binding or a form field) and checks its rules.
 */
function controlCell(scope: PaintScope, box: Box, o: ControlOptions): { address: string; rows: number } {
  const { canvas } = scope;
  const field = scope.field(o.name, o.binding, o.componentType);
  const rows = o.rows ?? 1;
  let address: string;
  if (rows > 1) {
    address = canvas.cell(box.col, box.row, { value: o.display, format: { ...inputCell, hAlign: "Left", ...o.format, wrap: true, vAlign: "Top" } });
    canvas.merge({ col: box.col, row: box.row, col2: box.col + Math.max(1, box.width) - 1, row2: box.row + rows - 1 });
  } else {
    address = canvas.span(box, o.display, { ...inputCell, hAlign: "Left", ...o.format });
  }
  if (o.validation) canvas.validation({ col: box.col, row: box.row, col2: box.col, row2: box.row }, o.validation);
  nameField(scope, address, o.name, o.binding);
  scope.control(address, (typed) => {
    if (scope.streaming) return;
    const value = o.toValue(typed);
    field.setValue(value);
    scope.validateField(o.name, value, o.rules);
  });
  scope.validation(o.name, o.rules, () => scope.field(o.name, o.binding, o.componentType).value);
  return { address, rows };
}

/** A bound `$variable` names its control cell; a form field gets form_<form>_<field>. */
function nameField(scope: PaintScope, address: string, name: string, binding: unknown): void {
  const variable = scope.boundVar(binding);
  if (variable) {
    const excelName = scope.pass.stateNames.get(variable);
    if (excelName && !scope.pass.boundVars.has(variable)) {
      scope.pass.boundVars.add(variable);
      scope.canvas.name(excelName, address);
    }
    return;
  }
  if (!name) return;
  scope.canvas.name(scope.canvas.uniqueName(`${scope.formName ?? "page"}_${name}`, "form_"), address);
}

const display = (v: unknown): CellValue => (v == null ? "" : cellValue(v));

// ─── Text inputs ───

export const Input: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const name = str(p.name);
  const field = scope.field<string>(name, p.value, "input");
  const password = p.type === "password";
  controlCell(scope, box, {
    name,
    binding: p.value,
    componentType: "input",
    display: display(field.value),
    toValue: (typed) => (typed == null ? "" : String(typed)),
    rules: p.rules,
    format: password ? { numberFormat: ';;;"••••••••"' } : {},
    validation: validationFor(p.type, p.rules as Rules, cellAddress(box.col, box.row), str(p.placeholder) || undefined),
  });
  return 1;
};

export const TextArea: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const name = str(p.name);
  const field = scope.field<string>(name, p.value, "textarea");
  const rows = Math.min(6, Math.max(2, typeof p.rows === "number" ? p.rows : 3));
  controlCell(scope, box, {
    name,
    binding: p.value,
    componentType: "textarea",
    display: field.value == null ? "" : String(field.value),
    toValue: (typed) => (typed == null ? "" : String(typed)),
    rules: p.rules,
    rows,
    validation: validationFor(undefined, p.rules as Rules, cellAddress(box.col, box.row), str(p.placeholder) || undefined),
  });
  return rows;
};

// ─── Choices ───

interface Choice {
  value: string;
  label: string;
}

/** A dropdown cell: the items go to the data sheet and the cell gets list validation. */
function dropdown(scope: PaintScope, node: ElementNode, box: Box, items: Choice[], componentType: string, current: unknown, placeholder?: string): number {
  const p = node.props;
  const name = str(p.name);
  const { canvas } = scope;
  const labels = items.map((i) => i.label || i.value);
  const block = canvas.dataBlock(`${scope.key}/items`, `${name} items`, labels.map((l) => [l]));
  const shown = items.find((i) => i.value === current)?.label ?? (current == null ? "" : str(current));
  controlCell(scope, box, {
    name,
    binding: p.value,
    componentType,
    display: shown,
    format: { color: inputCell.color },
    toValue: (typed) => {
      const t = str(typed).toLowerCase();
      const hit = items.find((i) => i.label.toLowerCase() === t) ?? items.find((i) => i.value.toLowerCase() === t);
      return hit ? hit.value : str(typed);
    },
    rules: p.rules,
    validation: {
      rule: { kind: "list", source: `=${canvas.dataRef(block)}`, items: labels },
      ...(placeholder ? { prompt: placeholder } : {}),
      error: "Pick one of the listed options.",
    },
  });
  return 1;
}

export const Select: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items).map((i) => ({ value: str(i.props.value), label: str(i.props.label) }));
  const field = scope.field(str(node.props.name), node.props.value, "select");
  return dropdown(scope, node, box, items, "select", field.value, str(node.props.placeholder) || undefined);
};

export const RadioGroup: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items).map((i) => ({ value: str(i.props.value), label: str(i.props.label) }));
  const name = str(node.props.name);
  const field = scope.field(name, node.props.value, "radio");
  if (node.props.defaultValue != null) scope.applyDefault(name, "radio", field.value ?? undefined, node.props.defaultValue);
  return dropdown(scope, node, box, items, "radio", field.value ?? node.props.defaultValue, undefined);
};

/** A column of checkbox rows: a native checkbox cell, the label, and a muted description. */
function checkboxRows(
  scope: PaintScope,
  box: Box,
  items: { key: string; label: string; description?: string; checked: boolean; disabled?: boolean }[],
  onToggle: (key: string, checked: boolean) => void,
): number {
  const { canvas } = scope;
  items.forEach((item, i) => {
    const row = box.row + i;
    const address = canvas.checkbox(box.col, row, item.checked, item.disabled ? { color: theme.faint } : { color: theme.accent });
    canvas.span({ col: box.col + 1, row, width: Math.max(1, box.width - 1) }, item.description ? `${item.label} — ${item.description}` : item.label, {
      ...(item.disabled ? { color: theme.faint } : {}),
    });
    scope.control(address, (typed) => {
      if (scope.streaming || item.disabled) return;
      onToggle(item.key, typed === true || str(typed).toUpperCase() === "TRUE");
    });
  });
  return items.length;
}

/** CheckBoxGroup / SwitchGroup: value is { [itemName]: boolean }. */
function booleanGroup(node: ElementNode, box: Box, scope: PaintScope, componentType: string, itemType: string): number {
  const p = node.props;
  const name = str(p.name);
  const field = scope.field<Record<string, boolean>>(name, p.value, componentType);
  const items = elements(p.items).filter((i) => i.typeName === itemType);
  const defaults = Object.fromEntries(items.map((i) => [str(i.props.name), i.props.defaultChecked === true]));
  scope.applyDefault(name, componentType, field.value ?? undefined, items.length ? defaults : undefined);
  const current = (field.value && typeof field.value === "object" ? field.value : defaults) as Record<string, boolean>;
  scope.validation(name, p.rules, () => scope.field(name, p.value, componentType).value);
  nameField(scope, cellAddress(box.col, box.row), name, p.value);
  return checkboxRows(
    scope,
    box,
    items.map((i) => ({
      key: str(i.props.name),
      label: str(i.props.label),
      description: str(i.props.description) || undefined,
      checked: current[str(i.props.name)] === true,
    })),
    (key, checked) => field.setValue({ ...current, [key]: checked }),
  );
}

export const CheckBoxGroup: SheetPainter = (node, box, scope) => booleanGroup(node, box, scope, "checkbox", "CheckBoxItem");
export const SwitchGroup: SheetPainter = (node, box, scope) => booleanGroup(node, box, scope, "switch", "SwitchItem");

/** Chips / OptionCards: one choice is a dropdown, many choices are checkbox rows. */
function choiceGroup(node: ElementNode, box: Box, scope: PaintScope, componentType: string, itemType: string): number {
  const p = node.props;
  const name = str(p.name);
  const multiple = p.type === "multiple";
  const items = elements(p.items)
    .filter((i) => i.typeName === itemType)
    .map((i) => ({
      value: str(i.props.value),
      label: itemType === "OptionCard" ? str(i.props.title) : str(i.props.label),
      description: itemType === "OptionCard" ? str(i.props.subtitle) || undefined : undefined,
      disabled: i.props.disabled === true,
      icon: iconOf(i.props.icon ?? i.props.topContent),
    }));
  const field = scope.field(name, undefined, componentType);
  if (p.defaultValue != null) scope.applyDefault(name, componentType, field.value ?? undefined, p.defaultValue);
  const current = field.value ?? p.defaultValue;
  if (!multiple) return dropdown(scope, node, box, items, componentType, Array.isArray(current) ? current[0] : current);
  const selected = new Set(asArray(current).map((v) => str(v)));
  scope.validation(name, p.rules, () => scope.field(name, undefined, componentType).value);
  nameField(scope, cellAddress(box.col, box.row), name, undefined);
  return checkboxRows(
    scope,
    box,
    items.map((i) => ({
      key: i.value,
      label: i.icon ? `${i.icon}  ${i.label}` : i.label,
      description: i.description,
      checked: selected.has(i.value),
      disabled: i.disabled,
    })),
    (key, checked) => {
      const next = items.map((i) => i.value).filter((v) => (v === key ? checked : selected.has(v)));
      field.setValue(next);
    },
  );
}

export const Chips: SheetPainter = (node, box, scope) => choiceGroup(node, box, scope, "chips", "ChipItem");
export const OptionCards: SheetPainter = (node, box, scope) => choiceGroup(node, box, scope, "optioncards", "OptionCard");

// ─── Dates and numbers ───

/** A date cell (yyyy-mm-dd); "range" mode is a from cell and a to cell. Values are ISO dates. */
export const DatePicker: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const name = str(p.name);
  const field = scope.field<unknown>(name, p.value, "datepicker");
  const dateValidation: ValidationSpec = { rule: { kind: "date" }, error: "Enter a date (yyyy-mm-dd)." };
  const iso = (v: unknown) => (v instanceof Date ? v.toISOString().slice(0, 10) : v == null ? "" : str(v));
  if (p.mode !== "range") {
    controlCell(scope, { ...box, width: Math.min(box.width, 2) }, {
      name,
      binding: p.value,
      componentType: "datepicker",
      display: iso(field.value),
      format: { numberFormat: "yyyy-mm-dd", hAlign: "Left" },
      toValue: dateFromCell,
      rules: p.rules,
      validation: dateValidation,
    });
    return 1;
  }
  const range = (field.value && typeof field.value === "object" ? field.value : {}) as { from?: unknown; to?: unknown };
  const half = Math.max(1, Math.floor(box.width / 2));
  (["from", "to"] as const).forEach((end, i) => {
    const col = box.col + i * half;
    const { canvas } = scope;
    const address = canvas.span({ col, row: box.row, width: Math.min(half, 2) }, iso(range[end]), { ...inputCell, numberFormat: "yyyy-mm-dd", hAlign: "Left" });
    canvas.validation({ col, row: box.row, col2: col, row2: box.row }, dateValidation);
    scope.control(address, (typed) => {
      if (scope.streaming) return;
      field.setValue({ ...range, [end]: dateFromCell(typed) });
    });
    if (i === 0) nameField(scope, address, name, p.value);
  });
  return 1;
};

/**
 * A number cell limited to [min, max] (whole numbers when the step is whole), with a bar formula
 * beside it that Excel recalculates itself as the number changes.
 */
export const Slider: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const name = str(p.name);
  const min = typeof p.min === "number" ? p.min : 0;
  const max = typeof p.max === "number" ? p.max : 100;
  const step = typeof p.step === "number" ? p.step : 1;
  const field = scope.field<number[] | number>(name, p.value, "slider");
  const defaults = asArray<number>(p.defaultValue);
  if (defaults.length) scope.applyDefault(name, "slider", field.value ?? undefined, defaults);
  const value = asArray<number>(field.value ?? defaults)[0] ?? min;
  let row = box.row;
  const { canvas } = scope;
  if (p.label) {
    canvas.span({ ...box, row }, str(p.label), { size: 10, color: theme.muted });
    row++;
  }
  const { address } = controlCell(scope, { ...box, row, width: 1 }, {
    name,
    binding: p.value,
    componentType: "slider",
    display: value,
    format: { hAlign: "Center" },
    toValue: (typed) => {
      const n = Math.min(max, Math.max(min, Number(typed)));
      return [Number.isFinite(n) ? Math.round((n - min) / step) * step + min : min];
    },
    rules: p.rules,
    validation: {
      rule: { kind: Number.isInteger(step) && Number.isInteger(min) ? "wholeNumber" : "decimal", min, max },
      error: `Enter a number from ${min} to ${max}.`,
      prompt: `${min} to ${max}${step !== 1 ? `, step ${step}` : ""}`,
    },
  });
  if (box.width > 1) {
    const span = max - min || 1;
    const filled = Math.max(0, Math.min(10, Math.round(((value - min) / span) * 10)));
    const bar = `MAX(0,MIN(10,ROUND((${address}-${min})/${span}*10,0)))`;
    canvas.span({ col: box.col + 1, row, width: box.width - 1 }, "■".repeat(filled) + "□".repeat(10 - filled), { color: theme.accent, wrap: false }, {
      formula: `=REPT("■",${bar})&REPT("□",10-${bar})`,
    });
  }
  return row - box.row + 1;
};

// ─── Form structure ───

/** A form: its fields write into the form's state, its primary buttons validate first. */
export const Form: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const inner = scope.inForm(str(p.name));
  let row = box.row;
  row += inner.paintColumn(asArray(p.fields), { ...box, row }, 0);
  if (p.buttons) {
    if (row > box.row) row++;
    row += inner.paint(p.buttons, { ...box, row }, "buttons");
  }
  return row - box.row;
};

/** Label on the left, the input on the right, the hint or the validation error under it. */
export const FormControl: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const narrow = box.width < 4;
  const labelWidth = narrow ? box.width : Math.min(2, Math.floor(box.width / 3));
  const { canvas } = scope;
  canvas.span({ ...box, width: labelWidth }, str(p.label), { bold: true, size: 10, vAlign: "Center" });
  const controlBox = narrow ? { ...box, row: box.row + 1 } : { col: box.col + labelWidth, row: box.row, width: box.width - labelWidth };
  let used = Math.max(1, scope.paint(p.input, controlBox, "input"));
  const input = p.input as ElementNode | undefined;
  const fieldName = input && typeof input === "object" ? str(input.props?.name) : "";
  const error = scope.formName && fieldName ? scope.pass.validatorFor(scope.formName).getFieldError(fieldName) : undefined;
  if (error || p.hint) {
    canvas.span({ ...controlBox, row: controlBox.row + used }, error ?? str(p.hint), { size: 9, color: error ? "#C00000" : theme.muted, italic: !error });
    used++;
  }
  return (narrow ? 1 : 0) + used;
};

/** Options of a parent control draw nothing alone. */
const nothing: SheetPainter = () => 0;

// ─── Buttons ───

const buttonCols = (label: string) => Math.max(1, Math.ceil((label.length * 7.5 + 18) / theme.defaultColWidth));

/** Validation before a primary button's action, as react-ui's Button does it. */
function needsValidation(action: unknown): boolean {
  const steps = (action as { steps?: { type: string; refType?: string }[] } | undefined)?.steps;
  if (!steps) return true;
  return steps.some(
    (s) => s.type === ACTION_STEPS.ToAssistant || s.type === "custom_action" || (s.type === ACTION_STEPS.Run && s.refType === "mutation"),
  );
}

export function button(scope: PaintScope, box: Box, label: string, action: unknown, style: CellFormat, variant: unknown): number {
  const width = Math.min(box.width, buttonCols(label));
  const address = scope.canvas.span({ ...box, width }, label, scope.streaming ? buttonStyles.disabled : { ...style, wrap: false });
  scope.canvas.rowHeight(box.row, 24);
  scope.clickable(address, label, () => {
    const form = scope.formName;
    if (form && (variant ?? "primary") === "primary" && needsValidation(action)) {
      if (!scope.pass.validatorFor(form).validateForm()) {
        scope.pass.invalidate();
        return;
      }
    }
    scope.trigger(label, action);
  });
  return width;
}

export const Button: SheetPainter = (node, box, scope) => {
  button(scope, box, str(node.props.label), node.props.action, buttonStyle(node.props), node.props.variant);
  return 1;
};

export const IconButton: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const label = iconOf(p.icon) || str(p.name);
  const address = scope.canvas.cell(box.col, box.row, {
    value: label,
    format: scope.streaming ? buttonStyles.disabled : { ...buttonStyle(p), size: 12 },
  });
  scope.clickable(address, str(p.name), () => scope.trigger(str(p.name), p.action));
  return 1;
};

/** A row of buttons (or a column with direction "column"). */
export const Buttons: SheetPainter = (node, box, scope) => {
  const buttons = elements(node.props.buttons);
  if (node.props.direction === "column") return scope.paintColumn(buttons, box, 0);
  let col = box.col;
  let row = box.row;
  buttons.forEach((b, i) => {
    const label = b.typeName === "Button" ? str(b.props.label) : "";
    const width = b.typeName === "Button" ? Math.min(box.width, buttonCols(label)) : 1;
    if (col + width > box.col + box.width && col > box.col) {
      col = box.col;
      row++;
    }
    scope.paint(b, { col, row, width }, i);
    col += width;
  });
  return buttons.length ? row - box.row + 1 : 0;
};

export const formPainters = {
  Form,
  FormControl,
  Input,
  TextArea,
  Select,
  SelectItem: nothing,
  RadioGroup,
  RadioItem: nothing,
  CheckBoxGroup,
  CheckBoxItem: nothing,
  SwitchGroup,
  SwitchItem: nothing,
  Chips,
  ChipItem: nothing,
  OptionCards,
  OptionCard: nothing,
  DatePicker,
  Slider,
  Button,
  Buttons,
  IconButton,
};

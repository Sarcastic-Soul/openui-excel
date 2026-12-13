/**
 * The state panel: every `$variable` as a named cell beside the UI.
 *
 * A variable bound to an input already has that input cell as its named cell (state_<name>); the
 * panel shows it with a formula that reads the name. Any other variable's named cell is here, in
 * the Input style: type a new value and everything that reads the variable redraws, as if an
 * action had set it.
 */
import { cellValue, str } from "../components/util";
import type { CellValue } from "../sheet/types";
import type { RenderPass } from "./scope";
import { inputCell, theme } from "./theme";

export function paintStatePanel(pass: RenderPass, col: number, keys: string[]): void {
  const { canvas, view } = pass;
  canvas.ui.colWidths.set(col - 1, 24);
  canvas.ui.colWidths.set(col, 120);
  canvas.ui.colWidths.set(col + 1, 170);
  const head = { bold: true, color: theme.muted, size: 9, borders: { bottom: { color: theme.ink } } };
  canvas.cell(col, 1, { value: "OpenUI state", format: head });
  canvas.cell(col + 1, 1, { value: "value", format: head });
  keys.forEach((key, i) => {
    const row = 2 + i;
    const name = pass.stateNames.get(key)!;
    const value = view.store.get(key);
    canvas.cell(col, row, { value: key, format: { font: "Consolas", size: 10, color: theme.muted } });
    if (pass.boundVars.has(key)) {
      // Shows what the named input cell holds (a dropdown shows its label).
      const target = canvas.model.names.get(name)?.replace(/^.*!/, "").replace(/\$/g, "");
      const shown = target ? canvas.ui.cells.get(target)?.value : cellValue(value);
      canvas.cell(col + 1, row, { formula: `=${name}`, value: shown ?? null, format: { italic: true, color: theme.muted, hAlign: "Left" } });
      return;
    }
    // While streaming, an input bound to this variable may still be on its way, so the cell gets
    // the Input style only once the answer is complete (it takes no edits before that anyway).
    const format = view.isStreaming ? { color: theme.muted, hAlign: "Left" as const } : { ...inputCell, hAlign: "Left" as const };
    const address = canvas.cell(col + 1, row, { value: cellValue(value), format });
    canvas.name(name, address);
    canvas.control({
      address,
      key: `state/${key}`,
      accept: (typed) => {
        if (view.isStreaming) return;
        view.store.set(key, parseTyped(typed, view.store.get(key)));
      },
    });
  });
}

/** A typed cell value as the variable's type: numbers, booleans, JSON for lists and objects. */
export function parseTyped(typed: CellValue, previous: unknown): unknown {
  if (typed === null || typed === "") return typeof previous === "string" ? "" : null;
  if (typeof previous === "number") {
    const n = Number(typed);
    return Number.isFinite(n) ? n : str(typed);
  }
  if (typeof previous === "boolean") return typed === true || str(typed).toUpperCase() === "TRUE";
  if (previous !== null && typeof previous === "object") {
    try {
      return JSON.parse(str(typed));
    } catch {
      return previous;
    }
  }
  if (typeof previous === "string") return str(typed);
  return typed;
}

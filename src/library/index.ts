/**
 * The standard OpenUI library (react-ui's openuiLibrary: same 82 components, same prop schemas,
 * same prompt) with a sheet painter as each component's renderer.
 */
import { createLibrary, type PromptOptions } from "@openuidev/lang-core";
import { sheetPainters } from "../components";
import type { SheetPainter } from "../render/scope";
import {
  openuiComponentDefs,
  openuiComponentGroups,
  openuiPromptOptions,
  openuiRoot,
} from "./openui-schemas.generated";

const missing = openuiComponentDefs.filter((def) => !sheetPainters[def.name]).map((def) => def.name);
if (missing.length) throw new Error(`No sheet painter for: ${missing.join(", ")}`);

export const excelLibrary = createLibrary<SheetPainter>({
  root: openuiRoot,
  componentGroups: openuiComponentGroups,
  components: openuiComponentDefs.map((def) => ({ ...def, component: sheetPainters[def.name] })),
});

/** The standard prompt options plus a few notes on how the UI lands in a spreadsheet. */
export const excelPromptOptions: PromptOptions = {
  ...(openuiPromptOptions as PromptOptions),
  additionalRules: [
    ...((openuiPromptOptions as PromptOptions).additionalRules ?? []),
    "The UI is drawn into an Excel worksheet: Tables become Excel tables, charts become Excel charts, inputs become cells the user types into.",
    "Prefer $variables bound to inputs, selects and sliders for anything the user may change, and derive totals and labels from them with expressions, so the sheet stays live.",
  ],
};

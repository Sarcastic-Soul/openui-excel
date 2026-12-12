/** Sheet painters for all 82 components of the standard OpenUI library, by component name. */
import type { SheetPainter } from "../render/scope";
import { cardPainters } from "./cards";
import { chartPainters } from "./charts";
import { contentPainters } from "./content";
import { dataPainters } from "./data";
import { formPainters } from "./forms";
import { layoutPainters } from "./layout";

export const sheetPainters: Record<string, SheetPainter> = {
  ...layoutPainters,
  ...contentPainters,
  ...dataPainters,
  ...chartPainters,
  ...formPainters,
  ...cardPainters,
};

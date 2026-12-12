/**
 * Follow-up edits (spec: editing). In edit mode the model answers with only the statements that
 * change; lang-core's mergeStatements folds them into the previous program (same name replaces,
 * new names are added, `name = null`-style deletes and garbage collection as the spec says).
 * The same renderer then draws the merged program, so the workbook diff touches only the cells
 * that changed: the sheet is patched in place, not redrawn.
 */
import { mergeStatements } from "@openuidev/lang-core";

/**
 * The program after applying `patch` (all of it, or while it streams, its complete lines only,
 * so a statement replaces the old one once it has fully arrived).
 */
export function patched(previous: string, patch: string, streaming: boolean): string {
  const text = streaming ? patch.slice(0, patch.lastIndexOf("\n") + 1) : patch;
  if (!text.trim()) return previous;
  return mergeStatements(previous, text);
}

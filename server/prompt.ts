/**
 * The system prompt for live mode: the full openuiLibrary spec plus the demo tools. With `edit`,
 * lang-core's edit mode: the model answers a follow-up with only the statements that change.
 */
import { generateSystemPrompt } from "@openuidev/lang-core";
import { demoToolSpecs } from "../demo/tools";
import { excelLibrary, excelPromptOptions } from "../src/library";

export function systemPrompt({ edit = false } = {}): string {
  return generateSystemPrompt({
    library: excelLibrary.toSpec(),
    promptOptions: { ...excelPromptOptions, tools: demoToolSpecs, editMode: edit },
  });
}

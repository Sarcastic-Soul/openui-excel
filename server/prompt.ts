/** The system prompt for live mode: the full openuiLibrary spec plus the demo tools. */
import { generateSystemPrompt } from "@openuidev/lang-core";
import { demoToolSpecs } from "../demo/tools";
import { excelLibrary, excelPromptOptions } from "../src/library";

export function systemPrompt(): string {
  return generateSystemPrompt({
    library: excelLibrary.toSpec(),
    promptOptions: { ...excelPromptOptions, tools: demoToolSpecs },
  });
}

import type { ActionEvent, OpenUIError } from "@openuidev/lang-core";
import { readFileSync } from "node:fs";
import { createDemoTools } from "../demo/tools";
import { chunk } from "../src/app/session";
import { FakeWorkbook } from "../src/fake/fake-workbook";
import { SheetRenderer, type SheetRendererOptions } from "../src/render/renderer";

export const demo = (name: string) => readFileSync(new URL(`../demo/programs/${name}.oui`, import.meta.url), "utf8");

/** Let queries, effects and re-renders finish. */
export async function settle(renderer: SheetRenderer, rounds = 6) {
  for (let i = 0; i < rounds; i++) {
    await new Promise((r) => setTimeout(r, 2));
    await renderer.settled();
  }
}

/** Render a program into a fresh fake workbook (streamed in chunks when `stream` is set). */
export async function mount(program: string, options: Partial<SheetRendererOptions> & { stream?: number } = {}) {
  const workbook = new FakeWorkbook();
  const events: ActionEvent[] = [];
  let errors: OpenUIError[] = [];
  const renderer = new SheetRenderer({
    port: workbook,
    clickDebounceMs: 0,
    toolProvider: createDemoTools(1),
    onAction: (e) => events.push(e),
    onError: (e) => (errors = e),
    ...options,
  });
  if (options.stream) {
    let text = "";
    for (const part of chunk(program, options.stream)) {
      text += part;
      renderer.update(text, true);
      await renderer.settled();
    }
  }
  renderer.update(program, false);
  await settle(renderer);
  const sheet = () => workbook.sheet("OpenUI");
  /** The cell holding a workbook name. */
  const named = (name: string) => {
    const ref = workbook.resolveName(name);
    if (!ref) throw new Error(`no name ${name}`);
    return ref.address;
  };
  const click = async (label: string | RegExp) => {
    const address = workbook.find(label, "OpenUI");
    if (!address) throw new Error(`no cell ${label}`);
    workbook.click(address, "OpenUI");
    await settle(renderer);
  };
  const type = async (address: string, value: string | number | boolean) => {
    const ok = workbook.edit(address, value, "OpenUI");
    await settle(renderer);
    return ok;
  };
  return { workbook, renderer, events, errors: () => errors, sheet, named, click, type };
}

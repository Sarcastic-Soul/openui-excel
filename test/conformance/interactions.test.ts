// Level 2 of the OpenUI 1.0 conformance cases (spec/fixtures/1.0/README.md, "Action and form
// cases"), run through the sheet renderer and the fake workbook: a `click` is a click on the
// button's cell, a `type` is typing into the input's cell. Follows react-lang's
// conformance.interactions.test.tsx (MIT), with sheet painters in place of React test renderers.
import fs from "node:fs";
import path from "node:path";
import { isDeepStrictEqual } from "node:util";
import type { ActionEvent } from "@openuidev/lang-core";
import { afterAll, describe, expect, it } from "vitest";
import { FakeWorkbook } from "../../src/fake/fake-workbook";
import { SheetRenderer } from "../../src/render/renderer";
import { cells, dirs, FIXTURES, library, read } from "./fixture-library";

type Dict = Record<string, unknown>;

// ─── Running a case ───

const json = (v: unknown) => (v === undefined ? null : JSON.parse(JSON.stringify(v)));
const same = (a: unknown, b: unknown) => isDeepStrictEqual(json(a), json(b));
const show = JSON.stringify;

async function settle(renderer: SheetRenderer) {
  for (let i = 0; i < 5; i++) {
    await new Promise((r) => setTimeout(r, 0));
    await renderer.settled();
  }
}

export async function runInteractions(program: string, { interactions: steps, expected }: { interactions: Dict[]; expected: Dict }) {
  cells.clear();
  const events: Dict[] = [];
  const toolCalls: Dict[] = [];
  const tools: Record<string, (args: Dict) => Promise<unknown>> = {};
  const setTool = (name: string, result: unknown) => {
    tools[name] = async (args) => (toolCalls.push({ tool: name, args: json(args) }), json(result));
  };
  let i = 0;
  for (; i < steps.length && "tool" in steps[i]; i++) setTool(steps[i].tool as string, steps[i].result);

  const workbook = new FakeWorkbook();
  const renderer = new SheetRenderer({
    port: workbook,
    clickDebounceMs: 0,
    library,
    toolProvider: tools,
    onAction: (e: ActionEvent) => events.push(e as unknown as Dict),
  });
  const diffs: string[] = [];
  try {
    renderer.update(program, false);
    await settle(renderer);
    for (; i < steps.length; i++) {
      const s = steps[i];
      if ("tool" in s) {
        setTool(s.tool as string, s.result);
        continue;
      }
      const [id, text] = "type" in s ? (s.type as [string, string]) : [s.click as string, ""];
      const address = cells.get(id);
      if (!address) {
        diffs.push(`step ${i}: nothing drawn for ${id}`);
        break;
      }
      if ("type" in s) {
        if (!workbook.edit(address, text, "OpenUI")) diffs.push(`step ${i}: the cell refused ${show(text)}`);
      } else {
        workbook.click(address, "OpenUI");
      }
      await settle(renderer);
    }

    const want = (expected.events as Dict[]) ?? [];
    const eventsOk = want.length === events.length && want.every((w, k) => Object.entries(w).every(([key, v]) => same(v, events[k][key])));
    if (!eventsOk) diffs.push(`events: expected ${show(want)}, got ${show(json(events))}`);
    for (const [key, v] of Object.entries((expected.state as Dict) ?? {})) {
      const got = renderer.view?.store.get(key);
      if (!same(v, got)) diffs.push(`state ${key}: expected ${show(v)}, got ${show(got)}`);
    }
    const calls = toolCalls.filter((c, k) => k === 0 || !same(c, toolCalls[k - 1]));
    if (expected.toolCalls && !same(expected.toolCalls, calls)) diffs.push(`toolCalls: expected ${show(expected.toolCalls)}, got ${show(calls)}`);
  } finally {
    renderer.dispose();
  }
  return diffs;
}

// ─── Registration ───

const results: Record<string, { status: string; diffs?: string[] }> = {};

describe("OpenUI conformance fixtures (interactions, in a sheet)", () => {
  for (const area of dirs()) {
    for (const name of dirs(area)) {
      if (!fs.existsSync(path.join(FIXTURES, area, name, "interactions.json"))) continue;
      const id = `${area}/${name}#interactions`;
      it(id, async () => {
        const diffs = await runInteractions(read(area, name, "input.oui"), JSON.parse(read(area, name, "interactions.json")));
        results[id] = diffs.length ? { status: "fail", diffs } : { status: "pass" };
        if (diffs.length) expect.fail(`${id}\n  ${diffs.join("\n  ")}`);
      });
    }
  }

  afterAll(() => {
    const report = process.env.OPENUI_CONFORMANCE_REPORT;
    if (report) fs.writeFileSync(report.replace(/(\.json)?$/, ".interactions.json"), JSON.stringify(results, null, 2) + "\n");
  });
});

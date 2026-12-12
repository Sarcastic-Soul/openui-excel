// Level 1 of the OpenUI 1.0 conformance cases run through the sheet renderer itself (not only
// lang-core): each program streams into a SheetRenderer over the fake workbook, and the tree it
// painted, its errors, its parse meta and its state are compared with expected.json. Editing
// cases render input.oui, then apply patch.oui the way a follow-up does (src/app/editing.ts):
// same renderer, merged program, sheet patched in place.
//
// A second pass renders every case with the real 82-component library: nothing may throw, the
// fake workbook (strict like Excel) must accept every batch, and no painter may fail.
import fs from "node:fs";
import path from "node:path";
import { evaluate, type Library, type OpenUIError } from "@openuidev/lang-core";
import { excelLibrary } from "../../src/library";
import type { SheetPainter } from "../../src/render/scope";
import { afterAll, describe, expect, it } from "vitest";
import { patched } from "../../src/app/editing";
import { FakeWorkbook } from "../../src/fake/fake-workbook";
import { SheetRenderer } from "../../src/render/renderer";
import { chunk } from "../../src/app/session";
import { dirs, FIXTURES, library, read } from "./fixture-library";
import { actionParamNames, asSet, claims, same, summarize } from "./summary";

type Dict = Record<string, unknown>;

const spec = JSON.parse(read("library.json")) as { schema: { actions?: Record<string, { params: { properties?: Dict } }> } };
Object.assign(
  actionParamNames,
  Object.fromEntries(Object.entries(spec.schema.actions ?? {}).map(([name, a]) => [name, Object.keys(a.params.properties ?? {})])),
);

const pending = new Proxy({} as Record<string, () => Promise<unknown>>, {
  get: () => () => new Promise(() => {}),
  has: () => true,
});

async function settle(renderer: SheetRenderer) {
  for (let i = 0; i < 5; i++) {
    await new Promise((r) => setTimeout(r, 0));
    await renderer.settled();
  }
}

/** Render a case through a SheetRenderer; returns the renderer, its last errors and the workbook. */
async function render(files: Record<string, string>, lib: Library<SheetPainter> = library, placeholders = false) {
  const workbook = new FakeWorkbook();
  let errors: OpenUIError[] = [];
  const renderer = new SheetRenderer({
    port: workbook,
    library: lib,
    placeholders,
    clickDebounceMs: 0,
    // At stream end no fetch has returned: every tool exists and never answers.
    toolProvider: pending,
    // The renderer also reports unresolved references as errors; the spec lists them under
    // `unresolved` (compared below), so they are left out of `errors` here.
    onError: (e) => (errors = e.filter((x) => (x.code as string) !== "unresolved-reference")),
  });
  const failures: unknown[] = [];
  const apply = workbook.apply.bind(workbook);
  workbook.apply = (ops) => apply(ops).catch((e) => void failures.push(e));
  let statements: string[] | undefined;
  if (files["chunks.json"]) {
    let text = "";
    for (const part of JSON.parse(files["chunks.json"]) as string[]) {
      text += part;
      renderer.update(text, true);
      await renderer.settled();
    }
    renderer.update(text, false);
  } else if (files["patch.oui"] !== undefined) {
    const input = files["input.oui"];
    renderer.update(input, false);
    await settle(renderer);
    // The follow-up streams in; the sheet is patched as complete statements arrive.
    let patch = "";
    for (const part of chunk(files["patch.oui"], 16)) {
      patch += part;
      renderer.update(patched(input, patch, true), true);
      await renderer.settled();
    }
    const merged = patched(input, files["patch.oui"], false);
    statements = merged.split("\n").flatMap((l) => /^(\$?\w+)\s*=(?!=)/.exec(l)?.[1] ?? []);
    renderer.update(merged, false);
  } else {
    renderer.update(files["input.oui"], false);
  }
  await settle(renderer);
  return { renderer, errors: () => errors, workbook, statements, failures };
}

const cases = dirs().flatMap((area) => dirs(area).map((name) => `${area}/${name}`));
const filesOf = (id: string) => Object.fromEntries(fs.readdirSync(path.join(FIXTURES, id)).map((f) => [f, read(id, f)]));
const programCases = cases.filter((id) => !fs.existsSync(path.join(FIXTURES, id, "validation.json")));
const results: Record<string, string[]> = {};

describe("conformance level 1 through the sheet renderer", () => {
  for (const id of programCases) {
    it(id, async () => {
      const files = filesOf(id);
      const expected = JSON.parse(files["expected.json"]) as Dict;
      const { renderer, errors, statements, failures } = await render(files);
      const meta = renderer.parseResult?.meta;
      const store = renderer.view?.store;
      const ctx = { getState: (n: string) => store?.get(n) ?? null, resolveRef: () => null };
      const actual: Dict = {
        root: summarize(renderer.tree?.root ?? null, (ast) => evaluate(ast as never, ctx as never)),
        errors: errors().map(({ code, statementId }) => ({ code, statementId })),
        errorObjects: errors(),
        unresolved: meta?.unresolved ?? [],
        orphans: meta?.orphaned ?? [],
        incomplete: meta?.incomplete ?? false,
        state: Object.fromEntries(Object.keys((expected.state as Dict) ?? {}).map((k) => [k, store?.get(k) ?? null])),
        statements,
      };
      const checks: Record<string, (w: unknown, g: unknown) => boolean> = {
        root: same,
        errors: (w, g) => (w as Dict[]).length === (g as Dict[]).length && claims(w as Dict[], g as Dict[]),
        errorObjects: (w, g) => claims(w as Dict[], g as Dict[]),
        unresolved: (w, g) => same(asSet(w), asSet(g)),
        orphans: (w, g) => same(asSet(w), asSet(g)),
        incomplete: same,
        state: same,
        statements: same,
      };
      const diffs = Object.entries(checks)
        .filter(([k]) => k in expected)
        .filter(([k, ok]) => !ok(expected[k], actual[k]))
        .map(([k]) => `${k}: expected ${JSON.stringify(expected[k])}, got ${JSON.stringify(actual[k])}`);
      if (failures.length) diffs.push(`workbook refused a batch: ${String(failures[0])}`);
      results[id] = diffs;
      if (diffs.length) expect.fail(`${id}\n  ${diffs.join("\n  ")}`);
      renderer.dispose();
    });
  }

  afterAll(() => {
    const report = process.env.OPENUI_SHEET_CONFORMANCE_REPORT;
    if (report) fs.writeFileSync(report, JSON.stringify(results, null, 2) + "\n");
  });
});

describe("every conformance program with the 82-component library", () => {
  for (const id of programCases) {
    it(id, async () => {
      const files = filesOf(id);
      const { renderer, errors, failures, workbook } = await render(files, excelLibrary, true);
      expect(failures).toEqual([]);
      expect(errors().filter((e) => e.code === "render-error")).toEqual([]);
      // The sheet exists and the workbook model is well formed.
      expect(workbook.sheets.has("OpenUI")).toBe(true);
      renderer.dispose();
    });
  }
});

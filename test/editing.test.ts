// Follow-up edits patch the sheet in place; unknown components show as [Name].
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { patched } from "../src/app/editing";
import { safeUrl } from "../src/app/panel";
import { Session } from "../src/app/session";
import { createDemoTools } from "../demo/tools";
import { FakeWorkbook } from "../src/fake/fake-workbook";
import { demo, mount, settle } from "./helpers";

const patch = readFileSync(new URL("../demo/patches/planner.oui", import.meta.url), "utf8");

describe("follow-up edits", () => {
  it("merge only the statements the patch sends", () => {
    const merged = patched(demo("planner"), patch, false);
    expect(merged).toContain('header = CardHeader("Regional sales planner (12-month view)"');
    expect(merged).toContain("marginCard = Card(");
    expect(merged).toContain("ordersTable = Table(");
    // While streaming, a half-sent statement does not replace the old one yet.
    const half = patch.slice(0, patch.indexOf("\n") + 6);
    expect(patched(demo("planner"), half, true)).toContain(patch.split("\n")[0]);
    expect(patched(demo("planner"), half, true)).toContain('$months = "6"');
  });

  it("patch the sheet in place: no reset, typed values kept, only changed cells written", async () => {
    const workbook = new FakeWorkbook();
    const session = new Session(workbook, {}, createDemoTools(1));
    await session.replay(demo("planner"), { chunkSize: 400, delayMs: 0 });
    const renderer = session.renderer!;
    await settle(renderer);
    const units = workbook.resolveName("state_units")!.address;
    workbook.edit(units, 200, "OpenUI");
    await settle(renderer);
    const before = workbook.batches.length;
    const cellsBefore = new Map(workbook.sheet("OpenUI").cells);

    await session.replayEdit(patch, { chunkSize: 400, delayMs: 0 });
    await settle(renderer);
    expect(session.renderer).toBe(renderer);
    const after = workbook.batches.slice(before).flat();
    expect(after.some((op) => op.op === "sheet" && op.reset)).toBe(false);
    expect(workbook.find("Regional sales planner (12-month view)", "OpenUI")).not.toBeNull();
    expect(workbook.find("Margin at 30%", "OpenUI")).not.toBeNull();
    expect(workbook.value(units, "OpenUI")).toBe(200);
    // Not a redraw: the orders table keeps its place, header and Excel table; it only grows
    // because the patch changed $months to 12 and the query ran again.
    const written = new Set(after.flatMap((op) => (op.op === "cells" && op.sheet === "OpenUI" ? op.cells.map(([a]) => a) : [])));
    expect(written.size).toBeLessThan(cellsBefore.size);
    const month = workbook.find("Month", "OpenUI")!;
    expect(written.has(month)).toBe(false);
    expect(after.filter((op) => op.op === "table")).toEqual([
      { op: "table", sheet: "OpenUI", name: "tbl_ordersTable", spec: { range: "B41:E53", style: "TableStyleMedium7" } },
    ]);
  });

  it("a follow-up that grows the table leaves no stale borders", async () => {
    const workbook = new FakeWorkbook();
    const session = new Session(workbook, {}, createDemoTools(1));
    await session.replay(demo("planner"), { chunkSize: 400, delayMs: 0 });
    await settle(session.renderer!);
    await session.replayEdit(patch, { chunkSize: 400, delayMs: 0 });
    await settle(session.renderer!);
    // The same program drawn from scratch.
    const fresh = await mount(patched(demo("planner"), patch, false));
    const borders = (cells: Map<string, { format?: { borders?: object } }>) =>
      Object.fromEntries([...cells].map(([a, c]) => [a, c.format?.borders ?? {}]).filter(([, b]) => Object.keys(b as object).length));
    expect(borders(workbook.sheet("OpenUI").cells)).toEqual(borders(fresh.sheet().cells));
  });
});

describe("unknown components and broken references", () => {
  it("draw [Name] and keep the rest", async () => {
    const t = await mount('root = Stack([Foo("x"), Bar([TextContent("inside")]), TextContent(nothere), TextContent("after")])');
    const values = Object.values(t.workbook.values("OpenUI"));
    expect(values).toEqual(expect.arrayContaining(["[Foo]", "[Bar]", "inside", "after"]));
    expect(t.errors().map((e) => e.code)).toEqual(expect.arrayContaining(["unknown-component", "null-required"]));
  });

  it("say why on the sheet when nothing valid is left", async () => {
    const t = await mount("root = Stack([TextContent(nothere)])");
    expect(t.workbook.find(/^Nothing to draw/, "OpenUI")).not.toBeNull();
    expect(t.workbook.find(/required field/, "OpenUI")).not.toBeNull();
  });
});

describe("links", () => {
  it("@OpenUrl opens only http(s)", () => {
    expect(safeUrl("https://openui.com/docs")).toBe("https://openui.com/docs");
    expect(safeUrl("http://example.com")).toBe("http://example.com/");
    for (const bad of ["javascript:alert(1)", "data:text/html,hi", "file:///etc/passwd", "not a url", ""]) expect(safeUrl(bad)).toBeNull();
  });

  it("a markdown link keeps its URL as the cell's hyperlink", async () => {
    const t = await mount('root = Stack([TextContent("Read [the docs](https://openui.com/docs)"), MarkDownRenderer("- see [site](https://example.com)")])');
    const cells = [...t.sheet().cells.values()];
    expect(cells.find((c) => c.value === "Read the docs")?.link).toBe("https://openui.com/docs");
    expect(cells.find((c) => String(c.value).includes("see site"))?.link).toBe("https://example.com");
  });
});

describe("number display", () => {
  it("EntityList numbers get thousands separators", async () => {
    const t = await mount('root = Stack([EntityList([{left: "Revenue", right: "1234567", rightVariant: "number"}])])');
    const cell = t.sheet().cells.get(t.workbook.find(1234567, "OpenUI")!)!;
    expect(cell.format?.numberFormat).toBe("#,##0");
  });
});

// Excel behaviors the fake workbook copies, so the renderer is tested against them.
import { describe, expect, it } from "vitest";
import { createDemoTools } from "../demo/tools";
import { Session } from "../src/app/session";
import { FakeWorkbook } from "../src/fake/fake-workbook";
import { unboundedNumberFormula } from "../src/office/office-workbook";
import { BYTE_BUDGET, estimateBytes, groupRuns, sliceRuns } from "../src/office/slices";
import { excelRef } from "../src/sheet/address";
import { excelCoerces, excelValue } from "../src/sheet/coercion";
import { diffModels, emptyModel, emptySheet } from "../src/sheet/model";
import type { CellSpec } from "../src/sheet/types";
import { demo, mount, settle } from "./helpers";

describe("active sheet", () => {
  it("the UI sheet is active after the first render, not the data sheet", async () => {
    const t = await mount(demo("planner"));
    expect(t.workbook.activeSheet).toBe("OpenUI");
    const reset = t.workbook.batches[0].filter((o) => o.op === "sheet");
    expect(reset.map((o) => [o.sheet, "activate" in o && o.activate])).toEqual([
      ["OpenUI", true],
      ["OpenUI Data", false],
    ]);
  });
});

describe("text Excel would coerce", () => {
  it("knows what Excel turns into numbers, dates and booleans", () => {
    for (const s of ["007", "1/2", "12%", "2024-01-05", "$3,000", "(5)", "1e3", "TRUE", "10:30", "5-Jan", "Jan 5", "1,000"]) {
      expect(excelCoerces(s), s).toBe(true);
    }
    for (const s of ["Ada", "Q3", "T-101", "6 months", "v1.2.3", "Order #12", "ab12"]) expect(excelCoerces(s), s).toBe(false);
  });

  it("keeps such text as text (format @)", async () => {
    const t = await mount(
      'root = Stack([TextContent("007"), TextContent("1/2"), Table([Col("Code", ["007", "12%"]), Col("When", ["2024-01-05", "Jan 5"])]), TextContent("$" + 3000)])',
    );
    const values = Object.values(t.workbook.values("OpenUI"));
    for (const s of ["007", "1/2", "12%", "2024-01-05", "Jan 5", "$3000"]) expect(values, s).toContain(s);
    const cell = t.sheet().cells.get(t.workbook.find("007", "OpenUI")!)!;
    expect(cell.format?.numberFormat).toBe("@");
  });
});

describe("tables", () => {
  it("a table that changes width is converted to a range and all its cells are rewritten", () => {
    const a = emptyModel();
    const s = emptySheet();
    s.cells.set("B2", { value: "x", format: { bold: true } });
    s.cells.set("B3", { value: 1 });
    s.tables.set("t", { range: "B2:B3", style: "TableStyleMedium7" });
    a.sheets.set("S", s);
    const b = emptyModel();
    const s2 = emptySheet();
    s2.cells = new Map(s.cells);
    s2.cells.set("C2", { value: "y" });
    s2.cells.set("C3", { value: 2 });
    s2.tables.set("t", { range: "B2:C3", style: "TableStyleMedium7" });
    b.sheets.set("S", s2);
    const ops = diffModels(a, b);
    expect(ops.findIndex((o) => o.op === "table" && o.spec === null)).toBeLessThan(ops.findIndex((o) => o.op === "cells"));
    const cells = ops.find((o) => o.op === "cells") as { cells: [string, unknown][] };
    expect(cells.cells.map(([x]) => x).sort()).toEqual(["B2", "B3", "C2", "C3"]);
  });

  it("columns that stream in one by one end with the same table as one render", async () => {
    const program = 'root = Table([Col("Name", ["a", "b", "c"]), Col("Qty", [1, 2, 3], "number"), Col("Note", ["x", "y", "z"])])';
    const a = await mount(program, { stream: 5 });
    const b = await mount(program);
    expect(a.sheet().cells).toEqual(b.sheet().cells);
    expect(a.sheet().tables).toEqual(b.sheet().tables);
  });
});

describe("names", () => {
  it("are compared the way Excel returns them", () => {
    expect(excelRef("'OpenUI'!$C$5")).toBe("=OpenUI!$C$5");
    expect(excelRef("'OpenUI Data'!$A$1")).toBe("='OpenUI Data'!$A$1");
    expect(excelRef("=OpenUI!$C$5")).toBe("=OpenUI!$C$5");
  });

  it("the fake stores them as Excel does and still resolves them", async () => {
    const t = await mount(demo("planner"));
    expect(t.workbook.names.get("state_units")).toBe("=OpenUI!$D$7");
    expect(t.workbook.resolveName("state_units")).toEqual({ sheet: "OpenUI", address: "D7" });
  });
});

describe("button cells", () => {
  it("run on a mouse click, every click, but not when the keyboard moves onto them", async () => {
    const t = await mount(demo("planner"));
    const button = t.workbook.find("Explain this plan", "OpenUI")!;
    t.workbook.move(button, "OpenUI");
    await t.renderer.settled();
    expect(t.events).toHaveLength(0);
    t.workbook.click(button, "OpenUI");
    t.workbook.click(button, "OpenUI");
    await t.renderer.settled();
    expect(t.events).toHaveLength(2);
  });

  it("a double click counts once by default", async () => {
    const t = await mount(demo("planner"), { clickDebounceMs: 250 });
    const button = t.workbook.find("Explain this plan", "OpenUI")!;
    t.workbook.click(button, "OpenUI");
    t.workbook.click(button, "OpenUI");
    await t.renderer.settled();
    expect(t.events).toHaveLength(1);
  });
});

describe("borders", () => {
  it("a line inside a rewritten column run is cleared, as Excel draws it", async () => {
    const edge = { color: "#D0D7DE" };
    const workbook = new FakeWorkbook();
    const col = (rows: number, bottomAt: number | null): [string, CellSpec][] =>
      Array.from({ length: rows }, (_, i) => [`I${42 + i}`, { format: { borders: { right: edge, ...(42 + i === bottomAt ? { bottom: edge } : {}) } } }]);
    await workbook.apply([{ op: "sheet", sheet: "OpenUI", gridlines: false }, { op: "cells", sheet: "OpenUI", cells: col(7, 48) }]);
    expect(workbook.sheet("OpenUI").cells.get("I48")?.format?.borders?.bottom).toEqual(edge);
    // The card grew: I48 is now inside it, one run I42:I54 with only a right edge.
    await workbook.apply([{ op: "cells", sheet: "OpenUI", cells: col(13, null) }]);
    for (let r = 42; r <= 54; r++) expect(workbook.sheet("OpenUI").cells.get(`I${r}`)?.format?.borders, `I${r}`).toEqual({ right: edge });
  });

  it("cells with a top or bottom border are not grouped into a run", () => {
    const edge = { color: "#000000" };
    const runs = groupRuns(["B2", "B3", "B4"].map((a): [string, CellSpec] => [a, { format: { borders: { bottom: edge } } }]));
    expect(runs.map((r) => r.rows)).toEqual([1, 1, 1]);
  });
});

describe("batching for Excel on the web", () => {
  it("writes a column of same-format cells as one range", () => {
    const cells: [string, { value: number; format: { numberFormat: string } }][] = [];
    for (let r = 2; r < 302; r++) for (const c of ["B", "C"]) cells.push([`${c}${r}`, { value: r, format: { numberFormat: "#,##0" } }]);
    const runs = groupRuns(cells);
    expect(runs).toHaveLength(2);
    expect(runs[0]).toMatchObject({ address: "B2", rows: 300 });
  });

  it("a 300-row table renders", async () => {
    const rows = Array.from({ length: 300 }, (_, i) => i);
    const t = await mount(`root = Table([Col("N", [${rows.join(",")}], "number"), Col("Label", [${rows.map((r) => `"r${r}"`).join(",")}])])`);
    expect(t.sheet().tables.get("tbl_root")?.range).toBe("B2:C302");
  });
});

describe("round two: events, merged buttons, text, size", () => {
  it("a value typed while a batch is being written is not lost", async () => {
    const t = await mount(demo("planner"));
    t.workbook.latencyMs = 30;
    const units = t.named("state_units");
    const price = t.named("state_price");
    t.workbook.edit(units, 200, "OpenUI"); // starts a batch
    await new Promise((r) => setTimeout(r, 5));
    t.workbook.edit(price, 30, "OpenUI"); // typed during the batch: no event from Excel
    await settle(t.renderer, 12);
    expect(t.workbook.find("$6000", "OpenUI")).not.toBeNull();
  });

  it("a click on any cell of a merged button presses it", async () => {
    const t = await mount(demo("planner"));
    const anchor = t.workbook.find("Explain this plan", "OpenUI")!;
    const merge = [...t.sheet().merges].find((m) => m.startsWith(`${anchor}:`))!;
    expect(merge).toBeDefined();
    t.workbook.click(merge.split(":")[1], "OpenUI");
    await t.renderer.settled();
    expect(t.events).toHaveLength(1);
  });

  it("error text, comma decimals and formula-like text stay text, without a visible apostrophe", async () => {
    for (const s of ["#N/A", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "1,5", "=A1", "+12%", "-.5"]) expect(excelCoerces(s), s).toBe(true);
    expect(excelValue("+12%", "@")).toBe("+12%");
    expect(excelValue("=x", "@")).toBe("=x");
    expect(excelValue("+12%")).toBe("'+12%");
    const t = await mount('root = Stack([TextContent("#N/A"), TextContent("1,5"), TextContent("=A1")])');
    for (const s of ["#N/A", "1,5", "=A1"]) {
      const cell = t.sheet().cells.get(t.workbook.find(s, "OpenUI")!)!;
      expect(cell.format?.numberFormat, s).toBe("@");
    }
  });

  it("text over Excel's 32,767-character cell limit is cut, not refused", async () => {
    const t = await mount(`root = Stack([TextContent("${"x".repeat(40000)}")])`);
    const longest = Math.max(...Object.values(t.workbook.values("OpenUI")).map((v) => String(v).length));
    expect(longest).toBe(32767);
  });

  it("requests are cut by estimated size, even for huge cells", () => {
    const border = { color: "#000000" };
    const cells: [string, CellSpec][] = [];
    for (let r = 2; r < 2002; r++)
      for (const c of ["B", "C", "D", "E", "F", "G"]) cells.push([`${c}${r}`, { value: "y".repeat(300), format: { bold: r % 2 === 0, borders: { top: border, bottom: border } } }]);
    for (let r = 2; r < 202; r++) cells.push([`H${r}`, { value: "z".repeat(32000) }]);
    const slices = sliceRuns(groupRuns(cells));
    expect(slices.length).toBeGreaterThan(3);
    for (const slice of slices) {
      const bytes = slice.reduce((n, run) => n + estimateBytes(run), 0);
      expect(bytes <= BYTE_BUDGET || slice.length === 1).toBe(true);
    }
    expect(slices.flat().reduce((n, run) => n + run.rows, 0)).toBe(cells.length);
  });

  it("the data sheet is created only when something goes on it", async () => {
    const t = await mount('root = Stack([TextContent("hi")])');
    expect(t.workbook.sheets.has("OpenUI Data")).toBe(false);
    const p = await mount(demo("planner"));
    expect(p.workbook.sheets.has("OpenUI Data")).toBe(true);
  });

  it("IMAGE only for https; other URLs become a link", async () => {
    const t = await mount('root = Stack([Image("Logo", "http://example.com/logo.png"), Image("Chart", "https://example.com/c.png")])');
    const cells = [...t.sheet().cells.values()];
    expect(cells.find((c) => c.formula?.startsWith("=IMAGE("))?.formula).toContain("https://example.com/c.png");
    expect(cells.find((c) => c.link === "http://example.com/logo.png")).toBeDefined();
  });

  it("number rules without bounds are custom rules, not made-up limits", () => {
    expect(unboundedNumberFormula("decimal", "B5")).toBe("=ISNUMBER(B5)");
    expect(unboundedNumberFormula("wholeNumber", "B5")).toBe("=AND(ISNUMBER(B5),B5=INT(B5))");
  });

  it("unresolved references are reported with the errors", async () => {
    const t = await mount('root = Stack([TextContent(nothere), TextContent("ok")])');
    expect(t.errors().some((e) => (e.code as string) === "unresolved-reference" && e.message.includes("nothere"))).toBe(true);
  });

  it("every new replay activates the UI sheet; a follow-up does not", async () => {
    const workbook = new FakeWorkbook();
    const session = new Session(workbook, {}, createDemoTools(1));
    await session.replay(demo("planner"), { chunkSize: 400, delayMs: 0 });
    workbook.activeSheet = "Sheet1";
    await session.replay(demo("loan"), { chunkSize: 400, delayMs: 0 });
    expect(workbook.activeSheet).toBe("OpenUI");
    workbook.activeSheet = "Sheet1";
    await session.replayEdit('header = CardHeader("Edited")\n', { chunkSize: 400, delayMs: 0 });
    expect(workbook.activeSheet).toBe("Sheet1");
  });
});

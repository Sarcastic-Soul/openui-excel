// Excel behaviors the fake workbook copies, so the renderer is tested against them.
import { describe, expect, it } from "vitest";
import { groupRuns } from "../src/office/office-workbook";
import { excelRef } from "../src/sheet/address";
import { excelCoerces } from "../src/sheet/coercion";
import { diffModels, emptyModel, emptySheet } from "../src/sheet/model";
import { demo, mount } from "./helpers";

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

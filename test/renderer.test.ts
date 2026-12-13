import { describe, expect, it } from "vitest";
import { salesRows } from "../demo/tools";
import { cellsOf } from "../src/sheet/address";
import { demo, mount } from "./helpers";

describe("planner demo", () => {
  it("draws native objects: named inputs, validation, a table and a chart", async () => {
    const t = await mount(demo("planner"));
    const ui = t.sheet();
    expect(t.errors()).toEqual([]);
    for (const name of ["state_region", "state_units", "state_price", "state_months"]) expect(() => t.named(name)).not.toThrow();
    expect(t.workbook.value(t.named("state_units"), "OpenUI")).toBe(120);
    // The region dropdown is an in-cell list with the item labels.
    const region = t.workbook.validationAt(ui, t.named("state_region"));
    expect(region?.rule).toMatchObject({ kind: "list", items: ["All regions", "North", "South"] });
    expect([...ui.tables.keys()]).toEqual(["tbl_ordersTable"]);
    expect([...ui.charts.keys()]).toEqual(["chart_revenueChart"]);
    const chart = ui.charts.get("chart_revenueChart")!;
    expect(chart.kind).toBe("ColumnClustered");
    expect(chart.cache.series.map((s) => s.name)).toEqual(["Revenue", "Target"]);
    expect(chart.cache.series[0].values).toEqual(salesRows("all", 6).map((r) => r.revenue));
  });

  it("writes Excel formulas over the named state cells", async () => {
    const t = await mount(demo("planner"));
    const revenue = t.workbook.find("$3000", "OpenUI")!;
    expect(t.sheet().cells.get(revenue)?.formula).toBe('="$"&(state_units*state_price)');
    // months is a dropdown that shows labels ("6 months"), so it cannot be read as a number.
    const total = t.workbook.find("$18000", "OpenUI")!;
    expect(t.sheet().cells.get(total)?.formula).toBeUndefined();
  });

  it("a typed value flows into the runtime and dependent cells rewrite", async () => {
    const t = await mount(demo("planner"));
    expect(await t.type(t.named("state_units"), 200)).toBe(true);
    expect(t.renderer.view?.store.get("$units")).toBe("200");
    expect(t.workbook.find("$5000", "OpenUI")).not.toBeNull();
    expect(t.workbook.find("$30000", "OpenUI")).not.toBeNull();
  });

  it("validation refuses bad input like Excel's Stop alert", async () => {
    const t = await mount(demo("planner"));
    expect(await t.type(t.named("state_units"), -5)).toBe(false);
    expect(t.renderer.view?.store.get("$units")).toBe("120");
  });

  it("picking a dropdown label sets the item value and reruns the query", async () => {
    const t = await mount(demo("planner"));
    await t.type(t.named("state_region"), "North");
    expect(t.renderer.view?.store.get("$region")).toBe("north");
    const chart = t.sheet().charts.get("chart_revenueChart")!;
    expect(chart.cache.series[0].values).toEqual(salesRows("north", 6).map((r) => r.revenue));
    await t.type(t.named("state_months"), "12 months");
    const table = t.sheet().tables.get("tbl_ordersTable")!;
    const rows = cellsOf(table.range).length / 4;
    expect(rows).toBe(13);
  });

  it("button cells run their actions", async () => {
    const t = await mount(demo("planner"));
    await t.click("Explain this plan");
    expect(t.events.map((e) => e.type)).toEqual(["continue_conversation"]);
    expect(t.events[0].formName).toBe("plan");
    await t.type(t.named("state_units"), 7);
    await t.click("Reset");
    expect(t.renderer.view?.store.get("$units")).toBe("120");
  });

  it("tabs switch on click and draw the other chart", async () => {
    const t = await mount(demo("planner"));
    await t.click("Channel mix");
    const charts = [...t.sheet().charts.values()];
    expect(charts.map((c) => c.kind)).toEqual(["Doughnut"]);
  });

  it("streaming in small chunks ends in the same sheet as one render", async () => {
    for (const name of ["planner", "tickets", "signup", "showcase", "loan"]) {
      const a = await mount(demo(name), { stream: 9 });
      const b = await mount(demo(name));
      const [x, y] = [a.sheet(), b.sheet()];
      // Chart data blocks on the hidden data sheet keep the columns they got while streaming, so
      // only the chart's data is compared, not where it lives.
      const charts = (s: typeof x) => [...s.charts].map(([k, c]) => [k, c.kind, c.anchor, c.cache]);
      expect({ ...x, charts: charts(x) }, name).toEqual({ ...y, charts: charts(y) });
      expect(a.workbook.names, name).toEqual(b.workbook.names);
    }
  });
});

describe("tickets demo", () => {
  it("a row button runs @Set, the mutation, and the query again", async () => {
    const t = await mount(demo("tickets"));
    expect(t.workbook.find("T-101", "OpenUI")).not.toBeNull();
    // Click the Close button on T-101's row.
    const row = t.workbook.find("T-101", "OpenUI")!.replace(/^[A-Z]+/, "");
    const close = [...t.sheet().cells].find(([a, c]) => c.value === "Close" && a.replace(/^[A-Z]+/, "") === row)![0];
    t.workbook.click(close, "OpenUI");
    await new Promise((r) => setTimeout(r, 20));
    await t.renderer.settled();
    expect(t.renderer.view?.store.get("$ticketId")).toBe("T-101");
    const table = t.sheet().tables.get("tbl_ticketTable")!;
    const ids = cellsOf(table.range).map((a) => t.sheet().cells.get(a)?.value);
    expect(ids).not.toContain("T-101");
    expect(ids).toContain("T-102");
    expect(t.workbook.find("You closed T-101.", "OpenUI")).not.toBeNull();
  });
});

describe("signup demo", () => {
  it("checkbox groups are native checkboxes that write form state", async () => {
    const t = await mount(demo("signup"));
    const ui = t.sheet();
    const boxes = [...ui.checkboxes];
    expect(boxes.length).toBe(5);
    const charts = boxes.find((a) => ui.cells.get(a)?.value === false)!;
    t.workbook.toggle(charts, "OpenUI");
    await new Promise((r) => setTimeout(r, 10));
    await t.renderer.settled();
    const topics = t.renderer.view?.getFieldValue("signup", "topics");
    expect(topics).toMatchObject({ sheets: true, charts: true });
  });

  it("Register with empty required fields shows errors and sends nothing", async () => {
    const t = await mount(demo("signup"));
    await t.click("Register");
    expect(t.events).toEqual([]);
    expect(t.workbook.find(/required/i, "OpenUI")).not.toBeNull();
  });

  it("Register with valid fields sends the form state", async () => {
    const t = await mount(demo("signup"));
    await t.type(t.named("form_signup_name"), "Ada Lovelace");
    await t.type(t.named("form_signup_email"), "ada@example.com");
    await t.type(t.named("form_signup_arrival"), "2026-12-20");
    await t.click("Register");
    expect(t.events.map((e) => e.type)).toEqual(["continue_conversation"]);
    expect(t.events[0].formState).toBeTruthy();
  });
});

describe("loan demo", () => {
  it("every total is a formula", async () => {
    const t = await mount(demo("loan"));
    const formulas = [...t.sheet().cells.values()].filter((c) => c.formula).map((c) => c.formula);
    expect(formulas).toEqual(
      expect.arrayContaining(['=""&(state_years*12)', '="$"&INT(((state_amount*state_rate)/100)+0.5)']),
    );
  });
});

describe("streaming", () => {
  it("disables buttons and controls until the stream ends", async () => {
    const t = await mount(demo("planner"));
    t.renderer.update(demo("planner"), true);
    await t.renderer.settled();
    const before = t.events.length;
    t.workbook.click(t.workbook.find("Explain this plan", "OpenUI")!, "OpenUI");
    await t.renderer.settled();
    expect(t.events.length).toBe(before);
  });

  it("adds a chart only once a series has values (no empty chart with Series1 legends)", async () => {
    const empty = await mount('root = Stack([BarChart(["Jan", "Feb"], [Series("Revenue", []), Series("Target", [])]), TextContent("below")])');
    expect(empty.sheet().charts.size).toBe(0);
    const full = await mount('root = Stack([BarChart(["Jan", "Feb"], [Series("Revenue", [1, 2]), Series("Target", [3, 4])]), TextContent("below")])');
    expect(full.sheet().charts.size).toBe(1);
    // The rows stay reserved, so what is under the chart does not move when the data arrives.
    expect(empty.workbook.find("below", "OpenUI")).toBe(full.workbook.find("below", "OpenUI"));
    // Streaming the planner: its query is still running at first, yet no chart is ever empty.
    const t = await mount(demo("planner"), { stream: 60 });
    const charts = t.workbook.batches.flat().flatMap((op) => (op.op === "chart" && op.spec ? [op.spec] : []));
    expect(charts.length).toBeGreaterThan(0);
    for (const spec of charts) expect(spec.cache.series.some((s) => s.values.some((v) => v !== null))).toBe(true);
  });

  it("no cell gets the Input style while streaming unless it is an input", async () => {
    const t = await mount(demo("planner"), { stream: 60 });
    const final = new Set([...t.sheet().cells].filter(([, c]) => c.format?.fill === "#FFCC99").map(([a]) => a));
    const ever = new Set(
      t.workbook.batches.flat().flatMap((op) => (op.op === "cells" && op.sheet === "OpenUI" ? op.cells.filter(([, c]) => c?.format?.fill === "#FFCC99").map(([a]) => a) : [])),
    );
    expect(final.size).toBeGreaterThan(0);
    expect([...ever].filter((a) => !final.has(a))).toEqual([]);
    // A variable no input binds still gets an Input-style cell in the state panel at the end.
    const s = await mount('$n = 3\nroot = Stack([TextContent("n is " + $n)])', { stream: 5 });
    expect(s.sheet().cells.get(s.named("state_n"))?.format?.fill).toBe("#FFCC99");
  });

  it("an incomplete program draws what it can and never throws", async () => {
    const text = demo("showcase");
    for (const cut of [40, 300, 900, 1500, text.length - 5]) {
      const t = await mount(text.slice(0, cut), {});
      expect(t.sheet().cells.size).toBeGreaterThan(0);
    }
  });
});

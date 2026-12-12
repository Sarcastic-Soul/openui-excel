import { createParser, type ElementNode } from "@openuidev/lang-core";
import { openuiLibrary, openuiPromptOptions } from "@openuidev/react-ui/genui-lib";
import { describe, expect, it } from "vitest";
import { FakeWorkbook, FakeWorkbookError, passes } from "../src/fake/fake-workbook";
import { toExcelFormula } from "../src/formulas/translate";
import { excelLibrary } from "../src/library";
import { openuiPromptOptions as vendoredOptions } from "../src/library/openui-schemas.generated";
import { cellAddress, cellsOf, colIndex, colName, parseRange, sheetRef } from "../src/sheet/address";
import { diffModels, emptyModel, emptySheet } from "../src/sheet/model";

describe("vendored library", () => {
  it("has the same prompt spec as @openuidev/react-ui 0.20.3's openuiLibrary", () => {
    expect(JSON.parse(JSON.stringify(excelLibrary.toSpec()))).toEqual(JSON.parse(JSON.stringify(openuiLibrary.toSpec())));
    expect(vendoredOptions).toEqual(JSON.parse(JSON.stringify(openuiPromptOptions)));
  });
});

describe("addresses", () => {
  it("converts columns and ranges", () => {
    expect([0, 25, 26, 701, 702].map(colName)).toEqual(["A", "Z", "AA", "ZZ", "AAA"]);
    expect(colIndex("AA")).toBe(26);
    expect(cellAddress(1, 4)).toBe("B5");
    expect(parseRange("B2:C3")).toEqual({ col: 1, row: 1, col2: 2, row2: 2 });
    expect(cellsOf("A1:B2")).toEqual(["A1", "B1", "A2", "B2"]);
    expect(sheetRef("It's", "B2")).toBe("'It''s'!$B$2");
  });
});

describe("model diff", () => {
  it("first apply resets the sheet; later applies only send changes", () => {
    const a = emptyModel();
    const s = emptySheet();
    s.cells.set("A1", { value: 1 });
    s.cells.set("A2", { value: "x" });
    a.sheets.set("S", s);
    const first = diffModels(null, a);
    expect(first[0]).toMatchObject({ op: "sheet", sheet: "S", reset: true });

    const b = emptyModel();
    const t = emptySheet();
    t.cells.set("A1", { value: 2 });
    b.sheets.set("S", t);
    const ops = diffModels(a, b);
    expect(ops).toHaveLength(1);
    expect(ops[0]).toMatchObject({ op: "cells", sheet: "S" });
    const cells = (ops[0] as { cells: [string, unknown][] }).cells;
    expect(new Map(cells)).toEqual(new Map<string, unknown>([["A1", { value: 2 }], ["A2", null]]));
  });
});

describe("fake workbook", () => {
  it("rejects what Excel rejects", async () => {
    const wb = new FakeWorkbook();
    await wb.apply([{ op: "sheet", sheet: "S", reset: true, gridlines: false }]);
    await expect(wb.apply([{ op: "merge", sheet: "S", range: "A1:B2" }, { op: "merge", sheet: "S", range: "B2:C3" }])).rejects.toThrow(FakeWorkbookError);
    await expect(wb.apply([{ op: "name", name: "A1", ref: "'S'!$A$1" }])).rejects.toThrow(FakeWorkbookError);
  });

  it("checks data validation like a Stop alert", () => {
    const list = { rule: { kind: "list" as const, source: "a,b", items: ["a", "b"] } };
    expect(passes(list, "a")).toBe(true);
    expect(passes(list, "c")).toBe(false);
    const range = { rule: { kind: "decimal" as const, min: 0, max: 10 } };
    expect(passes(range, 5)).toBe(true);
    expect(passes(range, 11)).toBe(false);
    expect(passes(range, "")).toBe(true);
  });
});

describe("formula translation", () => {
  const cells: Record<string, unknown> = { $a: "3", $b: "4", $name: "Ada", $on: true };
  const parser = createParser(excelLibrary.toJSONSchema(), "Stack");
  // The raw (unevaluated) prop AST, as the renderer reads it.
  const ast = (src: string) => (parser.parse(`root = TextContent(${src})`).root as ElementNode).props.text;
  const tr = (src: string) =>
    toExcelFormula(ast(src), (v) => (v in cells ? { name: `state_${v.slice(1)}`, value: cells[v] } : undefined));

  it("writes formulas Excel computes the same way", () => {
    expect(tr("$a * $b")).toBe("=(state_a*state_b)");
    expect(tr('"Total: " + $a * 2')).toBe('="Total: "&(state_a*2)');
    expect(tr("$a / 2")).toBe("=(state_a/2)");
    expect(tr("$a / $b")).toBe("=IF(state_b=0,0,state_a/state_b)");
    expect(tr("@Round($a / 3, 2)")).toBe("=INT((state_a/3)*10^2+0.5)/10^2");
    expect(tr('$name == "Ada" ? "hi" : "bye"')).toBe('=IF(EXACT(state_name,"Ada"),"hi","bye")');
  });

  it("falls back where Excel would differ", () => {
    expect(tr("$name * 2")).toBeNull(); // #VALUE! in Excel, 0 in OpenUI
    expect(tr('"on: " + $on')).toBeNull(); // TRUE vs true
    expect(tr("1 + 2")).toBeNull(); // no $variable: nothing to keep live
    expect(tr("$missing + 1")).toBeNull();
  });
});

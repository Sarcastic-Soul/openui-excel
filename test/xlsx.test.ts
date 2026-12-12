// The drawn sheet as a real .xlsx: exceljs reads it back, and LibreOffice (when installed)
// opens it with no cached formula results, calculates every formula, and must get the values the
// OpenUI runtime computed, before and after a state change.
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, rmSync } from "node:fs";
import { join, resolve } from "node:path";
import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { formulaCells, toXlsx } from "../src/xlsx/export";
import { demo, mount } from "./helpers";

const SOFFICE = "/usr/bin/soffice";
const DIR = resolve(import.meta.dirname, "../.scratch/xlsx-test");

/** Recalculate in LibreOffice and read the first sheet's values back as CSV. */
function recalc(file: string): Map<string, string> {
  const profile = `file://${join(DIR, "lo-profile")}`;
  execFileSync(SOFFICE, [`-env:UserInstallation=${profile}`, "--headless", "--convert-to", "csv:Text - txt - csv (StarCalc):44,34,76,1", "--outdir", DIR, file], { stdio: "ignore", timeout: 120_000 });
  const csv = readFileSync(file.replace(/\.xlsx$/, ".csv"), "utf8");
  const out = new Map<string, string>();
  csv.split("\n").forEach((line, row) => {
    // Values here never contain commas or quotes except where quoted.
    const cells = line.match(/("([^"]|"")*"|[^,]*)(,|$)/g) ?? [];
    cells.forEach((raw, col) => {
      const v = raw.replace(/,$/, "").replace(/^"|"$/g, "").replace(/""/g, '"');
      if (v !== "") out.set(`${String.fromCharCode(65 + col)}${row + 1}`, v);
    });
  });
  return out;
}

const shown = (v: unknown) => (typeof v === "number" ? String(+v.toPrecision(15)) : String(v ?? ""));

describe("xlsx export", () => {
  it("writes a file exceljs reads back with names, tables, validation and formulas", async () => {
    const t = await mount(demo("planner"));
    const book = toXlsx(t.workbook.toModel());
    const buffer = await book.xlsx.writeBuffer();
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(buffer as ArrayBuffer);
    const ws = back.getWorksheet("OpenUI")!;
    expect(back.definedNames.getRanges("state_units").ranges[0]).toMatch(/OpenUI'?!\$D\$7/);
    expect(ws.getCell("D6").dataValidation?.type).toBe("list");
    expect(Object.keys((ws as unknown as { tables: object }).tables)).toContain("tbl_ordersTable");
    const formulas = [...formulaCells(t.workbook.toModel(), "OpenUI").keys()];
    expect(formulas.length).toBeGreaterThan(3);
    for (const a of formulas) expect(ws.getCell(a).formula).toBeTruthy();
  });

  it.skipIf(!existsSync(SOFFICE))("LibreOffice computes every formula to the runtime's value", { timeout: 240_000 }, async () => {
    rmSync(DIR, { recursive: true, force: true });
    mkdirSync(DIR, { recursive: true });
    const inputs: Record<string, string> = { planner: "state_units", loan: "state_years", budget: "state_food" };
    for (const [name, units] of Object.entries(inputs)) {
      const t = await mount(demo(name));
      const check = async (tag: string) => {
        const model = t.workbook.toModel();
        const file = join(DIR, `${name}-${tag}.xlsx`);
        await toXlsx(model, { withoutResults: true }).xlsx.writeFile(file);
        const got = recalc(file);
        const want = formulaCells(model, "OpenUI");
        expect(want.size, name).toBeGreaterThan(0);
        for (const [address, value] of want) expect(got.get(address) ?? "", `${name} ${tag} ${address}`).toBe(shown(value));
      };
      await check("start");
      // Change one input in the runtime: the export must still agree after the rewrite.
      await t.type(t.named(units), 1717);
      await check("edited");
    }
  });
});

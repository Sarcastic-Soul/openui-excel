/**
 * Writes a workbook model (what the renderer drew) to a real .xlsx with exceljs: values,
 * formulas, named cells, merges, formats, column widths, row heights, data validation and
 * tables. exceljs cannot write charts or cell checkboxes, so charts are left out and checkboxes
 * stay TRUE/FALSE cells. Used to check that the sheet opens in a spreadsheet app and that the
 * formulas compute what the OpenUI runtime computed (test/xlsx.test.ts recalculates in LibreOffice).
 */
import ExcelJS from "exceljs";
import { cellAddress, cellsOf, parseRange } from "../sheet/address";
import type { WorkbookModel } from "../sheet/model";
import type { BorderEdge, CellFormat } from "../sheet/types";

const argb = (hex: string) => `FF${hex.replace("#", "").toUpperCase()}`;

export interface ExportOptions {
  /** Leave out cached formula results, so the app opening the file must calculate them. */
  withoutResults?: boolean;
}

export function toXlsx(model: WorkbookModel, options: ExportOptions = {}): ExcelJS.Workbook {
  const book = new ExcelJS.Workbook();
  book.creator = "OpenUI for Excel";
  for (const [name, sheet] of model.sheets) {
    // A blank default sheet (the fake's "Sheet1") is left out.
    if (!sheet.cells.size && !sheet.tables.size && !sheet.charts.size) continue;
    const ws = book.addWorksheet(name, {
      properties: sheet.tabColor ? { tabColor: { argb: argb(sheet.tabColor) } } : {},
      views: [{ showGridLines: sheet.gridlines }],
    });
    for (const [col, px] of sheet.colWidths) ws.getColumn(col + 1).width = Math.max(1, (px - 5) / 7);
    for (const [row, px] of sheet.rowHeights) ws.getRow(row + 1).height = px * 0.75;

    const inTables = new Set([...sheet.tables.values()].flatMap((t) => cellsOf(t.range)));
    for (const [address, spec] of sheet.cells) {
      const cell = ws.getCell(address);
      if (!inTables.has(address)) {
        if (spec.formula) {
          const formula = spec.formula.replace(/^=/, "");
          cell.value = options.withoutResults ? ({ formula } as ExcelJS.CellFormulaValue) : ({ formula, result: spec.value ?? undefined } as ExcelJS.CellFormulaValue);
        } else if (spec.link) {
          cell.value = { text: String(spec.value ?? spec.link), hyperlink: spec.link };
        } else if (spec.value !== undefined && spec.value !== null && spec.value !== "") {
          cell.value = spec.value;
        }
      }
      if (spec.format) applyFormat(cell, spec.format);
    }
    for (const range of sheet.merges) ws.mergeCells(range);

    for (const [range, v] of sheet.validations) {
      const r = v.rule;
      const base = {
        allowBlank: true,
        showErrorMessage: !!v.error,
        error: v.error,
        showInputMessage: !!v.prompt,
        prompt: v.prompt,
      };
      let dv: ExcelJS.DataValidation | null = null;
      if ((r.kind === "decimal" || r.kind === "wholeNumber") && r.min === undefined && r.max === undefined) {
        // Any number: a custom rule on each cell, no made-up bound.
        for (const a of cellsOf(range)) {
          const formula = r.kind === "decimal" ? `ISNUMBER(${a})` : `AND(ISNUMBER(${a}),${a}=INT(${a}))`;
          ws.getCell(a).dataValidation = { ...base, type: "custom", formulae: [formula] };
        }
        continue;
      }
      if (r.kind === "list") dv = { ...base, type: "list", formulae: [r.source.startsWith("=") ? r.source.slice(1) : `"${r.source}"`] };
      else if (r.kind === "decimal" || r.kind === "wholeNumber" || r.kind === "textLength")
        dv = {
          ...base,
          type: r.kind === "wholeNumber" ? "whole" : r.kind,
          // One-sided rules use >= or <=; a rule with no bound only asks for a number.
          ...(r.min !== undefined && r.max !== undefined
            ? { operator: "between", formulae: [r.min, r.max] }
            : r.max !== undefined
              ? { operator: "lessThanOrEqual", formulae: [r.max] }
              : { operator: "greaterThanOrEqual", formulae: [r.min ?? 0] }),
        };
      else if (r.kind === "custom") dv = { ...base, type: "custom", formulae: [r.formula.replace(/^=/, "")] };
      if (dv) for (const a of cellsOf(range)) ws.getCell(a).dataValidation = dv;
    }

    for (const [tableName, t] of sheet.tables) {
      const r = parseRange(t.range);
      const header = Array.from({ length: r.col2 - r.col + 1 }, (_, j) => cellAddress(r.col + j, r.row));
      const rows: ExcelJS.CellValue[][] = [];
      for (let row = r.row + 1; row <= r.row2; row++) {
        const line: ExcelJS.CellValue[] = [];
        for (let col = r.col; col <= r.col2; col++) {
          const spec = sheet.cells.get(cellAddress(col, row));
          line.push(spec?.formula ? { formula: spec.formula.replace(/^=/, "") } : (spec?.value ?? null));
        }
        rows.push(line);
      }
      ws.addTable({
        name: tableName,
        ref: t.range.split(":")[0],
        headerRow: true,
        style: { theme: t.style as ExcelJS.TableStyleProperties["theme"], showRowStripes: true },
        columns: header.map((a) => ({ name: String(sheet.cells.get(a)?.value ?? ""), filterButton: true })),
        rows,
      });
    }
  }
  for (const [name, ref] of model.names) book.definedNames.add(ref.replace(/^=/, ""), name);
  return book;
}

function applyFormat(cell: ExcelJS.Cell, f: CellFormat): void {
  cell.font = {
    name: f.font ?? "Calibri",
    size: f.size ?? 11,
    bold: f.bold,
    italic: f.italic,
    strike: f.strike,
    underline: f.underline,
    color: f.color ? { argb: argb(f.color) } : undefined,
  };
  if (f.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: argb(f.fill) } };
  cell.alignment = {
    horizontal: f.hAlign ? (f.hAlign.toLowerCase() as ExcelJS.Alignment["horizontal"]) : undefined,
    vertical: f.vAlign ? ((f.vAlign === "Center" ? "middle" : f.vAlign.toLowerCase()) as ExcelJS.Alignment["vertical"]) : undefined,
    wrapText: f.wrap,
    indent: f.indent,
  };
  if (f.numberFormat) cell.numFmt = f.numberFormat;
  if (f.borders) {
    const edge = (b?: BorderEdge): Partial<ExcelJS.Border> | undefined =>
      b ? { style: b.weight === "Medium" ? "medium" : b.weight === "Thick" ? "thick" : b.style === "Dash" ? "dashed" : b.style === "Dot" ? "dotted" : "thin", color: { argb: argb(b.color) } } : undefined;
    cell.border = { top: edge(f.borders.top), bottom: edge(f.borders.bottom), left: edge(f.borders.left), right: edge(f.borders.right) };
  }
}

/** Every formula cell on a sheet: address -> the value the renderer expects. */
export function formulaCells(model: WorkbookModel, sheet: string): Map<string, unknown> {
  const out = new Map<string, unknown>();
  for (const [address, spec] of model.sheets.get(sheet)?.cells ?? []) {
    if (spec.formula && !/^=IMAGE\(/i.test(spec.formula)) out.set(address, spec.value);
  }
  return out;
}


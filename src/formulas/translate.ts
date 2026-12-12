/**
 * OpenUI expression -> Excel formula, for the cases where Excel gives the same answer.
 *
 * A text prop such as `TextContent("Total: " + $qty * 12)` is written as
 * `="Total: "&(state_qty*12)` instead of the value "Total: 36", so the sheet keeps working after
 * the add-in closes. Translation is all-or-nothing: any part that Excel would compute differently
 * makes the whole prop fall back to the value the runtime computed.
 *
 * The rules come from OpenUI's semantics (language.md 3.1-3.4):
 * - `+` joins strings when either side is a string at runtime (`&` in Excel), else adds.
 * - `- * / %` and comparisons convert with toNumber: only operands that are numbers in their
 *   cells are allowed, since Excel gives #VALUE! where OpenUI gives 0.
 * - A divisor of 0 gives 0 (`IF(b=0,0,a/b)`), `%` keeps the dividend's sign like JavaScript.
 * - `==` is loose in OpenUI and case-insensitive for text in Excel: numbers compare with `=`,
 *   text with EXACT, anything mixed falls back.
 * - `&&` / `||` return an operand in OpenUI; only booleans translate (AND / OR).
 * - `@Round` is Math.round (half up): INT(x*10^n+0.5)/10^n. `@Floor` is INT, `@Ceil` is -INT(-x).
 * - Joining a boolean into text prints "true" in OpenUI and "TRUE" in Excel: falls back.
 */
import type { ASTNode } from "@openuidev/lang-core";

/** How a `$variable` sits in the workbook. */
export interface StateCell {
  /** The workbook name of its cell. */
  name: string;
  /** Its current value in the runtime store. */
  value: unknown;
}

type RuntimeType = "number" | "string" | "boolean";
/** What the cell or formula holds in Excel. */
type ExcelKind = "number" | "text" | "bool";

interface Translated {
  f: string;
  rt: RuntimeType;
  xk: ExcelKind;
  /** Reads at least one $variable (a formula over constants is not worth writing). */
  live: boolean;
}

/** Whether a string is written to a cell as a number (it survives Number -> String unchanged). */
export const isNumericString = (s: string) => s.trim() !== "" && String(Number(s)) === s;

const str = (s: string) => `"${s.replace(/"/g, '""')}"`;
const numLiteral = (n: number) => (Number.isFinite(n) ? String(n) : null);

export function toExcelFormula(
  ast: unknown,
  stateCell: (name: string) => StateCell | undefined,
): string | null {
  const t = translate(ast as ASTNode, stateCell);
  return t?.live ? `=${t.f}` : null;
}

function translate(node: ASTNode, stateCell: (name: string) => StateCell | undefined): Translated | null {
  const go = (n: ASTNode) => translate(n, stateCell);
  switch (node?.k) {
    case "Num": {
      const f = numLiteral(node.v);
      return f === null ? null : { f, rt: "number", xk: "number", live: false };
    }
    case "Str":
      return { f: str(node.v), rt: "string", xk: "text", live: false };
    case "Bool":
      return { f: node.v ? "TRUE" : "FALSE", rt: "boolean", xk: "bool", live: false };
    case "StateRef": {
      const cell = stateCell(node.n);
      if (!cell) return null;
      const v = cell.value;
      if (typeof v === "number" && Number.isFinite(v)) return { f: cell.name, rt: "number", xk: "number", live: true };
      if (typeof v === "boolean") return { f: cell.name, rt: "boolean", xk: "bool", live: true };
      if (typeof v === "string") {
        return { f: cell.name, rt: "string", xk: isNumericString(v) ? "number" : "text", live: true };
      }
      return null;
    }
    case "BinOp": {
      const a = go(node.left);
      const b = go(node.right);
      if (!a || !b) return null;
      const live = a.live || b.live;
      const numeric = (x: Translated) => x.xk === "number";
      switch (node.op) {
        case "+":
          if (a.rt === "string" || b.rt === "string") {
            if (a.xk === "bool" || b.xk === "bool") return null;
            return { f: `${a.f}&${b.f}`, rt: "string", xk: "text", live };
          }
          if (!numeric(a) || !numeric(b)) return null;
          return { f: `(${a.f}+${b.f})`, rt: "number", xk: "number", live };
        case "-":
        case "*":
          if (!numeric(a) || !numeric(b)) return null;
          return { f: `(${a.f}${node.op}${b.f})`, rt: "number", xk: "number", live };
        case "/":
          if (!numeric(a) || !numeric(b)) return null;
          // A literal non-zero divisor needs no guard.
          if (/^-?\d+(\.\d+)?$/.test(b.f) && Number(b.f) !== 0) return { f: `(${a.f}/${b.f})`, rt: "number", xk: "number", live };
          return { f: `IF(${b.f}=0,0,${a.f}/${b.f})`, rt: "number", xk: "number", live };
        case "%":
          if (!numeric(a) || !numeric(b)) return null;
          return { f: `IF(${b.f}=0,0,${a.f}-${b.f}*TRUNC(${a.f}/${b.f}))`, rt: "number", xk: "number", live };
        case ">":
        case "<":
        case ">=":
        case "<=":
          if (!numeric(a) || !numeric(b)) return null;
          return { f: `(${a.f}${node.op}${b.f})`, rt: "boolean", xk: "bool", live };
        case "==":
        case "!=": {
          let f: string;
          if (numeric(a) && numeric(b)) f = `(${a.f}=${b.f})`;
          else if (a.xk === "text" && b.xk === "text") f = `EXACT(${a.f},${b.f})`;
          else if (a.xk === "bool" && b.xk === "bool") f = `(${a.f}=${b.f})`;
          else return null;
          return { f: node.op === "==" ? f : `NOT(${f})`, rt: "boolean", xk: "bool", live };
        }
        case "&&":
        case "||":
          if (a.rt !== "boolean" || b.rt !== "boolean") return null;
          return { f: `${node.op === "&&" ? "AND" : "OR"}(${a.f},${b.f})`, rt: "boolean", xk: "bool", live };
        default:
          return null;
      }
    }
    case "UnaryOp": {
      const a = go(node.operand);
      if (!a) return null;
      if (node.op === "!" && a.rt === "boolean") return { ...a, f: `NOT(${a.f})` };
      if (node.op === "-" && a.xk === "number") return { ...a, f: `(-${a.f})`, rt: "number" };
      return null;
    }
    case "Ternary": {
      const c = go(node.cond);
      const x = go(node.then);
      const y = go(node.else);
      if (!c || !x || !y) return null;
      // Excel's IF takes booleans and numbers (0 is false) the way JavaScript does; not text.
      if (c.rt === "string" || c.xk === "text") return null;
      if (x.rt !== y.rt || x.xk !== y.xk) return null;
      return { f: `IF(${c.f},${x.f},${y.f})`, rt: x.rt, xk: x.xk, live: c.live || x.live || y.live };
    }
    case "Comp": {
      const args = node.args.map(go);
      if (args.some((a) => !a) || !args.length) return null;
      const [x, d] = args as Translated[];
      if (x.xk !== "number") return null;
      const num = (f: string): Translated => ({ f, rt: "number", xk: "number", live: args.some((a) => a!.live) });
      switch (node.name) {
        case "Round": {
          if (d && d.xk !== "number") return null;
          const scale = d ? `10^${d.f}` : null;
          return num(scale ? `INT(${x.f}*${scale}+0.5)/${scale}` : `INT(${x.f}+0.5)`);
        }
        case "Abs":
          return args.length === 1 ? num(`ABS(${x.f})`) : null;
        case "Floor":
          return args.length === 1 ? num(`INT(${x.f})`) : null;
        case "Ceil":
          return args.length === 1 ? num(`-INT(-${x.f})`) : null;
        default:
          return null;
      }
    }
    default:
      return null;
  }
}

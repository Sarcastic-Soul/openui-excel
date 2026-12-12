// The canonical summary and comparison rules of spec/fixtures/1.0/README.md, shared by the
// lang-core program runner and the sheet-renderer runner. Ported from @openuidev/lang-core (MIT).
import { isDeepStrictEqual } from "node:util";

type Dict = Record<string, unknown>;

/** Positional param names of each custom action, for summarizing custom action args. */
export const actionParamNames: Record<string, string[]> = {};

export const json = <T>(v: T): T => (v === undefined ? v : JSON.parse(JSON.stringify(v)));
export const same = (a: unknown, b: unknown) => isDeepStrictEqual(json(a), json(b));

// ─── Summary (README, "How the tree is summarized") ───

export type Ev = (ast: unknown) => unknown;

function summarizeAction(s: Dict, ev: Ev): Dict {
  switch (s.type) {
    case "continue_conversation":
      return {
        action: "ToAssistant",
        args: s.context == null ? [s.message] : [s.message, s.context],
      };
    case "open_url":
      return { action: "OpenUrl", args: [s.url] };
    case "set":
      return { action: "Set", args: [s.target, ev(s.valueAST) ?? null] };
    case "reset":
      return { action: "Reset", args: s.targets };
    case "run":
      return { action: "Run", args: [s.statementId] };
    default: {
      const params = (s.params as Dict) ?? {};
      const keys = actionParamNames[s.name as string] ?? Object.keys(params);
      return { action: s.name, args: keys.map((k) => summarize(params[k], ev)) };
    }
  }
}

export function summarize(v: unknown, ev: Ev): unknown {
  if (v == null || typeof v !== "object") return v ?? null;
  if (Array.isArray(v)) return v.map((x) => summarize(x, ev));
  const o = v as Dict;
  if (o.type === "element") {
    const props = Object.entries(o.props as Dict)
      .map(([k, pv]) => [k, summarize(pv, ev)])
      .filter(([, s]) => s !== null);
    return { type: o.typeName, props: Object.fromEntries(props) };
  }
  if (Array.isArray(o.steps))
    return { actions: (o.steps as Dict[]).map((s) => summarizeAction(s, ev)) };
  if (o.__reactive === "assign") return { $binding: o.target };
  return Object.fromEntries(Object.entries(o).map(([k, pv]) => [k, summarize(pv, ev)]));
}

// ─── Comparison (README, "Comparison") ───

/**
 * Each expected entry claims its own actual entry that agrees on the keys it lists, so an
 * `errors` entry without `statementId` matches any statement. Entries listing more keys go first.
 */
export function claims(expected: Dict[], actual: object[]): boolean {
  const pool = [...actual] as Dict[];
  return [...expected]
    .sort((a, b) => Object.keys(b).length - Object.keys(a).length)
    .every((e) => {
      const i = pool.findIndex((a) => Object.entries(e).every(([k, v]) => same(v, a[k] ?? null)));
      return i !== -1 && pool.splice(i, 1).length === 1;
    });
}

export const asSet = (xs: unknown) => (Array.isArray(xs) ? [...new Set(xs)].sort() : xs);

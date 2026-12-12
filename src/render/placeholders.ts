/**
 * Unknown components as visible placeholders.
 *
 * lang-core drops a call to a component that is not in the library (spec: "unknown-component"),
 * and a parent left with no valid children can drop too, down to an empty sheet. A sheet that
 * goes blank hides what the model meant, so before parsing, the renderer rewrites each unknown
 * call `Foo(a, b)` to `UnknownComponent("Foo", [a, b])`. Its painter draws `[Foo]` and then any
 * elements among its arguments, so the rest of the answer still shows. The unknown-component
 * error is still reported (from a parse of the original text).
 */
import { defineComponent, isElementNode, type Library } from "@openuidev/lang-core";
import { z } from "zod/v4";
import { theme } from "./theme";
import type { SheetPainter } from "./scope";

export const PLACEHOLDER = "UnknownComponent";

/** Capitalized calls that are not components. */
const NOT_COMPONENTS = new Set(["Query", "Mutation", "Action", PLACEHOLDER]);

/** Rewrite calls to components that `known` does not have. Strings and comments are left alone. */
export function markUnknown(text: string, known: ReadonlySet<string>): string {
  let out = "";
  let i = 0;
  const n = text.length;
  while (i < n) {
    const ch = text[i];
    if (ch === '"' || ch === "'" || ch === "`") {
      const end = stringEnd(text, i);
      out += text.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "/" && text[i + 1] === "/") {
      const end = text.indexOf("\n", i);
      const stop = end === -1 ? n : end;
      out += text.slice(i, stop);
      i = stop;
      continue;
    }
    const m = /^[A-Z][A-Za-z0-9_]*/.exec(text.slice(i, i + 80));
    const prev = i > 0 ? text[i - 1] : "";
    if (m && !/[A-Za-z0-9_.$@]/.test(prev)) {
      const name = m[0];
      let j = i + name.length;
      while (j < n && (text[j] === " " || text[j] === "\t")) j++;
      if (text[j] === "(" && !known.has(name) && !NOT_COMPONENTS.has(name)) {
        const close = matchingParen(text, j);
        const inner = text.slice(j + 1, close === -1 ? n : close);
        const args = markUnknown(inner, known);
        out += `${PLACEHOLDER}("${name}"` + (args.trim() ? `, [${args}` : "");
        if (close === -1) {
          // Still streaming: leave the brackets open; the parser closes them.
          i = n;
        } else {
          out += (args.trim() ? "]" : "") + ")";
          i = close + 1;
        }
        continue;
      }
      out += name;
      i += name.length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

function stringEnd(text: string, start: number): number {
  const quote = text[start];
  let i = start + 1;
  while (i < text.length) {
    if (text[i] === "\\") i += 2;
    else if (text[i] === quote) return i + 1;
    else i++;
  }
  return text.length;
}

/** Index of the `)` that closes the `(` at `open`, or -1 while it is still streaming. */
function matchingParen(text: string, open: number): number {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' || ch === "'" || ch === "`") {
      i = stringEnd(text, i) - 1;
      continue;
    }
    if (ch === "(" || ch === "[" || ch === "{") depth++;
    else if (ch === ")" || ch === "]" || ch === "}") {
      depth--;
      if (depth === 0) return ch === ")" ? i : -1;
    }
  }
  return -1;
}

/** `[Foo]`, then the elements among its arguments, one under the other. */
const UnknownPainter: SheetPainter = (node, box, scope) => {
  scope.canvas.span(box, `[${String(node.props.name)}]`, { italic: true, color: theme.faint });
  const children: unknown[] = [];
  const collect = (v: unknown) => {
    if (Array.isArray(v)) v.forEach(collect);
    else if (isElementNode(v)) children.push(v);
  };
  collect(node.props.args);
  if (!children.length) return 1;
  return 1 + scope.paintColumn(children, { ...box, row: box.row + 1 });
};

const UnknownComponentDef = defineComponent({
  name: PLACEHOLDER,
  description: "A component the library does not have (drawn as [Name]).",
  props: z.object({ name: z.string(), args: z.array(z.any()).optional() }),
  component: UnknownPainter,
});

const extended = new WeakMap<object, Library<SheetPainter>>();

/** The library plus the placeholder component (for the runtime only; prompts use the library). */
export function withPlaceholder(library: Library<SheetPainter>): Library<SheetPainter> {
  if (library.components[PLACEHOLDER] || !library.extend) return library;
  let out = extended.get(library);
  if (!out) {
    out = library.extend({ components: { add: [UnknownComponentDef] } }) as Library<SheetPainter>;
    extended.set(library, out);
  }
  return out;
}

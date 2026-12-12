// The fixture test library (spec/fixtures/1.0/library.json) with sheet painters. Inputs and
// buttons record their cell by statement id, so a runner can type into them and click them.
import fs from "node:fs";
import path from "node:path";
import { createLibrary, defineAction, defineComponent, defineFunction, markReactive, type Library } from "@openuidev/lang-core";
import * as z from "zod/v4";
import { str } from "../../src/components/util";
import type { SheetPainter } from "../../src/render/scope";

type Dict = Record<string, unknown>;
type Params = { properties?: Dict };

export const FIXTURES = path.resolve(process.env.OPENUI_FIXTURES ?? path.join(import.meta.dirname, "../fixtures/1.0"));
export const read = (...p: string[]) => fs.readFileSync(path.join(FIXTURES, ...p), "utf8");
export const dirs = (...p: string[]) =>
  fs
    .readdirSync(path.join(FIXTURES, ...p), { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => d.name)
    .sort();
const spec = JSON.parse(read("library.json")) as {
  root: string;
  schema: {
    $defs: Record<string, Params>;
    actions?: Record<string, { params: Params }>;
    functions?: Record<string, { description?: string; params: Params }>;
  };
  components: Record<string, { signature: string; description: string }>;
};

/** Implementations of library.json's functions. */
const FUNCTIONS: Record<string, (args: Dict) => unknown> = {
  Upper: ({ text }) => String(text ?? "").toUpperCase(),
};

/** Statement id -> cell address, refilled on every render. */
export const cells = new Map<string, string>();

const generic: SheetPainter = (node, box, scope) =>
  scope.paintColumn(
    Object.values(node.props).filter((v) => v != null && typeof v === "object"),
    box,
  );

const PAINTERS: Record<string, SheetPainter> = {
  Stack: (node, box, scope) => scope.paintColumn((node.props.children as unknown[]) ?? [], box),
  Form: (node, box, scope) => scope.inForm(str(node.props.name)).paintColumn((node.props.children as unknown[]) ?? [], box),
  Text: (node, box, scope) => (scope.canvas.span(box, str(node.props.text)), 1),
  Input: (node, box, scope) => {
    const name = str(node.props.name);
    const field = scope.field(name, node.props.value, "input");
    const address = scope.canvas.span(box, str(field.value));
    if (node.statementId) cells.set(node.statementId, address);
    scope.control(address, (typed) => field.setValue(typed == null ? "" : String(typed)));
    return 1;
  },
  Button: (node, box, scope) => {
    const label = str(node.props.label);
    const address = scope.canvas.span(box, label);
    if (node.statementId) cells.set(node.statementId, address);
    scope.clickable(address, label, () => scope.trigger(label, node.props.action));
    return 1;
  },
};

function props({ properties = {} }: Params, bindable = new Set<string>()) {
  const shape = Object.keys(properties).map((key) => {
    const s = z.any();
    if (bindable.has(key)) markReactive(s);
    return [key, s];
  });
  return z.object(Object.fromEntries(shape));
}

export const library = {
  ...createLibrary<SheetPainter>({
    components: Object.entries(spec.components).map(([name, { signature, description }]) =>
      defineComponent({
        name,
        description,
        props: props(spec.schema.$defs[name], new Set([...signature.matchAll(/(\w+)\??: \$binding</g)].map((m) => m[1]))),
        component: PAINTERS[name] ?? generic,
      }),
    ),
    // library.json's functions have no implementation; a runner supplies them.
    functions: Object.entries(spec.schema.functions ?? {}).map(([name, f]) =>
      defineFunction({ name, description: f.description ?? "", params: props(f.params), fn: FUNCTIONS[name] ?? (() => null) }),
    ),
    actions: Object.entries(spec.schema.actions ?? {}).map(([name, a]) =>
      defineAction({ name, description: "", params: props(a.params) }),
    ) as never,
    root: spec.root,
  }),
  toJSONSchema: () => spec.schema,
} as unknown as Library<SheetPainter>;


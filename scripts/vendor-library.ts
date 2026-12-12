/**
 * Vendors the prop schemas of the standard OpenUI library (`openuiLibrary` from
 * @openuidev/react-ui) into plain lang-core `defineComponent` calls, without React.
 *
 *   npm run vendor
 *
 * It loads the installed react-ui, reads `toJSONSchema()` and `toSpec()`, and writes
 * src/library/openui-schemas.generated.ts: one zod schema per component, in dependency order,
 * with `reactive(...)` on bindable props and `action()` on action props. The test
 * test/library.test.ts checks that the vendored library prints the same spec as react-ui.
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { openuiLibrary, openuiPromptOptions } from "@openuidev/react-ui/genui-lib";

type Json = Record<string, any>;

const here = path.dirname(fileURLToPath(import.meta.url));
const out = path.join(here, "../src/library/openui-schemas.generated.ts");
const version = JSON.parse(
  fs.readFileSync(path.join(here, "../node_modules/@openuidev/react-ui/package.json"), "utf8"),
).version as string;

const schema = openuiLibrary.toJSONSchema() as Json;
const spec = openuiLibrary.toSpec() as Json;
const defs = schema.$defs as Record<string, Json>;
const componentNames = Object.keys(openuiLibrary.components);

const refName = (ref: string) => ref.replace("#/$defs/", "");
const varName = (component: string) => `${component}Def`;

/** Bindable props print as `name?: $binding<...>` in the signature. */
function bindableProps(component: string): Set<string> {
  const signature = spec.components[component].signature as string;
  return new Set([...signature.matchAll(/(\w+)\??: \$binding</g)].map((m) => m[1]));
}

/** The zod expression for one JSON Schema node (without default / optional). */
function emit(node: Json, deps: Set<string>, indent = ""): string {
  if (node.$ref) {
    const name = refName(node.$ref);
    if (name === "ActionExpression") return "action()";
    deps.add(name);
    return `${varName(name)}.ref`;
  }
  // zod prints `.nullable()` as anyOf [schema, { type: "null" }]
  const nonNull = node.anyOf?.filter((n: Json) => n.type !== "null");
  if (nonNull?.length === 1 && node.anyOf.length === 2) return `${emit(nonNull[0], deps, indent)}.nullable()`;
  if (node.anyOf) return `z.union([${node.anyOf.map((n: Json) => emit(n, deps, indent)).join(", ")}])`;
  if (node.const !== undefined) return `z.literal(${JSON.stringify(node.const)})`;
  if (node.enum) return `z.enum(${JSON.stringify(node.enum)})`;
  // zod prints a union of plain scalars as a type list: ["string", "number"]
  if (Array.isArray(node.type)) {
    const types = node.type.filter((type: string) => type !== "null");
    if (types.length === 1 && node.type.length === 2) return `${emit({ type: types[0] }, deps)}.nullable()`;
    return `z.union([${node.type.map((type: string) => emit({ type }, deps)).join(", ")}])`;
  }
  switch (node.type) {
    case "string":
      return "z.string()";
    case "number":
      return "z.number()";
    case "boolean":
      return "z.boolean()";
    case "null":
      return "z.null()";
    case "array": {
      let s = `z.array(${node.items ? emit(node.items, deps, indent) : "z.any()"})`;
      if (node.minItems !== undefined) s += `.min(${node.minItems})`;
      return s;
    }
    case "object": {
      if (node.propertyNames) {
        return `z.record(z.string(), ${emit(node.additionalProperties ?? {}, deps, indent)})`;
      }
      return emitObject(node, deps, new Set(), indent);
    }
    case undefined:
      return "z.any()";
    default:
      throw new Error(`unsupported JSON Schema type ${node.type}`);
  }
}

function emitObject(node: Json, deps: Set<string>, bindable: Set<string>, indent: string): string {
  const required = new Set<string>(node.required ?? []);
  const lines = Object.entries((node.properties ?? {}) as Record<string, Json>).map(([key, prop]) => {
    const { default: def, description, ...rest } = prop;
    let s = emit(rest, deps, `${indent}  `);
    if (def !== undefined) s += `.default(${JSON.stringify(def)})`;
    // A component `.ref` is typed as a core schema without methods: use the function forms.
    else if (!required.has(key)) s = s.endsWith(".ref") ? `z.optional(${s})` : `${s}.optional()`;
    if (description) s += `.describe(${JSON.stringify(description)})`;
    if (bindable.has(key)) s = `reactive(${s})`;
    return `${indent}  ${JSON.stringify(key).replace(/^"(\w+)"$/, "$1")}: ${s},`;
  });
  return `z.object({\n${lines.join("\n")}\n${indent}})`;
}

// Emit each component once its $ref dependencies exist.
const bodies = new Map<string, { code: string; deps: Set<string> }>();
for (const name of componentNames) {
  const deps = new Set<string>();
  const def = defs[name];
  const props = emitObject(def, deps, bindableProps(name), "  ");
  const description = spec.components[name].description as string;
  const code = [
    `export const ${varName(name)} = defineComponent({`,
    `  name: ${JSON.stringify(name)},`,
    `  description: ${JSON.stringify(description)},`,
    `  props: ${props},`,
    `  component: null,`,
    `});`,
  ].join("\n");
  deps.delete(name);
  bodies.set(name, { code, deps });
}

const ordered: string[] = [];
const visiting = new Set<string>();
function visit(name: string) {
  if (ordered.includes(name)) return;
  if (visiting.has(name)) throw new Error(`schema cycle at ${name}`);
  visiting.add(name);
  for (const dep of bodies.get(name)!.deps) visit(dep);
  visiting.delete(name);
  ordered.push(name);
}
componentNames.forEach(visit);

const file = `// Generated by scripts/vendor-library.ts from @openuidev/react-ui@${version}. Do not edit.
// The prop schemas of the standard OpenUI library (openuiLibrary), as lang-core components with
// no renderer attached. src/library/index.ts attaches the sheet renderers.
import { action, defineComponent } from "@openuidev/lang-core";
import { reactive } from "@openuidev/lang-core/runtime";
import { z } from "zod/v4";

${ordered.map((n) => bodies.get(n)!.code).join("\n\n")}

/** All ${componentNames.length} components, in openuiLibrary's order. */
export const openuiComponentDefs = [
${componentNames.map((n) => `  ${varName(n)},`).join("\n")}
];

export const openuiRoot = ${JSON.stringify(spec.root)};

export const openuiComponentGroups = ${JSON.stringify(spec.componentGroups, null, 2)};

/** react-ui's openuiPromptOptions (examples and rules for the system prompt). */
export const openuiPromptOptions = ${JSON.stringify(openuiPromptOptions, null, 2)};
`;

fs.writeFileSync(out, file);
console.log(`wrote ${path.relative(process.cwd(), out)}: ${componentNames.length} components`);

/** The saved answers the replay mode streams (demo/programs/*.oui). */
import type { Program } from "./panel";

const files = import.meta.glob("../../demo/programs/*.oui", { query: "?raw", import: "default", eager: true }) as Record<string, string>;
const patches = import.meta.glob("../../demo/patches/*.oui", { query: "?raw", import: "default", eager: true }) as Record<string, string>;
const patchFor = (id: string) => Object.entries(patches).find(([path]) => path.endsWith(`/${id}.oui`))?.[1];

/** Display names, in menu order. */
const TITLES: Record<string, string> = {
  planner: "Sales planner (state, query, chart, table)",
  tickets: "Support desk (query, mutation, row actions)",
  showcase: "Component tour (cards, lists, markdown, charts)",
  signup: "Signup form (validation, checkboxes, dates)",
  loan: "Loan calculator (formulas that outlive the add-in)",
  budget: "Budget tracker (a saved live answer from the model)",
};

export const programs: Program[] = Object.entries(files)
  .map(([path, source]) => {
    const id = path.split("/").pop()!.replace(/\.oui$/, "");
    return { id, title: TITLES[id] ?? id, source, patch: patchFor(id) };
  })
  .sort((a, b) => {
    const order = Object.keys(TITLES);
    return (order.indexOf(a.id) + 1 || 99) - (order.indexOf(b.id) + 1 || 99);
  });

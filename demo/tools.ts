/**
 * Demo tools for Query/Mutation, answered locally (no network). The same provider runs in the
 * preview, the task pane, and the tests.
 */
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const REGION_SCALE: Record<string, number> = { all: 1, north: 0.58, south: 0.42 };

/** Deterministic monthly sales for a region. */
export function salesRows(region: string, months: number) {
  const scale = REGION_SCALE[region] ?? 1;
  return MONTHS.slice(0, Math.max(1, Math.min(12, months))).map((month, i) => {
    const revenue = Math.round((42000 + i * 3100 + ((i * 7919) % 5) * 1700) * scale);
    const target = Math.round((44000 + i * 2600) * scale);
    return {
      month,
      revenue,
      target,
      online: Math.round(revenue * 0.46),
      retail: Math.round(revenue * 0.34),
      partners: revenue - Math.round(revenue * 0.46) - Math.round(revenue * 0.34),
    };
  });
}

export interface Ticket {
  id: string;
  title: string;
  priority: "high" | "medium" | "low";
  status: "open" | "closed";
}

const TICKETS: Ticket[] = [
  { id: "T-101", title: "Invoice totals off by one cent", priority: "high", status: "open" },
  { id: "T-102", title: "Export to CSV drops accents", priority: "medium", status: "open" },
  { id: "T-103", title: "Dark mode chart colors", priority: "low", status: "closed" },
  { id: "T-104", title: "SSO login loops on Safari", priority: "high", status: "open" },
];

export function createDemoTools(latencyMs = 120): Record<string, (args: Record<string, unknown>) => Promise<unknown>> {
  // Each provider gets its own copy, so a replay starts with every ticket open again.
  const tickets = TICKETS.map((t) => ({ ...t }));
  const wait = () => new Promise((r) => setTimeout(r, latencyMs));
  return {
    async sales_by_month(args) {
      await wait();
      return { rows: salesRows(String(args.region ?? "all"), Number(args.months ?? 6)) };
    },
    async list_tickets(args) {
      await wait();
      const status = args.status ? String(args.status) : "";
      return { rows: tickets.filter((t) => !status || status === "all" || t.status === status) };
    },
    async close_ticket(args) {
      await wait();
      const t = tickets.find((x) => x.id === args.id);
      if (!t) throw new Error(`No ticket ${String(args.id)}`);
      t.status = "closed";
      return { ok: true, id: t.id };
    },
  };
}

/** The same tools described for the model's system prompt (live mode). */
export const demoToolSpecs = [
  {
    name: "sales_by_month",
    description: "Monthly sales for a region, oldest month first.",
    inputSchema: {
      type: "object",
      properties: { region: { type: "string", enum: ["all", "north", "south"] }, months: { type: "number", minimum: 1, maximum: 12 } },
    },
    outputSchema: {
      type: "object",
      properties: {
        rows: {
          type: "array",
          items: {
            type: "object",
            properties: {
              month: { type: "string" },
              revenue: { type: "number" },
              target: { type: "number" },
              online: { type: "number" },
              retail: { type: "number" },
              partners: { type: "number" },
            },
          },
        },
      },
    },
    annotations: { readOnlyHint: true },
  },
  {
    name: "list_tickets",
    description: "Support tickets, optionally filtered by status.",
    inputSchema: { type: "object", properties: { status: { type: "string", enum: ["all", "open", "closed"] } } },
    outputSchema: {
      type: "object",
      properties: {
        rows: {
          type: "array",
          items: {
            type: "object",
            properties: {
              id: { type: "string" },
              title: { type: "string" },
              priority: { type: "string", enum: ["high", "medium", "low"] },
              status: { type: "string", enum: ["open", "closed"] },
            },
          },
        },
      },
    },
    annotations: { readOnlyHint: true },
  },
  {
    name: "close_ticket",
    description: "Close one support ticket by id.",
    inputSchema: { type: "object", properties: { id: { type: "string" } }, required: ["id"] },
    outputSchema: { type: "object", properties: { ok: { type: "boolean" }, id: { type: "string" } } },
    annotations: { destructiveHint: true },
  },
];

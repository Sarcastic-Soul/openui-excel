/**
 * The browser preview: the in-memory fake workbook drawn as an Excel-like grid, with the same
 * task pane the add-in shows in Excel. ?replay=<program> starts a replay on load; ?speed=fast.
 */
import "../app/styles.css";
import { createDemoTools } from "../../demo/tools";
import { mountPanel } from "../app/panel";
import { programs } from "../app/programs";
import { FakeWorkbook } from "../fake/fake-workbook";
import { GridView } from "./grid";

const params = new URLSearchParams(location.search);
const workbook = new FakeWorkbook();
// A small delay per batch, like a round trip to Excel.
workbook.latencyMs = Number(params.get("latency") ?? 12);

let toast: HTMLElement | null = null;
const grid = new GridView(document.getElementById("workbook")!, workbook, (message) => {
  toast?.remove();
  toast = Object.assign(document.createElement("div"), { className: "toast", textContent: message });
  toast.setAttribute("data-testid", "toast");
  document.body.append(toast);
  setTimeout(() => toast?.remove(), 3500);
});

const speed = params.get("speed");
const session = mountPanel(document.getElementById("pane")!, {
  port: workbook,
  programs,
  toolProvider: createDemoTools(),
  autoplay: params.get("replay") ?? undefined,
  speed: speed === "fast" ? { chunkSize: 60, delayMs: 10 } : speed === "instant" ? { chunkSize: 100000, delayMs: 0 } : undefined,
});

// Handles for Playwright and the demo script.
Object.assign(window, { workbook, grid, session });

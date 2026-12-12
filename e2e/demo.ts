/**
 * The demo scenario, played slowly in the browser preview with a visible mouse, for screen
 * recording. Records a video to out/demo-video/ (Playwright's recordVideo). No model call.
 *
 * npm run dev   (in another terminal), then:  npm run demo
 */
import { mkdirSync } from "node:fs";
import { chromium, type Page } from "playwright";

const BASE = "http://localhost:5305";
const OUT = "out/demo-video";
mkdirSync(OUT, { recursive: true });

const browser = await chromium.launch({ executablePath: "/usr/bin/google-chrome", args: ["--no-sandbox"] });
const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, recordVideo: { dir: OUT, size: { width: 1440, height: 900 } } });
const page = await context.newPage();
const pause = (ms: number) => page.waitForTimeout(ms);

/** Move the mouse to a cell over ~0.6 s, then click it. */
async function clickCell(p: Page, address: string) {
  const box = await p.evaluate((a) => (window as unknown as { grid: { cellBox(a: string): DOMRect } }).grid.cellBox(a), address);
  await pause(200);
  const b = await p.evaluate((a) => (window as unknown as { grid: { cellBox(a: string): DOMRect } }).grid.cellBox(a), address);
  void box;
  await p.mouse.move(b.x + Math.min(b.width / 2, 40), b.y + b.height / 2, { steps: 25 });
  await pause(250);
  await p.mouse.click(b.x + Math.min(b.width / 2, 40), b.y + b.height / 2);
}
const named = (name: string) =>
  page.evaluate((n) => (window as unknown as { workbook: { resolveName(n: string): { address: string } | null } }).workbook.resolveName(n)!.address, name);
const find = (text: string) => page.evaluate((t) => (window as unknown as { grid: { find(t: string): string } }).grid.find(t), text);

// 1. Replay the planner answer: the sheet builds itself while the answer streams.
await page.goto(`${BASE}/preview.html`);
await pause(1200);
await page.selectOption('[data-testid="speed"]', "slow");
await page.click('[data-testid="replay"]');
await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 90_000 });
await pause(1500);

// 2. Type a new unit count into the named input cell: totals rewrite, they are formulas.
await clickCell(page, await named("state_units"));
await pause(600);
await page.keyboard.type("200", { delay: 180 });
await page.keyboard.press("Enter");
await pause(1500);
await clickCell(page, await find("$5000"));
await pause(2500);

// 3. Pick a region from the cell's dropdown: the query runs again, chart and table redraw.
const region = await named("state_region");
await clickCell(page, region);
await page.locator(`[data-dd="${region}"]`).click();
await pause(1200);
await page.locator('[data-testid="dropdown"] button', { hasText: "North" }).dispatchEvent("mousedown");
await pause(2500);

// 4. Click a button cell: the action lands in the task pane.
await clickCell(page, await find("Explain this plan"));
await pause(2500);

// 5. The support desk: close a ticket from its row (mutation, then the query reloads).
await page.selectOption('[data-testid="program"]', "tickets");
await page.selectOption('[data-testid="speed"]', "fast");
await page.click('[data-testid="replay"]');
await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 60_000 });
await pause(1500);
const row = (await find("T-101")).replace(/^[A-Z]+/, "");
const close = await page.evaluate((r) => {
  const wb = (window as unknown as { workbook: { values(s: string): Record<string, unknown> } }).workbook;
  return Object.entries(wb.values("OpenUI")).find(([a, v]) => v === "Close" && a.replace(/^[A-Z]+/, "") === r)![0];
}, row);
await clickCell(page, close);
await pause(3000);

// 6. The saved live answer (budget tracker): change an expense, the callout formula follows.
await page.selectOption('[data-testid="program"]', "budget");
await page.click('[data-testid="replay"]');
await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 60_000 });
await pause(1500);
await clickCell(page, await named("state_food"));
await page.keyboard.type("1500", { delay: 160 });
await page.keyboard.press("Enter");
await pause(3000);

await context.close();
await browser.close();
console.log(`video saved in ${OUT}/`);

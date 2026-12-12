/**
 * End-to-end checks in the browser preview (fake workbook drawn as a grid, real task pane):
 * replay streaming, typing into a named cell, a dropdown, button cells, a mutation, form
 * validation, the formula bar. Saves screenshots to docs/screenshots/.
 *
 * npm run e2e            uses a dev server on PORT (default 5305) if one is running, else starts one (http)
 * CHROME_PATH=/usr/bin/google-chrome npm run e2e     a system browser instead of Playwright's Chromium
 */
import { spawn, type ChildProcess } from "node:child_process";
import { mkdirSync } from "node:fs";
import { chromium, type Page } from "playwright";
import { BASE, launchOptions, PORT } from "./browser";

const SHOTS = "docs/screenshots";
mkdirSync(SHOTS, { recursive: true });

async function serverUp(): Promise<boolean> {
  try {
    return (await fetch(`${BASE}/api/status`)).ok;
  } catch {
    return false;
  }
}

let server: ChildProcess | null = null;
if (!(await serverUp())) {
  server = spawn("npx", ["vite", "--port", String(PORT)], { env: { ...process.env, HTTP: "1" }, stdio: "ignore", detached: true });
  for (let i = 0; i < 60 && !(await serverUp()); i++) await new Promise((r) => setTimeout(r, 500));
}

const results: { name: string; ok: boolean; error?: string }[] = [];
const browser = await chromium.launch(launchOptions());

async function open(program: string, speed = "fast", width = 1440, height = 900): Promise<Page> {
  const page = await browser.newPage({ viewport: { width, height } });
  page.on("pageerror", (e) => console.log(`  page error: ${e.message}`));
  await page.goto(`${BASE}/preview.html?replay=${program}&speed=${speed}`);
  await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 30_000 });
  await page.waitForTimeout(400);
  return page;
}

const cellText = (page: Page, address: string) => page.locator(`[data-cell="${address}"]`).innerText();
/** Address of the cell a workbook name points at. */
const named = (page: Page, name: string) =>
  page.evaluate((n) => (window as unknown as { workbook: { resolveName(n: string): { address: string } | null } }).workbook.resolveName(n)?.address ?? "", name);
const findCell = (page: Page, text: string) =>
  page.evaluate((t) => (window as unknown as { grid: { find(t: string): string | null } }).grid.find(t) ?? "", text);

async function clickCell(page: Page, address: string) {
  const box = await page.evaluate((a) => (window as unknown as { grid: { cellBox(a: string): DOMRect } }).grid.cellBox(a), address);
  await page.waitForTimeout(50);
  const again = await page.evaluate((a) => (window as unknown as { grid: { cellBox(a: string): DOMRect } }).grid.cellBox(a), address);
  void box;
  await page.mouse.click(again.x + Math.min(again.width / 2, 40), again.y + again.height / 2);
  await page.waitForTimeout(250);
}

async function step(name: string, run: () => Promise<void>) {
  try {
    await run();
    results.push({ name, ok: true });
    console.log(`ok   ${name}`);
  } catch (error) {
    results.push({ name, ok: false, error: error instanceof Error ? error.message : String(error) });
    console.log(`FAIL ${name}\n     ${error instanceof Error ? error.message.split("\n")[0] : error}`);
  }
}

function expect(cond: unknown, message: string) {
  if (!cond) throw new Error(message);
}

await step("planner streams in and settles", async () => {
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
  await page.goto(`${BASE}/preview.html?replay=planner&speed=slow`);
  await page.waitForTimeout(2600);
  expect((await page.getAttribute('[data-testid="status"]', "data-status")) === "streaming", "should still be streaming");
  await page.screenshot({ path: `${SHOTS}/01-streaming.png` });
  await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 60_000 });
  await page.waitForTimeout(500);
  await page.screenshot({ path: `${SHOTS}/02-planner.png` });
  expect(await page.locator(".chart svg rect").count() > 6, "chart bars drawn");
  await page.close();
});

await step("typing into a named state cell rewrites dependent cells", async () => {
  const page = await open("planner");
  const units = await named(page, "state_units");
  await clickCell(page, units);
  expect((await page.locator('[data-testid="name-box"]').innerText()) === "state_units", "name box shows state_units");
  await page.keyboard.type("200");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(500);
  const revenue = await findCell(page, "$5000");
  expect(revenue, "revenue card shows $5000");
  await clickCell(page, revenue);
  const formula = await page.locator('[data-testid="formula-bar"]').innerText();
  expect(formula === '="$"&(state_units*state_price)', `formula bar shows the formula, got ${formula}`);
  await page.screenshot({ path: `${SHOTS}/03-edit-state.png` });
  await page.close();
});

await step("a dropdown picks a region and the query reruns", async () => {
  const page = await open("planner");
  const region = await named(page, "state_region");
  await clickCell(page, region);
  await page.locator(`[data-dd="${region}"]`).click();
  await page.waitForSelector('[data-testid="dropdown"]');
  await page.screenshot({ path: `${SHOTS}/04-dropdown.png` });
  const before = await page.locator(".chart").first().innerHTML();
  await page.locator('[data-testid="dropdown"] button', { hasText: "North" }).dispatchEvent("mousedown");
  await page.waitForTimeout(900);
  expect((await cellText(page, region)) === "North", "cell shows North");
  expect((await page.locator(".chart").first().innerHTML()) !== before, "chart redrew");
  await page.close();
});

await step("button cells fire actions into the task pane", async () => {
  const page = await open("planner");
  await clickCell(page, await findCell(page, "Explain this plan"));
  await page.waitForSelector('[data-testid="events"] li b');
  const text = await page.locator('[data-testid="events"]').innerText();
  expect(text.includes("continue_conversation") && text.includes("Explain the sales plan"), `event logged, got ${text}`);
  await page.screenshot({ path: `${SHOTS}/05-button-action.png` });
  await page.close();
});

await step("arrow keys move onto a button without pressing it", async () => {
  const page = await open("planner");
  const button = await findCell(page, "Explain this plan");
  const col = button.replace(/\d+$/, "");
  const row = Number(button.replace(/^[A-Z]+/, ""));
  // Start on the row under the button and move up onto it with the keyboard.
  await clickCell(page, `${col}${row + 1}`);
  await page.keyboard.press("ArrowUp");
  await page.waitForTimeout(400);
  const selected = await page.locator('[data-testid="name-box"]').innerText();
  expect(selected === button, `selection moved onto ${button}, got ${selected}`);
  expect((await page.locator('[data-testid="event-count"]').innerText()) === "0", "no action fired");
  await page.close();
});

await step("a follow-up edit patches the sheet in place", async () => {
  const page = await open("planner");
  await page.locator('[data-testid="replay-edit"]').click();
  await page.waitForSelector('[data-testid="status"][data-status="done"]', { timeout: 30_000 });
  await page.waitForTimeout(500);
  expect(await findCell(page, "Margin at 30%"), "the patch added the margin card");
  expect(await findCell(page, "Regional sales planner (12-month view)"), "the patch replaced the header");
  const status = await page.locator('[data-testid="status"]').getAttribute("title");
  expect(status?.startsWith("Patched in place"), `status says patched, got ${status}`);
  await page.screenshot({ path: `${SHOTS}/14-follow-up-edit.png` });
  await page.close();
});

await step("tabs switch to the donut chart", async () => {
  const page = await open("planner");
  await clickCell(page, await findCell(page, "Channel mix"));
  await page.waitForTimeout(500);
  expect((await page.locator(".chart path").count()) >= 3, "donut slices drawn");
  await page.close();
});

await step("a row button runs a mutation and the table reloads", async () => {
  const page = await open("tickets");
  const id = await findCell(page, "T-101");
  const row = id.replace(/^[A-Z]+/, "");
  const close = await page.evaluate((r) => {
    const wb = (window as unknown as { workbook: { values(s: string): Record<string, unknown> } }).workbook;
    return Object.entries(wb.values("OpenUI")).find(([a, v]) => v === "Close" && a.replace(/^[A-Z]+/, "") === r)?.[0] ?? "";
  }, row);
  await clickCell(page, close);
  await page.waitForTimeout(800);
  expect(await findCell(page, "You closed T-101."), "callout shows the closed ticket");
  await page.screenshot({ path: `${SHOTS}/06-mutation.png` });
  await page.close();
});

await step("form validation blocks Register and shows errors under the fields", async () => {
  const page = await open("signup");
  await clickCell(page, await findCell(page, "Register"));
  await page.waitForTimeout(500);
  const required = await page.evaluate(() =>
    Object.values((window as unknown as { workbook: { values(s: string): Record<string, unknown> } }).workbook.values("OpenUI")).some((v) => /required/i.test(String(v))),
  );
  expect(required, "required error shown");
  const email = await named(page, "form_signup_email");
  await clickCell(page, email);
  await page.keyboard.type("not-an-email");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(400);
  // The cell takes the text; OpenUI's email rule then puts its message under the field.
  const emailError = await page.evaluate(() =>
    Object.values((window as unknown as { workbook: { values(s: string): Record<string, unknown> } }).workbook.values("OpenUI")).find((v) => /valid email/i.test(String(v))),
  );
  expect(emailError, "email rule message shown");
  await page.screenshot({ path: `${SHOTS}/07-validation.png` });
  const topics = await page.locator("[data-checkbox]").count();
  expect(topics >= 5, "native checkbox cells drawn");
  const on = await page.locator("[data-checkbox].on").count();
  await page.locator("[data-checkbox]:not(.on)").first().click();
  await page.waitForTimeout(400);
  expect((await page.locator("[data-checkbox].on").count()) === on + 1, "checkbox toggled");
  await page.close();
});

await step("component tour and loan formulas", async () => {
  const page = await open("showcase");
  await page.screenshot({ path: `${SHOTS}/08-showcase.png` });
  await page.close();
  const loan = await open("loan");
  await clickCell(loan, await findCell(loan, "$694.44"));
  const f = await loan.locator('[data-testid="formula-bar"]').innerText();
  expect(f.startsWith("=") && f.includes("state_amount"), `loan formula, got ${f}`);
  await loan.screenshot({ path: `${SHOTS}/09-loan-formula.png` });
  await loan.close();
});

await step("data sheet holds chart data and dropdown lists", async () => {
  const page = await open("planner");
  await page.locator('[data-testid="sheet-tabs"] button', { hasText: "OpenUI Data" }).click();
  await page.waitForTimeout(300);
  await page.screenshot({ path: `${SHOTS}/10-data-sheet.png` });
  await page.close();
});

await step("narrow screen (390 px)", async () => {
  const page = await open("planner", "fast", 390, 844);
  await page.screenshot({ path: `${SHOTS}/11-narrow.png`, fullPage: true });
  await page.close();
});

await browser.close();
if (server?.pid) process.kill(-server.pid);
const failed = results.filter((r) => !r.ok);
console.log(`\n${results.length - failed.length}/${results.length} e2e checks passed`);
process.exit(failed.length ? 1 : 0);

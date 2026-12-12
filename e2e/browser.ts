/** Shared by the e2e checks and the demo recorder. */
import type { LaunchOptions } from "playwright";

/**
 * Playwright's own Chromium by default (npx playwright install chromium). CHROME_PATH runs a
 * system Chrome or Chromium instead; NO_SANDBOX=1 adds --no-sandbox (some containers need it).
 */
export function launchOptions(): LaunchOptions {
  return {
    ...(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : {}),
    ...(process.env.NO_SANDBOX ? { args: ["--no-sandbox"] } : {}),
  };
}

export const PORT = Number(process.env.PORT ?? 5305);
export const BASE = `http://localhost:${PORT}`;

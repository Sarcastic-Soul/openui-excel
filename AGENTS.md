# OpenUI for Excel: notes for agents

Renderer-track entry for the Burn The Chat OpenUI buildathon.

## Commands

- `npm run dev`: Vite on port 5305 (`PORT` overrides; https if `~/.office-addin-dev-certs/localhost.crt` exists, `HTTP=1` forces http). Preview at `/preview.html`, add-in pane at `/taskpane.html`, live endpoint `/api/chat`, `/api/status`.
- `npm run typecheck`, `npm test` (vitest, node), `npm run build`.
- `npm run e2e`: Playwright checks in the preview, screenshots to `docs/screenshots/`. Starts its own http server if the port is free. Uses Playwright's Chromium; `CHROME_PATH=/usr/bin/google-chrome NO_SANDBOX=1` for a system Chrome.
- `npm run demo`: slow scripted walkthrough with video to `out/demo-video/` (needs `npm run dev` running).
- `npm run validate:manifest`: Microsoft's validator (calls an online service).
- `npm run vendor`: regenerate `src/library/openui-schemas.generated.ts` from `@openuidev/react-ui/genui-lib` 0.20.3. Do not edit the generated file by hand.
- `npm run xlsx -- <program>`: export a demo program to `out/<program>.xlsx`.

## Rules for this folder

- Scratch files, logs, screenshots in progress: `.scratch/` (gitignored). Not `/tmp` (shared RAM disk with a per-user quota). Chrome still needs a short temp path, so do not set `TMPDIR` to `.scratch` for Playwright runs (socket path too long).
- Live model calls: at most 5 per day. The server counts them in `.scratch/live-calls.json`. Prefer replays (`demo/programs/*.oui`).
- The API key (`THESYS_API_KEY`) comes from the environment or a gitignored `.env` here (`OPENUI_EXCEL_ENV` may point at another env file) and is read inside the dev server only. Never print it, log it, commit it, or send it to the browser.
- Use lang-core's runtime for all language behavior. Painters only draw and call the hooks on `PaintScope`.
- Every component painter must work with the fake workbook's strict checks (no overlapping merges, no tables over merges, unique table headers, valid names).
- When the real Excel port needs a new behavior, teach `FakeWorkbook` the same behavior and add a test (`test/excel-behaviors.test.ts`): text coercion in General cells, unquoted name refs, only the UI sheet activated, clicks vs keyboard selection, table removal keeping values, range borders (EdgeTop/EdgeBottom are only a run's outer lines).
- Icons: Phosphor only (`@phosphor-icons/core` raw SVG). No Lucide. Accent is Excel green `#217346`.

## Architecture in one paragraph

`SheetRenderer` drives `createRendererRuntime` like lang-core's headless driver. Each render paints the evaluated tree onto a `Canvas` (a `WorkbookModel` for the UI sheet and the `OpenUI Data` sheet), resolves formula requests (`src/formulas/translate.ts`, only when a `$variable`'s named cell holds exactly its runtime value), diffs against the last applied model (`diffModels`) and sends the ops to a `WorkbookPort` in one batch. User edits come back as `onEdit` (routed to the control registered for that cell), clicks as `onClick` (single clicks, ExcelApi 1.10) or, without it, `onSelect` (routed to the clickable cell). Follow-ups in edit mode merge the patch into the program (`src/app/editing.ts`, lang-core `mergeStatements`) and render it with the same renderer, so the sheet is patched in place. `OfficeWorkbook` implements the port with Office.js; `FakeWorkbook` in memory. The preview (`src/preview/`) draws the fake like Excel; the task pane (`src/app/`) is shared with the add-in.

## Verified in real Excel

On 2026-12-13 `src/office/office-workbook.ts` ran in real Excel on the web and every item of the README checklist ("Run it inside Excel") passed. Changes to the port still cannot be run here: test them through `FakeWorkbook`.

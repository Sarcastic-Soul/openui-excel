# OpenUI for Excel: notes for agents

Renderer-track entry for the Burn The Chat OpenUI buildathon. Binding rules: `../RENDERER_BRIEF.md`.

## Commands

- `npm run dev`: Vite on port 5305 (https if `~/.office-addin-dev-certs/localhost.crt` exists, `HTTP=1` forces http). Preview at `/preview.html`, add-in pane at `/taskpane.html`, live endpoint `/api/chat`, `/api/status`.
- `npm run typecheck`, `npm test` (vitest, node), `npm run build`.
- `npm run e2e`: Playwright checks in the preview, screenshots to `docs/screenshots/`. Starts its own http server if 5305 is free.
- `npm run demo`: slow scripted walkthrough with video to `out/demo-video/` (needs `npm run dev` running).
- `npm run validate:manifest`: Microsoft's validator (calls an online service).
- `npm run vendor`: regenerate `src/library/openui-schemas.generated.ts` from `@openuidev/react-ui/genui-lib` 0.20.3. Do not edit the generated file by hand.
- `npm run xlsx -- <program>`: export a demo program to `out/<program>.xlsx`.

## Rules for this folder

- Scratch files, logs, screenshots in progress: `.scratch/` (gitignored). Not `/tmp` (shared RAM disk with a per-user quota). Chrome still needs a short temp path, so do not set `TMPDIR` to `.scratch` for Playwright runs (socket path too long).
- Live model calls: at most 5 per day. The server counts them in `.scratch/live-calls.json`. Prefer replays (`demo/programs/*.oui`).
- The API key is read from `../app/.env` inside the dev server only. Never print it, log it, or send it to the browser.
- Use lang-core's runtime for all language behavior. Painters only draw and call the hooks on `PaintScope`.
- Every component painter must work with the fake workbook's strict checks (no overlapping merges, no tables over merges, unique table headers, valid names).
- Icons: Phosphor only (`@phosphor-icons/core` raw SVG). No Lucide. Accent is Excel green `#217346`.

## Architecture in one paragraph

`SheetRenderer` drives `createRendererRuntime` like lang-core's headless driver. Each render paints the evaluated tree onto a `Canvas` (a `WorkbookModel` for the UI sheet and the `OpenUI Data` sheet), resolves formula requests (`src/formulas/translate.ts`, only when a `$variable`'s named cell holds exactly its runtime value), diffs against the last applied model (`diffModels`) and sends the ops to a `WorkbookPort` in one batch. User edits come back as `onEdit` (routed to the control registered for that cell), clicks as `onSelect` (routed to the clickable cell). `OfficeWorkbook` implements the port with Office.js; `FakeWorkbook` in memory. The preview (`src/preview/`) draws the fake like Excel; the task pane (`src/app/`) is shared with the add-in.

## Not verified yet

`src/office/office-workbook.ts` has not run inside real Excel (needs the owner's Microsoft account). See README, "Run it inside Excel".

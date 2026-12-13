# OpenUI for Excel

Demo video (1 min): https://youtu.be/6jox1m4VzxQ

An Excel add-in where a model's OpenUI Lang answer builds itself as a native, live spreadsheet while it streams: real tables, real charts, named state cells with data validation, and Excel formulas that keep working after the add-in closes.

![The planner answer drawn as a sheet](docs/screenshots/02-planner.png)

Each `$variable` lives in a named cell (`state_units`). Type a new value there and the OpenUI runtime updates; every cell whose expression maps to Excel is a real formula such as `="$"&(state_units*state_price)`, so Excel recalculates it too. Buttons are cells you click. Queries and mutations run through the same tool provider as any OpenUI renderer.

| Streaming in | Typing into a state cell | A cell dropdown |
| --- | --- | --- |
| ![](docs/screenshots/01-streaming.png) | ![](docs/screenshots/03-edit-state.png) | ![](docs/screenshots/04-dropdown.png) |
| **A live model answer** | **Form rules** | **Component tour** |
| ![](docs/screenshots/13-live-done.png) | ![](docs/screenshots/07-validation.png) | ![](docs/screenshots/08-showcase.png) |

The screenshots come from the browser preview: the same renderer and task pane, writing to an in-memory workbook that is drawn like Excel. Inside Excel the same code writes through Office.js.

## Install

```bash
git clone https://github.com/Sarcastic-Soul/openui-excel
cd openui-excel
npm install
npm run dev          # http://localhost:5305/preview.html (https when Office dev certs exist)
```

Open `http://localhost:5305/preview.html`, pick a saved answer, press **Replay**. No key and no model call needed. `PORT=5400 npm run dev` uses another port (the add-in manifest points at 5305).

Notes on `npm install`:

- npm 11+ may say that install scripts were blocked for `esbuild` and `@openuidev/lang-core`. That is harmless here: esbuild's script only checks its binary (the platform build comes as an optional dependency, and Vite 8 builds with Rolldown), and lang-core's script only sends anonymous install telemetry.
- Node 22 or newer.

## Usage

```ts
import { SheetRenderer } from "./src/render/renderer";
import { OfficeWorkbook } from "./src/office/office-workbook"; // or FakeWorkbook for tests

const workbook = new OfficeWorkbook();
await workbook.start(); // listens for the user's edits and clicks

const renderer = new SheetRenderer({
  port: workbook,
  toolProvider: { sales_by_month: async (args) => ({ rows: [] }) },
  onAction: (event) => console.log(event.type, event.humanFriendlyMessage),
});

for await (const text of streamOfAnswerSoFar) renderer.update(text, true);
renderer.update(finalText, false);
```

The renderer talks to the workbook through one small interface (`src/sheet/types.ts`):

```ts
interface WorkbookPort {
  apply(ops: SheetOp[]): Promise<void>;          // one batch = one Excel.run, synced in slices
  onEdit(listener: (edits: CellEdit[]) => void): () => void;
  onSelect(listener: (selection: CellSelection) => void): () => void;
  onClick?(listener: (selection: CellSelection) => void): () => void;  // single mouse clicks
  select(sheet: string, address: string): Promise<void>;
}
```

It has two implementations: `OfficeWorkbook` (Office.js) and `FakeWorkbook` (in memory). The fake is strict about what Excel rejects (overlapping merges, tables over merges, bad names, values that fail validation) and copies the Excel behaviors that matter to the renderer, each with a test in `test/excel-behaviors.test.ts`:

- Text such as `007`, `1/2`, `12%`, `$3,000` or `2024-01-05` written to a General cell turns into a number or date. The renderer gives such text the text format `@`, and the Office port sets the number format before the value.
- Names come back as `=OpenUI!$C$5`, without the quotes we write; both sides are compared after normalizing.
- Adding or resetting a sheet does not activate it. Only the `OpenUI` sheet is activated, once, on the first render.
- A mouse click on a cell fires every time, and inside a merged button it may name any cell of the merge (the renderer maps it to the button); moving the selection with arrows, Tab or Enter only changes the selection.
- Removing a table (convert to range, then clear formats) keeps its values and drops its formats, so the renderer rewrites those cells.
- While a batch is being written, events are off, so a value typed then fires no edit. After each batch the port reads the input cells back and reports what changed (a value typed mid-batch is not lost).
- Error text (`#N/A`, `#REF!`...), comma decimals (`1,5`) and text starting with `=` are converted too; they also get `@`, and a text cell never gets the leading apostrophe (it would show).
- A cell holds at most 32,767 characters; longer text is cut with `…`.
- The port writes a column of same-format cells as one range, and on a range Excel's top and bottom borders are only its outer edges. The fake writes the same runs with the same border rules, so a line left inside a run (an old card edge after a table grows) shows up in tests. The port clears the lines inside each run, and cells with a top or bottom border are written one by one.

All tests run against the fake.

## How it works

- **Language behavior comes from `@openuidev/lang-core` 1.3.0.** `createRendererRuntime` parses, evaluates, holds state, runs `@` functions, actions, `Query` and `Mutation`. The sheet renderer is driven exactly like lang-core's headless driver: render, commit, re-render on store changes.
- **Paint, diff, apply.** Each render paints the whole answer into a workbook model (cells, merges, tables, charts, validations, checkboxes, names), diffs it against what Excel already has, and sends only the changes as one batch. While a stream is coming in, renders are coalesced: replaying the ~2,500-character planner at the default speed takes 61 batches against the in-memory workbook and 46 when each batch takes 80 ms (the budget answer, whose statements arrive in bigger pieces: 28 and 25).
- **Stable layout.** Every element gets a range from a fixed 8-column grid (columns B to I). Columns A and J are margins; the `$variable` panel starts at K. A cell keeps its address as more of the answer streams in. Chart data and dropdown lists go to a second sheet, `OpenUI Data`, in column bands that stay put.
- **State in the workbook.** A `$variable` bound to an input is a named cell (`state_<name>`) styled with Excel's own *Input* cell style. Unbound `$variables` get a named cell in the state panel (in the Input style once the answer is complete, since an input bound to the variable may still be streaming in). Form fields without a binding get `form_<form>_<field>`. User edits go to `view.setFieldValue` / `resolveStateField` like react-lang's hooks; the runtime re-evaluates and the changed cells are rewritten.
- **Buttons.** A button is a styled cell. A single mouse click on it (`worksheet.onSingleClicked`, ExcelApi 1.10) runs `triggerAction` with the form name, like react-ui. Keyboard moves never press a button. A double click counts once. On Excel without click events, selecting the cell presses it, and the selection then moves to column A of the same row (no scroll jump) so the button can be pressed again. Buttons and inputs do nothing while the answer is still streaming, as in react-ui.
- **Follow-ups edit in place.** A follow-up (a `@ToAssistant` button's "Send to model", or Generate with "Edit the current sheet") asks the model in lang-core's edit mode: it answers with only the statements that change. `mergeStatements` folds them into the program and the same renderer draws the result, so only the changed cells are written and typed values stay. **Follow-up** in the task pane replays a saved edit (`demo/patches/planner.oui`) without a model call.
- **Big answers.** Each batch is one `Excel.run`. The port estimates each write's request size (about 110 bytes per property set plus the text) and syncs before a slice passes 1.5 MB, well under Excel on the web's 5 MB limit; a run of huge cells is split until it fits (`src/office/slices.ts`). A column of cells with the same format is written as one range, at most 500 rows. In batches over 200 cells, screen updating is suspended for each write slice. Events are turned back on in a request of their own, even when a batch fails.
- **Sheets.** Only `OpenUI` is activated, on every new Replay or Generate (not on follow-ups). `OpenUI Data` is created only when a chart or dropdown list needs it. Both are tracked by worksheet id, so renaming them does not break the add-in.

### Formulas: when an expression becomes a real Excel formula

A text or number prop is written as a formula only when Excel computes the same answer as the OpenUI runtime. Otherwise the cell gets the value the runtime computed. Translation is all or nothing per prop (`src/formulas/translate.ts`):

| OpenUI | Excel | Condition |
| --- | --- | --- |
| `$x` | `state_x` | The named cell holds exactly the runtime value. Dropdowns that show labels are not used. |
| `a + b` (text) | `a&b` | Either side is text at runtime. Booleans in text fall back (`true` vs `TRUE`). |
| `a + b`, `-`, `*` | same | Both sides are numbers in their cells (text gives `#VALUE!` in Excel, 0 in OpenUI). |
| `a / b` | `IF(b=0,0,a/b)` | OpenUI gives 0 for a zero divisor. A literal non-zero divisor needs no guard. |
| `a % b` | `IF(b=0,0,a-b*TRUNC(a/b))` | Keeps the dividend's sign like JavaScript. |
| `==`, `!=` | `=`, `EXACT(...)` | Numbers with `=`, text with `EXACT` (Excel's `=` ignores case). Mixed types fall back. |
| `<`, `>`, `<=`, `>=` | same | Numbers only. |
| `&&`, `\|\|`, `!` | `AND`, `OR`, `NOT` | Booleans only (OpenUI returns an operand, not a boolean). |
| `c ? a : b` | `IF(c,a,b)` | Both branches have the same type. |
| `@Round(x, n)` | `INT(x*10^n+0.5)/10^n` | Same half-up rounding as `Math.round`. |
| `@Floor`, `@Ceil`, `@Abs` | `INT`, `-INT(-x)`, `ABS` | |

Statements are inlined by the parser, so a model's intermediate values (`remaining = income - total`) still end in one formula over named cells (see the budget answer). Everything else (lists, `@Each`, `@Filter`, query results) stays a value and is rewritten when it changes. A formula only appears when it reads at least one `$variable`. Known gap: numbers joined into text use Excel's 15-digit formatting, so a float like `0.1 + 0.2` would print differently.

`npm test` includes a check that LibreOffice, opening the exported .xlsx with no cached results, computes every formula cell to the runtime's value, before and after a state change (planner, loan and the live budget answer).

## Supported components

All 82 components of `openuiLibrary` from `@openuidev/react-ui` 0.20.3. The prop schemas are vendored into `src/library/openui-schemas.generated.ts` by `npm run vendor`; a test checks the library spec is identical to react-ui's, so the model gets the standard prompt.

| Component | In Excel |
| --- | --- |
| Stack | Column: rows top to bottom with a blank row around blocks. Row: equal column shares side by side, wraps when narrow. |
| Card | Outlined range; `sunk` adds a light fill, `clear` has no outline. |
| CardHeader, InlineHeader, TextContent, Label | Text cells in sizes 9 to 18 pt; merged across the box, wrapped and row height grown for long text. Live formulas where possible. |
| MarkDownRenderer | Headings, bullets, numbered lists, quotes, code fences, rules; pipe tables become cells with a header border and a blank row under them. Inline marks are stripped; a `[link](url)` makes the cell a hyperlink. |
| Callout, TextCallout | Band in Excel's Good / Bad / Neutral style colors with a thick left edge. A bound `visible` hides after 3 s like react-ui. |
| CodeBlock | Consolas rows on a gray fill. |
| Image, ImageBlock, ImageGallery | `=IMAGE(url, alt)` in a merged area (Excel's image-in-cell, Microsoft 365 only, https URLs only). Other URLs, and Excel builds older than ExcelApi 1.16, get a link to the picture instead. Gallery: a grid of them with captions. |
| Separator | Thin bottom border across the box. |
| Table, Col | A real Excel table (`TableStyleMedium7`), header plus rows, number formats for number columns, columns grown to fit like AutoFit. Tags become colored cells, buttons become clickable cells. Shows "Loading…" while its query runs. |
| EditableTable | Excel table with per-column validation (list for `select`, decimal for `number`, date format, URL rule). Edited cells turn yellow; "Save changes" writes the form field and fires the action; "Reset" drops edits. |
| BarChart, HorizontalBarChart | Column / bar chart, clustered or stacked. Any chart is added once a series has a value (its rows are kept free until then), so Excel never shows an empty chart while a query runs. |
| LineChart, AreaChart | Line (smooth for `natural`) and area charts. `step` draws straight lines (Excel has no step line). |
| RadarChart | Radar chart. |
| PieChart, RadialChart | Pie, or doughnut for `donut` and RadialChart. `semiCircular` draws a full pie. |
| SingleStackedBarChart | 100% stacked bar. |
| ScatterChart, ScatterSeries, Point | XY scatter; `z` is ignored. |
| Series, Slice | Data rows on the `OpenUI Data` sheet. |
| Form, FormControl | Fields as label + input rows, errors and hints under the field, buttons at the end. Validation runs like react-ui: on edit (blur) and on a button press. |
| Input | Input-styled cell with data validation from the rules (number range, text length, email/URL custom rule); the placeholder is the input prompt. `password` uses the number format `;;;"••••••••"`. |
| TextArea | Merged multi-row input cell. |
| Select, SelectItem | In-cell dropdown (list validation) showing labels; the runtime gets the item value. |
| RadioGroup, RadioItem | Same in-cell dropdown, with the default applied like react-ui. |
| CheckBoxGroup, CheckBoxItem, SwitchGroup, SwitchItem | One native cell checkbox per item (ExcelApi 1.18) with its label beside it; TRUE/FALSE dropdown on older Excel. |
| Chips, ChipItem, OptionCards, OptionCard | `single`: dropdown. `multiple`: checkboxes. |
| DatePicker | `yyyy-mm-dd` date cell with date validation; `range` uses two cells. |
| Slider | Number cell with whole/decimal validation plus a `REPT("■")` bar formula next to it. |
| Button, Buttons, IconButton | Styled clickable cells (Excel green primary, outlined secondary, underlined tertiary, red destructive). Gray and inactive while streaming. |
| Tabs, TabItem | Clickable tab strip; the active tab's content below it. |
| Accordion, AccordionItem | Clickable ▸ / ▾ headers; first item open. |
| Steps, StepsItem | Numbered green cells with title and details. |
| Carousel | Slides side by side (at least 3 columns each), wrapping to new rows. |
| Modal | Drawn inline as a framed section with a ✕ cell that sets `open` to false (a sheet has no overlay). |
| Tag, TagBlock | Colored cells, one per tag. |
| Icon | A Unicode symbol for common icon names. |
| EntityList | Two-column list with header and footer rules, numbers right-aligned with thousands separators. |
| ListBlock, ListItem | Numbered or image rows; the action label is a clickable cell. |
| SnippetCardBlock, OverviewCardBlock, ContextCardBlock, CompositeCardBlock, VisualCardBlock and their items | Card grids, up to 4 per row; every cell of a card is clickable when the block has an action. |
| Text, BoldText, IconText, ImageText, ImageTextLarge, MetricIndicatorInline, MetricIndicatorWithStrikethrough | Card parts as formatted cells; trends as ▲ / ▼ in green / red; strikethrough for the old price. |

Unknown components draw `[Name]` and still draw any components passed to them; the `unknown-component` error is still reported. (lang-core would drop them, and a parent left with no valid children drops too, down to an empty sheet. The renderer rewrites `Foo(...)` to a placeholder before parsing; `placeholders: false` turns this off.) A component with a broken reference is dropped as the spec says, and the rest still draws; each unresolved reference is listed with the errors in the task pane. If nothing valid is left, the sheet says so and lists the errors instead of staying blank. A component that throws draws a short note and is reported through the runtime's render errors.

`@OpenUrl` opens only `http:` and `https:` URLs, through `Office.context.ui.openBrowserWindow` where Office supports it (`OpenBrowserWindowApi` 1.1).

Number rules with no bounds are custom rules (`=ISNUMBER(B5)`), not made-up limits.

**Requirements:** ExcelApi 1.9 (Excel on the web, Microsoft 365, Excel 2021). Used when present: 1.10 (click events; on 1.9 alone, selecting a button cell presses it), 1.13 (table resize), 1.16 (`IMAGE`), 1.18 (cell checkboxes; a TRUE/FALSE dropdown otherwise).

## Conformance and tests

| Check | Result |
| --- | --- |
| OpenUI 1.0 conformance, level 1 on lang-core (program and validation cases, `spec/fixtures/1.0`) | 59 / 59 |
| Level 1 through the sheet renderer: each program streamed into a `SheetRenderer`, its painted tree, errors, parse meta and state compared with `expected.json`; editing cases render `input.oui`, then stream `patch.oui` as a follow-up | 58 / 58 |
| Every fixture program with the 82-component library: no throw, every batch accepted by the strict fake, no render errors | 58 / 58 |
| Level 2 (interactions.json), run through the sheet renderer: typing into cells, clicking button cells | 12 / 12 |
| Streaming equals one render, at sheet level (every fixture, 7-character chunks) | 58 / 58 |
| All 82 components draw without errors, with the expected Excel object | 50 cases cover 82 / 82 |
| Demo programs: state edits, dropdowns, buttons, tabs, mutation, form rules, streaming | 17 |
| Excel behaviors in the fake (coercion, names, active sheet, clicks, merged buttons, edits during a batch, tables, range borders, request size, cell limit, data sheet, IMAGE) | 23 |
| Follow-up edits in place (no stale borders), placeholders, links, number formats | 8 |
| Library spec identical to react-ui 0.20.3, addresses, diff, fake, formula rules | 7 |
| xlsx export read back by exceljs; LibreOffice recalculation matches the runtime | 2 |
| **`npm test` total** | **352 passed** |
| Browser preview end to end (`npm run e2e`, Playwright) | 12 / 12 |
| Manifest (`npm run validate:manifest`, Microsoft's validator) | valid |

The fixtures are copied from the OpenUI repo (MIT) into `test/fixtures/1.0`. The level 1 runner is lang-core's own, pointed at the installed package.

```bash
npm run typecheck && npm test && npm run build
npx playwright install chromium   # once, for the e2e checks
npm run e2e                       # or CHROME_PATH=/usr/bin/google-chrome npm run e2e
npm run validate:manifest         # calls Microsoft's online validator, so it needs the network
npm run xlsx -- planner           # writes out/planner.xlsx
```

The xlsx test recalculates with LibreOffice when `soffice` is installed and is skipped otherwise.

## Demo: replay and live

**Replay (no model call).** `npm run dev`, open `http://localhost:5305/preview.html`, pick an answer, press Replay. `?replay=planner&speed=slow` starts one on load. Saved answers live in `demo/programs/*.oui`: planner, tickets, showcase, signup, loan, and budget (a real answer from the model, saved from one live call).

**Live.** Get an OpenUI Gateway key in the Thesys console (https://console.thesys.dev), then either `export THESYS_API_KEY=...` or `cp .env.example .env` and fill it in (`.env` is gitignored), and run `npm run dev`. The dev server reads the key inside its own process only and streams from OpenUI Gateway (`https://api.thesys.dev/v1`, model `google/gemini-4-hydrogen-free`) at `/api/chat`. The key never reaches the browser. The system prompt is lang-core's `generateSystemPrompt` for the full library plus the demo tools (edit mode for follow-ups). A counter in `.scratch/` caps live calls at 5 per day (`OPENUI_EXCEL_DAILY_LIMIT`). Type a prompt in the task pane and press Generate; a `@ToAssistant` button offers "Send to model", which continues in edit mode and patches the sheet in place.

**Demo scenario for a screen recording** (`npm run demo` plays it with a visible mouse and saves a video to `out/demo-video/`):

1. Replay "Sales planner" at slow speed: the header, the orange input cells, the KPI cards, the chart and the table appear while the answer streams.
2. Click the `Units per month` cell (the name box shows `state_units`), type 200, Enter: both totals change. Click the total: the formula bar shows `="$"&(state_units*state_price)`.
3. Open the Region dropdown, pick North: the query runs again and the chart and table redraw.
4. Click "Explain this plan": the action appears in the task pane.
5. Replay "Support desk", click Close on T-101: the mutation runs, the table reloads without it.
6. Replay "Budget tracker", type 1500 into Food: the callout formula updates to the new remaining amount.
7. Replay "Sales planner", press **Follow-up**: a saved edit-mode answer streams in; the header and KPI row change, a margin card appears, and the rest of the sheet keeps its cells.

## Run it inside Excel (needs your Microsoft account)

Verified on 2026-12-13: `OfficeWorkbook` ran in real Excel on the web and every item of the checklist below passed. Steps for Excel on the web:

1. `npm install`, then `npx office-addin-dev-certs install`. This creates a local certificate authority and a `localhost` certificate in `~/.office-addin-dev-certs/`. On Linux, also make your browser trust it: open `https://localhost:5305/taskpane.html` after step 2 and accept the certificate, or import `~/.office-addin-dev-certs/ca.crt` in the browser's certificate settings (Authorities).
2. `npm run dev`. With the certificates present it serves `https://localhost:5305`.
3. Check `https://localhost:5305/taskpane.html` opens without a certificate warning (it says "Open this add-in in Excel." outside Excel, which is expected).
4. Go to `https://excel.cloud.microsoft` (or office.com, then Excel), sign in with your Microsoft account, and create a blank workbook.
5. **Home > Add-ins > More Settings** (on some accounts: **Home > Add-ins > Advanced**, or **Insert > Add-ins > Upload My Add-in**), choose **Upload My Add-in**, **Browse**, pick `manifest.xml` from this folder, **Upload**.
6. An **OpenUI** button appears on the Home tab. Click it to open the task pane.

If the pane does not load:

- Newer Chrome checks Local Network Access, so it may block the task pane frame from `https://localhost` (Excel shows "Add-in Error") or ask for permission first. Allow local network access for `excel.cloud.microsoft` (the site's permission settings), or use Edge or Brave.
- Brave and Chrome on Linux keep their own list of trusted certificates. Import `~/.office-addin-dev-certs/ca.crt` under **Settings > Privacy and security > Manage certificates > Local certificates > Trusted Certificates**.
- After a failed load, a sideloaded add-in can disappear from the ribbon. Upload `manifest.xml` again (step 5).

Checklist once it is open:

- [x] Replay "Sales planner": two sheets appear, `OpenUI` (green tab) and `OpenUI Data`.
- [x] The name box shows `state_units` on the Units cell; Formulas > Name Manager lists the `state_` names.
- [x] Typing 200 in Units changes both totals; the total cell's formula reads `="$"&(state_units*state_price)`.
- [x] The Region cell has a dropdown; picking North redraws the chart (a real Excel chart you can select) and the table (a real Excel table).
- [x] The `OpenUI` sheet is the active one after the first replay.
- [x] Clicking "Explain this plan" adds an event in the task pane; moving onto it with the arrow keys does not.
- [x] Text that only looks like a number or date (Excel would turn `12%` into 0.12 and `2024-01-05` into a serial) shows as written: such cells have the `@` (Text) number format.
- [x] Press **Follow-up** after "Sales planner": no sheet reset, only the changed parts redraw.
- [x] Replay "Signup form": the Topics cells are real checkboxes (Excel builds with cell checkboxes) and toggling one works.
- [x] Close the task pane and change `state_price`: the formula cells still recalculate (Monthly revenue, and Margin after the follow-up). Plan total waits for the add-in: it reads `$months`, a dropdown that shows labels, so it is a value, not a formula.
- If anything fails, the task pane console (F12 in the browser) shows the batch that failed; the add-in applies a failed batch again op by op and skips the op that Excel refused.

The sideloaded manifest is stored in the browser's local storage; repeat step 5 after clearing site data.

## Project layout

```
src/render/       renderer, canvas (drawing surface), paint scope (react-lang hooks for a sheet), state panel
src/components/   sheet painters for all 82 components
src/formulas/     OpenUI expression -> Excel formula
src/sheet/        workbook model, diff to ops, the WorkbookPort interface
src/fake/         in-memory workbook used by tests and the preview
src/office/       WorkbookPort over Office.js
src/app/          task pane and session (replay, live, follow-up edits), shared by Excel and the preview
src/preview/      Excel-like grid drawing the fake workbook, charts as SVG
src/xlsx/         .xlsx export with exceljs
server/           /api/chat for live mode (Vite dev-server plugin)
demo/             saved answers, a saved follow-up patch, demo tools (Query / Mutation)
test/             unit, component, conformance and xlsx tests
e2e/              Playwright checks and the demo recorder
```

## License

MIT. Fixtures in `test/fixtures/1.0` and the vendored schemas come from [OpenUI](https://github.com/thesysdev/openui) (MIT).

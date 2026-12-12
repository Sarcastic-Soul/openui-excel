// Every one of the 82 openuiLibrary components draws without errors, with the Excel object it
// maps to. Child-only components (Col, Series, SelectItem, ...) are drawn through their parent.
import { describe, expect, it } from "vitest";
import { openuiComponentDefs } from "../src/library/openui-schemas.generated";
import type { SheetContent } from "../src/sheet/model";
import { mount } from "./helpers";

type Check = (s: SheetContent) => void;
const table: Check = (s) => expect(s.tables.size).toBe(1);
const chart = (kind: string): Check => (s) => expect([...s.charts.values()].map((c) => c.kind)).toEqual([kind]);
const list: Check = (s) => expect([...s.validations.values()].some((v) => v.rule.kind === "list")).toBe(true);
const checkbox: Check = (s) => expect(s.checkboxes.size).toBeGreaterThan(0);
const formula = (re: RegExp): Check => (s) => expect([...s.cells.values()].some((c) => re.test(c.formula ?? ""))).toBe(true);

const S = (labels = '["Q1", "Q2", "Q3"]') => `${labels}, [Series("North", [3, 5, 4]), Series("South", [2, 4, 6])]`;
const img = '"https://example.com/a.png"';

/** [program root expression, components it covers, check]. */
const CASES: [string, string[], Check?][] = [
  ['Stack([TextContent("a"), TextContent("b")], "row")', ["Stack", "TextContent"]],
  ['Card([CardHeader("Title", "Sub"), TextContent("Body")])', ["Card", "CardHeader"]],
  ['MarkDownRenderer("# Hi\\n- **one**\\n- two\\n\\n| a | b |\\n|---|---|\\n| 1 | 2 |", "card")', ["MarkDownRenderer"]],
  ['Callout("warning", "Careful", "Something")', ["Callout"]],
  ['TextCallout("success", "Done", "All good")', ["TextCallout"]],
  [`Image("A picture", ${img})`, ["Image"], formula(/^=IMAGE\(/)],
  [`ImageBlock(${img}, "alt")`, ["ImageBlock"], formula(/^=IMAGE\(/)],
  [`ImageGallery([{src: ${img}, alt: "one"}, {src: ${img}, alt: "two", details: "d"}])`, ["ImageGallery"], formula(/^=IMAGE\(/)],
  ['CodeBlock("ts", "const a = 1;\\nconst b = 2;")', ["CodeBlock"]],
  ['InlineHeader("Heading", "Description")', ["InlineHeader"]],
  ['Table([Col("Name", ["a", "b"]), Col("Qty", [1, 2], "number")])', ["Table", "Col"], table],
  [
    'EditableTable("people", [{type: "text", key: "name", header: "Name"}, {type: "number", key: "age", header: "Age"}, {type: "select", key: "role", header: "Role", options: [{value: "a", label: "Admin"}]}, {type: "date-single", key: "since", header: "Since"}, {type: "url", key: "site", header: "Site"}], [{id: "1", values: ["Ada", 36, "a", "2024-01-02", "https://a.dev"]}])',
    ["EditableTable"],
    table,
  ],
  [`BarChart(${S()}, "stacked", "Quarter", "Units")`, ["BarChart", "Series"], chart("ColumnStacked")],
  [`LineChart(${S()}, "natural")`, ["LineChart"], chart("Line")],
  [`AreaChart(${S()})`, ["AreaChart"], chart("Area")],
  [`RadarChart(${S()})`, ["RadarChart"], chart("Radar")],
  [`HorizontalBarChart(${S()})`, ["HorizontalBarChart"], chart("BarClustered")],
  ['PieChart(["a", "b"], [1, 2])', ["PieChart"], chart("Pie")],
  ['RadialChart(["a", "b"], [1, 2])', ["RadialChart"], chart("Doughnut")],
  ['SingleStackedBarChart(["a", "b"], [1, 2])', ["SingleStackedBarChart"], chart("BarStacked100")],
  ['Stack([TextContent("x"), Slice("a", 1)])', ["Slice"]],
  ['ScatterChart([ScatterSeries("s", [Point(1, 2), Point(3, 4, 5)])], "x", "y")', ["ScatterChart", "ScatterSeries", "Point"], chart("XYScatter")],
  [
    'Form("f", Buttons([Button("Go", @ToAssistant("go")), Button("No", null, "secondary", "destructive")], "row"), [FormControl("Name", Input("name", "Your name", "text", {required: true}), "hint"), FormControl("Bio", TextArea("bio", "About", 3))])',
    ["Form", "FormControl", "Input", "TextArea", "Buttons", "Button"],
  ],
  ['Label("A label")', ["Label"]],
  ['Form("f", Buttons([]), [FormControl("Pick", Select("s", [SelectItem("a", "A"), SelectItem("b", "B")]))])', ["Select", "SelectItem"], list],
  ['Form("f", Buttons([]), [FormControl("When", DatePicker("d", "range"))])', ["DatePicker"]],
  ['Form("f", Buttons([]), [FormControl("Level", Slider("s", "continuous", 0, 100, 5, [40]))])', ["Slider"], formula(/REPT/)],
  ['Form("f", Buttons([]), [FormControl("Tick", CheckBoxGroup("c", [CheckBoxItem("One", "first", "one", true)]))])', ["CheckBoxGroup", "CheckBoxItem"], checkbox],
  ['Form("f", Buttons([]), [FormControl("Pick", RadioGroup("r", [RadioItem("One", "first", "one"), RadioItem("Two", "second", "two")], "one"))])', ["RadioGroup", "RadioItem"], list],
  ['SwitchGroup("sw", [SwitchItem("Wifi", "on", "wifi", true)])', ["SwitchGroup", "SwitchItem"], checkbox],
  ['Form("f", Buttons([]), [FormControl("Tags", Chips("c", "multiple", [ChipItem("a", "A"), ChipItem("b", "B", Icon("star"))]))])', ["Chips", "ChipItem", "Icon"], checkbox],
  ['Form("f", Buttons([]), [FormControl("Plan", OptionCards("o", "single", [OptionCard("a", "A", "first"), OptionCard("b", "B")]))])', ["OptionCards", "OptionCard"], list],
  ['IconButton("Search", Icon("search"), @OpenUrl("https://example.com"))', ["IconButton"]],
  ['Tabs([TabItem("a", "First", [TextContent("one")]), TabItem("b", "Second", [TextContent("two")])])', ["Tabs", "TabItem"]],
  ['Accordion([AccordionItem("a", "First", [TextContent("one")])])', ["Accordion", "AccordionItem"]],
  ['Steps([StepsItem("One", "do this"), StepsItem("Two", "then that")])', ["Steps", "StepsItem"]],
  ['Carousel([[TextContent("one")], [TextContent("two")]], "card")', ["Carousel"]],
  ['Stack([TextContent("a"), Separator(), TextContent("b")])', ["Separator"]],
  ['TagBlock(["one", "two"], "md")', ["TagBlock"]],
  ['Stack([Tag("New", Icon("star"), "sm", "info")])', ["Tag"]],
  ['EntityList([{left: "a", right: "1", rightVariant: "number"}], "default", {left: "Name", right: "Value"}, {left: "Total", right: "1"})', ["EntityList"]],
  ['ListBlock([ListItem("One", "sub", null, "Open", @ToAssistant("open"))], "number")', ["ListBlock", "ListItem"]],
  [
    'SnippetCardBlock([SnippetCardItem("a", IconText(Icon("star"), "info", "md", "Title", "sub"), BoldText("number", "42", "items"))], "grid", true, @ToAssistant("pick"))',
    ["SnippetCardBlock", "SnippetCardItem", "IconText", "BoldText"],
  ],
  [
    'OverviewCardBlock([OverviewCardItem("a", Text("text", "Revenue", "Q3"), MetricIndicatorInline("$1M", "vs Q2", {direction: "up", value: 4}))])',
    ["OverviewCardBlock", "OverviewCardItem", "Text", "MetricIndicatorInline"],
  ],
  ['ContextCardBlock([ContextCardItem("a", "Title", "Body", "gray")])', ["ContextCardBlock", "ContextCardItem"]],
  [
    `CompositeCardBlock([CompositeCardItem("a", ImageText(${img}, "alt", "Title", "sub"), [TagBlock(["x"])], {price: MetricIndicatorWithStrikethrough("$5", "now", "$9"), button: Button("Buy", @ToAssistant("buy"))})])`,
    ["CompositeCardBlock", "CompositeCardItem", "ImageText", "MetricIndicatorWithStrikethrough"],
  ],
  [`CompositeCardBlock([CompositeCardItem("b", ImageTextLarge(${img}, "alt", "Big title"))])`, ["ImageTextLarge"]],
  [`VisualCardBlock([VisualCardItem(BoldText("text", "Trip"), "a", ${img}, Tag("New"))])`, ["VisualCardBlock", "VisualCardItem"]],
  ['Stack([Modal("Details", true, [TextContent("inside")])])', ["Modal"]],
];

describe("all 82 components", () => {
  it("every component is covered by a case", () => {
    const covered = new Set(CASES.flatMap(([, names]) => names));
    const missing = openuiComponentDefs.map((d) => d.name).filter((n) => !covered.has(n));
    expect(missing).toEqual([]);
    expect(openuiComponentDefs.length).toBe(82);
  });

  for (const [expr, names, check] of CASES) {
    it(names.join(", "), async () => {
      const t = await mount(`root = ${expr}`);
      const ui = t.sheet();
      const texts = [...ui.cells.values()].map((c) => String(c.value ?? ""));
      expect(t.errors()).toEqual([]);
      expect(texts.filter((s) => /could not be drawn|^\[[A-Z]\w+\]$/.test(s))).toEqual([]);
      expect(texts.some((s) => s !== "")).toBe(true);
      check?.(ui);
    });
  }
});

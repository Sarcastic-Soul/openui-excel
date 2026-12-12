import { isElementNode, type ElementNode } from "@openuidev/lang-core";
import { isNumericString } from "../formulas/translate";
import type { CellValue } from "../sheet/types";

export const str = (v: unknown, fallback = ""): string =>
  v == null ? fallback : typeof v === "string" ? v : typeof v === "object" ? JSON.stringify(v) : String(v);

export const num = (v: unknown, fallback = 0): number => {
  const n = typeof v === "number" ? v : Number(v);
  return Number.isFinite(n) ? n : fallback;
};

export const asArray = <T = unknown>(v: unknown): T[] => (Array.isArray(v) ? (v as T[]) : v == null ? [] : [v as T]);

export const elements = (v: unknown): ElementNode[] => asArray(v).filter(isElementNode);

/** A value as a cell holds it: numeric strings become numbers, objects JSON text. */
export function cellValue(v: unknown): CellValue {
  if (v == null) return null;
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  if (typeof v === "boolean") return v;
  if (typeof v === "string") return isNumericString(v) ? Number(v) : v;
  return JSON.stringify(v);
}

/** Markdown inline marks removed: **bold**, _em_, `code`, [text](url). */
export function plainText(markdown: string): string {
  return markdown
    .replace(/!\[([^\]]*)\]\([^)]*\)/g, "$1")
    .replace(/\[([^\]]+)\]\(([^)]*)\)/g, "$1")
    .replace(/(\*\*|__)(.+?)\1/g, "$2")
    .replace(/(^|[^\w*])[*_](\S(?:.*?\S)?)[*_](?=$|[^\w*])/g, "$1$2")
    .replace(/`([^`]+)`/g, "$1");
}

/** The first markdown link's URL, when it is http(s) or mailto (the cell becomes a hyperlink). */
export function firstLink(markdown: string): string | undefined {
  const m = /(?<!!)\[[^\]]+\]\(([^)\s]+)\)/.exec(markdown);
  return m && /^(https?:|mailto:)/i.test(m[1]) ? m[1] : undefined;
}

/** Whole text wrapped in **...**: draw it bold. */
export const isAllBold = (text: string) => /^\s*(\*\*|__)[^*_]+\1\s*$/.test(text);

/**
 * Icon names (lucide-style kebab-case, as the standard library's prompt uses) drawn as Unicode
 * symbols, since cells hold text. Unknown names fall back to a dot.
 */
const ICONS: [RegExp, string][] = [
  [/check|done|success|tick/, "✓"],
  [/^x$|close|cancel|cross|remove/, "✕"],
  [/alert|warn|triangle/, "⚠"],
  [/info|help|question/, "ⓘ"],
  [/star|favorite/, "★"],
  [/heart|like/, "♥"],
  [/arrow-up|trending-up|increase|rise/, "▲"],
  [/arrow-down|trending-down|decrease|fall/, "▼"],
  [/arrow-right|chevron-right|next|forward/, "→"],
  [/arrow-left|chevron-left|back|prev/, "←"],
  [/plus|add|new/, "+"],
  [/minus|subtract/, "−"],
  [/search|find/, "⌕"],
  [/mail|email|envelope|inbox/, "✉"],
  [/phone|call/, "☎"],
  [/calendar|date|event/, "▦"],
  [/clock|time|timer|history/, "◷"],
  [/user|person|account|profile|people|users/, "◉"],
  [/home|house/, "⌂"],
  [/settings|gear|cog|config/, "⚙"],
  [/lock|secure|shield/, "⚿"],
  [/dollar|money|price|wallet|credit|payment|bank|coin/, "$"],
  [/cart|shop|bag|store/, "⛟"],
  [/chart|graph|bar|analytics|activity|pie/, "▤"],
  [/file|doc|page|note|clipboard/, "▭"],
  [/folder/, "▱"],
  [/link|external/, "↗"],
  [/download/, "⤓"],
  [/upload/, "⤒"],
  [/edit|pencil|pen/, "✎"],
  [/trash|delete|bin/, "⌫"],
  [/sun|weather|cloud|rain|snow/, "☀"],
  [/moon|night/, "☾"],
  [/map|pin|location|globe|world|navigation/, "⌖"],
  [/bell|notification/, "♪"],
  [/flag/, "⚑"],
  [/bolt|zap|flash|energy/, "ϟ"],
  [/package|box|truck|ship|delivery/, "▣"],
  [/rocket|launch/, "↑"],
  [/sparkle|magic|wand/, "✦"],
  [/code|terminal/, "⌨"],
  [/play/, "▶"],
  [/pause/, "❚❚"],
];

export function iconSymbol(name: unknown): string {
  const n = str(name).toLowerCase();
  if (!n) return "";
  for (const [re, symbol] of ICONS) if (re.test(n)) return symbol;
  return "•";
}

/** The icon symbol of an Icon element (or a bare name). */
export function iconOf(value: unknown): string {
  if (isElementNode(value)) return value.typeName === "Icon" ? iconSymbol(value.props.name) : "";
  return typeof value === "string" ? iconSymbol(value) : "";
}

/** Readable text for an element that has to fit in one cell (table cells, card titles). */
export function inlineText(value: unknown): string {
  if (value == null) return "";
  if (Array.isArray(value)) return value.map(inlineText).filter(Boolean).join(", ");
  if (!isElementNode(value)) return typeof value === "object" ? JSON.stringify(value) : String(value);
  const p = value.props;
  switch (value.typeName) {
    case "Tag":
      return `${iconOf(p.icon) ? `${iconOf(p.icon)} ` : ""}${str(p.text)}`;
    case "Icon":
      return iconSymbol(p.name);
    case "TextContent":
      return plainText(str(p.text));
    case "Button":
    case "Label":
      return str(p.label ?? p.text);
    case "IconButton":
      return iconOf(p.icon) || str(p.name);
    case "Text":
    case "BoldText":
    case "MetricIndicatorInline":
    case "MetricIndicatorWithStrikethrough":
      return str(p.value);
    case "IconText":
    case "ImageText":
    case "ImageTextLarge":
      return str(p.title);
    case "TagBlock":
      return asArray(p.tags).map((t) => str(t)).join(", ");
    default:
      return Object.values(p)
        .filter((v) => typeof v === "string" || typeof v === "number")
        .join(" ");
  }
}

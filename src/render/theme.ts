/**
 * Colors and sizes. Where Excel has a built-in look for something, the sheet uses it: inputs use
 * the "Input" cell style, success/error/warning use "Good"/"Bad"/"Neutral", charts and tables
 * use the default Office theme, buttons use Excel green.
 */
import type { CellFormat } from "../sheet/types";

export const theme = {
  fontSize: 11,
  ink: "#1F2328",
  muted: "#59636E",
  faint: "#8C959F",
  border: "#D0D7DE",
  sunk: "#F6F8FA",
  accent: "#217346",
  accentSoft: "#E2EFDA",
  defaultColWidth: 96,
  defaultRowHeight: 20,
  marginColWidth: 16,
  contentCols: 8,
  tableStyle: "TableStyleMedium7",
  /** Office theme series colors, in Excel's order. */
  series: ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E"],
};

/** Excel's "Input" cell style. */
export const inputCell: CellFormat = {
  fill: "#FFCC99",
  color: "#3F3F76",
  borders: {
    top: { color: "#7F7F7F" },
    bottom: { color: "#7F7F7F" },
    left: { color: "#7F7F7F" },
    right: { color: "#7F7F7F" },
  },
};

export type Tone = "neutral" | "info" | "success" | "warning" | "danger";

/** Excel's Good / Bad / Neutral styles, plus a light blue and a gray. */
export const tones: Record<Tone, { fill: string; color: string; edge: string }> = {
  neutral: { fill: "#EDEDED", color: "#3A3A3A", edge: "#A5A5A5" },
  info: { fill: "#DDEBF7", color: "#1F4E78", edge: "#5B9BD5" },
  success: { fill: "#C6EFCE", color: "#006100", edge: "#70AD47" },
  warning: { fill: "#FFEB9C", color: "#9C5700", edge: "#FFC000" },
  danger: { fill: "#FFC7CE", color: "#9C0006", edge: "#C00000" },
};

export function toneOf(variant: unknown): Tone {
  switch (variant) {
    case "info":
      return "info";
    case "success":
      return "success";
    case "warning":
      return "warning";
    case "error":
    case "danger":
    case "destructive":
      return "danger";
    default:
      return "neutral";
  }
}

export const buttonStyles: Record<string, CellFormat> = {
  primary: { fill: "#217346", color: "#FFFFFF", bold: true, hAlign: "Center" },
  secondary: {
    fill: "#F3F3F3",
    color: "#1F2328",
    bold: true,
    hAlign: "Center",
    borders: {
      top: { color: "#A5A5A5" },
      bottom: { color: "#A5A5A5" },
      left: { color: "#A5A5A5" },
      right: { color: "#A5A5A5" },
    },
  },
  tertiary: { color: "#217346", bold: true, underline: true, hAlign: "Center" },
  destructive: { fill: "#C00000", color: "#FFFFFF", bold: true, hAlign: "Center" },
  disabled: { fill: "#E7E7E7", color: "#8C959F", bold: true, hAlign: "Center" },
};

import type { Align, VAlign } from "../model/CellStyle";

export type FormatAction =
  | { type: "bold" | "italic" | "underline" | "strike" | "clear" | "textwrap" }
  | { type: "align"; value: Align }
  | { type: "valign"; value: VAlign }
  | { type: "color" | "bgcolor" | "fontFamily" | "numFmt"; value: string }
  | { type: "fontSizePt"; value: number }
  | { type: "setUnderline"; value: boolean | "double" }
  | { type: "indent"; value: 1 | -1 }
  | { type: "rotation"; value: number | "vertical" }
  | { type: "decimal"; value: 1 | -1 };

export type BorderMode = "all" | "outside" | "none" | "top" | "bottom" | "left" | "right" | "inside"
  | "thickOutside" | "doubleBottom" | "thickBottom" | "topBottom" | "topThickBottom" | "topDoubleBottom";

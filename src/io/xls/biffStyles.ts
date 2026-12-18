import { normalizeStyle, type BorderStyle, type CellStyle } from "../../model/CellStyle";
import { excelColorToCss } from "../xlsx/excelColor";
import { biffString, type BiffRecord } from "./biff";

export const FORMATS: Record<number, string> = {
  1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
  5: '"$"#,##0;("$"#,##0)', 6: '"$"#,##0;[Red]("$"#,##0)',
  7: '"$"#,##0.00;("$"#,##0.00)', 8: '"$"#,##0.00;[Red]("$"#,##0.00)',
  9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "m/d/yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
  20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm",
  27: "yyyy/m/d", 30: "m/d/yy", 31: 'yyyy"年"m"月"d"日"', 32: 'h"时"mm"分"', 33: 'h"时"mm"分"ss"秒"',
  34: "yyyy/m", 35: "m/d", 36: "m/d/yy",
  37: "#,##0;(#,##0)", 38: "#,##0;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
  50: "yyyy/m/d", 51: 'yyyy"年"m"月"d"日"', 52: "yyyy/m", 53: "m/d",
  54: 'm"月"d"日"', 55: 'h"时"mm"分"', 56: 'h"时"mm"分"ss"秒"', 57: "yyyy/m",
  58: 'm"月"d"日"',
};

export const BORDER = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
  "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];

/** XF, Font and Palette indices are workbook-wide. Resolve once and intern the styles. */
export class BiffStyles {
  private readonly fonts: BiffRecord[] = [];
  private readonly formats = new Map<number, string>();
  private readonly frames: BiffRecord[] = [];
  private palette: string[] = [];
  private readonly cached = new Map<number, number | undefined>();
  private readonly indices = new Map<string, number>();
  readonly styles: CellStyle[] = [];

  read(record: BiffRecord): void {
    const { id, bytes, view } = record;
    switch (id) {
      case 0x0031: this.fonts.push(record); break;
      case 0x041e: this.formats.set(view.getUint16(0, true), biffString(bytes, 4, view.getUint16(2, true)).text); break;
      case 0x00e0: this.frames.push(record); break;
      case 0x0092: {
        const count = view.getUint16(0, true);
        if (2 + count * 4 > bytes.length) throw new RangeError("BIFF palette");
        this.palette = Array.from({ length: count }, (_, index) =>
          "#" + [...bytes.subarray(2 + index * 4, 5 + index * 4)].map((n) => n.toString(16).padStart(2, "0")).join(""));
        break;
      }
    }
  }

  cell(index: number, text: boolean): number | undefined {
    const key = 2 * index + Number(text);
    if (this.cached.has(key)) return this.cached.get(key);
    const source = this.frames[index];
    if (!source && this.frames.length) throw new RangeError("BIFF XF index");
    const style = source ? this.convert(source.view) : {};
    if (text) style.numFmt = "@";
    const normalized = JSON.stringify(normalizeStyle(style));
    let found = this.indices.get(normalized);
    if (found === undefined && normalized !== "{}") {
      found = this.styles.push(style) - 1;
      this.indices.set(normalized, found);
    }
    this.cached.set(key, found);
    return found;
  }

  numberFormat(style: number | undefined): string | undefined {
    return style === undefined ? undefined : this.styles[style]?.numFmt;
  }

  chartPalette(): string[] {
    return Array.from({ length: 56 }, (_, i) => this.color(i + 8));
  }

  chartFormat(id: number): string | undefined {
    return this.formats.get(id);
  }

  fontStyle(fontIndex: number): CellStyle {
    const style: CellStyle = {};
    // BIFF reserves index 4 although it is not present in the Font record list.
    const font = this.fonts[fontIndex > 4 ? fontIndex - 1 : fontIndex];
    if (font) {
      const { bytes, view: record } = font;
      const flags = record.getUint16(2, true);
      const underline = record.getUint8(10);
      style.font = { name: biffString(bytes, 15, record.getUint8(14)).text,
        size: record.getUint16(0, true) / 20, bold: record.getUint16(6, true) >= 700, italic: Boolean(flags & 2) };
      const color = record.getUint16(4, true);
      if (color < 64) style.color = this.color(color);
      if (underline) style.underline = underline === 2 || underline === 0x22 ? "double" : true;
      if (flags & 8) style.strike = true;
    }

    return style;
  }

  private convert(view: DataView): CellStyle {
    if (view.byteLength < 20) throw new RangeError("BIFF XF length");
    const style: CellStyle = {};
    const xf = view.getUint16(4, true);
    const parent = this.frames[xf >>> 4]?.view;
    const protection = ((xf & 4) || (view.getUint8(9) & 128) ? undefined : parent)?.getUint16(4, true) ?? xf;
    if (!(protection & 1)) style.locked = false;
    if (protection & 2) style.hidden = true;
    Object.assign(style, this.fontStyle(view.getUint16(0, true)));
    const fmt = view.getUint16(2, true);
    style.numFmt = this.formats.get(fmt) ?? FORMATS[fmt];
    const alignment = view.getUint8(6);
    style.align = ([undefined, "left", "center", "right"] as const)[alignment & 7];
    style.valign = (["top", "middle", "bottom"] as const)[(alignment >>> 4) & 7];
    if (alignment & 8) style.textwrap = true;
    const rotation = view.getUint8(7);
    if (rotation) style.rotation = rotation === 255 ? "vertical" : rotation <= 90 ? rotation : 90 - rotation;
    style.indent = (view.getUint8(8) & 15) || undefined;

    const edges = view.getUint32(10, true);
    const fills = view.getUint32(14, true);
    const border: BorderStyle = {};
    const sides = ["left", "right", "top", "bottom"] as const;
    const colors = [(edges >>> 16) & 127, (edges >>> 23) & 127, fills & 127, (fills >>> 7) & 127];
    sides.forEach((side, i) => {
      const name = BORDER[(edges >>> (4 * i)) & 15];
      if (name) border[side] = [name, this.color(colors[i])];
    });
    const diagonal = BORDER[(fills >>> 21) & 15];
    if (diagonal && (edges >>> 30)) {
      border.diagonal = { stroke: [diagonal, this.color((fills >>> 14) & 127)],
        up: Boolean(edges & 0x80000000), down: Boolean(edges & 0x40000000) };
    }
    if (Object.keys(border).length) style.border = border;
    if (fills >>> 26) style.bgcolor = this.color(view.getUint16(18, true) & 127, "#ffffff");
    return style;
  }

  private color(index: number, fallback = "#000000"): string {
    // BIFF8 defines index 31 as RGB(204,204,255); the OOXML fallback differs at this index.
    return this.palette[index - 8] ?? (index === 31 ? "#ccccff" : excelColorToCss({ indexed: index }, fallback));
  }
}

import { t } from "../../i18n/locale";
import type { CellStyle } from "../../model/CellStyle";
import { DEFAULT_STYLE } from "../../model/CellStyle";
import { excelColorToCss } from "../xlsx/excelColor";
import { BORDER, FORMATS } from "./biffStyles";
import { BiffWriter } from "./BiffWriter";

const builtIn = new Map(Object.entries(FORMATS).map(([n, code]) => [code, Number(n)]));
const styleLimit = () => new Error(t("样式数量超过 XLS 的限制，请减少不同的字体、格式或单元格样式。"));

export class WriteStyles {
  private readonly frames = new Map<string, number>();
  private readonly fonts = new Map<string, number>();
  private readonly formats = new Map<string, number>();
  private readonly colors: number[] = [];
  private readonly fontRecords = new BiffWriter();
  private readonly xfRecords = new BiffWriter();

  constructor(palette?: string[]) {
    if (palette) this.colors = palette.map(css => parseInt(css.slice(1), 16));
    // Excel reserves XF 0..14 for built-in style frames and 15 for normal cells.
    this.font({});
    for (let i = 0; i < 15; i++) this.frame({}, true);
    this.index({});
  }

  index(style: CellStyle): number {
    const key = JSON.stringify(style);
    let result = this.frames.get(key);
    if (result === undefined) {
      result = this.frames.size + 15;
      if (result >= 4000) throw styleLimit();
      this.frame(style, false);
      this.frames.set(key, result);
    }
    return result;
  }

  color(css: string | undefined, fallback: number): number {
    if (!css || !/^#[\da-f]{6}$/i.test(css)) return fallback;
    const rgb = parseInt(css.slice(1), 16);
    const match = this.colors.indexOf(rgb);
    if (match >= 0) return match + 8;
    if (this.colors.length < 56) return this.colors.push(rgb) + 7;
    let best = 0, distance = Infinity;
    this.colors.forEach((other, i) => {
      let d = 0;
      for (const shift of [0, 8, 16]) d += (((other >> shift) & 255) - ((rgb >> shift) & 255)) ** 2;
      if (d < distance) { distance = d; best = i; }
    });
    return best + 8;
  }

  font(style: CellStyle) {
    const { name = DEFAULT_STYLE.font.name ?? "Arial", size = 10, bold, italic } = style.font ?? {};
    const color = this.color(style.color, 0x7fff);
    const key = JSON.stringify([name, size, bold, italic, color, style.strike, style.underline]);
    const found = this.fonts.get(key);
    if (found !== undefined) return found;
    const index = this.fonts.size + Number(this.fonts.size >= 4);
    if (index > 510) throw styleLimit();
    this.fonts.set(key, index);
    const flags = (bold ? 1 : 0) | (italic ? 2 : 0) | (style.underline ? 4 : 0) | (style.strike ? 8 : 0);
    this.fontRecords.record(0x31, w => w.word(Math.round(size * 20)).word(flags).word(color)
      .word(bold ? 700 : 400).word(0).byte(style.underline === "double" ? 2 : style.underline ? 1 : 0)
      .byte(0).byte(0).byte(0).string(name, true));
    return index;
  }

  format(code = "General"): number {
    if (!code || code === "General") return 0;
    const known = builtIn.get(code) ?? this.formats.get(code);
    if (known !== undefined) return known;
    if (this.formats.size >= 210 || code.length > 255) throw styleLimit();
    const id = 164 + this.formats.size;
    this.formats.set(code, id);
    return id;
  }

  private frame(s: CellStyle, builtin: boolean) {
    const protection = (s.locked === false ? 0 : 1) | (s.hidden ? 2 : 0);
    const align = (s.align ? { left: 1, center: 2, right: 3 }[s.align] : 0) | (s.textwrap ? 8 : 0)
      | ({ top: 0, middle: 1, bottom: 2 }[s.valign ?? "bottom"] << 4);
    const angle = s.rotation ?? 0;
    const edges = [s.border?.left, s.border?.right, s.border?.top, s.border?.bottom, s.border?.diagonal?.stroke];
    const lines = edges.map(side => side ? Math.max(1, BORDER.indexOf(side[0])) : 0);
    const colors = edges.map(side => side ? this.color(side[1], 64) : 0);
    const border = lines[0] | lines[1] << 4 | lines[2] << 8 | lines[3] << 12 | colors[0] << 16 | colors[1] << 23
      | (s.border?.diagonal?.down ? 1 << 30 : 0) | (s.border?.diagonal?.up ? 1 << 31 : 0);
    const fill = colors[2] | colors[3] << 7 | colors[4] << 14 | lines[4] << 21 | (s.bgcolor ? 1 << 26 : 0);
    this.xfRecords.record(0xe0, w => w.word(this.font(s)).word(this.format(s.numFmt))
      .word(builtin ? 0xfff5 : protection).byte(align).byte(angle === "vertical" ? 255 : angle < 0 ? 90 - angle : angle)
      .byte(Math.min(15, s.indent ?? 0)).byte(builtin ? 0 : 0xfc)
      .dword(border).dword(fill).word(this.color(s.bgcolor, 64) | 65 << 7));
  }

  write(out: BiffWriter) {
    out.bytes(this.fontRecords.data());
    for (const id of [5, 6, 7, 8, 37, 38, 39, 40]) out.record(0x41e, w => w.word(id).string(FORMATS[id]));
    for (const [code, id] of this.formats) out.record(0x41e, w => w.word(id).string(code));
    out.bytes(this.xfRecords.data());
    out.record(0x293, w => w.word(0x8000).word(0xff00));
    if (this.colors.length) out.record(0x92, w => {
      w.word(56);
      for (let i = 0; i < 56; i++) {
        const color = this.colors[i] ?? parseInt(excelColorToCss({ indexed: i + 8 }, "#000000").slice(1), 16);
        w.byte(color >> 16).byte(color >> 8).byte(color).byte(0);
      }
    });
  }
}

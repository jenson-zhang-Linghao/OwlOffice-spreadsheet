export const BORDER_LINES = {
  thin: { label: "细实线", width: 1 },
  medium: { label: "中实线", width: 2 },
  thick: { label: "粗实线", width: 3 },
  double: { label: "双线", width: 1 },
  hair: { label: "极细线", width: 0.5 },
  dotted: { label: "点线", width: 1, dash: [1, 2] },
  dashed: { label: "虚线", width: 1, dash: [4, 3] },
  mediumDashed: { label: "中虚线", width: 2, dash: [6, 4] },
  dashDot: { label: "点划线", width: 1, dash: [5, 2, 1, 2] },
  mediumDashDot: { label: "中点划线", width: 2, dash: [6, 3, 1, 3] },
  dashDotDot: { label: "双点划线", width: 1, dash: [5, 2, 1, 2, 1, 2] },
  mediumDashDotDot: { label: "中双点划线", width: 2, dash: [6, 3, 1, 3, 1, 3] },
  slantDashDot: { label: "斜点划线", width: 2, dash: [7, 3, 1, 3] },
} satisfies Record<string, { label: string; width: number; dash?: number[] }>;

export type BorderLine = keyof typeof BORDER_LINES;
export const BORDER_LINE_NAMES = Object.keys(BORDER_LINES) as BorderLine[];

export function isBorderLine(value: string): value is BorderLine {
  return Object.hasOwn(BORDER_LINES, value);
}

export function borderLine(value: string): { label: string; width: number; dash?: number[] } {
  return BORDER_LINES[isBorderLine(value) ? value : "thin"];
}

export const BORDER_TOOLS = {
  draw: "绘制边框",
  grid: "绘制边框网格",
  erase: "擦除边框",
} as const;

export type BorderTool = keyof typeof BORDER_TOOLS;

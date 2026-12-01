import type { BorderMode } from "../../edit/FormatAction";
import { ribbonOutline } from "./RibbonIcons";

const OUTLINE = "M4 4H20V20H4Z";
const INNER = "M12 4v16M4 12h16";
const EDGES: Record<BorderMode, string> = {
  all: OUTLINE + INNER,
  outside: OUTLINE,
  inside: INNER,
  none: "",
  top: "M4 4h16",
  bottom: "M4 20h16",
  left: "M4 4v16",
  right: "M20 4v16",
};

export function borderIcon(mode: BorderMode): string {
  const guides = mode === "all" ? "" : `<path d="${OUTLINE}${INNER}" stroke-width="1.15" stroke-dasharray="0.6 2.5" opacity=".55"/>`;
  const edges = EDGES[mode] ? `<path d="${EDGES[mode]}"/>` : "";
  return ribbonOutline(guides + edges, "ho-sheet-border-icon");
}

export function borderItem(mode: BorderMode, label: string): string {
  return `<button type="button" data-border="${mode}">${borderIcon(mode)}<span>${label}</span></button>`;
}

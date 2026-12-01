import { createPageLayout, PAPERS, paperPixels, type Orientation, type PageLayout, type PaperName } from "../model/PageLayout";

export type { Orientation, PaperName };
export const PAPER_NAMES = PAPERS.map(({ id }) => id);
export const PRINT_SCALES = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2];
export const MAX_PRINT_PAGES = 200;
export const PRINT_HEADING_WIDTH = 34;
export const PRINT_HEADING_HEIGHT = 20;

export class PrintSetup {
  readonly layout: PageLayout;

  constructor(layout: PageLayout = createPageLayout()) {
    this.layout = { ...layout, margins: { ...layout.margins } };
  }

  get name(): PaperName { return this.layout.paper; }
  set name(value: PaperName) { this.layout.paper = value; }
  get orientation(): Orientation { return this.layout.orientation; }
  set orientation(value: Orientation) { this.layout.orientation = value; }

  get marginX(): number { return this.layout.margins.left; }
  set marginX(value: number) { this.layout.margins.left = this.layout.margins.right = value; }
  get marginY(): number { return this.layout.margins.top; }
  set marginY(value: number) { this.layout.margins.top = this.layout.margins.bottom = value; }
  get scale(): number { return this.layout.scale; }
  set scale(value: number) { this.layout.scale = value; }

  get cssWidth(): number { return paperPixels(this.name, this.orientation)[0]; }
  get cssHeight(): number { return paperPixels(this.name, this.orientation)[1]; }

  get contentWidth(): number {
    const { left, right } = this.layout.margins;
    return Math.max(1, this.cssWidth - left - right);
  }

  get contentHeight(): number {
    const { top, bottom } = this.layout.margins;
    return Math.max(1, this.cssHeight - top - bottom);
  }

  get headingWidth(): number { return this.layout.printHeadings ? PRINT_HEADING_WIDTH : 0; }
  get headingHeight(): number { return this.layout.printHeadings ? PRINT_HEADING_HEIGHT : 0; }
}

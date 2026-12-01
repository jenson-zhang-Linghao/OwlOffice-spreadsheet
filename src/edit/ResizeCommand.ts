import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export type DimensionAxis = "row" | "column";
export type DimensionSizes = ReadonlyMap<number, number | undefined>;

export function captureDimensionSizes(sheet: Sheet, axis: DimensionAxis, indexes: Iterable<number>): DimensionSizes {
  return new Map(Array.from(indexes, (index) => [
    index, axis === "row" ? sheet.rows.getCustomHeight(index) : sheet.cols.getCustomWidth(index),
  ]));
}

export function setDimensionSizes(sheet: Sheet, axis: DimensionAxis, sizes: DimensionSizes): void {
  for (const [index, size] of sizes) {
    if (axis === "row") sheet.rows.setHeight(index, size);
    else sheet.cols.setWidth(index, size);
  }
}

export class ResizeCommand implements EditCommand {
  private readonly sheet: Sheet;

  constructor(
    private readonly host: EditHost,
    private readonly axis: DimensionAxis,
    private readonly before: DimensionSizes,
    private readonly after: DimensionSizes,
  ) {
    this.sheet = host.sheet();
  }

  do(): void {
    this.apply(this.after);
  }

  undo(): void {
    this.apply(this.before);
  }

  private apply(sizes: DimensionSizes): void {
    setDimensionSizes(this.sheet, this.axis, sizes);
    this.host.afterChange();
  }
}

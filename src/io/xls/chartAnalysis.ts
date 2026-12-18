import { isPolynomialOrder, trendOrder, type ChartSeriesFormat } from "../../model/SheetChart";
import type { BiffRecord } from "./biff";
import type { BiffWriter } from "./BiffWriter";

// Unsupported models stay in the original BIFF stream. A one-sided or
// asymmetric error must never be shown as a symmetric one.
export class BiffChartAnalysis {
  private directions = new Map<ChartSeriesFormat, number>();

  read(parent: ChartSeriesFormat, { id, view }: BiffRecord): boolean {
    if (id === 0x104b) {
      const order = view.getUint8(1);
      if (trendOrder(parent) || view.getUint8(0) !== 0 || (order !== 1 && !isPolynomialOrder(order)) ||
        !Number.isNaN(view.getFloat64(2, true)) || view.getFloat64(12, true) !== 0 || view.getFloat64(20, true) !== 0) return false;
      if (order === 1) parent.linearTrend = true;
      else parent.polynomialOrder = order;
      parent.showEquation = !!view.getUint8(10);
      parent.showRSquared = !!view.getUint8(11);
      return true;
    }
    if (id !== 0x105b || view.getUint8(1) !== 1) return false;
    const direction = view.getUint8(0);
    const value = view.getFloat64(4, true);
    if ((direction !== 3 && direction !== 4) || !Number.isFinite(value) || value <= 0) return false;
    const mask = direction === 3 ? 1 : 2;
    const previous = this.directions.get(parent) ?? 0;
    if ((previous & mask) || (previous && parent.errorPercent !== value)) return false;
    this.directions.set(parent, previous | mask);
    parent.errorPercent = value;
    return true;
  }

  complete() {
    return [...this.directions.values()].every(mask => mask === 3);
  }
}

// Emit auxiliary series after all data series. Their SerParent links use
// one-based positions in the full series list, unlike zero-based DataFormat.
export function writeChartAnalysis(out: BiffWriter, counts: number[], styles: ChartSeriesFormat[]) {
  let slot = counts.length;
  const equations: Array<{ slot: number; flags: number }> = [];
  counts.forEach((count, index) => {
    const style = styles[index];
    if (!style) return;
    const order = trendOrder(style);
    const auxiliary = (direction: number) => {
      out.record(0x1003, w => w.word(1).word(1).word(count).word(count).word(1).word(0));
      out.record(0x1033);
      for (let role = 0; role < 4; role++) out.record(0x1051, w => w.byte(role).byte(1).dword(0).word(0));
      out.record(0x1006, w => w.word(0xffff).word(slot).dword(0));
      out.record(0x1033);
      out.record(0x1007, w => w.dword(0).word(direction ? 0 : 1).word(0).word(1).word(0x4d));
      out.record(0x1034);
      out.record(0x104a, w => w.word(index + 1));
      if (direction) {
        out.record(0x105b, w => w.byte(direction).byte(1).byte(1).byte(1).double(style.errorPercent!).word(0));
      } else {
        // BIFF encodes a linear trend as a first-degree polynomial. Use an automatic intercept (NilChartNum), no forecast.
        out.record(0x104b, w => w.byte(0).byte(order).dword(0).word(0x100).word(0xffff)
          .byte(Number(!!style.showEquation)).byte(Number(!!style.showRSquared)).double(0).double(0));
        if (style.showEquation || style.showRSquared) {
          equations.push({ slot, flags: 0x90 | (style.showEquation ? 0x4000 : 0) | (style.showRSquared ? 4 : 0) });
        }
      }
      out.record(0x1034);
      slot++;
    };
    if (order) auxiliary(0);
    if (style.errorPercent) {
      auxiliary(3);
      auxiliary(4);
    }
  });
  return (font: number) => {
    for (const equation of equations) {
      out.record(0x1025, w => w.word(0x101).word(1).bytes(new Uint8Array(20))
        .word(equation.flags).word(8).dword(0));
      out.record(0x1033);
      out.record(0x1026, w => w.word(font));
      out.record(0x1051, w => w.byte(0).byte(1).dword(0).word(0));
      out.record(0x1027, w => w.word(4).word(equation.slot).word(0xffff));
      out.record(0x1034);
    }
  };
}

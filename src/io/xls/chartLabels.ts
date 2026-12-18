import { chartLabels, type ChartKind, type ChartLabels } from "../../model/SheetChart";
import type { BiffRecord } from "./biff";
import type { BiffWriter } from "./BiffWriter";

// BIFF has three encodings. An extended label can combine flags that are
// mutually exclusive in older Text and AttachedLabel records.
export class BiffChartLabels {
  private readonly attached = new Map<number, ChartLabels>();
  private readonly linked = new Map<number, ChartLabels>();
  private series?: number;
  private target?: number;
  private textFlags = 0;

  read({ id, view }: BiffRecord) {
    const word = (at: number) => view.getUint16(at, true);
    if (id === 0x1006) { // DataFormat: 0xffff targets a whole series.
      this.series = word(0) === 0xffff ? word(2) : undefined;
    } else if (id === 0x100c && this.series !== undefined) {
      const flags = word(0);
      this.attached.set(this.series, {
        showValues: !!(flags & 1), showPercent: !!(flags & 6), showCategory: !!(flags & 0x14),
        showBubbleSize: !!(flags & 0x20), showSeriesName: !!(flags & 0x40),
      });
    } else if (id === 0x1025) {
      this.textFlags = word(24);
      this.target = undefined;
    } else if (id === 0x1027) {
      this.target = word(0) === 4 && word(4) === 0xffff ? word(2) : undefined;
      if (this.target === undefined) return;
      const flags = this.textFlags;
      if (flags & 0x40) this.linked.set(this.target, {});
      else if (flags & 0x10) this.linked.set(this.target, {
        showValues: !!(flags & 4), showPercent: !!(flags & 0x1800),
        showCategory: !!(flags & 0x4800), showBubbleSize: !!(flags & 0x2000),
      });
    } else if (id === 0x086b && this.target !== undefined && !(this.textFlags & 0x40)) {
      const flags = word(12);
      this.linked.set(this.target, {
        showSeriesName: !!(flags & 1), showCategory: !!(flags & 2), showValues: !!(flags & 4),
        showPercent: !!(flags & 8), showBubbleSize: !!(flags & 16),
      });
    } else if (id === 0x1034) {
      this.target = undefined;
      this.series = undefined;
    }
  }

  get(index: number, kind: ChartKind) {
    return chartLabels(this.linked.get(index) ?? this.attached.get(index), kind);
  }
}

export function attachedFlags(labels: ChartLabels) {
  const { showValues, showCategory, showPercent, showBubbleSize, showSeriesName } = labels;
  return (showValues && !showPercent ? 1 : 0) | (showPercent ? 2 : 0) |
    (showCategory && showPercent ? 4 : 0) | (showCategory ? 16 : 0) |
    (showBubbleSize ? 32 : 0) | (showSeriesName ? 64 : 0);
}

export function writeChartLabels(out: BiffWriter, labels: ChartLabels[], font: number) {
  let started = false;
  labels.forEach((item, index) => {
    const { showSeriesName, showCategory, showValues, showPercent, showBubbleSize } = item;
    const flags = (showSeriesName ? 1 : 0) | (showCategory ? 2 : 0) | (showValues ? 4 : 0) |
      (showPercent ? 8 : 0) | (showBubbleSize ? 16 : 0);
    if (!flags) return;
    const legacy = (showPercent ? 0x1000 : showValues ? 4 : 0) |
      (showCategory && showPercent ? 0x800 : 0) | (showCategory && !showValues ? 0x4000 : 0) |
      (showBubbleSize && !showValues && !showCategory ? 0x2000 : 0);
    out.record(0x1025, w => w.word(0x202).word(1).bytes(new Uint8Array(20)).word(0x90 | legacy).word(8).dword(0));
    out.record(0x1033);
    out.record(0x1026, w => w.word(font));
    out.record(0x1051, w => w.byte(0).byte(1).dword(0).word(0));
    out.record(0x1027, w => w.word(4).word(index).word(0xffff));
    // Future record blocks identify the owning chart and series for DataLabExtContents.
    if (!started) {
      out.record(0x850, w => w.word(0x850).word(0).word(0x0a0a).word(3)
        .word(0x850).word(0x85a).word(0x861).word(0x861).word(0x86a).word(0x86b));
      out.record(0x852, w => w.word(0x852).word(0).word(13).word(0).dword(0));
      started = true;
    }
    out.record(0x852, w => w.word(0x852).word(0).word(2).word(5).word(0xffff).word(index));
    out.record(0x86b, w => w.word(0x86b).word(0).dword(0).dword(0).word(flags).string(", "));
    out.record(0x853, w => w.word(0x853).word(0).word(2).word(5).word(0xffff).word(index));
    out.record(0x1034);
  });
  if (started) out.record(0x853, w => w.word(0x853).word(0).word(13).word(0).dword(0));
}

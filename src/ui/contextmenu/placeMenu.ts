const GAP = 4;

/** Place a fixed menu at the cursor, flipping up/left when it would overflow. */
export function placeContextMenu(el: HTMLElement, x: number, y: number, overlayHost = document.body): void {
  el.hidden = false;
  el.style.left = "0px";
  el.style.top = "0px";
  overlayHost.append(el);

  const { width, height } = el.getBoundingClientRect();
  const vw = window.innerWidth;
  const vh = window.innerHeight;

  let left = x;
  if (x + width + GAP > vw) {
    left = x - width;
  }
  left = clamp(left, GAP, vw - width - GAP);

  let top = y;
  if (y + height + GAP > vh) {
    top = y - height;
  }
  top = clamp(top, GAP, vh - height - GAP);

  el.style.left = `${Math.round(left)}px`;
  el.style.top = `${Math.round(top)}px`;
}

export function placeSubmenu(panel: HTMLElement, menu: HTMLElement, anchor = panel.previousElementSibling!): void {
  const trigger = anchor.getBoundingClientRect();
  const root = menu.getBoundingClientRect();
  const { width, height } = panel.getBoundingClientRect();
  const right = root.right - 1;
  const left = right + width + GAP <= window.innerWidth ? right : root.left - width + 1;
  panel.style.left = `${Math.round(clamp(left, GAP, window.innerWidth - width - GAP))}px`;
  panel.style.top = `${Math.round(clamp(trigger.top - GAP, GAP, window.innerHeight - height - GAP))}px`;
}

function clamp(value: number, min: number, max: number): number {
  if (max < min) {
    return min;
  }
  return Math.min(Math.max(value, min), max);
}

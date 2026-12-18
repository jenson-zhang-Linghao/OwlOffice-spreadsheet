import { t } from "../../i18n/locale";
import { RibbonIcons } from "./RibbonIcons";

export function overflowRibbonMarkup(tab: "home" | "insert" | "layout" | "view" | "formula" | "data" | "review", content: string): string {
  return `<div class="ho-sheet-ribbon-${tab}${tab === "home" ? " is-on" : ""}" data-ribbon-overflow>
    <div class="ho-sheet-home-scroll">${content}</div>
    <button type="button" class="ho-sheet-home-overflow" aria-label="${t("查看更多命令")}" title="${t("查看更多命令")}" hidden>
      ${RibbonIcons.chevron}
    </button>
  </div>`;
}

export class RibbonOverflow {
  private readonly scroll: HTMLElement;
  private readonly button: HTMLButtonElement;
  private readonly observer: ResizeObserver;

  constructor(private readonly panel: HTMLElement, private readonly onScroll: () => void) {
    this.scroll = panel.querySelector(".ho-sheet-home-scroll")!;
    this.button = panel.querySelector(".ho-sheet-home-overflow")!;
    this.observer = new ResizeObserver(this.refresh);
    this.observer.observe(panel);
    for (const group of this.scroll.children) this.observer.observe(group);
    this.scroll.addEventListener("scroll", this.handleScroll, { passive: true });
    this.button.addEventListener("click", this.handleClick);
    this.refresh();
  }

  destroy(): void {
    this.observer.disconnect();
    this.scroll.removeEventListener("scroll", this.handleScroll);
    this.button.removeEventListener("click", this.handleClick);
  }

  refresh = (): void => {
    const { panel, scroll, button } = this;
    const overflow = panel.clientWidth > 0 && scroll.scrollWidth > panel.clientWidth;
    button.hidden = !overflow;
    const atEnd = overflow && scroll.scrollWidth - scroll.clientWidth - scroll.scrollLeft <= 1;
    button.classList.toggle("is-back", atEnd);
    const label = atEnd ? t("返回菜单开头") : t("查看更多命令");
    button.title = label;
    button.setAttribute("aria-label", label);
  };

  private handleScroll = (): void => {
    this.onScroll();
    this.refresh();
  };

  private handleClick = (): void => {
    const atEnd = this.button.classList.contains("is-back");
    const step = Math.max(32, this.scroll.clientWidth - 32);
    this.scroll.scrollLeft = atEnd ? 0 : this.scroll.scrollLeft + step;
    this.refresh();
  };
}

import { createSpreadsheet } from "./library";
import type { SpreadsheetLocale } from "./spreadsheet";
import { t } from "./i18n/locale";
import "./styles/application.css";

const initialLocale: SpreadsheetLocale = document.documentElement.lang === "en" ? "en" : "zh-CN";
const siteRoot = new URL(initialLocale === "en" ? "../" : "./", location.href);

const app = document.getElementById("app");
if (!app) {
  throw new Error("missing #app");
}

app.replaceChildren();
const editor = createSpreadsheet(app, {
  locale: initialLocale,
  showBrowseMode: true,
  protectUnsavedChanges: true,
  onLocaleChange(next) {
    const target = new URL(next === "en" ? "en/" : "./", siteRoot);
    target.search = location.search;
    target.hash = location.hash;
    window.history.replaceState(window.history.state, "", target);
    document.documentElement.lang = next;
    document.title = next === "en" ? "Spreadsheet Editor | OwlOffice Spreadsheet" : "在线表格工作区 | OwlOffice Spreadsheet";
  },
});

if (new URLSearchParams(location.search).get("demo") === "sales") {
  const demoFile = initialLocale === "en" ? "sales-overview-en.xlsx" : "sales-overview.xlsx";
  const demoName = t("年度销售示例.xlsx");
  const file = fetch(new URL("demo/" + demoFile, siteRoot)).then(async (response) => {
    if (!response.ok) throw new Error(t("示例工作簿加载失败，请刷新页面重试。"));
    return new File([await response.blob()], demoName);
  });
  void editor.open(file).catch((error: unknown) => {
    if (error instanceof DOMException && error.name === "AbortError") return;
    window.alert(error instanceof Error ? error.message : t("打开工作簿失败。"));
  });
}

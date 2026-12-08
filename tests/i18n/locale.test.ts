import { afterEach, expect, it } from "vitest";
import { mountLocalized, refreshLocalizedUI, setLocale, t } from "../../src/i18n/locale";

afterEach(() => setLocale("zh-CN"));

it("updates the mounted labels without replacing form controls or translating workbook values", () => {
  const host = document.createElement("div");
  mountLocalized(host, () => {
    const label = t("网格线");
    host.innerHTML = '<button title="' + t("查看{0}", label) + '">' + label + '</button><input>';
  });
  const button = host.querySelector("button")!;
  const editor = host.querySelector("input")!;
  editor.value = "网格线";
  expect(button.title).toBe("查看网格线");

  setLocale("en");
  refreshLocalizedUI();

  expect(button.textContent).toBe("Gridlines");
  expect(button.title).toBe("View Gridlines");
  expect(host.querySelector("input")).toBe(editor);
  expect(editor.value).toBe("网格线");

  setLocale("zh-CN");
  refreshLocalizedUI();
  expect(button.textContent).toBe("网格线");
});

# OwlOffice Spreadsheet 在线 Web 版开发计划

[English summary](#release-plan) · [项目说明](../README.md) · [在线 Demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/?demo=sales)

**下一步是让公网用户能打开、编辑并按原格式下载工作簿。** 本计划覆盖 GitHub Pages 在线编辑器以及复用同一套 Web 代码的 npm 组件。原生客户端独立维护。本轮不改原生客户端，也不引入账号、云盘或协作服务。

## 版本与实际可用范围

截至 2026-12-17，使用 Chrome 打开同一个两行模拟工作簿，将 A1 从 `WebTest` 改为 `Edited`，按 Enter 后点击保存。两份下载文件重新打开均能读到新值。

| 渠道 | 已验证情况 | 下一次完成标志 |
| --- | --- | --- |
| 公开 Web 站点 | 这次下载的是 `WebTest.xlsx`，实际为 Excel 2007+ 格式。公网尚未验证到 XLS 原格式保存 | 部署后从中英文公开页面下载、检查文件内容并重开，记录部署提交和日期 |
| 本地 Web 源码 | 项目版本 `0.2.1`。下载的是 `WebTest.xls`，实际为 OLE/BIFF8。最新筛选改动后 48 个测试文件、279 项测试通过，中英文 Chrome 流程通过 | 将最新筛选代码与保存功能纳入同一份可复现的发布提交 |
| npm 组件 | 已验证本地安装包。此后 Web 筛选功能又有更新，未核对公共仓库默认版本 | 从发布提交重新打包，在独立应用中安装复测。另行发布后记录实际安装版本 |

网页版默认将文件下载到浏览器。嵌入应用可通过 `onSave` 交给宿主存储。网页上线、npm 发布、宿主成功写入文件分别验收。

## 开发顺序

以下为建议版本，按验收结果推进。每次都优先修复文件损坏、静默丢失编辑、公式算错或只读失效。新的菜单命令要能完成真实操作，中英文同步提供。未实现的命令暂不展示。

| 优先级与版本 | 用户能完成的操作 | 关键验收场景 |
| --- | --- | --- |
| P0 · 0.2.1 公网上线 | 在公开网页按原格式下载 XLS、XLSX、CSV，使用已完成的数据菜单、表头搜索和图表编辑 | 按下方清单在公网复测。网页提供版本号与构建标识，问题能定位到部署提交 |
| P0 · 0.2.2 防止丢失编辑 | 持续显示未保存状态，切换文件、新建或离开前提醒，保存失败后可重试 | 取消换文件后当前编辑仍在。保存期间继续编辑，旧请求完成不能清除新修改。只读浏览不误报。浏览器下载与宿主写入成功分别提示 |
| P1 · 0.2.3 高频编辑 | 从顶部或左侧单元格向下、向右填充，批量输入，筛选后只复制可见单元格 | 验证 Ctrl+D、Ctrl+R、Ctrl+Enter 和菜单入口，测试浏览器快捷键冲突及输入法。混合引用正确平移，隐藏行不进入可见区域副本，整次操作可一次撤销。选区包含锁定单元格时取消整次写入 |
| P1 · 0.2.4 大表体验 | 看到打开进度，能取消耗时任务，切换文件时保留最后一次选择 | 在现有 Worker 读取和中止机制上增加界面反馈。记录首次可编辑时间、滚动卡顿、筛选时间和内存。取消 A 再打开 B，A 的结果不能覆盖 B |
| P1 · 0.3 数据与格式 | 先做条件格式规则管理，再完善按数值、日期筛选和验证提示。优先保留常用筛选、条件格式的保存结果 | 调整规则范围和顺序，插删行列、撤销、保存重开后核对效果。分别验证 XLSX 和需要重建的 XLS，无法保留时提前提示。CSV 明示只保存当前表的值 |
| P1 · 0.4 公式与名称 | 创建、编辑和删除工作簿级及工作表级名称，追踪引用和从属单元格，定位公式错误 | 同名作用域、跨表改名、循环引用、插删行列、撤销和重开均有样例。区分已重算与缓存值。按真实问题补常用函数 |
| P2 · 0.5 图表与打印 | 修改系列、坐标轴和标签，核对打印区域、重复标题和分页效果 | 用包含组合图、次坐标轴和图片的样例验证改数据、保存、重开、打印预览。逐项记录丢失或变形的对象 |
| P2 · 0.6 恢复与嵌入 | 可选的浏览器本地草稿恢复，宿主可控制草稿策略、保存状态和错误提示 | 经启用后刷新可恢复或丢弃，原文件不被覆盖。同名文件隔离，存储不足有提示，只读及浏览模式不写草稿。验证多实例和销毁后的回调 |
| 1.0 稳定版 | 公开可持续升级的 Web 编辑器和嵌入接口 | 发布浏览器与格式兼容矩阵、已知限制、性能基线、API 迁移说明和可运行嵌入示例。公开站点及独立宿主从同一提交验收 |

## 0.2.1 上线清单

1. **整理发布内容。** 核对尚未跟踪的源码、测试、样例、截图和文档，排除临时文件。为网页加上可查看的版本号和短提交号。用全新目录检出候选提交，按[复测方法](#复测方法)构建，重新生成本地包。
2. **补齐浏览器回归。** 把本次验证的三种格式下载和重开、筛选搜索与追加、撤销重做加入自动化测试。补测编辑栏未按 Enter 直接保存、Ctrl/Cmd+S、中文输入法确认、只读和隐藏工具栏。分别用按钮、快捷键和嵌入接口保存，检查实际内容。
3. **发布页面。** 发布时推送已验证的提交到 `main`，检查 [Pages 工作流](../.github/workflows/pages.yml) 的测试、构建和部署结果。记录站点版本和上一可用提交，分别打开[中文](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/)与[英文](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/)页面核对。
4. **验收线上文件。** 仅使用模拟数据。对照下表检查下载文件、重新打开和第二次保存，回填上方渠道记录。若出现文件损坏或静默丢失，暂停推广并重新部署上一可用提交，说明该版本的保存限制。
5. **单独核验组件。** 对照发布提交、Git 标签、npm 版本和实际安装结果。若目标版本已被占用，先选择新的补丁版本并同步更新记录。Pages 成功后即可报告网页上线，组件以独立安装验证结果为准。

| 用例 | 验收标准 |
| --- | --- |
| XLS | 未修改时原样下载。编辑数值、切换页签、替换不同长度文本后仍为 `.xls`，检查 OLE 内的 BIFF8 工作簿和公式结果。测试有损提示及取消保存 |
| XLSX | 用销售示例修改 B9，核对合计、图表和跨表计算，下载后重开。另用筛选样例检查筛选值和数据验证 |
| CSV | 保留中文、引号、换行和文本编号前导零。下载后重开仍为 CSV，不要求保留样式和图表 |
| 界面与嵌入 | 中文和英文都能完成上述流程。只读时工具栏、快捷键和直接调用均不能写入。浏览退出后恢复原权限，宿主上传失败可重试 |

## 后续版本的验证方式

- **操作一致性**　以相同样例在 Excel 与网页上复现，记录选区、命令、结果和撤销步骤。先查现有实现，已有功能以修复差异为主。覆盖鼠标、键盘和触控板操作，窄窗口按现有菜单箭头收纳。
- **性能**　保留 0.2.1 构建，在同一设备和浏览器上测量基线并与后续版本比较。各取 1 万、5 万、10 万行的 CSV 和 XLSX，另测带公式、样式和图表的工作簿。XLS 样例遵守 65,536 行上限。每组至少运行三次取中位数，区分解析、首次绘制和可编辑时间。0.2.4 优先优化测得最慢的阶段。
- **浏览器**　先在 Chrome 完成中英文全流程，再核对 Edge、Safari、Firefox 的文件下载、系统剪贴板、输入法和打印。未验证的组合单独标记，不据此宣称完全兼容。
- **另行评估**　数据透视表、实时协作和云端历史版本需要单独确定数据模型或服务端方案。现有线程批注不代表已具备多人实时同步能力。宏执行不在本计划内。

## 0.2.0 升级说明

打开未加密的 Excel 97–2003 工作簿后，工具栏保存和 `exportFile()` 都将生成Excel 97–2003 BIFF8 文件。嵌入方升级前应检查上传接口、扩展名白名单、文件预览和存储逻辑。

| 输入 | 0.1.3 保存结果 | 0.2.0 保存结果 |
| --- | --- | --- |
| `.xls` | `.xlsx` | `.xls`，MIME 为 `application/vnd.ms-excel` |
| `.xlsx` | `.xlsx` | `.xlsx` |
| `.csv` | `.csv` | `.csv`，仅当前表的值 |

默认情况下，工具栏在检测到 XLS 兼容性风险时请求确认。设置 `onExportWarnings(items)` 后，宿主接管提示，回调返回值不会取消保存。直接调用 `exportFile()` 不弹确认框。需要阻止覆盖时，宿主应在上传前检查本次警告，并保留原件。

## 0.2.1 本地修复记录

- 表头筛选支持搜索、追加、清除单列和多列联动。长列表分批显示，每批 100 项，搜索覆盖整列可选值。中英文 Chrome 验证通过，最新改动尚待打包发布。
- 修复切换工作表后保存会重建整个 XLS 的问题。单窗口、未组合的工作表会同步保存活动页签和选中标记。仅切换页签时不触发公式重算。
- 支持将独占、等长、原编码可容纳的普通文本与数值一起写回原文件副本。共享文本、重复目标、跨记录文本和富文本等情况仍走重建流程，避免误改其他单元格。
- 用项目样例和 Excel 另存的副本分别验证仅切换页签、切换并修改内容。Mac 版 Excel 16.115.2 正确打开 4 份文件。两份混合编辑样例的跨表结果均为 514.25，在 Excel 中把引用值从 34 改成 44 并保存后，项目重读结果均为 524.25。尚未验证 Windows 版 Excel。

## 0.2.0 本地变更记录

- 打开 XLS 后按原格式保存，未修改的文件保留原始字节。新增数据菜单，增强图表、批注和打印设置的读写。原格式支持范围见[兼容性说明](../README.md#格式兼容性)。
- 修复宿主只读模式被解除、桌面 Excel 保存后图表未显示、图表富文本字体编号失效，以及严格 TypeScript 模式无法解析样式导入的问题。
- 同一编辑器内，工具栏和快捷键保存会等待同名文件的上一次上传。连续点击只保留最新待处理请求。上传期间有新编辑时，状态栏会显示未保存的更改。上传失败后可重试。
- 文件打开期间阻止保存上一份工作簿。生成期间数据发生变化或当前编辑未通过验证时停止写入。切换文件、锁定或销毁编辑器时，取消尚未交付的文件和提示。

### 宿主接入示例

```ts
const editor = createSpreadsheet(container, {
  async onSave(file) {
    const response = await fetch("/api/workbooks/" + encodeURIComponent(file.name), {
      method: "PUT",
      headers: { "Content-Type": file.type },
      body: file,
    });
    if (!response.ok) throw new Error("保存失败");
  },
  onError: error => console.error(error),
});
await editor.open(file);
```

将示例路径替换为宿主自己的保存接口。请等待服务器确认写入后再让 `onSave` 完成。多个编辑器实例之间，以及直接调用 `exportFile()` 后的上传，仍需宿主协调并发写入。

## 0.2.0 本地实测记录

| 项目 | 结果 |
| --- | --- |
| 构建 | 在仅包含项目文件的独立目录安装锁定依赖。47 个测试文件、267 个测试通过，网页和组件均可构建 |
| 嵌入应用 | 本地 npm 包离线安装，TypeScript 严格检查、Vite 构建和 Chrome 实测通过。覆盖样式、按钮、浏览、只读、保存回调及 XLS 兼容性提示 |
| 桌面 Excel | macOS 版 16.115.2 打开并保存已修改的测试副本。浏览器用实际组件重开 6 份工作簿，编辑、保存后再次打开，4 份图表样例共保留 25 张图表 |
| 公式及打印 | 跨表公式结果为 500.25，名称公式 `=Revenue+1` 结果为 102。两个打印区域、重复标题行列、水平和垂直分页符均读回 |
| 格式检查 | CSV 中文排序、去重、撤销和分列通过，XLSX 列表验证保存后可重开。Vite 提示部分构建文件超过 500 kB |

本轮修复了宿主只读被「审阅」解除、切换文件后只读失效、保存中切到只读仍交付文件、严格类型检查找不到样式声明等问题。对于桌面 Excel 写入的图表，读取时识别图表内部绘图记录，保留系列标题的单元格引用，重建时重新映射富文本字体编号。修复后逐份用 Excel 打开 4 份重建图表样例，均未再出现文件错误提示。

验证覆盖仓库样例。图表内额外文本框等绘图对象在重建时仍可能丢失，检测到时提示。未验证 Windows 版 Excel，也未逐像素比较所有图表样式。

### 复测方法

在源码目录依次运行 `npm ci`、`npm test`、`npm run build -- --base=./` 和 `npm run test:package`。最后一项会触发组件构建、打包、离线安装和独立应用构建。设置 `CHROME_BIN` 为本机 Chrome 可执行文件的绝对路径，还会运行浏览器测试。桌面 Excel 互操作需另行检查。

## 0.2.0 本地验证清单

以下记录仅适用于当时的构建。新提交需重新验证，公开发布进度见文首。

- [x] 更新 `package.json` 和 `package-lock.json` 中的项目版本，并在独立源码目录中运行 `npm ci`、`npm test`、`npm run build -- --base=./` 和 `npm run build:lib`。
- [x] 运行 `npm pack`，在独立 TypeScript 应用中安装本地包，检查样式、类型、按钮配置、只读和浏览模式。分别验证工具栏、`onSave`、`exportFile()`、警告回调与取消后重试。
- [x] 用 [基础工作簿](../tests/fixtures/legacy-workbook.xls) 分别验证未编辑保存、仅修改可精确写回的数值、修改文本触发重建。检查原件未变、公式和批注仍可读、超限保存被阻止。
- [x] 用 [图表](../tests/fixtures/legacy-extended-charts.xls)、[趋势线](../tests/fixtures/legacy-analysis.xls)、[数据标签](../tests/fixtures/legacy-labels.xls) 和 [打印样例](../tests/fixtures/legacy-print.xls) 验证编辑后保存。在桌面 Excel 中打开并再次保存，再由浏览器重开。记录 Excel 版本、修复提示、公式结果、系列引用、打印区域、重复标题和分页符。
- [x] 用 XLSX 和 CSV 回归排序、筛选、分列、删除重复项、数据验证、撤销及中文内容。按各格式能力核对保存结果。
- [x] 核对中英文说明、变更清单和升级示例。
## Release plan

**The first milestone is a verified public Web release.** This roadmap covers the GitHub Pages editor and the embeddable Web component. The native desktop client is outside this plan.

On 2026-12-17, Chrome reopened both downloads with the edited value intact. The public demo produced an XLSX file for an XLS input. The local 0.2.1 Web build produced a BIFF8 XLS file. The latest filter changes passed 279 tests and browser checks in both languages. Rebuild the package from the release commit before testing it in a separate host. Track the public demo and the npm release independently.

| Target | Deliverable |
| --- | --- |
| 0.2.1 | Show the deployed version and commit. Verify public downloads and reopening for XLS, XLSX and CSV in both languages. Check read-only and browse mode. |
| 0.2.2–0.2.4 | Protect unsaved work, improve keyboard fill and visible-cell copying, then expose progress and cancellation for large files. Measure performance on fixed datasets. |
| 0.3–0.4 | Manage conditional formatting, improve filter and validation behavior, preserve rules across saves, then add scoped name management and formula auditing. |
| 0.5–0.6 | Improve charts and printing, then add optional local draft recovery and embedding controls. |
| 1.0 | Document the stable API, upgrade path, browser and file compatibility, and performance baseline. Verify the public site and an independent host against the same release commit. |

**Upgrade impact.** After opening an XLS file, `onSave` and `exportFile()` will return an XLS file with MIME type `application/vnd.ms-excel`. Version `0.1.3` returned XLSX for the same input. Check upload filters and storage before upgrading. Providing `onExportWarnings` replaces the toolbar confirmation. Direct calls to `exportFile()` do not prompt. Review warnings before overwriting the original.

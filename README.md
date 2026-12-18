# OwlOffice Spreadsheet

简体中文 · [English](README.en.md) · [Web 版开发计划](docs/ROADMAP.md)

OwlOffice Spreadsheet 是一款开源的在线 Excel 表格编辑器，支持中文和英文界面。可以在浏览器打开 XLSX、未加密的旧版 XLS 和 CSV 文件，编辑 Excel 公式、图表和单元格样式，预览打印效果，并按文件类型保存为 XLSX、XLS 或 CSV。

## 在线 Demo

下文的功能说明以本仓库源码为准。公开站点与 npm 可能使用不同版本，尤其是 XLS 保存格式。请查看 [Web 版发布与实测记录](docs/ROADMAP.md#版本与实际可用范围)。

[打开销售工作簿 Demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/?demo=sales) · [打开空白工作簿](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/) · [产品介绍](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/about/) · [Web Excel Editor](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/about/) · [English Demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/?demo=sales)

在「销售总览」修改 `B9` 的线上收入，观察总收入、达成率和堆积柱形图随之更新。切换到「年度目标」可修改各月目标并查看跨表公式的计算结果，「渠道说明」列出了示例数据的统计口径。点击右上角的保存图标可下载编辑后的 `.xlsx` 文件。

编辑器右上角的 **EN / 中文** 按钮用于切换界面语言。当前工作簿和已做的编辑会保留。

## 产品截图

### 工作簿编辑

![工作簿编辑界面展示公式栏、带色阶的销售数据、多张工作表和堆积柱形图](docs/screenshots/workbook.png)

### 图表编辑

![图表编辑窗口左侧显示数据范围、系列排列和标题设置，右侧显示堆积柱形图预览](docs/screenshots/chart-editor.png)

以上两张截图来自同一份示例工作簿。

<details>
<summary>查看 XLS 饼图的数据标签设置</summary>

![在图表编辑器中为各季度销售额同时显示分类名称、数值和百分比](docs/screenshots/chart-labels.png)

</details>

## npm 接入

**升级到 0.2.1**

从 0.1.3 升级时，请确认上传端接受 `.xls` 和 `application/vnd.ms-excel`。打开 XLS 后，工具栏保存和 `exportFile()` 都会返回 XLS。参见[升级说明与实测记录](docs/ROADMAP.md)。

要验证当前源码，在源码目录运行 `npm ci` 和 `npm pack`，再从宿主项目安装本地文件。

```bash
npm install /path/to/owloffice-spreadsheet-0.2.1.tgz
```

以下命令安装 npm 上的默认发布版，请核对安装的版本号。

```bash
npm install @owloffice/spreadsheet
```

```html
<div id="spreadsheet" style="height: 680px"></div>
```

```ts
import { createSpreadsheet } from "@owloffice/spreadsheet";
import "@owloffice/spreadsheet/style.css";

const editor = createSpreadsheet(document.querySelector<HTMLElement>("#spreadsheet")!, {
  locale: "zh-CN",
  toolbarButtons: { new: false, open: false, print: false },
  onChange: () => console.log("工作簿已更改"),
});

// file 是由文件选择器获得的 File。
await editor.open(file);
const savedFile = await editor.exportFile();
```

在浏览器中挂载到有高度的容器。React 或 Vue 应在容器挂载后创建编辑器，并在组件卸载时调用 `editor.destroy()`。每个页面同时挂载一个编辑器实例。

- `open(file)` 支持 XLSX、未加密的 Excel 97–2003 XLS 和 CSV。导入错误通过 Promise 拒绝返回，XLS 和 XLSX 兼容性提示可由 `onImportWarnings` 接收。
- `exportFile()` 返回浏览器 `File`。CSV 保留原文件名并保存当前工作表的值。打开的 XLS 保留原文件名，以 Excel 97–2003 二进制格式保存。新建工作簿和 XLSX 文件保存为 XLSX。
- `setReadOnly(true)` 和 `setLocale("en")` 可更新编辑器的只读状态和语言。宿主设置的只读状态跨文件生效，用户无法从「审阅」解除。宿主可提供 `onSave(file)` 接管工具栏的保存操作。
- `onSave(file)` 应返回实际写入或上传的 Promise。同名文件会等待上次写入结束，等待期间多次保存只保留最新请求。新建、切换文件、进入只读或销毁组件会取消尚未交给宿主的保存。已经交给宿主的上传仍由宿主负责。
- 请等待 `open(file)` 完成后再调用 `exportFile()`。输入未通过验证或生成期间工作簿发生更改时，本次生成会失败。修正后重新保存即可。宿主自行调用 `exportFile()` 并上传时，需要自行管理上传顺序。
- 嵌入时可设置 `showBrowseMode: true`，在顶部显示「浏览」按钮。
- 网页默认启用未保存提醒。嵌入时可设置 `protectUnsavedChanges: true`，在新建、替换工作簿和离开页面时提醒。取消打开会使 `open()` 返回的 Promise 以 `AbortError` 拒绝。单独调用 `exportFile()` 不会解除提醒。浏览器下载开始或宿主 `onSave` 成功后解除提醒，多工作表 CSV 仅保存当前表，提醒会保留。
- `toolbarButtons` 支持 `new`、`open`、`save`、`print`、`undo`、`redo` 和 `language`。默认显示全部按钮，设为 `false` 可逐个隐藏。挂载后用 `editor.setToolbarButtons({ open: true })` 单独恢复「打开」。这个配置仅控制顶部按钮的显示。

## 产品功能

打开文件超过 150 毫秒时，工作区会显示当前阶段。分批解析 CSV 或载入工作表数据时显示该阶段的进度。点击「取消打开」或在编辑器中按 Esc 可保留原工作簿。嵌入应用的 `open()` 会以 `AbortError` 拒绝，宿主自行发起的网络请求由宿主取消。

| 功能 | 支持内容 |
| --- | --- |
| 文件与工作表 | 新建工作簿，打开 `.xlsx`、未加密的 Excel 97–2003（BIFF8）`.xls` 和 `.csv`。打开的文件按原格式保存，新建工作簿保存为 `.xlsx`。支持新增、搜索、重命名、隐藏、删除和拖拽重排工作表。 |
| 编辑与整理 | 支持中文输入法、撤销与重做、选择性粘贴、格式刷、拖拽填充、合并与拆分单元格。可插删或隐藏行列，批量调整行高列宽，跨表查找和替换，按值筛选与排序。右键菜单按单元格、行或列显示对应命令。 |
| 数据 | 按多个关键字排序，可从表头组合两个条件，按包含、开头、结尾、空白或含上下限的数值、日期和百分比区间筛选。按 `Ctrl+Shift+L` 开关筛选，在表头按 `Alt+↓` 搜索当前列。可将搜索结果追加到已勾选的值，或单独清除该列筛选。可按指定列删除重复项，先预览删除数量。分列支持自定义分隔符，写入文本以保留前导零，覆盖已有数据前会提示。 |
| 数据验证 | 支持序列、整数、小数、日期、文本长度和自定义公式。可以设置选中单元格时的输入提示、序列下拉箭头和自定义错误消息。输入和粘贴时，停止会拦截整次写入，警告和信息允许确认后继续，也可关闭警告。筛选与验证规则随 XLSX 保存，CSV 仅保存值。 |
| 样式与边框 | 设置字体、对齐、文本方向、自动换行和数字格式。在「开始 → 条件格式 → 管理规则」中查看选区或整张表的规则，编辑范围、公式和颜色。切到整张表可调整优先级。支持色阶、条纹表格、单元格样式。可以应用预设边框，选择颜色和线型，绘制或擦除框线，并预览内框线、外框线和对角线。 |
| Excel 公式 | 支持 `SUM`、`IF`、`XLOOKUP`、`SUMIFS`、`TEXTJOIN` 等常用函数，以及 `UNIQUE` 和 `SEQUENCE` 溢出计算。支持函数补全、参数提示、跨表点选引用、高亮引用区和手动重算。 |
| 图表与图片 | 可创建柱形图、条形图、折线图、面积图、饼图、多系列圆环图、散点图、气泡图、雷达图和柱形折线组合图。柱形、条形、折线和面积图支持堆积与百分比堆积。图表会随源数据更新，可移动、缩放并随工作簿保存。支持插入和调整浮动图片。 |
| 审阅与保护 | 支持工作簿统计、单元格注释和串式批注。可切换只读模式，保存「建议只读打开」设置，保留 Excel 的工作表保护和隐藏状态。导入的工作表中，受保护时仍可编辑其未锁定的单元格。 |
| 视图与打印 | 支持缩放、冻结窗格、选区统计、显示或隐藏网格线与行列标题。可设置纸张方向、页边距、打印区域、分页符和重复标题，并预览包含图表及图片的分页结果。 |

## 工作原理

```mermaid
flowchart LR
    Input["本地 XLSX / XLS / CSV"] --> Reader["浏览器文件解析"]
    Reader --> Model["Workbook / Sheet"]
    UI["菜单、网格和公式栏"] --> History["编辑命令与撤销记录"]
    History --> Model
    Model <--> Formula["FormulaEngine"]
    Model --> Display["Canvas 网格和图表"]
    Model --> Export["生成 XLSX、XLS 或 CSV"]
    Export --> Download["浏览器下载"]
```

1. **文件解析**按扩展名选择 XLSX、BIFF8 或 CSV 解析器。16 MiB 以内的 CSV 分批直接写入工作簿，减少中间数据。更大的 CSV 和 Excel 文件优先在 Web Worker 中解析，Worker 不可用时回退到主线程。[文件读取](src/io)
2. **工作簿模型**以 `Workbook` 管理工作表，每张 `Sheet` 稀疏存储单元格与行列设置，单元格通过样式索引引用样式。文本输入、格式设置等操作通过编辑命令更新模型，`History` 保存撤销和重做记录。[数据模型](src/model) · [编辑命令](src/edit)
3. **公式引擎**解析公式并记录单元格与区域的依赖关系。编辑数据后顺着依赖关系重算受影响的公式，处理跨表引用和动态数组溢出。[公式引擎](src/formula/FormulaEngine.ts)
4. **交互与绘制**根据滚动位置计算可见范围，由 Canvas 绘制网格与浮动内容。鼠标位置映射到单元格坐标，编辑时由输入控件接收键盘和输入法事件。[工作区](src/ui/workspace/Workspace.ts) · [绘制层](src/render)
5. **保存**时，浏览器下载生成的 XLSX、XLS 或 CSV 文件。CSV 保存当前工作表的值，公式以计算结果写入。[XLSX 写入器](src/io/xlsx/XlsxWriter.ts) · [XLS 写入器](src/io/xls/XlsWriter.ts) · [CSV 写入器](src/io/csv/writeCsvSheet.ts)

## 本地运行

使用 Node.js 20.19 或更新的 20.x 版本，或 Node.js 22.12 及以上版本。

```bash
git clone https://github.com/jenson-zhang-Linghao/OwlOffice-spreadsheet.git
cd OwlOffice-spreadsheet
npm ci
npm run dev
```

打开终端中显示的本地地址，默认端口为 `5173`。访问 `/en/` 可以直接打开英文编辑器。

```bash
npm test          # 运行测试
npm run test:watch
npm run test:package  # 独立应用安装并构建本地包，设置 CHROME_BIN 可运行浏览器测试
npm run build     # 类型检查并生成 dist/
```

## 快速上手

只想查看文件时，点击右上角的 **浏览**。浏览模式隐藏顶部工具栏、公式栏和状态栏，保留工作表页签。按 `Ctrl+F` 或 `Cmd+F` 可查找内容。点击浮动的 **退出浏览** 按钮或按 `Esc` 返回完整界面。

1. 点击右上角的 **打开** 图标选择本地文件，或点击 **新建** 从空白工作簿开始。
2. 双击单元格编辑数据，在公式栏查看或修改公式。使用 **开始** 选项卡设置样式和边框。
3. 选中表头和数据，在 **插入** 选项卡选择图表类型。双击图表可调整标题及数据区域。
   - 创建组合图时，选择至少两个数值系列，设置前几个系列显示为柱形，其余系列用折线表示。两组数值量级相差较大时，可勾选「折线使用次坐标轴」。
   - 创建气泡图时，按 X 值、Y 值、气泡大小排列数据。添加更多系列时，每组追加 Y 值和大小两列，共用首列 X 值。气泡面积对应大小列中的正数。
4. 使用 **页面布局** 调整打印设置，再点击右上角的 **打印** 图标查看预览。
5. 点击右上角的 **保存** 图标下载工作簿。已打开的文件按原格式保存，新建工作簿保存为 `.xlsx`。

| 操作 | Windows / Linux | macOS |
| --- | --- | --- |
| 保存 | `Ctrl+S` | `Cmd+S` |
| 撤销 / 重做 | `Ctrl+Z` / `Ctrl+Y` 或 `Ctrl+Shift+Z` | `Cmd+Z` / `Cmd+Shift+Z` |
| 剪切 / 复制 / 粘贴 | `Ctrl+X` / `Ctrl+C` / `Ctrl+V` | `Cmd+X` / `Cmd+C` / `Cmd+V` |
| 查找 / 替换 | `Ctrl+F` / `Ctrl+H` | `Cmd+F` / `Cmd+H` |
| 选中整行 / 整列 | `Shift+Space` / `Ctrl+Space` | `Shift+Space` / `Cmd+Space` |
| 向下、向右填充 | `Ctrl+D`、`Ctrl+R` | `Cmd+D`、`Cmd+R` |
| 将正在编辑的内容填入整个选区 | `Ctrl+Enter` | `Cmd+Enter` |
| 编辑单元格 | `F2` 或直接键入 | `F2` 或直接键入 |
| 在公式中切换引用类型 | `F4` | `F4` |
| 打开网格右键菜单 | `Shift+F10` | `Shift+F10` |
| 打印预览 | `Ctrl+P` | `Cmd+P` |

## 格式兼容性

- XLSX 支持常见单元格样式、数据验证、命名范围、超链接、工作表保护和隐藏状态。已有数据验证下拉列表可直接使用。
- XLS 在浏览器内直接写入 BIFF8 和 OLE 复合文件。刚打开、未经改动的 XLS 可原样保存。自 0.2.1 起，切换活动工作表（单窗口、未组合工作表）、修改可精确写回的已有数值、替换等长普通文本可以组合保存。程序在原文件副本上更新对应记录，保留公式、未知记录和其他 OLE 数据流。文本须独占共享字符串表中的一项，沿用原编码，字符数据不能跨记录，替换后不能与其他项重复。
- 无法安全写回原记录时，程序会重建 XLS 工作簿，支持常用公式、跨表引用、样式、合并单元格、隐藏行列、超链接和常见数据验证。每张表最多 65,536 行、256 列。超出限制或遇到无法编码的公式时会停止保存。
- XLS 支持保存 `TEXT` 公式。部分无法在浏览器中计算的函数（如 `COS`、`HLOOKUP`）会保留公式和上次计算结果。更改源数据后，请在 Excel 中重新计算。部分只能显示结果的独立公式也可保留原始记录。插入或删除行列后，如无法安全更新这些引用，保存提示会列出受影响的工作表、公式数量和示例地址。
- XLS 可读写常用纸张、方向、页边距、缩放及打印网格线和行列标题。重建时保留原有页眉、页脚和居中设置。单元格控件和标记尚不能完整重建，检测到时会提示。
- 打开 [XLS 打印示例](tests/fixtures/legacy-print.xls)，在「页面布局 → [打印标题](docs/screenshots/xls-print.png)」中设置多个打印区域、顶端标题行和左侧标题列。通过「分页符」可插入、移除或重置整行和整列的手动分页符。按指定页宽或页高缩放时，预览会忽略手动分页符。动态或跨表的打印引用、仅覆盖部分行列的分页符在重建 XLS 时可能丢失，检测到时会提示。
- XLS 的旧批注可在「审阅 → 注释」中查看、修改或删除。注释以纯文本保存，串式批注会合并成普通注释。
- 双击 XLS 或 XLSX 图表，展开「[趋势线和误差线](docs/screenshots/chart-analysis.png)」，选择系列后可添加线性或 2～6 阶多项式趋势线、显示公式和 R²，或设置双向百分比误差线。适用于非堆积柱形图、折线图、面积图、散点图和柱形折线组合图。散点图按数值 X 坐标拟合，分类图按从 1 开始的分类位置拟合，空白数据点不参与计算。
- 多项式的阶数为 n 时，至少需要 n + 1 个不同的有效横坐标。可打开[示例工作簿](tests/fixtures/legacy-analysis.xls)中的第 5 张图「多项式趋势」，修改阶数并查看实时预览。
- 含其他类型趋势线、指定截距、向前或向后预测、非对称或自定义误差线的图表暂不支持在线编辑。能保留原始记录时，打开会提示，保存会保留原图表。
- 双击 XLS 或 XLSX 图表，展开「数据标签」，可对全部系列或单个系列选择数值、分类名称和系列名称。饼图和圆环图还可显示百分比，气泡图可显示气泡大小。预览会跳过过密的标签。单个数据点的自定义文字和位置暂不支持编辑。LibreOffice 打开 XLS 时可能忽略系列名称或将气泡大小显示为数值。
- XLS 支持预览、新建和编辑直接引用单元格的二维柱形图、条形图、折线图、面积图、饼图、圆环图、散点图、气泡图、雷达图和柱形折线组合图。修改源数据会刷新图表。双击图表可修改类型、标题和图例，单一连续区域还可更换数据源。移动、缩放和删除会随 XLS 保存。
- 气泡图的数据按 X 值、Y 值、气泡大小排列，多个系列共用第一列 X 值，后续每两列为一组。按行排列时规则相同。柱形折线组合图要求柱形系列在前，折线系列在后，可为折线启用次坐标轴。每个 XLS 图表最多支持 255 个系列，每个系列最多 32,767 个数据点。
- 仅修改单元格或移动图表时，尽量保留原始图表记录。更改图表配置后会重新生成图表，部分高级样式可能变化。三维图、曲面图及其他复杂组合图暂不支持在线编辑。对于能安全保留的图表，打开时会提示，保存时会保留原始记录。
- 重新生成 XLS 时，宏、复杂图表、图片、条件格式及自动筛选规则等可能丢失。如果整段图表数据源被删除，对应图表可能无法保留。部分无法解析的公式仅保留原计算结果。工具栏保存前会提示已发现的兼容性问题。嵌入方可通过 `onExportWarnings(items)` 接管提示，直接调用 `exportFile()` 时也可通过该回调获取警告。建议保留原始工作簿。
- 系统剪贴板以纯文本交换数据，应用内复制和粘贴支持样式。筛选隐藏行后，复制只取可见行。批量输入和方向填充均可一次撤销，公式按目标位置调整相对引用。
- 打开 XLSX 时，如果公式含有暂不支持的函数或语法，且文件提供了缓存结果，编辑器会提示并保留原公式和结果。选中该单元格时，编辑栏显示「未重算」。源数据变化后，缓存值和依赖它的结果可能过期，请在 Excel 中重新计算核对。
- 筛选下拉菜单的排序会调整筛选区域内的数据行顺序，可撤销，保存后保留。插删行列时，跨表公式、名称、下拉验证和内部链接中的常规单元格引用会对应调整。
- 支持读取和保存公式型条件格式，包括相对引用和常见字体、填充样式。复杂规则可能只保留定义，无法完整保留时会显示兼容性提示。
- XLSX 支持读取常见的坐标轴标题和数值标签。部分样式和复杂组合仍可能变化。
- 对暂不支持预览的嵌入式图表（如股价图、曲面图和三维图），打开 XLSX 时会提示，保存时会保留图表 XML。此类图表无法在线编辑，重命名工作表、插入或删除行列时，其引用不会同步调整。外部资源和独立图表工作表不在保留范围内。
- 数据透视、协同编辑和名称管理仍待支持。

## 项目沿革

项目源自作者此前使用 JavaScript 编写的表格引擎（xlsheet / x-spreadsheet），现以 TypeScript 实现，沿用稀疏行列、样式索引和 Canvas 绘制的设计。[姐妹项目 OwlOffice Word](https://github.com/jenson-zhang-Linghao/OwlOffice-docx)

## 开源许可

本项目采用 MIT 许可证。版权归张劲涛所有（2026）。[查看完整许可证](LICENSE)

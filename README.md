# OwlOffice Spreadsheet

简体中文 · [English](README.en.md)

OwlOffice Spreadsheet 是一款开源的在线 Excel 表格编辑器，支持中文和英文界面。可以在浏览器打开 XLSX、未加密的旧版 XLS 和 CSV 文件，编辑 Excel 公式、图表和单元格样式，预览打印效果，并按文件类型保存为 XLSX 或 CSV。

## 在线 Demo

[打开销售工作簿 Demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/?demo=sales) · [打开空白工作簿](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/) · [产品介绍](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/about/) · [Web Excel Editor](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/about/) · [English Demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/?demo=sales)

在「销售总览」修改 `B9` 的线上收入，观察总收入、达成率和堆积柱形图随之更新。切换到「年度目标」可修改各月目标并查看跨表公式的计算结果，「渠道说明」列出了示例数据的统计口径。点击右上角的保存图标可下载编辑后的 `.xlsx` 文件。

编辑器右上角的 **EN / 中文** 按钮用于切换界面语言。当前工作簿和已做的编辑会保留。

## 产品截图

### 工作簿编辑

![工作簿编辑界面展示公式栏、带色阶的销售数据、多张工作表和堆积柱形图](docs/screenshots/workbook.png)

### 图表编辑

![图表编辑窗口左侧显示数据范围、系列排列和标题设置，右侧显示堆积柱形图预览](docs/screenshots/chart-editor.png)

两张截图均来自项目实际运行界面，使用同一份示例工作簿。

## npm 接入

在宿主项目中通过 npm 安装。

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

在浏览器中挂载到有高度的容器。React 或 Vue 应在容器挂载后创建编辑器，并在组件卸载时调用 `editor.destroy()`。0.1 版每个页面同时挂载一个编辑器实例。

- `open(file)` 支持 XLSX、未加密的 Excel 97–2003 XLS 和 CSV。导入错误通过 Promise 拒绝返回，XLS 和 XLSX 兼容性提示可由 `onImportWarnings` 接收。
- `exportFile()` 返回浏览器 `File`。CSV 保留原文件名并保存当前工作表的值。Excel 工作簿保存为 XLSX。
- `setReadOnly(true)` 和 `setLocale("en")` 可更新编辑器的只读状态和语言。宿主可提供 `onSave(file)` 接管工具栏的保存操作。
- 嵌入时可设置 `showBrowseMode: true`，在顶部显示「浏览」按钮。
- `toolbarButtons` 支持 `new`、`open`、`save`、`print`、`undo`、`redo` 和 `language`。默认显示全部按钮，设为 `false` 可逐个隐藏。挂载后用 `editor.setToolbarButtons({ open: true })` 单独恢复「打开」。这个配置仅控制顶部按钮的显示。

## 产品功能

| 功能 | 支持内容 |
| --- | --- |
| 文件与工作表 | 新建工作簿，打开 `.xlsx`、未加密的 Excel 97–2003（BIFF8）`.xls` 和 `.csv`。CSV 文件保存为 `.csv`，其他工作簿保存为 `.xlsx`。支持新增、搜索、重命名、隐藏、删除和拖拽重排工作表。 |
| 编辑与整理 | 支持中文输入法、撤销与重做、选择性粘贴、格式刷、拖拽填充、合并与拆分单元格。可插删或隐藏行列，批量调整行高列宽，跨表查找和替换，按值筛选与排序。右键菜单按单元格、行或列显示对应命令。 |
| 样式与边框 | 设置字体、对齐、文本方向、自动换行和数字格式。支持条件格式与色阶、条纹表格、单元格样式。可以应用预设边框，选择颜色和线型，绘制或擦除框线，并预览内框线、外框线和对角线。 |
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
    Model --> Export["生成 XLSX 或 CSV"]
    Export --> Download["浏览器下载"]
```

1. **文件解析**优先在 Web Worker 中执行。按扩展名选择 XLSX、BIFF8 或 CSV 解析器，将数据转换为统一的工作簿模型。Worker 不可用时，浏览器主线程可执行解析。[文件读取](src/io)
2. **工作簿模型**以 `Workbook` 管理工作表，每张 `Sheet` 稀疏存储单元格与行列设置，单元格通过样式索引引用样式。文本输入、格式设置等操作通过编辑命令更新模型，`History` 保存撤销和重做记录。[数据模型](src/model) · [编辑命令](src/edit)
3. **公式引擎**解析公式并记录单元格与区域的依赖关系。编辑数据后顺着依赖关系重算受影响的公式，处理跨表引用和动态数组溢出。[公式引擎](src/formula/FormulaEngine.ts)
4. **交互与绘制**根据滚动位置计算可见范围，由 Canvas 绘制网格与浮动内容。鼠标位置映射到单元格坐标，编辑时由输入控件接收键盘和输入法事件。[工作区](src/ui/workspace/Workspace.ts) · [绘制层](src/render)
5. **保存**时，浏览器下载生成的 XLSX 或 CSV 文件。CSV 保存当前工作表的值，公式以计算结果写入。[XLSX 写入器](src/io/xlsx/XlsxWriter.ts) · [CSV 写入器](src/io/csv/writeCsvSheet.ts)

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
5. 点击右上角的 **保存** 图标下载工作簿。打开的 CSV 保存为 `.csv`，其他工作簿保存为 `.xlsx`。

| 操作 | Windows / Linux | macOS |
| --- | --- | --- |
| 保存 | `Ctrl+S` | `Cmd+S` |
| 撤销 / 重做 | `Ctrl+Z` / `Ctrl+Y` 或 `Ctrl+Shift+Z` | `Cmd+Z` / `Cmd+Shift+Z` |
| 剪切 / 复制 / 粘贴 | `Ctrl+X` / `Ctrl+C` / `Ctrl+V` | `Cmd+X` / `Cmd+C` / `Cmd+V` |
| 查找 / 替换 | `Ctrl+F` / `Ctrl+H` | `Cmd+F` / `Cmd+H` |
| 选中整行 / 整列 | `Shift+Space` / `Ctrl+Space` | `Shift+Space` / `Cmd+Space` |
| 编辑单元格 | `F2` 或直接键入 | `F2` 或直接键入 |
| 在公式中切换引用类型 | `F4` | `F4` |
| 打开网格右键菜单 | `Shift+F10` | `Shift+F10` |
| 打印预览 | `Ctrl+P` | `Cmd+P` |

## 格式兼容性

- XLSX 支持常见单元格样式、数据验证、命名范围、超链接、工作表保护和隐藏状态。已有数据验证下拉列表可直接使用。
- 导入旧版 XLS 时，图表、旧批注和宏等内容可能触发兼容性提示。部分复杂公式显示文件中已保存的计算结果。
- 系统剪贴板以纯文本交换数据，应用内复制和粘贴支持样式。
- XLSX 支持读取常见的坐标轴标题、数值标签、线性趋势线和双向百分比误差线。部分样式和复杂组合仍可能变化。
- 对暂不支持预览的嵌入式图表（如股价图、曲面图和三维图），打开 XLSX 时会提示，保存时会保留图表 XML。此类图表无法在线编辑，重命名工作表、插入或删除行列时，其引用不会同步调整。外部资源和独立图表工作表不在保留范围内。
- 数据透视、协同编辑、名称管理和数据验证规则编辑仍待支持。

## 项目沿革

项目源自作者此前使用 JavaScript 编写的表格引擎（xlsheet / x-spreadsheet），现以 TypeScript 实现，沿用稀疏行列、样式索引和 Canvas 绘制的设计。[姐妹项目 OwlOffice Word](https://github.com/jenson-zhang-Linghao/OwlOffice-docx)

## 开源许可

本项目采用 MIT 许可证。版权归张劲涛所有（2026）。[查看完整许可证](LICENSE)

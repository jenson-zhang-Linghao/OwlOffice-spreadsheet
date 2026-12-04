# hump-office Spreadsheet

浏览器里的 Excel 工作簿编辑器。打开本地 `.xlsx` 或 `.csv`，即可编辑单元格、公式和样式。

[在线使用](https://jenson-zhang-linghao.github.io/hump-office-spreadsheet/)

本仓库是作者此前用 JavaScript 写的表格引擎（xlsheet / x-spreadsheet）的重写：在 Cursor 里把原 JS 实现转为 TypeScript，并按一类一文件继续拆模块。模型（稀疏行列、样式索引、Canvas 即时绘制）沿用旧思路，代码是新写的 TS，不是机械翻译。

姐妹仓库：[hump-office-docx](https://github.com/jenson-zhang-Linghao/hump-office-docx)。不是完整的 Microsoft Excel 替代品。

## 功能

- **网格**：Canvas 只画可视区域；行列头、选区、合并单元格、自定义滚动条
- **编辑**：单击选格、拖选、双击或直接键入；可展开的公式栏；中文输入法；撤销 / 重做；格式刷；填充柄（序列填充）；单元格备注
- **公式**：`SUM` `AVERAGE` `MAX` `MIN` `COUNT` `COUNTA`、逻辑（`IF` `AND` `OR` 等）、文本（`CONCAT` `LEFT` `TEXT` 等）、日期、查找（`VLOOKUP` `XLOOKUP`）、数学、条件汇总；支持 `A1`、`A1:B5`、跨表 `Sheet1!A1`、`&` 连接；编辑公式时可点选单元格插入引用并高亮引用区
- **开始选项卡**：剪贴板、字体、对齐、数字、样式、单元格、编辑和内置加载项
- **样式**：字体、边框、对齐、缩进、文字旋转、自动换行和数字格式，支持条件格式、条纹表格与单元格样式
- **结构**：插删行列、在选区下方追加行、隐藏或取消隐藏行列、拖动任一已选行列的边界统一行高或列宽、合并 / 拆分
- **浏览**：查找 / 替换（值、公式、批注，当前表或整个工作簿）；状态栏显示单元格地址、选区统计与保存结果。可选择显示的统计项，点击数值即可复制。右侧控件可缩放当前工作表，点击比例打开缩放对话框
- **筛选与冻结**：自动筛选（排序、勾选值、按标记筛选）；冻结窗格
- **标记**：优先级、形状、结论标记；从 Excel 读写可编辑区域、勾选和下拉 / 开关控件
- **公式**：在公式栏或单元格内输入时可用 `Tab` 补全函数名，并查看当前参数提示。编辑时可切换工作表点选引用，按 `Enter` 写回原单元格。自动求和可切换平均值、计数、最大值和最小值。支持显示公式、重算当前工作表或整个工作簿，以及 XLOOKUP、SUMIFS、SUMPRODUCT、TEXTJOIN、PMT 等函数。
- **页面布局**：设置纸张、方向、页边距、打印区域、分页符、重复标题和缩放。网格线与行列标题可分别控制查看与打印，也可设置工作表主题和背景
- **视图**：显示或隐藏网格线、行列标题和编辑栏；按预设、自定义比例或选区缩放；冻结首行、首列或选定位置
- **审阅**：查看当前工作表与整个工作簿的统计信息，添加、编辑、删除和逐条浏览 Excel 注释，或在表格上显示多条注释。批注面板支持串式回复、编辑自己的消息、解决和重新打开讨论，讨论随 `.xlsx` 保存。工作簿结构保护会锁定页签操作，随 `.xlsx` 保存。
- **右键菜单**：根据单元格、行标题或列标题显示对应命令。支持选择性粘贴、设置单元格格式、行列尺寸、排序与按值筛选，并可用 Shift+F10 打开菜单。
- **打印**：预览按当前工作表的页面设置生成，支持打印表格、图表和浮动图片
- **多表**：底栏新增、搜索并切换工作表、双击改名、右键删除与移动、拖拽重排。切回工作表会恢复上次的选区和滚动位置
- **文件**：支持打开和保存 `.xlsx` 工作簿，以及打开 `.csv` 后保存为 `.xlsx`
- **Excel 兼容**：保留常规数据验证规则、命名范围、单元格超链接。可从原有下拉列表选择值，公式可引用命名单元格和区域。支持 `UNIQUE` 溢出计算
- **图表**：从「插入」选项卡按选区创建柱形、条形、折线、面积、饼、圆环、散点或雷达图。可打开引用其他工作表或使用不相邻系列区域的 Excel 图表。图表随源数据实时更新，支持拖动缩放、撤销重做和打印，保存到工作簿后可在 Excel 中编辑。
- **浮动图片**：工具栏 / 右键插入，拖动与缩放，Delete 删除；JSON 字段 `uploadimages` 与原 xlsheet 兼容

## 原理

表格不是 DOM 格子，而是一张 Canvas。模型里存稀疏行列和样式索引，绘制层按滚动算出可见范围再画。点选对着坐标做命中。编辑时一层 textarea 盖在格子上接 IME，改的是模型，再重算公式、整帧重画。

```mermaid
flowchart LR
  file[Excel 工作簿] --> reader[XlsxReader]
  reader --> model[Workbook / Sheet]
  model --> formula[FormulaEngine]
  formula --> model
  model --> canvas[Canvas 网格]
  input[键盘鼠标] --> command[History]
  command --> model
```

## 环境

- Node.js 20 或更高
- npm

## 安装与运行

```bash
git clone https://github.com/jenson-zhang-Linghao/hump-office-spreadsheet.git
cd hump-office-spreadsheet
npm install
npm run dev
```

终端会打印本地地址，一般是 `http://127.0.0.1:5173/`。若 5173 已被占用，Vite 会改用下一个端口（例如 `5174`）。用浏览器打开该地址即可。

### 其他命令

```bash
npm test          # 跑一遍单元测试
npm run test:watch
npm run build     # 类型检查并打包
```

## 怎么用

1. 点击右上角的 **打开** 图标，选择本机 `.xlsx` 或 `.csv`。也可以直接在空白表里输入。
2. 双击或直接键入编辑单元格；公式栏改公式；在 **开始** 选项卡调整字体、对齐和边框。
3. 选中数据后，在 **插入** 选项卡选择图表类型。双击图表可编辑标题。使用单个矩形区域的图表还可直接编辑数据区域和系列方向。
4. 在 **页面布局** 选项卡调整打印设置，点击 **打印预览** 查看分页结果。
5. 点击右上角的 **保存** 图标，浏览器会下载当前工作簿的 `.xlsx` 文件。

常用快捷键：

| 操作 | Windows / Linux | macOS |
| --- | --- | --- |
| 撤销 / 重做 | `Ctrl+Z` / `Y` 或 `Ctrl+Shift+Z` | `Cmd+Z` / `Shift+Z` |
| 剪切 / 复制 / 粘贴 | `Ctrl+X` / `C` / `V` | `Cmd+X` / `C` / `V` |
| 保存 | `Ctrl+S` | `Cmd+S` |
| 打印预览 | `Ctrl+P` | `Cmd+P` |
| 查找 / 替换 | `Ctrl+F` / `H` | `Cmd+F` / `H` |
| 加粗 / 倾斜 / 下划线 | `Ctrl+B` / `I` / `U` | `Cmd+B` / `I` / `U` |
| 全选 | `Ctrl+A` | `Cmd+A` |
| 整行 / 整列 | `Shift+Space` / `Ctrl+Space` | `Shift+Space` / `Cmd+Space` |
| 跳到数据边缘 | `Ctrl+方向键` | `Cmd+方向键` |
| 扩展选区 | `Shift` / `Ctrl+Shift+方向键` | `Shift` / `Cmd+Shift+方向键` |
| 行首 / 行尾 | `Home` / `End` | `Home` / `End` |
| 表头 / 末格 | `Ctrl+Home` / `End` | `Cmd+Home` / `End` |
| 翻页 | `PageUp` / `PageDown` | `PageUp` / `PageDown` |
| 编辑单元格 | `F2` 或直接键入 | `F2` 或直接键入 |
| 切换相对、绝对或混合引用 | `F4` | `F4` |
| 展开或收起公式栏 | `Ctrl+Shift+U` | `Ctrl+Shift+U` |
| 编辑中换行 | `Alt+Enter` | `Option+Enter` |
| 编辑中确认并移动 | `Enter` / `Tab` / 方向键 | `Enter` / `Tab` / 方向键 |
| 选中图片微调 | 方向键（Shift 步进 10） | 方向键（Shift 步进 10） |

## 当前限制

- 没有协作和数据透视。组合图和堆积图暂未覆盖。
- 公式函数集有限。暂不提供名称管理及数据验证规则编辑界面
- 系统剪贴板走纯文本；带样式的复制粘贴主要走内部剪贴板

## 许可

[MIT](LICENSE)

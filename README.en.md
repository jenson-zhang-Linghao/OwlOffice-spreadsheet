# OwlOffice Spreadsheet

[简体中文](README.md) · English

OwlOffice Spreadsheet is an open-source web Excel editor. View and edit XLSX, unencrypted Excel 97–2003 XLS, and CSV files in your browser. Work with Excel formulas, charts, formatting, and multiple sheets, then download it as CSV or XLSX, depending on the source file.

## Online demo

[Try the English sales demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/?demo=sales) · [Open a blank workbook](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/) · [Product overview](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/about/)

Edit cell `B9` on **Sales Overview** to see the totals, attainment rate, and stacked column chart update. Edit a monthly target on **Annual Targets** to try cross-sheet formulas. **Channel Notes** explains the figures. Click **Save Workbook** to download your changes as an `.xlsx` file.

The language button in the upper right switches between English and Simplified Chinese. You can keep working in the same workbook after switching languages.

## Screenshot

![English sales workbook with a formula bar, worksheet tabs, and a stacked column chart](docs/screenshots/workbook-en.png)

## Embed with npm

Install the package from npm in your site project.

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
  locale: "en",
  toolbarButtons: { new: false, open: false, print: false },
  onChange: () => console.log("Workbook changed"),
});

// file is a File from a file picker.
await editor.open(file);
const savedFile = await editor.exportFile();
```

Create the editor in a browser after its container mounts and give the container a height. In React or Vue, call `editor.destroy()` during unmount. Version 0.1 supports one mounted editor per page.

- `open(file)` accepts XLSX, unencrypted Excel 97–2003 XLS, and CSV. Import errors reject the promise. Use `onImportWarnings` to receive XLS and XLSX compatibility warnings.
- `exportFile()` returns a browser `File`. For CSV it keeps the filename and writes the active sheet's values. Excel workbooks save as XLSX.
- Call `setReadOnly(true)` or `setLocale("zh-CN")` to update the editor. Provide `onSave(file)` to handle the toolbar Save action in the host application.
- Set `showBrowseMode: true` to offer the viewing mode button in an embedded editor.
- `toolbarButtons` accepts `new`, `open`, `save`, `print`, `undo`, `redo`, and `language`. Buttons are visible by default. Set any key to `false` to hide its button. After mounting, use `editor.setToolbarButtons({ open: true })` to show Open again. This setting controls the visibility of the top buttons.

## Viewing a workbook

In the online editor, select **View** at the top right to hide the toolbar, formula bar, and status bar. Use the sheet tabs to switch worksheets and `Ctrl+F` or `Cmd+F` to find content. Select the floating **Exit view** button or press `Esc` to restore the full interface.

## Features

| Area | Capabilities |
| --- | --- |
| Files and sheets | Open `.xlsx`, unencrypted Excel 97–2003 BIFF8 `.xls`, and `.csv`. CSV files save as `.csv`; other workbooks save as `.xlsx`. Add, find, rename, hide, delete, and reorder sheets. |
| Editing | Undo and redo, paste special, format painter, fill handle, merge and unmerge cells, resize or hide selected rows and columns, sort and filter, and find or replace across sheets. |
| Formatting | Set fonts, alignment, wrapping, number formats, and conditional formatting. Apply table styles and cell styles, choose border colors and line styles, and draw or erase borders. |
| Excel formulas | Use functions including `SUM`, `IF`, `XLOOKUP`, `SUMIFS`, and `TEXTJOIN`. Work with spilled arrays, autocomplete, argument hints, cross-sheet references, and manual recalculation. |
| Charts and pictures | Create column, bar, line, area, pie, multi-ring doughnut, scatter, bubble, radar, and column/line combo charts. Column, bar, line, and area charts support stacked and 100% stacked layouts. Charts update when their source data changes and save with the workbook. Insert and position floating pictures. |
| Review and protection | Review workbook statistics, add notes and threaded comments, switch to read-only mode, and preserve sheet protection and visibility settings. |
| View and print | Zoom the grid, freeze panes, see selection statistics, and show or hide gridlines and headings. Set margins, orientation, print areas, page breaks, and repeated titles before previewing pages. |

## How it works

```mermaid
flowchart LR
    Input["Local XLSX / XLS / CSV"] --> Reader["Browser file parser"]
    Reader --> Model["Workbook / Sheet"]
    UI["Ribbon, grid, and formula bar"] --> History["Edit commands and undo history"]
    History --> Model
    Model <--> Formula["FormulaEngine"]
    Model --> Display["Canvas grid and charts"]
    Model --> Export["XLSX or CSV writer"]
    Export --> Download["Browser download"]
```

1. File parsers use a Web Worker when available. XLSX, BIFF8, and CSV all load into the same workbook model. [File I/O](src/io)
2. Each sheet stores populated cells and row or column settings sparsely. Shared style indexes keep formatting data compact, and edit commands record undo and redo. [Data model](src/model) · [Edit commands](src/edit)
3. The formula engine tracks dependencies and recalculates affected formulas after changes. [Formula engine](src/formula/FormulaEngine.ts)
4. Canvas renders the visible grid, charts, and floating content. Browser input controls handle keyboard and input method events. [Workspace](src/ui/workspace/Workspace.ts) · [Rendering](src/render)
5. The browser downloads the workbook as XLSX or the active sheet as CSV. CSV stores cell values, including calculated formula results. [XLSX writer](src/io/xlsx/XlsxWriter.ts) · [CSV writer](src/io/csv/writeCsvSheet.ts)

## Run locally

Use Node.js 20.19 or later in the 20.x series, or Node.js 22.12 or later.

```bash
git clone https://github.com/jenson-zhang-Linghao/OwlOffice-spreadsheet.git
cd OwlOffice-spreadsheet
npm ci
npm run dev
```

Open the address in the terminal, typically `http://localhost:5173/`. Append `/en/` to open the English editor.

```bash
npm test
npm run test:watch
npm run build
```

## File compatibility

- XLSX supports common styles, existing validation dropdowns, named ranges, hyperlinks, sheet protection, and hidden sheets.
- Legacy XLS files may show compatibility notices for charts, older notes, or macros. Some formulas display the result saved in the original file.
- System clipboard operations use plain text. Copy and paste within the editor can preserve styles.
- For a combo chart, select two or more numeric series. Choose how many to display as columns and optionally use a secondary axis for the remaining line series. For a bubble chart, arrange the columns as X, Y, and positive size. Append Y and size pairs to share the same X values.
- XLSX import supports common axis titles, value labels, linear trendlines, and two-sided percentage error bars. Some styles and complex combinations may change.
- Unsupported embedded charts such as stock, surface, and 3D charts trigger an XLSX import warning. Their chart XML is retained on save. They cannot be previewed or edited online, and their references do not follow sheet renames or structural edits. External resources and standalone chart sheets are outside this coverage.
- Pivot tables, collaborative editing, and editing named ranges or data validation rules are pending.

## License

MIT. [Read the full license](LICENSE).

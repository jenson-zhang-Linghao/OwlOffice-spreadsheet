# OwlOffice Spreadsheet

[简体中文](README.md) · English · [Web roadmap](docs/ROADMAP.md#release-plan)

OwlOffice Spreadsheet is an open-source web Excel editor. View and edit XLSX, unencrypted Excel 97–2003 XLS, and CSV files in your browser. Work with Excel formulas, charts, formatting, and multiple sheets, then download your edits in the original file format.

## Online demo

The features below describe this source tree. The public site and npm package may differ, particularly when saving XLS files. See the [Web release and test notes](docs/ROADMAP.md#release-plan).

[Try the English sales demo](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/?demo=sales) · [Open a blank workbook](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/) · [Product overview](https://jenson-zhang-linghao.github.io/OwlOffice-spreadsheet/en/about/)

Edit cell `B9` on **Sales Overview** to see the totals, attainment rate, and stacked column chart update. Edit a monthly target on **Annual Targets** to try cross-sheet formulas. **Channel Notes** explains the figures. Click **Save Workbook** to download your changes as an `.xlsx` file.

The language button in the upper right switches between English and Simplified Chinese. You can keep working in the same workbook after switching languages.

## Screenshot

![English sales workbook with a formula bar, worksheet tabs, and a stacked column chart](docs/screenshots/workbook-en.png)

## Embed with npm

**Upgrading to 0.2.1**

Both toolbar saves and `exportFile()` now return XLS for XLS input. When upgrading from 0.1.3, check that uploads accept `.xls` and `application/vnd.ms-excel`. See the [upgrade notes](docs/ROADMAP.md#release-plan).

Run `npm ci` and `npm pack` in the source directory. Install the resulting tarball from your host project to test this source version.

```bash
npm install /path/to/owloffice-spreadsheet-0.2.1.tgz
```

The following command installs the default release on npm. Check the installed version before testing.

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

Create the editor in a browser after its container mounts and give the container a height. In React or Vue, call `editor.destroy()` during unmount. Mount one editor at a time per page.

- `open(file)` accepts XLSX, unencrypted Excel 97–2003 XLS, and CSV. Import errors reject the promise. Use `onImportWarnings` to receive XLS and XLSX compatibility warnings.
- `exportFile()` returns a browser `File`. For CSV it keeps the filename and writes the active sheet's values. XLS keeps its filename and uses the Excel 97–2003 binary format. New workbooks and XLSX files save as XLSX.
- Call `setReadOnly(true)` or `setLocale("zh-CN")` to update the editor. Host read-only mode persists across files and cannot be disabled from Review. Provide `onSave(file)` to handle the toolbar Save action in the host application.
- Return the actual write or upload promise from `onSave(file)`. Saves with the same file name wait for the previous write. Only the latest queued request is delivered. Creating or opening a workbook, entering read-only mode or destroying the editor cancels pending saves. The host remains responsible for uploads it has already started.
- Await `open(file)` before calling `exportFile()`. A rejected cell edit or a change during file generation can cause the export to fail. Correct the input or retry the save. Hosts that upload the result of `exportFile()` directly must manage upload order themselves.
- Set `showBrowseMode: true` to offer the viewing mode button in an embedded editor.
- The web app warns before replacing unsaved work or leaving the page. Embedded hosts can opt in with `protectUnsavedChanges: true`. Cancelling an open rejects `open()` with `AbortError`. Calling `exportFile()` alone does not clear the warning. Starting a download or completing `onSave` clears it unless only the active sheet of a multi-sheet CSV workbook was saved.
- `toolbarButtons` accepts `new`, `open`, `save`, `print`, `undo`, `redo`, and `language`. Buttons are visible by default. Set any key to `false` to hide its button. After mounting, use `editor.setToolbarButtons({ open: true })` to show Open again. This setting controls the visibility of the top buttons.

## Viewing a workbook

In the online editor, select **View** at the top right to hide the toolbar, formula bar, and status bar. Use the sheet tabs to switch worksheets and `Ctrl+F` or `Cmd+F` to find content. Select the floating **Exit view** button or press `Esc` to restore the full interface.

## Features

| Area | Capabilities |
| --- | --- |
| Files and sheets | Open `.xlsx`, unencrypted Excel 97–2003 BIFF8 `.xls`, and `.csv`. Opened files retain their format. New workbooks save as `.xlsx`. Add, find, rename, hide, delete, and reorder sheets. |
| Editing | Undo and redo, paste special, format painter, fill handle, merge and unmerge cells, resize or hide selected rows and columns, sort and filter, and find or replace across sheets. |
| Batch editing | Use Ctrl+D to fill down, Ctrl+R to fill right, or Ctrl+Enter during editing to populate the selection. On macOS use Cmd. Relative formula references adjust for each destination. Undo the batch in one step. When filtering hides rows, copy includes only visible rows. |
| Data | Sort by multiple columns and combine two conditions with AND or OR from a column header. Filter by text, blanks or inclusive number, date and percentage ranges. Press `Ctrl+Shift+L` to toggle filters and `Alt+↓` on a header to search its values. Add matches to an existing selection or clear just that column. Choose columns for duplicate detection and preview the number of records to remove. Text to Columns supports custom delimiters, preserves leading zeros as text, and prompts before overwriting data. |
| Data validation | Set lists, whole numbers, decimals, dates, text lengths, or custom formulas. Configure input messages, in-cell dropdowns and custom error alerts. Stop blocks an invalid edit or paste. Warning and Information allow confirmation. Alerts can also be turned off. XLSX preserves filters and validation rules. CSV stores values only. |
| Formatting | Set fonts, alignment, wrapping and number formats. Use Home → Conditional Formatting → Manage Rules to edit ranges, formulas and colors. Choose Current Sheet to change priority. Apply table styles and cell styles, choose border colors and line styles, and draw or erase borders. |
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
    Model --> Export["XLSX, XLS or CSV writer"]
    Export --> Download["Browser download"]
```

1. CSV files up to 16 MiB load directly into the workbook in batches. Larger CSV files, XLSX and BIFF8 use a Web Worker when available. After 150 ms, the editor shows the loading stage and offers **Cancel opening**. Press Esc inside the editor to cancel and keep the current workbook. The cancelled `open()` rejects with `AbortError`. Hosts manage their own network requests. [File I/O](src/io)
2. Each sheet stores populated cells and row or column settings sparsely. Shared style indexes keep formatting data compact, and edit commands record undo and redo. [Data model](src/model) · [Edit commands](src/edit)
3. The formula engine tracks dependencies and recalculates affected formulas after changes. [Formula engine](src/formula/FormulaEngine.ts)
4. Canvas renders the visible grid, charts, and floating content. Browser input controls handle keyboard and input method events. [Workspace](src/ui/workspace/Workspace.ts) · [Rendering](src/render)
5. The browser downloads the workbook as XLSX or XLS, or the active sheet as CSV. CSV stores cell values, including calculated formula results. [XLSX writer](src/io/xlsx/XlsxWriter.ts) · [XLS writer](src/io/xls/XlsWriter.ts) · [CSV writer](src/io/csv/writeCsvSheet.ts)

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
npm run test:package  # Build an isolated consumer. Set CHROME_BIN for browser tests.
npm run build
```

## File compatibility

- XLSX supports common styles, existing validation dropdowns, named ranges, hyperlinks, sheet protection, and hidden sheets.
- The XLS writer generates BIFF8 in an OLE compound file directly in the browser. An unchanged XLS can be saved byte for byte. In 0.2.1 the writer can update a copy of the original when switching sheets in a single window with ungrouped tabs, changing existing numbers that fit their records exactly, or replacing same-length plain text. These edits can be combined while preserving formula tokens, unrecognized records and other OLE streams. The text must occupy a single record, use its original encoding, have a single reference and remain unique in the shared string table.
- When a direct update is unsafe, the writer rebuilds the XLS file with common formulas, cross-sheet references, styles, merged cells, hidden rows and columns, hyperlinks, and common validation rules. Saving stops if a sheet exceeds 65,536 rows or 256 columns, or a formula cannot be encoded.
- XLS supports saving `TEXT`. Imported functions such as `COS` and `HLOOKUP` retain their formulas and cached values. Recalculate in Excel after editing source data. The writer also retains some standalone formulas as binary records. When row or column edits make those references unsafe to reuse, the save warning includes the sheet, count and example addresses.
- Common paper sizes, orientation, margins, scaling, printed gridlines and headings survive XLS saves. Rebuilds also retain original headers, footers and centering settings. The editor warns about cell controls and marks it cannot rebuild.
- Open the [sample XLS workbook](tests/fixtures/legacy-print.xls) and use **Page Layout → [Print Titles](docs/screenshots/xls-print.png)** to set multiple print areas and repeat rows at the top or columns on the left. Use **Breaks** to insert, remove or reset full-row and full-column page breaks. Fitting to a page width or height overrides manual breaks in print preview. The editor warns if it detects dynamic or cross-sheet print references or partial page breaks that may be lost when rebuilding an XLS file.
- Use **Review → Notes** to read, edit, or delete legacy XLS notes. Notes save as plain text and threaded comments become ordinary notes.
- Double-click an XLS or XLSX chart and expand **[Trendlines and error bars](docs/screenshots/chart-analysis.png)**. Choose a series to add a linear or polynomial (order 2–6) trendline, display its equation and R², or set two-sided percentage error bars. This works with unstacked column, line, area, scatter, and column–line combination charts. Scatter charts use numeric X coordinates. Category charts use one-based category positions. Empty points are excluded from the fit.
- A polynomial of order n requires at least n + 1 distinct valid X values. Open the fifth chart in the [sample workbook](tests/fixtures/legacy-analysis.xls) to change the order and preview the result.
- Charts with other trendline types, fixed intercepts, forecasts, asymmetric errors, or custom error ranges cannot be edited online. When the original records can be retained, the editor reports this on open and preserves the chart on save.
- Double-click an XLS or XLSX chart and expand **Data labels** ([example in Chinese](docs/screenshots/chart-labels.png)). Show values, category names, and series names for one series or all series. Pie and doughnut charts also support percentages, and bubble charts support sizes. The preview skips crowded labels. Custom text and positions for individual points cannot be edited. LibreOffice may omit series names or show values instead of bubble sizes when opening XLS files.
- Preview, insert, and edit 2D column, bar, line, area, pie, doughnut, scatter, bubble, radar, and column–line combination charts linked directly to worksheet cells in XLS files. Charts update when source cells change. Double-click a chart to change its type, title, and legend. You can also change the source for a single contiguous range. Moving, resizing, and deleting charts persists on save.
- For bubble charts, use one X column followed by a Y column and a size column for each series. The same layout works by row. For combination charts, place column series first and line series last. The lines can use a secondary axis. XLS charts support up to 255 series with 32,767 points per series.
- Cell edits and chart moves preserve original chart records where possible. Changing a chart’s configuration rebuilds it and may affect advanced formatting. 3D, surface, and other complex chart combinations cannot be edited online. When their original records can be retained, the editor reports this on open and keeps them on save.
- Rebuilt XLS files can lose macros, complex charts, pictures, conditional formatting, and filter rules. Removing a complete source range can prevent its chart from being saved. Some imported formulas retain only their cached results. Toolbar saves prompt about detected compatibility issues. Hosts can supply `onExportWarnings(items)` to handle these warnings themselves and receive them during `exportFile()` calls. Keep a copy of the original workbook.
- System clipboard operations use plain text. Copy and paste within the editor can preserve styles.
- For a combo chart, select two or more numeric series. Choose how many to display as columns and optionally use a secondary axis for the remaining line series. For a bubble chart, arrange the columns as X, Y, and positive size. Append Y and size pairs to share the same X values.
- For unsupported XLSX functions or syntax with a cached result, the editor retains the original formula and result and shows a warning. The formula bar marks the selected cell as **Not recalculated**. After changing inputs, recalculate in Excel to verify cached and dependent results.
- Sorting from a filter dropdown reorders records within the filter range and persists on save. Row and column edits update ordinary cell references in cross-sheet formulas, defined names, validation lists, and internal links.
- Formula-based conditional formatting supports relative references and common font and fill styles. Some complex rules are retained without a preview. A compatibility warning flags rules that cannot be fully preserved.
- XLSX import supports common axis titles and value labels. Some styles and complex combinations may change.
- Unsupported embedded charts such as stock, surface, and 3D charts trigger an XLSX import warning. Their chart XML is retained on save. They cannot be previewed or edited online, and their references do not follow sheet renames or structural edits. External resources and standalone chart sheets are outside this coverage.
- Pivot tables, collaborative editing, and editing named ranges are pending.

## License

MIT. [Read the full license](LICENSE).

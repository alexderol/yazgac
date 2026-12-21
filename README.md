# Yazgaç

A simple desktop app for opening, editing and saving Word (.docx) and Excel (.xlsx / .xls / .csv) files.

The app interface is in Turkish. Menu and button names below are given in English, with the Turkish label in parentheses where it helps to find them.

## Download

Ready-made builds are on the [Releases](https://github.com/alexderol/yazgac/releases) page:

- **Windows:** installer (`Yazgac-Setup-x.y.z.exe`) or portable build (`Yazgac-Tasinabilir-x.y.z.exe`)
- **macOS (experimental):** `.dmg` for Apple Silicon (`arm64`) and Intel (`x64`)

The builds are not code-signed, so Windows SmartScreen and macOS Gatekeeper show a warning on first launch; the release notes explain how to get past it.

## Running from source

- **Easy way (Windows):** double-click `baslat.bat`.
- **Command line:** `npm start` in the project folder

On first run, `npm install` runs automatically if `node_modules` is missing (needs internet).

**Desktop shortcut:** double-click `kisayol-olustur.bat`; a "Yazgaç" shortcut with the app icon is added to the desktop.

**Building the packages:** `npm run dist` builds the Windows installer and portable exe into `dist/`. The macOS packages are built by the `Mac build` GitHub Actions workflow (a `.dmg` can only be built on macOS).

## Registering with Windows when running from source

The installer registers Yazgaç with Windows by itself. When you run from source instead, the app runs through `electron.exe` inside `node_modules`, so it does not show up under **Installed apps** or **Open with** on its own. To make it show up, double-click `kayit-ekle.bat` once (no administrator rights needed; it only writes to your own account). The script:

- compiles `build/baslatici.cs` with the C# compiler that ships with Windows into a small launcher named **`Yazgac.exe`** (so Windows shows the name and icon "Yazgaç"; registering `electron.exe` directly would show "Electron")
- adds Yazgaç to **Settings > Apps > Installed apps** and **Default apps**, and puts a shortcut in the Start menu
- adds "Yazgaç" to the right-click **Open with** menu for `.docx`, `.xlsx`, `.xlsm`, `.xls`, `.csv`
- opens the Yazgaç page in Settings when done

**Making it the default:** Windows 10/11 only lets the user choose the default app; the script cannot do it for you. Two ways:

1. Right-click the file > **Open with** > **Choose another app** > **Yazgaç** > **Always**
2. **Settings > Apps > Default apps > Yazgaç** > pick Yazgaç for each extension

If Yazgaç is already running, a double-clicked file opens in a new window; `Yazgac.exe belge.docx` from the command line works too. The old `.doc` format is not supported (only `.docx`).

To remove the registration use `kayit-kaldir.bat` (or Settings > Installed apps > Yazgaç > Uninstall). The project folder is not deleted.

## Interface

At the top there is an Excel / Word style **ribbon**: on the far left the always-visible quick access buttons (💾 Save, ↶ Undo, ↷ Redo), next to them the **File ▾** (Dosya) menu (Open, Save, Save as, New Word document, New Excel workbook, Start screen; shortcuts are shown beside them), and then the tabs. Below, only the tools of the selected tab are shown, in a single row. In Excel the tabs are **Home** (Giriş: font, alignment, merge, number format, borders, table style, conditional format, totals), **Insert** (Ekle: row, column, sheet, note), **Data** (Veri: sort / filter, dropdown list, SQL data) and **View** (Görünüm: freeze, hide / show, zoom); in Word they are **Home**, **Insert** (table, image, link, page break, horizontal line, header / footer), **Layout** (Düzen: paper, orientation, margins) and **View** (zoom). In Excel, the top right shows the active cell and the Sum · Average · Count of the selection. The selected tab is remembered per editor for the session; opening a file switches to Home. The native menu bar (File, Edit, Insert, Data, View) is hidden and appears with the **Alt** key; shortcuts work while it is hidden.

## Features

**Word**
- Open / save / save as .docx (font, size, color and tables are kept in the file)
- Bold, **light** (thin), italic, underline, strikethrough
- Font (Calibri, Arial, Times New Roman, Georgia, Verdana, Tahoma, Trebuchet MS, Segoe UI, Courier New, Comic Sans MS) and point size
- Text color and highlight (background) color: palette or custom color
- Heading 1-2-3, normal paragraph
- Align left / center / right, justify
- Bulleted and numbered lists
- **Tables:** insert from the **▦ Table ▾** menu on the **Insert** tab by choosing rows × columns and a colored style (Blue, Green, Orange, Red, Purple, Gray, Plain); move between cells with Tab (a new row is added from the last cell); right-click (or use the **Table ▾** menu while the cursor is in a table) to insert/delete rows and columns, change the style, color a cell/row, or delete the table. **Merging cells:** select cells by dragging the mouse over them (highlighted in blue), right-click > **Merge cells**; **Split cell** on a merged cell reopens the slots it covers. Inserting/deleting rows and columns, Tab navigation and styles work with merged cells; Delete clears the contents of the selected cells, and **Cell color** and **Vertical align** apply to all selected cells. **Column width:** drag a cell edge (the cursor becomes ↔); widths are stored in the file as `w:tblGrid` / `w:tcW`. **Vertical alignment** (top / middle / bottom) is in the right-click menu. Paragraphs inside cells also carry alignment, line spacing and indentation. All table operations can be undone with Ctrl+Z
- **Page layout:** the **Layout** tab: **Paper** (A3, A4, A5, Letter, Legal), **Orientation** (portrait / landscape), **Margins** (Normal 2.5 cm, Narrow 1.27 cm, Wide: top/bottom 2.54 · sides 5.08 cm, Custom… with four edges in cm). The page is shown on screen at its real proportions (A4 = 21 × 29.7 cm) with its margins; content flows as one long page, and page boundaries are shown with thin dashed "Page N" lines that do not push the content (and with manual page breaks). Layout changes can be undone with Ctrl+Z; the page size (`w:pgSz`) and margins (`w:pgMar`) of the **last section** of an opened .docx are read, and written on save. A new document is A4 portrait. The page count is **estimated** by dividing the content height by the page content area (it may not match Word's real pagination exactly)
- **Header / footer and page numbers:** **Insert > ▤ Header / Footer ▾**: edit the header / footer (double-clicking the page margin also opens it), insert a **page number** (footer center or right; "Page X" or "X / Y"), insert a page number / total pages field at the cursor, remove. The areas are separate text areas with a faint dashed frame above / below the body; bold, italic, alignment, font, size and color buttons work here too (table, image, link and page break are not available). The page number appears as a small non-editable chip; it is written to the .docx as a real `PAGE` / `NUMPAGES` field and updates automatically in Word. On open, the "default" header / footer is read
- **Images:** insert with **Insert** > **🖼 Image** from a file (png, jpg, gif, bmp, webp; up to 12 MB), by pasting from the clipboard, or by drag and drop. Clicking an image shows corner handles that resize it keeping the aspect ratio; right-click: align left / center / right, original size, delete. An image wider than the page is shrunk to fit, large images over 1600 px are downscaled before embedding, and webp is converted to PNG. Images can also go into table cells. They are written to / read from the .docx as embedded images (inline and floating images are read, floating ones are made inline; cropping and rotation are ignored)
- **Links:** Ctrl+K or **Insert** > **🔗 Link**; assigns an address to the selected text, and edits / removes the link when the cursor is on one. Ctrl+click opens it in the default browser (or mail app); only `http`, `https` and `mailto` links are allowed, and `https://` is added to addresses starting with `www.`. The formatting of the link text is kept; in-document (bookmark) links are reduced to plain text on open
- **Page break and horizontal line:** Ctrl+Enter or the **Insert** tab; a page break appears as a dashed line with a "Page break" label and is removed with Backspace / Delete. Inside a table or list it is inserted after the container
- **Line spacing and indentation:** **↕ Spacing ▾** (line spacing 1.0 / 1.15 / 1.5 / 2.0, space before / after paragraph, first-line indent, reset to default), **⇤ ⇥** decrease / increase indent (in 36 pt steps; also for list items). Applies to all selected paragraphs (including paragraphs in table cells). Only explicitly set spacing and indents are written to the file; the document defaults are left alone
- **Formatting tools:** superscript (x²) and subscript (x₂), **Aa ▾** (UPPERCASE, lowercase, Capitalize Each Word, Sentence case; Turkish İ/ı handled correctly), **Tₓ** clear formatting, **🖌 Format painter** (pick up the format, then select text; Esc cancels)
- Undo / redo (alignment, spacing, indentation, image size and case changes are undone after the last typing operation; typing something resets this history)
- **Word counter:** the thin status bar at the bottom of the Word screen shows "Page ~N · K words · C characters" (with "· selected: k words, c characters" when text is selected); clicking it opens characters with / without spaces, paragraphs and the estimated page count. Words are counted Unicode-aware (`Intl.Segmenter`, Turkish); it updates about 300 ms after typing. The page count is an estimate ("~"). The zoom buttons are also on the right of the bar
- **Spell check:** in Word (body, header, footer) misspelled words are underlined in red; right-click shows suggestions, **Add to dictionary**, Cut / Copy / Paste (in a table cell these items are added at the top of the table menu). The **Spell check ▾** menu on the **View** tab: on / off and language (Turkish, English, both); the preference is stored in `ayarlar.json`. Spell check is off in Excel cells
  - The checker is Electron's built-in (Chromium) one. The English dictionary is downloaded on first use (offline, checking in that language does not work). On Windows, Turkish is checked by the operating system's own checker (the Turkish language pack must be installed); on that path only the **English** suggestion list is available, so no suggestions are shown for words with Turkish letters ("no suggestions"); you can teach a word with **Add to dictionary**
- **Auto-recovery:** if a document has unsaved changes, a recovery copy is written silently about 10 s after the first change and then at most every 60 s (the `kurtarma` folder, see below). The copy is deleted when the document is saved, when you return to the start screen, or when the window is closed (including "Don't save"). If the app crashes / is force-closed the copy remains; on the next launch the start screen shows an "N unsaved documents recovered" box: **Restore** opens the document (Word: text, images, page layout, header / footer; Excel: data, formulas, formatting, merges, notes…) as modified, with "(recovered)" in the title; saving overwrites the original file (Save as is asked if there is no path). **Delete** removes the copy. Copies older than 7 days are cleaned up on launch, and documents larger than 50 MB are not written. SQL Server passwords are **not** written to the recovery file

**Excel**
- Open .xlsx / .xls / .csv, save as .xlsx or .csv
- Typing in cells, formula bar
- **Formula calculation:** `=A1+B1`, `=TOPLA(A1:A5)` / `=SUM(A1:A5)`; function names can be written in Turkish or English (case-insensitive), with `;` or `,` as the separator. Results appear in the cell immediately (formula cells are blue), with error codes (#SAYI/0!, #AD?, #DÖNGÜ!, #YOK, #BAŞV! …). Supported functions (Turkish names; the English equivalents work too):
  - Math/statistics: TOPLA, ORTALAMA, MİN, MAK, SAY, BAĞ_DEĞ_DOLU_SAY, BOŞLUKSAY, ÇARPIM, YUVARLA, AŞAĞIYUVARLA, YUKARIYUVARLA, TAMSAYI, MUTLAK, KAREKÖK, KUVVET, MOD
  - Logic: EĞER, EĞERHATA, VE, YADA, DEĞİL; information: EBOŞSA, ESAYIYSA, EMETİNSE
  - Lookup and conditional: DÜŞEYARA, YATAYARA, İNDİS, KAÇINCI, ETOPLA, EĞERSAY, EĞERORTALAMA, ÇOKETOPLA, ÇOKEĞERSAY (criteria `">5"`, `"<=10"`, `"<>x"`, `"elma"`, wildcards `*` `?`; case-insensitive)
  - Text: UZUNLUK, BİRLEŞTİR, `&`, SOLDAN, SAĞDAN, PARÇAAL, BÜYÜKHARF, KÜÇÜKHARF (Turkish İ/ı correct), YAZIM.DÜZENİ, KIRP, BUL, MBUL, YERİNEKOY, METNEÇEVİR (`0`, `0,00`, `#.##0`, `%`, `gg.aa.yyyy`), SAYIYAÇEVİR
  - Date: BUGÜN, ŞİMDİ, TARİH, YIL, AY, GÜN, HAFTANINGÜNÜ. Dates are kept in the cell as `dd.mm.yyyy` text; `="01.03.2024"-"01.02.2024"` gives the difference in days, and `date+10` gives a new date
- **Cross-sheet references:** `=Sayfa2!A1`, `=TOPLA(Sayfa2!A1:A10)`, `='Sheet name'!B2`. When a sheet is renamed, references in formulas follow the new name; when a sheet is deleted, references to it become #BAŞV!. In the file, function names are converted to English and the separator to `,`
- **Formula suggestions:** while typing a function name after `=` in a cell or in the formula bar, matching functions are listed (Turkish name + short description); ↑/↓ navigate, **Tab / Enter** complete (`NAME(`), Esc closes. Inside the parentheses a parameter hint is shown (e.g. `DÜŞEYARA(aranan; tablo; sütun_no; [yaklaşık])`, with the current parameter in bold)
- **Σ ▾ (Totals):** adds a sum, average, count, min or max formula below the selected columns / to the right of the row (Alt+= for sum); when a selection is made, the live **Sum · Average · Count** is shown at the top right of the ribbon; the column menu has **Sum column**
- **Cell formatting:** font, point size, bold, light, italic, underline, text color, fill color, align left/center/right (Ctrl+B / I / U); **⌫ Format** clears it (including number format, borders, wrapping and vertical alignment; merges are left alone); formats are saved to .xlsx and read back
- **Number formats:** the **123 ▾** menu on the **Home** tab: General, Number, Thousands separator, Currency (₺ / $ / €), Percent, Short date (`19.12.2026`), Long date (`19 Aralık 2026 Cumartesi`), Text; **.0← / .00→** decrease / increase decimals. Ctrl+Shift+1 (number `#.##0,00`), Ctrl+Shift+4 (₺), Ctrl+Shift+5 (percent). Display uses the Turkish locale (`1.234,56`); the cell value does not change, and the raw value is shown when editing. Formats also apply to formula results. Typing `15` or `0,15` into a percent-formatted cell gives 15%, and typing `15%` into a General cell sets the value to 0.15 with a percent format. Excel format codes in the file (`#,##0.00 "₺"`, `[$€-407] #,##0.00`, `dd/mm/yyyy`, accounting, negatives in parentheses…) are read and displayed; unrecognized codes (time, scientific `0.00E+00`, conditional `[>100]`) display as General but are written back to the file unchanged. `dd.mm.yyyy` text in a date-formatted cell becomes a real Excel date on save
- **Borders:** **▢ ▾** (Borders): all borders, outside border, thick outside border, bottom / top / left / right, no border; written to and read from .xlsx per edge (thin / thick)
- **Wrap text, vertical alignment:** **↵ Wrap** wraps lines inside the cell (the row grows to fit the content unless a height was set manually); **⤒ ↕ ⤓** top / middle / bottom alignment. **Alt+Enter** inside a cell inserts a line break (the cell is wrapped automatically)
- **Merging cells:** **⧉ Merge ▾**: merge and center, merge, unmerge. Only the top-left value is kept (confirmation is asked if other cells have content). Clicking a merged cell or arriving with the arrow keys makes the top-left cell active, and the arrows jump out of the block; a selection that partly covers a merge expands to cover it fully. Inserting/deleting rows and columns shifts, grows or shrinks the merge; moving a row/column that would split a merge is refused. Paste and fill remove merges that intersect the target; merges inside the copied area are pasted
- **▦ ▾** (Table style): a colored table style for the selected range (or the filled block around the clicked cell): filled header row, banded data rows, borders
- **Fill handle:** drag the blue square at the bottom-right corner of the selection: number series (1, 2 → 3, 4 …), "Ürün 1 → Ürün 2", and formulas copied with shifted references; double-click fills down as far as the neighboring column
- **Quick copy:** Ctrl+D copies the cell above downward, Ctrl+R copies the cell on the left to the right; copy/paste carries formats and formulas (with relative references shifted); copying a single cell and pasting into a multi-cell selection fills all of it; the right-click menu has **Paste values only**, **Copy format / Paste format**
- Endless grid: rows and columns are added automatically as you scroll down / right
- Insert rows / columns: above, below, left, right, at the very start, at the very end (the **Row ▾ / Column ▾** menus on the **Insert** tab, or right-click)
- Delete or clear rows / columns, move them one step up/down or left/right
- Move columns and rows by dragging their headers (a blue line shows the target)
- Column width / row height: drag the header edge, double-click to fit/reset, or enter pixels from the menu; sizes are saved to .xlsx
- Multi-selection: drag, Shift+click, Shift+arrow; clicking a header selects the whole row/column; Delete clears the selection, Ctrl+C / Ctrl+X copy/cut
- Multiple sheets: add, rename, delete
- Move between cells with Enter / Tab / arrow keys
- Paste multi-cell data copied from Excel
- **Undo / redo:** the ↶ ↷ buttons at the top left, Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) or the Edit menu; the last 60 operations are undone, including cell edits, deletes, paste, fill, formatting, inserting/deleting/moving rows and columns, width/height, adding/deleting/renaming sheets and find-replace (continuing to type in the same cell is one step)

**Hiding rows/columns, sort and filter, freeze, conditional formatting (Excel)**
- **Hide / show:** **Hide / Show ▾** on the **View** tab, the Row ▾ and Column ▾ menus, and *Hide*, *Show* (reveals hidden ones inside the selection) and *Show all* in the header right-click menu. A double line appears on the header boundary where something is hidden; arrows, Tab and Enter skip hidden rows/columns. Copying includes hidden rows. Hidden rows/columns (and their size) are read from and written to `.xlsx`.
- **Sort:** the *Sort / Filter ▾* menu on the **Data** tab, the Data menu, or the filter panel. A→Z / Z→A by the column of the active cell; with a single cell selected the filled block around it is sorted, with a multi-cell selection the selection is sorted. Whether the first row is a header is guessed automatically and can be changed with *First row is header* in the menu. Order: numbers, text (Turkish, case-insensitive), blanks always last; `dd.mm.yyyy` text counts as a date; formulas are sorted by their result. Formats move with the row, and relative references in formulas shift with the row. A range containing merged cells is not sorted. It is a single undo step.
- **Filter:** Ctrl+Shift+L or toggle from the menu; a ▾ button appears in the header cells. The panel has sort, a search box, the value list (Select all, Blank), OK / Cancel and *Clear filter*; the button of a filtered column is blue, row numbers turn blue, and "M of N records found" is shown at the top right of the ribbon. The filter is kept separate from manually hidden rows. It is not re-applied automatically when data changes (*Reapply*). A filter cannot be turned on for a range containing merged cells.
- **Freeze:** the *Freeze ▾* menu on the **View** tab and the View menu: Top row, First column, Freeze panes (above and left of the active cell), Unfreeze. The frozen pane stays in place through zoom, column width changes and redraws; there is a dark line on the boundary. Panes are not frozen if the pane is too large to fit on screen or if the boundary would cut a merged cell.
- **Conditional formatting:** the *▨ Conditional ▾* menu on the **Home** tab: greater than / less than / between / equal to / not equal to / greater or equal / less or equal, text contains, duplicate / unique values, blank / non-blank, top / bottom N, 2- and 3-color scales. Each preset opens a small dialog (value, ready-made format or custom colors). *Manage rules* gives the list, ordering (top has priority) and deletion; *Clear from selection / sheet*. Rules are drawn from the calculated value, the cell's own format is not changed, and they refresh when the value changes.

**Dropdown lists / data validation (Excel)**
- **Dropdown lists** are defined on cells as in Excel: **☑ Dropdown list** on the **Data** tab, **⟳ Data ▾ > Dropdown list (data validation)…**, right-clicking the cell, or **Data** in the top menu. Values are typed by hand (`Evet; Hayır; Belki`) or taken from a cell range (`A1:A20`, `Sayfa2!A1:A20`; blank cells are skipped, duplicates are shown once, and the result of formula cells is used)
- When a cell with a list is selected, a **▾** button appears on its right; clicking it or pressing **Alt+↓** opens the list, and arrow keys / a letter / Enter select. Cells with a list have a small blue mark in the bottom-right corner
- With **Block values outside the list** on, a typed value that is not in the list is reverted when leaving the cell (case-insensitive); **Allow blank** is Excel's "Ignore blank" option
- Lists defined in Excel are read from the file and written back as `dataValidation` on save; Excel's other validation types (number, date, custom) are not shown but are preserved in the file. The list range shifts with row/column insert-delete; it is covered by undo / redo

**Cell notes and sheet tabs (Excel)**
- **Cell notes:** right-click a cell > **Add note / Edit note**, the **💬 Note** button on the **Insert** tab (shortcut **Shift+F2**), and **Delete note**. A cell with a note has a red triangle in its top-right corner; a yellow note box opens on hover or while the cell is selected. Editing happens in a small box: Ctrl+Enter or clicking outside saves, Esc cancels, empty text deletes the note. The note is copied / cut with the cell (internal clipboard) and shifts with row/column insert-delete-move and sorting; "paste values only", the fill handle and Delete (clear contents) do not affect it. Merging discards the notes of the covered cells. Covered by undo / redo. Notes are read from the file (rich-text notes are reduced to plain text) and written as plain text; the Find bar does not search notes
- **Tab operations:** right-click a tab: Rename (double-click does the same), Duplicate (`Name (2)`; all formats, merges, notes, filter, freeze, conditional formatting and dropdown lists are copied; SQL queries are not copied, the data stays as values), Move left / right, Tab color, Hide / Show, Delete. Tabs can also be reordered by dragging; the tab bar scrolls horizontally when there are many sheets. **Ctrl+PageDown / Ctrl+PageUp** go to the next / previous (visible) sheet. The tab color appears as a colored strip under the tab. All of it is covered by undo / redo; the **📄 Sheet ▾** menu on the **Insert** tab offers new sheet, rename, duplicate and delete

**SQL Server data (Excel)**
- Files created in Excel with **Data > From SQL Server** (including Power Query) or the older **Get External Data** can be opened; the connections in the file (`xl/connections.xml`), query tables and Power Query (DataMashup) definitions are read. Query ranges are shown in light blue in the grid, with a blue underline on the header row
- The **⟳ Data ▾** menu on the **Data** tab (or **Data** in the top menu): **Refresh all** (Ctrl+Alt+F5), refresh a single query (Alt+F5 or right-click a cell), **New SQL Server query…**, **Manage queries and connections…**
- A refresh runs the query on the server, clears the old range and writes the result starting at the same place (including the header row; the row count may change); it can be undone (Ctrl+Z)
- **New query:** server, database, authentication (Windows or SQL Server user), an SQL command or a table/view selection (**List** fetches the tables on the server), target sheet and cell, **Test connection**; if **Refresh automatically when the file is opened** is selected, the file is refreshed from the server on every open
- No extra driver is needed for Windows authentication (it uses .NET `System.Data.SqlClient` on Windows and, like Excel, connects as the signed-in user). When connecting with a SQL Server user, the password is asked every session; it is written to the file only if **Store password in file** is checked
- On save, connections and query tables are written back to the .xlsx (Excel table + `queryTable` + `connections.xml`); the file can also be opened in Excel and refreshed with **Data > Refresh All**. Power Query connections are converted to a classic OLE DB (SQLOLEDB) connection

**Both editors**
- **Find / Replace:** Ctrl+F opens the search bar (the selected text or active cell is filled in automatically); while typing, matches are highlighted in yellow and the current one in orange, and a counter shows "3 / 12". Enter / F3 next, Shift+Enter / Shift+F3 previous, **Aa** case sensitivity (Turkish İ/ı handled correctly), Esc closes and goes to the match. Ctrl+H opens the replace row: **Replace** changes the current match, **Replace all** changes all of them (undone with Ctrl+Z in Word). In Excel it searches cell values and formula results; the **All sheets** box also looks at the other sheets
- **Print / export to PDF:** **File ▾** menu > **Print…** (Ctrl+P, system print dialog) and **Export as PDF…** (save dialog; the default name is the document name). On-screen elements (ribbon, formula bar, tabs, gridlines, selection highlights…) are not printed; zoom does not affect the printout
  - **Word:** paper size and margins come from the document's page layout (including landscape / A5 / Letter); manual page breaks start a new page; table rows and images are not split across pages. The header / footer repeats on every page, and page number and total page fields print with the real page numbers. In PDF the header / footer is carried over with full formatting (alignment, bold / italic, size, color, images); in the system print dialog only plain text + page number is printed (in margin boxes, unformatted)
  - **Excel:** a small **Print options** dialog opens first: page orientation, "fit to one page wide" and cell gridlines. The **used range** of the active sheet is printed (without column letters / row numbers); hidden and filtered-out rows / columns are skipped, and cell formats, borders, fills, merges, number formats and conditional formats are kept. With fitting off, a wide table is split into column groups by page width (down first, then across, like Excel). The sheet name and "Page X / Y" are printed at the bottom of each page. Paper is A4
- Zoom: the − / % / + buttons on the **View** tab, Ctrl+mouse wheel, Ctrl++ / Ctrl+− / Ctrl+0

## Shortcuts

On macOS, use Cmd instead of Ctrl.

| Shortcut | Action |
|---|---|
| Ctrl+O | Open file |
| Ctrl+S | Save |
| Ctrl+P | Print (PDF export is also in the File ▾ menu) |
| Ctrl+Shift+S | Save as |
| Ctrl+N | New Word document |
| Ctrl+Shift+N | New Excel workbook |
| Ctrl+B / I / U | Bold / Italic / Underline |
| Ctrl+F / Ctrl+H | Find / Find and replace |
| F3 / Shift+F3 | Next / previous match |
| Ctrl+Z / Ctrl+Y | Undo / redo (↶ ↷ at the top left) |
| Ctrl+D / Ctrl+R | Fill down / right (Excel) |
| Alt+F5 / Ctrl+Alt+F5 | Refresh the selected query / all SQL queries (Excel) |
| Alt+= | AutoSum (Excel) |
| Alt+↓ | Open the cell's dropdown list (Excel) |
| Shift+F2 | Add / edit cell note (Excel) |
| Ctrl+PageDown / Ctrl+PageUp | Next / previous sheet (Excel) |
| Ctrl+Shift+L | Toggle filter (Excel) |
| Alt+Enter | Line break inside a cell (Excel) |
| Ctrl+Shift+1 / 4 / 5 | Number / currency (₺) / percent format (Excel) |
| F2 / double-click | Edit a formula cell (Excel) |
| ↑ ↓ / Tab / Enter / Esc | While formula suggestions are open: navigate / complete / complete / close (Excel) |
| Tab | Next cell in a table (Word) |
| Ctrl+K | Insert / edit link (Word) |
| Ctrl+Enter | Page break (Word) |
| Ctrl+Shift+= | Superscript (Word; subscript has no shortcut, Ctrl+= zooms in) |
| Ctrl+click | Open link (Word) |
| Ctrl++ / Ctrl+− / Ctrl+0 | Zoom in / out / reset (Ctrl+wheel also works) |
| Shift+arrow / Shift+click | Multi-cell selection (Excel) |
| Right-click | Row / column / cell menu (Excel) |

## Limitations

macOS: the Mac build is experimental. It is built automatically and has not been tested on a real Mac. SQL Server queries need PowerShell (`pwsh`) installed and may not work there. The helper scripts (`*.bat`, `kayit.ps1`) are Windows-only.

Print / PDF: Excel prints only the active sheet, paper is A4, and there is no print area or repeated row / column headers; long text overflowing a cell is not spread into the neighboring empty cell as in Excel, it is clipped. In Word, an image taller than the page is not fitted to the page. The system print dialog (Ctrl+P) could not be verified by automated tests: the same page layout and margin boxes as the generated PDF were tried, but the dialog itself should be tried by hand. Spell check: the Turkish dictionary belongs to the operating system (on Windows, without the Turkish language pack, the Chromium dictionary is downloaded), and no Turkish suggestions are produced; the dictionary cannot be downloaded offline. Auto-recovery: in a recovered Excel document, the passwords of SQL connections marked "store password in file" are not in the copy, so if the recovered document is saved the password is asked again and is not written to the file (it has to be re-entered and saved).

It is a simple editor: in Word, nested tables, sections (only the page layout of the last section is read / written), different headers / footers for the first page and for even pages (not read; a warning is shown on open), images, hyperlinks and tables in headers / footers, multi-column page layout and real pagination (content flows as one long page; the page count is an estimate) are not supported; Find / Replace does not search headers and footers; margins are not rotated when switching to landscape; table width is limited to the page content width, and rows using `gridBefore` / `gridAfter` and table alignments other than left are ignored; images have no cropping, rotation, text wrapping (floating placement) or alt text, and remote (http) images are not embedded when pasted; `.emf` / `.wmf` / `.svg` images are skipped on open; field-code links (`HYPERLINK` field) and in-document links become plain text; nested list levels collapse to one level; line spacing / indentation is read only from values written explicitly in the document (values coming from styles are ignored). This Word output has not been verified by opening it in Microsoft Word (Word is not installed on the development machine); the XML of the written .docx and a read-write round trip with the `docx` library were tested. Excel has no charts; time, scientific notation and conditional sections of number formats are not displayed (their codes are preserved in the file), and because dates are kept in the cell as `dd.mm.yyyy` text, date formats apply only to such text and to date serial numbers; month/day names are shown in Turkish and may change with the language setting when opened in Excel. In a wrapped cell, if the manually set row height is smaller than the content, the row still grows to fit the content; the border color is a fixed gray (no color choice); the fill handle does not replicate merges. Formula support is limited to the functions above (unrecognized functions show #AD?, but are preserved in the file and calculated in Excel). Number literals in formulas use a dot as the decimal separator (`1.5`; the comma separates arguments); `METNEÇEVİR` (TEXT) format codes are written for the Turkish locale and may give different results when opened in Excel depending on the language setting; date functions only recognize `dd.mm.yyyy` (and `yyyy-mm-dd`) text and ignore the time part; whole column/row references (`A:A`), named ranges and array formulas are not available. "Light" text is written to the file only for fonts that have a Light face (Calibri, Segoe UI). Cell formats are not saved in the .xls and .csv formats (merges are written to .xls, not to .csv).

SQL Server: only SQL Server connections are supported (OLAP cubes, text/web sources and ODBC DSN names are not resolved; for files with a DSN the server name is entered by hand). From Power Query queries, only a `Sql.Database(...)` source with `Query="..."` or `Schema/Item` navigation can be extracted; transformations (filter, merge, etc.) are not carried over, and the command is edited by hand if needed. The query result is cut off at the grid limit (5000 rows × 256 columns). Connections are not written when saving as .xls / .csv. The query range shifts with row/column insert-delete but is not updated when moving by drag.

Dropdown lists: only list-type validation can be edited; lists sourced from a named range or a formula (`=INDIRECT(...)`) and Excel's input message / error message texts are not edited (they are preserved in the file). A hand-typed list can be at most 255 characters (Excel's limit); longer lists must be written into a range. The list range is not replicated by copy-paste or the fill handle, and is not updated when moving rows/columns by drag. Lists are not written when saving as .xls / .csv.

Hiding, filter, freeze, conditional formatting: filter criteria (the selected values) are not written to the file; only the filter range and the hidden rows are written, so when the file is reopened the hidden rows remain without filter criteria. Only the value-list filter exists (no text/number/date filters, no filter by color). Copying in a filtered range includes hidden rows. The filter range and conditional formatting ranges shift with row/column insert-delete but stay in place when moving by drag. Duplicate/unique rules are written to the file as "Formula" type rules in Excel (with the same result); data bars, icon sets and unrecognized rules are not drawn but are preserved in the file unchanged. Blank cells do not match "cell value" rules (unlike Excel). The number of frozen rows/columns does not shift when rows/columns are inserted (like Excel). None of these are written when saving as .xls / .csv. These features have not been verified with Excel (Excel is not installed on the development machine); the file structure was tested with a read-write round trip using ExcelJS.

Cell notes and tabs: the note box is plain text (text formatting, box size and position are not written to the file; in Excel it opens with the default box size). The Find bar and Replace do not search inside notes. Cells with notes that have no cell element (`<c>`) in the file (an ExcelJS limitation) may not be read; when writing, Yazgaç writes valueless cells with notes together with the element. Moving rows/columns by drag, sorting and insert-delete shift the note; however, merging does not move the note to the anchor. "Very hidden" (`veryHidden`) sheets in the file stay hidden and cannot be shown from the menu (they are preserved on save); hidden sheets are not searched by Find. Tab color only reads plain RGB colors (tabs with theme colors appear colorless and the color is not saved). Notes, tab colors and hidden-sheet state are not written when saving as .xls / .csv. These features have not been verified with Excel (Excel is not installed on the development machine); they were tested with a read-write round trip using ExcelJS.

## Files

- `main.js` – Electron main process, menu, file dialogs, opening files from the command line / by double-click (single instance, multiple windows), print / PDF, spell check setting, auto-recovery files
- `office.js` – Word/Excel read-write logic (`exceljs` for .xlsx, `xlsx` for .xls/.csv, `docx` + raw XML reading for .docx)
- `veri-baglanti.js` – reads SQL Server connections, query tables and Power Query definitions inside the .xlsx; writes them back on save
- `sql.js`, `sql-sorgu.ps1` – run SQL Server queries with .NET SqlClient on Windows (through PowerShell)
- `renderer.js` – the interface (Word and Excel editors)
- `isitma.js` – background warm-up process: on launch it preloads the heavy libraries (`exceljs`, `xlsx`, `mammoth`, `docx`) into the disk cache and then exits by itself (to speed up startup)
- `index.html`, `style.css` – interface structure and appearance (print view through `@media print` rules)
- `build/` – app icon (source icon-kaynak.png, generated icon.png and icon.ico), start screen logo (logo.jpg), icon generator script (make-icon.js) and the installer script (installer.nsh)
- `.github/workflows/mac.yml` – builds the macOS packages and attaches them to the release
- `kisayol-olustur.bat` – creates the desktop shortcut
- `kayit.ps1`, `kayit-ekle.bat`, `kayit-kaldir.bat` – add / remove the Windows registration (Installed apps, Default apps, Open with) when running from source
- `build/baslatici.cs` – source of the `Yazgac.exe` launcher (compiled during registration; the exe is not added to git)
- `ornekler/` – sample documents created for testing

## User data

The app writes only to Electron's user data folder (Electron `userData`; `%APPDATA%\yazgac` in development); it does not write to the project / installation folder:

- `ayarlar.json` – spell check preference (on / off, languages)
- `kurtarma\<session-id>.json` – auto-recovery copies of unsaved documents (first line metadata, second line document data)
- Words added to the dictionary and downloaded spelling dictionaries (`Dictionaries`) are kept by Chromium in the same folder

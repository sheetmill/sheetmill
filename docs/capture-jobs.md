# Excel capture jobs: the job format (version 1)

Some of the expected results in the sheetmill packages are captured from Microsoft Excel by a
**job**: a manifest that lists, in order, every operation done to Excel, beside the workbooks it
opens. A job is data, not code: each operation is a fixed call into Excel with checked arguments, on
files inside the job's own folder, so it cannot run a macro, reach the network or name a path
outside that folder. The exception is `press_keys` (and, within one cell, `type_keys`): it sends
keys as a person would press them. The checks below allow only a fixed list of keys, so the
shortcuts to Excel's macro dialog and editor can't be sent, and they refuse outside paths in dialogs
and functions that reach outside; but a key sequence can still reach parts of Excel that do those
things, such as the ribbon and Backstage. A job that uses `press_keys` is only as safe as its keys:
read them before running one. The manifest committed beside a capture is the complete record of what
was done to Excel to produce it, so anyone can read it and repeat it by hand in Excel, or with a
driver of their own, and compare what they get.

The program that runs jobs and drives Excel, the runner, is not published. This page and the
manifests committed beside each capture are the record of what it does: every operation it can
perform is described here, and a manifest can ask for nothing else.

This page describes the format: the job folder, the manifest, each operation and its effect in
Excel's terms, the result files, and the facts recorded about the machine a job ran on.

## The job folder

```
<job_id>/
  job.json      the manifest
  files/        the input workbooks, text files and pictures, named in the manifest
```

`job_id` is `<package>-<yyyymmdd>-<hhmmss>-<label>` (lowercase letters, digits and hyphens). Input
files are workbooks and text files (`.xlsx`, `.xltx`, `.csv`, `.tsv` or `.txt`) and pictures
(`.png`, `.jpg`, `.jpeg`, `.gif`, `.bmp`, `.tif`, `.tiff`, `.emf`, `.wmf`, `.webp` or `.svg`, for
`add_picture` and `press_keys`' `input_path`), at most 2,000 files and 2 GiB, with plain names
(letters, digits, `. _ - [ ] '`; no path separators, no reserved device names). Inputs are generated
by the package's own code, which is committed beside the manifest; regenerating them gives the same
files.

**Inputs a job may not carry**, so that what Excel does cannot depend on anything but the files:
macro workbooks (`.xlsm`, `.xls`, or any package holding a VBA project), packages with external
links, data connections, query tables or embedded objects, formulas that reach outside the machine
or run code (`WEBSERVICE`, `IMAGE`, `RTD`, `CALL`, `REGISTER`, `EXEC`, `STOCKHISTORY`, `PY`),
references to other workbooks, and DDE forms (a `|` outside a string literal in a formula, in
workbooks and in text files alike). A job that carries any of these is `rejected` before Excel
starts. The formulas a manifest carries itself (`write`'s formulas, `defined_name`'s `refers_to`,
and any text `set_text`, `paste_text`, `type_keys` or `press_keys` enters that Excel could read as a
formula, a paste in `type_keys` as part of its cell's text) are checked the same way. A text to
paste (`paste_text`'s, `write`'s `paste_text` lines, or a paste in `press_keys`) rejects the job
when one of those functions appears anywhere in it, and each of its fields (as tabs and line breaks
split it, quotes taken off) that Excel could read as a formula is checked. Excel opens every file
with macros disabled and with links not updated. A picture rejects the job when its first bytes are
not its format's signature. An SVG rejects it when it is not well-formed XML (UTF-8, or UTF-16 with
a byte order mark) of at most 20 MiB with an `svg` root, and also when it holds a DTD or an entity,
an `xml-stylesheet` instruction, a `script` or `foreignObject` element, an `href` (in any namespace)
other than `#id` or a PNG, JPEG, GIF or WebP held in it as `data:`, a `url(...)` other than those,
or `@import`. `press_keys` types the path of a file only through `input_path`, which names one of
the job's input files; see `press_keys`.

## The manifest (`job.json`)

```json
{
  "schema": 1,
  "job_id": "xlrecalc-20260101-120000-example",
  "package": "xlrecalc",
  "purpose": "example: open a workbook and save a copy",
  "requires": {"excel_build_min": {"windows": "16.0.19000.0"}},
  "limits": {"job_seconds": 3600, "step_seconds": 600},
  "audit": false,
  "workbooks": [
    {"file": "example.xlsx", "steps": [
      {"op": "open"},
      {"op": "save_as", "name": "example.copy.xlsx", "format": "xlsx"}
    ]}
  ]
}
```

| field | meaning |
|---|---|
| `schema` | the format version: 1 |
| `job_id`, `package`, `purpose` | names; `purpose` is one line of plain text |
| `requires` | optional: `excel_build_min`, the minimum Excel build per platform, as an object with a `windows` entry, a `macos` entry or both (such as `{"windows": "16.0.19000.0", "macos": "16.115"}`), keyed by the names a capture's header gives the operating systems (any other key, or a plain string, makes the job `rejected`; see "Which machine can run a job"); and `edition`, one of `Microsoft 365`, `Office 2024`, `Office LTSC 2024`, `Office 2021`, `Office LTSC 2021` and `Office 2019` (the job is refused on any other edition, and on a machine whose edition is not known) |
| `limits` | `job_seconds` (default 3,600) and `step_seconds` (default 600); a step past its limit is a hang, recorded and never retried |
| `workbooks` | run in order; each opens one file (or makes a new workbook) and runs its steps; every workbook is closed **without saving** at the end of its steps |
| `on_refused_open` | `record` (default: note the refusal, go on) or `stop` |
| `control` | optional: a workbook opened before and after the others; a file's open or refusal counts only between two controls that opened |
| `needs_person` | `true` when a step waits for a person (below) |
| `audit` | `true` for the stricter settling check of window captures (below) |

A cell range is written as in Excel, with an optional sheet: `Sheet1!A1:C40`, `'My sheet'!B2`;
columns `A:C`, rows `1:3`. Every step may carry an `id` (it names the step's result) and
`seconds` (its own time limit).

## Operations

Excel is started fresh for each job, with macros disabled and alerts off, and quit at the end. In
the table, the Excel terms are those of Excel's object model on Windows (VBA); a note marked
"Mac:" says how Excel for Mac does the same through AppleScript where the two differ.

| op | arguments | what is done in Excel | result |
|---|---|---|---|
| `open` | `alerts`: true turns Excel's alerts (`DisplayAlerts`) on for this open only (default false); `via`: `com` (the default: through Excel's object model) or `shell`; `repair`: `refuse` or `person`; `message` and `expect` for the person forms, as for `person` | `Workbooks.Open` with links not updated. `via: shell` opens the file as a double-click does; `repair: person` lets a person answer Excel's repair dialog | the workbook's name, or **refused** when the open fails |
| `open_text` | `data_type`: `fixed_width` or `delimited`; `field_info`: for fixed width (where it is required), `[start, type]` pairs, the start counted in characters from 0; for delimited, `[column, type]` pairs, columns counted from 1; types `general`, `text`, `MDY`, `DMY`, `YMD`, `MYD`, `DYM`, `YDM`, `skip`, `EMD`; `origin`: `mac`, `windows`, `dos` or a code page number (65001 for UTF-8); `start_row`; for delimited, `delimiter`: `tab` (the default), `comma`, `semicolon`, `space` or one other character | `Workbooks.OpenText` with `DataType`, `FieldInfo` (the types as `XlColumnDataType` numbers), `Origin`, `StartRow` and the delimiter switches; an argument the step does not give is not passed, so it keeps Excel's default (Mac: `open text file`, with `data type`, `field info` and `origin`). Only as a workbook's first step, on a `.txt`, `.csv` or `.tsv` file; delimited text that needs column types is given a `.txt` name | the workbook's name, or **refused**, as for `open` |
| `new_workbook` | none | `Workbooks.Add` | the workbook's name |
| `app` | `get`: `version`, `build`, `build_number`, `standard_font`, `standard_font_size`, `calculation`, `user_name` | reads Excel's application settings (`user_name`: `Application.UserName`, the user name in Excel's options): `build` is the full build, as in the header's `excel.build` (such as `16.0.19000.20000`; on Windows read from Office's installation, since the object model gives only the version and the build number), `build_number` is `Application.Build` (such as `19000`; Excel for Mac has none, and a job asking for it there is `rejected`) | the values |
| `workbook` | `get`: `date1904`, `saved`, `author`, `last_author`; `set`: `date1904`, `saved` | the workbook's date system and saved flag (`Date1904`, `Saved`); its built-in `Author` and `Last author` document properties (`BuiltinDocumentProperties`), read only | the values |
| `calculate` | `kind`: `normal`, `full`, `rebuild` | `Calculate`, `CalculateFull`, `CalculateFullRebuild` (Mac: `calculate`, `calculate full`, `calculate full rebuild`) | none |
| `write` | `range` and one of `values` (rows of values), `formulas`, `formulas2` (rows of formula text), `paste_text` (lines without line breaks, checked as a text to paste is: "Inputs a job may not carry") | sets `Value2`, `Formula` or `Formula2` (the dynamic-array form); `paste_text` puts the lines on the clipboard, one after another, and pastes them with `Worksheet.Paste` at the range's first cell. It differs from the `paste_text` operation, which pastes any text into the selected cell and reads back every cell the text could fill | per cell, whether it took; for `paste_text`, each line's cell in the range's first column, with its `formula2` and `ok`, or `unchanged` when the paste left it as it was |
| `read` | `range`, `props` from `text`, `value2`, `formula`, `formula2`, `number_format`, `number_format_local`, `column_width`, `row_height`, `width`, `height`, `left`, `top` | reads each property; `text` is what the cell displays at its current width (`Range.Text`, one cell at a time) | a grid per property (values typed, below) |
| `read_format` | `range`; `props` from `font.name`, `font.size`, `font.bold`, `font.italic`, `font.underline`, `font.strikethrough`, `font.superscript`, `font.subscript`, `font.color`, `font.color_index`, `font.theme_color`, `font.tint`, `interior.color`, `interior.color_index`, `interior.theme_color`, `interior.tint`, `interior.pattern`, `interior.pattern_color`, `interior.pattern_color_index`, `borders.<edge>.<line_style, weight, color, color_index, theme_color or tint>` (edges `left`, `top`, `bottom`, `right`, `diagonal_down`, `diagonal_up`), `align.horizontal`, `align.vertical`, `align.wrap`, `align.orientation`, `align.indent`, `align.shrink`, `locked`, `formula_hidden`; `display` | reads the cell's own format, or with `display: true` the format Excel displays (number-format colors, conditional formats, table styles: `DisplayFormat`), every font style and border included (Mac: `display format`) | per cell, each property or its error, as the object model gives it: `true` or `false` for bold, italic, strikethrough, superscript, subscript, wrap, shrink, locked and formula hidden; colors as `r + 256 g + 65536 b`, color indexes and theme colors as numbers, tints from -1 to 1; underline, pattern, line style, weight and alignment as Excel's constants (`XlUnderlineStyle`, `XlPattern`, `XlLineStyle`, `XlBorderWeight`, `XlHAlign` and `XlVAlign`: line style 1 is continuous, weight 2 thin) |
| `copy_text` | `range`; `format`: `text` (the default) or `csv` | copies the range (`Range.Copy`) and reads what Excel puts on the clipboard: its plain text, or its `Csv` format, read in the machine's ANSI code page. The clipboard's text is put back when the job ends | the clipboard's formats (each one's id and name), and the text in the format asked for, with the code page it was read in (`encoding`) for `csv` |
| `set_text` | `range` (one cell); `text`: rows of texts, assigned from that cell | sets each cell's `Formula2` to the text: the object model's assignment, not typing, so a formula is kept as written (a range formula is not given `@`); function names and separators are English | per cell `formula2`, `value2` (typed, below), `number_format` and `prefix` (`PrefixCharacter`), and `status`: `ok`, or **refused** with Excel's error when it does not accept the text |
| `paste_text` | `range` (one cell); `text`, with tabs and line breaks (at most 262,144 characters, and an area of at most 10,000 cells) | puts the text on the clipboard, selects the cell and pastes outside edit mode (`Worksheet.Paste`), unlike `write`'s `paste_text` argument, which pastes lines into one column at the range's first cell; Excel decides how the text is split into cells. The clipboard's text is put back when the job ends | `landed` (the range Excel selected after the paste) and every cell the text could fill (as many rows as it has lines, as many columns as its line with the most tabs), each with the fields `set_text` gives |
| `type_keys` | `range` (one cell, selected first); `text`: a list of typed strings (no tab or line break), keys (`{"key": "enter"}`, `{"key": "tab"}`, `{"key": "alt_enter"}`, `{"key": "f2"}`) and pastes in edit mode (`{"paste": "..."}`, put on the clipboard and pasted with Ctrl+V), ending with Enter or Tab; `alerts`: `true` to turn Excel's alerts (`DisplayAlerts`) on for the step (they are off for a job), so that Excel shows its prompts about an entry, as `open`'s `alerts` does for opening | real keystrokes into Excel's window, as a person types them. Before each key, Excel's window must be in the foreground with no dialog of Excel's already open; otherwise typing stops with an error and the step's status is `error`. A dialog that an entry opens is different: after each Enter or Tab, each dialog Excel opens about the entry is pictured, read and declined as a person backs out, by No when its buttons are Yes and No, otherwise with Escape, nothing more is typed, and the step's status stays `ok` (with `accepted` false, its `dialogs` and `stopped_after_dialog`); a dialog that does not close stops the job, whose status is then `dialog`. When no dialog opens and Excel is still editing the cell 2 s later, Escape is pressed to leave the cell as it was, and nothing more is typed. Office's untitled windows of the tool-window and dialog classes (`Net UI Tool Window`, `NUIDialog`) that leave Excel's window enabled, such as its tips and callouts, are not dialogs: they are recorded in `result.json`'s `excel_tips` and typing goes on. Excel's AutoComplete, Formula AutoComplete and function ScreenTips (`EnableAutoComplete`, `DisplayFormulaAutoComplete`, `DisplayFunctionToolTips`) are off for a job that types or presses keys, and put back after. Windows only | per cell of the block from the start cell (a row per Enter, a column per Tab) the fields `set_text` gives; `accepted` (false when an entry was not stored); `not_accepted` when Excel kept editing an entry (`after_item`, the index of the Enter or Tab; `escapes`; `edit_mode_after_escape`); `dialogs` for each dialog (its `title`, `texts`, `buttons`, `default_button` and `focused_button` where Windows reports them, `picture`, `dismissed_by`: `no`, `escape` or none, `escapes`, and `after_item`; for the last dialog also `edit_mode_after_dialog`, whether Excel was still editing the cell after it closed), with `stopped_after_dialog`; `alerts`; and the `MoveAfterReturnDirection` and AutoComplete settings in force |
| `press_keys` | `keys`: a list of at most 500 items: typed texts (no tab or line break), keys (`{"key": ...}`: `enter`, `tab`, `shift_tab`, `escape`, `space`, `up`, `down`, `left`, `right`, `home`, `end`, `page_up`, `page_down`, `delete`, `backspace`, `f2`, `f6`, `shift_f10`, `alt` alone for the ribbon's key tips, `alt_enter`, `menu`), chords (`{"chord": ["ctrl", "c"]}`: modifiers `ctrl`, `shift`, `alt`, then a letter, digit or named key), waits (`{"wait": seconds}`, up to 5 each and 60 in all), pastes (`{"paste": "..."}`) and input paths (`{"input_path": "<name>"}`: the full path, on the machine, of one of the job's input files, typed); optional `sheet` (activated first) and `select` (a range selected first) | real keystrokes into Excel's window, its dialogs and menus included, as a person presses them: before every key the desktop must be unlocked and the foreground window one of Excel's own. Before every key, the runner also classifies the foreground window as one of three kinds: Excel's main window, a file dialog of Excel's (a `#32770` window holding a shell view, a file name box or a folder tree), or another window of Excel's. In a file dialog only `input_path` items, Enter and Escape are sent; an `input_path` item is typed only into a file dialog; and a text typed or pasted into another dialog may not hold a drive, network or URL form (`X:\`, `X:/`, two slashes or backslashes, `file:`). Text typed into a cell is checked as cell text only. A key these rules do not allow stops the step: nothing more is sent, the dialog is recorded in `press_keys_left_open` and backed out of with Escape, and the step fails. Key tips still showing at the end (a menu reached by key tips and not finished) are closed with Escape and recorded in `key_tips_left_open`, and the step fails. Each window of Excel's that opens is pictured and recorded in `result.json`'s `typing_windows`; the ribbon's key tips are counted (`key_tips_seen`), not pictured. A dialog still open at the end is recorded in `press_keys_left_open` and backed out of with Escape, and the step fails; so does a cell left in edit mode. The clipboard's text is put back when the job ends; Excel's settings and Office's tips are as for `type_keys`. Windows only | `windows` (each one's `title`, `class`, `picture`, `screen_picture` and whether it was `modal`), and `active_workbook`, `active_sheet` and `selection` after (when the selection is not a range, `selection` is null and `selected_object` gives its `type` and `name`) |
| `set_size` | `columns` with `width` (Excel's character units) or `rows` with `height` (points) | sets column widths or row heights | the sizes Excel reports back |
| `autofit` | `columns` or `rows` (one of them) | `AutoFit` on whole columns or whole rows | the widths after, or the heights after (`heights`) |
| `hide` | `columns` (such as `Sheet1!C:E`) or `rows` (such as `Sheet1!5:7`); `hidden`: `true` hides, `false` shows | sets `EntireColumn.Hidden` or `EntireRow.Hidden` | `Hidden` read back, `null` when Excel reports a mix |
| `insert` | `range` (cells such as `Sheet1!C7:H7`, whole rows such as `Sheet1!7:7`, or whole columns such as `Sheet1!C:C`); `shift`: `down` or `right`, required unless the range is whole rows or columns (then ignored) | `Range.Insert` with `xlShiftDown` or `xlShiftToRight` (Mac: `insert into range`, with its `shift` parameter `shift down` or `shift to right`) | none, or **refused** (below) |
| `delete` | as for `insert`, with `shift`: `up` or `left` | `Range.Delete` with `xlShiftUp` or `xlShiftToLeft` (Mac: `delete range`, with its `shift` parameter `shift up` or `shift to left`) | none, or **refused** |
| `rename_sheet` | `sheet`; `name`, any text up to 255 characters (Excel decides which names it accepts) | sets `Worksheet.Name` (Mac: `set name of worksheet`) | the name Excel kept, or **refused** |
| `delete_sheet` | `sheet` | `Worksheet.Delete`; alerts are off (`DisplayAlerts`), so no confirmation is asked (Mac: `delete worksheet`) | none, or **refused** |
| `add_sheet` | `name`; `before` or `after` (a sheet's name; with neither, `Worksheets.Add` puts the sheet before the active one) | `Worksheets.Add` with `Before` or `After`, then the new sheet's `Name`; a name Excel does not accept is **refused**, and the sheet added for it is deleted again | the worksheets' names in order, or **refused** |
| `move_sheet` | `sheet`; `before` or `after` | `Worksheet.Move` with `Before` or `After` | the worksheets' names in order, or **refused** |
| `copy_range` | `range`; `destination`, a top-left cell or a range, on any sheet of the workbook | `Range.Copy` with the destination (not through the clipboard) | none, or **refused** |
| `cut_range` | as for `copy_range` | `Range.Cut` with the destination | none, or **refused** |
| `copy_sheet` | `sheet`; `before` or `after` a sheet (not both), or neither | `Worksheet.Copy` with `Before` or `After`; with neither, `Worksheet.Copy` with no place, and the new workbook it makes is saved among the job's outputs (`<step id>-<its name>.xlsx`, or `copy_sheet-<its name>.xlsx` for a step without an `id`) and closed | the copy's name (`copy`) and the sheets in order, as `move_sheet` returns them; for a new workbook, its `workbook` name, `sheets`, `artifact` and `bytes`; or **refused** |
| `sheet_visibility` | `sheet`; `visibility`: `visible`, `hidden` or `very_hidden` | sets `Worksheet.Visible` (`xlSheetVisible`, `xlSheetHidden`, `xlSheetVeryHidden`) | the visibility read back, or **refused** |
| `tab_color` | `sheet`; `color`, as for `format`, or `null` for none | sets `Tab.Color`, or `Tab.ColorIndex` to `xlColorIndexNone` | the color read back (`null` for none), or **refused** |
| `standard_width` | `sheet`; `width`, in characters of the standard font, from 0 to 255 | sets `Worksheet.StandardWidth`, the sheet's default column width | `standard_width` as Excel keeps it, and the width before (`before`), or **refused** |
| `defined_name` | `name`; `sheet` for a sheet-level name (without it, the workbook's); `refers_to`, a formula such as `=Sheet1!$A$1` or `=0.05`, checked as the input files' formulas are ("Inputs a job may not carry"), or `delete: true`; with `refers_to`, `comment`, the name's comment (at most 255 characters) | `Names.Add` (`Workbook.Names` or `Worksheet.Names`) with the name and `RefersTo`, then `Name.Comment`; or `Name.Delete` | the name and `RefersTo` as Excel keeps them, its `comment`, and the earlier `RefersTo` when the name existed (`before`); none for a delete; or **refused** |
| `select_sheets` | `sheets`: a list of sheet names | activates the workbook and selects the sheets together (`Worksheets(Array(...)).Select`) | the selected sheets read back |
| `pivot_table` | `source` (a range with its header row); `destination` (one cell, on a sheet the workbook has); optional `name`; fields by their header text in `rows`, `columns` and `filters` (each field in one of them); `values`, a list of `{"field", "function"}` with `function` one of `sum`, `count`, `average`, `max`, `min` | `PivotCaches.Create` from the source with version 6, then `CreatePivotTable` at the destination; each field's `Orientation`; `AddDataField` and the data field's `Function` | the table's name, sheet, range (`TableRange2`, with the filter area), version, and its row, column, filter and value fields as Excel lists them |
| `slicer` | `pivot` (a pivot table's name), `field`, `sheet` | `SlicerCaches.Add2` for the pivot table's field, then `Slicers.Add` on the sheet | the slicer cache's and the slicer's names |
| `format` | `range`: cells, whole columns (such as `Sheet1!C:C`) or whole rows (such as `Sheet1!5:5`); any of: `number_format`; `font` with `name`, `bold`, `italic`, `size`, `underline` (`XlUnderlineStyle`: none, single, double, single and double accounting), `strikethrough`, `superscript`, `subscript`; `interior` with `pattern` (`XlPattern`, no gradient), `pattern_color` or `pattern_color_index`; `borders` by edge (`left`, `top`, `bottom`, `right`, `diagonal_down`, `diagonal_up`), each with `line_style` and `weight`; for the font, the interior and each edge, one of `color` (`r + 256 g + 65536 b`), `color_index` (the palette's 1 to 56, -4105 automatic, -4142 none) and `theme_color` (`XlThemeColor`, 1 to 12), with `tint` (-1 to 1, `TintAndShade`); `align` with `horizontal`, `vertical`, `wrap`, `shrink`, `indent` (0 to 250) and `orientation` (degrees from -90 to 90, or -4166, `xlVertical`); `locked`; `formula_hidden`. Names and value forms are `read_format`'s, so a format written can be read back | sets only what the step names, in this order whatever order the step gives: `NumberFormat`; the font's `Name`, `Bold`, `Italic`, `Size`, `Underline`, `Strikethrough`, `Superscript`, `Subscript`, then its color and `TintAndShade`; the interior's color and `TintAndShade`, its pattern color, then `Pattern`; each edge in the order above: `LineStyle`, `Weight`, color, `TintAndShade`; `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ShrinkToFit`, `IndentLevel`, `Orientation`; `Locked`; `FormulaHidden`. Borders are the range's own edges (`Range.Borders`): on several cells, `top` goes on the top row only | the settings applied, in that order, and in `rejected` each setting Excel refused, with its error `number` and `description`; a step with a refused setting is **refused**, and the others are still applied |
| `merge` | `range` (cells) | `Range.Merge`; alerts are off (`DisplayAlerts`), so Excel asks nothing about the values the merge covers | `merged` (`MergeCells` read back), `area` (the merge area of the range's first cell), and `changed`: each cell whose value differs after the merge, with its value before and after, typed as for `read` |
| `unmerge` | `range` (cells) | `Range.UnMerge` | as for `merge` |
| `custom_xml` | `xml`: XML text of at most 65,536 characters, with no document type, entity or XInclude (each could make the parser read another file) | `CustomXMLParts.Add` | the part's namespace and the workbook's count of parts |
| `add_note` | `range` (one cell); `text` (not empty, at most 32,767 characters) | `Range.AddComment`: a legacy note | the note's text and `author` (`Comment.Author`) as Excel holds them |
| `add_threaded_comment` | as for `add_note` | `Range.AddCommentThreaded`: a threaded comment | the comment's text and its `author`'s `name` (`CommentThreaded.Author.Name`) |
| `clear` | `range` (cells, at most 1,000); `what`: `contents`, `formats`, `all`, `notes` or `hyperlinks` | the Clear menu's commands: `Range.ClearContents`, `ClearFormats`, `Clear`, `ClearComments` or `ClearHyperlinks` | `method`, and each cell `before` and `after`: `formula2`, `value2`, `number_format`, `style`, `bold`, `fill_pattern`, `fill_color`, `merge_area`, `format_conditions` (a count), `note`, `threaded_comment`, `hyperlink` (its address) |
| `add_hyperlink` | `range` (the anchor); `address`, an `http://`, `https://` or `mailto:` address, and/or `sub_address`, a place in the workbook (such as `Sheet2!A1` or a defined name, checked as the input files' formulas are); `screen_tip`; `text_to_display` | `Worksheet.Hyperlinks.Add` with the anchor, address and sub-address, then `ScreenTip` and `TextToDisplay` | the link's `address`, `sub_address`, `screen_tip` and `text_to_display` as Excel keeps them, and the anchor cell's `formula2` and `style`, or **refused** |
| `add_table` | `range`; `has_headers`; `name`; `style`, a table style's name, or `""` for none | `ListObjects.Add` from the range (`xlSrcRange`, with `XlListObjectHasHeaders`), then `Name` and `TableStyle` | the table's `name`, `range` and `style` as Excel kept them, and its header row's texts (`headers`), or **refused** |
| `table_totals` | `table`, a table's name (found on any sheet of the workbook, ignoring case); `show`: `true` or `false` | `ListObject.ShowTotals` set to `show`; a name the workbook lacks makes the step fail. Windows only | the table's `name`, `sheet`, `range` and `show_totals` as Excel kept them; with a total row, its `totals_range` and `totals`, one per column, each its `formula2` and `value` (typed as `read`'s `value2`); `totals` null without one; or **refused** |
| `convert_to_range` | `table`, as for `table_totals` | `ListObject.Unlist`; a name the workbook lacks makes the step fail. Windows only | the `sheet` and the `range` the table covered, read before; or **refused** |
| `add_conditional_format` | `range`; `type`, with its own keys: `cell_value` (`operator`: `between`, `not_between`, `equal`, `not_equal`, `greater`, `less`, `greater_or_equal`, `less_or_equal`; `formula1`; `formula2` for between and not between), `expression` (`formula1`), `top10` (`rank`, `percent`, `bottom`), `above_average` (`above`, `std_dev`), `unique_values`, `duplicate_values`, `text` (`text`; `text_operator`: `contains`, `not_contains`, `begins_with`, `ends_with`), `time_period` (`period`: `today`, `yesterday`, `last_7_days`, `this_week`, `last_week`, `last_month`, `tomorrow`, `next_week`, `next_month`, `this_month`), `blanks`, `no_blanks`, `errors`, `no_errors`, each of these with `format` and `stop_if_true`; `color_scale` (`points`: two or three, each a `type`, a `value` where the type needs one, and a `color`), `data_bar` (`min`, `max`: each a `type` and a `value`; `color`), `icon_set` (`icons`, an `XlIconSet` name without `xl`, such as `3Arrows`; `points`, one for each icon after the first, each a `type`, a `value` and an `operator`, `greater_or_equal` or `greater`; `reverse`; `show_icon_only`). A point's `type` is `number`, `min`, `max`, `percent`, `formula`, `percentile`, `auto_min` or `auto_max`. `format` takes `format`'s names for what a rule can set: `number_format`; `font` with `bold`, `italic`, `underline`, `strikethrough` and a color; `interior` with a color, `pattern` and a pattern color; `borders` `left`, `top`, `bottom` and `right`, each with `line_style` and a color. Formulas are checked as the input files' formulas are | the range's top-left cell selected first; `FormatConditions.Add` (with `Type`, `Operator`, `Formula1`, `Formula2`, `String`, `TextOperator` or `DateOperator`), or `AddTop10`, `AddAboveAverage`, `AddUniqueValues`, `AddColorScale`, `AddDatabar` or `AddIconSetCondition` and the rule's properties; then its formatting, in `format`'s order | the rule's `type` (`XlFormatConditionType`), `priority`, `applies_to`, the range's count of rules (`count`), the settings `applied`, and `formula1`, `formula2` and `text` where Excel reports them; a setting Excel refuses is in `rejected` and the step is **refused**, the others applied; or **refused** |
| `add_data_validation` | `range`; `type`: `any`, `whole`, `decimal`, `list`, `date`, `time`, `text_length` or `custom`; `operator`, as for `cell_value`, where the type takes one (between when not given); `formula1`, and `formula2` for between and not between (a list's values as text such as `Open,Closed`, or a reference); `alert_style`: `stop`, `warning` or `information`; `ignore_blank`; `in_cell_dropdown`; `input_title` and `error_title` (at most 32 characters); `input_message` (at most 255); `error_message` (at most 225); `show_input`; `show_error`. Formulas are checked as the input files' formulas are | the range's top-left cell selected first; `Range.Validation.Add` with the type, alert style, operator and formulas, then the properties the step gives; a validation the range already has is not removed first | the validation's `type`, `alert_style`, `operator` (where the type takes one), `formula1` and `formula2`, and each of the properties above, as Excel kept them, or **refused** |
| `add_picture` | `file`, one of the job's input pictures; `range` (one cell, whose top-left corner places the picture where `left` or `top` is not given); optional `left` and `top` in points on the sheet (0 to 169,000; by default the cell's own `Left` and `Top`), `width` and `height` in points (0.1 to 169,000); `compress`: `"default"`, `true` or `false` | `Worksheet.Shapes.AddPicture2` with the picture's path in the job folder, `LinkToFile` false and `SaveWithDocument` true (the picture is embedded, never linked), `left` and `top`, or the cell's `Left` and `Top` for one not given, the width and height given (-1 for one not given) and `Compress` (`msoPictureCompressDocDefault`, `msoPictureCompressTrue` or `msoPictureCompressFalse`). The picture is placed over the cells; no operation places a picture in a cell. Windows only | the shape's `name`, `id`, `left`, `top`, `width` and `height`, its `top_left_cell` and `bottom_right_cell`, and its `placement` (`XlPlacement`), as Excel kept them, or **refused** |
| `view` | `sheet`, `zoom` (10 to 400), `select`, `scroll_row`, `scroll_column` | activates the sheet, sets the zoom first, then the selection and the top-left visible cell | the zoom, the visible range and the window's bounds |
| `capture_window` | `name` (a `.png`), `stable` (default true: wait until the window has settled, below; false: one shot at once), `regions` (`tabs`) | a picture of Excel's window, taken once the window has settled (below) | the picture, its size, the pixels per point and how it settled |
| `save_as` | `name`, `format`: `xlsx`, `csv`, `pdf`, `html`, `web_archive` | saves a copy (`SaveAs`; PDF: `ExportAsFixedFormat`); the open workbook takes the copy's name, as in Excel (Mac: `save as`; `web_archive` is Excel for Mac's `HTML file format`, a single web archive file; Excel for Mac has no equivalent of `html`, a page with a folder of files) | the file, kept with the results |
| `person` | `message` (what the person is asked to do), `expect` (what they will see and how to answer it) | nothing: the job waits until the person at the machine says they are done | the person's note |
| `close` | `save`: false | closes the workbook without saving | none |

**Which machine can run a job.** A job runs only on a machine whose Excel can perform every
operation it uses. A job that uses an operation the machine's Excel lacks (on a Mac, `save_as`
with `format: "html"`) is rejected before Excel starts, with the operation named. The "Mac:"
notes say how to repeat a step by hand in Excel for Mac; they do not mean that every operation
has been run there.

A job that names `requires.edition` runs only on a machine whose Excel is that edition, and is
refused before Excel starts otherwise. The edition decides which functions Excel has, so a job
whose results depend on a function names the edition it was written for. Office of a given year
and Office LTSC of the same year are different editions. On Windows the edition is read from
Office's installed products (`O365...` is Microsoft 365; a retail product of 2024, 2021 or 2019
is Office of that year, a volume product of 2024 or 2021 is Office LTSC of that year, and any
other product of those years leaves the edition unknown); on a Mac it is part of the machine's
configuration, as Excel > About Excel shows it. A job that names no edition runs on any.

A job that names `requires.excel_build_min` runs only on the platforms it names: each platform
numbers its builds differently, so a minimum is given per platform, never once for both. It is
refused before Excel starts when the machine's `excel.build` is older than its platform's
entry. Both are split at the dots and compared part by part as whole numbers, so the Windows
build `16.0.19000.20000` meets a `windows` minimum of `16.0.19000.0` and not one of
`16.0.19001.0`, and the Mac build `16.115.26110837` meets a `macos` minimum of `16.115` and not
one of `16.116`. A job that names no minimum runs on either platform.

A job is also refused before Excel starts when the screen's size or DPI, or the machine's text
smoothing, differs from the values expected for the machine (the header's `geometry` and
`font_smoothing`), since either changes the pixels a window capture measures.

The window is **maximized** before any job that shows it (Excel's own `WindowState = xlMaximized`
on Windows; Excel's `window state maximized` on the Mac), so a job does not size the window, and
the window's geometry is part of the machine's record (below).

**Settling a window capture.** Excel may still be drawing after an operation returns, so a capture
is taken only once the window has held still: shots are taken repeatedly and compared over the row
and column headings and the cells (plus the sheet tabs when the capture names `regions: ["tabs"]`),
and the capture is settled when nothing there has changed for 0.4 s (it fails after 8 s). Each
capture's result records how many shots it took, when the last change came, how long the stillness
lasted, and the longest stillness a later change interrupted; any capture where that came within
0.1 s of the 0.4-s window is named in the job's notes. The job's first capture is shot again 1 s
after settling and must be unchanged. With `audit: true`, every capture is watched for 2 s after
settling and must stay unchanged; audit mode is meant for a suite's first capture, for the first run
after any update of Excel or the operating system, and after a near miss.

**A person step** (`person`, or `open` with `via: shell` or `repair: person`) waits for the person
at the machine; the job declares it in advance (`needs_person: true`), and nothing is sent to Excel
while a dialog of Excel's may be open.

## Results

```
<job_id>/
  result.json   the outcome, the machine's record, and every step's result
  log.txt       the runner's log
  artifacts/    saved copies, PDFs, web pages, window pictures
```

`result.json` holds the job's `status`: `ok` when every step ran (a step Excel refused is a result
that leaves it `ok`); `rejected`, with its `problems`, when the job itself is not accepted: a
manifest that is not valid, an input file the format does not accept ("Inputs a job may not carry"),
a job id already run, or an operation this machine's runner or Excel lacks; `refused`, with its
`problems`, when the machine does not meet the job's needs: its Excel build or edition, its screen's
size or DPI, its text smoothing or Excel's macro and DDE settings differ from what the job or the
machine expects, an Excel still running could not be closed, the desktop is not the signed-in
user's, a job that uses the clipboard finds the machine in use, or, once Excel has started, its
maximized window differs from the expected geometry; `error` when a step failed, with `failed_steps`
naming each; `timeout` for a step or job past its limit (a hang: Excel is ended, and `hang` records
what was found); `dialog` for a dialog of Excel's that did not close; and `memory` for an Excel past
its memory limit. It also holds whether Excel was left clean (every workbook closed unsaved,
settings restored, Excel quit: checked after cleanup), `notes`, and per workbook its open time and
each step's status (`ok`, `refused`, `error`), seconds and result. It also records the SHA-256 of
the manifest (`manifest_sha256`) and of each input file, with its size in bytes (`inputs`, by file
name, computed from the files the job received), and a `header`: the fields a capture's header
copies (below).

**An Excel running before or after a job.** On Windows, an Excel that is already running before
a job starts has its dialogs declined, its workbooks closed without saving and is quit, and
`result.json`'s `leftovers_before` records it; an Excel still running after the job is closed
the same way and recorded in `leftovers_after` (not for a job that needs a person, which leaves
Excel to the person). For each Excel found (`pid_index`, its order, not its process number): its
open `windows` and a `picture` of its window; its open dialogs (`boxes`), each read as `type_keys`
reads a dialog and declined without changing anything (No for a Yes/No dialog, OK for a dialog
with OK alone, otherwise Escape), with `pressed` and `dismissed_by`; then, with alerts off
(`DisplayAlerts`), its `workbooks` (each one's `name` and `saved`, the `Saved` flag) closed
without saving (`Workbook.Close`), listed in `closed`, and Excel quit (`Application.Quit`,
`quit`). An Excel that has not exited after a time is ended (`force_quit`), and `exited` says
whether it is gone. `escape_to_excel` records an Escape sent to leave a cell in edit mode after a
dialog, and `error` a close Excel did not answer.

When Excel raises an error for a structural edit (`insert`, `delete`, `rename_sheet`,
`delete_sheet`), a sheet or name change (`add_sheet`, `move_sheet`, `sheet_visibility`, `tab_color`,
`standard_width`, `defined_name`), a copy (`copy_range`, `cut_range`, `copy_sheet`), an added part
(`add_hyperlink`, `add_table`, `add_conditional_format`, `add_data_validation`, `add_picture`) or a
change to a table (`table_totals`, `convert_to_range`), the error is the step's result: its status
is `refused`, and its `error` gives the error's `number` (VBA's `Err.Number`) and `description`
(`Err.Description`, Excel's message). A `format` step with a setting Excel refuses is `refused` too,
with each refused setting in its `rejected` and the others applied; so is an
`add_conditional_format` step whose formatting Excel refuses in part. In both cases the workbook's
later steps still run, so a later `save_as` saves the workbook as Excel left it. `set_text` records
Excel's refusal per cell instead: a cell Excel does not accept is `refused`, with its error, and the
step is `ok`. A refused `open` or `open_text` ends the workbook's steps, and with
`"on_refused_open": "stop"` the rest of the job's workbooks too. A sheet, a table, or a name to
delete, that the workbook does not have is an `error`, which ends the workbook's steps, as any other
error does.

**Values** read with `value2` are typed: `{"t": "number", "repr": "0.1"}` (the exact double as its
shortest text), `{"t": "text", "v": "…"}`, `{"t": "bool", "v": true}`, `{"t": "empty"}`, and
`{"t": "error", "v": "#N/A", "int": -2146826246}`, where `int` is the integer Excel's object
model gives for the error, `0x800A0000` plus the error's code (2042 for `#N/A`). `v` names the
error as Excel displays it when the code stands for one error. Otherwise `v` is `#ERROR` followed
by the code: for a code with no known name, such as `#ERROR2054`, and for a code Excel returns
for errors it displays differently, which reads with every error the code is known to stand for
and never as one of them, as in
`{"t": "error", "v": "#ERROR2051", "int": -2146826237, "seen_as": ["#BUSY!", "#CALC!"]}`
(code 2051 both for `#BUSY!` written plainly in a cell's `<v>` and for `#CALC!` as an error rich
value, `errorType` 14, as xlio 0.6.0's Windows capture
[`error_kinds.tsv`](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv)
records). What the cell shows is its `text`, read beside `value2`. The value of
record is read from a saved copy with the package's own reader, as for any capture; reads
through Excel are secondary.

**A capture's header.** A package copies `result.json`'s `header` whole into its capture's
header. It holds the format version (`format`), the version of the program that ran the job
(`runner_version`), the `job_id`, `manifest_sha256`, `inputs`, and `environment`, the machine's
record:

| field | what |
|---|---|
| `windows` or `macos` | the operating system's version and build, the architecture; the Windows edition, or the Mac's light or dark appearance |
| `office` | on Windows, Office's version, its installed platform, the license product and the update channel |
| `excel` | the version; the full build (`build`, text on both platforms: on Windows the version Office's installation reports, such as `16.0.19000.20000`; on a Mac Excel's bundle version, `CFBundleVersion`, which is the version and the number About Excel shows in parentheses, joined by a dot, such as `16.115.26110837` for what Excel > About Excel shows as `16.115 (26110837)`), and on Windows also Excel's own build number (`build_number`, such as `19000`); the update channel (on a Mac; on Windows it is in `office`), the operating system as Excel reports it, the calculation version, the standard font and size, the decimal and thousands separators and whether the system's are used, the international settings, and the process architecture |
| `edition` | the machine's Excel edition (`found`, one of the editions above, or none when not known) and where it was read (`source`: `office products`, or `edition.txt`, the machine's configuration file) |
| `display`, `geometry` | the screen's size in pixels and its DPI (on the Mac also its points and scale), and Excel's maximized window, each against the values expected for the machine (`geometry`: expected, found, ok) |
| `font_smoothing` | how the machine smooths text, against the values expected for the machine (`expected`, `found`, `ok`; every value `expected` names must be found as it is). On Windows: whether smoothing is on, its type (`cleartype` or `standard`), its contrast, its subpixel order (`rgb` or `bgr`) and the ClearType tuning set per display (`directwrite`, empty when none is set); on a Mac: the `AppleFontSmoothing` setting (none when it is not set). Absent from headers written before the field existed |
| `locale` | the locale name, the separators, the short and long date and time formats, the code pages, the two-digit-year limit, the sort locale and its version |
| `fonts` | on Windows, the font files of each face the job uses: the faces its workbooks name (cell fonts, the Normal style's, the theme's major and minor fonts, rich-text runs), Excel's standard font (the font a text file or a new workbook takes) and Calibri, Aptos, Aptos Narrow, Aptos Display and Segoe UI. For each face, every file the machine loads for that family (installed, or one of Office's cloud fonts), with its family, style, version and revision as the file states them, and whether it is a cloud font. Not recorded on a Mac |
| `fonts_missing` | optional, on Windows: the faces the job's workbooks name for which the machine has no font file (an empty list when none is missing). Text in such a face is not drawn in that face, so a measurement of it does not describe the named face. Absent from headers written before the field existed |
| `theme` | Office's theme and the system's light or dark settings |
| `printer` | the default printer's paper size and orientation, which set a PDF's pages |
| `checks`, `audit` | the macro and DDE settings the job required, and the audit flag |

On Windows, the program that runs the job fetches Office's cloud fonts before the first workbook
opens.

The header is chosen field by field, so it carries nothing that identifies the machine: no
user, printer name, path or process number. `result.json` keeps the rest for the person who
ran the job.

## Repeating a job

Read the manifest top to bottom. For each workbook: open the file (alerts off, links not
updated), do each step in Excel as the table says, and close without saving. For a window capture,
maximize Excel's window and wait until the cells have stopped changing. To confirm that you start
from the same files, compare the SHA-256 of each regenerated input with the capture header's
`inputs`. Compare what you get with
the committed capture, field by field, keeping in mind the machine's record: a different Excel
build, display scaling or locale can change what Excel displays.

## What a package commits for a capture

For a capture made by a job, a package commits, beside the generator that writes the inputs and
the measuring code that reads the results: the manifest the job ran, and the capture's rows under
a header copied from the result's `header` (format version, job, the manifest's and inputs'
checksums, the machine's record). By kind of capture:

| kind | example | the manifest's operations | measured from |
|---|---|---|---|
| saved copies | xlrecalc's computed values | `open`, `save_as` xlsx | the saved copy, read by the package's own reader |
| displayed text and widths | xlformat's number formats at set widths | `open`, `set_size` per width, `read` `text` and `column_width`, `copy_text` for the width-less form, `read_format` `font.color` with `display` | the step results |
| window pictures | sheetmosaic's fills at zoom 100 and 200 | `open`, `view`, `read` of cell geometry, `read_format` of displayed fills, `capture_window` per zoom and scrolled view | the pictures, by the package's measuring code (the pictures stay out of the repository) |
| text files opened | [xlio](https://github.com/sheetmill/xlio)'s CSV fields | the `control` workbook, `open` of each CSV, `save_as` xlsx | the saved copies |
| workbooks Excel builds | xlio's cell formats, as Excel saves them (its capture [`style_apply.tsv`](https://github.com/sheetmill/xlio/blob/cedff7709d84603ecd6418a6b568b62d509f310c/tests/captures/windows/style_apply.tsv)); in the same way: pivot tables; slicers; custom XML parts; notes and threaded comments; hyperlinks; tables, their total rows and tables converted to ranges; conditional formats; data validation; pictures; cells and sheets copied or moved; default column widths; column and row formats; hidden columns and rows; merged cells; sheets in order, with their visibility, tab colors and selection; defined names | `open`, `format` (or `pivot_table`, `slicer`, `custom_xml`, `hide`, `merge`, `unmerge`, `add_sheet`, `move_sheet`, `sheet_visibility`, `tab_color`, `standard_width`, `defined_name`, `select_sheets`, `add_note`, `add_threaded_comment`, `clear`, `add_hyperlink`, `add_table`, `add_conditional_format`, `add_data_validation`, `add_picture`, `table_totals`, `convert_to_range`, `copy_range`, `cut_range`, `copy_sheet`, `press_keys`), `save_as` xlsx | the saved copies |
| text entered | xlrecalc's formulas, assigned and kept in Excel's file form (its capture [`formula_bar.tsv`](https://github.com/sheetmill/xlrecalc/blob/e49aaf3de8ef675a460bfed390becaa9ca54a301/tests/captures/windows/formula_bar.tsv)); in the same way, what Excel stores for typed and pasted text | `open`, `type_keys`, `set_text`, `paste_text`, `save_as` xlsx | the step results and the saved copies |

The manifest names inputs by file name only, and the generator recreates them; the header's
`inputs` lets a reader confirm that the regenerated files are the ones the job opened.

Some results are people's names: `app`'s `user_name` (`Application.UserName`), `workbook`'s
`author` and `last_author` (`BuiltinDocumentProperties`), and the authors `add_note` and
`add_threaded_comment` return (`Comment.Author`, `CommentThreaded.Author.Name`). A package keeps
them out of what it commits, as the header keeps out everything that identifies the machine, and
records only which of these properties a name came from. The pictures a job takes of Excel's
windows and dialogs (`capture_window`, `press_keys`' `windows`, `press_keys_left_open`) can show
the machine's folders, as a file dialog does; like other window pictures, they stay out of a
package's repository.

## Versions

- **1** (2026-11-21): the first version. None of the changes below changes manifests, which keep
  `"schema": 1`.
  - 2026-11-21, corrected before any committed capture used it: `requires.edition` is checked
    rather than only recorded; the `app` operation's `build` is the full build; and
    `requires.excel_build_min` gives one minimum per platform, keyed `windows` and `macos` (a
    plain string is rejected).
  - 2026-11-23: the header's `fonts` lists every face the job uses; a new `fonts_missing` field
    lists the faces with no font file; a new `font_smoothing` field is checked before every job;
    and a job is refused when the screen's size or DPI differs from the values expected for the
    machine. Headers written before then lack the new fields.
  - 2026-11-28: a `value2` read reports an error code Excel returns for more than one displayed
    error as the code, with the errors it stands for in `seen_as`; results written before then
    could name such a code as one of its errors.
  - 2026-11-29: a new operation, `open_text`, opens a text file as fixed-width or delimited
    columns (`Workbooks.OpenText`); and `read_format` reads `font.strikethrough`, so a `display`
    read gives every displayed font style and border.
  - 2026-12-02: four new operations, `insert`, `delete`, `rename_sheet` and `delete_sheet`, make
    a structural edit, and an edit Excel refuses is recorded as the step's result with Excel's
    error number and message; three more, `pivot_table`, `slicer` and `custom_xml`, add those
    objects to a workbook; and `format` sets cell formats with `read_format`'s names, which now
    include `locked`.
  - 2026-12-03: `hide` hides or shows whole columns and rows; `merge` and `unmerge` merge cells
    and record each value the merge changed; `format` takes whole columns and rows; and
    `add_sheet`, `move_sheet`, `sheet_visibility`, `tab_color`, `defined_name` and
    `select_sheets` work with sheets and names, with Excel's refusal of a sheet or name change
    recorded as for the structural edits.
  - 2026-12-03: `type_keys` types into Excel with real keystrokes, `set_text` assigns text and
    `paste_text` pastes a text with tabs and line breaks, each with what Excel stored; `format`
    and `read_format` take every format field but gradient fills (colors by index, theme and
    tint, patterns, underline styles, superscript and subscript, shrinking, indents, rotation and
    hidden formulas), and a refused setting is listed while the others still apply; and a job with
    a failed step reports `error`, with `failed_steps`.
  - 2026-12-04: `app` reads `user_name`, and `workbook` reads `author` and `last_author`;
    `add_note` and `add_threaded_comment` add a note or a threaded comment, each read back with its
    author; `copy_text` lists the clipboard's formats and can read Excel's CSV;
    `standard_width` sets a sheet's default column width; `type_keys` goes on past Office's tips,
    records whether each entry was accepted and each dialog Excel opened, backs out of an entry
    Excel keeps editing, and takes `alerts`; `autofit` fits whole rows; `clear` runs the Clear
    menu's commands; `defined_name` takes a `comment`; and `write`'s `paste_text` lines are
    checked as the `paste_text` operation's text is. On Windows, an Excel found running before or
    after a job has its workbooks closed unsaved and is quit, and the result records it
    (`leftovers_before`, `leftovers_after`).
  - 2026-12-05: `add_hyperlink`, `add_table`, `add_conditional_format` and
    `add_data_validation` add a hyperlink, a table, a conditional format or a validation through
    the object model, each read back as Excel kept it, and Excel's refusal of one is the step's
    result.
  - 2026-12-05: `copy_range`, `cut_range` and `copy_sheet` copy and move cells and sheets through
    the object model, a sheet copied to no place into a new workbook saved among the outputs;
    `press_keys` presses keys in Excel's window, its dialogs and menus included, recording each
    window that opens, so that a capture can follow the route a person takes as well as the
    object model's; and a job that sends keys also turns off function ScreenTips.
  - 2026-12-05: pictures as input files, checked against their formats' signatures (an SVG also
    for anything it refers to outside itself); `add_picture` embeds one through the object
    model, read back as Excel kept it, and Excel's refusal is the step's result; and `press_keys`
    types an input file's path into a file dialog (`input_path`), sends nothing else there but
    Enter and Escape, and types no path or URL into Excel's other dialogs.
  - 2026-12-05: `table_totals` shows or hides a table's total row, read back as Excel kept it,
    and `convert_to_range` converts a table to a range, recording the range the table covered
    before; both go through the object model, and Excel's refusal is the step's result.
  - 2026-12-06: `add_picture` takes `left` and `top`, the picture's position in points on the
    sheet, so that a picture can be placed anywhere, not only at a cell's top-left corner.
  - 2026-12-07: the statuses a job gets before Excel starts are stated as the runner records
    them, `rejected` for a manifest or input the format does not accept and `refused` for a
    machine that does not meet the job's needs; and a job that uses `press_keys` is only as safe
    as its keys.

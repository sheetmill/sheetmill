# Excel capture jobs: the job format (version 1)

Some of the expected results in the sheetmill packages are captured from Microsoft Excel by a
**job**: a manifest that lists, in order, every operation done to Excel, beside the workbooks it
opens. A job is data, not code: each operation is a fixed call into Excel with checked arguments, on
files inside the job's own folder, and Excel runs with macros disabled. The checks work by name and
by form ("Inputs a job may not carry", below): they refuse workbooks that hold macros, links,
connections or data Excel fetches, functions on a list of those that reach outside the machine, run
code, read files, evaluate text as a formula or ask a person, Excel 4.0 functions in defined names,
and paths and URLs written out in formulas. A formula that builds a path from pieces, or uses a
function the checks do not name, is not refused for it, so read a job's formulas before running it.
Some things go further. A job may name in `addins` an add-in of Excel's own from a fixed list (today
one, Euro Currency Tools), which is loaded with its code. A job's `region` and `regional_settings`
change the regional settings of the Windows account that runs it, for the length of the job, and the
account's other programs read them too; the runner puts them back and compares them after the job,
and if it stops midway, when it next starts or before its next job, whichever comes first ("Regional
settings", below). And `press_keys` (and, within one cell, `type_keys`) sends keys as a person would
press them; `press_keys` also clicks the mouse, at most once for each wait in which a selected
chart's ribbon tabs do not show, on a point it aims at that chart's own area, to select the chart
again (see its row). The checks below allow only a fixed list of keys, so the shortcuts to Excel's
macro dialog and editor can't be sent, and they refuse outside paths in dialogs and functions that
reach outside; but a key sequence can still reach parts of Excel that do those things, such as the
ribbon and Backstage, and with `alerts` on it can answer the questions Excel asks before it acts. A
job that uses `press_keys` is only as safe as its keys: read them before running one. Besides what a
job asks for, the runner fetches Office's cloud fonts on Windows before the first workbook opens
(see "A capture's header"). The manifest committed beside a capture lists every operation done to
Excel to produce it, so anyone can read it and repeat it by hand in Excel, or with a driver of their
own, and compare what they get. What the runner does on its own during a run, as this page describes
it (pressing Escape to leave a cell still being edited, declining a dialog, closing an Excel that
was already running, `press_keys`' click), depends on the run, and some of it is recorded only in
the run's `result.json`, which stays with whoever ran the job: a published capture does not show,
for example, whether its run clicked.

The program that runs jobs and drives Excel, the runner, is not published. This page and the
manifests committed beside each capture are the record of what it can do: every operation it can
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

**Inputs a job may not carry**, so that what Excel does cannot depend on anything but the files. A
job that carries any of these is `rejected` before Excel starts:

- in an input workbook: a VBA project (so no `.xlsm` or `.xls`), macro sheets and dialog sheets,
  external links, data connections (also a custom XML part that names one), query tables, ActiveX
  controls, and OLE and other embedded objects; and linked data types (such as Stocks and Geography)
  and pictures from the web, found by the type of their rich value structure (`_linkedEntity...` or
  `_webImage...`, as Microsoft's file-format specification for xlsx names them) or by a
  `richValueWebImage` part. This matching follows the specification and has not been checked against
  a workbook Excel saved with such a type. Errors and pictures placed in a cell (`_error`,
  `_localImage`) are kept;
- in any formula: a function from this list, matched by its whole name (not as part of a longer one:
  `FORMULA(` is not found in `ISFORMULA(`) followed by an opening parenthesis, ignoring case, with
  or without `_xlfn.` or `_xlws.`: functions that use the network (`WEBSERVICE`, `IMAGE`,
  `STOCKHISTORY`, `TRANSLATE`, `DETECTLANGUAGE`, `COPILOT`), other programs or files (`RTD`,
  `IMPORTTEXT`, `IMPORTCSV`) or code (`CALL`, `REGISTER`, `REGISTER.ID`, `UNREGISTER`, `EXEC`,
  `EXECUTE`, `PY`), and the Excel 4.0 functions without a dot in their names that read files or
  folders, talk to other programs, evaluate text as a formula or ask a person (`EVALUATE`, `FILES`,
  `DIRECTORY`, `DOCUMENTS`, `FOPEN`, `FCLOSE`, `FREAD`, `FREADLN`, `FWRITE`, `FWRITELN`, `FPOS`,
  `FSIZE`, `RUN`, `INITIATE`, `REQUEST`, `POKE`, `TERMINATE`, `FORMULA`, `ALERT`, `INPUT`);
- in any formula: a path or a URL anywhere in it, even inside a string (`X:\`, two backslashes,
  `http://`, `https://` or `file:`), a reference to another workbook, and the DDE form (a `|`
  outside a string literal);
- in a defined name (an input workbook's, or `defined_name`'s `refers_to`), where Excel 4.0
  functions work outside a macro sheet: any function called with a dot in its name that is not one
  of Excel's worksheet functions with a dot (such as `NORM.DIST` or `ERROR.TYPE`). Every dotted
  Excel 4.0 function, such as `GET.CELL` or `SET.NAME`, is refused so, without being listed; a call
  to a name of the workbook's own with a dot in it (`Tax.Rate(1)`, a `LAMBDA` saved under that name)
  is refused too; a name's calls to its own `LAMBDA` parameters and to other names without a dot are
  not affected, nor is an add-in's function, which Excel writes with `_xll.`.

"Any formula" means those in an input workbook's cells and defined names, the fields of a text file
that Excel could read as a formula (beginning with `=`, `+`, `-` or `@`), and the formulas a
manifest carries itself: `write`'s formulas, `defined_name`'s `refers_to`,
`add_conditional_format`'s and `add_data_validation`'s formulas, and `add_hyperlink`'s
`sub_address`. Text that a step puts in a cell is held to the cell-text rule: a text Excel could
read as a formula is checked as one, and a function from the list above is refused anywhere in it.
The rule covers any text `set_text`, `paste_text`, `type_keys` or `press_keys` enters (a paste in
`type_keys` as part of its cell's text), `add_hyperlink`'s `text_to_display`, `autofilter`'s
criteria, `try_edit`'s value, `pivot_filter`'s values, and `pivot_settings`' captions and null and
error strings; `replace` checks, before it runs, the texts it could produce (see its row). A text to
paste (`paste_text`'s, `write`'s `paste_text` lines, or a paste in `press_keys`) rejects the job
when a function from the list appears anywhere in it, and each of its fields (as tabs and line
breaks split it, quotes taken off) that Excel could read as a formula is checked. Excel opens every
file with macros disabled (an add-in named in `addins` is the one exception) and with links not
updated. A picture rejects the job when its first bytes are not its format's signature. An SVG
rejects it when it is not well-formed XML (UTF-8, or UTF-16 with a byte order mark) of at most 20
MiB with an `svg` root, and also when it holds a DTD or an entity, an `xml-stylesheet` instruction,
a `script` or `foreignObject` element, an `href` (in any namespace) other than `#id` or a PNG, JPEG,
GIF or WebP held in it as `data:`, a `url(...)` other than those, or `@import`. `press_keys` types
the path of a file only through `input_path`, which names one of the job's input files; see
`press_keys`.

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
| `region` | optional, Windows only (a Mac rejects the job): `de-DE`, `es-ES` or `es-MX`; the job runs under the regional settings Windows holds for that region (below). Without it, and without `regional_settings`, the job runs under the machine's stock settings, en-US |
| `regional_settings` | optional, Windows only: single settings over the region, or over en-US without one, each named as the value of `HKCU\Control Panel\International` it sets (`sDecimal`, `sShortDate`, `iCurrency`, and any other value of that key), or `Calendars\TwoDigitYearMax\1`, the value in which Windows keeps the last year of its two-digit-year window; each given as a text of at most 80 characters, without control characters or others that show nothing, the plain space and the no-break spaces U+00A0 and U+202F excepted (below) |
| `addins` | optional, Windows only (a Mac rejects the job): a list of Excel's own add-ins the job loads, by the title Excel lists them under. Only `Euro Currency Tools` (for `EUROCONVERT`) is accepted. A job that has `addins` and opens any workbook by the shell (`open` with `via: shell`) is `rejected`. When the runner starts Excel, whether or not the job has this field, that add-in, if Excel lists it, is checked, by its file's name and folder, to be the one Office installs, then installed if the job names it and turned off if not (`AddIn.Installed`); at the end it is put back as it was found. When the file is not the one Office installs, or the job names an add-in Excel does not list, no workbook is opened and the job's status is `error`. A named add-in is loaded with its code: macros follow Excel's Trust Center settings for that one load and are disabled again at once for every file opened after it, while the add-in stays installed, its code loaded, until the job ends |
| `needs_person` | `true` when a step waits for a person (below) |
| `audit` | `true` for the stricter settling check of window captures (below) |

A cell range is written as in Excel, with an optional sheet: `Sheet1!A1:C40`, `'My sheet'!B2`;
columns `A:C`, rows `1:3`. Without a sheet, it is on the workbook's first worksheet. Where a row of
the table below says "cells or whole lines", the range may also be whole columns, whole rows or the
whole sheet (`B:B`, `3:3`, `A:XFD`). Every step may carry an `id` (it names the step's result) and
`seconds` (its own time limit).

## Operations

Excel is started fresh for each job, with macros disabled (but for loading an add-in the job names
in `addins`) and alerts off, and quit at the end. In the table, the Excel terms are those of Excel's
object model on Windows (VBA); a note marked "Mac:" says how Excel for Mac does the same through
AppleScript where the two differ. A `sheet` argument names a worksheet; where it is optional, the
first worksheet is meant when none is named, unless the row says otherwise. The longer lists of
named values follow the table.

| op | arguments | what is done in Excel | result |
|---|---|---|---|
| `open` | `alerts`: true turns Excel's alerts (`DisplayAlerts`) on for this open only (default false); `local`: true passes `Local` to `Workbooks.Open`, so that a text file is read by the job's regional settings, as a person's open reads it (default false; Windows only; it has no effect with `via: shell`); `via`: `com` (the default: through Excel's object model) or `shell`; `repair`: `refuse` or `person`; `message` and `expect` for the person forms, as for `person` | `Workbooks.Open` with links not updated. `via: shell` opens the file as a double-click does; `repair: person` lets a person answer Excel's repair dialog | the workbook's name, or **refused** when the open fails |
| `open_text` | `data_type`: `fixed_width` or `delimited`; `field_info`: for fixed width (where it is required), `[start, type]` pairs, the start counted in characters from 0; for delimited, `[column, type]` pairs, columns counted from 1; types `general`, `text`, `MDY`, `DMY`, `YMD`, `MYD`, `DYM`, `YDM`, `skip`, `EMD`; `origin`: `mac`, `windows`, `dos` or a code page number (65001 for UTF-8); `start_row`; for delimited, `delimiter`: `tab` (the default), `comma`, `semicolon`, `space` or one other character | `Workbooks.OpenText` with `DataType`, `FieldInfo` (the types as `XlColumnDataType` numbers), `Origin`, `StartRow` and the delimiter switches; an argument the step does not give is not passed, so it keeps Excel's default (Mac: `open text file`, with `data type`, `field info` and `origin`). Only as a workbook's first step, on a `.txt`, `.csv` or `.tsv` file; delimited text that needs column types is given a `.txt` name | the workbook's name, or **refused**, as for `open` |
| `new_workbook` | none | `Workbooks.Add` | the workbook's name |
| `app` | `get`: `version`, `build`, `build_number`, `standard_font`, `standard_font_size`, `calculation`, `user_name`, `smartart_layouts` | reads Excel's application settings (`user_name`: `Application.UserName`, the user name in Excel's options): `build` is the full build, as in the header's `excel.build` (such as `16.0.19000.20000`; on Windows read from Office's installation, since the object model gives only the version and the build number), `build_number` is `Application.Build` (such as `19000`; Excel for Mac has none, and a job asking for it there is `rejected`); `smartart_layouts` lists `Application.SmartArtLayouts`, each layout's `id`, `name` and `category` | the values |
| `workbook` | `get`: `date1904`, `saved`, `author`, `last_author`; `set`: `date1904`, `saved` | the workbook's date system and saved flag (`Date1904`, `Saved`); its built-in `Author` and `Last author` document properties (`BuiltinDocumentProperties`), read only | the values |
| `calculate` | `kind`: `normal`, `full`, `rebuild` | `Calculate`, `CalculateFull`, `CalculateFullRebuild` (Mac: `calculate`, `calculate full`, `calculate full rebuild`) | none |
| `write` | `range` and one of `values` (rows of values), `formulas`, `formulas2` (rows of formula text), `paste_text` (lines without line breaks, checked as a text to paste is: "Inputs a job may not carry") | sets `Value2`, `Formula` or `Formula2` (the dynamic-array form); `paste_text` puts the lines on the clipboard, one after another, and pastes them with `Worksheet.Paste` at the range's first cell. It differs from the `paste_text` operation, which pastes any text into the selected cell and reads back every cell the text could fill | per cell, whether it took; for `paste_text`, each line's cell in the range's first column, with its `formula2` and `ok`, or `unchanged` when the paste left it as it was |
| `read` | `range`, `props` from `text`, `value2`, `formula`, `formula2`, `number_format`, `number_format_local`, `column_width`, `row_height`, `width`, `height`, `left`, `top` | reads each property; `text` is what the cell displays at its current width (`Range.Text`, one cell at a time). | a grid per property (values typed, below) |
| `read_format` | `range`; `props` from `font.name`, `font.size`, `font.bold`, `font.italic`, `font.underline`, `font.strikethrough`, `font.superscript`, `font.subscript`, `font.color`, `font.color_index`, `font.theme_color`, `font.tint`, `interior.color`, `interior.color_index`, `interior.theme_color`, `interior.tint`, `interior.pattern`, `interior.pattern_color`, `interior.pattern_color_index`, `borders.<edge>.<line_style, weight, color, color_index, theme_color or tint>` (edges `left`, `top`, `bottom`, `right`, `diagonal_down`, `diagonal_up`), `align.horizontal`, `align.vertical`, `align.wrap`, `align.orientation`, `align.indent`, `align.shrink`, `locked`, `formula_hidden`; `display` | reads the cell's own format, or with `display: true` the format Excel displays (number-format colors, conditional formats, table styles: `DisplayFormat`), every font style and border included (Mac: `display format`) | per cell, each property or its error, as the object model gives it: `true` or `false` for bold, italic, strikethrough, superscript, subscript, wrap, shrink, locked and formula hidden; colors as `r + 256 g + 65536 b`, color indexes and theme colors as numbers, tints from -1 to 1; underline, pattern, line style, weight and alignment as Excel's constants (`XlUnderlineStyle`, `XlPattern`, `XlLineStyle`, `XlBorderWeight`, `XlHAlign` and `XlVAlign`: line style 1 is continuous, weight 2 thin) |
| `copy_text` | `range`; `format`: `text` (the default) or `csv` | copies the range (`Range.Copy`) and reads what Excel puts on the clipboard: its plain text, or its `Csv` format, read in the machine's ANSI code page. The clipboard's text is put back when the job ends | the clipboard's formats (each one's id and name), and the text in the format asked for, with the code page it was read in (`encoding`) for `csv` |
| `set_text` | `range` (one cell); `text`: rows of texts, assigned from that cell | sets each cell's `Formula2` to the text: the object model's assignment, not typing, so a formula is kept as written (a range formula is not given `@`); function names and separators are English | per cell `formula2`, `value2` (typed, below), `number_format` and `prefix` (`PrefixCharacter`), and `status`: `ok`, or **refused** with Excel's error when it does not accept the text |
| `paste_text` | `range` (one cell); `text`, with tabs and line breaks (at most 262,144 characters, and an area of at most 10,000 cells) | puts the text on the clipboard, selects the cell and pastes outside edit mode (`Worksheet.Paste`), unlike `write`'s `paste_text` argument, which pastes lines into one column at the range's first cell; Excel decides how the text is split into cells. The clipboard's text is put back when the job ends | `landed` (the range Excel selected after the paste) and every cell the text could fill (as many rows as it has lines, as many columns as its line with the most tabs), each with the fields `set_text` gives |
| `type_keys` | `range` (one cell, selected first); `text`: a list of typed strings (no tab or line break), keys (`{"key": "enter"}`, `{"key": "tab"}`, `{"key": "alt_enter"}`, `{"key": "f2"}`) and pastes in edit mode (`{"paste": "..."}`, put on the clipboard and pasted with Ctrl+V), ending with Enter or Tab; `alerts`: `true` to turn Excel's alerts (`DisplayAlerts`) on for the step (they are off for a job), so that Excel shows its prompts about an entry, as `open`'s `alerts` does for opening | real keystrokes into Excel's window, as a person types them. Before each key, Excel's window must be in the foreground with no dialog of Excel's already open; otherwise typing stops with an error and the step's status is `error`. A dialog that an entry opens is different: after each Enter or Tab, each dialog Excel opens about the entry is pictured, read and declined as a person backs out, by No when its buttons are Yes and No, by Don't Update for Excel's box about updating links, otherwise with Escape, nothing more is typed, and the step's status stays `ok` (with `accepted` false, its `dialogs` and `stopped_after_dialog`); a dialog that does not close stops the job, whose status is then `dialog`. When no dialog opens and Excel is still editing the cell 2 s later, Escape is pressed to leave the cell as it was, and nothing more is typed. Office's untitled windows of the tool-window and dialog classes (`Net UI Tool Window`, `NUIDialog`) that leave Excel's window enabled, such as its tips and callouts, are not dialogs: they are recorded in `result.json`'s `excel_tips` and typing goes on. Excel's AutoComplete, Formula AutoComplete and function ScreenTips (`EnableAutoComplete`, `DisplayFormulaAutoComplete`, `DisplayFunctionToolTips`) are off for a job that types or presses keys, and put back after. Windows only | per cell of the block from the start cell (a row per Enter, a column per Tab) the fields `set_text` gives; `accepted` (false when an entry was not stored); `not_accepted` when Excel kept editing an entry (`after_item`, the index of the Enter or Tab; `escapes`; `edit_mode_after_escape`); `dialogs` for each dialog (its `title`, `texts`, `buttons`, `default_button` and `focused_button` where Windows reports them, `picture`, `dismissed_by`: `no`, `don't update`, `escape` or none, `escapes`, and `after_item`; for the last dialog also `edit_mode_after_dialog`, whether Excel was still editing the cell after it closed), with `stopped_after_dialog`; `alerts`; and the `MoveAfterReturnDirection` and AutoComplete settings in force |
| `press_keys` | `keys`: a list of at most 500 items: typed texts (no tab or line break), keys (`{"key": ...}`: `enter`, `tab`, `shift_tab`, `escape`, `space`, `up`, `down`, `left`, `right`, `home`, `end`, `page_up`, `page_down`, `delete`, `backspace`, `f2`, `f6`, `shift_f10`, `alt` alone for the ribbon's key tips, `alt_enter`, `menu`), chords (`{"chord": ["ctrl", "c"]}`: modifiers `ctrl`, `shift`, `alt`, then a letter, digit or named key), waits (`{"wait": seconds}`, up to 5 each and 60 in all), pastes (`{"paste": "..."}`) and input paths (`{"input_path": "<name>"}`: the full path, on the machine, of one of the job's input files, typed), and pictures (`{"picture": "<label>"}`, the label of lowercase letters, digits and `_`, at most 40: presses nothing, and pictures the screen over Excel's main window as it is then, for what opens no window of its own, such as a dialog's other tab, the ribbon or a task pane); optional `sheet` (activated first), `select` (a range selected first, cells or whole lines; without a sheet's name, it is on `sheet` when one is given) and `alerts` (`true` turns Excel's alerts, `DisplayAlerts`, on for the step and back as they were after it; default false) | real keystrokes into Excel's window, its dialogs and menus included, as a person presses them: before every key the desktop must be unlocked and the foreground window one of Excel's own. Before every key, the runner also classifies the foreground window as one of three kinds: Excel's main window, a file dialog of Excel's (a `#32770` window holding a shell view, a file name box or a folder tree), or another window of Excel's. In a file dialog only `input_path` items, Enter and Escape are sent; an `input_path` item is typed only into a file dialog; and a text typed or pasted into another dialog may not hold a drive, network or URL form (`X:\`, `X:/`, two slashes or backslashes, `file:`). Text typed into a cell is checked as cell text only. The runner also waits before some keys, sending nothing meanwhile, then sends the key whether or not the wait found what it looked for: after Alt, before each typed text, up to 8 s for a key tip that was not showing before the previous key and whose keys begin with the text, or that the text begins with (ignoring case); after a typed text that pressed a key tip, before the next key or chord other than Alt, up to 8 s for what the key tip opens (a window of Excel's or key tips not showing before it); and before Alt with a chart selected (`Application.ActiveChart`), up to 10 s for the ribbon to list the Chart Design tab (the ribbon's tabs read through UI Automation). When that last wait runs out, the runner clicks once for that wait, to select the chart again: a left click at a point of the selected chart's area, inside its left edge (halfway to the plot area, at least 3 points in) and 30% of its height down, turned into screen pixels by the window's zoom and the screen's DPI; then it waits up to 10 s more. The click is made only when that point can be computed from the chart's place on the sheet, the desktop is unlocked and Excel's window is in front; the runner does not check that the point is on the screen. The screen over Excel's window is pictured before and after the click. A key these rules do not allow stops the step: nothing more is sent, the dialog is recorded in `press_keys_left_open` and backed out of with Escape, and the step fails. Key tips still showing at the end (a menu reached by key tips and not finished) are closed with Escape and recorded in `key_tips_left_open`, and the step fails. Each window of Excel's that opens is pictured and recorded in `result.json`'s `typing_windows`; the ribbon's key tips are counted (`key_tips_seen`), not pictured. A dialog still open at the end is recorded in `press_keys_left_open` and backed out of with Escape, and the step fails; so does a cell left in edit mode. With `alerts`, the keys go one at a time, the letters of a text included, and each modal window that opens and stays is read and pictured before the next key is sent; one still open at the step's end is declined, by No when its buttons are Yes and No, by Don't Update for Excel's box about updating links, otherwise with Escape, and does not fail the step. The clipboard's text is put back when the job ends; Excel's settings and Office's tips are as for `type_keys`. Windows only | `windows` (each one's `title`, `class`, `picture`, `screen_picture` and whether it was `modal`), and `key_tips` and `reselected` when it waited ("What `press_keys` waits for", under Results), `active_workbook`, `active_sheet` and `selection` after (when the selection is not a range, `selection` is null and `selected_object` gives its `type` and `name`); with `picture` items, `pictures` (each one's `label`, its file `picture`, named `picture-NN-<label>.png`, and, with a dialog open, what can be read of it, `info`); with `alerts`, `alerts` (`true`: the step ran with Excel's alerts on) and `boxes`, one for each modal window: `after_item` and `key` (the item's index and the key after which it opened), `title`, `class`, `texts`, `buttons`, `focused_button`, `picture`, and `answered` (the `item` and `key` after which it was gone), or `left_open` and `dismissed_by` (`no`, `don't update`, `escape` or none) for one still open at the step's end; `read_error` where Windows gives neither its texts nor its buttons |
| `set_size` | `columns` with `width` (Excel's character units) or `rows` with `height` (points) | sets column widths or row heights | the sizes Excel reports back |
| `autofit` | `columns` or `rows` (one of them) | `AutoFit` on whole columns or whole rows | the widths after, or the heights after (`heights`) |
| `hide` | `columns` (such as `Sheet1!C:E`) or `rows` (such as `Sheet1!5:7`); `hidden`: `true` hides, `false` shows | sets `EntireColumn.Hidden` or `EntireRow.Hidden` | `Hidden` read back, `null` when Excel reports a mix |
| `insert` | `range` (cells such as `Sheet1!C7:H7`, whole rows such as `Sheet1!7:7`, or whole columns such as `Sheet1!C:C`); `shift`: `down` or `right`, required unless the range is whole rows or columns (then ignored) | `Range.Insert` with `xlShiftDown` or `xlShiftToRight` (Mac: `insert into range`, with its `shift` parameter `shift down` or `shift to right`) | none, or **refused** (below) |
| `delete` | as for `insert`, with `shift`: `up` or `left` | `Range.Delete` with `xlShiftUp` or `xlShiftToLeft` (Mac: `delete range`, with its `shift` parameter `shift up` or `shift to left`) | none, or **refused** |
| `rename_sheet` | `sheet`; `name`, any text up to 255 characters (Excel decides which names it accepts) | sets `Worksheet.Name` (Mac: `set name of worksheet`) | the name Excel kept, or **refused** |
| `delete_sheet` | `sheet` | `Worksheet.Delete`; alerts are off (`DisplayAlerts`), so no confirmation is asked (Mac: `delete worksheet`) | none, or **refused** |
| `add_sheet` | `name`; `before` or `after` (a sheet's name; with neither, `Worksheets.Add` puts the sheet before the active one) | `Worksheets.Add` with `Before` or `After`, then the new sheet's `Name`; a name Excel does not accept is **refused**, and the sheet added for it is deleted again | the worksheets' names in order, or **refused** |
| `move_sheet` | `sheet`; `before` or `after` | `Worksheet.Move` with `Before` or `After` | the worksheets' names in order, or **refused** |
| `copy_range` | `range`; `destination`, a top-left cell or a range, on any sheet of the workbook; each may be cells or whole lines | `Range.Copy` with the destination (not through the clipboard) | none, or **refused** |
| `cut_range` | as for `copy_range` | `Range.Cut` with the destination | none, or **refused** |
| `copy_sheet` | `sheet`; `before` or `after` a sheet (not both), or neither | `Worksheet.Copy` with `Before` or `After`; with neither, `Worksheet.Copy` with no place, and the new workbook it makes is saved among the job's outputs (`<step id>-<its name>.xlsx`, or `copy_sheet-<its name>.xlsx` for a step without an `id`) and closed | the copy's name (`copy`) and the sheets in order, as `move_sheet` returns them; for a new workbook, its `workbook` name, `sheets`, `artifact` and `bytes`; or **refused** |
| `sheet_visibility` | `sheet`; `visibility`: `visible`, `hidden` or `very_hidden` | sets `Worksheet.Visible` (`xlSheetVisible`, `xlSheetHidden`, `xlSheetVeryHidden`) | the visibility read back, or **refused** |
| `tab_color` | `sheet`; `color`, as for `format`, or `null` for none | sets `Tab.Color`, or `Tab.ColorIndex` to `xlColorIndexNone` | the color read back (`null` for none), or **refused** |
| `standard_width` | `sheet`; `width`, in characters of the standard font, from 0 to 255 | sets `Worksheet.StandardWidth`, the sheet's default column width | `standard_width` as Excel keeps it, and the width before (`before`), or **refused** |
| `defined_name` | `name`; `sheet` for a sheet-level name (without it, the workbook's); `refers_to`, a formula such as `=Sheet1!$A$1` or `=0.05`, checked as the input files' formulas are ("Inputs a job may not carry"), or `delete: true`; with `refers_to`, `comment`, the name's comment (at most 255 characters) | `Names.Add` (`Workbook.Names` or `Worksheet.Names`) with the name and `RefersTo`, then `Name.Comment`; or `Name.Delete` | the name and `RefersTo` as Excel keeps them, its `comment`, and the earlier `RefersTo` when the name existed (`before`); none for a delete; or **refused** |
| `select_sheets` | `sheets`: a list of sheet names | activates the workbook and selects the sheets together (`Worksheets(Array(...)).Select`) | the selected sheets read back |
| `pivot_table` | `source` (a range with its header row); `destination` (one cell, on a sheet the workbook has); optional `name`; fields by their header text in `rows`, `columns` and `filters` (each field in one of them); `values`, a list of `{"field", "function"}` with `function` one of `sum`, `count`, `average`, `max`, `min`; optional `version`, 3 to 8 (6 when not given) | `PivotCaches.Create` from the source with the version, then `CreatePivotTable` at the destination; each field's `Orientation`; `AddDataField` and the data field's `Function` | the table's name, sheet, range (`TableRange2`, with the filter area), version, and its row, column, filter and value fields as Excel lists them |
| `refresh_pivot` | `pivot`, a pivot table's name (found on any sheet of the workbook, ignoring case); `how`: `table` (the default) or `cache` | `PivotTable.RefreshTable`, or `PivotTable.PivotCache().Refresh`; a name the workbook lacks makes the step fail. Windows only | the pivot table's `name` and `sheet`, `how`, and, after the refresh, its `range` (`TableRange2`) and its cache's `record_count`; or **refused** |
| `pivot_filter` | `pivot`, as for `refresh_pivot`; `field`, one of its fields; `type`, with the values it takes ("Pivot filter types", below), or `clear`: `label`, `value`, `date` or `all`; optional `allow_multiple`: `true` or `false` | `PivotTable.AllowMultipleFilters` if given, then `PivotField.PivotFilters.Add2`, or each of the field's filters of that kind deleted (`PivotFilter.Delete`; `ClearAllFilters` for `all`); a name the workbook lacks makes the step fail. Windows only | `pivot`, `field`, `allow_multiple`, the field's `filters` as Excel kept them (each `type`, its `XlPivotFilterType` number, `value1`, `value2`, `whole_day`, and `data_field` where it has one), `visible_items` (the field's labels the table shows) and the table's `range`; or **refused** |
| `pivot_settings` | `pivot`, as for `refresh_pivot`; `settings`, a list of 1 to 200 items ("Pivot settings", below), each setting the table's properties, or those of one field or data field | each item applied in order, its settings in the order given; a field, data field, item or table style the workbook lacks makes the step fail, naming the item. Windows only | `pivot`, the table's `range`, and `settings`: for each item, what it names (and the field's `name` after the step) and each property it set, as Excel kept it after the whole step (for an added data field, also its `function` and `caption`); or **refused**, with `refused_at` |
| `drill_down` | `range` (one cell: a pivot table's value or total) | `Range.ShowDetail` set to true (Show Details). Windows only | the `sheet` Excel added (`null` when it added none), its `used_range`, and its `table` (`name`, `range` and `style`; `null` when it has none); or **refused** |
| `slicer` | `pivot` (a pivot table's name), `field`, `sheet`; optional `style`, the name of a style the workbook has, built in or added (a name it lacks makes the step fail; case is ignored) | `SlicerCaches.Add2` for the pivot table's field, then `Slicers.Add` on the sheet, and the style set as `Slicer.Style` | the slicer cache's and the slicer's names (`cache`, `name`) and its `sheet`, and with a style, `style`, read back |
| `slicer_select` | `cache`, a slicer cache's name (as `slicer` returns it; case is ignored); `selected`, a list of item names, or `clear`: `true` | the named items' `SlicerItem.Selected` set to true, then every other item's to false; or `SlicerCache.ClearManualFilter`; a cache or an item the workbook lacks makes the step fail. Windows only | `cache`, `items` (a count), the items Excel keeps `selected`, and `filter_cleared`; or **refused** |
| `connect_slicer` | `slicer`, a slicer's name, as the `slicer` operation's result gives it (`name`), found on any sheet of the workbook, ignoring case; `sheet` and `pivot`, the sheet and the name of the pivot table to connect (ignoring case) | the slicer's cache found through the slicer, then `SlicerCache.PivotTables.AddPivotTable` with that pivot table; a slicer, sheet or pivot table the workbook lacks makes the step fail. Windows only, since Excel for Mac's scripting has no slicer cache | the cache's `name`, and `pivot_tables`: every pivot table the cache filters after the step, each its `sheet` and `name`; or **refused**, with Excel's error |
| `timeline` | `pivot`, as for `refresh_pivot`; `field` (a date field); `sheet`; optional `start` and `end`, together, as ISO dates such as `2026-01-31`; optional `style`, as for `slicer` | `SlicerCaches.Add2` with `xlTimeline`, `Slicers.Add` on the sheet, the style set as `Slicer.Style`, then `TimelineState.SetFilterDateRange`, with date values, then, if no filter is set, with the dates as month/day/year texts (in a job with regional settings, as the ISO dates themselves); when Excel then holds other dates than the step gave, the step fails. Windows only | the timeline's `cache` and `name`, its `sheet`, `start` and `end` as Excel kept them, `filter_type` (an `XlPivotFilterType` number), `set_as` (`dates` or `texts`, the form given last) and `filter_cleared`, and with a style, `style`, read back; or **refused** |
| `format` | `range`: cells, whole columns (such as `Sheet1!C:C`) or whole rows (such as `Sheet1!5:5`); any of: `number_format`; `font` with `name`, `bold`, `italic`, `size`, `underline` (`XlUnderlineStyle`: none, single, double, single and double accounting), `strikethrough`, `superscript`, `subscript`; `interior` with `pattern` (`XlPattern`, no gradient), `pattern_color` or `pattern_color_index`; `borders` by edge (`left`, `top`, `bottom`, `right`, `diagonal_down`, `diagonal_up`), each with `line_style` and `weight`; for the font, the interior and each edge, one of `color` (`r + 256 g + 65536 b`), `color_index` (the palette's 1 to 56, -4105 automatic, -4142 none) and `theme_color` (`XlThemeColor`, 1 to 12), with `tint` (-1 to 1, `TintAndShade`); `align` with `horizontal`, `vertical`, `wrap`, `shrink`, `indent` (0 to 250) and `orientation` (degrees from -90 to 90, or -4166, `xlVertical`); `locked`; `formula_hidden`. Names and value forms are `read_format`'s, so a format written can be read back | sets only what the step names, in this order whatever order the step gives: `NumberFormat`; the font's `Name`, `Bold`, `Italic`, `Size`, `Underline`, `Strikethrough`, `Superscript`, `Subscript`, then its color and `TintAndShade`; the interior's color and `TintAndShade`, its pattern color, then `Pattern`; each edge in the order above: `LineStyle`, `Weight`, color, `TintAndShade`; `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ShrinkToFit`, `IndentLevel`, `Orientation`; `Locked`; `FormulaHidden`. Borders are the range's own edges (`Range.Borders`): on several cells, `top` goes on the top row only | the settings applied, in that order, and in `rejected` each setting Excel refused, with its error `number` and `description`; a step with a refused setting is **refused**, and the others are still applied |
| `style` | `range` (cells or whole lines); `name`, a cell style's name | `Range.Style`. Windows only | `range`, and the `style` the range's first cell has after; or **refused** |
| `merge` | `range` (cells) | `Range.Merge`; alerts are off (`DisplayAlerts`), so Excel asks nothing about the values the merge covers | `merged` (`MergeCells` read back), `area` (the merge area of the range's first cell), and `changed`: each cell whose value differs after the merge, with its value before and after, typed as for `read` |
| `unmerge` | `range` (cells) | `Range.UnMerge` | as for `merge` |
| `custom_xml` | `xml`: XML text of at most 65,536 characters, with no document type, entity or XInclude (each could make the parser read another file) | `CustomXMLParts.Add` | the part's namespace and the workbook's count of parts |
| `add_note` | `range` (one cell); `text` (not empty, at most 32,767 characters) | `Range.AddComment`: a legacy note | the note's text and `author` (`Comment.Author`) as Excel holds them |
| `add_threaded_comment` | as for `add_note` | `Range.AddCommentThreaded`: a threaded comment | the comment's text and its `author`'s `name` (`CommentThreaded.Author.Name`) |
| `add_reply` | `range` (one cell, which has a threaded comment); `text`, as for `add_note` | `CommentThreaded.AddReply`; a cell without a threaded comment makes the step fail. Windows only | the reply's `text` and its `author`'s `name`, and the thread's count of `replies`; or **refused** |
| `clear` | `range` (cells, at most 1,000); `what`: `contents`, `formats`, `all`, `notes` or `hyperlinks` | the Clear menu's commands: `Range.ClearContents`, `ClearFormats`, `Clear`, `ClearComments` or `ClearHyperlinks` | `method`, and each cell `before` and `after`: `formula2`, `value2`, `number_format`, `style`, `bold`, `fill_pattern`, `fill_color`, `merge_area`, `format_conditions` (a count), `note`, `threaded_comment`, `hyperlink` (its address) |
| `replace` | `range` (cells or whole lines); `what`; `replacement` (may be empty); optional `look_at`: `part` or `whole`; `search_order`: `rows` or `columns`; `match_case` | `Range.Replace`, an option the step does not give not passed. First, each cell's text as it could be after the replace is checked as the input files' formulas are, and the step fails if any would be refused. Windows only | `range`, the cells `changed` (each `cell`, its `Formula2` `before` and `after`; at most 2,000, from the range's part within the used range) and their `count`; or **refused** |
| `sort` | `range` (cells or whole lines); `keys`, 1 to 64, each with `key` (one cell of the key's column or row, without a sheet's name), `order` (`ascending`, the default, or `descending`) and `sort_on`: `values` (the default), with `custom_order` (a list as text, such as `Low,Medium,High`) and `text_as_numbers`; `cell_color` or `font_color`, with `color` (as for `format`); or `icon`, with `icon` (`{"set": "3Arrows", "index": 1}`: a set as for `icon_set` and the icon's place in it, from 1). For a color or an icon, `ascending` puts it on top and `descending` on the bottom. Optional `header`: `guess`, `yes` or `no`; `match_case`; `orientation`: `rows` (the rows are sorted, top to bottom) or `columns` (left to right) | `Worksheet.Sort`: its fields cleared, `SortFields.Add` for each key with `SortOn`, then `SortOnValue.Color` or `SetIcon` for a color or an icon; `SetRange`; the options given; `Apply`. Windows only | `range`, the count of `keys`, `fields` (each field's `sort_on`, `order` and, for a color, `color`), `header`, `match_case` and `orientation`, as Excel kept them (`XlSortOn`, `XlSortOrder`, `XlYesNoGuess` and `XlSortOrientation` numbers); or **refused** |
| `autofilter` | `range` (the list, its header row first; cells or whole lines); alone, it turns the filter's drop-downs on. With `field` (the column's place in the range, from 1): `operator`: `and`, `or`, `top10_items`, `bottom10_items`, `top10_percent` or `bottom10_percent` (each of these four with a number as `criteria1`), `values` (with `values`, a list of texts), `cell_color` or `font_color` (with `color`, as for `format`), `dynamic` (with `dynamic`; "Dynamic filters", below), `no_fill` or `automatic_font_color`; `criteria1` and `criteria2` (text such as `>5`, or a number). Or `remove`: `true` | `Range.AutoFilter`, first with no arguments if the sheet has no filter, then with the field and its criteria; or `AutoFilterMode` set to false. Windows only | `auto_filter_mode`, the filter's `range`, `filters` (each `field` and `on`, and when on its `operator`, an `XlAutoFilterOperator` number, `criteria1` and `criteria2`) and `hidden_rows` (within the list's first 2,000 rows); for `remove`, `removed` (whether there was a filter) and `auto_filter_mode`; or **refused** |
| `freeze_panes` | `rows` and `columns`, the counts to freeze (both 0 to unfreeze); optional `sheet` | the sheet activated, `ActiveWindow.FreezePanes` set to false, the window scrolled to `A1`, `SplitColumn` and `SplitRow` set, then `FreezePanes` set to true. Windows only | `sheet`, `frozen`, `split_row` and `split_column`; or **refused** |
| `group` | `rows` or `columns` (one of them), as for `hide` | `Range.Group`. Windows only | the `rows` or `columns`, and the outline level of each (`levels`; at most 2,000); or **refused** |
| `ungroup` | as for `group` | `Range.Ungroup`. Windows only | as for `group` |
| `show_levels` | one or more of `row_levels` and `column_levels` (1 to 8) and `detail` (a summary row's or column's cell) with `show`: `true` or `false`; optional `sheet` | `Outline.ShowLevels`, then `Range.ShowDetail`. Windows only | the `hidden_rows` and `hidden_columns` of the used range (its first 2,000 of each); or **refused** |
| `outline_settings` | one or more of `summary_row` (`below` or `above`), `summary_column` (`right` or `left`) and `automatic_styles`; optional `sheet` | `Outline.SummaryRow`, `Outline.SummaryColumn` and `Outline.AutomaticStyles`. Windows only | the `sheet` and all three, as Excel kept them; or **refused** |
| `page_setup` | `sheet`; any of the properties under "Page setup", below | each property of `Worksheet.PageSetup` set, in the step's order; with a fit to pages, `Zoom` is set to false first. Windows only | `sheet` and each property given, read back as Excel gives it, with `zoom` too for a fit to pages; or **refused** |
| `protect` | `sheet`, with any of `password`, `drawing_objects`, `contents`, `scenarios`, `user_interface_only` and the flags under "Protection flags", below; or `workbook`: `true`, with any of `password`, `structure` (true when not given) and `windows` | `Worksheet.Protect` or `Workbook.Protect`, an argument the step does not give not passed. Windows only | what is protected, read back, never the password: for a sheet, `sheet`, `protect_contents`, `protect_drawing_objects`, `protect_scenarios`, `user_interface_only` and `allow` (every flag, named without `allow_`); for a workbook, `protect_structure` and `protect_windows`; or **refused** |
| `unprotect` | `sheet`, or `workbook`: `true`; optional `password` | `Worksheet.Unprotect` or `Workbook.Unprotect`. Windows only | as for `protect` |
| `try_edit` | `range` (one cell); `what`: `value` (with `value`: text, a number, `true` or `false`), `number_format`, `bold`, `insert_row`, `delete_row`, `insert_column` or `delete_column` | one edit through the object model, such as to see what protection allows: `Value2` set to the value, `NumberFormat` set to `0.00`, `Font.Bold` switched, or the cell's whole row or column inserted or deleted. Windows only | `what` and `done`; or **refused** |
| `add_hyperlink` | `range` (the anchor); `address`, an `http://`, `https://` or `mailto:` address, and/or `sub_address`, a place in the workbook (such as `Sheet2!A1` or a defined name, checked as the input files' formulas are); `screen_tip`; `text_to_display` (held to the cell-text rule: "Inputs a job may not carry") | `Worksheet.Hyperlinks.Add` with the anchor, address and sub-address, then `ScreenTip` and `TextToDisplay` | the link's `address`, `sub_address`, `screen_tip` and `text_to_display` as Excel keeps them, and the anchor cell's `formula2` and `style`, or **refused** |
| `add_table` | `range`; `has_headers`; `name`; `style`, a table style's name, or `""` for none | `ListObjects.Add` from the range (`xlSrcRange`, with `XlListObjectHasHeaders`), then `Name` and `TableStyle` | the table's `name`, `range` and `style` as Excel kept them, and its header row's texts (`headers`), or **refused** |
| `add_table_style` | `name`; `show_as`, one or more of `table`, `pivot`, `slicer`, `timeline`; `elements`, each `type`, an element kind ("Table style elements", below), each kind once, and `format`, `add_conditional_format`'s `font`, `interior` and `borders` groups (no number format) | `Workbook.TableStyles.Add(name)`; each `ShowAsAvailable...Style` (`ShowAsAvailableTableStyle`, `ShowAsAvailablePivotTableStyle`, `ShowAsAvailableSlicerStyle`, `ShowAsAvailableTimelineStyle`) set true for the kinds in `show_as` and false for the others; each element's settings applied in `add_conditional_format`'s order to its `Font`, `Interior` and `Borders`; a setting Excel refuses is listed while the others still apply. Windows only | the style's `name`, `show_as` read back, and `elements`, each its `type`, `has_format` and `format`, every setting read back by its dotted name (such as `font.bold`); with a refused setting, `rejected` (each its `element`, `field`, `number` and `description`) and the status **refused**; or **refused** |
| `table_totals` | `table`, a table's name (found on any sheet of the workbook, ignoring case); `show`: `true` or `false` | `ListObject.ShowTotals` set to `show`; a name the workbook lacks makes the step fail. Windows only | the table's `name`, `sheet`, `range` and `show_totals` as Excel kept them; with a total row, its `totals_range` and `totals`, one per column, each its `formula2` and `value` (typed as `read`'s `value2`); `totals` null without one; or **refused** |
| `convert_to_range` | `table`, as for `table_totals` | `ListObject.Unlist`; a name the workbook lacks makes the step fail. Windows only | the `sheet` and the `range` the table covered, read before; or **refused** |
| `fit_shapes` | optional `sheet` (the first worksheet by default); optional `shapes`, a list of shape names (every shape of the sheet by default) | for each shape, in the sheet's order (with `shapes`, each shape bearing one of the names, matched exactly, case included; every name is looked for before any shape changes): `TextFrame2.AutoSize` set to `msoAutoSizeShapeToFitText`, then `Width` and `Height` read; a shape without a text frame (Excel raises an error when its text frame is read) is skipped; a name the sheet lacks makes the step fail. Windows only | `fitted`, each `name`, `width` and `height` in points as Excel reports them, unrounded; `skipped`, the names of shapes without a text frame; or **refused**, with the shape's name in `refused_at` (the shapes before it stay fitted) |
| `add_conditional_format` | `range` (cells or whole lines); `type`, with its own keys: `cell_value` (`operator`: `between`, `not_between`, `equal`, `not_equal`, `greater`, `less`, `greater_or_equal`, `less_or_equal`; `formula1`; `formula2` for between and not between), `expression` (`formula1`), `top10` (`rank`, `percent`, `bottom`), `above_average` (`above`, `std_dev`), `unique_values`, `duplicate_values`, `text` (`text`; `text_operator`: `contains`, `not_contains`, `begins_with`, `ends_with`), `time_period` (`period`: `today`, `yesterday`, `last_7_days`, `this_week`, `last_week`, `last_month`, `tomorrow`, `next_week`, `next_month`, `this_month`), `blanks`, `no_blanks`, `errors`, `no_errors`, each of these with `format` and `stop_if_true`; `color_scale` (`points`: two or three, each a `type`, a `value` where the type needs one, and a `color`), `data_bar` (`min`, `max`: each a `type` and a `value`; `color`), `icon_set` (`icons`, an `XlIconSet` name without `xl`, such as `3Arrows`; `points`, one for each icon after the first, each a `type`, a `value` and an `operator`, `greater_or_equal` or `greater`; `reverse`; `show_icon_only`). A point's `type` is `number`, `min`, `max`, `percent`, `formula`, `percentile`, `auto_min` or `auto_max`. `format` takes `format`'s names for what a rule can set: `number_format`; `font` with `bold`, `italic`, `underline`, `strikethrough` and a color; `interior` with a color, `pattern` and a pattern color; `borders` `left`, `top`, `bottom` and `right`, each with `line_style` and a color. Formulas are checked as the input files' formulas are | the range's top-left cell selected first; `FormatConditions.Add` (with `Type`, `Operator`, `Formula1`, `Formula2`, `String`, `TextOperator` or `DateOperator`), or `AddTop10`, `AddAboveAverage`, `AddUniqueValues`, `AddColorScale`, `AddDatabar` or `AddIconSetCondition` and the rule's properties; then its formatting, in `format`'s order | the rule's `type` (`XlFormatConditionType`), `priority`, `applies_to`, the range's count of rules (`count`), the settings `applied`, and `formula1`, `formula2` and `text` where Excel reports them; a setting Excel refuses is in `rejected` and the step is **refused**, the others applied; or **refused** |
| `add_data_validation` | `range` (cells or whole lines); `type`: `any`, `whole`, `decimal`, `list`, `date`, `time`, `text_length` or `custom`; `operator`, as for `cell_value`, where the type takes one (between when not given); `formula1`, and `formula2` for between and not between (a list's values as text such as `Open,Closed`, or a reference); `alert_style`: `stop`, `warning` or `information`; `ignore_blank`; `in_cell_dropdown`; `input_title` and `error_title` (at most 32 characters); `input_message` (at most 255); `error_message` (at most 225); `show_input`; `show_error`. Formulas are checked as the input files' formulas are | the range's top-left cell selected first; `Range.Validation.Add` with the type, alert style, operator and formulas, then the properties the step gives; a validation the range already has is not removed first | the validation's `type`, `alert_style`, `operator` (where the type takes one), `formula1` and `formula2`, and each of the properties above, as Excel kept them, or **refused** |
| `add_picture` | `file`, one of the job's input pictures; `range` (one cell, whose top-left corner places the picture where `left` or `top` is not given); optional `left` and `top` in points on the sheet (0 to 169,000; by default the cell's own `Left` and `Top`), `width` and `height` in points (0.1 to 169,000); `compress`: `"default"`, `true` or `false` | `Worksheet.Shapes.AddPicture2` with the picture's path in the job folder, `LinkToFile` false and `SaveWithDocument` true (the picture is embedded, never linked), `left` and `top`, or the cell's `Left` and `Top` for one not given, the width and height given (-1 for one not given) and `Compress` (`msoPictureCompressDocDefault`, `msoPictureCompressTrue` or `msoPictureCompressFalse`). The picture is placed over the cells; no operation places a picture in a cell. Windows only | the shape's `name`, `id`, `left`, `top`, `width` and `height`, its `top_left_cell` and `bottom_right_cell`, and its `placement` (`XlPlacement`), as Excel kept them, or **refused** |
| `chart_axis` | `sheet` and `chart`, the name of a chart on that sheet (ignoring case); `axis`: `category` or `value`; optional `group`: `primary` (the default) or `secondary`; one or more of `minimum_scale`, `maximum_scale` (numbers), `major_unit`, `minor_unit` (numbers above 0), `reverse_plot_order` (`true` or `false`), `category_type` (`automatic`, `category` or `time`) and `number_format` (the tick labels', at most 255 characters) | `Chart.Axes(type, group)` of the chart's `ChartObject`, then each setting given, in the order the step gives them: `MinimumScale`, `MaximumScale`, `MajorUnit`, `MinorUnit`, `ReversePlotOrder`, `CategoryType` (`xlAutomaticScale`, `xlCategoryScale`, `xlTimeScale`) and `TickLabels.NumberFormat`; no `...IsAuto` property is set. A setting Excel refuses is listed while the others still apply; a sheet or chart the workbook lacks makes the step fail. Windows only | `sheet`, `chart`, `axis`, `group`; `applied`, the settings that took, in order; `values`, every one of the seven the axis has, read back after the step (`category_type` by the step's names), with `minimum_scale_is_auto`, `maximum_scale_is_auto`, `major_unit_is_auto` and `minor_unit_is_auto` where it has those; with a refused setting, `rejected` (each `field`, Excel's `number` and `description`) and the status **refused**; or **refused** for a chart without that axis |
| `read_chart` | `sheet`, and `chart`, the name of a chart on that sheet (a `ChartObject`, ignoring case); without `chart`, `sheet` names a chart sheet, and its chart is read; optional `max_points`, the most points read in the step over all series (1 to 10,000; 1,000 when not given) | each part of the chart read through the object model: the `ChartArea`, the `PlotArea`, the chart's title and legend and each legend entry, each axis `Chart.Axes(type, group)` gives (types category, value and series; groups primary and secondary), each axis's tick labels and title, and each series' points and their data labels, each by its `Left`, `Top`, `Width` and `Height` (and the plot area's `InsideLeft`, `InsideTop`, `InsideWidth` and `InsideHeight`), with the fonts' `Name` and `Size`, the axes' `MinimumScale`, `MaximumScale`, `MajorUnit`, `MinorUnit` and `TickLabelSpacing` with their `...IsAuto`, and the tick labels' `Orientation`. Nothing is selected, activated or set; a sheet or chart the workbook lacks makes the step fail. Windows only | every number as Excel gives it, unrounded (places, sizes and font sizes in points, an axis's scale and units in the axis's own units, its tick label spacing as a count of categories, and angles in degrees): `sheet`, `chart`; `chart_area` (`left`, `top`, `width`, `height`); `plot_area` (the same, and `inside_left`, `inside_top`, `inside_width`, `inside_height`); `title` (its box and `font`: `name`, `size`) when the chart has one; `legend` (its box, `font` and `entries`, each a box) when it has one; `axes`, one for each axis the chart has, each with its `type` (`category`, `value` or `series`), `group` (`primary` or `secondary`) and box; for a value axis, or a category axis that has a scale, `minimum_scale`, `maximum_scale`, `major_unit` and `minor_unit`, each with its `_is_auto`; for the others, `tick_label_spacing` and `tick_label_spacing_is_auto`; `tick_labels` (`orientation`: `automatic`, `horizontal`, `vertical`, `upward`, `downward` or an angle in degrees; `font`) unless the axis shows none; and `title` (its box and `font`) when it has one; `series`, each its `name` and `points`, each a box, with its `data_label`'s box when it has one; `points_read` and `points_capped` (whether `max_points` stopped the reading); and `refused`, only when Excel refused to give a property, each its `part`, `property`, `number` and `description` (the rest is still read, and the step is `ok`) |
| `add_smartart` | `layout`, a SmartArt layout's id (`urn:microsoft.com/office/officeart/...`), as `app`'s `smartart_layouts` lists them; `range`, one cell, whose top-left corner places the diagram where `left` or `top` is not given; optional `left` and `top` in points (0 to 169,000), and `width` and `height` in points (1 to 169,000; the two go together, Excel's own size without them); `nodes`, the top-level nodes, each a text or `{"text", "nodes"}` for a node with children (at most 200 nodes, 8 levels, 1,000 characters a text) | `Worksheet.Shapes.AddSmartArt` with the layout found by its id; the layout's sample nodes are deleted down to the first, which takes the first text; later top-level nodes come from `SmartArt.Nodes.Add`, a node's first child from `AddNode` below it and each next sibling from `AddNode` after the one before; each text is set as `TextFrame2.TextRange.Text`; a layout Excel lacks makes the step fail. Windows only | the shape's `name`, `left`, `top`, `width` and `height`; the `layout`'s `id`, `name` and `category`; and `nodes`, every node in Excel's order with its `level` and `text`, as Excel kept them; or **refused** |
| `view` | `sheet`, `zoom` (10 to 400), `select`, `scroll_row`, `scroll_column` | activates the sheet, sets the zoom first, then the selection and the top-left visible cell | the zoom, the visible range and the window's bounds |
| `capture_window` | `name` (a `.png`), `stable` (default true: wait until the window has settled, below; false: one shot at once), `regions` (`tabs`) | a picture of Excel's window, taken once the window has settled (below) | the picture, its size, the pixels per point and how it settled |
| `save_as` | `name`, `format`: `xlsx`, `xlsb`, `xls`, `csv`, `pdf`, `html`, `web_archive` | saves a copy (`SaveAs`; PDF: `ExportAsFixedFormat`); `xlsb` is Excel's binary workbook and `xls` the Excel 97-2003 format, both Windows only; alerts are off, so Excel asks nothing about what an `.xls` cannot hold, and it is dropped; the open workbook takes the copy's name, as in Excel (Mac: `save as`; `web_archive` is Excel for Mac's `HTML file format`, a single web archive file; Excel for Mac has no equivalent of `html`, a page with a folder of files) | the file, kept with the results; for `xls` also `check_compatibility`, the workbook's `CheckCompatibility` before the save |
| `reopen` | `name`, an `.xlsx`, `.xlsb` or `.xls` this job saved with `save_as` | the workbook closed without saving, and the saved copy opened in its place (`Workbooks.Open`, macros disabled, links not updated), for the steps after it; a copy the job did not save makes the step fail. Windows only | the workbook's `name` and the `file`; or **refused** |
| `person` | `message` (what the person is asked to do), `expect` (what they will see and how to answer it) | nothing: the job waits until the person at the machine says they are done | the person's note |
| `close` | `save`: false | closes the workbook without saving | none |

**Pivot filter types.** `pivot_filter`'s `type` is the name of one of Excel's `XlPivotFilterType`
constants without its `xl`, in lowercase with underscores (`top_count` is `xlTopCount`). A value is
text (1 to 255 characters) or a number; a date is an ISO date such as `2026-01-31`, given to Excel
as a month/day/year text, or, in a job with regional settings ("Regional settings", below), as the
ISO date itself. When Excel then holds other dates than the step gave, the step fails.

| `type` | arguments |
|---|---|
| `top_count`, `bottom_count`, `top_percent`, `bottom_percent`, `top_sum`, `bottom_sum`, `value_equals`, `value_does_not_equal`, `value_is_greater_than`, `value_is_greater_than_or_equal_to`, `value_is_less_than`, `value_is_less_than_or_equal_to` | `data_field` (a data field's name, such as `Sum of Amount`) and `value1` |
| `value_is_between`, `value_is_not_between` | `data_field`, `value1` and `value2` |
| `caption_equals`, `caption_does_not_equal`, `caption_begins_with`, `caption_does_not_begin_with`, `caption_ends_with`, `caption_does_not_end_with`, `caption_contains`, `caption_does_not_contain`, `caption_is_greater_than`, `caption_is_greater_than_or_equal_to`, `caption_is_less_than`, `caption_is_less_than_or_equal_to` | `value1` |
| `caption_is_between`, `caption_is_not_between` | `value1` and `value2` |
| `specific_date`, `not_specific_date`, `before`, `before_or_equal_to`, `after`, `after_or_equal_to` | `value1`, a date; optional `whole_day` (`true` or `false`) |
| `date_between`, `date_not_between` | `value1` and `value2`, dates; optional `whole_day` |
| `date_tomorrow`, `date_today`, `date_yesterday`, `date_next_week`, `date_this_week`, `date_last_week`, `date_next_month`, `date_this_month`, `date_last_month`, `date_next_quarter`, `date_this_quarter`, `date_last_quarter`, `date_next_year`, `date_this_year`, `date_last_year`, `year_to_date`, `all_dates_in_period_quarter1`, `all_dates_in_period_quarter2`, `all_dates_in_period_quarter3`, `all_dates_in_period_quarter4`, `all_dates_in_period_january`, `all_dates_in_period_february`, `all_dates_in_period_march`, `all_dates_in_period_april`, `all_dates_in_period_may`, `all_dates_in_period_june`, `all_dates_in_period_july`, `all_dates_in_period_august`, `all_dates_in_period_september`, `all_dates_in_period_october`, `all_dates_in_period_november`, `all_dates_in_period_december` | none; optional `whole_day` |

**Pivot settings.** An item of `pivot_settings`' `settings` that names no field sets the table's
properties. One with `field` (a source field, by its name or, once a caption has renamed it, its
source's name) sets that field's. One with `data_field` (a data field's name) or `add_data_field` (a
source field, first added with `PivotTable.AddDataField`, with the item's `caption` and `function`)
sets that data field's. Captions and the null and error strings are at most 255 characters.

| setting | values | property |
|---|---|---|
| **the table** | | |
| `row_axis_layout` | `compact`, `outline`, `tabular` | `PivotTable.RowAxisLayout`; read back from the row fields' forms (`mixed` when they differ, `null` with none) |
| `row_grand`, `column_grand`, `display_null_string`, `display_error_string`, `merge_labels` | `true` or `false` | `RowGrand`, `ColumnGrand`, `DisplayNullString`, `DisplayErrorString`, `MergeLabels` |
| `null_string`, `error_string` | text | `NullString`, `ErrorString` |
| `style` | a table style's name, or `""` for none | `TableStyle2` |
| `values_orientation` | `rows`, `columns` | `DataPivotField.Orientation` |
| `values_position` | a place, from 1 | `DataPivotField.Position` |
| **a field** | | |
| `orientation` | `hidden`, `rows`, `columns`, `filters` | `PivotField.Orientation` |
| `position` | a place, from 1 (not with `hidden`) | `Position` |
| `subtotals` | a list of `sum`, `count`, `average`, `max`, `min`, `product`, `count_nums`, `stdev`, `stdevp`, `var`, `varp`; or `automatic` alone; empty for none | `Subtotals` |
| `layout_form` | `tabular`, `outline` | `LayoutForm` |
| `subtotal_location` | `top`, `bottom` | `LayoutSubtotalLocation` |
| `compact_row`, `repeat_labels`, `blank_line`, `show_all_items`, `multiple_page_items` | `true` or `false` | `LayoutCompactRow`, `RepeatLabels`, `LayoutBlankLine`, `ShowAllItems`, `EnableMultiplePageItems` |
| `number_format`, `caption` | text | `NumberFormat`, `Caption` |
| `auto_sort` | `order` (`ascending` or `descending`) and optional `by` (the field itself, the default, or a data field's name) | `AutoSort`; read back from `AutoSortOrder` (`manual` for `xlManual`) and `AutoSortField` |
| `current_page` | an item's name, or `(All)` | `CurrentPage` |
| **a data field** | | |
| `function` | `sum`, `count`, `average`, `max`, `min`, `product`, `count_nums`, `stdev`, `stdevp`, `var`, `varp` | `Function` |
| `caption`, `number_format` | text | `Caption`, `NumberFormat` |
| `calculation` | `none`, `difference_from`, `percent_of`, `percent_difference_from`, `running_total`, `percent_of_row`, `percent_of_column`, `percent_of_total`, `index`, `percent_of_parent_row`, `percent_of_parent_column`, `percent_of_parent`, `percent_running_total`, `rank_ascending`, `rank_descending` | `Calculation` |
| `base_field` | a field's name | `BaseField` |
| `base_item` | with `base_field`: one of its items, `(previous)` or `(next)` | `BaseItem` |

**Dynamic filters.** `autofilter`'s `dynamic` names one of Excel's `XlDynamicFilterCriteria`:
`today`, `yesterday`, `tomorrow`, `this_week`, `last_week`, `next_week`, `this_month`, `last_month`,
`next_month`, `this_quarter`, `last_quarter`, `next_quarter`, `this_year`, `last_year`, `next_year`,
`year_to_date`; `q1`, `q2`, `q3`, `q4` (`xlFilterAllDatesInPeriodQuarter1` and so on); `january`,
`february`, `march`, `april`, `may`, `june`, `july`, `august`, `september`, `october`, `november`,
`december` (`xlFilterAllDatesInPeriodJanuary` and so on); `above_average` and `below_average`. The
others are the constant's name without its `xlFilter`.

**Page setup.** Each of `page_setup`'s properties has the name of Excel's `PageSetup` property,
written in lowercase with underscores (`left_margin` is `LeftMargin`).

| property | values |
|---|---|
| `orientation` | `portrait`, `landscape` |
| `paper_size` | an `XlPaperSize` number, 1 to 118 |
| `zoom` | a percentage, 10 to 400; not with a fit to pages |
| `fit_to_pages_wide`, `fit_to_pages_tall` | a count of pages from 1, or `false` for automatic |
| `left_margin`, `right_margin`, `top_margin`, `bottom_margin`, `header_margin`, `footer_margin` | points, 0 to 1,584 |
| `center_horizontally`, `center_vertically`, `print_gridlines`, `print_headings`, `black_and_white`, `draft` | `true` or `false` |
| `first_page_number` | a whole number, or -4105 (`xlAutomatic`) for automatic |
| `order` | `down_then_over`, `over_then_down` |
| `left_header`, `center_header`, `right_header`, `left_footer`, `center_footer`, `right_footer` | text as `PageSetup` takes it, codes such as `&P` included; at most 255 characters, and may be empty |
| `print_area`, `print_title_rows`, `print_title_columns` | a reference such as `A1:F40`, `$1:$2` or `$A:$B`, or `""` to clear it |

**Protection flags.** `protect` takes these for a sheet, each `true` or `false` and each an argument
of `Worksheet.Protect` (`allow_sorting` is `AllowSorting`): `allow_formatting_cells`,
`allow_formatting_columns`, `allow_formatting_rows`, `allow_inserting_columns`,
`allow_inserting_rows`, `allow_inserting_hyperlinks`, `allow_deleting_columns`,
`allow_deleting_rows`, `allow_sorting`, `allow_filtering` and `allow_using_pivot_tables`.

**Table style elements.** `add_table_style`'s element kinds are Excel's `XlTableStyleElementType`
names in lowercase with underscores, without `xl` (`header_row` is `xlHeaderRow`): `whole_table`,
`header_row`, `total_row` (also called `grand_total_row`), `first_column`, `last_column` (also
called `grand_total_column`), `row_stripe1`, `row_stripe2`, `column_stripe1`, `column_stripe2`,
`first_header_cell`, `last_header_cell`, `first_total_cell`, `last_total_cell`, `subtotal_column1`,
`subtotal_column2`, `subtotal_column3`, `subtotal_row1`, `subtotal_row2`, `subtotal_row3`,
`blank_row`, `column_subheading1`, `column_subheading2`, `column_subheading3`, `row_subheading1`,
`row_subheading2`, `row_subheading3`, `page_field_labels`, `page_field_values`; for slicers,
`slicer_unselected_item_with_data`, `slicer_unselected_item_with_no_data`,
`slicer_selected_item_with_data`, `slicer_selected_item_with_no_data`,
`slicer_hovered_unselected_item_with_data`, `slicer_hovered_selected_item_with_data`,
`slicer_hovered_unselected_item_with_no_data`, `slicer_hovered_selected_item_with_no_data`; and for
timelines, `timeline_selection_label`, `timeline_time_level`, `timeline_period_labels1`,
`timeline_period_labels2`, `timeline_selected_time_block`, `timeline_unselected_time_block`,
`timeline_selected_time_block_space`. A kind and its other name count as the same kind.

**Which machine can run a job.** A job runs only on a machine whose Excel can perform every
operation it uses. A job that uses an operation the machine's Excel lacks (on a Mac, `save_as` with
`format: "html"`, `"xlsb"` or `"xls"`) is rejected before Excel starts, with the operation named.
The "Mac:" notes say how to repeat a step by hand in Excel for Mac; they do not mean that every
operation has been run there.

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

## Regional settings

A job can run under another region's settings: `region` names the region, and `regional_settings`
changes single settings over it, or over the machine's stock en-US without one. Both are Windows'
form; a Mac rejects a job that has either. Only the values named change: Windows' own dialog also
rewrites the short date's order and separator (`iDate`, `sDate`) when the short date changes, so a
job that wants them changed names them too. A region's values are those Windows itself holds for it.
`Calendars\TwoDigitYearMax\1` is a value the machine's stock settings do not have; it is made for
the job and removed after it. The language of Windows and of Excel stays English, and Windows' code
page stays 1252.

Before every job, with regional settings or without, the runner compares every value of the key with
the machine's stock values, and refuses the job when one differs. For a job with regional settings
it then writes the values while no Excel runs: an Excel found running before a job is closed first,
as "An Excel running before or after a job" says, and the job is refused when one still runs after
that. It runs the job, compares the values again, and puts every value back, comparing each, before
it claims another job. A job whose values changed while it ran, or whose values could not all be put
back, is an `error`. A runner that stops while a job's values are set puts them back when it next
starts, or before its next job, whichever comes first; only the second is recorded, in that job's
`region_left_set`. When Excel starts, and again at the end, the runner reads Excel's own
`Application.International` and compares eight of its values (the country, the decimal, thousands
and list separators, the date and time separators, the currency symbol and the date order) with the
values the job runs under: with a whole region, a difference refuses the job; with single settings
it is recorded instead (`excel_differs`), since what Excel took is then what a capture measures.

Every call the runner makes into Excel's object model carries the English language id, in every job,
so a formula, a number format or a date in text that an operation gives Excel means the same under
every region. What a person does in Excel's window is read by the region. The operations fall on
either side as this table says; what a job gives a row read by the region is written in the region's
own form (under de-DE, `1,5` and `=SUM(1,5;2)`), and is still checked as "Inputs a job may not
carry" says.

| operation | its text is read |
|---|---|
| `type_keys`, `press_keys` (typed texts and pastes) | by the region, as a person's entry |
| `write` (`values`, `formulas`, `formulas2`), `set_text` | in English |
| `paste_text` (`Worksheet.Paste`) | in English, unlike a person's paste, which `press_keys` with a paste gives |
| `format`'s `number_format`, `read`'s `number_format` | in English; `read`'s `number_format_local` gives the region's form |
| `replace` | by the region |
| `autofilter`'s `criteria1` and `criteria2` | in English |
| `autofilter`'s `values` | as the cells show them, so by the region |
| `add_data_validation`'s and `add_conditional_format`'s `formula1` and `formula2` | by the region |
| `defined_name`'s `refers_to` | by the region |
| `pivot_filter` and `timeline` dates | as ISO dates in every region (see "Pivot filter types") |
| `pivot_filter` numbers | as numbers, the same in every region |
| `open` of a `.csv` | in English; with `local`, by the region, as a person's open |
| `open_text` | numbers by the region, dates in English |
| `save_as` with `format: "csv"` | written in English |
| `copy_text` | as the cells show them, so by the region |

**What a capture shows.** A capture's header holds `region` for a job with regional settings (none
for one without): its `name` (the region, or none), the `regional_settings` the job gave, `values`
(every value of the key as the job ran), `excel` (Excel's `Application.International` whole, at the
job's `start` and `end`) and `excel_differs` (each of the eight values where Excel reported
something other than the value set). The header's `environment.locale` is read under the job's
settings. `result.json` alone holds the rest: `region`'s `restored` (whether every value was put
back and found so), `international` (the whole of Excel's `Application.International` when it
started, in every job; for a job without regional settings no other record holds all of it, and the
header's `excel` has three of its values), and `region_left_set`, when a runner that stopped during
an earlier job had left regional settings in place and they were put back before this one.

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
user's, a job that uses the clipboard finds the machine in use, the machine's regional values differ
from its stock ones (in any job), an Excel still runs, after the runner has closed those it found,
when a job's regional values are to be written, or, once Excel has started, its maximized window
differs from the expected geometry or, for a job that gives a `region` without `regional_settings`,
Excel's own `International` differs from the region's values (with single settings that is recorded
in `excel_differs` instead); `error` when a step failed, with `failed_steps` naming each, or when a
job's regional values changed while it ran or could not all be put back; `timeout` for a step or job
past its limit (a hang: Excel is ended, and `hang` records what was found); `dialog` for a dialog of
Excel's that did not close; and `memory` for an Excel past its memory limit. It also holds whether
Excel was left clean (every workbook closed unsaved, settings restored, Excel quit: checked after
cleanup), `notes`, and per workbook its open time and each step's status (`ok`, `refused`, `error`),
seconds and result. What `press_keys`' `picture` items and its `alerts` record is also listed by
step for the whole job, in `press_keys_pictures` and `press_keys_boxes`, which keep it when a step
fails. It also records the SHA-256 of the manifest (`manifest_sha256`) and of each input file, with
its size in bytes (`inputs`, by file name, computed from the files the job received), and a
`header`: the fields a capture's header copies (below).

**An Excel running before or after a job.** On Windows, an Excel that is already running before a
job starts has its dialogs declined, its workbooks closed without saving and is quit, and
`result.json`'s `leftovers_before` records it; an Excel still running after the job is closed the
same way and recorded in `leftovers_after` (not for a job that needs a person, which leaves Excel to
the person). For each Excel found (`pid_index`, its order, not its process number): its open
`windows` and a `picture` of its window; its open dialogs (`boxes`), each read as `type_keys` reads
a dialog and declined without changing anything (No for a Yes/No dialog, Don't Update for Excel's
box about updating links, OK for a dialog with OK alone, otherwise Escape), with `pressed` and
`dismissed_by`; then, with alerts off (`DisplayAlerts`), its `workbooks` (each one's `name` and
`saved`, the `Saved` flag) closed without saving (`Workbook.Close`), listed in `closed`, and Excel
quit (`Application.Quit`, `quit`). An Excel that has not exited after a time is ended
(`force_quit`), and `exited` says whether it is gone. `escape_to_excel` records an Escape sent to
leave a cell in edit mode after a dialog, and `error` a close Excel did not answer.

When Excel raises an error for a structural edit (`insert`, `delete`, `rename_sheet`,
`delete_sheet`), a sheet or name change (`add_sheet`, `move_sheet`, `sheet_visibility`, `tab_color`,
`standard_width`, `defined_name`), a copy (`copy_range`, `cut_range`, `copy_sheet`), an added part
(`add_hyperlink`, `add_table`, `add_conditional_format`, `add_data_validation`, `add_picture`,
`add_smartart`), a chart's axis (`chart_axis`), a custom style (`add_table_style`), a change to a
table (`table_totals`, `convert_to_range`), shapes fitted to their text (`fit_shapes`), a change to
a pivot table or its slicers (`refresh_pivot`, `pivot_filter`, `pivot_settings`, `drill_down`,
`slicer_select`, `connect_slicer`, `timeline`) or a sheet operation (`freeze_panes`, `autofilter`,
`sort`, `page_setup`, `protect`, `unprotect`, `try_edit`, `reopen`, `group`, `ungroup`,
`show_levels`, `outline_settings`, `replace`, `style`, `add_reply`), the error is the step's result:
its status is `refused`, and its `error` gives the error's `number` (VBA's `Err.Number`) and
`description` (`Err.Description`, Excel's message). For a refused `pivot_settings`, `refused_at`
beside `error` names the setting, such as `settings[2].subtotals`, its items counted from 0; the
settings before it are not undone, and those after it are not tried. For a refused `fit_shapes`,
`refused_at` names the shape Excel refused. A `format` step with a setting Excel refuses is
`refused` too, with each refused setting in its `rejected` and the others applied; so is an
`add_conditional_format` or `add_table_style` step whose formatting Excel refuses in part, and a
`chart_axis` step with a setting Excel refuses. In each case the workbook's later steps still run,
so a later `save_as` saves the workbook as Excel left it. `set_text` records Excel's refusal per
cell instead: a cell Excel does not accept is `refused`, with its error, and the step is `ok`. A
refused `open` or `open_text` ends the workbook's steps, and with `"on_refused_open": "stop"` the
rest of the job's workbooks too. A sheet, a table, a pivot table or one of its fields or items, a
slicer, a slicer cache or one of its items, a chart, a shape, a table style, a threaded comment to
reply to, or a name to delete, that the workbook does not have, and a SmartArt layout that Excel
does not have, is an `error`, which ends the workbook's steps, as any other error does. A step
during which Excel's process ended, without the runner ending it, is an `error`, never `refused`,
whatever Excel's last error said; the workbook's later steps do not run.

**A busy Excel.** On Windows, a call into Excel's object model that Excel does not take because it
is busy (the error `0x80010001`, "Call was rejected by callee", or `0x8001010A`) did not run, so the
runner makes it again: after 0.05 s, then after waits that grow to 1 s each, until Excel takes it,
for at most 30 s in a step (5 s in `type_keys` and `press_keys`, and never more than a quarter of
the step's time limit) and at most 5 s at the job's start, in its cleanup and for an Excel found
running; past that, the first error stands. No other failure is repeated, since a call that failed
otherwise may have run. Within a job, before each repeat the runner checks, as it does before each
key, that no dialog of Excel's may be open, so nothing is sent while one may be. The checks whether
Excel is still editing a cell take its first answer. A step that met a busy Excel has `busy` in its
record: `calls` (the calls Excel did not take at first), `retries` (the repeats) and `seconds` (the
time they took); `result.json`'s own `busy` adds them up over the job, with `steps`, how many steps
met one. Neither is there when Excel took every call, and a capture's header does not carry either.

**What `press_keys` waits for.** A `press_keys` step that waited (see its row) records each wait in
its result's `key_tips`, in order: the `item` (its index in `keys`) and its `keys` (the text, the
key or chord, or `alt`), `found`, and `waited` (seconds). For a text, `found` is the key tip's keys
it matched, or null, with `tips_showing` (how many key tips were showing when the wait ended) and,
when key tips were showing but none matched, `missed` (true; the text is sent all the same). For a
key after a key tip, `found` is `menu` (a window of Excel's opened), `key tips` (new key tips
showed) or null (nothing opened). For Alt with a chart selected, `found` is `Chart Design` or null;
when the tab did not show within the first wait, the record also holds the ribbon's `tabs` as last
read, the `selection` (the type of what is selected), the `chart`'s name, and `reselected` for the
click. The result's `reselected` lists the clicks of the step: each one's `item`, `clicked` (whether
the click was sent), `point` (`points`, the place on the sheet in points; `pixel`, on the screen;
`window_rect`, Excel's window on the screen; `before` and `after`, the pictures' files),
`tabs_before` and `tabs_after` (the ribbon's tabs before and after the click), `found` and `waited`.
Two lists in `result.json` keep the waits that did not find what they looked for, also when a step
fails: `key_tips_missed` (each `step`, the `keys` and the key tips showing, `tips`) and
`ribbon_waits_missed` (each `step` and the record of the Alt wait above). Like the other window
pictures, the click's pictures stay out of a package's repository.

**When Excel ends during a job.** `result.json` holds `crash` only when Excel's process ended during
the job without the runner ending it: the `step` during which it ended and Excel's process id
(`pid`), and what the operating system recorded of the crash. On Windows that is the system's
application error event (`application_error`: among its fields the faulting `module`, its
`module_version`, the `exception_code` and the `fault_offset`) and Windows Error Reporting's event
for it (`error_reporting`); on a Mac, what the system's crash reporting left. Like the rest of the
machine's record outside the header, `crash` is the runner's output for the person who ran the job:
a capture's header does not carry it, and a package does not commit it.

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

**A capture's header.** A package copies `result.json`'s `header` whole into its capture's header.
It holds the format version (`format`), the version of the program that ran the job
(`runner_version`), the `job_id`, `manifest_sha256`, `inputs`, `addins` (for each add-in checked
when Excel started, its `name`, `file` (the file's name, such as `EUROTOOL.XLAM`, never its path),
`installed_before` and `installed`; absent from headers written before the field existed), `region`
for a job with regional settings ("What a capture shows", under "Regional settings"), and
`environment`, the machine's record:

| field | what |
|---|---|
| `windows` or `macos` | the operating system's version and build, the architecture; the Windows edition, or the Mac's light or dark appearance |
| `office` | on Windows, Office's version, its installed platform, the license product and the update channel |
| `excel` | the version; the full build (`build`, text on both platforms: on Windows the version Office's installation reports, such as `16.0.19000.20000`; on a Mac Excel's bundle version, `CFBundleVersion`, which is the version and the number About Excel shows in parentheses, joined by a dot, such as `16.115.26110837` for what Excel > About Excel shows as `16.115 (26110837)`), and on Windows also Excel's own build number (`build_number`, such as `19000`); the update channel (on a Mac; on Windows it is in `office`), the operating system as Excel reports it, the calculation version, the standard font and size, the decimal and thousands separators and whether the system's are used, three of Excel's `Application.International` values (`international`: the decimal separator, the list separator and the country), and the process architecture |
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

Read the manifest top to bottom. When the capture's header has `region`, first set the Windows
account's regional settings to its `values`, before Excel starts, and put them back afterwards. For
each workbook: open the file (alerts off, links not updated), do each step in Excel as the table
says, and close without saving. For a window capture, maximize Excel's window and wait until the
cells have stopped changing. To confirm that you start from the same files, compare the SHA-256 of
each regenerated input with the capture header's `inputs`. Compare what you get with the committed
capture, field by field, keeping in mind the machine's record: a different Excel build, display
scaling or locale can change what Excel displays.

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
| workbooks Excel builds | xlio's cell formats, as Excel saves them (its capture [`style_apply.tsv`](https://github.com/sheetmill/xlio/blob/cedff7709d84603ecd6418a6b568b62d509f310c/tests/captures/windows/style_apply.tsv)); in the same way: pivot tables, their layouts, totals, styles, data fields and filters, refreshed, and the records behind a value; slicers, their selections and the pivot tables they filter, and timelines; custom XML parts; notes, threaded comments and their replies; hyperlinks; tables, their total rows and tables converted to ranges; shapes fitted to their text; SmartArt diagrams; chart axes; custom table, pivot table, slicer and timeline styles, and the styles slicers and timelines use; conditional formats; data validation; pictures; cells and sheets copied or moved; default column widths; column and row formats; hidden columns and rows; merged cells; cell styles; replaced text; sorted ranges; filters; frozen panes; outlines; page setup; protection; sheets in order, with their visibility, tab colors and selection; defined names | `open`, `format` (or `pivot_table`, `refresh_pivot`, `pivot_filter`, `pivot_settings`, `drill_down`, `slicer`, `slicer_select`, `connect_slicer`, `timeline`, `custom_xml`, `hide`, `merge`, `unmerge`, `add_sheet`, `move_sheet`, `sheet_visibility`, `tab_color`, `standard_width`, `defined_name`, `select_sheets`, `add_note`, `add_threaded_comment`, `add_reply`, `clear`, `style`, `replace`, `sort`, `autofilter`, `freeze_panes`, `group`, `ungroup`, `show_levels`, `outline_settings`, `page_setup`, `protect`, `unprotect`, `try_edit`, `reopen`, `add_hyperlink`, `add_table`, `add_conditional_format`, `add_data_validation`, `add_picture`, `add_smartart`, `chart_axis`, `add_table_style`, `table_totals`, `convert_to_range`, `fit_shapes`, `copy_range`, `cut_range`, `copy_sheet`, `press_keys`), `save_as` xlsx | the saved copies |
| text entered | xlrecalc's formulas, assigned and kept in Excel's file form (its capture [`formula_bar.tsv`](https://github.com/sheetmill/xlrecalc/blob/e49aaf3de8ef675a460bfed390becaa9ca54a301/tests/captures/windows/formula_bar.tsv)); in the same way, what Excel stores for typed and pasted text | `open`, `type_keys`, `set_text`, `paste_text`, `save_as` xlsx | the step results and the saved copies |
| chart layouts | the place and size of each part of a chart, as Excel reports them | `open`, `read_chart` (with `chart_axis` or `view` where a capture needs them) | the step results |

The manifest names inputs by file name only, and the generator recreates them; the header's
`inputs` lets a reader confirm that the regenerated files are the ones the job opened.

Some results are people's names: `app`'s `user_name` (`Application.UserName`), `workbook`'s `author`
and `last_author` (`BuiltinDocumentProperties`), and the authors `add_note`, `add_threaded_comment`
and `add_reply` return (`Comment.Author`, `CommentThreaded.Author.Name`). A package keeps them out
of what it commits, as the header keeps out everything that identifies the machine, and records only
which of these properties a name came from. The pictures a job takes of Excel's windows and dialogs
(`capture_window`, `press_keys`' `windows`, `pictures`, `boxes` and `reselected`,
`press_keys_left_open`, the `dialogs` `type_keys` pictures, and the windows pictured in
`leftovers_before` and `leftovers_after`, which can show a workbook the person at the machine had
open) can show the machine's folders, as a file dialog does; like other window pictures, they stay
out of a package's repository.

## Versions

- **1** (2026-11-21): the first version. None of the changes below changes what a committed manifest
  asks for, and manifests keep `"schema": 1`. Some reject or refuse what an earlier version
  accepted: inputs and texts the 2026-12-11 entry lists as refused, `read`'s `display` (2026-12-11),
  `addins` with a workbook opened by the shell (2026-12-17), and a machine whose regional values are
  not its stock ones (2026-12-24); and since 2026-12-24 a date filter or timeline step fails when
  Excel holds other dates than it gave. No committed manifest uses `read`'s `display` or `addins`
  with a workbook opened by the shell.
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
  - 2026-12-11: operations on pivot tables (`refresh_pivot`, `pivot_filter`, `pivot_settings`,
    `drill_down`), on slicers (`slicer_select`, `timeline`) and on sheets (`freeze_panes`,
    `autofilter`, `sort`, `page_setup`, `protect`, `unprotect`, `try_edit`, `reopen`, `group`,
    `ungroup`, `show_levels`, `outline_settings`, `replace`, `style`, `add_reply`), with Excel's
    refusal as the step's result; `addins` loads an add-in of Excel's own, with its code, and the
    header records it; `pivot_table` takes a `version`; `press_keys` takes `alerts`, recording each
    modal window that opens, and pictures the screen at a `picture` item, and its `select` without a
    sheet's name is on the step's `sheet` (it was on the first worksheet before: every published
    manifest with such a `select` either has no `sheet` or names the workbook's first worksheet, so
    both readings select the same cells); `copy_range`, `cut_range`, `press_keys`' `select`,
    `add_conditional_format` and `add_data_validation` take whole columns, whole rows and the whole
    sheet; more is refused in inputs and in the formulas and texts a manifest carries (the functions
    `TRANSLATE`, `DETECTLANGUAGE`, `IMPORTTEXT`, `IMPORTCSV`, `COPILOT`, `UNREGISTER` and the Excel
    4.0 functions listed, every dotted Excel 4.0 function in a defined name, macro and dialog
    sheets, linked data types and pictures from the web, and a formula in `add_hyperlink`'s
    `text_to_display`); and `read` no longer takes `display`, which no runner carried out.
  - 2026-12-14: `fit_shapes` resizes a sheet's shapes, or those named, to fit their text, and
    returns each one's width and height in points, unrounded, with the names of the shapes it
    skipped for having no text frame.
  - 2026-12-14: `add_smartart` adds a SmartArt diagram of a layout named by its id with the nodes
    and texts a job gives, read back as Excel kept them, and `app` lists the layouts;
    `add_table_style` adds a custom style and sets where it may be used and its elements' fonts,
    fills and borders, the slicer's and timeline's own elements included, each read back; and
    `slicer` and `timeline` take a style.
  - 2026-12-17: `connect_slicer` connects a slicer's cache to another pivot table, Windows only; a
    step during which Excel's process ended is an error, never a refusal; a job in which Excel ended
    records what the system recorded of it (`crash`), which stays out of what a package commits; and
    a job with `addins` that opens a workbook by the shell is rejected.
  - 2026-12-18: `chart_axis` sets a chart axis's scale, units, plot order, category type and tick
    labels' number format, each read back, Windows only.
  - 2026-12-21: `read_chart` reads the place and size of each part of a chart, its axes' scales, its
    points and its fonts, as Excel reports them (places, sizes and font sizes in points, scales and
    units in the axis's own units), without selecting or changing anything, Windows only.
  - 2026-12-21: `press_keys` waits for each key tip it presses and for what a key tip opens, and,
    with a chart selected, for the ribbon's Chart Design tab before Alt, clicking once on the
    chart's area when that tab does not show; it records the waits (`key_tips`, `reselected`,
    `key_tips_missed`, `ribbon_waits_missed`); and a box about updating links is declined by Don't
    Update.
  - 2026-12-24: a job can run under a region's settings (`region`) and single regional settings
    (`regional_settings`), Windows only, each value put back after the job and the region recorded
    in the header (`region`); every call into Excel's object model is made in English, so that an
    operation's text means the same in every region, and the page says which operations' texts are
    read by the region instead; `open` takes `local`; in every job, with regional settings or
    without, a job is refused when the machine's regional values differ from its stock ones, and a
    date filter or timeline step fails when Excel holds other dates than it gave, while only under
    regional settings are those dates given in ISO form; and a call a busy Excel did not take is
    made again, the step recording it (`busy`).
  - 2026-12-25: `save_as` takes `xlsb` (Excel's binary workbook) and `xls` (Excel 97-2003), Windows
    only, and `reopen` takes such a copy; saving as `xls` records the workbook's
    `CheckCompatibility` (`check_compatibility`); and a `regional_settings` value may not hold
    control characters or others that show nothing, the plain space and the no-break spaces U+00A0
    and U+202F excepted.

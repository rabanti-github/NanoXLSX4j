# Migration Guide v2.x to v3.0.0

## Introduction

NanoXLSX4j 3.x requires Java 21. The `ch.rabanti:nanoxlsx4j` Maven dependency brings in Core, Reader, and Writer. Applications can also depend on the individual artifacts. Applications using the module path can declare `requires ch.rabanti.nanoxlsx4j;` when they use the combined dependency.

This guide covers the legacy Java packages `ch.rabanti.nanoxlsx4j`, `ch.rabanti.nanoxlsx4j.exceptions`, `ch.rabanti.nanoxlsx4j.styles`, and `ch.rabanti.nanoxlsx4j.lowLevel`. The [migration journal](migration-journal.md) tracks the detailed review. [Dependency setup](README.md#maven-dependencies-for-3x)

The [`@InternalApi`](nanoxlsx4j-core/src/main/java/ch/rabanti/nanoxlsx4j/annotations/InternalApi.java) annotation marks declarations reserved for library implementation, even when Java visibility is `public`. Use the consumer APIs described below when migrating application code.

## Core classes

### Workbook

- Use [`WorkbookReader`](#reader) to load workbooks and [`WorkbookWriter`](#saving-workbooks) to save them. Both use static methods.
- Replace `workbook.WS` with `workbook.getShortener()`.
- Apply styles through `Cell.setStyle(style)` or `Worksheet.setStyle(addressOrRange, style)`. Use `Cell.removeStyle()` to clear a cell style. Workbook-level `addStyle`, `addStyleComponent`, and `removeStyle` have been removed.
- `getMruColors()` now returns `List<Color>` from `ch.rabanti.nanoxlsx4j.colors`. Code that stored or compared color strings needs to handle color objects. To add an entry, use `addMruColor(color)`.
- Use `setUseWorkbookProtection(boolean)` and `isUseWorkbookProtection()` for the protection flag. Read the lock settings with `isLockStructureIfProtected()` and `isLockWindowsIfProtected()`.
- `getWorkbookProtectionPassword()` now returns a password object. Read its text with `getPassword()` and its hash with `getPasswordHash()`. To assign a previously stored hash, call `setPasswordHash(hash)` on that object.
- Let the reader and writer handle import state, merged-cell resolution, and worksheet validation during file processing.

#### Saving workbooks

Import `ch.rabanti.nanoxlsx4j.writer.WorkbookWriter` from `nanoxlsx4j-writer`.

| 2.x | 3.x |
| --- | --- |
| `workbook.save()` | `WorkbookWriter.save(workbook)` |
| `workbook.saveAs(filename)` | `WorkbookWriter.saveAs(workbook, filename)` |
| `workbook.saveAsStream(stream)` | `WorkbookWriter.saveAsStream(workbook, stream)` |

The writer accepts a `Path` in `saveAs`. The two-argument stream overload closes the stream. Use `saveAsStream(workbook, stream, true)` when the caller owns the stream. Synchronous calls throw `java.io.IOException`.

The asynchronous writer methods return `CompletableFuture<Void>`. Choose the call that matches the destination.

| Destination | Async call |
| --- | --- |
| The workbook's configured filename | `WorkbookWriter.saveAsync(workbook)` |
| A filename or `Path` | `WorkbookWriter.saveAsAsync(workbook, "output.xlsx")` or `WorkbookWriter.saveAsAsync(workbook, Path.of("output.xlsx"))` |
| An output stream closed by the writer | `WorkbookWriter.saveAsStreamAsync(workbook, outputStream)` |
| An output stream owned by the caller | `WorkbookWriter.saveAsStreamAsync(workbook, outputStream, true)` |

Wait for the future to complete before using the saved output. If you pass `true` for stream ownership, keep the stream open until the future completes. See [Exceptions](#exceptions) for how async I/O failures are reported.

### Worksheet

- `getCells()` returns a read-only map keyed by cell address. Modify an existing cell through its setters. Use `addCell`, `addNextCell`, and `removeCell` to change which cells are present. Use `getCellValues()` to iterate over cells without string keys.
- Replace `getCell("A1")` with `getCell(new Address("A1"))`. For a map lookup, use `getCells().get("A1")`.
- `getSelectedCells()` now returns a list of ranges, initially empty. It replaces the older selection getters. To replace a selection, call `clearSelectedCells()` followed by `addSelectedCells(...)`. Use `removeSelectedCells(...)` to remove a specific address or range. Overlapping selections are merged.
- `getFirstCellAddress()`, `getLastCellAddress()`, `getFirstDataCellAddress()`, `getLastDataCellAddress()`, `firstCellByValue`, `firstOrDefaultCell`, `getAutoFilterRange()`, and the pane getters that could return `null` now return `Optional`. Handle an empty result with `orElse`, `ifPresent`, or another appropriate `Optional` operation. Use `setAutoFilter(range)` to configure an auto-filter from a range string.
- For worksheet protection, replace `isUseSheetProtection()` and `setUseSheetProtection(...)` with `getSheetProtection()` and `setSheetProtection(...)`. Use the password object returned by `getSheetProtectionPassword()` to read or set a stored hash.
- Replace `getSheetID()` and `setSheetID(...)` with `getSheetId()` and `setSheetId(...)`. Replace the `isShowing...` and `setShowing...` methods for grid lines, row and column headers, and the ruler with `isShow...` and `setShow...`.
- Use `mergeCells(new Range("A1:B2"))` when migrating a string-based merge. For raw split dimensions, use the three-argument `setSplit(leftWidth, topHeight, topLeftCell)`. Use the horizontal or vertical split helpers for a single split axis.
- The worksheet defaults are now `DEFAULT_WORKSHEET_COLUMN_WIDTH` and `DEFAULT_WORKSHEET_ROW_HEIGHT`. For the column limits, the current identifiers are `MIN_COLUM_NUMBER` and `MAX_COLUM_NUMBER`.

| Enum | Example in 2.x | Example in 3.x |
| --- | --- | --- |
| `CellDirection` | `ColumnToColumn`, `RowToRow` | `COLUMN_TO_COLUMN`, `ROW_TO_ROW` |
| `SheetProtectionValue` | `formatCells`, `insertHyperlinks`, `selectUnlockedCells` | `FORMAT_CELLS`, `INSERT_HYPERLINKS`, `SELECT_UNLOCKED_CELLS` |
| `WorksheetPane` | `bottomRight`, `topLeft` | `BOTTOM_RIGHT`, `TOP_LEFT` |
| `SheetViewType` | `normal`, `pageBreakPreview`, `pageLayout` | `NORMAL`, `PAGE_BREAK_PREVIEW`, `PAGE_LAYOUT` |

### Cell

- Replace `setStyle(style, unmanaged)` with the managed `setStyle(style)` operation. Use `removeStyle()` to clear the style.
- Existing `CellType` constants keep their Java names. Add an `ERROR` case when switching over cell types.
- Use `getFormula()` for formula metadata, including `getCachedValue()` and `getCachedValueType()`. A formula with a cached result still has cell type `FORMULA`.
- `AddressType` constants use uppercase Java names such as `DEFAULT`, `FIXED_ROW`, `FIXED_COLUMN`, and `FIXED_ROW_AND_COLUMN`. `AddressScope` now uses `ANY`, `SINGLE_ADDRESS`, `RANGE`, and `INVALID`.

### Address

`Address` is a Java record. Replace field reads `address.Column`, `address.Row`, and `address.Type` with `address.column()`, `address.row()`, and `address.type()`. To change a coordinate, create another address. For example, `new Address(address.column(), newRow, address.type())`. String addresses still use the constructor, as in `new Address("A15")`.

### Range

`Range` is a Java record. Replace `range.StartAddress` and `range.EndAddress` with `range.startAddress()` and `range.endAddress()`. You can still construct a range from `"A1:B2"` or two addresses.

### Column

Replace `setDefaultColumnStyle(style, unmanaged)` with `setDefaultColumnStyle(style)`. This applies the style through the supported style-management API.

### Metadata

`Metadata` stays in the main package. Use its `DEFAULT_APPLICATION_NAME` and `DEFAULT_APPLICATION_VERSION` constants where code previously needed the library's default application identity from `Version`.

### BasicFormulas

Rename the static methods to lower camel case. For example, `BasicFormulas.Sum(range)` becomes `BasicFormulas.sum(range)`. The corresponding names are `average`, `ceil`, `floor`, `max`, `median`, `min`, `round`, and `vLookup`.

### Shortener

Get the workbook's shorthand API through `workbook.getShortener()`. To select its worksheet, either set the workbook's current worksheet with `workbook.setCurrentWorksheet(worksheet)` or call `SetCurrentWorksheet(worksheet)` on the shortener.

### Styles

Create a `Style` or start with a preset from `BasicStyles`. Configure the style before assigning it to a cell, range, or column. The library can share assigned styles, so copy the style before modifying it if the change should affect only one target.

```java
Style style = BasicStyles.getBold();
style.getCurrentFont().setColorValue(Color.createRgb("003366"));
worksheet.setStyle("A1", style);
```

#### Style, AbstractStyle, and BasicStyles

- Use the `getCurrent...` and `setCurrent...` methods for the five components. For example, `style.getFont()` becomes `style.getCurrentFont()` and `style.setFill(fill)` becomes `style.setCurrentFill(fill)`. The same change applies to `Border`, `CellXf`, and `NumberFormat`.
- Use `copyStyle()` for a typed deep copy. Set the name explicitly on the copy if the application needs it. When creating a style, use `new Style()` or `new Style(name)` and let the library manage serialization order and internal identifiers.
- Presets such as `BasicStyles.Bold()`, `BasicStyles.BorderFrame()`, and `BasicStyles.DateFormat()` become `getBold()`, `getBorderFrame()`, and `getDateFormat()` on the same class. Use `getDottedFill0125()` for `DottedFill_0_125()`. The parameterized `font(...)` factory keeps its name.
- `AppendAnnotation` retains its package and field-level flags. To combine built-in formatting components, call `Style.append(component)` or `Style.append(otherStyle)`.

#### Font

- `getColorValue()` returns a `Color` from `ch.rabanti.nanoxlsx4j.colors`. Existing string color setters remain available. Replace `setColorTheme(index)` with `setColorValue(Color.createTheme(index))`. Use `setColorValue(index)` for an indexed color.
- `getCharset()` and `getFamily()` now return enums, and their setters take those enums. For example, replace the family code `"2"` with `Font.FontFamilyValue.SWISS`, and the charset code `"0"` with `Font.CharsetValue.ANSI`.
- Rename `Font.VerticalAlignValue` to `Font.VerticalTextAlignValue`. Use uppercase values such as `SUBSCRIPT` and `NONE`. Scheme values are now `MAJOR`, `MINOR`, and `NONE`. Underline values `u_single` and `u_double` become `SINGLE` and `DOUBLE`.
- Replace typed calls to `font.copy()` with `font.copyFont()`.

#### Border

- Border style constants use uppercase names. For example, `dashDot` becomes `DASH_DOT` and `s_double` becomes `DOUBLE`. Per-edge color getters and setters still use strings.
- Replace typed calls to `border.copy()` with `border.copyBorder()`. Use the edge-style getters when application code needs to inspect border styles.

#### Fill

- Use `getBackgroundColor()`, `getForegroundColor()`, and `getPatternFill()` in place of direct field access. The color getters now return `Color`. The foreground and background setters accept either `Color` or RGB strings.
- Replace the old indexed-color field and setter with `new Fill(index)` for an indexed solid fill or set the intended foreground or background explicitly with `Color.createIndexed(index)`.
- Replace `Fill.validateColor(...)` with `ch.rabanti.nanoxlsx4j.utils.Validators.validateColor(...)` if the application validates hex strings separately.
- Pattern constants use uppercase names, including `GRAY_0625` and `GRAY_125`. The fill targets are `FillType.PATTERN_COLOR` and `FillType.FILL_COLOR`.
- Replace typed calls to `fill.copy()` with `fill.copyFill()`.

#### CellXf

- Alignment, text break, and text direction enums use uppercase Java names. For example, `centerContinuous` becomes `CENTER_CONTINUOUS`, `wrapText` becomes `WRAP_TEXT`, and `vertical` becomes `VERTICAL`.
- Set rotation with `setTextRotation(degrees)`. The library computes the XLSX rotation representation during style processing. Replace typed calls to `cellXf.copy()` with `cellXf.copyCellXf()`.

#### NumberFormat

- Replace `getCustomFormatID()` and `setCustomFormatID(...)` with `getCustomFormatId()` and `setCustomFormatId(...)`. Use `CUSTOM_FORMAT_START_NUMBER` in place of `CUSTOMFORMAT_START_NUMBER`.
- Predefined format constants use uppercase names, such as `FORMAT_14`, `NONE`, and `CUSTOM`. Replace typed calls to `numberFormat.copy()` with `numberFormat.copyNumberFormat()`.
- `NumberFormat.tryParseFormatNumber(id)` returns a `NumberFormatEvaluation` record. Read it with `range()` and `formatNumber()`. If code built or modified evaluation results, construct a new record with `new NumberFormatEvaluation(range, formatNumber)`.
- Import `NumberFormat.FormatRange` in place of `NumberFormat.NumberFormatEvaluation.FormatRange`. Its values are `DEFINED_FORMAT`, `CUSTOM_FORMAT`, `INVALID`, and `UNDEFINED`.

#### Applying styles without a manager or repository

Apply formatting through `Cell.setStyle(style)`, `Worksheet.setStyle(addressOrRange, style)`, or `Column.setDefaultColumnStyle(style)`. This is the replacement for consumer code that registered styles through `StyleManager` or `StyleRepository`. The library manages style deduplication and XLSX style tables.

## Reader

### Workbook

Import `ch.rabanti.nanoxlsx4j.reader.WorkbookReader` from `nanoxlsx4j-reader`. Replace `Workbook.load(filename)` or `Workbook.load(stream)` with `WorkbookReader.load(filename)` or `WorkbookReader.load(stream)`. These methods throw `java.io.IOException`. The reader owns and closes the input stream.

`WorkbookReader.loadAsync(...)` returns a `CompletableFuture<Workbook>`. Pass a filename or an `InputStream`, with optional `ReaderOptions`.

```java
CompletableFuture<Workbook> reading = WorkbookReader.loadAsync("input.xlsx");
CompletableFuture<Void> saving = reading.thenCompose(
        workbook -> WorkbookWriter.saveAsAsync(workbook, "output.xlsx"));
```

For a stream with custom options, use `WorkbookReader.loadAsync(inputStream, options)`. The reader takes ownership of the stream and closes it when loading finishes. See [Exceptions](#exceptions) for how async I/O failures are reported.

### ImportOptions

Replace `ImportOptions` with `ch.rabanti.nanoxlsx4j.options.ReaderOptions` and pass it to `WorkbookReader.load(filename, options)` or `WorkbookReader.load(stream, options)`.

| 2.x | 3.x |
| --- | --- |
| `getDateFormat()` / `setDateFormat(...)` | `getDateTimeFormat()` / `setDateTimeFormat(...)` |
| `getTimeFormat()` / `setTimeFormat(...)` | `getTimeSpanFormat()` / `setTimeSpanFormat(...)` |
| `isEnforceDateTimesAsNumbers()`, `isEnforceEmptyValuesAsString()`, `isEnforcePhoneticCharacterImport()` | The corresponding `getEnforce...` methods |
| `GlobalType.Default`, `GlobalType.AllNumbersToDouble`, `GlobalType.EverythingToString` | `GlobalType.DEFAULT`, `GlobalType.ALL_NUMBERS_TO_DOUBLE`, `GlobalType.EVERYTHING_TO_STRING` |
| `ColumnType.Numeric`, `ColumnType.BigDecimal`, `ColumnType.Bool` | `ColumnType.NUMERIC`, `ColumnType.BIG_DECIMAL`, `ColumnType.BOOLEAN` |

The default locale is now `Locale.ROOT`. Review custom time patterns and use the duration format expected by `setTimeSpanFormat`. The former individual row and column dimension flags have no direct setter equivalents. Review the reader's `setEnforceStrictValidation(boolean)` option when the application requires strict input validation.

### Internal reader classes

The legacy `ch.rabanti.nanoxlsx4j.lowLevel` types were implementation classes. In 3.x, Reader and Writer export their facade packages through JPMS. Use the facade to load the workbook, then read the resulting objects from Core.

| Legacy use | Application code in 3.x |
| --- | --- |
| Construct `lowLevel.XlsxReader`, call `read()`, and retrieve `getWorkbook()` | Call `ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(filename, options)` or its input stream overload. Both return the loaded `Workbook`. |
| Read workbook or worksheet XML with `lowLevel.WorkbookReader` or `WorksheetReader` | Load the full workbook. Use `workbook.getWorksheets()` for sheet names, IDs, and visibility. Use `workbook.getCurrentWorksheet()` for the selected worksheet and the worksheet's getters for panes and cell data. |
| Extract document properties with `MetaDataReader` | Read `workbook.getWorkbookMetadata()` after loading. |
| Read shared strings by table index with `SharedStringsReader` | Read the resolved cell value with `cell.getValue()`. Raw shared-string table indexes are part of the file format. |
| Resolve styles through `StyleReader` and `StyleReaderContainer` | Read the applied style through `cell.getCellStyle()` or `column.getDefaultColumnStyle()`. Use `cell.getDataType()` to inspect the type resolved by Reader. |
| Read relationships or parse package XML with `RelationshipReader`, `ReaderUtils`, or `XmlDocument` | Use the workbook model for supported spreadsheet data. For applications that need raw ZIP entries, relationship IDs, or individual XML parts, keep that processing in a separate ZIP and XML layer. |

### Internal writer classes

Replace direct use of `lowLevel.XlsxWriter` with [`ch.rabanti.nanoxlsx4j.writer.WorkbookWriter`](#saving-workbooks). Set workbook and worksheet data through Core, then save to a file or stream. Package assembly, content types, and relationship generation are handled by Writer. The legacy `Packer` and `Packer.Relationship` have no supported direct replacement for inserting arbitrary package parts.

## Common

### Utils

- The old `Helper` class has been replaced by targeted APIs. Use `ch.rabanti.nanoxlsx4j.utils.DataUtils` for Excel date and time serial conversions. `getOADate` and `getOADateString` become `getOADateTime` and `getOADateTimeString`. `getDateFromOA`, `getOATime`, and `getOATimeString` keep their names on `DataUtils`.
- The worksheet dimension and split conversion methods are on `DataUtils`. Use `ch.rabanti.nanoxlsx4j.utils.ParserUtils.isNullOrEmpty` for the former string helper.
- The Excel date boundary constants on `DataUtils` use `LocalDateTime`. Use Java's `java.time` APIs for the removed `createDuration` and `parseTime` helpers. For example, construct a duration with `Duration.ofDays(days).plusHours(hours).plusMinutes(minutes).plusSeconds(seconds)`. Apply input validation separately if callers relied on the legacy component limits or `FormatException`.
- Replace `Helper.generatePasswordHash(password)` with `LegacyPassword.generateLegacyPasswordHash(password)` when interoperating with legacy workbook protection.
- Replace `Version.APPLICATION_NAME` and `Version.getVersion()` with `Metadata.DEFAULT_APPLICATION_NAME` and `Metadata.DEFAULT_APPLICATION_VERSION` when reading the default workbook application name or version.

### Exceptions

| 2.x exception | Migration in 3.x |
| --- | --- |
| `ch.rabanti.nanoxlsx4j.exceptions.IOException` | Use `java.io.IOException` in imports, `catch` clauses, and `throws` declarations for synchronous workbook I/O. If a multi-catch listed both I/O types, reduce it to a single `IOException` catch. Replace `getInnerException()` with `getCause()`. |
| `FormatException` | Keep the existing import. Replace `getInnerException()` with `getCause()`, which returns a `Throwable`. Malformed cell addresses still throw `FormatException` when parsed directly in Core. |
| `RangeException` | Keep the existing import. Out-of-bounds worksheet row or column coordinates still throw `RangeException`. |
| `StyleException` | Keep the existing import. Code that constructs it with a message and an exception still compiles. The cause parameter now accepts `Throwable`. |
| `WorksheetException` | Keep the existing import. Worksheet operations such as looking up an absent cell with `Worksheet.getCell(Address)` can still throw it. |

All four retained exceptions are unchecked. Each now supports the standard constructors with no arguments, a message, a message and cause, or a cause alone. The cause is available via `getCause()` and may be `null`.

At the reader boundary, parsing failures can be wrapped in `IOException`. Check its cause when a catch block previously expected a library-specific parsing error. `NotSupportedContentException` is an unchecked exception for unsupported content, such as an unsupported protection algorithm encountered during a read. Reader and Writer may encounter `PluginLoadingException` during plug-in discovery or initialization. When diagnosing a load failure, inspect the cause of an I/O wrapper for that exception.

For asynchronous calls, handle failures on the returned future. When using `join()`, inspect the cause of `CompletionException`. An I/O failure from `WorkbookReader.loadAsync(...)` is carried as `UncheckedIOException`, whose cause is the checked `IOException`. For `WorkbookWriter.saveAsync(...)` and the asynchronous save variants, the I/O failure is the `IOException` cause of `CompletionException`.

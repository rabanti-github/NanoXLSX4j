/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.math.BigDecimal;
import java.time.Duration;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.Date;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Column;
import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.enums.Errors;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Password;
import ch.rabanti.nanoxlsx4j.internal.interfaces.SortableMap;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PasswordWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.Comparators;
import ch.rabanti.nanoxlsx4j.utils.DataUtils;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlAttribute;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlUtils;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PlainText;

/**
 * Generates a worksheet XML part of an XLSX file.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.WORKSHEET_WRITER)
class WorksheetWriter
        implements ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WorksheetWriter, PluginWriter {

    private XmlElement worksheet;
    private Worksheet currentWorksheet;
    private PasswordWriter passwordWriter;
    private SortableMap sharedStrings;
    private ch.rabanti.nanoxlsx4j.internal.interfaces.writer.SharedStringWriter sharedStringWriter;
    private Workbook workbook;

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        this.workbook = workbook;
    }

    @Override
    public Worksheet getCurrentWorksheet() {
        return currentWorksheet;
    }

    @Override
    public void setCurrentWorksheet(Worksheet worksheet) {
        currentWorksheet = worksheet;
        Password passwordInstance = worksheet.getSheetProtectionPassword();
        passwordWriter = WriterPluginHandler.resolvePlugin(
                PluginUUID.PASSWORD_WRITER, PasswordWriter.class, new LegacyPasswordWriter());
        passwordWriter.init(PasswordType.WORKSHEET_PROTECTION, passwordInstance.getPasswordHash());
    }

    @Override
    public XmlElement getProperties() {
        return worksheet;
    }

    @Override
    public void init(BaseWriter baseWriter) {
        workbook = baseWriter.getWorkbook();
        sharedStringWriter = baseWriter.getSharedStringWriter();
        sharedStrings = sharedStringWriter.getSharedStrings();
    }

    @Override
    public void execute() {
        Worksheet current = currentWorksheet;
        current.recalculateAutoFilter();
        current.recalculateColumns();

        worksheet = XmlElement.createElement("worksheet");
        worksheet.addDefaultXmlNameSpace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        worksheet.addNameSpaceAttribute(
                "mc", "xmlns", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        worksheet.addNameSpaceAttribute(
                "x14ac", "xmlns", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
        worksheet.addAttribute("mc:Ignorable", "x14ac");

        if (current.getLastCellAddress().isPresent() && current.getFirstCellAddress().isPresent()) {
            Range dimension = new Range(
                    current.getFirstCellAddress().orElseThrow(), current.getLastCellAddress().orElseThrow());
            worksheet.addChildElementWithAttribute("dimension", "ref", dimension.toString());
        }
        if (!current.getSelectedCells().isEmpty()
                || current.getPaneSplitTopHeight().isPresent()
                || current.getPaneSplitLeftWidth().isPresent()
                || current.getPaneSplitAddress().isPresent()
                || current.isHidden()
                || current.getZoomFactor() != 100
                || current.getZoomFactors().size() > 1
                || !current.isShowGridLines()
                || !current.isShowRuler()
                || !current.isShowRowColumnHeaders()
                || current.getViewType() != Worksheet.SheetViewType.NORMAL) {
            worksheet.addChildElement(createSheetViewElement(current));
        }

        XmlElement sheetFormatProperties = worksheet.addChildElement("sheetFormatPr");
        if (!hasPaneSplitting(current)) {
            // TODO: Find the right calculation to compensate baseColWidth when using pane splitting.
            sheetFormatProperties.addAttribute(
                    "defaultColWidth", ParserUtils.toString(current.getDefaultColumnWidth()));
        }
        sheetFormatProperties.addAttribute(
                "defaultRowHeight", ParserUtils.toString(current.getDefaultRowHeight()));
        sheetFormatProperties.addAttribute(
                "baseColWidth", ParserUtils.toString(current.getDefaultColumnWidth()));
        sheetFormatProperties.addAttribute("dyDescent", "0.25", "x14ac");

        worksheet.addChildElement(createColsElement(current));
        XmlElement sheetData = worksheet.addChildElement("sheetData");
        sheetData.addChildElements(createRowElements(current));
        worksheet.addChildElement(createMergedCellsElement(current));
        worksheet.addChildElement(createSheetProtectionElement(current));
        current.getAutoFilterRange().ifPresent(range ->
                worksheet.addChildElementWithAttribute("autoFilter", "ref", range.toString()));

        WriterPluginHandler.handleInlineQueuePlugins(
                worksheet, workbook, PluginUUID.WORKSHEET_INLINE_WRITER, current.getSheetId());
    }

    @Override
    public void releaseXmlElement() {
        worksheet = null;
    }

    private static XmlElement createMergedCellsElement(Worksheet worksheet) {
        if (worksheet.getMergedCells().isEmpty()) {
            return null;
        }
        XmlElement mergeCells = XmlElement.createElementWithAttribute(
                "mergeCells", "count", ParserUtils.toString(worksheet.getMergedCells().size()));
        for (Range range : worksheet.getMergedCells().values()) {
            mergeCells.addChildElementWithAttribute("mergeCell", "ref", range.toString());
        }
        return mergeCells;
    }

    private XmlElement createSheetViewElement(Worksheet worksheet) {
        XmlElement sheetViews = XmlElement.createElement("sheetViews");
        XmlElement sheetView = sheetViews.addChildElementWithAttribute("sheetView", "workbookViewId", "0");
        if (workbook.getSelectedWorksheet() == worksheet.getSheetId() - 1 && !worksheet.isHidden()) {
            sheetView.addAttribute("tabSelected", "1");
        }
        if (worksheet.getViewType() != Worksheet.SheetViewType.NORMAL) {
            if (worksheet.getViewType() == Worksheet.SheetViewType.PAGE_LAYOUT) {
                sheetView.addAttribute("showRuler", worksheet.isShowRuler() ? "1" : "0");
                sheetView.addAttribute("view", "pageLayout");
            } else if (worksheet.getViewType() == Worksheet.SheetViewType.PAGE_BREAK_PREVIEW) {
                sheetView.addAttribute("view", "pageBreakPreview");
            }
        }
        if (!worksheet.isShowGridLines()) {
            sheetView.addAttribute("showGridLines", "0");
        }
        if (!worksheet.isShowRowColumnHeaders()) {
            sheetView.addAttribute("showRowColHeaders", "0");
        }
        sheetView.addAttribute("zoomScale", ParserUtils.toString(worksheet.getZoomFactor()));
        for (Map.Entry<Worksheet.SheetViewType, Integer> scaleFactor : worksheet.getZoomFactors().entrySet()) {
            if (scaleFactor.getKey() == worksheet.getViewType()) {
                continue;
            }
            switch (scaleFactor.getKey()) {
                case NORMAL -> sheetView.addAttribute(
                        "zoomScaleNormal", ParserUtils.toString(scaleFactor.getValue()));
                case PAGE_BREAK_PREVIEW -> sheetView.addAttribute(
                        "zoomScaleSheetLayoutView", ParserUtils.toString(scaleFactor.getValue()));
                case PAGE_LAYOUT -> sheetView.addAttribute(
                        "zoomScalePageLayoutView", ParserUtils.toString(scaleFactor.getValue()));
            }
        }
        sheetView.addChildElements(createPaneElements(worksheet));
        if (!worksheet.getSelectedCells().isEmpty()) {
            XmlElement selection = sheetView.addChildElement("selection");
            selection.addAttribute("activeCell", worksheet.getSelectedCells().getFirst().startAddress().toString());
            StringBuilder references = new StringBuilder(worksheet.getSelectedCells().size() * 4);
            for (int index = 0; index < worksheet.getSelectedCells().size(); index++) {
                if (index > 0) {
                    references.append(' ');
                }
                references.append(worksheet.getSelectedCells().get(index));
            }
            selection.addAttribute("sqref", references.toString());
        }
        return sheetViews;
    }

    private static boolean hasPaneSplitting(Worksheet worksheet) {
        return worksheet.getPaneSplitLeftWidth().isPresent()
                || worksheet.getPaneSplitTopHeight().isPresent()
                || worksheet.getPaneSplitAddress().isPresent();
    }

    private XmlElement createSheetProtectionElement(Worksheet worksheet) {
        if (!worksheet.getSheetProtection()) {
            return null;
        }

        Map<Worksheet.SheetProtectionValue, Integer> lockingValues = new LinkedHashMap<>();
        List<Worksheet.SheetProtectionValue> permissions = worksheet.getSheetProtectionValues();
        addLockWhenAbsent(lockingValues, permissions, Worksheet.SheetProtectionValue.OBJECTS);
        addLockWhenAbsent(lockingValues, permissions, Worksheet.SheetProtectionValue.SCENARIOS);

        boolean allowSelectLocked = permissions.contains(Worksheet.SheetProtectionValue.SELECT_LOCKED_CELLS);
        boolean allowSelectUnlocked = permissions.contains(Worksheet.SheetProtectionValue.SELECT_UNLOCKED_CELLS);
        if (allowSelectLocked && !allowSelectUnlocked) {
            // Excel's UI does not expose this combination; allowing both matches the reference behavior.
            allowSelectUnlocked = true;
        }
        if (!allowSelectLocked) {
            lockingValues.put(Worksheet.SheetProtectionValue.SELECT_LOCKED_CELLS, 1);
        }
        if (!allowSelectUnlocked) {
            lockingValues.put(Worksheet.SheetProtectionValue.SELECT_UNLOCKED_CELLS, 1);
        }

        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.FORMAT_CELLS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.FORMAT_COLUMNS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.FORMAT_ROWS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.INSERT_COLUMNS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.INSERT_ROWS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.INSERT_HYPERLINKS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.DELETE_COLUMNS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.DELETE_ROWS);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.SORT);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.AUTO_FILTER);
        addPermissionWhenPresent(lockingValues, permissions, Worksheet.SheetProtectionValue.PIVOT_TABLES);

        XmlElement sheetProtection = XmlElement.createElement("sheetProtection");
        for (Map.Entry<Worksheet.SheetProtectionValue, Integer> entry : lockingValues.entrySet()) {
            sheetProtection.addAttribute(
                    getSheetProtectionName(entry.getKey()), ParserUtils.toString(entry.getValue()));
        }
        if (passwordWriter.passwordIsSet()) {
            sheetProtection.addAttributes(passwordWriter.getAttributes());
        }
        sheetProtection.addAttribute("sheet", "1");
        return sheetProtection;
    }

    private static void addLockWhenAbsent(
            Map<Worksheet.SheetProtectionValue, Integer> values,
            List<Worksheet.SheetProtectionValue> permissions,
            Worksheet.SheetProtectionValue value
    ) {
        if (!permissions.contains(value)) {
            values.put(value, 1);
        }
    }

    private static void addPermissionWhenPresent(
            Map<Worksheet.SheetProtectionValue, Integer> values,
            List<Worksheet.SheetProtectionValue> permissions,
            Worksheet.SheetProtectionValue value
    ) {
        if (permissions.contains(value)) {
            values.put(value, 0);
        }
    }

    private static String getSheetProtectionName(Worksheet.SheetProtectionValue protection) {
        return switch (protection) {
            case OBJECTS -> "objects";
            case SCENARIOS -> "scenarios";
            case FORMAT_CELLS -> "formatCells";
            case FORMAT_COLUMNS -> "formatColumns";
            case FORMAT_ROWS -> "formatRows";
            case INSERT_COLUMNS -> "insertColumns";
            case INSERT_ROWS -> "insertRows";
            case INSERT_HYPERLINKS -> "insertHyperlinks";
            case DELETE_COLUMNS -> "deleteColumns";
            case DELETE_ROWS -> "deleteRows";
            case SELECT_LOCKED_CELLS -> "selectLockedCells";
            case SORT -> "sort";
            case AUTO_FILTER -> "autoFilter";
            case PIVOT_TABLES -> "pivotTables";
            case SELECT_UNLOCKED_CELLS -> "selectUnlockedCells";
        };
    }

    private static List<DynamicRow> getSortedSheetData(Worksheet worksheet) {
        List<Cell> cells = new ArrayList<>(worksheet.getCellValues());
        cells.sort(Comparator.naturalOrder());
        Map<Integer, DynamicRow> rows = new HashMap<>();
        for (Cell cell : cells) {
            rows.computeIfAbsent(cell.getRowNumber(), DynamicRow::new).cellDefinitions().add(cell);
        }
        for (Integer rowNumber : worksheet.getRowHeights().keySet()) {
            rows.computeIfAbsent(rowNumber, DynamicRow::new);
        }
        for (Integer rowNumber : worksheet.getHiddenRows().keySet()) {
            rows.computeIfAbsent(rowNumber, DynamicRow::new);
        }
        List<DynamicRow> output = new ArrayList<>(rows.values());
        output.sort(Comparator.comparingInt(DynamicRow::rowNumber));
        return output;
    }

    private static List<XmlElement> createPaneElements(Worksheet worksheet) {
        if (!hasPaneSplitting(worksheet)) {
            return null;
        }
        List<XmlElement> elements = new ArrayList<>(2);
        XmlElement pane = XmlElement.createElement("pane");
        boolean applyXSplit = false;
        boolean applyYSplit = false;
        if (worksheet.getPaneSplitAddress().isPresent()) {
            boolean freeze = worksheet.getFreezeSplitPanes().orElse(false);
            Address splitAddress = worksheet.getPaneSplitAddress().orElseThrow();
            int xSplit = splitAddress.column();
            int ySplit = splitAddress.row();
            if (xSplit > 0) {
                pane.addAttribute(
                        "xSplit", ParserUtils.toString(
                                freeze ? xSplit : calculatePaneWidth(worksheet, xSplit))
                );
                applyXSplit = true;
            }
            if (ySplit > 0) {
                pane.addAttribute(
                        "ySplit", ParserUtils.toString(
                                freeze ? ySplit : calculatePaneHeight(worksheet, ySplit))
                );
                applyYSplit = true;
            }
            if (freeze && applyXSplit && applyYSplit) {
                pane.addAttribute("state", "frozenSplit");
            } else if (freeze) {
                pane.addAttribute("state", "frozen");
            }
        } else {
            if (worksheet.getPaneSplitLeftWidth().isPresent()) {
                pane.addAttribute(
                        "xSplit", ParserUtils.toString(DataUtils.getInternalPaneSplitWidth(
                                worksheet.getPaneSplitLeftWidth().orElseThrow()))
                );
                applyXSplit = true;
            }
            if (worksheet.getPaneSplitTopHeight().isPresent()) {
                pane.addAttribute(
                        "ySplit", ParserUtils.toString(DataUtils.getInternalPaneSplitHeight(
                                worksheet.getPaneSplitTopHeight().orElseThrow()))
                );
                applyYSplit = true;
            }
        }
        if ((applyXSplit || applyYSplit) && worksheet.getActivePane().isPresent()) {
            pane.addAttribute(
                    "activePane", switch (worksheet.getActivePane().orElseThrow()) {
                        case BOTTOM_LEFT -> "bottomLeft";
                        case BOTTOM_RIGHT -> "bottomRight";
                        case TOP_LEFT -> "topLeft";
                        case TOP_RIGHT -> "topRight";
                    }
            );
        }
        String topLeftCell = worksheet.getPaneSplitTopLeftCell().orElseThrow().getAddress();
        pane.addAttribute("topLeftCell", topLeftCell);
        elements.add(pane);

        if (applyXSplit && !applyYSplit) {
            elements.add(createPaneSelection("topRight", topLeftCell));
        } else if (applyYSplit && !applyXSplit) {
            elements.add(createPaneSelection("bottomLeft", topLeftCell));
        } else if (applyYSplit && applyXSplit) {
            elements.add(createPaneSelection(null, topLeftCell));
        }
        return elements;
    }

    private static XmlElement createPaneSelection(String pane, String topLeftCell) {
        XmlElement selection = XmlElement.createElement("selection");
        if (pane != null) {
            selection.addAttribute("pane", pane);
        }
        selection.addAttribute("activeCell", topLeftCell);
        selection.addAttribute("sqref", topLeftCell);
        return selection;
    }

    private static float calculatePaneHeight(Worksheet worksheet, int numberOfRows) {
        float height = 0;
        for (int row = 0; row < numberOfRows; row++) {
            height += DataUtils.getInternalRowHeight(
                    worksheet.getRowHeights().getOrDefault(row, Worksheet.DEFAULT_WORKSHEET_ROW_HEIGHT));
        }
        return DataUtils.getInternalPaneSplitHeight(height);
    }

    private static float calculatePaneWidth(Worksheet worksheet, int numberOfColumns) {
        float width = 0;
        for (int columnNumber = 0; columnNumber < numberOfColumns; columnNumber++) {
            Column column = worksheet.getColumns().get(columnNumber);
            width += DataUtils.getInternalColumnWidth(
                    column == null ? Worksheet.DEFAULT_WORKSHEET_COLUMN_WIDTH : column.getWidth());
        }
        // Keep the reference implementation's placeholder padding calculation.
        return DataUtils.getInternalPaneSplitWidth(width) + ((numberOfColumns - 1) * 0f);
    }

    private static XmlElement createColsElement(Worksheet worksheet) {
        XmlElement cols = null;
        for (Map.Entry<Integer, Column> entry : worksheet.getColumns().entrySet()) {
            Column column = entry.getValue();
            if (Comparators.compareDimensions(column.getWidth(), worksheet.getDefaultColumnWidth()) == 0
                    && !column.isHidden()
                    && column.getDefaultColumnStyle() == null) {
                continue;
            }
            if (cols == null) {
                cols = XmlElement.createElement("cols");
            }
            XmlElement col = cols.addChildElement("col");
            col.addAttribute("width", ParserUtils.toString(DataUtils.getInternalColumnWidth(column.getWidth())));
            String minMax = ParserUtils.toString(entry.getKey() + 1);
            col.addAttribute("max", minMax);
            col.addAttribute("min", minMax);
            col.addAttribute("customWidth", "1");
            if (column.isHidden()) {
                col.addAttribute("hidden", "1");
            }
            if (column.getDefaultColumnStyle() != null) {
                col.addAttribute(
                        "style", ParserUtils.toString(
                                column.getDefaultColumnStyle().getInternalId().orElseThrow())
                );
            }
        }
        return cols;
    }

    private XmlElement createRowElement(DynamicRow dynamicRow, Worksheet worksheet) {
        int rowNumber = dynamicRow.rowNumber();
        XmlElement row = XmlElement.createElementWithAttribute(
                "row", "r", ParserUtils.toString(rowNumber + 1));
        if (worksheet.getRowHeights().containsKey(rowNumber)
                && Comparators.compareDimensions(
                worksheet.getRowHeights().get(rowNumber), worksheet.getDefaultRowHeight()) != 0) {
            row.addAttribute("dyDescent", "0.25", "x14ac");
            row.addAttribute("customHeight", "1");
            row.addAttribute(
                    "ht", ParserUtils.toString(
                            DataUtils.getInternalRowHeight(worksheet.getRowHeights().get(rowNumber)))
            );
        }
        if (worksheet.getHiddenRows().getOrDefault(rowNumber, false)) {
            row.addAttribute("hidden", "1");
        }

        for (Cell cell : dynamicRow.cellDefinitions()) {
            String cellValue = null;
            XmlAttribute cellStyle = null;
            XmlAttribute cellType = null;
            XmlElement formulaElement = null;

            if (cell.getCellStyle() != null) {
                cellStyle = XmlAttribute.createAttribute(
                        "s", ParserUtils.toString(cell.getCellStyle().getInternalId().orElseThrow()));
            }
            switch (cell.getDataType()) {
                case BOOL -> {
                    cellType = XmlAttribute.createAttribute("t", "b");
                    cellValue = Boolean.TRUE.equals(cell.getValue()) ? "1" : "0";
                }
                case NUMBER -> {
                    cellType = XmlAttribute.createAttribute("t", "n");
                    cellValue = castNumber(cell.getValue());
                }
                case DATE -> cellValue = DataUtils.getOADateTimeString((Date) cell.getValue());
                case TIME -> cellValue = DataUtils.getOATimeString((Duration) cell.getValue());
                case STRING -> {
                    cellType = XmlAttribute.createAttribute("t", "s");
                    FormattableText text = cell.getValue() instanceof FormattableText formattableText
                            ? formattableText
                            : new PlainText(cell.getValue().toString());
                    cellValue = sharedStrings.add(text, ParserUtils.toString(sharedStrings.size()));
                    sharedStringWriter.setSharedStringsTotalCount(
                            sharedStringWriter.getSharedStringsTotalCount() + 1);
                }
                case FORMULA -> {
                    FormulaResult formula = createFormulaElement(cell);
                    formulaElement = formula.element();
                    cellValue = formula.value();
                    cellType = formula.type();
                }
                case ERROR -> {
                    cellValue = resolveErrorValue(cell.getValue());
                    cellType = XmlAttribute.createAttribute("t", "e");
                }
                case EMPTY, DEFAULT -> {
                    // Empty cells have neither a type attribute nor a value element.
                }
            }

            XmlElement cellElement = row.addChildElementWithAttribute("c", "r", cell.getCellAddress());
            cellElement.addAttribute(cellType);
            cellElement.addAttribute(cellStyle);
            cellElement.addChildElement(formulaElement);
            if (!ParserUtils.isNullOrEmpty(cellValue)) {
                cellElement.addChildElementWithValue("v", XmlUtils.sanitizeXmlValue(cellValue));
            }
        }
        return row;
    }

    private static String resolveErrorValue(Object value) {
        if (value instanceof FormulaError formulaError && formulaError != FormulaError.NO_ERROR
                && formulaError != FormulaError.UNKNOWN_ERROR) {
            return Errors.formulaErrorToString(formulaError);
        }
        if (value instanceof String errorText) {
            return Errors.tryParseFormulaError(errorText)
                    .map(Errors::formulaErrorToString)
                    .orElseGet(() -> Errors.formulaErrorToString(FormulaError.NAME));
        }
        return Errors.formulaErrorToString(FormulaError.NAME);
    }

    private static FormulaResult createFormulaElement(Cell cell) {
        FormulaData formula = cell.getFormula();
        XmlAttribute formulaType = XmlAttribute.createAttribute(
                "t", switch (formula.getType()) {
                    case DATA_TABLE -> "dataTable";
                    case SHARED -> "shared";
                    case ARRAY -> "array";
                    case NORMAL -> "normal";
                }
        );
        XmlAttribute formulaRange = formula.getFormulaRange() == null
                ? null
                : XmlAttribute.createAttribute("ref", formula.getFormulaRange());
        FormulaCache cache = resolveFormulaCachedValue(formula);
        XmlAttribute cellType = cache.type();

        String formulaExpression;
        DefinedName definedName = formula.getDefinedNameReference();
        if (definedName != null) {
            if (definedName.getError() != FormulaError.NO_ERROR) {
                cellType = XmlAttribute.createAttribute("t", "e");
            }
            formulaExpression = XmlUtils.sanitizeXmlValue(definedName.getName());
        } else {
            formulaExpression = XmlUtils.sanitizeXmlValue(formula.getExpression());
        }

        XmlElement formulaElement = null;
        if (formula.getMasterCellAddress() == null) {
            formulaElement = XmlElement.createElement("f");
            formulaElement.addAttribute(formulaType);
            formulaElement.addAttribute(formulaRange);
            formulaElement.setInnerValue(formulaExpression);
        }
        return new FormulaResult(formulaElement, cache.value(), cellType);
    }

    private static FormulaCache resolveFormulaCachedValue(FormulaData formula) {
        Object cachedValue = formula.getCachedValue();
        if (cachedValue == null) {
            return new FormulaCache("", null);
        }
        Cell.CellType cachedValueType = formula.getCachedValueType();
        if (cachedValueType == Cell.CellType.DEFAULT) {
            cachedValueType = resolveCachedValueType(cachedValue);
        }
        return switch (cachedValueType) {
            case NUMBER -> new FormulaCache(
                    castNumber(cachedValue) == null ? cachedValue.toString() : castNumber(cachedValue), null);
            case DATE -> resolveDateCache(cachedValue);
            case TIME -> new FormulaCache(
                    cachedValue instanceof Duration duration
                            ? DataUtils.getOATimeString(duration)
                            : cachedValue.toString(),
                    null
            );
            case BOOL -> new FormulaCache(resolveBooleanValue(cachedValue), XmlAttribute.createAttribute("t", "b"));
            case ERROR -> new FormulaCache(
                    cachedValue instanceof FormulaError formulaError
                            ? Errors.formulaErrorToString(formulaError)
                            : cachedValue.toString(),
                    XmlAttribute.createAttribute("t", "e")
            );
            case STRING, FORMULA, EMPTY, DEFAULT -> new FormulaCache(
                    cachedValue.toString(), XmlAttribute.createAttribute("t", "str"));
        };
    }

    private static FormulaCache resolveDateCache(Object cachedValue) {
        if (cachedValue instanceof Date date) {
            return new FormulaCache(DataUtils.getOADateTimeString(date), null);
        }
        String value = cachedValue.toString();
        XmlAttribute type = ParserUtils.tryParseDouble(value, ParserUtils.DoubleParseStyle.FLOAT).isPresent()
                ? null
                : XmlAttribute.createAttribute("t", "d");
        return new FormulaCache(value, type);
    }

    private static String resolveBooleanValue(Object cachedValue) {
        if (cachedValue instanceof Boolean booleanValue) {
            return booleanValue ? "1" : "0";
        }
        String value = cachedValue.toString();
        return ParserUtils.tryParseBoolean(value).map(parsed -> parsed ? "1" : "0").orElse(value);
    }

    private static Cell.CellType resolveCachedValueType(Object cachedValue) {
        if (cachedValue instanceof Boolean) {
            return Cell.CellType.BOOL;
        }
        if (cachedValue instanceof Byte || cachedValue instanceof BigDecimal || cachedValue instanceof Double
                || cachedValue instanceof Float || cachedValue instanceof Integer || cachedValue instanceof Long
                || cachedValue instanceof Short) {
            return Cell.CellType.NUMBER;
        }
        if (cachedValue instanceof Date) {
            return Cell.CellType.DATE;
        }
        if (cachedValue instanceof Duration) {
            return Cell.CellType.TIME;
        }
        if (cachedValue instanceof FormulaError) {
            return Cell.CellType.ERROR;
        }
        return Cell.CellType.STRING;
    }

    private static String castNumber(Object value) {
        if (value instanceof Byte number) {
            return ParserUtils.toString(number);
        } else if (value instanceof BigDecimal number) {
            return ParserUtils.toString(number);
        } else if (value instanceof Double number) {
            return ParserUtils.toString(number);
        } else if (value instanceof Float number) {
            return ParserUtils.toString(number);
        } else if (value instanceof Integer number) {
            return ParserUtils.toString(number);
        } else if (value instanceof Long number) {
            return ParserUtils.toString(number);
        } else if (value instanceof Short number) {
            return ParserUtils.toString(number);
        }
        return null;
    }

    private List<XmlElement> createRowElements(Worksheet worksheet) {
        List<DynamicRow> rows = getSortedSheetData(worksheet);
        List<XmlElement> elements = new ArrayList<>(rows.size());
        for (DynamicRow row : rows) {
            elements.add(createRowElement(row, worksheet));
        }
        return elements;
    }

    private record FormulaResult(XmlElement element, String value, XmlAttribute type) {
    }

    private record FormulaCache(String value, XmlAttribute type) {
    }

    private record DynamicRow(int rowNumber, List<Cell> cellDefinitions) {
        private DynamicRow(int rowNumber) {
            this(rowNumber, new ArrayList<>());
        }
    }
}

/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static ch.rabanti.nanoxlsx4j.utils.ParserUtils.parseFloat;
import static ch.rabanti.nanoxlsx4j.utils.ParserUtils.parseInt;
import static ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils.readElementText;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.math.BigDecimal;
import java.math.MathContext;
import java.math.RoundingMode;
import java.time.Duration;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.time.format.DateTimeParseException;
import java.time.format.ResolverStyle;
import java.time.temporal.ChronoField;
import java.time.temporal.TemporalAccessor;
import java.time.temporal.TemporalField;
import java.util.Date;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.w3c.dom.Element;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Cell.CellType;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.FormulaData.FormulaType;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.Worksheet.SheetViewType;
import ch.rabanti.nanoxlsx4j.enums.Errors;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.exceptions.WorksheetException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PasswordReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.StyleReaderContainer;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.utils.DataUtils;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reads a worksheet entry and attaches it to the workbook. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.WORKSHEET_READER)
class WorksheetReader implements ch.rabanti.nanoxlsx4j.internal.interfaces.reader.WorksheetReader {

    private static final double MAX_OA_DATE = 2958465.999988426;
    private static final MathContext ONE_SIGNIFICANT_DIGIT = new MathContext(1, RoundingMode.HALF_EVEN);
    private static final Pattern DURATION = Pattern.compile(
            "(-)?(?:(\\d+)\\.)?(\\d+):(\\d{1,2})(?::(\\d{1,2})(?:\\.(\\d{1,9}))?)?");

    private InputStream stream;
    private Workbook workbook;
    private Options options;
    private ReaderOptions readerOptions;
    private InlineReaderHandler inlinePluginHandler;
    private int currentWorksheetId;
    private List<String> sharedStrings;
    private StyleReaderContainer styleContainer;
    private final Map<String, ImportedStyle> styles = new HashMap<>();

    @Override
    public String getDocumentType() {
        return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    }

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        this.workbook = workbook;
    }

    @Override
    public Options getOptions() {
        return options;
    }

    @Override
    public void setOptions(Options options) {
        this.options = options;
        readerOptions = options instanceof ReaderOptions typed ? typed : new ReaderOptions();
    }

    @Override
    public InlineReaderHandler getInlinePluginHandler() {
        return inlinePluginHandler;
    }

    @Override
    public void setInlinePluginHandler(InlineReaderHandler handler) {
        inlinePluginHandler = handler;
    }

    @Override
    public int getCurrentWorksheetId() {
        return currentWorksheetId;
    }

    @Override
    public void setCurrentWorksheetId(int worksheetId) {
        currentWorksheetId = worksheetId;
    }

    @Override
    public List<String> getSharedStrings() {
        return sharedStrings;
    }

    @Override
    public void setSharedStrings(List<String> sharedStrings) {
        this.sharedStrings = sharedStrings;
    }

    @Override
    public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
        this.stream = stream;
        setWorkbook(workbook);
        setOptions(options);
        setInlinePluginHandler(handler);
    }

    @Override
    public void execute() {
        try (InputStream entry = stream) {
            processStyles();
            WorksheetDefinition definition = workbook.getAuxiliaryData().getData(
                    PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY,
                    currentWorksheetId, WorksheetDefinition.class
            );
            if (definition == null) {
                throw new IOException("No worksheet definition was found at index " + currentWorksheetId);
            }
            Worksheet sheet = new Worksheet(definition.getWorksheetName(), definition.getSheetId(), null);
            sheet.setHidden(definition.isHidden());

            // Archive-backed callbacks reopen the entry. Standalone callbacks need an in-memory replay.
            try (
                    InputStream input = inlinePluginHandler == null
                            || inlinePluginHandler instanceof ReaderPluginHandler.EntryReplay ? null
                            : new ByteArrayInputStream(entry.readAllBytes())
            ) {
                readWorksheet(input == null ? entry : input, sheet);
                Integer selected = workbook.getAuxiliaryData().getData(
                        PluginUUID.WORKBOOK_READER, PluginUUID.SELECTED_WORKSHEET_ENTITY, Integer.class);
                workbook.addImportedWorksheet(sheet, Objects.requireNonNullElse(selected, 0) == currentWorksheetId);
                if (inlinePluginHandler != null) {
                    if (input != null) {
                        input.reset();
                    }
                    inlinePluginHandler.handle(
                            input == null ? entry : input, workbook,
                            PluginUUID.WORKSHEET_INLINE_READER, options, currentWorksheetId
                    );
                }
            }
        } catch (NotSupportedContentException | UncheckedIOException exception) {
            throw exception;
        } catch (Exception exception) {
            throw new UncheckedIOException(
                    "The worksheet XML entry could not be read.",
                    exception instanceof IOException io ? io : new IOException(exception)
            );
        }
    }

    private void processStyles() {
        StyleReaderContainer container = workbook.getAuxiliaryData().getData(
                PluginUUID.STYLE_READER, PluginUUID.STYLE_ENTITY, StyleReaderContainer.class);
        if (container == styleContainer) {
            return;
        }
        styleContainer = container;
        styles.clear();
        if (container != null) {
            for (int i = 0; i < container.getStyleCount(); i++) {
                Style style = container.getStyle(i);
                var format = style.getCurrentNumberFormat().getNumber();
                CellType type = NumberFormat.isDateFormat(format) ? CellType.DATE
                        : NumberFormat.isTimeFormat(format) ? CellType.TIME : CellType.NUMBER;
                styles.put(Integer.toString(i), new ImportedStyle(style, type));
            }
        }
    }

    private void readWorksheet(InputStream input, Worksheet sheet)
            throws XMLStreamException, ParserConfigurationException {
        XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
        try {
            StringBuilder inlineText = new StringBuilder();
            while (reader.hasNext()) {
                if (!nextStart(reader)) {
                    continue;
                }
                switch (reader.getLocalName().toLowerCase(Locale.ROOT)) {
                    case "sheetviews" -> readViews(reader, sheet);
                    case "sheetformatpr" -> {
                        String width = attribute(reader, "defaultColWidth");
                        String height = attribute(reader, "defaultRowHeight");
                        if (width != null) {
                            sheet.setDefaultColumnWidth(parseFloat(width));
                        }
                        if (height != null) {
                            sheet.setDefaultRowHeight(parseFloat(height));
                        }
                    }
                    case "cols" -> readColumns(reader, sheet);
                    case "sheetdata" -> readRows(reader, sheet, inlineText);
                    case "sheetprotection" -> readProtection(reader, sheet);
                    case "mergecells" -> {
                        while (nextChild(reader, "mergeCells")) {
                            String reference = attribute(reader, "ref");
                            if (is(reader, "mergeCell") && reference != null) {
                                sheet.mergeCells(new Range(reference));
                            }
                        }
                    }
                    case "autofilter" -> {
                        String reference = attribute(reader, "ref");
                        if (reference != null) {
                            Range range = new Range(reference);
                            sheet.setAutoFilter(range.startAddress().column(), range.endAddress().column());
                        }
                    }
                    default -> {
                    }
                }
            }
        } finally {
            reader.close();
        }
    }

    private void readRows(XMLStreamReader reader, Worksheet sheet, StringBuilder inlineText)
            throws XMLStreamException {
        while (nextChild(reader, "sheetData")) {
            if (!is(reader, "row")) {
                continue;
            }
            String index = attribute(reader, "r");
            if (index != null) {
                int row = parseInt(index) - 1;
                if (flag(reader, "hidden")) {
                    sheet.addHiddenRow(row);
                }
                String height = attribute(reader, "ht");
                if (height != null) {
                    sheet.setRowHeight(
                            row, dimension(
                                    parseFloat(height), Worksheet.MIN_ROW_HEIGHT,
                                    Worksheet.MAX_ROW_HEIGHT, "row height"
                            )
                    );
                }
            }
            while (nextChild(reader, "row")) {
                if (is(reader, "c")) {
                    readCell(reader, sheet, inlineText);
                }
            }
        }
    }

    private void readColumns(XMLStreamReader reader, Worksheet sheet) throws XMLStreamException {
        while (nextChild(reader, "cols")) {
            String minimum = attribute(reader, "min");
            if (!is(reader, "col") || minimum == null) {
                continue;
            }
            int min = parseInt(minimum);
            int max = parseInt(Objects.requireNonNullElse(attribute(reader, "max"), minimum));
            Cell.validateColumnNumber(min - 1);
            Cell.validateColumnNumber(Math.max(min, max) - 1);
            String widthText = attribute(reader, "width");
            float width = widthText == null ? Worksheet.DEFAULT_WORKSHEET_COLUMN_WIDTH : parseFloat(widthText);
            boolean hidden = flag(reader, "hidden");
            ImportedStyle style = styles.get(attribute(reader, "style"));
            for (int column = min - 1; column < Math.max(min, max); column++) {
                if (style != null) {
                    sheet.setColumnDefaultStyle(column, style.style());
                }
                if (width != Worksheet.DEFAULT_WORKSHEET_COLUMN_WIDTH) {
                    sheet.setColumnWidth(
                            column, dimension(
                                    width, Worksheet.MIN_COLUMN_WIDTH,
                                    Worksheet.MAX_COLUMN_WIDTH, "column width"
                            )
                    );
                }
                if (hidden) {
                    sheet.addHiddenColumn(column);
                }
            }
        }
    }

    private float dimension(float value, float min, float max, String name) {
        if (readerOptions.getEnforceStrictValidation() && (value < min || value > max)) {
            throw new WorksheetException("The worksheet contains an invalid " + name + ": " + value);
        }
        return Math.clamp(value, min, max);
    }

    private static void readViews(XMLStreamReader reader, Worksheet sheet) throws XMLStreamException {
        while (nextChild(reader, "sheetViews")) {
            if (!is(reader, "sheetView")) {
                continue;
            }
            sheet.setViewType(Worksheet.getSheetViewTypeEnum(
                    Objects.requireNonNullElse(attribute(reader, "view"), "")));
            String zoom = attribute(reader, "zoomScale");
            if (zoom != null) {
                sheet.setZoomFactor(parseInt(zoom));
            }
            readZoom(reader, sheet, "zoomScaleNormal", SheetViewType.NORMAL);
            readZoom(reader, sheet, "zoomScalePageLayoutView", SheetViewType.PAGE_LAYOUT);
            readZoom(reader, sheet, "zoomScaleSheetLayoutView", SheetViewType.PAGE_BREAK_PREVIEW);
            if (attribute(reader, "showGridLines") != null) {
                sheet.setShowGridLines(flag(reader, "showGridLines"));
            }
            if (attribute(reader, "showRowColHeaders") != null) {
                sheet.setShowRowColumnHeaders(flag(reader, "showRowColHeaders"));
            }
            if (attribute(reader, "showRuler") != null) {
                sheet.setShowRuler(flag(reader, "showRuler"));
            }
            while (nextChild(reader, "sheetView")) {
                if (is(reader, "selection")) {
                    String selection = attribute(reader, "sqref");
                    if (selection != null && !selection.isBlank()) {
                        for (String reference : selection.trim().split("\\s+")) {
                            sheet.addSelectedCells(new Range(
                                    reference.contains(":") ? reference : reference + ":" + reference));
                        }
                    }
                } else if (is(reader, "pane")) {
                    readPane(reader, sheet);
                }
            }
        }
    }

    private static void readZoom(XMLStreamReader reader, Worksheet sheet, String name, SheetViewType view) {
        String zoom = attribute(reader, name);
        if (zoom != null) {
            sheet.getZoomFactors().put(view, parseInt(zoom));
        }
    }

    private static void readPane(XMLStreamReader reader, Worksheet sheet) {
        String x = attribute(reader, "xSplit");
        String y = attribute(reader, "ySplit");
        if (x == null && y == null) {
            return;
        }
        String state = attribute(reader, "state");
        Address topLeft = new Address(Objects.requireNonNullElse(attribute(reader, "topLeftCell"), "A1"));
        var pane = Worksheet.getWorksheetPaneEnum(
                Objects.requireNonNullElse(attribute(reader, "activePane"), "")).orElse(null);
        if ("frozen".equalsIgnoreCase(state) || "frozenSplit".equalsIgnoreCase(state)) {
            sheet.setSplit(x == null ? null : parseInt(x), y == null ? null : parseInt(y), true, topLeft, pane);
        } else {
            sheet.setSplit(
                    x == null ? null : DataUtils.getPaneSplitWidth(parseFloat(x)),
                    y == null ? null : DataUtils.getPaneSplitHeight(parseFloat(y)), topLeft, pane
            );
        }
    }

    private void readProtection(XMLStreamReader reader, Worksheet sheet) throws ParserConfigurationException {
        for (var protection : Worksheet.SheetProtectionValue.values()) {
            if (attribute(reader, Worksheet.getSheetProtectionName(protection)) != null) {
                sheet.getSheetProtectionValues().add(protection);
                sheet.setSheetProtection(true);
            }
        }
        var document = DocumentBuilderFactory.newInstance().newDocumentBuilder().newDocument();
        Element element = document.createElement("sheetProtection");
        for (int i = 0; i < reader.getAttributeCount(); i++) {
            String prefix = reader.getAttributePrefix(i);
            String local = reader.getAttributeLocalName(i);
            element.setAttribute(
                    prefix == null || prefix.isEmpty() ? local : prefix + ":" + local,
                    reader.getAttributeValue(i)
            );
        }
        PasswordReader passwordReader = PluginLoader.getPlugin(
                PluginUUID.PASSWORD_READER, PasswordReader.class, new LegacyPasswordReader());
        passwordReader.init(PasswordType.WORKSHEET_PROTECTION, readerOptions);
        passwordReader.readXmlAttributes(element);
        if (passwordReader.passwordIsSet()) {
            sheet.getSheetProtectionPassword().copyFrom(passwordReader);
        }
    }

    private void readCell(XMLStreamReader reader, Worksheet sheet, StringBuilder inlineText)
            throws XMLStreamException {
        Address address = new Address(attribute(reader, "r"));
        String type = Objects.requireNonNullElse(attribute(reader, "t"), "");
        ImportedStyle style = styles.get(attribute(reader, "s"));
        String rawValue = null;
        String inlineValue = null;
        String expression = null;
        String formulaType = null;
        String formulaRange = null;
        while (nextChild(reader, "c")) {
            switch (reader.getLocalName().toLowerCase(Locale.ROOT)) {
                case "f" -> {
                    formulaType = attribute(reader, "t");
                    formulaRange = attribute(reader, "ref");
                    expression = readElementText(reader);
                }
                case "v" -> rawValue = readElementText(reader);
                case "is" -> {
                    inlineText.setLength(0);
                    while (nextChild(reader, "is")) {
                        if (is(reader, "t")) {
                            inlineText.append(readElementText(reader));
                        }
                    }
                    inlineValue = inlineText.toString();
                }
                default -> {
                }
            }
        }
        Cell cell;
        if (expression != null || "str".equals(type)) {
            String cached = "inlineStr".equals(type) && inlineValue != null ? inlineValue : rawValue;
            if ("str".equals(type) && expression == null && cached == null) {
                cached = "";
            }
            if ("s".equals(type) && cached != null) {
                cached = resolveSharedString(cached);
            }
            cell = new Cell(expression == null ? cached : expression, CellType.FORMULA, address);
            CellType cachedType = cached == null ? CellType.DEFAULT : switch (type) {
                case "", "n" -> CellType.NUMBER;
                case "str", "s", "inlineStr" -> CellType.STRING;
                case "b" -> CellType.BOOL;
                case "e" -> CellType.ERROR;
                case "d" -> CellType.DATE;
                default -> CellType.DEFAULT;
            };
            FormulaType kind = switch (Objects.requireNonNullElse(formulaType, "")) {
                case "array" -> FormulaType.ARRAY;
                case "dataTable" -> FormulaType.DATA_TABLE;
                case "shared" -> FormulaType.SHARED;
                default -> FormulaType.NORMAL;
            };
            FormulaData formula = cell.getFormula();
            formula.setImportedMetadata(
                    expression, kind, formulaRange,
                    cachedType == CellType.ERROR ? formulaError(cached) : cached, cachedType
            );
        } else {
            String raw = Objects.requireNonNullElse(inlineValue, Objects.requireNonNullElse(rawValue, ""));
            Object value = switch (type) {
                case "s" -> resolveSharedString(raw);
                case "inlineStr" -> raw;
                case "e" -> formulaError(raw);
                case "b" -> convertBoolean(raw, numeric(raw));
                case "", "n" -> style != null && style.type() != CellType.NUMBER
                        ? readTemporalSerial(raw, style.type()) : numeric(raw);
                default -> numeric(raw);
            };
            if (value == null && !raw.isEmpty()) {
                value = raw;
            }
            value = enforceOptions(value, address);
            if (value instanceof Date date && asDateTime(date).isBefore(DataUtils.FIRST_ALLOWED_EXCEL_DATE)) {
                value = toDate(asDateTime(date).plusDays(1));
            }
            cell = new Cell(value, cellType(value), address);
        }
        if (style != null) {
            cell.setStyle(style.style());
        }
        sheet.addCell(cell, address.column(), address.row());
    }

    private Object enforceOptions(Object value, Address address) {
        if (address.row() < readerOptions.getEnforcingStartRowNumber()) {
            return value;
        }
        ReaderOptions.ColumnType columnType = readerOptions.getEnforcedColumnTypes().get(address.column());
        if (columnType != null) {
            value = switch (columnType) {
                case NUMERIC -> toNumeric(value);
                case BIG_DECIMAL -> toDecimal(value);
                case DOUBLE -> toDouble(value);
                case DATE -> convertTemporal(value, CellType.DATE);
                case TIME -> convertTemporal(value, CellType.TIME);
                case BOOLEAN -> convertBoolean(value, value);
                case STRING -> toText(value);
            };
        }

        value = switch (readerOptions.getGlobalEnforcingType()) {
            case DEFAULT -> value;
            case ALL_NUMBERS_TO_DOUBLE -> toDouble(value);
            case ALL_NUMBERS_TO_BIG_DECIMAL -> toDecimal(value);
            case ALL_NUMBERS_TO_INT -> toInteger(value);
            case EVERYTHING_TO_STRING -> toText(value);
        };

        if (readerOptions.getEnforceDateTimesAsNumbers()) {
            if (value instanceof Date date) {
                return DataUtils.getOADateTime(date, true);
            }
            if (value instanceof Duration duration) {
                return DataUtils.getOATime(duration);
            }
        }
        return value == null && readerOptions.getEnforceEmptyValuesAsString() ? "" : value;
    }

    private static Number numeric(String raw) {
        if (raw.indexOf('.') < 0) {
            Integer integer = ParserUtils.tryParseInt(raw).orElse(null);
            if (integer != null) {
                return integer;
            }
            Long longValue = ParserUtils.tryParseLong(raw).orElse(null);
            if (longValue != null) {
                return longValue;
            }
            try {
                // BigDecimal preserves unsigned 64-bit values above Long.MAX_VALUE.
                long unsignedValue = Long.parseUnsignedLong(raw.trim());
                return new BigDecimal(Long.toUnsignedString(unsignedValue));
            } catch (NumberFormatException ignored) {
                // Continue with floating-point parsing outside the unsigned integer range.
            }
        }
        Double doubleValue = ParserUtils.tryParseDouble(raw).orElse(null);
        if (doubleValue == null) {
            return null;
        }
        float floatValue = doubleValue.floatValue();
        if (Float.isFinite(floatValue)) {
            BigDecimal decimal = ParserUtils.tryParseBigDecimal(raw.replace(",", "")).orElse(null);
            if (decimal != null
                    && decimal.compareTo(new BigDecimal(Float.toString(floatValue))) == 0) {
                return floatValue;
            }
        }
        return doubleValue;
    }

    private Object toNumeric(Object value) {
        return switch (value) {
            case Boolean bool -> bool ? 1 : 0;
            case Date date -> DataUtils.getOADateTime(date);
            case Duration duration -> DataUtils.getOATime(duration);
            case String text -> {
                Number number = numeric(text);
                if (number != null) {
                    yield number;
                }
                Double serial = parseTemporalSerial(text);
                if (serial != null) {
                    yield serial;
                }
                Object bool = convertBoolean(text, text);
                yield bool instanceof Boolean parsed ? (parsed ? 1 : 0) : text;
            }
            case null, default -> value;
        };
    }

    private Object toDecimal(Object value) {
        return switch (value) {
            case BigDecimal decimal -> decimal;
            case Float number -> Float.isFinite(number) ? new BigDecimal(Float.toString(number)) : value;
            case Double number -> Double.isFinite(number) ? BigDecimal.valueOf(number) : value;
            case Number number -> BigDecimal.valueOf(number.longValue());
            case Boolean bool -> bool ? BigDecimal.ONE : BigDecimal.ZERO;
            case Date date -> BigDecimal.valueOf(DataUtils.getOADateTime(date));
            case Duration duration -> BigDecimal.valueOf(DataUtils.getOATime(duration));
            case String text -> {
                BigDecimal decimal = ParserUtils.tryParseBigDecimal(text).orElse(null);
                if (decimal != null) {
                    yield decimal;
                }
                Double serial = parseTemporalSerial(text);
                yield serial == null ? value : BigDecimal.valueOf(serial);
            }
            case null, default -> value;
        };
    }

    private Object toDouble(Object value) {
        Object decimal = toDecimal(value);
        return decimal instanceof Number number ? number.doubleValue() : decimal;
    }

    private static Object toInteger(Object value) {
        return switch (value) {
            case Boolean bool -> bool ? 1 : 0;
            case String text -> ParserUtils.tryParseInt(text).<Object>map(i -> i).orElse(value);
            case Date date -> roundedInteger(DataUtils.getOADateTime(date, true), value);
            case Duration duration -> roundedInteger(DataUtils.getOATime(duration), value);
            case Double number -> roundedInteger(number, value);
            case Float number -> roundedInteger(number.doubleValue(), value);
            case null, default -> value;
        };
    }

    private static Object roundedInteger(double value, Object fallback) {
        return value > Integer.MIN_VALUE && value < Integer.MAX_VALUE ? (int) Math.rint(value) : fallback;
    }

    private static Object convertBoolean(Object value, Object fallback) {
        if (value instanceof String text) {
            if ("0".equals(text)) {
                return false;
            }
            if ("1".equals(text)) {
                return true;
            }
            return ParserUtils.tryParseBoolean(text).<Object>map(bool -> bool).orElse(fallback);
        }
        if (value instanceof Number number && !(number instanceof Double) && !(number instanceof BigDecimal)) {
            double numeric = number.doubleValue();
            if (numeric == 0 || numeric == 1) {
                return numeric == 1;
            }
        }
        return fallback;
    }

    private Object convertTemporal(Object value, CellType type) {
        if ((type == CellType.DATE && value instanceof Date)
                || (type == CellType.TIME && value instanceof Duration)) {
            return value;
        }
        if (type == CellType.DATE && value instanceof Duration duration) {
            return toDate(DataUtils.FIRST_ALLOWED_EXCEL_DATE.minusDays(1)
                    .plusSeconds(duration.toSeconds() % 86_400));
        }
        if (value instanceof String text) {
            Object parsed = type == CellType.DATE ? parseDate(text) : parseDuration(text);
            if (parsed != null) {
                return parsed;
            }
        } else if (!(value instanceof Number)
                && !(type == CellType.TIME && value instanceof Date)) {
            return value;
        }
        Object numeric = toDouble(value);
        if (numeric instanceof Double serial && validSerial(serial)) {
            if (type == CellType.TIME) {
                return durationFromSerial(serial);
            }
            Date date = DataUtils.getDateFromOA(serial);
            if (validDate(asDateTime(date))) {
                return date;
            }
        }
        return value;
    }

    private static Object readTemporalSerial(String raw, CellType type) {
        Double serial = ParserUtils.tryParseDouble(raw).orElse(null);
        if (serial == null) {
            return raw;
        }
        if (!validSerial(serial)) {
            return numeric(raw);
        }
        if (type == CellType.TIME) {
            return durationFromSerial(serial);
        }
        Date date = DataUtils.getDateFromOA(serial);
        return serial < 1 ? toDate(asDateTime(date).plusDays(1)) : date;
    }

    private static boolean validSerial(double serial) {
        return serial >= 0 && serial <= MAX_OA_DATE;
    }

    private static Duration durationFromSerial(double serial) {
        LocalTime time = asDateTime(DataUtils.getDateFromOA(serial)).toLocalTime();
        return Duration.ofDays((long) serial).plusSeconds(time.toSecondOfDay());
    }

    private Double parseTemporalSerial(String text) {
        Date date = parseDate(text);
        if (date != null) {
            return DataUtils.getOADateTime(date);
        }
        Duration duration = parseDuration(text);
        return duration == null ? null : DataUtils.getOATime(duration);
    }

    private Date parseDate(String text) {
        String pattern = readerOptions.getDateTimeFormat();
        Locale locale = readerOptions.getTemporalLocale();
        if (pattern != null && !pattern.isEmpty() && locale != null) {
            return parseDate(
                    text, new DateTimeFormatterBuilder().appendPattern(pattern)
                            .parseDefaulting(ChronoField.ERA, 1).toFormatter(locale)
                            .withResolverStyle(ResolverStyle.STRICT)
            );
        }
        for (DateTimeFormatter formatter : List.of(
                DateTimeFormatter.ISO_LOCAL_DATE_TIME,
                DateTimeFormatter.ISO_LOCAL_DATE, DateTimeFormatter.ofPattern("uuuu-M-d[ H:m[:s]]", Locale.ROOT),
                DateTimeFormatter.ofPattern("M.d.uuuu[ H:m[:s]]", Locale.ROOT),
                DateTimeFormatter.ofPattern("M/d/uuuu[ H:m[:s]]", Locale.ROOT)
        )) {
            Date date = parseDate(text.strip(), formatter.withResolverStyle(ResolverStyle.STRICT));
            if (date != null) {
                return date;
            }
        }
        return null;
    }

    private static Date parseDate(String text, DateTimeFormatter formatter) {
        try {
            var parsed = formatter.parseBest(text, LocalDateTime::from, LocalDate::from);
            LocalDateTime date = parsed instanceof LocalDateTime time ? time : ((LocalDate) parsed).atStartOfDay();
            return validDate(date) ? toDate(date) : null;
        } catch (DateTimeParseException exception) {
            return null;
        }
    }

    private Duration parseDuration(String text) {
        String pattern = readerOptions.getTimeSpanFormat();
        Locale locale = readerOptions.getTemporalLocale();
        if (pattern != null && !pattern.isEmpty() && locale != null) {
            return readDuration(text, pattern, locale);
        }
        try {
            if (text.strip().matches("\\d+")) {
                long days = Long.parseLong(text.strip());
                return days < MAX_OA_DATE ? Duration.ofDays(days) : null;
            }
            Matcher match = DURATION.matcher(text.strip());
            if (match.matches() && match.group(1) == null) {
                long days = match.group(2) == null ? 0 : Long.parseLong(match.group(2));
                int hours = Integer.parseInt(match.group(3));
                int minutes = Integer.parseInt(match.group(4));
                int seconds = match.group(5) == null ? 0 : Integer.parseInt(match.group(5));
                int nanos = match.group(6) == null ? 0
                        : Integer.parseInt((match.group(6) + "000000000").substring(0, 9));
                if (days < MAX_OA_DATE && hours < 24 && minutes < 60 && seconds < 60) {
                    return Duration.ofDays(days).plusHours(hours).plusMinutes(minutes)
                            .plusSeconds(seconds).plusNanos(nanos);
                }
            }
        } catch (NumberFormatException exception) {
            return null;
        }
        return null;
    }

    private static Duration readDuration(String text, String pattern, Locale locale) {
        try {
            var fields = durationFormatter(pattern, locale).parse(text);
            long days = fields.getLong(ChronoField.DAY_OF_MONTH);
            LocalTime time = LocalTime.from(fields);
            return days >= 0 && days < MAX_OA_DATE
                    ? Duration.ofDays(days).plusNanos(time.toNanoOfDay()) : null;
        } catch (DateTimeParseException exception) {
            return null;
        }
    }

    private static DateTimeFormatter durationFormatter(String pattern, Locale locale) {
        return new DateTimeFormatterBuilder()
                .appendPattern(pattern.replace("\\", "").replace('h', 'H'))
                .parseDefaulting(ChronoField.HOUR_OF_DAY, 0)
                .parseDefaulting(ChronoField.MINUTE_OF_HOUR, 0)
                .parseDefaulting(ChronoField.SECOND_OF_MINUTE, 0)
                .parseDefaulting(ChronoField.DAY_OF_MONTH, 0)
                .toFormatter(locale).withResolverStyle(ResolverStyle.STRICT);
    }

    private String toText(Object value) {
        return switch (value) {
            case null -> null;
            case Boolean bool -> bool ? "True" : "False";
            case Float number -> formatFloatingPoint(number, 9);
            case Double number -> formatFloatingPoint(number, 17);
            case BigDecimal number -> ParserUtils.toString(number);
            case Date date -> {
                String pattern = readerOptions.getDateTimeFormat();
                yield pattern == null || pattern.isEmpty() ? asDateTime(date).toString()
                        : DateTimeFormatter.ofPattern(pattern, Locale.ROOT).format(asDateTime(date));
            }
            case Duration duration -> {
                String pattern = readerOptions.getTimeSpanFormat();
                if (pattern == null || pattern.isEmpty()) {
                    yield duration.toString();
                }
                LocalTime time = LocalTime.MIDNIGHT.plusNanos(duration.toNanosPart())
                        .plusSeconds(duration.toSeconds());
                var fields = new TemporalAccessor() {
                    @Override
                    public boolean isSupported(TemporalField field) {
                        return field == ChronoField.DAY_OF_MONTH || time.isSupported(field);
                    }

                    @Override
                    public long getLong(TemporalField field) {
                        return field == ChronoField.DAY_OF_MONTH
                                ? duration.toDays() : time.getLong(field);
                    }
                };
                yield durationFormatter(pattern, Locale.ROOT).format(fields);
            }
            default -> value.toString();
        };
    }

    private static String formatFloatingPoint(Number number, int maxRoundTripDigits) {
        double value = number.doubleValue();
        String text = number.toString();
        if (!Double.isFinite(value)) {
            return text;
        }
        if (value == 0) {
            return text.startsWith("-") ? "-0" : "0";
        }
        BigDecimal decimal = new BigDecimal(text).stripTrailingZeros();
        if (decimal.precision() == 2 && text.indexOf('E') >= 0) {
            // Java can prefer two digits in scientific notation even when one digit round-trips.
            BigDecimal rounded = new BigDecimal(value).round(ONE_SIGNIFICANT_DIGIT);
            double roundTripped = number instanceof Float ? rounded.floatValue() : rounded.doubleValue();
            if (roundTripped == value) {
                decimal = rounded;
            }
        }

        // Match the invariant .NET general format used by Single.ToString and Double.ToString.
        int exponent = decimal.precision() - decimal.scale() - 1;
        if (exponent >= -4 && exponent < maxRoundTripDigits) {
            return decimal.toPlainString();
        }
        return decimal.movePointLeft(exponent).toPlainString()
                + String.format(Locale.ROOT, "E%+03d", exponent);
    }

    private static boolean validDate(LocalDateTime date) {
        return !date.isBefore(DataUtils.FIRST_ALLOWED_EXCEL_DATE)
                && !date.isAfter(DataUtils.LAST_ALLOWED_EXCEL_DATE);
    }

    private static LocalDateTime asDateTime(Date date) {
        return LocalDateTime.ofInstant(date.toInstant(), DataUtils.DEFAULT_TIME_ZONE);
    }

    private static Date toDate(LocalDateTime date) {
        return Date.from(date.toInstant(DataUtils.DEFAULT_TIME_ZONE));
    }

    private String resolveSharedString(String raw) {
        if (sharedStrings == null) {
            throw new UncheckedIOException(new IOException(
                    "The worksheet contains a shared-string cell, but no shared strings relationship was found for " +
                            "the workbook."));
        }
        int index = ParserUtils.tryParseInt(raw).orElse(-1);
        return index >= 0 && index < sharedStrings.size()
                ? Objects.requireNonNullElse(sharedStrings.get(index), raw) : raw;
    }

    private static FormulaError formulaError(String raw) {
        return Errors.tryParseFormulaError(raw).orElse(FormulaError.UNKNOWN_ERROR);
    }

    private static CellType cellType(Object value) {
        return switch (value) {
            case null -> CellType.EMPTY;
            case Number ignored -> CellType.NUMBER;
            case Date ignored -> CellType.DATE;
            case Duration ignored -> CellType.TIME;
            case Boolean ignored -> CellType.BOOL;
            case FormulaError ignored -> CellType.ERROR;
            default -> CellType.STRING;
        };
    }

    private static String attribute(XMLStreamReader reader, String name) {
        return reader.getAttributeValue("", name);
    }

    private static boolean flag(XMLStreamReader reader, String name) {
        String value = attribute(reader, name);
        return value != null && ParserUtils.parseBinaryBoolean(value) == 1;
    }

    private static boolean is(XMLStreamReader reader, String name) {
        return XmlStreamUtils.isElement(reader, name);
    }

    private static boolean nextStart(XMLStreamReader reader) throws XMLStreamException {
        return reader.next() == XMLStreamReader.START_ELEMENT;
    }

    /** Advances to the next start element or stops at the end of the current section. */
    private static boolean nextChild(XMLStreamReader reader, String section) throws XMLStreamException {
        while (reader.hasNext()) {
            if (nextStart(reader)) {
                return true;
            }
            if (reader.isEndElement() && reader.getLocalName().equalsIgnoreCase(section)) {
                return false;
            }
        }
        return false;
    }

    private record ImportedStyle(Style style, CellType type) {
    }
}

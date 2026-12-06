/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.util.Optional;

import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.exceptions.FormatException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.StyleReaderContainer;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.AbstractStyle;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.Border.StyleValue;
import ch.rabanti.nanoxlsx4j.styles.CellXf;
import ch.rabanti.nanoxlsx4j.styles.CellXf.TextBreakValue;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Font;
import ch.rabanti.nanoxlsx4j.styles.Font.CharsetValue;
import ch.rabanti.nanoxlsx4j.styles.Font.FontFamilyValue;
import ch.rabanti.nanoxlsx4j.styles.Font.SchemeValue;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat.FormatNumber;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.themes.Theme.ColorSchemeElement;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reader for style definitions embedded in XLSX packages. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_READER)
class StyleReader implements DocumentReader {

    private static final String DOCUMENT_TYPE =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";

    private InputStream stream;
    private StyleReaderContainer styleReaderContainer;
    private ReaderOptions readerOptions;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /** Creates a style reader. */
    StyleReader() {
    }

    @Override
    public String getDocumentType() {
        return DOCUMENT_TYPE;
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
        readerOptions = options instanceof ReaderOptions typedOptions ? typedOptions : null;
    }

    @Override
    public InlineReaderHandler getInlinePluginHandler() {
        return inlinePluginHandler;
    }

    @Override
    public void setInlinePluginHandler(InlineReaderHandler inlinePluginHandler) {
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void init(
            InputStream stream,
            Workbook workbook,
            Options readerOptions,
            InlineReaderHandler inlinePluginHandler) {
        this.stream = stream;
        this.workbook = workbook;
        setOptions(readerOptions);
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void execute() {
        styleReaderContainer = new StyleReaderContainer();
        try {
            try (InputStream input = stream) {
                XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
                try {
                    while (reader.hasNext()) {
                        reader.next();
                        if (reader.getEventType() != XMLStreamConstants.START_ELEMENT) {
                            continue;
                        }
                        switch (reader.getLocalName().toLowerCase(java.util.Locale.ROOT)) {
                            case "numfmts" -> readNumberFormats(reader);
                            case "borders" -> readBorders(reader);
                            case "fills" -> readFills(reader);
                            case "fonts" -> readFonts(reader);
                            case "colors" -> readColors(reader);
                            case "cellxfs" -> readCellXfs(reader);
                            default -> {
                                // Ignore unsupported style sections.
                            }
                        }
                    }
                    handleMruColors();
                    if (inlinePluginHandler != null) {
                        inlinePluginHandler.handle(input, workbook, PluginUUID.STYLE_INLINE_READER, options, null);
                    }
                } finally {
                    reader.close();
                }
            }
            workbook.getAuxiliaryData().setData(
                PluginUUID.STYLE_READER, PluginUUID.STYLE_ENTITY, styleReaderContainer);
        } catch (Exception exception) {
            throw new UncheckedIOException(
                "The XML entry could not be read from the input stream. Please see the cause.",
                new IOException(exception));
        }
    }

    private void handleMruColors() {
        for (String color : styleReaderContainer.getMruColors()) {
            workbook.addMruColor(color);
        }
    }

    private void readNumberFormats(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "numFmts")) {
            if (!XmlStreamUtils.isElement(reader, "numFmt")) {
                continue;
            }
            int id = ParserUtils.parseInt(reader.getAttributeValue(null, "numFmtId"));
            String code = reader.getAttributeValue(null, "formatCode");
            if (code == null || code.isEmpty()) {
                if (readerOptions != null && readerOptions.getEnforceStrictValidation()) {
                    throw new FormatException(
                        "A format code cannot be null or empty, but was read so in the styles");
                }
                continue;
            }
            NumberFormat numberFormat = new NumberFormat();
            numberFormat.setCustomFormatId(id);
            numberFormat.setNumber(FormatNumber.CUSTOM);
            setInternalId(numberFormat, id);
            numberFormat.setCustomFormatCode(code);
            styleReaderContainer.addStyleComponent(numberFormat);
        }
    }

    private void readBorders(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "borders")) {
            if (!XmlStreamUtils.isElement(reader, "border")) {
                continue;
            }
            Border border = new Border();
            border.setDiagonalDown(parseBinaryBooleanAttribute(reader, "diagonalDown"));
            border.setDiagonalUp(parseBinaryBooleanAttribute(reader, "diagonalUp"));
            while (moveToChild(reader, "border")) {
                if (reader.getEventType() != XMLStreamConstants.START_ELEMENT) {
                    continue;
                }
                String sideName = reader.getLocalName().toLowerCase(java.util.Locale.ROOT);
                if (!sideName.equals("diagonal") && !sideName.equals("top") && !sideName.equals("bottom")
                        && !sideName.equals("left") && !sideName.equals("right")) {
                    continue;
                }
                BorderSide side = readBorderSide(reader, sideName);
                switch (sideName) {
                    case "diagonal" -> {
                        border.setDiagonalStyle(side.style());
                        border.setDiagonalColor(side.color());
                    }
                    case "top" -> {
                        border.setTopStyle(side.style());
                        border.setTopColor(side.color());
                    }
                    case "bottom" -> {
                        border.setBottomStyle(side.style());
                        border.setBottomColor(side.color());
                    }
                    case "left" -> {
                        border.setLeftStyle(side.style());
                        border.setLeftColor(side.color());
                    }
                    case "right" -> {
                        border.setRightStyle(side.style());
                        border.setRightColor(side.color());
                    }
                    default -> {
                        // All recognized values are handled above.
                    }
                }
            }
            setInternalId(border, styleReaderContainer.getNextBorderId());
            styleReaderContainer.addStyleComponent(border);
        }
    }

    private static BorderSide readBorderSide(XMLStreamReader reader, String sideName)
            throws XMLStreamException {
        String styleAttribute = reader.getAttributeValue(null, "style");
        StyleValue style = styleAttribute == null ? StyleValue.NONE : Border.getStyleEnum(styleAttribute);
        String color = Border.DEFAULT_BORDER_COLOR;
        while (moveToChild(reader, sideName)) {
            if (XmlStreamUtils.isElement(reader, "color")) {
                String rgb = reader.getAttributeValue(null, "rgb");
                if (rgb != null) {
                    color = rgb;
                }
            }
        }
        return new BorderSide(style, color);
    }

    private void readFills(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "fills")) {
            if (!XmlStreamUtils.isElement(reader, "fill")) {
                continue;
            }
            Fill fill = new Fill();
            while (moveToChild(reader, "fill")) {
                if (!XmlStreamUtils.isElement(reader, "patternFill")) {
                    continue;
                }
                String patternType = reader.getAttributeValue(null, "patternType");
                fill.setPatternFill(Fill.getPatternEnum(patternType == null ? "" : patternType));
                while (moveToChild(reader, "patternFill")) {
                    if (XmlStreamUtils.isElement(reader, "fgColor")) {
                        fill.setForegroundColor(readColor(reader));
                    } else if (XmlStreamUtils.isElement(reader, "bgColor")) {
                        fill.setBackgroundColor(readColor(reader));
                    }
                }
            }
            setInternalId(fill, styleReaderContainer.getNextFillId());
            styleReaderContainer.addStyleComponent(fill);
        }
    }

    private static Color readColor(XMLStreamReader reader) {
        String value = reader.getAttributeValue(null, "auto");
        if (value != null && !value.isEmpty() && ParserUtils.parseBinaryBoolean(value) == 1) {
            return Color.createAuto();
        }
        value = reader.getAttributeValue(null, "rgb");
        if (value != null && !value.isEmpty()) {
            return Color.createRgb(value);
        }
        value = reader.getAttributeValue(null, "indexed");
        if (value != null && !value.isEmpty()) {
            return Color.createIndexed(ParserUtils.parseInt(value));
        }
        value = reader.getAttributeValue(null, "theme");
        if (value != null && !value.isEmpty()) {
            String tintValue = reader.getAttributeValue(null, "tint");
            Double tint = tintValue == null || tintValue.isEmpty() ? null : ParserUtils.parseDouble(tintValue);
            return Color.createTheme(ParserUtils.parseInt(value), tint);
        }
        value = reader.getAttributeValue(null, "system");
        if (value != null && !value.isEmpty()) {
            return Color.createSystem(new SystemColor(SystemColor.mapStringToValue(value)));
        }
        return Color.createNone();
    }

    private void readFonts(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "fonts")) {
            if (!XmlStreamUtils.isElement(reader, "font")) {
                continue;
            }
            Font font = new Font();
            readFont(reader, font);
            setInternalId(font, styleReaderContainer.getNextFontId());
            styleReaderContainer.addStyleComponent(font);
        }
    }

    private static void readFont(XMLStreamReader reader, Font font) throws XMLStreamException {
        while (moveToChild(reader, "font")) {
            if (reader.getEventType() != XMLStreamConstants.START_ELEMENT) {
                continue;
            }
            String value;
            switch (reader.getLocalName().toLowerCase(java.util.Locale.ROOT)) {
                case "b" -> font.setBold(true);
                case "i" -> font.setItalic(true);
                case "strike" -> font.setStrike(true);
                case "outline" -> font.setOutline(true);
                case "shadow" -> font.setShadow(true);
                case "condense" -> font.setCondense(true);
                case "extend" -> font.setExtend(true);
                case "u" -> {
                    value = reader.getAttributeValue(null, "val");
                    font.setUnderline(value == null ? Font.UnderlineValue.SINGLE : Font.getUnderlineEnum(value));
                }
                case "vertalign" -> font.setVerticalAlign(
                    Font.getVerticalTextAlignEnum(reader.getAttributeValue(null, "val")));
                case "sz" -> font.setSize(ParserUtils.parseFloat(reader.getAttributeValue(null, "val")));
                case "color" -> {
                    value = reader.getAttributeValue(null, "theme");
                    if (value != null) {
                        font.setColorValue(Color.createTheme(parseFontColorSchemeElement(value)));
                    }
                    value = reader.getAttributeValue(null, "rgb");
                    if (value != null) {
                        font.setColorValue(Color.createRgb(value));
                    }
                }
                case "name" -> font.setName(reader.getAttributeValue(null, "val"));
                case "family" -> {
                    value = reader.getAttributeValue(null, "val");
                    if (value != null) {
                        font.setFamily(parseFontFamilyValue(value));
                    }
                }
                case "scheme" -> {
                    value = reader.getAttributeValue(null, "val");
                    if ("major".equals(value)) {
                        font.setScheme(SchemeValue.MAJOR);
                    } else if ("minor".equals(value)) {
                        font.setScheme(SchemeValue.MINOR);
                    }
                }
                case "charset" -> {
                    value = reader.getAttributeValue(null, "val");
                    if (value != null) {
                        font.setCharset(parseFontCharsetValue(value));
                    }
                }
                default -> {
                    // Ignore unsupported font properties.
                }
            }
        }
    }

    private void readCellXfs(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "cellXfs")) {
            if (!XmlStreamUtils.isElement(reader, "xf")) {
                continue;
            }
            CellXf cellXf = new CellXf();
            String applyAlignment = reader.getAttributeValue(null, "applyAlignment");
            if (applyAlignment != null) {
                cellXf.setForceApplyAlignment(ParserUtils.parseBinaryBoolean(applyAlignment) == 1);
            }
            String numFmtId = reader.getAttributeValue(null, "numFmtId");
            String borderId = reader.getAttributeValue(null, "borderId");
            String fillId = reader.getAttributeValue(null, "fillId");
            String fontId = reader.getAttributeValue(null, "fontId");
            while (moveToChild(reader, "xf")) {
                if (XmlStreamUtils.isElement(reader, "alignment")) {
                    readAlignment(reader, cellXf);
                } else if (XmlStreamUtils.isElement(reader, "protection")) {
                    readProtection(reader, cellXf);
                }
            }
            setInternalId(cellXf, styleReaderContainer.getNextCellXfId());
            styleReaderContainer.addStyleComponent(cellXf);
            addCompositeStyle(cellXf, numFmtId, borderId, fillId, fontId);
        }
    }

    private void addCompositeStyle(
            CellXf cellXf, String numFmtIdValue, String borderIdValue, String fillIdValue, String fontIdValue) {
        int numFmtId = ParserUtils.tryParseInt(numFmtIdValue).orElse(0);
        NumberFormat numberFormat = styleReaderContainer.getNumberFormat(numFmtId);
        if (numberFormat == null) {
            numberFormat = new NumberFormat();
            numberFormat.setNumber(NumberFormat.tryParseFormatNumber(numFmtId).formatNumber());
            setInternalId(numberFormat, numFmtId);
            styleReaderContainer.addStyleComponent(numberFormat);
        }

        Border border = styleReaderContainer.getBorder(ParserUtils.tryParseInt(borderIdValue).orElse(0));
        if (border == null) {
            border = new Border();
            setInternalId(border, styleReaderContainer.getNextBorderId());
        }
        Fill fill = styleReaderContainer.getFill(ParserUtils.tryParseInt(fillIdValue).orElse(0));
        if (fill == null) {
            fill = new Fill();
            setInternalId(fill, styleReaderContainer.getNextFillId());
        }
        Font font = styleReaderContainer.getFont(ParserUtils.tryParseInt(fontIdValue).orElse(0));
        if (font == null) {
            font = new Font();
            setInternalId(font, styleReaderContainer.getNextFontId());
        }

        Style style = new Style();
        style.setCurrentNumberFormat(numberFormat);
        style.setCurrentBorder(border);
        style.setCurrentFill(fill);
        style.setCurrentFont(font);
        style.setCurrentCellXf(cellXf);
        setInternalId(style, styleReaderContainer.getNextStyleId());
        styleReaderContainer.addStyleComponent(style);
    }

    private static void readAlignment(XMLStreamReader reader, CellXf cellXf) {
        String value = reader.getAttributeValue(null, "shrinkToFit");
        if (value != null && ParserUtils.parseBinaryBoolean(value) == 1) {
            cellXf.setAlignment(TextBreakValue.SHRINK_TO_FIT);
        }
        value = reader.getAttributeValue(null, "wrapText");
        if ("1".equals(value)) {
            cellXf.setAlignment(TextBreakValue.WRAP_TEXT);
        }
        value = reader.getAttributeValue(null, "horizontal");
        cellXf.setHorizontalAlign(CellXf.getHorizontalAlignEnum(value == null ? "" : value));
        value = reader.getAttributeValue(null, "vertical");
        cellXf.setVerticalAlign(CellXf.getVerticalAlignEnum(value == null ? "" : value));
        value = reader.getAttributeValue(null, "indent");
        if (value != null) {
            cellXf.setIndent(ParserUtils.parseInt(value));
        }
        value = reader.getAttributeValue(null, "textRotation");
        if (value != null) {
            int rotation = ParserUtils.parseInt(value);
            cellXf.setTextRotation(rotation > 90 ? 90 - rotation : rotation);
        }
    }

    private static void readProtection(XMLStreamReader reader, CellXf cellXf) {
        if ("1".equals(reader.getAttributeValue(null, "hidden"))) {
            cellXf.setHidden(true);
        }
        if ("0".equals(reader.getAttributeValue(null, "locked"))) {
            cellXf.setLocked(false);
        }
    }

    private void readColors(XMLStreamReader reader) throws XMLStreamException {
        while (moveToChild(reader, "colors")) {
            if (!XmlStreamUtils.isElement(reader, "mruColors")) {
                continue;
            }
            while (moveToChild(reader, "mruColors")) {
                if (XmlStreamUtils.isElement(reader, "color")) {
                    String rgb = reader.getAttributeValue(null, "rgb");
                    if (rgb != null) {
                        styleReaderContainer.addMruColor(rgb);
                    }
                }
            }
        }
    }

    private static boolean moveToChild(XMLStreamReader reader, String parentName) throws XMLStreamException {
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT && reader.getLocalName().equalsIgnoreCase(parentName)) {
                return false;
            }
            if (event == XMLStreamConstants.START_ELEMENT) {
                return true;
            }
        }
        return false;
    }

    private static boolean parseBinaryBooleanAttribute(XMLStreamReader reader, String name) {
        String value = reader.getAttributeValue(null, name);
        return value != null && ParserUtils.parseBinaryBoolean(value) == 1;
    }

    private static void setInternalId(AbstractStyle style, int id) {
        style.setInternalId(Optional.of(id));
    }

    private static ColorSchemeElement parseFontColorSchemeElement(String value) {
        return switch (value) {
            case "1" -> ColorSchemeElement.LIGHT_1;
            case "2" -> ColorSchemeElement.DARK_2;
            case "3" -> ColorSchemeElement.LIGHT_2;
            case "4" -> ColorSchemeElement.ACCENT_1;
            case "5" -> ColorSchemeElement.ACCENT_2;
            case "6" -> ColorSchemeElement.ACCENT_3;
            case "7" -> ColorSchemeElement.ACCENT_4;
            case "8" -> ColorSchemeElement.ACCENT_5;
            case "9" -> ColorSchemeElement.ACCENT_6;
            case "10" -> ColorSchemeElement.HYPERLINK;
            case "11" -> ColorSchemeElement.FOLLOWED_HYPERLINK;
            default -> ColorSchemeElement.DARK_1;
        };
    }

    private static FontFamilyValue parseFontFamilyValue(String value) {
        int index = ParserUtils.parseInt(value);
        for (FontFamilyValue family : FontFamilyValue.values()) {
            if (family.getValue() == index) {
                return family;
            }
        }
        return FontFamilyValue.NOT_APPLICABLE;
    }

    private static CharsetValue parseFontCharsetValue(String value) {
        int index = ParserUtils.parseInt(value);
        for (CharsetValue charset : CharsetValue.values()) {
            if (charset.getValue() == index) {
                return charset;
            }
        }
        return CharsetValue.APPLICATION_DEFINED;
    }

    private record BorderSide(StyleValue style, String color) {
    }
}

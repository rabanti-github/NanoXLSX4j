/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.colors.IndexedColor;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.exceptions.FormatException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.ColorWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.CellXf;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Font;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.styles.StyleManager;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlUtils;

/**
 * Generates the style XML part of an XLSX file.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_WRITER)
class StyleWriter implements PluginWriter {

    private Workbook workbook;
    private StyleManager styles;
    private XmlElement styleSheet;
    private ColorWriter colorWriter;

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public void setWorkbook(Workbook workbook) {
        this.workbook = workbook;
    }

    @Override
    public XmlElement getProperties() {
        return styleSheet;
    }

    @Override
    public void init(BaseWriter baseWriter) {
        styles = baseWriter.getWriterProcessingData().getStyleManager();
        workbook = baseWriter.getWorkbook();
        colorWriter = WriterPluginHandler.resolvePlugin(
                PluginUUID.COLOR_WRITER, ColorWriter.class,
                new ch.rabanti.nanoxlsx4j.writer.internal.writers.ColorWriter()
        );
    }

    @Override
    public void execute() {
        styleSheet = XmlElement.createElement("styleSheet");
        styleSheet.addDefaultXmlNameSpace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        styleSheet.addNameSpaceAttribute("mc", "xmlns", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        styleSheet.addNameSpaceAttribute(
                "x14ac", "xmlns", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
        styleSheet.addAttribute("Ignorable", "x14ac", "mc");

        int numberFormatCount = styles.getNumberFormatStyleNumber();
        int fontCount = styles.getFontStyleNumber();
        int fillCount = styles.getFillStyleNumber();
        int borderCount = styles.getBorderStyleNumber();
        int styleCount = styles.getStyleNumber();

        if (numberFormatCount > 0) {
            XmlElement numberFormats = XmlElement.createElementWithAttribute(
                    "numFmts", "count", ParserUtils.toString(numberFormatCount));
            numberFormats.addChildElements(getNumberFormatElements());
            styleSheet.addChildElement(numberFormats);
        }

        XmlElement fonts = XmlElement.createElementWithAttribute("fonts", "count", ParserUtils.toString(fontCount));
        fonts.addAttribute("knownFonts", "1", "x14ac");
        fonts.addChildElements(getFontElements());
        styleSheet.addChildElement(fonts);

        XmlElement fills = XmlElement.createElementWithAttribute("fills", "count", ParserUtils.toString(fillCount));
        fills.addChildElements(getFillElements());
        styleSheet.addChildElement(fills);

        XmlElement borders = XmlElement.createElementWithAttribute(
                "borders", "count", ParserUtils.toString(borderCount));
        borders.addChildElements(getBorderElements());
        styleSheet.addChildElement(borders);

        XmlElement cellXfs = XmlElement.createElementWithAttribute(
                "cellXfs", "count", ParserUtils.toString(styleCount));
        cellXfs.addChildElements(getCellXfElements());
        styleSheet.addChildElement(cellXfs);

        if (workbook.getWorkbookMetadata() != null) {
            XmlElement mruElement = getMruElement();
            if (mruElement != null) {
                XmlElement colors = styleSheet.addChildElement("colors");
                colors.addChildElement(mruElement);
            }
        }

        WriterPluginHandler.handleInlineQueuePlugins(
                styleSheet, workbook, PluginUUID.STYLE_INLINE_WRITER);
    }

    private List<XmlElement> getBorderElements() {
        Border[] borderStyles = styles.getBorders();
        List<XmlElement> borders = new ArrayList<>(borderStyles.length);
        for (Border item : borderStyles) {
            XmlElement border = XmlElement.createElement("border");
            if (item.isDiagonalDown()) {
                border.addAttribute("diagonalDown", "1");
            }
            if (item.isDiagonalUp()) {
                border.addAttribute("diagonalUp", "1");
            }
            addBorderSide(border, "left", item.getLeftStyle(), item.getLeftColor());
            addBorderSide(border, "right", item.getRightStyle(), item.getRightColor());
            addBorderSide(border, "top", item.getTopStyle(), item.getTopColor());
            addBorderSide(border, "bottom", item.getBottomStyle(), item.getBottomColor());
            addBorderSide(border, "diagonal", item.getDiagonalStyle(), item.getDiagonalColor());
            borders.add(border);
        }
        return borders;
    }

    private static void addBorderSide(
            XmlElement border, String name, Border.StyleValue style, String color) {
        if (style == Border.StyleValue.NONE) {
            border.addChildElement(name);
            return;
        }
        XmlElement side = border.addChildElementWithAttribute(name, "style", Border.getStyleName(style));
        if (ParserUtils.isNullOrEmpty(color)) {
            side.addChildElementWithAttribute("color", "auto", "1");
        } else {
            side.addChildElementWithAttribute("color", "rgb", color);
        }
    }

    private List<XmlElement> getFontElements() {
        Font[] fontStyles = styles.getFonts();
        List<XmlElement> fonts = new ArrayList<>(fontStyles.length);
        for (Font item : fontStyles) {
            XmlElement font = XmlElement.createElement("font");
            if (item.isBold()) {
                font.addChildElement("b");
            }
            if (item.isItalic()) {
                font.addChildElement("i");
            }
            if (item.isStrike()) {
                font.addChildElement("strike");
            }
            if (item.isOutline()) {
                font.addChildElement("outline");
            }
            if (item.isShadow()) {
                font.addChildElement("shadow");
            }
            if (item.isCondense()) {
                font.addChildElement("condense");
            }
            if (item.isExtend()) {
                font.addChildElement("extend");
            }
            if (item.getUnderline() == Font.UnderlineValue.SINGLE) {
                font.addChildElement("u");
            } else if (item.getUnderline() != Font.UnderlineValue.NONE) {
                font.addChildElementWithAttribute("u", "val", Font.getUnderlineName(item.getUnderline()));
            }
            if (item.getVerticalAlign() != Font.VerticalTextAlignValue.NONE) {
                font.addChildElementWithAttribute(
                        "vertAlign", "val", Font.getVerticalTextAlignName(item.getVerticalAlign()));
            }
            font.addChildElementWithAttribute("sz", "val", ParserUtils.toString(item.getSize()));
            if (item.getColorValue() != null && item.getColorValue().isDefined()) {
                XmlElement color = XmlElement.createElement("color");
                color.addAttributes(colorWriter.getAttributes(item.getColorValue()));
                font.addChildElement(color);
            }
            font.addChildElementWithAttribute("name", "val", item.getName());
            font.addChildElementWithAttribute("family", "val", ParserUtils.toString(item.getFamily().getValue()));
            if (item.getScheme() == Font.SchemeValue.MAJOR) {
                font.addChildElementWithAttribute("scheme", "val", "major");
            } else if (item.getScheme() == Font.SchemeValue.MINOR) {
                font.addChildElementWithAttribute("scheme", "val", "minor");
            }
            font.addChildElementWithAttribute("charset", "val", ParserUtils.toString(item.getCharset().getValue()));
            fonts.add(font);
        }
        return fonts;
    }

    private List<XmlElement> getFillElements() {
        Fill[] fillStyles = styles.getFills();
        List<XmlElement> fills = new ArrayList<>(fillStyles.length);
        for (Fill fill : fillStyles) {
            XmlElement fillElement = XmlElement.createElement("fill");
            XmlElement patternFill = fillElement.addChildElement("patternFill");
            patternFill.addAttribute("patternType", Fill.getPatternName(fill.getPatternFill()));
            if (fill.getPatternFill() == Fill.PatternValue.SOLID) {
                patternFill.addChildElement(createColorElement("fgColor", fill.getForegroundColor()));
                if (fill.getBackgroundColor().isDefined()) {
                    patternFill.addChildElement(createColorElement("bgColor", fill.getBackgroundColor()));
                } else if (fill.getForegroundColor().getType() == Color.ColorType.RGB
                        || fill.getForegroundColor().getType() == Color.ColorType.THEME) {
                    patternFill.addChildElement(createColorElement(
                            "bgColor", Color.createIndexed(IndexedColor.DEFAULT_INDEXED_COLOR)));
                }
            } else if (fill.getPatternFill() != Fill.PatternValue.NONE) {
                patternFill.addChildElement(createColorElement("fgColor", fill.getForegroundColor()));
                patternFill.addChildElement(createColorElement("bgColor", fill.getBackgroundColor()));
            }
            fills.add(fillElement);
        }
        return fills;
    }

    private XmlElement createColorElement(String name, Color color) {
        XmlElement element = XmlElement.createElement(name);
        element.addAttributes(colorWriter.getAttributes(color));
        return element;
    }

    private List<XmlElement> getNumberFormatElements() {
        NumberFormat[] numberFormats = styles.getNumberFormats();
        List<XmlElement> elements = new ArrayList<>(numberFormats.length);
        for (NumberFormat item : numberFormats) {
            if (!item.isCustomFormat()) {
                continue;
            }
            if (ParserUtils.isNullOrEmpty(item.getCustomFormatCode())) {
                throw new FormatException("The number format style component with the ID "
                        + ParserUtils.toString(item.getCustomFormatId()) + " cannot be null or empty");
            }
            XmlElement element = XmlElement.createElementWithAttribute(
                    "numFmt", "formatCode", XmlUtils.sanitizeXmlValue(item.getCustomFormatCode()));
            element.addAttribute("numFmtId", ParserUtils.toString(item.getCustomFormatId()));
            elements.add(element);
        }
        return elements;
    }

    private List<XmlElement> getCellXfElements() {
        Style[] styleItems = styles.getStyles();
        List<XmlElement> cellXfs = new ArrayList<>(styleItems.length);
        for (Style style : styleItems) {
            CellXf currentCellXf = style.getCurrentCellXf();
            int textRotation = currentCellXf.calculateInternalRotation();
            XmlElement alignment = getAlignmentElement(currentCellXf, textRotation);
            XmlElement protection = getProtectionElement(currentCellXf);
            XmlElement cellXf = XmlElement.createElement("xf");

            NumberFormat numberFormat = style.getCurrentNumberFormat();
            int numberFormatId = numberFormat.isCustomFormat()
                    ? numberFormat.getCustomFormatId()
                    : numberFormat.getNumber().getValue();
            cellXf.addAttribute("numFmtId", ParserUtils.toString(numberFormatId));
            cellXf.addAttribute(
                    "borderId", ParserUtils.toString(
                            style.getCurrentBorder().getInternalId().orElseThrow())
            );
            cellXf.addAttribute(
                    "fillId", ParserUtils.toString(
                            style.getCurrentFill().getInternalId().orElseThrow())
            );
            cellXf.addAttribute(
                    "fontId", ParserUtils.toString(
                            style.getCurrentFont().getInternalId().orElseThrow())
            );

            if (!style.getCurrentFont().isDefaultFont()) {
                cellXf.addAttribute("applyFont", "1");
            }
            if (style.getCurrentFill().getPatternFill() != Fill.PatternValue.NONE) {
                cellXf.addAttribute("applyFill", "1");
            }
            if (!style.getCurrentBorder().isEmpty()) {
                cellXf.addAttribute("applyBorder", "1");
            }
            if (alignment != null || currentCellXf.isForceApplyAlignment()) {
                cellXf.addAttribute("applyAlignment", "1");
            }
            if (protection != null) {
                cellXf.addAttribute("applyProtection", "1");
            }
            if (numberFormat.getNumber() != NumberFormat.FormatNumber.NONE) {
                cellXf.addAttribute("applyNumberFormat", "1");
            }
            if (alignment != null || protection != null) {
                cellXf.addChildElement(alignment);
                cellXf.addChildElement(protection);
            }
            cellXfs.add(cellXf);
        }
        return cellXfs;
    }

    private static XmlElement getAlignmentElement(CellXf cellXf, int textRotation) {
        if (cellXf.getHorizontalAlign() == CellXf.HorizontalAlignValue.NONE
                && cellXf.getVerticalAlign() == CellXf.VerticalAlignValue.NONE
                && cellXf.getAlignment() == CellXf.TextBreakValue.NONE
                && textRotation == 0) {
            return null;
        }

        XmlElement alignment = XmlElement.createElement("alignment");
        if (cellXf.getHorizontalAlign() != CellXf.HorizontalAlignValue.NONE) {
            alignment.addAttribute("horizontal", CellXf.getHorizontalAlignName(cellXf.getHorizontalAlign()));
        }
        if (cellXf.getVerticalAlign() != CellXf.VerticalAlignValue.NONE) {
            alignment.addAttribute("vertical", CellXf.getVerticalAlignName(cellXf.getVerticalAlign()));
        }
        if (cellXf.getIndent() > 0
                && (cellXf.getHorizontalAlign() == CellXf.HorizontalAlignValue.LEFT
                || cellXf.getHorizontalAlign() == CellXf.HorizontalAlignValue.RIGHT
                || cellXf.getHorizontalAlign() == CellXf.HorizontalAlignValue.DISTRIBUTED)) {
            alignment.addAttribute("indent", ParserUtils.toString(cellXf.getIndent()));
        }
        if (cellXf.getAlignment() == CellXf.TextBreakValue.SHRINK_TO_FIT) {
            alignment.addAttribute("shrinkToFit", "1");
        } else if (cellXf.getAlignment() != CellXf.TextBreakValue.NONE) {
            alignment.addAttribute("wrapText", "1");
        }
        if (textRotation != 0) {
            alignment.addAttribute("textRotation", ParserUtils.toString(textRotation));
        }
        return alignment;
    }

    private static XmlElement getProtectionElement(CellXf cellXf) {
        if (cellXf.isLocked() && !cellXf.isHidden()) {
            return null;
        }
        XmlElement protection = XmlElement.createElement("protection");
        if (cellXf.isHidden()) {
            protection.addAttribute("hidden", "1");
        }
        if (!cellXf.isLocked()) {
            protection.addAttribute("locked", "0");
        }
        return protection;
    }

    private XmlElement getMruElement() {
        Set<String> colors = new LinkedHashSet<>();
        for (Color color : workbook.getMruColors()) {
            if (!color.isDefined()
                    || (color.getType() != Color.ColorType.RGB && color.getType() != Color.ColorType.INDEXED)) {
                continue;
            }
            SrgbColor srgbColor = color.getType() == Color.ColorType.RGB
                    ? color.getRgbColor()
                    : color.getIndexedColor().getSrgbColor();
            String defaultColor = SrgbColor.DEFAULT_SRGB_COLOR.startsWith("#")
                    ? SrgbColor.DEFAULT_SRGB_COLOR.substring(1)
                    : SrgbColor.DEFAULT_SRGB_COLOR;
            if (!defaultColor.equals(srgbColor.getStringValue())) {
                colors.add(srgbColor.getStringValue());
            }
        }
        if (colors.isEmpty()) {
            return null;
        }
        XmlElement mruColors = XmlElement.createElement("mruColors");
        for (String color : colors) {
            mruColors.addChildElementWithAttribute("color", "rgb", color);
        }
        return mruColors;
    }
}

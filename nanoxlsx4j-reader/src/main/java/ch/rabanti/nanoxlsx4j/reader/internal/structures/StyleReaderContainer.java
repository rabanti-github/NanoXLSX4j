/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.structures;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import ch.rabanti.nanoxlsx4j.styles.AbstractStyle;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.CellXf;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Font;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat;
import ch.rabanti.nanoxlsx4j.styles.Style;

/** Holds preprocessed styles and style components while an XLSX package is read. */
public class StyleReaderContainer {

    private final List<CellXf> cellXfs = new ArrayList<>();
    private final Map<Integer, NumberFormat> numberFormats = new HashMap<>();
    private final List<Style> styles = new ArrayList<>();
    private final List<Border> borders = new ArrayList<>();
    private final List<Fill> fills = new ArrayList<>();
    private final List<Font> fonts = new ArrayList<>();
    private final List<String> mruColors = new ArrayList<>();

    /** @return number of resolved composite styles */
    public int getStyleCount() {
        return styles.size();
    }

    /** Adds a style component to its type-specific collection. */
    public void addStyleComponent(AbstractStyle component) {
        if (component.getClass() == CellXf.class) {
            cellXfs.add((CellXf) component);
        } else if (component.getClass() == NumberFormat.class) {
            NumberFormat numberFormat = (NumberFormat) component;
            numberFormat.getInternalId().ifPresent(id -> numberFormats.putIfAbsent(id, numberFormat));
        } else if (component.getClass() == Style.class) {
            styles.add((Style) component);
        } else if (component.getClass() == Border.class) {
            borders.add((Border) component);
        } else if (component.getClass() == Fill.class) {
            fills.add((Fill) component);
        } else if (component.getClass() == Font.class) {
            fonts.add((Font) component);
        }
    }

    public Style getStyle(int index) {
        return getListValue(styles, index);
    }

    public NumberFormat getNumberFormat(int index) {
        return numberFormats.get(index);
    }

    public Border getBorder(int index) {
        return getListValue(borders, index);
    }

    public Fill getFill(int index) {
        return getListValue(fills, index);
    }

    public Font getFont(int index) {
        return getListValue(fonts, index);
    }

    public int getNextStyleId() {
        return styles.size();
    }

    public int getNextCellXfId() {
        return cellXfs.size();
    }

    public int getNextBorderId() {
        return borders.size();
    }

    public int getNextFillId() {
        return fills.size();
    }

    public int getNextFontId() {
        return fonts.size();
    }

    public void addMruColor(String value) {
        mruColors.add(value);
    }

    public List<String> getMruColors() {
        return mruColors;
    }

    private static <T> T getListValue(List<T> values, int index) {
        return index >= 0 && index < values.size() ? values.get(index) : null;
    }
}

package ch.rabanti.nanoxlsx4j.roundtrip.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;

import java.io.IOException;
import java.math.BigDecimal;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.Font.CharsetValue;
import ch.rabanti.nanoxlsx4j.styles.Font.FontFamilyValue;
import ch.rabanti.nanoxlsx4j.styles.Font.SchemeValue;
import ch.rabanti.nanoxlsx4j.styles.Font.UnderlineValue;
import ch.rabanti.nanoxlsx4j.styles.Font.VerticalTextAlignValue;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.themes.Theme.ColorSchemeElement;

class FontWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the 'bold' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void boldFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setBold(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isBold());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'italic' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void italicFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setItalic(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isItalic());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'strike' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void strikeFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setStrike(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isStrike());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'outline' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void outlineFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setOutline(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isOutline());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'shadow' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void shadowFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setShadow(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isShadow());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'condense' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void condenseFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setCondense(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isCondense());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'extend' value when writing and reading a Font style")
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"}
    )
    void extendFontTest(boolean styleValue, String givenValue) throws IOException {
        Object value = styleValue ? givenValue : Float.valueOf(givenValue);
        Style style = new Style();
        style.getCurrentFont().setExtend(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().isExtend());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'underline' value when writing and reading a Font style")
    @CsvSource(
            {
                    "SINGLE, test",
                    "DOUBLE, 0.5f",
                    "DOUBLE_ACCOUNTING, true",
                    "SINGLE_ACCOUNTING, 42",
                    "NONE, ''"
            }
    )
    void underlineFontTest(UnderlineValue styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setUnderline(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getUnderline());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'vertical alignment' value when writing and reading a Font style")
    @CsvSource(
            {
                    "BASELINE, -22.3378925d",
                    "SUBSCRIPT, test",
                    "SUPERSCRIPT, 0.5f",
                    "NONE, true"
            }
    )
    void verticalAlignFontTest(VerticalTextAlignValue styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setVerticalAlign(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getVerticalAlign());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'size' value when writing and reading a Font style")
    @CsvSource(
            {
                    "10.5, test",
                    "11, 0.5f",
                    "50.55, true"
            }
    )
    void sizeFontTest(float styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setSize(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getSize());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'theme' value when writing and reading a Font style")
    @CsvSource(
            {
                    "DARK_1, test",
                    "LIGHT_1, 0.5f",
                    "DARK_2, true",
                    "LIGHT_2, 42",
                    "ACCENT_1, false",
                    "ACCENT_2,",
                    "ACCENT_3, ' '",
                    "ACCENT_4, -3.33f",
                    "ACCENT_5, 0",
                    "ACCENT_6, ''",
                    "HYPERLINK, test",
                    "FOLLOWED_HYPERLINK, 0.5f"
            }
    )
    void themeFontTest(ColorSchemeElement styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setColorValue(Color.createTheme(styleValue));
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getColorValue().getThemeColor().getColorValue());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'colorValue' value when writing and reading a Font style")
    @CsvSource(
            {
                    "FFAABBCC, test",
                    "CC33AA, 0.5f"
            }
    )
    void colorValueFontTest(String styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setColorValue(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(Color.createRgb(styleValue), cell.getCellStyle().getCurrentFont().getColorValue());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'name' value when writing and reading a Font style")
    @CsvSource(
            {
                    "' ', test",
                    "test, 0.5f"
            }
    )
    void nameFontTest(String styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setName(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getName());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'family' value when writing and reading a Font style")
    @CsvSource(
            {
                    "DECORATIVE, test, test",
                    "MODERN, 0.5f, 0.5f",
                    "ROMAN, true, true",
                    "SCRIPT, 42, 42",
                    "SWISS,,",
                    "NOT_APPLICABLE, '', ''",
                    "RESERVED_1, -0.55f, -0.55f",
                    "RESERVED_2, test, test",
                    "RESERVED_3, false, false",
                    "RESERVED_4, 0, 0",
                    "RESERVED_5, 9223372036854775807L, 9223372036854775807L",
                    "RESERVED_6, -3.4028235E38f, -3.4028235E38f",
                    "RESERVED_7, 4294967295L, 4294967295L",
                    "RESERVED_8, 18446744073709551615, 18446744073709551615",
                    "RESERVED_9, 127, 127"
            }
    )
    void familyFontTest(FontFamilyValue styleValue, String givenValue, String expectedValue)
            throws IOException {
        Style style = new Style();
        style.getCurrentFont().setFamily(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, cellValue(expectedValue), style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getFamily());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'scheme' value when writing and reading a Font style")
    @CsvSource(
            {
                    "MINOR, test",
                    "MAJOR, 0.5f"
            }
    )
    void schemeFontTest(SchemeValue styleValue, String givenValue) throws IOException {
        Style style = new Style();
        style.getCurrentFont().setScheme(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, value, style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getScheme());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'charset' value when writing and reading a Font style")
    @CsvSource(
            {
                    "ANSI, test, test",
                    "APPLICATION_DEFINED, 0.5f, 0.5f",
                    "ARABIC, true, true",
                    "BALTIC, 42, 42",
                    "BIG_5,,",
                    "DEFAULT, '', ''",
                    "EASTERN_EUROPEAN, -0.55d, -0.55f",
                    "GBK, false, false",
                    "GREEK, 2147483647, 2147483647",
                    "HANGUL, 1.7976931348623157E308d, 1.7976931348623157E308d",
                    "HEBREW, -3.4028235E38f, -3.4028235E38f",
                    "JIS, 127, 127",
                    "JOHAB, 4294967295L, 4294967295L",
                    "MACINTOSH, 9223372036854775807L, 9223372036854775807L",
                    "OEM, 18446744073709551615, 18446744073709551615",
                    "RUSSIAN, -1, -1",
                    "SYMBOLS, 0, 0",
                    "THAI, ' ', ' '",
                    "TURKISH, 0.0f, 0",
                    "VIETNAMESE, 0x0, 0"
            }
    )
    void charsetFontTest(CharsetValue styleValue, String givenValue, String expectedValue)
            throws IOException {
        Style style = new Style();
        style.getCurrentFont().setCharset(styleValue);
        Object value = cellValue(givenValue);
        Cell cell = saveAndReadStyledCell(value, cellValue(expectedValue), style);
        assertEquals(styleValue, cell.getCellStyle().getCurrentFont().getCharset());
    }

    private static Cell saveAndReadStyledCell(Object givenValue, Object expectedValue, Style style) throws IOException {
        Cell cell = TestUtils.saveAndReadStyledCell(givenValue, style, "A1");
        if (expectedValue instanceof Number expectedNumber) {
            Number actual = assertInstanceOf(Number.class, cell.getValue());
            if (expectedNumber instanceof Float) {
                assertEquals(expectedNumber.floatValue(), actual.floatValue());
            } else if (expectedNumber instanceof Double) {
                assertEquals(expectedNumber.doubleValue(), actual.doubleValue());
            } else {
                assertEquals(
                        new BigDecimal(expectedNumber.toString()).stripTrailingZeros(),
                        new BigDecimal(actual.toString()).stripTrailingZeros()
                );
            }
        } else {
            assertEquals(expectedValue, cell.getValue());
        }
        return cell;
    }

    // Preserve the numeric types and ranges of the reference's inline data.
    private static Object cellValue(String value) {
        return switch (value) {
            case null -> null;
            case "true", "false" -> Boolean.valueOf(value);
            case "0", "42", "127", "-1", "2147483647" -> Integer.valueOf(value);
            case "0x0" -> Integer.decode(value);
            case "4294967295L", "9223372036854775807L" -> Long.valueOf(value.substring(0, value.length() - 1));
            case "0.5f", "-3.33f", "-0.55f", "-3.4028235E38f", "0.0f" -> Float.valueOf(value);
            case "-22.3378925d", "-0.55d", "1.7976931348623157E308d" -> Double.valueOf(value);
            case "18446744073709551615" -> new BigDecimal(value);
            default -> value;
        };
    }
}

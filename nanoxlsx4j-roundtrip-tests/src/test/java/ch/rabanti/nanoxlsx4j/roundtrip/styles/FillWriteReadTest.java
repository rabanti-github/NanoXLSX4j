package ch.rabanti.nanoxlsx4j.roundtrip.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.colors.Color;
import ch.rabanti.nanoxlsx4j.colors.IndexedColor;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.Fill;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.themes.Theme.ColorSchemeElement;

class FillWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the 'foreground' value when writing and reading a Fill style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD,"
            }
    )
    void foregroundColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(color);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");

        assertEquals(color, cell.getCellStyle().getCurrentFill().getForegroundColor().getArgbValue());
        assertNotEquals(Fill.PatternValue.NONE, cell.getCellStyle().getCurrentFill().getPatternFill());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'background' value when writing and reading a Fill style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD,"
            }
    )
    void backgroundColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setBackgroundColor(color);
        style.getCurrentFill().setPatternFill(Fill.PatternValue.DARK_GRAY);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");

        assertEquals(color, cell.getCellStyle().getCurrentFill().getBackgroundColor().getArgbValue());
        assertEquals(Fill.PatternValue.DARK_GRAY, cell.getCellStyle().getCurrentFill().getPatternFill());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'Theme foreground color' when writing and reading a Fill style")
    @CsvSource(
            {
                    "ACCENT_1, test",
                    "DARK_1, 0.5",
                    "LIGHT_1, true"
            }
    )
    void themeForegroundColorTest(ColorSchemeElement themeColor, String value) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createTheme(themeColor));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.SOLID);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");

        Color foreground = cell.getCellStyle().getCurrentFill().getForegroundColor();
        assertEquals(themeColor, foreground.getThemeColor().getColorValue());
        assertNull(foreground.getTint());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'Theme foreground color with tint' when writing and reading a Fill style")
    @CsvSource(
            {
                    "ACCENT_2, -0.25",
                    "ACCENT_3, 0.5"
            }
    )
    void themeForegroundColorWithTintTest(ColorSchemeElement themeColor, double tint) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createTheme(themeColor, tint));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.SOLID);

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        Color foreground = cell.getCellStyle().getCurrentFill().getForegroundColor();
        assertEquals(themeColor, foreground.getThemeColor().getColorValue());
        assertEquals(tint, foreground.getTint());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'System foreground color' when writing and reading a Fill style")
    @CsvSource(
            {
                    "MENU",
                    "CAPTION_TEXT",
                    "APP_WORKSPACE"}
    )
    void systemForegroundColorTest(SystemColor.Value systemColor) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createSystem(systemColor));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.SOLID);

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        Color foreground = cell.getCellStyle().getCurrentFill().getForegroundColor();
        assertEquals(systemColor, foreground.getSystemColor().getColorValue());
    }

    @Test
    @DisplayName("Test of the 'Auto foreground color' when writing and reading a Fill style")
    void autoForegroundColorTest() throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createAuto());
        style.getCurrentFill().setPatternFill(Fill.PatternValue.SOLID);

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        Color foreground = cell.getCellStyle().getCurrentFill().getForegroundColor();
        assertEquals(Color.ColorType.AUTO, foreground.getType());
        assertTrue(foreground.isAuto());
    }

    @Test
    @DisplayName("Test of 'None' foreground color when writing and reading a Fill style")
    void noneForegroundColorTest() throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createNone());

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        Color foreground = cell.getCellStyle().getCurrentFill().getForegroundColor();
        assertFalse(foreground.isDefined());
        assertEquals(Color.ColorType.NONE, foreground.getType());
    }

    @Test
    @DisplayName("Test string to Color conversion in Fill")
    void stringColorConversionTest() throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor("FF112233");

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        assertEquals(
                "FF112233", cell.getCellStyle().getCurrentFill().getForegroundColor().getRgbColor().getColorValue());
    }

    @Test
    @DisplayName("Test int to IndexedColor conversion in Fill")
    void indexedColorConversionTest() throws IOException {
        Style style = new Style();
        // Java uses the explicit color factory for the C# implicit integer conversion.
        style.getCurrentFill().setForegroundColor(Color.createIndexed(10));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.DARK_GRAY);

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        assertEquals(
                10, cell.getCellStyle().getCurrentFill().getForegroundColor().getIndexedColor().getColorValue().value);
    }

    @ParameterizedTest
    @DisplayName("Test of the 'patternFill' value when writing and reading a Fill style")
    @CsvSource(
            {
                    "SOLID, test",
                    "DARK_GRAY, 0.5",
                    "GRAY_0625, true",
                    "GRAY_125,",
                    "LIGHT_GRAY, ''",
                    "MEDIUM_GRAY, 0",
                    "NONE, true"
            }
    )
    void patternValueTest(Fill.PatternValue pattern, String value) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setPatternFill(pattern);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");

        assertEquals(pattern, cell.getCellStyle().getCurrentFill().getPatternFill());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'IndexedColor' value when writing and reading a Fill style")
    @CsvSource("RED_2, test")
    void indexedColorTest(IndexedColor.Value indexedColor, String value) throws IOException {
        Style style = new Style();
        style.getCurrentFill().setForegroundColor(Color.createIndexed(indexedColor));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.DARK_GRAY);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(
                new IndexedColor(indexedColor),
                cell.getCellStyle().getCurrentFill().getForegroundColor().getIndexedColor()
        );

        style = new Style();
        style.getCurrentFill().setBackgroundColor(Color.createIndexed(indexedColor));
        style.getCurrentFill().setPatternFill(Fill.PatternValue.DARK_GRAY);
        cell = TestUtils.saveAndReadStyledCell(value, style, "A1");

        assertEquals(
                new IndexedColor(indexedColor),
                cell.getCellStyle().getCurrentFill().getBackgroundColor().getIndexedColor()
        );
    }

    @Test
    @DisplayName("Solid RGB fill writes default bgColor indexed=64 when background is not explicitly defined")
    void solidRgbFillWritesDefaultIndexedBackgroundTest() throws IOException {
        Style style = new Style();
        Fill fill = new Fill();
        fill.setPatternFill(Fill.PatternValue.SOLID);
        fill.setForegroundColor(Color.createRgb("FF0000"));
        fill.setBackgroundColor(Color.createNone());
        style.setCurrentFill(fill);
        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        assertEquals(
                64, cell.getCellStyle().getCurrentFill().getBackgroundColor().getIndexedColor().getColorValue().value);
    }

    @Test
    @DisplayName("Solid Theme fill writes default bgColor indexed=64 when background is not explicitly defined")
    void solidThemeFillWritesDefaultIndexedBackgroundTest() throws IOException {
        Style style = new Style();
        Fill fill = new Fill();
        fill.setPatternFill(Fill.PatternValue.SOLID);
        fill.setForegroundColor(Color.createTheme(ColorSchemeElement.ACCENT_1));
        fill.setBackgroundColor(Color.createNone());
        style.setCurrentFill(fill);
        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");

        assertEquals(
                64, cell.getCellStyle().getCurrentFill().getBackgroundColor().getIndexedColor().getColorValue().value);
    }

    // Restore the cell value types from the reference's inline data.
    private static Object cellValue(String value) {
        return switch (value) {
            case null -> null;
            case "0.5" -> Float.valueOf(value);
            case "true" -> Boolean.valueOf(value);
            case "0" -> Integer.valueOf(value);
            default -> value;
        };
    }
}

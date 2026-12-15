package ch.rabanti.nanoxlsx4j.roundtrip.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.Border;
import ch.rabanti.nanoxlsx4j.styles.Style;

class BorderWriteReadTest {
    @ParameterizedTest
    @DisplayName("Test of the 'diagonal' value when writing and reading a Border style")
    @CsvSource(
            {
                    "FFAACC00, test, true, true",
                    "FFAADD00, 0.5, true, false",
                    "FFDDCC00, true, false, true",
                    "FFAACCDD, , false, false",
                    "'', 22, true, true"
            }
    )
    void diagonalColorTest(String color, String value, boolean diagonalUp, boolean diagonalDown) throws IOException {
        Style style = new Style();
        style.getCurrentBorder().setDiagonalColor(color);
        style.getCurrentBorder().setDiagonalStyle(Border.StyleValue.DASH_DOT);
        style.getCurrentBorder().setDiagonalUp(diagonalUp);
        style.getCurrentBorder().setDiagonalDown(diagonalDown);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(color, cell.getCellStyle().getCurrentBorder().getDiagonalColor());
        assertEquals(Border.StyleValue.DASH_DOT, cell.getCellStyle().getCurrentBorder().getDiagonalStyle());
        assertEquals(diagonalUp, cell.getCellStyle().getCurrentBorder().isDiagonalUp());
        assertEquals(diagonalDown, cell.getCellStyle().getCurrentBorder().isDiagonalDown());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'top' value when writing and reading a Border style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD, ",
                    "'', 22"
            }
    )
    void topColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentBorder().setTopColor(color);
        style.getCurrentBorder().setTopStyle(Border.StyleValue.DOUBLE);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(color, cell.getCellStyle().getCurrentBorder().getTopColor());
        assertEquals(Border.StyleValue.DOUBLE, cell.getCellStyle().getCurrentBorder().getTopStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'bottom' value when writing and reading a Border style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD, ",
                    "'', 22"
            }
    )
    void bottomColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentBorder().setBottomColor(color);
        style.getCurrentBorder().setBottomStyle(Border.StyleValue.THIN);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(color, cell.getCellStyle().getCurrentBorder().getBottomColor());
        assertEquals(Border.StyleValue.THIN, cell.getCellStyle().getCurrentBorder().getBottomStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'left' value when writing and reading a Border style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD, ",
                    "'', 22"
            }
    )
    void leftColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentBorder().setLeftColor(color);
        style.getCurrentBorder().setLeftStyle(Border.StyleValue.DASH_DOT_DOT);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(color, cell.getCellStyle().getCurrentBorder().getLeftColor());
        assertEquals(Border.StyleValue.DASH_DOT_DOT, cell.getCellStyle().getCurrentBorder().getLeftStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the 'right' value when writing and reading a Border style")
    @CsvSource(
            {
                    "FFAACC00, test",
                    "FFAADD00, 0.5",
                    "FFDDCC00, true",
                    "FFAACCDD, ",
                    "'', 22"
            }
    )
    void rightColorTest(String color, String value) throws IOException {
        Style style = new Style();
        style.getCurrentBorder().setRightColor(color);
        style.getCurrentBorder().setRightStyle(Border.StyleValue.DASHED);

        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(color, cell.getCellStyle().getCurrentBorder().getRightColor());
        assertEquals(Border.StyleValue.DASHED, cell.getCellStyle().getCurrentBorder().getRightStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the style value when writing and reading a Border style")
    @CsvSource(
            {
                    "DASH_DOT_DOT, BOTTOM",
                    "DASH_DOT, TOP",
                    "DASHED, LEFT",
                    "DOTTED, RIGHT",
                    "HAIR, DIAGONAL",
                    "MEDIUM, BOTTOM",
                    "MEDIUM_DASH_DOT, TOP",
                    "MEDIUM_DASH_DOT_DOT, LEFT",
                    "MEDIUM_DASHED, RIGHT",
                    "SLANT_DASH_DOT, DIAGONAL",
                    "THIN, BOTTOM",
                    "DOUBLE, TOP",
                    "THICK, LEFT",
                    "NONE, RIGHT"
            }
    )
    void borderStyleTest(Border.StyleValue styleValue, BorderDirection direction) throws IOException {
        Style style = new Style();
        Border border = style.getCurrentBorder();
        switch (direction) {
            case DIAGONAL -> border.setDiagonalStyle(styleValue);
            case LEFT -> border.setLeftStyle(styleValue);
            case RIGHT -> border.setRightStyle(styleValue);
            case TOP -> border.setTopStyle(styleValue);
            case BOTTOM -> border.setBottomStyle(styleValue);
        }

        Cell cell = TestUtils.saveAndReadStyledCell("test", style, "A1");
        Border readBorder = cell.getCellStyle().getCurrentBorder();
        switch (direction) {
            case DIAGONAL -> assertEquals(styleValue, readBorder.getDiagonalStyle());
            case LEFT -> assertEquals(styleValue, readBorder.getLeftStyle());
            case RIGHT -> assertEquals(styleValue, readBorder.getRightStyle());
            case TOP -> assertEquals(styleValue, readBorder.getTopStyle());
            case BOTTOM -> assertEquals(styleValue, readBorder.getBottomStyle());
        }
    }

    // Restore the cell value types from the reference's inline data.
    private static Object cellValue(String value) {
        return switch (value) {
            case null -> null;
            case "0.5" -> Float.valueOf(value);
            case "true" -> Boolean.valueOf(value);
            case "22" -> Integer.valueOf(value);
            default -> value;
        };
    }

    private enum BorderDirection {
        DIAGONAL,
        LEFT,
        RIGHT,
        TOP,
        BOTTOM
    }
}

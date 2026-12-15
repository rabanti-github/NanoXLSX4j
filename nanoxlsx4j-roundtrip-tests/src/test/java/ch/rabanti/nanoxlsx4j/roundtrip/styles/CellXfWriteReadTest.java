package ch.rabanti.nanoxlsx4j.roundtrip.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.CellXf.HorizontalAlignValue;
import ch.rabanti.nanoxlsx4j.styles.CellXf.TextBreakValue;
import ch.rabanti.nanoxlsx4j.styles.CellXf.VerticalAlignValue;
import ch.rabanti.nanoxlsx4j.styles.Style;

class CellXfWriteReadTest {
    @ParameterizedTest
    @CsvSource(
            {
                    "true, test",
                    "false, 0.5"
            }
    )
    @DisplayName("Test of the 'ForceApplyAlignment' value when writing and reading a CellXF style")
    void forceApplyAlignmentCellXfTest(boolean styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setForceApplyAlignment(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentCellXf().isForceApplyAlignment());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "false, false, test",
                    "false, true, 0.5",
                    "true, false, 22",
                    "true, true, true"
            }
    )
    @DisplayName("Test of the 'Hidden' and 'Locked' values when writing and reading a CellXF style")
    void hiddenCellXfTest(boolean hiddenStyleValue, boolean lockedStyleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setHidden(hiddenStyleValue);
        style.getCurrentCellXf().setLocked(lockedStyleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(hiddenStyleValue, cell.getCellStyle().getCurrentCellXf().isHidden());
        assertEquals(lockedStyleValue, cell.getCellStyle().getCurrentCellXf().isLocked());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "SHRINK_TO_FIT, test",
                    "WRAP_TEXT, 0.5",
                    "NONE, true"
            }
    )
    @DisplayName("Test of the 'Alignment' value when writing and reading a CellXF style")
    void alignmentCellXfTest(TextBreakValue styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setAlignment(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentCellXf().getAlignment());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "JUSTIFY, test",
                    "CENTER, 0.5",
                    "CENTER_CONTINUOUS, true",
                    "DISTRIBUTED, 22",
                    "FILL, false",
                    "GENERAL, ''",
                    "LEFT, -2.11",
                    "RIGHT, test",
                    "NONE, ' '"
            }
    )
    @DisplayName("Test of the 'HorizontalAlign' value when writing and reading a CellXF style")
    void horizontalAlignCellXfTest(HorizontalAlignValue styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setHorizontalAlign(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentCellXf().getHorizontalAlign());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "JUSTIFY, test",
                    "CENTER, 0.5",
                    "BOTTOM, true",
                    "TOP, 22",
                    "DISTRIBUTED, false",
                    "NONE, ' '"
            }
    )
    @DisplayName("Test of the 'VerticalAlign' value when writing and reading a CellXF style")
    void verticalAlignCellXfTest(VerticalAlignValue styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setVerticalAlign(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentCellXf().getVerticalAlign());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "0, LEFT, 0, test",
                    "0, RIGHT, 0, test",
                    "0, DISTRIBUTED, 0, test",
                    "0, CENTER, 0, test",
                    "1, LEFT, 1, 0.5",
                    "1, RIGHT, 1, 0.5",
                    "1, DISTRIBUTED, 1, 0.5",
                    "1, CENTER, 0, 0.5",
                    "5, LEFT, 5, true",
                    "5, RIGHT, 5, true",
                    "5, DISTRIBUTED, 5, true",
                    "5, CENTER, 0, true",
                    "64, LEFT, 64, 22",
                    "64, RIGHT, 64, 22",
                    "64, DISTRIBUTED, 64, 22",
                    "64, CENTER, 0, 22"
            }
    )
    @DisplayName("Test of the 'Indent' value when writing and reading a CellXF style")
    void indentCellXfTest(int styleValue, HorizontalAlignValue alignValue, int expectedIndent, String value)
            throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setHorizontalAlign(alignValue);
        style.getCurrentCellXf().setIndent(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(expectedIndent, cell.getCellStyle().getCurrentCellXf().getIndent());
        assertEquals(alignValue, cell.getCellStyle().getCurrentCellXf().getHorizontalAlign());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "0, test",
                    "1, 0.5",
                    "-1, true",
                    "45, 22",
                    "-45, -0.11",
                    "90, ''",
                    "-90, ' '"
            }
    )
    @DisplayName("Test of the 'TextRotation' value when writing and reading a CellXF style")
    void textRotationCellXfTest(int styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentCellXf().setTextRotation(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentCellXf().getTextRotation());
    }

    // Restore the cell value types from the reference's inline data.
    private static Object cellValue(String value) {
        return switch (value) {
            case "0.5", "-2.11", "-0.11" -> Float.valueOf(value);
            case "22" -> Integer.valueOf(value);
            case "true", "false" -> Boolean.valueOf(value);
            default -> value;
        };
    }
}

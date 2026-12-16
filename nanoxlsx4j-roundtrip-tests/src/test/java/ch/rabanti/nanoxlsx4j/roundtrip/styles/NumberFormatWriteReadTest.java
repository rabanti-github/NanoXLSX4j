package ch.rabanti.nanoxlsx4j.roundtrip.styles;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.time.Duration;
import java.time.LocalDate;
import java.time.LocalTime;
import java.time.ZoneOffset;
import java.time.format.DateTimeFormatter;
import java.util.Date;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.NumberFormat.FormatNumber;
import ch.rabanti.nanoxlsx4j.styles.Style;

class NumberFormatWriteReadTest {
    @ParameterizedTest
    @CsvSource(
            {
                    "164, test",
                    "165, 0.5",
                    "200, 22",
                    "2000, true"
            }
    )
    @DisplayName("Test of the 'customFormatID' value when writing and reading a NumberFormat style")
    void customFormatIDFormatTest(int styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentNumberFormat().setCustomFormatId(styleValue);
        style.getCurrentNumberFormat().setNumber(FormatNumber.CUSTOM);
        style.getCurrentNumberFormat().setCustomFormatCode("#.##");
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentNumberFormat().getCustomFormatId());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "164, test",
                    "165, 0.5",
                    "200, 22",
                    "2000, true"
            }
    )
    @DisplayName("Test of the failing save attempt of 'customFormatID' value when writing and reading a NumberFormat " +
            "style with missing CustomFormatCode")
    void customFormatIDFormatFailTest(int styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentNumberFormat().setCustomFormatId(styleValue);
        style.getCurrentNumberFormat().setNumber(FormatNumber.CUSTOM);
        assertThrows(IOException.class, () -> TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1"));
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "#, test",
                    "\\, 0.5",
                    "\\\\, ''",
                    "' \\.\\ ', false",
                    "' ', 22",
                    "ABCDE, true"
            }
    )
    @DisplayName("Test of the 'customFormatCode' value when writing and reading a NumberFormat style")
    void customFormatCodeNumberFormatTest(String styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentNumberFormat().setCustomFormatCode(styleValue);
        style.getCurrentNumberFormat().setNumber(FormatNumber.CUSTOM);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentNumberFormat().getCustomFormatCode());
        assertEquals(FormatNumber.CUSTOM, cell.getCellStyle().getCurrentNumberFormat().getNumber());
        assertTrue(cell.getCellStyle().getCurrentNumberFormat().isCustomFormat());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "FORMAT_1, test",
                    "FORMAT_2, 0.5",
                    "FORMAT_3, 22",
                    "FORMAT_4, true",
                    "FORMAT_5, ''",
                    "FORMAT_6, -1",
                    "FORMAT_7, -22.222",
                    "FORMAT_8, false",
                    "FORMAT_9, 0",
                    "FORMAT_10, Æ",
                    "FORMAT_11, test",
                    "FORMAT_12, 0.5",
                    "FORMAT_13, 22",
                    "FORMAT_14, true",
                    "FORMAT_15, ''",
                    "FORMAT_16, -1",
                    "FORMAT_17, -22.222",
                    "FORMAT_18, false",
                    "FORMAT_19, noDate",
                    "FORMAT_20, Æ",
                    "FORMAT_21, test",
                    "FORMAT_22, noDate",
                    "FORMAT_37, 22",
                    "FORMAT_38, true",
                    "FORMAT_39, ''",
                    "FORMAT_40, -1",
                    "FORMAT_45, -22.222",
                    "FORMAT_46, false",
                    "FORMAT_47, noDate",
                    "FORMAT_48, Æ",
                    "FORMAT_49, test"
            }
    )
    @DisplayName("Test of the 'formatNumber' value when writing and reading a NumberFormat style")
    void numberFormatTest(FormatNumber styleValue, String value) throws IOException {
        Style style = new Style();
        style.getCurrentNumberFormat().setNumber(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(cellValue(value), style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentNumberFormat().getNumber());
    }

    @Test
    @DisplayName("Test of the 'formatNumber' value when writing and reading a custom NumberFormat style")
    void numberFormatTest1b() throws IOException {
        Style style = new Style();
        style.getCurrentNumberFormat().setNumber(FormatNumber.CUSTOM);
        style.getCurrentNumberFormat().setCustomFormatCode("#.##");
        Cell cell = TestUtils.saveAndReadStyledCell(0.5f, style, "A1");
        assertEquals(FormatNumber.CUSTOM, cell.getCellStyle().getCurrentNumberFormat().getNumber());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "FORMAT_14, 1000, 26.09.1902",
                    "FORMAT_15, 1000, 26.09.1902",
                    "FORMAT_16, 1000, 26.09.1902",
                    "FORMAT_17, 1000, 26.09.1902",
                    "FORMAT_22, 1000, 26.09.1902"
            }
    )
    @DisplayName("Test of the 'formatNumber' value with date formats when writing and reading a NumberFormat style")
    void numberNumberFormatTest2(FormatNumber styleValue, int value, String expected) throws IOException {
        Date expectedValue = Date.from(LocalDate.parse(expected, DateTimeFormatter.ofPattern("dd.MM.uuuu"))
                .atStartOfDay(ZoneOffset.UTC).toInstant());
        Style style = new Style();
        style.getCurrentNumberFormat().setNumber(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentNumberFormat().getNumber());
        assertEquals(expectedValue, cell.getValue());
    }

    @ParameterizedTest
    @CsvSource(
            {
                    "FORMAT_19, 0.5, 12:00:00",
                    "FORMAT_20, 0.5, 12:00:00",
                    "FORMAT_21, 0.5, 12:00:00",
                    "FORMAT_45, 0.5, 12:00:00",
                    "FORMAT_46, 0.5, 12:00:00",
                    "FORMAT_47, 0.5, 12:00:00"
            }
    )
    @DisplayName("Test of the 'formatNumber' value with time formats when writing and reading a NumberFormat style")
    void numberNumberFormatTest3(FormatNumber styleValue, float value, String expected) throws IOException {
        Duration expectedValue = Duration.between(LocalTime.MIDNIGHT, LocalTime.parse(expected));
        Style style = new Style();
        style.getCurrentNumberFormat().setNumber(styleValue);
        Cell cell = TestUtils.saveAndReadStyledCell(value, style, "A1");
        assertEquals(styleValue, cell.getCellStyle().getCurrentNumberFormat().getNumber());
        assertEquals(expectedValue, cell.getValue());
    }

    // Restore the cell value types from the reference's inline data.
    private static Object cellValue(String value) {
        return switch (value) {
            case "0.5", "-22.222" -> Float.valueOf(value);
            case "22", "-1", "0" -> Integer.valueOf(value);
            case "true", "false" -> Boolean.valueOf(value);
            default -> value;
        };
    }
}

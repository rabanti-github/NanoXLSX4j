package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.time.Duration;
import java.time.Instant;
import java.util.Comparator;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;
import java.util.TreeMap;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamWriter;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions.ColumnType;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions.GlobalType;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.utils.DataUtils;

class ReaderOptionTest {
    private static final int DATE_STYLE_INDEX = 2;
    private static final int TIME_STYLE_INDEX = 3;

    @Test
    @DisplayName("Test of the reader functionality with the global import option to cast everything to string")
    void castAllToStringTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", true);
        cells.put("A3", false);
        cells.put("A4", 42);
        cells.put("A5", 0.55f);
        cells.put("A6", -0.111d);
        cells.put("A7", Date.from(Instant.parse("2020-11-10T09:08:07Z")));
        cells.put("A8", Duration.ofSeconds(18 * 3600 + 15 * 60 + 12));
        cells.put("A9", null);
        cells.put("A10", new Cell("=A1", Cell.CellType.FORMULA, "A10"));
        cells.put("A11", 8294967296.25d);

        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", "test");
        expected.put("A2", "True");
        expected.put("A3", "False");
        expected.put("A4", "42");
        expected.put("A5", "0.55");
        expected.put("A6", "-0.111");
        expected.put("A7", "2020-11-10 09:08:07");
        expected.put("A8", "18:15:12");
        expected.put("A9", null);
        expected.put("A10", new Cell("=A1", Cell.CellType.FORMULA, "A10"));
        expected.put("A11", "8294967296.25");

        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.EVERYTHING_TO_STRING);
        assertValues(cells, options, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality with the global import option to cast all number to decimal")
    void castToDecimalTest() throws IOException {
        Date date = Date.from(Instant.parse("2020-11-10T09:08:07Z"));
        Duration time = Duration.ofSeconds(18 * 3600 + 15 * 60 + 12);
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", true);
        cells.put("A3", false);
        cells.put("A4", 42);
        cells.put("A5", 0.55f);
        cells.put("A6", -0.111d);
        cells.put("A7", date);
        cells.put("A8", time);
        cells.put("A9", null);
        cells.put("A10", "27");
        cells.put("A11", new Cell("=A1", Cell.CellType.FORMULA, "A11"));

        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", "test");
        expected.put("A2", BigDecimal.ONE);
        expected.put("A3", BigDecimal.ZERO);
        expected.put("A4", BigDecimal.valueOf(42));
        expected.put("A5", new BigDecimal("0.55"));
        expected.put("A6", new BigDecimal("-0.111"));
        expected.put("A7", BigDecimal.valueOf(DataUtils.getOADateTime(date)));
        expected.put("A8", BigDecimal.valueOf(DataUtils.getOATime(time)));
        expected.put("A9", null);
        expected.put("A10", BigDecimal.valueOf(27));
        expected.put("A11", new Cell("=A1", Cell.CellType.FORMULA, "A11"));

        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.ALL_NUMBERS_TO_BIG_DECIMAL);
        assertValues(cells, options, expected);
    }

    @Test
    @DisplayName("Test that decimal enforcement preserves numeric cell metadata")
    void castToDecimalCellTypeTest() throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.ALL_NUMBERS_TO_BIG_DECIMAL);
        Cell cell = readCells(Map.of("A1", -0.111123456789123d), options).getCells().get("A1");

        assertInstanceOf(BigDecimal.class, cell.getValue());
        assertEquals(Cell.CellType.NUMBER, cell.getDataType());
    }

    @Test
    @DisplayName("Test that reader type enforcement does not convert formulas")
    void formulaEnforcementExclusionTest() throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.EVERYTHING_TO_STRING);
        options.setEnforceEmptyValuesAsString(true);
        options.setEnforceDateTimesAsNumbers(true);
        options.addEnforcedColumn("A", ReaderOptions.ColumnType.STRING);
        Cell cell = readCells(Map.of("A1", new Cell("A2+1", Cell.CellType.FORMULA, "A1")), options)
                .getCells().get("A1");

        assertEquals(Cell.CellType.FORMULA, cell.getDataType());
        assertEquals("A2+1", cell.getValue());
        assertNotNull(cell.getFormula());
        assertEquals("A2+1", cell.getFormula().getExpression());
    }

    @Test
    @DisplayName("Test of the reader functionality with the global import option to cast all number to double")
    void castToDoubleTest() throws IOException {
        Date date = Date.from(Instant.parse("2020-11-10T09:08:07Z"));
        Duration time = Duration.ofSeconds(18 * 3600 + 15 * 60 + 12);
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", true);
        cells.put("A3", false);
        cells.put("A4", 42);
        cells.put("A5", 0.55f);
        cells.put("A6", -0.111d);
        cells.put("A7", date);
        cells.put("A8", time);
        cells.put("A9", null);
        cells.put("A10", "27");
        cells.put("A11", new Cell("=A1", Cell.CellType.FORMULA, "A11"));

        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", "test");
        expected.put("A2", 1d);
        expected.put("A3", 0d);
        expected.put("A4", 42d);
        expected.put("A5", 0.55d);
        expected.put("A6", -0.111d);
        expected.put("A7", DataUtils.getOADateTime(date));
        expected.put("A8", DataUtils.getOATime(time));
        expected.put("A9", null);
        expected.put("A10", 27d);
        expected.put("A11", new Cell("=A1", Cell.CellType.FORMULA, "A11"));

        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.ALL_NUMBERS_TO_DOUBLE);
        assertValues(cells, options, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality with the global import option to cast all number to int")
    void castToIntTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", true);
        cells.put("A3", false);
        cells.put("A4", 42);
        cells.put("A5", 0.55f);
        cells.put("A6", -3.111d);
        cells.put("A7", date("2020-11-10T09:08:07Z"));
        cells.put("A8", duration(0, 18, 15, 12));
        cells.put("A9", -4.9f);
        cells.put("A10", 0.49d);
        cells.put("A11", null);
        cells.put("A12", "28");
        cells.put("A13", new Cell("=A1", Cell.CellType.FORMULA, "A13"));
        cells.put("A14", 8589934592L);
        cells.put("A15", 2147483650.6d);
        cells.put("A16", 4294967294L);

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", "test");
        expectedCells.put("A2", 1);
        expectedCells.put("A3", 0);
        expectedCells.put("A4", 42);
        expectedCells.put("A5", 1);
        expectedCells.put("A6", -3);
        expectedCells.put("A7", (int) Math.rint(DataUtils.getOADateTime(date("2020-11-10T09:08:07Z"))));
        expectedCells.put("A8", (int) Math.rint(DataUtils.getOATime(duration(0, 18, 15, 12))));
        expectedCells.put("A9", -5);
        expectedCells.put("A10", 0);
        expectedCells.put("A11", null);
        expectedCells.put("A12", 28);
        expectedCells.put("A13", new Cell("=A1", Cell.CellType.FORMULA, "A13"));
        expectedCells.put("A14", 8589934592L);
        expectedCells.put("A15", 2147483650.6);
        expectedCells.put("A16", 4294967294L);

        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(GlobalType.ALL_NUMBERS_TO_INT);
        assertValues(cells, options, expectedCells);
    }

    @Test
    void castToIntPreservesUnsignedLongTest() throws IOException {
        BigDecimal value = new BigDecimal("18446744073709551614");
        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(GlobalType.ALL_NUMBERS_TO_INT);
        Map<String, Object> cells = Map.of("A17", value);
        Cell cell = readCells(cells, options).getCells().get("A17");
        assertEquals(value, cell.getValue());
    }

    @Test
    @DisplayName("Test of the reader functionality with the import option EnforceEmptyValuesAsString")
    void enforceEmptyValuesAsStringTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", true);
        cells.put("A3", 22.2d);
        cells.put("A4", null);
        cells.put("A5", "");
        cells.put("A6", new Cell("=A1", Cell.CellType.FORMULA, "A6"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", "test");
        expectedCells.put("A2", true);
        expectedCells.put("A3", 22.2f);
        expectedCells.put("A4", "");
        expectedCells.put("A5", "");
        expectedCells.put("A6", new Cell("=A1", Cell.CellType.FORMULA, "A6"));

        ReaderOptions options = new ReaderOptions();
        options.setEnforceEmptyValuesAsString(true);
        assertValues(cells, options, expectedCells);
    }

    @Test
    @DisplayName("Test of the EnforcingStartRowNumber functionality on global enforcing rules")
    void enforcingStartRowNumberTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 22);
        cells.put("A2", true);
        cells.put("A3", new Cell("=A1", Cell.CellType.FORMULA, "A3"));
        cells.put("A4", 22);
        cells.put("A5", true);
        cells.put("A6", 22.5d);
        cells.put("A7", new Cell("=A1", Cell.CellType.FORMULA, "A7"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 22);
        expectedCells.put("A2", true);
        expectedCells.put("A3", new Cell("=A1", Cell.CellType.FORMULA, "A3"));
        expectedCells.put("A4", "22");
        expectedCells.put("A5", "True");
        expectedCells.put("A6", "22.5");
        expectedCells.put("A7", new Cell("=A1", Cell.CellType.FORMULA, "A7"));

        ReaderOptions options = new ReaderOptions();
        options.setEnforcingStartRowNumber(3);
        options.setGlobalEnforcingType(GlobalType.EVERYTHING_TO_STRING);
        assertValues(cells, options, expectedCells);
    }

    @Test
    @DisplayName("Test of the EnforceDateTimesAsNumbers functionality on global enforcing rules")
    void enforceDateTimesAsNumbersTest() throws IOException {
        Date date = date("2021-08-17T11:12:13Z");
        Duration time = duration(0, 18, 14, 10);
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 22);
        cells.put("A2", true);
        cells.put("A3", date);
        cells.put("A4", time);
        cells.put("A5", 22.5f);
        cells.put("A6", new Cell("=A1", Cell.CellType.FORMULA, "A6"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 22);
        expectedCells.put("A2", true);
        expectedCells.put("A3", DataUtils.getOADateTime(date));
        expectedCells.put("A4", DataUtils.getOATime(time));
        expectedCells.put("A5", 22.5f);
        expectedCells.put("A6", new Cell("=A1", Cell.CellType.FORMULA, "A6"));

        ReaderOptions options = new ReaderOptions();
        options.setEnforceDateTimesAsNumbers(true);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the EnforceDateTimesAsNumbers functionality for the import column types: Date or Time")
    @ValueSource(
            strings = {
                    "DATE",
                    "TIME"}
    )
    void enforceDateTimesAsNumbersTest2(ColumnType columnType) throws IOException {
        Date date = date("2021-08-17T11:12:13Z");
        Duration time = duration(0, 18, 14, 10);
        Number givenLowNumber = columnType == ColumnType.DATE ? (Number) 22.5f : 22.5d;
        double expectedLowNumber = 22.5d;
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 22);
        cells.put("A2", true);
        cells.put("A3", date);
        cells.put("A4", time);
        cells.put("B1", date);
        cells.put("B2", time);
        cells.put("B3", givenLowNumber);
        cells.put("B4", new Cell("=A1", Cell.CellType.FORMULA, "B4"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 22);
        expectedCells.put("A2", true);
        expectedCells.put("A3", DataUtils.getOADateTime(date));
        expectedCells.put("A4", DataUtils.getOATime(time));
        expectedCells.put("B1", DataUtils.getOADateTime(date));
        expectedCells.put("B2", DataUtils.getOATime(time));
        expectedCells.put("B3", expectedLowNumber);
        expectedCells.put("B4", new Cell("=A1", Cell.CellType.FORMULA, "B4"));

        ReaderOptions options = new ReaderOptions();
        options.setEnforceDateTimesAsNumbers(true);
        options.addEnforcedColumn(1, columnType);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: Double")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsNumberTest(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 22);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 23);
        cells.put("B2", "20");
        cells.put("B3", true);
        cells.put("B4", time);
        cells.put("B5", date);
        cells.put("B6", null);
        cells.put("B7", new Cell("=A1", Cell.CellType.FORMULA, "B7"));
        cells.put("C1", "2");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 22);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", 23d);
        expectedCells.put("B2", 20d);
        expectedCells.put("B3", 1d);
        expectedCells.put("B4", DataUtils.getOATime(time));
        expectedCells.put("B5", DataUtils.getOADateTime(date));
        expectedCells.put("B6", null);
        expectedCells.put("B7", new Cell("=A1", Cell.CellType.FORMULA, "B7"));
        expectedCells.put("C1", "2");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.DOUBLE);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: Numeric")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsNumberTest2(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 22);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 23);
        cells.put("B2", "20.1");
        cells.put("B3", time);
        cells.put("B4", date);
        cells.put("B5", null);
        cells.put("B6", new Cell("=A1", Cell.CellType.FORMULA, "B6"));
        cells.put("B7", "true");
        cells.put("B8", "false");
        cells.put("B9", true);
        cells.put("B10", false);
        cells.put("B11", "XYZ");
        cells.put("C1", "2");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 22);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", 23);
        expectedCells.put("B2", 20.1f);
        expectedCells.put("B3", DataUtils.getOATime(time));
        expectedCells.put("B4", DataUtils.getOADateTime(date));
        expectedCells.put("B5", null);
        expectedCells.put("B6", new Cell("=A1", Cell.CellType.FORMULA, "B6"));
        expectedCells.put("B7", 1);
        expectedCells.put("B8", 0);
        expectedCells.put("B9", 1);
        expectedCells.put("B10", 0);
        expectedCells.put("B11", "XYZ");
        expectedCells.put("C1", "2");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.NUMERIC);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader options for the import column types Numeric, Decimal and Double on parsed dates " +
                    "and times"
    )
    @CsvSource(
            {
                    "DOUBLE, 2021-10-31 12:11:10, 44500.5077546296",
                    "DOUBLE, 18:20:22, 0.764143518518519",
                    "BIG_DECIMAL, 2021-10-31 12:11:10, 44500.5077546296",
                    "BIG_DECIMAL, 18:20:22, 0.764143518518519",
                    "NUMERIC, 2021-10-31 12:11:10, 44500.5077546296",
                    "NUMERIC, 18:20:22, 0.764143518518519"
            }
    )
    void enforcingColumnAsNumberTest3(ColumnType columnType, String givenValue, String expectedValue)
            throws IOException {
        Map<String, Object> cells = Map.of("A1", true, "B1", givenValue, "C1", "2");
        Object expected = columnType == ColumnType.BIG_DECIMAL
                ? new BigDecimal(expectedValue) : Double.valueOf(expectedValue);
        ReaderOptions options = new ReaderOptions();
        options.setEnforceDateTimesAsNumbers(true);
        options.addEnforcedColumn(1, columnType);
        assertValues(cells, options, Map.of("A1", true, "B1", expected, "C1", "2"));
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader options for the import column type with wrong style information: Double and " +
                    "Decimal"
    )
    @CsvSource(
            {
                    "B, DOUBLE",
                    "1, DOUBLE",
                    "B, BIG_DECIMAL",
                    "1, BIG_DECIMAL"}
    )
    void enforcingColumnAsNumberTest4a(String column, ColumnType type) throws IOException {
        boolean decimal = type == ColumnType.BIG_DECIMAL;
        Number first = decimal ? new BigDecimal("-10") : -10d;
        Number second = decimal ? new BigDecimal("-5.5") : -5.5d;
        Number fourth = decimal ? new BigDecimal("-1") : -1d;
        Map<String, Object> cells = Map.of(
                "A1", 1, "B1", new StyledValue(first, DATE_STYLE_INDEX), "B2", second, "B3", "5-7",
                "B4", fourth, "B5", new StyledValue(Float.MAX_VALUE, DATE_STYLE_INDEX),
                "B6", "1870-06-01 12:12:00", "C1", 10
        );
        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, type);
        Worksheet worksheet = readCells(cells, options);
        assertValues(
                worksheet, Map.of(
                        "A1", 1, "B1", first, "B2", second, "B3", "5-7",
                        "B4", fourth, "B6", "1870-06-01 12:12:00", "C1", 10
                )
        );
        // The source has float precision. Java BigDecimal can represent this value beyond C# decimal's range.
        Class<? extends Number> expectedType = decimal ? BigDecimal.class : Double.class;
        Number max = assertInstanceOf(expectedType, worksheet.getCells().get("B5").getValue());
        assertEquals(Float.MAX_VALUE, max.floatValue());
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: Bool")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsBoolTest(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 1);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 1);
        cells.put("B2", "true");
        cells.put("B3", false);
        cells.put("B4", time);
        cells.put("B5", date);
        cells.put("B6", 0f);
        cells.put("B7", "1");
        cells.put("B8", "Test");
        cells.put("B9", 1.0d);
        cells.put("B10", null);
        cells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        cells.put("B12", 2);
        cells.put("B13", "0");
        cells.put("B14", "");
        cells.put("C1", "0");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 1);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", true);
        expectedCells.put("B2", true);
        expectedCells.put("B3", false);
        expectedCells.put("B4", time);
        expectedCells.put("B5", date);
        expectedCells.put("B6", false);
        expectedCells.put("B7", true);
        expectedCells.put("B8", "Test");
        expectedCells.put("B9", true);
        expectedCells.put("B10", null);
        expectedCells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        expectedCells.put("B12", 2);
        expectedCells.put("B13", false);
        expectedCells.put("B14", "");
        expectedCells.put("C1", "0");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.BOOLEAN);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: String")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsStringTest(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 1);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 1);
        cells.put("B2", "Test");
        cells.put("B3", false);
        cells.put("B4", time);
        cells.put("B5", date);
        cells.put("B6", 0f);
        cells.put("B7", true);
        cells.put("B8", -10);
        cells.put("B9", 1.111d);
        cells.put("B10", null);
        cells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        cells.put("B12", 2147483650L);
        cells.put("B13", 9223372036854775806L);
        cells.put("B14", new BigDecimal("18446744073709551614"));
        cells.put("B15", 32766);
        cells.put("B16", 65534);
        cells.put("B17", 0.000000001d);
        cells.put("B18", 0.123f);
        cells.put("B19", 17);
        cells.put("C1", "0");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 1);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", "1");
        expectedCells.put("B2", "Test");
        expectedCells.put("B3", "False");
        expectedCells.put("B4", "11:12:13");
        expectedCells.put("B5", "2021-08-14 18:22:13");
        expectedCells.put("B6", "0");
        expectedCells.put("B7", "True");
        expectedCells.put("B8", "-10");
        expectedCells.put("B9", "1.111");
        expectedCells.put("B10", null);
        expectedCells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        expectedCells.put("B12", "2147483650");
        expectedCells.put("B13", "9223372036854775806");
        expectedCells.put("B14", "18446744073709551614");
        expectedCells.put("B15", "32766");
        expectedCells.put("B16", "65534");
        expectedCells.put("B17", "1E-09");
        expectedCells.put("B18", "0.123");
        expectedCells.put("B19", "17");
        expectedCells.put("C1", "0");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.STRING);
        assertValues(cells, options, expectedCells);
    }

    // Java-only
    @ParameterizedTest
    @DisplayName("Global string conversion preserves unsigned integers and uses invariant general number formatting")
    @CsvSource(
            {
                    "18446744073709551615, 18446744073709551615",
                    "0.0001, 0.0001",
                    "0.00001, 1E-05",
                    "1E+8, 100000000",
                    "1E+9, 1E+09",
                    "1.234567890123456E+16, 12345678901234560",
                    "1.234567890123456E+17, 1.234567890123456E+17"
            }
    )
    void enforcingEverythingAsStringFormatsNumbersTest(String numericValue, String expectedValue) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(GlobalType.EVERYTHING_TO_STRING);
        assertValues(Map.of("B1", new BigDecimal(numericValue)), options, Map.of("B1", expectedValue));
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: Date")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsDateTest(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 1);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 1);
        cells.put("B2", "Test");
        cells.put("B3", false);
        cells.put("B4", time);
        cells.put("B5", date);
        cells.put("B6", 44494.5209490741d);
        cells.put("B7", "2021-10-25 12:30:10");
        cells.put("B8", -10);
        cells.put("B9", 44494.5f);
        cells.put("B10", null);
        cells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        cells.put("B12", 2147483650L);
        cells.put("B13", 2958466);
        cells.put("C1", "0");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 1);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", date("1900-01-01T00:00:00Z"));
        expectedCells.put("B2", "Test");
        expectedCells.put("B3", false);
        expectedCells.put("B4", date("1900-01-01T11:12:13Z"));
        expectedCells.put("B5", date("2021-08-14T18:22:13Z"));
        expectedCells.put("B6", date("2021-10-25T12:30:10Z"));
        expectedCells.put("B7", date("2021-10-25T12:30:10Z"));
        expectedCells.put("B8", -10);
        expectedCells.put("B9", date("2021-10-25T12:00:00Z"));
        expectedCells.put("B10", null);
        expectedCells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        expectedCells.put("B12", 2147483650L);
        expectedCells.put("B13", 2958466);
        expectedCells.put("C1", "0");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.DATE);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader options for the import column type (without casting to numbers) with missing " +
                    "formats for DateTime and TimeSpan"
    )
    @CsvSource(
            {
                    "B, C",
                    "1, 2"}
    )
    void enforcingColumnAsDateTest2(String column1, String column2) throws IOException {
        Map<String, Object> cells = Map.of("A1", 1, "B1", "11:12:13", "C1", "2021-08-14 18:22:13", "D1", "0");
        Map<String, Object> expectedCells = Map.of(
                "A1", 1, "B1", duration(0, 11, 12, 13), "C1", date("2021-08-14T18:22:13Z"), "D1", "0");
        ReaderOptions options = new ReaderOptions();
        options.setDateTimeFormat(null);
        options.setTimeSpanFormat(null);
        addEnforcedColumn(options, column1, ColumnType.TIME);
        addEnforcedColumn(options, column2, ColumnType.DATE);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type with wrong style information: Date")
    @CsvSource(
            {
                    "B, DATE",
                    "1, DATE",
                    "B, TIME",
                    "1, TIME"}
    )
    void enforcingColumnAsDateTest2(String column, ColumnType type) throws IOException {
        Map<String, Object> cells = Map.of(
                "A1", 1, "B1", new StyledValue(-10, DATE_STYLE_INDEX), "B2", new StyledValue(-5.5f, TIME_STYLE_INDEX),
                "B3", new StyledValue("5-7", DATE_STYLE_INDEX), "B4", new StyledValue("-1", TIME_STYLE_INDEX),
                "B5", new StyledValue("1870-06-06 12:12:00", DATE_STYLE_INDEX), "C1", 10
        );
        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, type);
        assertValues(
                cells, options, Map.of(
                        "A1", 1, "B1", -10, "B2", -5.5f, "B3", "5-7", "B4", "-1",
                        "B5", "1870-06-06 12:12:00", "C1", 10
                )
        );
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the import column type: Time")
    @ValueSource(
            strings = {
                    "B",
                    "1"}
    )
    void enforcingColumnAsTimeTest(String column) throws IOException {
        Duration time = duration(0, 11, 12, 13);
        Date date = date("2021-08-14T18:22:13Z");
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 1);
        cells.put("A2", "21");
        cells.put("A3", true);
        cells.put("B1", 1);
        cells.put("B2", "Test");
        cells.put("B3", false);
        cells.put("B4", time);
        cells.put("B5", date);
        cells.put("B6", 44494.5209490741d);
        cells.put("B7", "2021-10-25 12:30:10");
        cells.put("B8", -10);
        cells.put("B9", 44494.5f);
        cells.put("B10", null);
        cells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        cells.put("C1", "0");
        cells.put("C2", duration(0, 12, 14, 16));
        cells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        Map<String, Object> expectedCells = new LinkedHashMap<>();
        expectedCells.put("A1", 1);
        expectedCells.put("A2", "21");
        expectedCells.put("A3", true);
        expectedCells.put("B1", duration(1, 0, 0, 0));
        expectedCells.put("B2", "Test");
        expectedCells.put("B3", false);
        expectedCells.put("B4", time);
        expectedCells.put("B5", duration(44422, 18, 22, 13));
        expectedCells.put("B6", duration(44494, 12, 30, 10));
        expectedCells.put("B7", duration(44494, 12, 30, 10));
        expectedCells.put("B8", -10);
        expectedCells.put("B9", duration(44494, 12, 0, 0));
        expectedCells.put("B10", null);
        expectedCells.put("B11", new Cell("=A1", Cell.CellType.FORMULA, "B11"));
        expectedCells.put("C1", "0");
        expectedCells.put("C2", duration(0, 12, 14, 16));
        expectedCells.put("C3", new Cell("=A1", Cell.CellType.FORMULA, "C3"));

        ReaderOptions options = new ReaderOptions();
        addEnforcedColumn(options, column, ColumnType.TIME);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for the combination of a start row and a enforced column")
    @CsvSource(
            {
                    "BOOLEAN, STRING, 1, BOOLEAN, true",
                    "BOOLEAN, BOOLEAN, false, BOOLEAN, false",
                    "DOUBLE, STRING, -2.5, DOUBLE, -2.5",
                    "DOUBLE, INTEGER, 13, DOUBLE, 13",
                    "NUMERIC, STRING, 12.5, FLOAT, 12.5",
                    "NUMERIC, INTEGER, 13, INTEGER, 13",
                    "STRING, FLOAT, 16.5, STRING, 16.5",
                    "STRING, BOOLEAN, true, STRING, True"}
    )
    void enforcingColumnStartRowTest(
            ColumnType columnType, String givenType, String givenValue, String expectedType, String expectedValue
    ) throws IOException {
        assertColumnStartRowValues(
                columnType, columnStartRowValue(givenType, givenValue), columnStartRowValue(expectedType, expectedValue)
        );
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader options for the combination of a start row and a enforced column on types Date " +
                    "and Time"
    )
    @CsvSource(
            {
                    "DATE",
                    "TIME"}
    )
    void enforcingColumnStartRowTest2(ColumnType columnType) throws IOException {
        if (columnType == ColumnType.DATE) {
            assertColumnStartRowValues(columnType, "2021-08-14 18:22:13", date("2021-08-14T18:22:13Z"));
        } else {
            assertColumnStartRowValues(columnType, "12:13:14", duration(0, 12, 13, 14));
        }
    }

    @ParameterizedTest
    @DisplayName("Test of enforced import types when the same type overlaps globally and on a column")
    @CsvSource(
            {
                    "ALL_NUMBERS_TO_BIG_DECIMAL, BIG_DECIMAL",
                    "ALL_NUMBERS_TO_DOUBLE, DOUBLE",
                    "ALL_NUMBERS_TO_INT, NUMERIC",
                    "EVERYTHING_TO_STRING, STRING"
            }
    )
    void importEnforceOverlappingTest(GlobalType globalType, ColumnType columnType) throws IOException {
        Map<String, Object> cells = Map.of("A1", "test", "A2", "7", "B1", "23", "B2", "1.1");
        Map<String, Object> expectedCells = switch (globalType) {
            case ALL_NUMBERS_TO_BIG_DECIMAL -> Map.of(
                    "A1", "test", "A2", BigDecimal.valueOf(7), "B1", BigDecimal.valueOf(23), "B2",
                    new BigDecimal("1.1")
            );
            case ALL_NUMBERS_TO_DOUBLE -> Map.of("A1", "test", "A2", 7d, "B1", 23d, "B2", 1.1d);
            case ALL_NUMBERS_TO_INT -> Map.of("A1", "test", "A2", 7, "B1", 23, "B2", 1);
            case EVERYTHING_TO_STRING -> cells;
            default -> throw new IllegalArgumentException("No overlap for " + globalType);
        };
        ReaderOptions options = new ReaderOptions();
        options.addEnforcedColumn(1, columnType);
        options.setGlobalEnforcingType(globalType);
        assertValues(cells, options, expectedCells);
    }

    @ParameterizedTest
    @DisplayName("Test of enforced import types when the global type overrules the column type")
    @CsvSource(
            {
                    "BIG_DECIMAL, ALL_NUMBERS_TO_DOUBLE",
                    "DOUBLE, ALL_NUMBERS_TO_BIG_DECIMAL"}
    )
    void importEnforceOverruleTest(ColumnType columnType, GlobalType globalType) throws IOException {
        boolean decimal = columnType == ColumnType.BIG_DECIMAL;
        Object givenValue = decimal ? BigDecimal.valueOf(7) : 7d;
        Object expectedValue = decimal ? 7d : BigDecimal.valueOf(7);
        ReaderOptions options = new ReaderOptions();
        // Apply both rules to A1 so the assertion checks precedence.
        options.addEnforcedColumn(0, columnType);
        Map<String, Object> cells = Map.of("A1", givenValue);
        assertValues(cells, options, cells);
        options.setGlobalEnforcingType(globalType);
        assertValues(cells, options, Map.of("A1", expectedValue));
    }

    @ParameterizedTest
    @DisplayName("Test of the reader options for custom date and time formats and culture info")
    @CsvSource(
            value = {
                    "DATE, en-US, yyyy-MM-dd HH:mm:ss, 2021-08-12 12:11:10, 2021-08-12T12:11:10Z",
                    "DATE, de-DE, dd.MM.yyyy HH:mm:ss, 12.08.2021 12:11:10, 2021-08-12T12:11:10Z",
                    "DATE, fr-FR, dd/MM/yyyy, 12/08/2021, 2021-08-12T00:00:00Z",
                    "DATE, NULL, NULL, 12.08.2021 12:11:10, 2021-12-08T12:11:10Z",
                    "TIME, en-US, hh\\:mm\\:ss, 18:11:10, PT18H11M10S",
                    "TIME, '', hh, 12, PT12H",
                    "TIME, NULL, NULL, 18:11:10, PT18H11M10S"
            },
            nullValues = "NULL"
    )
    void parseDateTimeTest(
            ColumnType columnType, String cultureInfo, String pattern, String givenValue,
            String expectedValue
    ) throws IOException {
        ReaderOptions options = new ReaderOptions();
        Object expected;
        if (columnType == ColumnType.DATE) {
            expected = date(expectedValue);
            options.setDateTimeFormat(pattern);
        } else {
            expected = Duration.parse(expectedValue);
            options.setTimeSpanFormat(pattern);
        }
        options.addEnforcedColumn(0, columnType);
        if (cultureInfo != null) {
            options.setTemporalLocale(Locale.forLanguageTag(cultureInfo));
        }
        assertValues(Map.of("A1", givenValue), options, Map.of("A1", expected));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing casting on an invalid Date or TimeSpan value")
    @CsvSource(
            {
                    "TIME, 55.81.202x",
                    "DATE, 2022-18-22 15:6x:00",
                    "TIME, 10000-01-01 00:00:00",
                    "DATE, 10000-01-01 00:00:00",
                    "TIME, 1800-01-01 00:00:00",
                    "TIME, -10:00:00"
            }
    )
    void invalidDateCastingTest(ColumnType columnType, String value) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setEnforceDateTimesAsNumbers(true);
        options.addEnforcedColumn("A", columnType);
        Map<String, Object> cells = Map.of("A1", value);
        assertValues(cells, options, cells);
    }

    @Test
    @DisplayName("Test of the failing casting on an TimeSpan with an invalid (too high) number of days")
    void invalidDateCastingTest2() throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setEnforceDateTimesAsNumbers(true);
        options.addEnforcedColumn("A", ColumnType.TIME);
        options.setTimeSpanFormat("HH:mm:ss d");
        Map<String, Object> cells = Map.of("A1", "00:00:00 2958467");
        assertValues(cells, options, cells);
    }

    @ParameterizedTest
    @DisplayName("Test of the reader option to process or discard phonetic characters in strings")
    @CsvSource(
            {
                    "0, 1, false",
                    "0, 2, true"}
    )
    void phoneticCharactersImportOptionTest(
            // Note: Cells in column A contains the strings with phonetic characters.
            // The corresponding Cells in column B contains the values without enabled import option.
            // The cells in column C contains the values with the import option enabled.
            // The values starts at Row 2 (Index 1)
            int givenValuesColumn, int expectedValuesColumn,
            boolean importOptionValue
    ) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setEnforcePhoneticCharacterImport(importOptionValue);
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(
                ReaderFixtures.open("phonetics.xlsx"), options);
        Worksheet worksheet = workbook.getWorksheet(0);
        int lastRow = worksheet.getLastDataRowNumber();
        for (int row = 1; row <= lastRow; row++) {
            Object given = worksheet.getCell(new Address(givenValuesColumn, row)).getValue();
            Object expected = worksheet.getCell(new Address(expectedValuesColumn, row)).getValue();
            assertEquals(expected, given);
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the reader option to ignore not supported password algorithms for worksheet protection")
    @CsvSource(
            {
                    "false, true",
                    "true, false"}
    )
    void ignoreNotSupportedPasswordAlgorithmsTest(boolean importOptionValue, boolean expectedError) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setIgnoreNotSupportedPasswordAlgorithms(importOptionValue);
        InputStream stream = ReaderFixtures.open("contemporary_password.xlsx");
        if (expectedError) {
            assertThrows(
                    NotSupportedContentException.class,
                    () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options)
            );
        } else {
            assertNotNull(ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options));
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the reader option to ignore not supported password algorithms for workbook protection")
    @CsvSource(
            {
                    "false, true",
                    "true, false"}
    )
    void ignoreNotSupportedPasswordAlgorithmsTest2(boolean importOptionValue, boolean expectedError)
            throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setIgnoreNotSupportedPasswordAlgorithms(importOptionValue);
        InputStream stream = ReaderFixtures.open("contemporary_password2.xlsx");
        if (expectedError) {
            assertThrows(
                    NotSupportedContentException.class,
                    () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options)
            );
        } else {
            assertNotNull(ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options));
        }
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader option property getEnforceStrictValidation and setEnforceStrictValidation on " +
                    "columns"
    )
    @CsvSource(
            {
                    "valid_column_row_dimensions.xlsx, true, false, 0",
                    "invalid_column_width_min.xlsx, true, true, -1",
                    "invalid_column_width_max.xlsx, true, true, 1",
                    "invalid_row_height_min.xlsx, true, true, 0",
                    "invalid_row_height_max.xlsx, true, true, 0",
                    "valid_column_row_dimensions.xlsx, false, false, 0",
                    "invalid_row_height_min.xlsx, false, false, 0",
                    "invalid_row_height_max.xlsx, false, false, 0",
                    "invalid_column_width_min.xlsx, false, false, -1",
                    "invalid_column_width_max.xlsx, false, false, 1"
            }
    )
    void enforceValidColumnDimensionsTest(
            String filename, boolean givenOptionValue, boolean expectedThrow,
            int columnFlag
    ) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setEnforceStrictValidation(givenOptionValue);
        InputStream stream = ReaderFixtures.open(filename);
        if (expectedThrow) {
            assertThrows(IOException.class, () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options));
        } else {
            Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options);
            if (columnFlag == -1) {
                assertEquals(Worksheet.MIN_COLUMN_WIDTH, workbook.getWorksheet(0).getColumns().get(0).getWidth());
            } else if (columnFlag == 1) {
                assertEquals(Worksheet.MAX_COLUMN_WIDTH, workbook.getWorksheet(0).getColumns().get(0).getWidth());
            } else {
                assertNotNull(workbook.getWorksheet(0));
            }
        }
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the reader option property getEnforceStrictValidation and setEnforceStrictValidation on " +
                    "Styles (generic)"
    )
    @CsvSource(
            {
                    "invalid_number_format.xlsx, true, true",
                    "invalid_number_format.xlsx, false, false"}
            // TODO add other cases where "EnforceStrictValidation = false" is tested
    )
    void enforceValidStyleTest(String filename, boolean givenOptionValue, boolean expectedThrow) throws IOException {
        ReaderOptions options = new ReaderOptions();
        options.setEnforceStrictValidation(givenOptionValue);
        InputStream stream = ReaderFixtures.open(filename);
        if (expectedThrow) {
            assertThrows(IOException.class, () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options));
        } else {
            assertNotNull(ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream, options));
        }
    }

    @Test
    @DisplayName("Test of ReaderOptions getters and setters")
    void readerOptionsPropertiesTest() {
        ReaderOptions options = new ReaderOptions();
        assertFalse(options.getEnforceDateTimesAsNumbers());
        assertFalse(options.getEnforcePhoneticCharacterImport());
        assertFalse(options.getEnforceEmptyValuesAsString());
        assertFalse(options.getEnforceStrictValidation());
        assertFalse(options.getIgnoreNotSupportedPasswordAlgorithms());
        assertEquals(GlobalType.DEFAULT, options.getGlobalEnforcingType());
        assertEquals(0, options.getEnforcingStartRowNumber());
        assertEquals(ReaderOptions.DEFAULT_DATE_TIME_FORMAT, options.getDateTimeFormat());
        assertEquals(ReaderOptions.DEFAULT_TIME_SPAN_FORMAT, options.getTimeSpanFormat());
        assertEquals(ReaderOptions.DEFAULT_TEMPORAL_LOCALE, options.getTemporalLocale());
        assertTrue(options.getEnforcedColumnTypes().isEmpty());

        options.setEnforceDateTimesAsNumbers(true);
        options.setEnforcePhoneticCharacterImport(true);
        options.setEnforceEmptyValuesAsString(true);
        options.setEnforceStrictValidation(true);
        options.setIgnoreNotSupportedPasswordAlgorithms(true);
        options.setGlobalEnforcingType(GlobalType.ALL_NUMBERS_TO_DOUBLE);
        options.setEnforcingStartRowNumber(3);
        options.setDateTimeFormat("dd.MM.yyyy HH:mm:ss");
        options.setTimeSpanFormat("HH:mm:ss d");
        options.setTemporalLocale(Locale.GERMANY);
        options.addEnforcedColumn("B", ColumnType.NUMERIC);
        options.addEnforcedColumn(2, ColumnType.TIME);

        assertTrue(options.getEnforceDateTimesAsNumbers());
        assertTrue(options.getEnforcePhoneticCharacterImport());
        assertTrue(options.getEnforceEmptyValuesAsString());
        assertTrue(options.getEnforceStrictValidation());
        assertTrue(options.getIgnoreNotSupportedPasswordAlgorithms());
        assertEquals(GlobalType.ALL_NUMBERS_TO_DOUBLE, options.getGlobalEnforcingType());
        assertEquals(3, options.getEnforcingStartRowNumber());
        assertEquals("dd.MM.yyyy HH:mm:ss", options.getDateTimeFormat());
        assertEquals("HH:mm:ss d", options.getTimeSpanFormat());
        assertEquals(Locale.GERMANY, options.getTemporalLocale());
        assertEquals(Map.of(1, ColumnType.NUMERIC, 2, ColumnType.TIME), options.getEnforcedColumnTypes());
        assertThrows(IllegalArgumentException.class, () -> options.addEnforcedColumn(1, ColumnType.STRING));

        options.setDateTimeFormat(null);
        options.setTimeSpanFormat(null);
        options.setTemporalLocale(null);
        assertNull(options.getDateTimeFormat());
        assertNull(options.getTimeSpanFormat());
        assertNull(options.getTemporalLocale());
    }

    private static Object columnStartRowValue(String type, String value) {
        return switch (type) {
            case "BOOLEAN" -> Boolean.valueOf(value);
            case "DOUBLE" -> Double.valueOf(value);
            case "FLOAT" -> Float.valueOf(value);
            case "INTEGER" -> Integer.valueOf(value);
            case "STRING" -> value;
            default -> throw new IllegalArgumentException("Unsupported test value type: " + type);
        };
    }

    private static void assertColumnStartRowValues(ColumnType columnType, Object givenValue, Object expectedValue)
            throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "test");
        cells.put("A2", 23);
        cells.put("A3", duration(0, 11, 12, 13));
        cells.put("B1", null);
        cells.put("B2", givenValue);
        cells.put("B3", givenValue);
        cells.put("C1", 28);
        cells.put("C2", false);
        cells.put("C3", "Test");
        Map<String, Object> expectedCells = new LinkedHashMap<>(cells);
        expectedCells.put("B3", expectedValue);

        ReaderOptions options = new ReaderOptions();
        options.addEnforcedColumn(1, columnType);
        options.setEnforcingStartRowNumber(2);
        assertValues(cells, options, expectedCells);
        ReaderOptions options2 = new ReaderOptions();
        options2.addEnforcedColumn("B", columnType);
        options2.setEnforcingStartRowNumber(2);
        assertValues(cells, options2, expectedCells);
    }

    private static void assertValues(
            Map<String, Object> cells, ReaderOptions options,
            Map<String, Object> expectedCells
    ) throws IOException {
        assertValues(readCells(cells, options), expectedCells);
    }

    private static void assertValues(Worksheet worksheet, Map<String, Object> expectedCells) {
        for (var item : expectedCells.entrySet()) {
            String address = item.getKey();
            Cell cell = worksheet.getCells().get(address);
            assertNotNull(cell, address);
            Object expected = item.getValue();
            if (expected instanceof Cell formula) {
                assertEquals(Cell.CellType.FORMULA, cell.getDataType(), address);
                assertEquals(formula.getFormula().getExpression(), cell.getFormula().getExpression(), address);
            } else if (expected instanceof Double number) {
                assertEquals(number, assertInstanceOf(Double.class, cell.getValue(), address), 0.000012, address);
            } else if (expected instanceof Float number) {
                assertEquals(number, assertInstanceOf(Float.class, cell.getValue(), address), 0.000012, address);
            } else if (expected instanceof BigDecimal number) {
                BigDecimal value = assertInstanceOf(BigDecimal.class, cell.getValue(), address);
                assertTrue(number.subtract(value).abs().compareTo(new BigDecimal("0.00000012")) < 0, address);
            } else if (expected instanceof Date date) {
                Date value = assertInstanceOf(Date.class, cell.getValue(), address);
                assertEquals(DataUtils.getOADateTime(date), DataUtils.getOADateTime(value), 0.000012, address);
            } else if (expected instanceof Duration duration) {
                Duration value = assertInstanceOf(Duration.class, cell.getValue(), address);
                assertEquals(DataUtils.getOATime(duration), DataUtils.getOATime(value), 0.000012, address);
            } else {
                assertEquals(expected, cell.getValue(), address);
            }
        }
    }

    private static Worksheet readCells(Map<String, Object> cells, ReaderOptions options) throws IOException {
        ByteArrayOutputStream archive = new ByteArrayOutputStream();
        // Reuse a valid single-sheet package and replace its cell data and the date/time style table.
        try (
                ZipInputStream template = new ZipInputStream(ReaderFixtures.open("valid_column_row_dimensions.xlsx"));
                ZipOutputStream output = new ZipOutputStream(archive)
        ) {
            for (ZipEntry entry; (entry = template.getNextEntry()) != null; ) {
                String name = entry.getName();
                output.putNextEntry(new ZipEntry(name));
                switch (name) {
                    case "xl/workbook.xml" -> {
                        String workbook = new String(template.readAllBytes(), StandardCharsets.UTF_8);
                        output.write(workbook.replace("name=\"Sheet1\"", "name=\"worksheet1\"")
                                .getBytes(StandardCharsets.UTF_8));
                    }
                    case "xl/styles.xml" -> {
                        String styles = new String(template.readAllBytes(), StandardCharsets.UTF_8);
                        output.write(styles.replace("<cellXfs count=\"2\">", "<cellXfs count=\"4\">")
                                .replace(
                                        "</cellXfs>", """
                                                <xf numFmtId="14" borderId="0" fillId="0" fontId="0" applyNumberFormat="1"/>
                                                <xf numFmtId="21" borderId="0" fillId="0" fontId="0" applyNumberFormat="1"/>
                                                </cellXfs>"""
                                ).getBytes(StandardCharsets.UTF_8));
                    }
                    case "xl/worksheets/sheet1.xml" -> output.write(worksheetXml(cells));
                    default -> template.transferTo(output);
                }
                output.closeEntry();
            }
        }
        Worksheet worksheet = WorkbookReader.load(new ByteArrayInputStream(archive.toByteArray()), options)
                .getCurrentWorksheet();
        assertEquals("worksheet1", worksheet.getSheetName());
        return worksheet;
    }

    private static byte[] worksheetXml(Map<String, Object> cells) throws IOException {
        Map<Integer, Map<String, Object>> rows = new TreeMap<>();
        for (var entry : cells.entrySet()) {
            int row = new Address(entry.getKey()).row() + 1;
            rows.computeIfAbsent(
                            row, ignored -> new TreeMap<>(
                                    Comparator.comparingInt(address -> new Address(address).column()))
                    )
                    .put(entry.getKey(), entry.getValue());
        }
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        try {
            XMLStreamWriter xml = XMLOutputFactory.newFactory().createXMLStreamWriter(bytes, "UTF-8");
            try {
                xml.writeStartElement("worksheet");
                xml.writeDefaultNamespace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                xml.writeStartElement("sheetData");
                for (var row : rows.entrySet()) {
                    xml.writeStartElement("row");
                    xml.writeAttribute("r", row.getKey().toString());
                    for (var entry : row.getValue().entrySet()) {
                        writeCell(xml, entry.getKey(), entry.getValue());
                    }
                    xml.writeEndElement();
                }
                xml.writeEndElement();
                xml.writeEndElement();
                xml.flush();
            } finally {
                xml.close();
            }
        } catch (XMLStreamException exception) {
            throw new IOException("Cannot create reader option test worksheet", exception);
        }
        return bytes.toByteArray();
    }

    private static void writeCell(XMLStreamWriter xml, String address, Object value) throws XMLStreamException {
        xml.writeStartElement("c");
        xml.writeAttribute("r", address);
        if (value instanceof StyledValue styled) {
            xml.writeAttribute("s", Integer.toString(styled.styleIndex()));
            value = styled.value();
        }
        switch (value) {
            case null -> {
            }
            case Cell formula -> writeTextElement(xml, "f", formula.getFormula().getExpression());
            case Boolean bool -> {
                xml.writeAttribute("t", "b");
                writeTextElement(xml, "v", bool ? "1" : "0");
            }
            case Date date -> {
                xml.writeAttribute("s", Integer.toString(DATE_STYLE_INDEX));
                writeTextElement(xml, "v", Double.toString(DataUtils.getOADateTime(date)));
            }
            case Duration duration -> {
                xml.writeAttribute("s", Integer.toString(TIME_STYLE_INDEX));
                writeTextElement(xml, "v", Double.toString(DataUtils.getOATime(duration)));
            }
            case String text -> {
                xml.writeAttribute("t", "inlineStr");
                xml.writeStartElement("is");
                writeTextElement(xml, "t", text);
                xml.writeEndElement();
            }
            case Number number -> writeTextElement(xml, "v", number.toString());
            default -> throw new IllegalArgumentException("Unsupported fixture cell value: " + value);
        }
        xml.writeEndElement();
    }

    private static void writeTextElement(XMLStreamWriter xml, String name, String value) throws XMLStreamException {
        xml.writeStartElement(name);
        xml.writeCharacters(value);
        xml.writeEndElement();
    }

    private static void addEnforcedColumn(ReaderOptions options, String column, ColumnType type) {
        if (Character.isDigit(column.charAt(0))) {
            options.addEnforcedColumn(Integer.parseInt(column), type);
        } else {
            options.addEnforcedColumn(column, type);
        }
    }

    private static Date date(String value) {
        return Date.from(Instant.parse(value));
    }

    private static Duration duration(int days, int hours, int minutes, int seconds) {
        return Duration.ofDays(days).plusHours(hours).plusMinutes(minutes).plusSeconds(seconds);
    }

    private record StyledValue(Object value, int styleIndex) {
    }
}

package ch.rabanti.nanoxlsx4j.roundtrip.reader;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.Duration;
import java.time.Instant;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.Map;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class ReadDataTest {
    @Test
    @DisplayName("Test of the reader functionality for strings")
    void readStringTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", "Test");
        cells.put("B2", "22");
        cells.put("C3", "");
        cells.put("D4", " ");
        cells.put("E4", "x ");
        cells.put("F4", " X");
        cells.put("G4", " x ");
        cells.put("H4", "x x");
        cells.put("E5", "#@+-\"'?!\\(){}[]<>/|.,;:");
        cells.put("L6", "\t");
        cells.put("M6", "\tx");
        cells.put("N6", "x\t");
        cells.put("E7", "日本語");
        cells.put("F7", "हिन्दी");
        cells.put("G7", "한국어");
        cells.put("H7", "官話");
        cells.put("I7", "ελληνική γλώσσα");
        cells.put("J7", "русский язык");
        cells.put("K7", "עברית");
        cells.put("L7", "اَلْعَرَبِيَّة");
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for new lines in strings")
    void readStringNewLineTest() throws IOException {
        Map<String, Object> given = new LinkedHashMap<>();
        given.put("A1", "\r");
        given.put("A2", "\n");
        given.put("A3", "\r\n");
        given.put("A4", "a\n");
        given.put("A5", "\nx");
        given.put("A6", "a\r");
        given.put("A7", "\rx");
        given.put("A8", "a\r\n");
        given.put("A9", "\r\nx");
        given.put("A10", "\n\n\n");
        given.put("A11", "\r\r\r");
        given.put("A12", "\n\r");
        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", "\n");
        expected.put("A2", "\n");
        expected.put("A3", "\n");
        expected.put("A4", "a\n");
        expected.put("A5", "\nx");
        expected.put("A6", "a\n");
        expected.put("A7", "\nx");
        expected.put("A8", "a\n");
        expected.put("A9", "\nx");
        expected.put("A10", "\n\n\n");
        expected.put("A11", "\n\n\n");
        expected.put("A12", "\n");
        assertValues(given, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality for null / empty values")
    void readNullTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", null);
        cells.put("A2", null);
        cells.put("A3", null);
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for long values (above int32 and uint32 range)")
    void readLongTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 4294967296L);
        cells.put("A2", -2147483649L);
        cells.put("A3", 21474836480L);
        cells.put("A4", -21474836480L);
        cells.put("A5", Long.MIN_VALUE);
        cells.put("A6", Long.MAX_VALUE);
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for ulong values (above signed int64 range)")
    void readUlongTest() throws IOException {
        // BigDecimal carries unsigned 64-bit values without discarding significant digits.
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", new BigDecimal("9223372036854775808"));
        cells.put("A2", new BigDecimal("9223372036854785806"));
        cells.put("A3", new BigDecimal("18446744073709551615"));
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for int values")
    void readIntTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 0);
        cells.put("A2", 10);
        cells.put("A3", -10);
        cells.put("A4", 999999);
        cells.put("A5", -999999);
        cells.put("A6", Integer.MIN_VALUE);
        cells.put("A7", Integer.MAX_VALUE);
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for uint values (above signed int32 range)")
    void readUintTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 2147483648L);
        cells.put("A2", 2147493646L);
        cells.put("A3", 4294967295L);
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for byte values (cast to int)")
    void readByteTest() throws IOException {
        // Java int covers the full unsigned range of the .NET source type.
        Map<String, Object> given = new LinkedHashMap<>();
        given.put("A1", 0);
        given.put("A2", 10);
        given.put("A3", 255);
        given.put("A4", 0);
        given.put("A5", 255);
        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", 0);
        expected.put("A2", 10);
        expected.put("A3", 255);
        expected.put("A4", 0);
        expected.put("A5", 255);
        assertValues(given, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality for sbyte values (cast to int)")
    void readSbyteTest() throws IOException {
        Map<String, Object> given = new LinkedHashMap<>();
        given.put("A1", (byte) 0);
        given.put("A2", (byte) 10);
        given.put("A3", (byte) -10);
        given.put("A4", (byte) 127);
        given.put("A5", (byte) -128);
        given.put("A6", Byte.MIN_VALUE);
        given.put("A7", Byte.MAX_VALUE);
        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", (byte) 0);
        expected.put("A2", (byte) 10);
        expected.put("A3", (byte) -10);
        expected.put("A4", (byte) 127);
        expected.put("A5", (byte) -128);
        expected.put("A6", Byte.MIN_VALUE);
        expected.put("A7", Byte.MAX_VALUE);
        assertValues(given, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality for short values (cast to int)")
    void readShortTest() throws IOException {
        Map<String, Object> given = new LinkedHashMap<>();
        given.put("A1", (short) 0);
        given.put("A2", (short) 10);
        given.put("A3", (short) 32767);
        given.put("A4", (short) -32767);
        given.put("A5", Short.MIN_VALUE);
        given.put("A6", Short.MAX_VALUE);
        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", (short) 0);
        expected.put("A2", (short) 10);
        expected.put("A3", (short) 32767);
        expected.put("A4", (short) -32767);
        expected.put("A5", Short.MIN_VALUE);
        expected.put("A6", Short.MAX_VALUE);
        assertValues(given, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality for ushort values (cast to int)")
    void readUshortTest() throws IOException {
        // Java int covers the full unsigned range of the .NET source type.
        Map<String, Object> given = new LinkedHashMap<>();
        given.put("A1", 0);
        given.put("A2", 10);
        given.put("A3", 56353);
        given.put("A4", 0);
        given.put("A5", 65535);
        Map<String, Object> expected = new LinkedHashMap<>();
        expected.put("A1", 0);
        expected.put("A2", 10);
        expected.put("A3", 56353);
        expected.put("A4", 0);
        expected.put("A5", 65535);
        assertValues(given, expected);
    }

    @Test
    @DisplayName("Test of the reader functionality for float values")
    void readFloatTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 0.000001f);
        cells.put("A2", 10.1f);
        cells.put("A3", -10.22f);
        cells.put("A4", 999999.9f);
        cells.put("A5", -999999.9f);
        cells.put("A7", -Float.MAX_VALUE);
        cells.put("A8", Float.MAX_VALUE);
        assertApproximateValues(cells, true);
    }

    @Test
    @DisplayName("Test of the reader functionality for decimal values")
    void readDecimalTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 4372449.78);
        cells.put("A3", -10.2234567);
        cells.put("A4", 123456789.123456);
        assertApproximateValues(cells, false);
    }

    @Test
    @DisplayName("Test of the reader functionality for high precision ¨decimal/single values")
    void readDecimalTest2() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 0.00000001f);
        cells.put("A2", -0.00000001f);
        assertApproximateValues(cells, true);
    }

    @Test
    @DisplayName("Test of the reader functionality for double values (above single32 range)")
    void readDoubleTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", 440282346700000000000000000000000000009.1d);
        cells.put("A2", -440282347600000000000000000000000000009.1d);
        cells.put("A3", 21474836480648356436538453467583788456343865.227d);
        cells.put("A4", -21474836480648356436538453467583748856343865.9d);
        cells.put("A5", -Double.MAX_VALUE);
        cells.put("A6", Double.MAX_VALUE);
        assertApproximateValues(cells, false);
    }

    @Test
    @DisplayName("Test of the reader functionality for bool values")
    void readBoolTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", true);
        cells.put("A2", false);
        cells.put("A3", true);
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for Date values")
    void readDateTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", Date.from(Instant.parse("2021-05-11T15:07:02Z")));
        cells.put("A2", Date.from(Instant.parse("1900-01-01T00:00:00Z")));
        cells.put("A3", Date.from(Instant.parse("1960-12-12T00:00:00Z")));
        cells.put("A4", Date.from(Instant.parse("9999-12-31T23:59:59Z")));
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality Duration for TimeSpan values")
    void readDurationTest() throws IOException {
        Map<String, Object> cells = new LinkedHashMap<>();
        cells.put("A1", Duration.ofSeconds(0));
        cells.put("A2", Duration.ofSeconds(47902));
        cells.put("A3", Duration.ofSeconds(43200));
        cells.put("A4", Duration.ofSeconds(86399));
        assertValues(cells, cells);
    }

    @Test
    @DisplayName("Test of the reader functionality for formulas (no formula parsing)")
    void readFormulaTest() throws IOException {
        Map<String, String> cells = new LinkedHashMap<>();
        cells.put("A1", "=B2");
        cells.put("A2", "MIN(C2:D2)");
        cells.put("A3", "MAX(worksheet2!A1:worksheet2:A100");

        Workbook workbook = new Workbook("worksheet1");
        for (var item : cells.entrySet()) {
            workbook.getCurrentWorksheet().addCellFormula(item.getValue(), item.getKey());
        }
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertNotNull(givenWorkbook);
        Worksheet givenWorksheet = givenWorkbook.getWorksheet(0);
        assertEquals("worksheet1", givenWorksheet.getSheetName());
        for (String address : cells.keySet()) {
            Cell givenCell = givenWorksheet.getCell(new Address(address));
            assertEquals(Cell.CellType.FORMULA, givenCell.getDataType());
            assertEquals(cells.get(address), givenCell.getFormula().getExpression());
        }
    }

    @Test
    @DisplayName("Test of the reader functionality for formula metadata and linked formula cells")
    void readFormulaDataTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        Worksheet worksheet = workbook.getCurrentWorksheet();

        worksheet.addCellFormula("SUM(A2:A3)", "A1");
        worksheet.getCells().get("A1").getFormula().setCachedValue(3);
        worksheet.getCells().get("A1").getFormula().setCachedValueType(Cell.CellType.NUMBER);

        worksheet.addCellFormula("SUM(B2:B3)", "B1");
        worksheet.getCells().get("B1").getFormula().setImportedMetadata(
                "SUM(B2:B3)", FormulaData.FormulaType.ARRAY, "B1:B3", 4, Cell.CellType.NUMBER);

        worksheet.addCellFormula("C2", "C1");
        worksheet.getCells().get("C1").getFormula().setImportedMetadata(
                "C2", FormulaData.FormulaType.SHARED, "C1:C3", true, Cell.CellType.BOOL);

        worksheet.addCellFormula("TABLE(D2,D3)", "D1");
        worksheet.getCells().get("D1").getFormula().setImportedMetadata(
                "TABLE(D2,D3)", FormulaData.FormulaType.DATA_TABLE, "D1:D3", FormulaError.DIVISION_BY_ZERO,
                Cell.CellType.ERROR
        );

        worksheet.addCellFormula("SUM(E2:E3)", "E1");
        FormulaData linkedFormula = worksheet.getCells().get("E1").getFormula();
        linkedFormula.setImportedMetadata(
                "SUM(E2:E3)", FormulaData.FormulaType.ARRAY, null, "linked value", Cell.CellType.STRING);
        linkedFormula.setMasterCellAddress("A1");

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        Worksheet givenWorksheet = givenWorkbook.getCurrentWorksheet();

        assertFormulaData(
                givenWorksheet.getCells().get("A1"), "SUM(A2:A3)", FormulaData.FormulaType.NORMAL,
                null, "3", Cell.CellType.NUMBER
        );
        assertFormulaData(
                givenWorksheet.getCells().get("B1"), "SUM(B2:B3)", FormulaData.FormulaType.ARRAY,
                "B1:B3", "4", Cell.CellType.NUMBER
        );
        assertFormulaData(
                givenWorksheet.getCells().get("C1"), "C2", FormulaData.FormulaType.SHARED,
                "C1:C3", "1", Cell.CellType.BOOL
        );
        assertFormulaData(
                givenWorksheet.getCells().get("D1"), "TABLE(D2,D3)", FormulaData.FormulaType.DATA_TABLE,
                "D1:D3", FormulaError.DIVISION_BY_ZERO, Cell.CellType.ERROR
        );
        assertFormulaData(
                givenWorksheet.getCells().get("E1"), null, FormulaData.FormulaType.NORMAL,
                null, "linked value", Cell.CellType.STRING
        );
        assertEquals("linked value", givenWorksheet.getCells().get("E1").getValue());
    }

    @Test
    @DisplayName("Test of reading an invalid formula cached error as an unknown error")
    void readInvalidFormulaCachedErrorTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCellFormula("1/0", "A1");
        FormulaData formula = workbook.getCurrentWorksheet().getCells().get("A1").getFormula();
        formula.setCachedValue("invalid error");
        formula.setCachedValueType(Cell.CellType.ERROR);

        Cell cell = TestUtils.writeAndReadWorkbook(workbook).getCurrentWorksheet().getCells().get("A1");

        assertFormulaData(
                cell, "1/0", FormulaData.FormulaType.NORMAL, null, FormulaError.UNKNOWN_ERROR,
                Cell.CellType.ERROR
        );
    }

    @Test
    @DisplayName("Test that reader options preserve the type of error cells")
    void readErrorWithOptionsTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(FormulaError.REFERENCE, "A1");
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);

        Workbook givenWorkbook = WorkbookReader.load(
                new ByteArrayInputStream(stream.toByteArray()), new ReaderOptions());
        Cell cell = givenWorkbook.getCurrentWorksheet().getCells().get("A1");

        assertEquals(Cell.CellType.ERROR, cell.getDataType());
        assertEquals(FormulaError.REFERENCE, cell.getValue());
    }

    @Test
    @DisplayName("Test of decimal enforcement for a double outside the .NET decimal range")
    void readDecimalOverflowTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(Double.MAX_VALUE, "A1");
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);

        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(ReaderOptions.GlobalType.ALL_NUMBERS_TO_BIG_DECIMAL);
        Workbook givenWorkbook = WorkbookReader.load(new ByteArrayInputStream(stream.toByteArray()), options);
        Cell cell = givenWorkbook.getCurrentWorksheet().getCells().get("A1");

        // BigDecimal can represent this value, so Java does not need the .NET decimal overflow fallback.
        assertEquals(Cell.CellType.NUMBER, cell.getDataType());
        BigDecimal value = assertInstanceOf(BigDecimal.class, cell.getValue());
        assertEquals(BigDecimal.valueOf(Double.MAX_VALUE), value);
    }

    private static void assertFormulaData(
            Cell cell, String expression, FormulaData.FormulaType type,
            String formulaRange, Object cachedValue, Cell.CellType cachedValueType
    ) {
        assertEquals(Cell.CellType.FORMULA, cell.getDataType());
        FormulaData formula = cell.getFormula();
        assertNotNull(formula);
        assertEquals(expression, formula.getExpression());
        assertEquals(type, formula.getType());
        assertEquals(formulaRange, formula.getFormulaRange());
        assertEquals(cachedValue, formula.getCachedValue());
        assertEquals(cachedValueType, formula.getCachedValueType());
    }

    private static void assertValues(Map<String, Object> given, Map<String, Object> expected) throws IOException {
        Worksheet worksheet = getWorksheet(given);
        for (String address : given.keySet()) {
            Cell cell = worksheet.getCell(new Address(address));
            Object value = expected.get(address);
            if (value == null) {
                assertEquals(Cell.CellType.EMPTY, cell.getDataType(), address);
            } else if (value instanceof Number number) {
                Number loaded = assertInstanceOf(Number.class, cell.getValue(), address);
                assertEquals(
                        0, new BigDecimal(number.toString()).compareTo(new BigDecimal(loaded.toString())), address);
            } else {
                assertEquals(value, cell.getValue(), address);
            }
        }
    }

    private static void assertApproximateValues(Map<String, Object> given, boolean singlePrecision) throws IOException {
        Worksheet worksheet = getWorksheet(given);
        for (var item : given.entrySet()) {
            Number expected = (Number) item.getValue();
            Number loaded = assertInstanceOf(Number.class, worksheet.getCells().get(item.getKey()).getValue());
            if (singlePrecision) {
                assertEquals(expected.floatValue(), loaded.floatValue(), 1e-8f, item.getKey());
            } else {
                assertEquals(expected.doubleValue(), loaded.doubleValue(), 1e-8, item.getKey());
            }
        }
    }

    private static Worksheet getWorksheet(Map<String, Object> cells) throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        for (var entry : cells.entrySet()) {
            workbook.getCurrentWorksheet().addCell(entry.getValue(), entry.getKey());
        }
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertNotNull(givenWorkbook);
        Worksheet worksheet = givenWorkbook.getWorksheet(0);
        assertEquals("worksheet1", worksheet.getSheetName());
        return worksheet;
    }
}

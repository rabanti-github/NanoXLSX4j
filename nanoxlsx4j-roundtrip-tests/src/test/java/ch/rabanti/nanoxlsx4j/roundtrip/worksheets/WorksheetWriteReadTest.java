package ch.rabanti.nanoxlsx4j.roundtrip.worksheets;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.EnumMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Column;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.BasicStyles;
import ch.rabanti.nanoxlsx4j.styles.CellXf.TextBreakValue;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.utils.DataUtils;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class WorksheetWriteReadTest {
    @Test
    @DisplayName("Test of name property of worksheets when loading a workbook")
    void worksheetNameTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.addWorksheet("test1");
        workbook.addWorksheet("test2");
        workbook.addWorksheet("test3");

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(3, givenWorkbook.getWorksheets().size());
        assertEquals("test1", givenWorkbook.getWorksheet(0).getSheetName());
        assertEquals("test2", givenWorkbook.getWorksheet(1).getSheetName());
        assertEquals("test3", givenWorkbook.getWorksheet(2).getSheetName());
    }

    @Test
    @DisplayName("Test of hidden property of worksheets when loading a workbook")
    void worksheetHiddenTest() throws IOException {
        Workbook workbook = new Workbook();
        workbook.addWorksheet("test1");
        workbook.addWorksheet("test2");
        workbook.addWorksheet("test3");
        workbook.setSelectedWorksheet(1);
        workbook.getWorksheet(0).setHidden(true);
        workbook.getWorksheet(2).setHidden(true);

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(3, givenWorkbook.getWorksheets().size());
        assertTrue(givenWorkbook.getWorksheet(0).isHidden());
        assertFalse(givenWorkbook.getWorksheet(1).isHidden());
        assertTrue(givenWorkbook.getWorksheet(2).isHidden());
    }

    @ParameterizedTest
    @DisplayName("Test of the getAutoFilterRange function when writing and reading a worksheet")
    @CsvSource(
            value = {
                    "NULL, 0",
                    "A1:A1, 0",
                    "A1:C1, 0",
                    "B1:D1, 0",
                    "NULL, 1",
                    "A1:A1, 1",
                    "A1:C1, 2",
                    "B1:D1, 3"},
            nullValues = "NULL"
    )
    void autoFilterRangeWriteReadTest(String autoFilterRange, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        Range range = null;
        if (autoFilterRange != null) {
            range = new Range(autoFilterRange);
            workbook.setCurrentWorksheet(sheetIndex);
            workbook.getCurrentWorksheet().setAutoFilter(range.startAddress().column(), range.endAddress().column());
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(range, givenWorksheet.getAutoFilterRange().orElse(null));
    }

    @ParameterizedTest
    @DisplayName("Test of the getColumns function when writing and reading a worksheet")
    @CsvSource(
            delimiter = '|',
            value = {
                    "''|0|true|false|false",
                    "0|0|true|false|true",
                    "0,1,2|0|true|false|false",
                    "1,3,5|0|true|false|true",
                    "''|1|true|false|false",
                    "0|1|true|false|true",
                    "0,1,2|2|true|false|false",
                    "1,3,5|3|true|false|true",
                    "''|0|false|true|false",
                    "0|0|false|true|true",
                    "0,1,2|0|false|true|false",
                    "1,3,5|0|false|true|true",
                    "''|1|false|true|false",
                    "0|1|false|true|false",
                    "0,1,2|2|false|true|true",
                    "1,3,5|3|false|true|false"
            }
    )
    void columnsWriteReadTest(
            String columnDefinitions, int sheetIndex, boolean setWidth, boolean setHidden,
            boolean setStyle
    ) throws IOException {
        List<Integer> columnIndices = new ArrayList<>();
        for (String token : columnDefinitions.split(",")) {
            if (!token.isEmpty()) {
                columnIndices.add(Integer.parseInt(token));
            }
        }

        Style defaultStyle = setStyle ? BasicStyles.getBoldItalic().append(BasicStyles.font("Arial", 13)) : null;
        Style expectedStyle = null;
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        for (int index : columnIndices) {
            if (setWidth) {
                worksheet.setColumnWidth(index, 99);
            }
            if (setHidden) {
                worksheet.addHiddenColumn(index);
            }
            expectedStyle = worksheet.setColumnDefaultStyle(index, defaultStyle);
        }

        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(columnIndices.size(), givenWorksheet.getColumns().size());
        for (Column column : givenWorksheet.getColumns().values()) {
            assertTrue(columnIndices.contains(column.getNumber()));
            if (setWidth) {
                assertEquals(DataUtils.getInternalColumnWidth(99), column.getWidth(), 0.001);
            }
            if (setHidden) {
                assertTrue(column.isHidden());
            }
            if (setStyle) {
                assertEquals(expectedStyle, column.getDefaultColumnStyle());
            } else {
                assertNull(column.getDefaultColumnStyle());
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the getDefaultColumnWidth function when writing and reading a worksheet")
    @CsvSource(
            {
                    "1, 0",
                    "11, 0",
                    "55.55, 0",
                    "1, 1",
                    "11, 2",
                    "55.55, 3"}
    )
    void defaultColumnWidthWriteReadTest(float width, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setDefaultColumnWidth(width);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(width, givenWorksheet.getDefaultColumnWidth(), 0.001);
    }

    @ParameterizedTest
    @DisplayName("Test of the getDefaultColumnStyle function when writing and reading a worksheet")
    @ValueSource(
            ints = {
                    0,
                    1,
                    2}
    )
    void defaultColumnStyleTest(int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setColumnWidth(0, 22.5f);
        workbook.getCurrentWorksheet().setColumnDefaultStyle(1, BasicStyles.getBoldItalic());
        workbook.getCurrentWorksheet().setColumnDefaultStyle("C", BasicStyles.getBorderFrame());
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertNull(givenWorksheet.getColumns().get(0).getDefaultColumnStyle());
        assertEquals(
                BasicStyles.getBoldItalic().hashCode(),
                givenWorksheet.getColumns().get(1).getDefaultColumnStyle().hashCode()
        );
        assertEquals(BasicStyles.getBorderFrame(), givenWorksheet.getColumns().get(2).getDefaultColumnStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the getDefaultRowHeight function when writing and reading a worksheet")
    @CsvSource(
            {
                    "1, 0",
                    "11, 0",
                    "55.55, 0",
                    "1, 1",
                    "11, 2",
                    "55.55, 3"}
    )
    void defaultRowHeightWriteReadTest(float height, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setDefaultRowHeight(height);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(height, givenWorksheet.getDefaultRowHeight(), 0.001);
    }

    @ParameterizedTest
    @DisplayName("Test of the getHiddenRows function when writing and reading a worksheet")
    @CsvSource(
            {
                    "'', 0",
                    "0, 0",
                    "'0,1,2', 0",
                    "'1,3,5', 0",
                    "'', 1",
                    "0, 1",
                    "'0,1,2', 2",
                    "'1,3,5', 3"}
    )
    void hiddenRowsWriteReadTest(String rowDefinitions, int sheetIndex) throws IOException {
        List<Integer> rowIndices = new ArrayList<>();
        for (String token : rowDefinitions.split(",")) {
            if (!token.isEmpty()) {
                rowIndices.add(Integer.parseInt(token));
            }
        }
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        for (int index : rowIndices) {
            workbook.getCurrentWorksheet().addHiddenRow(index);
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(rowIndices.size(), givenWorksheet.getHiddenRows().size());
        for (var hiddenRow : givenWorksheet.getHiddenRows().entrySet()) {
            assertTrue(rowIndices.contains(hiddenRow.getKey()));
            assertTrue(hiddenRow.getValue());
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the getRowHeights function when writing and reading a worksheet")
    @CsvSource(
            {
                    "'', '', 0",
                    "0, 17, 0",
                    "'0,1,2', '11,12,13.5', 0",
                    "'1,3,5', '55.5,1.111,5.587', 0",
                    "'', '', 1",
                    "0, 17.2, 1",
                    "'0,1,2', '11.05,12.1,13.55', 2",
                    "'1,3,5', '55.5,1.111,5.587', 3"
            }
    )
    void rowHeightsWriteReadTest(String rowDefinitions, String heightDefinitions, int sheetIndex) throws IOException {
        String[] tokens = rowDefinitions.split(",");
        String[] heightTokens = heightDefinitions.split(",");
        Map<Integer, Float> rows = new LinkedHashMap<>();
        for (int i = 0; i < tokens.length; i++) {
            if (!tokens[i].isEmpty()) {
                rows.put(Integer.parseInt(tokens[i]), Float.parseFloat(heightTokens[i]));
            }
        }
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        for (var row : rows.entrySet()) {
            workbook.getCurrentWorksheet().setRowHeight(row.getKey(), row.getValue());
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(rows.size(), givenWorksheet.getRowHeights().size());
        for (var rowHeight : givenWorksheet.getRowHeights().entrySet()) {
            assertTrue(rows.containsKey(rowHeight.getKey()));
            assertEquals(DataUtils.getInternalRowHeight(rows.get(rowHeight.getKey())), rowHeight.getValue());
        }
    }

    @Test
    @DisplayName("Test of the getRowHeights function when writing and reading a worksheet, if a row already exists")
    void rowHeightsWriteReadTest2() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(42, "C2");
        workbook.getCurrentWorksheet().setRowHeight(2, 22.55f);
        workbook.getCurrentWorksheet().addHiddenRow(2);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 0);
        assertEquals(DataUtils.getInternalRowHeight(22.55f), givenWorksheet.getRowHeights().get(2));
        assertTrue(givenWorksheet.getHiddenRows().get(2));
    }

    @ParameterizedTest
    @DisplayName("Test of the getMergedCells function when writing and reading a worksheet")
    @CsvSource(
            value = {
                    "NULL, 0",
                    "A1:A1, 0",
                    "A1:C1, 0",
                    "B1:D1, 0",
                    "'B1:D1,E5:E7', 0",
                    "NULL, 1",
                    "A1:A1, 1",
                    "A1:C1, 2",
                    "B1:D1, 3",
                    "'B1:D1,E5:E7', 3"},
            nullValues = "NULL"
    )
    void mergedCellsWriteReadTest(String mergedCellsRanges, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        List<Range> ranges = new ArrayList<>();
        if (mergedCellsRanges != null) {
            for (String range : mergedCellsRanges.split(",")) {
                ranges.add(new Range(range));
            }
            workbook.setCurrentWorksheet(sheetIndex);
            for (Range range : ranges) {
                workbook.getCurrentWorksheet().mergeCells(range);
            }
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        if (mergedCellsRanges == null) {
            assertTrue(givenWorksheet.getMergedCells().isEmpty());
        } else {
            for (Range range : ranges) {
                assertEquals(range, givenWorksheet.getMergedCells().get(range.toString()));
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the getSelectedCells function when writing and reading a worksheet")
    @CsvSource(
            value = {
                    "NULL, 0",
                    "A1:A1, 0",
                    "A1:C1, 0",
                    "B1:D1, 0",
                    "NULL, 1",
                    "A1:A1, 1",
                    "A1:C1, 2",
                    "B1:D1, 3"},
            nullValues = "NULL"
    )
    void selectedCellsWriteReadTest(String selectedCellsRange, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        Range range = null;
        if (selectedCellsRange != null) {
            range = new Range(selectedCellsRange);
            workbook.setCurrentWorksheet(sheetIndex);
            workbook.getCurrentWorksheet().addSelectedCells(range);
        }
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        if (selectedCellsRange == null) {
            assertTrue(givenWorksheet.getSelectedCells().isEmpty());
        } else {
            assertTrue(givenWorksheet.getSelectedCells().contains(range));
        }
    }

    @Test
    @DisplayName(
            "Test of the getSelectedCells function when writing and reading a worksheet with multiple ranges of " +
                    "selected cells"
    )
    void selectedCellsWriteReadTest2() throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        Range range1 = new Range("A1:C1");
        Range range2 = new Range("F3:I4");
        workbook.setCurrentWorksheet(2);
        workbook.getCurrentWorksheet().addSelectedCells(range1);
        workbook.getCurrentWorksheet().addSelectedCells(range2);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 2);
        assertTrue(givenWorksheet.getSelectedCells().contains(range1));
        assertTrue(givenWorksheet.getSelectedCells().contains(range2));
    }

    @Test
    @DisplayName("Test of the getSheetId function when writing and reading a worksheet")
    void sheetIdWriteReadTest() throws IOException {
        Workbook workbook = new Workbook();
        String sheetName1 = "sheet_a";
        String sheetName2 = "sheet_b";
        String sheetName3 = "sheet_c";
        String sheetName4 = "sheet_d";
        workbook.addWorksheet(sheetName1);
        int id1 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName2);
        int id2 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName3);
        int id3 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName4);
        int id4 = workbook.getCurrentWorksheet().getSheetId();

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(id1, givenWorkbook.getWorksheet(sheetName1).getSheetId());
        assertEquals(id2, givenWorkbook.getWorksheet(sheetName2).getSheetId());
        assertEquals(id3, givenWorkbook.getWorksheet(sheetName3).getSheetId());
        assertEquals(id4, givenWorkbook.getWorksheet(sheetName4).getSheetId());
    }

    @Test
    @DisplayName("Test of the getSheetName function when writing and reading a worksheet")
    void sheetNameWriteReadTest() throws IOException {
        Workbook workbook = new Workbook();
        String sheetName1 = "sheet_a";
        String sheetName2 = "sheet_b";
        String sheetName3 = "sheet_c";
        String sheetName4 = "sheet_d";
        workbook.addWorksheet(sheetName1);
        int id1 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName2);
        int id2 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName3);
        int id3 = workbook.getCurrentWorksheet().getSheetId();
        workbook.addWorksheet(sheetName4);
        int id4 = workbook.getCurrentWorksheet().getSheetId();

        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        assertEquals(sheetName1, getWorksheetById(givenWorkbook, id1).getSheetName());
        assertEquals(sheetName3, getWorksheetById(givenWorkbook, id3).getSheetName());
        assertEquals(sheetName4, getWorksheetById(givenWorkbook, id4).getSheetName());
        assertEquals(sheetName2, getWorksheetById(givenWorkbook, id2).getSheetName());
    }

    @ParameterizedTest
    @DisplayName(
            "Test of the getSheetProtectionValues and getSheetProtection functions when writing and reading a " +
                    "worksheet"
    )
    @CsvSource(
            delimiter = '|',
            value = {
                    "false|''|''|0",
                    "false|AUTO_FILTER:0,SORT:0|''|0",
                    "true|''|OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|0",
                    // Special case: only locked cells selectable is not possible, therefore none
                    "true|SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:0|OBJECTS:1,SCENARIOS:1|0",
                    "true|AUTO_FILTER:0|AUTO_FILTER:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|PIVOT_TABLES:0|PIVOT_TABLES:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|SORT:0|SORT:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|0",
                    "true|DELETE_ROWS:0|DELETE_ROWS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|DELETE_COLUMNS:0|DELETE_COLUMNS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|INSERT_HYPERLINKS:0|INSERT_HYPERLINKS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|INSERT_ROWS:0|INSERT_ROWS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|INSERT_COLUMNS:0|INSERT_COLUMNS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|FORMAT_ROWS:0|FORMAT_ROWS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|FORMAT_COLUMNS:0|FORMAT_COLUMNS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|FORMAT_CELLS:0|FORMAT_CELLS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|0",
                    "true|OBJECTS:0|SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|0",
                    "true|SCENARIOS:0|OBJECTS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|0",
                    "true|SELECT_LOCKED_CELLS:0|OBJECTS:1,SCENARIOS:1|0",
                    "true|SELECT_UNLOCKED_CELLS:0|OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1|0",
                    "false|''|''|1",
                    "false|AUTO_FILTER:0|''|2",
                    "true|''|OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|3",
                    "true|AUTO_FILTER:0|AUTO_FILTER:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|1",
                    "true|PIVOT_TABLES:0,SORT:0|PIVOT_TABLES:0,SORT:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1," +
                            "SELECT_UNLOCKED_CELLS:1|2",
                    "true|SORT:0,DELETE_COLUMNS:0,FORMAT_CELLS:0|SORT:0,DELETE_COLUMNS:0,FORMAT_CELLS:0,OBJECTS:1," +
                            "SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|3",
                    "true|DELETE_ROWS:0,FORMAT_CELLS:0|DELETE_ROWS:0,FORMAT_CELLS:0,OBJECTS:1,SCENARIOS:1," +
                            "SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|1",
                    "true|DELETE_COLUMNS:0,FORMAT_COLUMNS:0,FORMAT_ROWS:0|DELETE_COLUMNS:0,FORMAT_COLUMNS:0," +
                            "FORMAT_ROWS:0,OBJECTS:1,SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|2",
                    "true|INSERT_HYPERLINKS:0,FORMAT_CELLS:0|INSERT_HYPERLINKS:0,FORMAT_CELLS:0,OBJECTS:1," +
                            "SCENARIOS:1,SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|3",
                    "true|INSERT_ROWS:0,FORMAT_ROWS:0|INSERT_ROWS:0,FORMAT_ROWS:0,OBJECTS:1,SCENARIOS:1," +
                            "SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|1",
                    "true|INSERT_COLUMNS:0,FORMAT_COLUMNS:0|INSERT_COLUMNS:0,FORMAT_COLUMNS:0,OBJECTS:1,SCENARIOS:1," +
                            "SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|2",
                    "true|FORMAT_ROWS:0,FORMAT_COLUMNS:0|FORMAT_ROWS:0,FORMAT_COLUMNS:0,OBJECTS:1,SCENARIOS:1," +
                            "SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|3",
                    "true|FORMAT_COLUMNS:0,FORMAT_CELLS:0|FORMAT_COLUMNS:0,FORMAT_CELLS:0,OBJECTS:1,SCENARIOS:1," +
                            "SELECT_LOCKED_CELLS:1,SELECT_UNLOCKED_CELLS:1|1"
            }
    )
    void sheetProtectionWriteReadTest(
            boolean useSheetProtection, String givenProtectionValues,
            String expectedProtectionValues, int sheetIndex
    ) throws IOException {
        Map<Worksheet.SheetProtectionValue, Boolean> expectedProtection = prepareSheetProtectionValues(
                expectedProtectionValues);
        Map<Worksheet.SheetProtectionValue, Boolean> givenProtection = prepareSheetProtectionValues(
                givenProtectionValues);
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        for (Worksheet.SheetProtectionValue action : givenProtection.keySet()) {
            worksheet.addAllowedActionOnSheetProtection(action);
        }
        // Adding allowed actions enables protection, which can be deactivated afterward.
        worksheet.setSheetProtection(useSheetProtection);

        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        List<Worksheet.SheetProtectionValue> protectionValues = givenWorksheet.getSheetProtectionValues();
        assertEquals(expectedProtection.size(), protectionValues.size());
        assertEquals(useSheetProtection, givenWorksheet.getSheetProtection());
        for (Map.Entry<Worksheet.SheetProtectionValue, Boolean> item : expectedProtection.entrySet()) {
            if (item.getValue()) {
                assertTrue(protectionValues.contains(item.getKey()), item.getKey().name());
            }
        }
    }

    @Test
    @DisplayName("Test of the getSheetProtectionValues function when setting selectLockedCells alone (causes auto-fix)")
    void sheetProtectionWriteReadTest2() throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        workbook.setCurrentWorksheet(0);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SELECT_UNLOCKED_CELLS);
        worksheet.addAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SELECT_LOCKED_CELLS);
        worksheet.removeAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SELECT_UNLOCKED_CELLS);
        worksheet.setSheetProtection(true);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 0);
        assertEquals(2, givenWorksheet.getSheetProtectionValues().size());
        assertTrue(givenWorksheet.getSheetProtection());
        assertTrue(givenWorksheet.getSheetProtectionValues().contains(Worksheet.SheetProtectionValue.OBJECTS));
        assertTrue(givenWorksheet.getSheetProtectionValues().contains(Worksheet.SheetProtectionValue.SCENARIOS));
        assertFalse(
                givenWorksheet.getSheetProtectionValues().contains(Worksheet.SheetProtectionValue.SELECT_LOCKED_CELLS));
        assertFalse(givenWorksheet.getSheetProtectionValues()
                .contains(Worksheet.SheetProtectionValue.SELECT_UNLOCKED_CELLS));
    }

    @ParameterizedTest
    @DisplayName("Test of the sheet protection password hash when writing and reading a worksheet")
    @CsvSource(
            value = {
                    "x, 0",
                    "'@test-1,23', 0",
                    "'', 0",
                    "NULL, 0",
                    "x, 1",
                    "'@test-1,23', 2",
                    "'', 3",
                    "NULL, 4"},
            nullValues = "NULL"
    )
    void sheetProtectionPasswordHashWriteReadTest(String givenPassword, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(5, "test");
        workbook.setCurrentWorksheet(sheetIndex);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.DELETE_ROWS);
        worksheet.setSheetProtectionPassword(givenPassword);
        String hash = worksheet.getSheetProtectionPassword().getPasswordHash();
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(hash, givenWorksheet.getSheetProtectionPassword().getPasswordHash());
    }

    @ParameterizedTest
    @DisplayName("Test of the isHidden and setHidden functions when writing and reading a worksheet")
    @CsvSource(
            {
                    "false, 0",
                    "true, 0",
                    "false, 1",
                    "true, 1",
                    "false, 2",
                    "true, 2"}
    )
    void hiddenWriteReadTest(boolean hidden, int sheetIndex) throws IOException {
        Workbook workbook = prepareWorkbook(4, "test");
        if (sheetIndex == 0) {
            workbook.setSelectedWorksheet(1);
        }
        workbook.setCurrentWorksheet(sheetIndex);
        workbook.getCurrentWorksheet().setHidden(hidden);
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, sheetIndex);
        assertEquals(hidden, givenWorksheet.isHidden());
    }

    @Test
    @DisplayName("Test of the replacement of the CellXF style part, applied on merged cells, when saving a workbook")
    void mixedCellsCellXfTest() throws IOException {
        Workbook workbook = new Workbook("Sheet1");
        Style xfStyle = new Style();
        xfStyle.getCurrentCellXf().setAlignment(TextBreakValue.SHRINK_TO_FIT);
        Style style = BasicStyles.getBold().append(xfStyle);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addCell("", "A1", style);
        worksheet.addCell("B", "A2", style);
        worksheet.addCell("", "A3", style);
        worksheet.mergeCells(new Range("A1:A3"));
        assertFalse(worksheet.getCells().get("A1").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        assertFalse(worksheet.getCells().get("A2").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        assertFalse(worksheet.getCells().get("A3").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        Worksheet givenWorksheet = writeAndReadWorksheet(workbook, 0);
        assertTrue(givenWorksheet.getCells().get("A1").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        assertEquals(
                TextBreakValue.SHRINK_TO_FIT,
                givenWorksheet.getCells().get("A1").getCellStyle().getCurrentCellXf().getAlignment()
        );
        assertTrue(givenWorksheet.getCells().get("A2").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        assertEquals(
                TextBreakValue.SHRINK_TO_FIT,
                givenWorksheet.getCells().get("A2").getCellStyle().getCurrentCellXf().getAlignment()
        );
        assertTrue(givenWorksheet.getCells().get("A3").getCellStyle().getCurrentCellXf().isForceApplyAlignment());
        assertEquals(
                TextBreakValue.SHRINK_TO_FIT,
                givenWorksheet.getCells().get("A3").getCellStyle().getCurrentCellXf().getAlignment()
        );
    }

    @Test
    @DisplayName("Test of the correct reading order of worksheets manually reordered in Excel")
    void readSwappedWorksheetsTest() throws IOException {
        Workbook workbook = WorkbookReader.load(open("swapped_worksheets.xlsx"));
        assertEquals("Table 2", workbook.getWorksheet(0).getSheetName());
        assertEquals("Table 1", workbook.getWorksheet(1).getSheetName());
        assertEquals(2, workbook.getWorksheets().size());
    }

    @Test
    @DisplayName("Test of the removeMergedCells function after resolution of merged cells (on save)")
    void removeMergedCellsTest2() throws IOException {
        Workbook workbook = new Workbook(true);
        Worksheet worksheet = workbook.getCurrentWorksheet();
        worksheet.addCell("test", "B2");
        worksheet.addCell(22, "B3");
        worksheet.MergeCells("B1:B4");
        assertTrue(worksheet.getMergedCells().containsKey("B1:B4"));

        WorkbookWriter.saveAsStream(workbook, new ByteArrayOutputStream());
        worksheet.removeMergedCells("B1:B4");

        assertTrue(worksheet.getMergedCells().isEmpty());
        assertNotEquals(BasicStyles.getMergeCellStyle(), worksheet.getCells().get("B2").getCellStyle());
        assertNotEquals(BasicStyles.getMergeCellStyle(), worksheet.getCells().get("B3").getCellStyle());
        assertEquals("test", worksheet.getCells().get("B2").getValue());
        assertEquals(22, worksheet.getCells().get("B3").getValue());
    }

    private static Worksheet getWorksheetById(Workbook workbook, int sheetId) {
        return workbook.getWorksheets().stream()
                .filter(worksheet -> worksheet.getSheetId() == sheetId)
                .findFirst()
                .orElseThrow();
    }

    private static Map<Worksheet.SheetProtectionValue, Boolean> prepareSheetProtectionValues(String tokenString) {
        Map<Worksheet.SheetProtectionValue, Boolean> protection = new EnumMap<>(Worksheet.SheetProtectionValue.class);
        for (String token : tokenString.split(",")) {
            if (!token.isEmpty()) {
                String[] parts = token.split(":");
                protection.put(Worksheet.SheetProtectionValue.valueOf(parts[0]), "1".equals(parts[1]));
            }
        }
        return protection;
    }

    private static Workbook prepareWorkbook(int numberOfWorksheets, Object a1Data) {
        Workbook workbook = new Workbook();
        for (int i = 0; i < numberOfWorksheets; i++) {
            workbook.addWorksheet("worksheet" + (i + 1));
            workbook.getCurrentWorksheet().addCell(a1Data, "A1");
        }
        return workbook;
    }

    private static Worksheet writeAndReadWorksheet(Workbook workbook, int worksheetIndex) throws IOException {
        return TestUtils.writeAndReadWorkbook(workbook).getWorksheet(worksheetIndex);
    }

    static InputStream open(String filename) {
        return Objects.requireNonNull(WorksheetWriteReadTest.class.getResourceAsStream("/xlsx/" + filename), filename);
    }
}

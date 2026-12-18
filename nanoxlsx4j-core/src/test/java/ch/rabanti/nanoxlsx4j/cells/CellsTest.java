package ch.rabanti.nanoxlsx4j.cells;

import static org.junit.jupiter.api.Assertions.assertAll;
import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.time.Duration;
import java.time.Instant;
import java.util.Arrays;
import java.util.Date;
import java.util.List;
import java.util.stream.Stream;

import org.junit.jupiter.api.Disabled;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.NullSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Cell.AddressScope;
import ch.rabanti.nanoxlsx4j.Cell.AddressType;
import ch.rabanti.nanoxlsx4j.Cell.CellType;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.exceptions.FormatException;
import ch.rabanti.nanoxlsx4j.exceptions.RangeException;
import ch.rabanti.nanoxlsx4j.exceptions.StyleException;
import ch.rabanti.nanoxlsx4j.styles.BasicStyles;
import ch.rabanti.nanoxlsx4j.styles.CellXf.HorizontalAlignValue;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.styles.StyleRepository;

public class CellsTest {

    @Test
    @DisplayName("Test of the default constructor")
    void cellConstructorTest() {
        Cell cell = new Cell();
        assertEquals(CellType.DEFAULT, cell.getDataType());
        assertNull(cell.getValue());
        assertNull(cell.getCellStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the constructor with value and type")
    @MethodSource("cellConstructorData")
    void cellConstructorTest2(Object givenValue, Object expectedValue, CellType givenType, CellType expectedType) {
        Cell cell = new Cell(givenValue, givenType);
        assertEquals(expectedType, cell.getDataType());
        assertEquals(expectedValue, cell.getValue());
        assertNull(cell.getCellStyle());
    }

    @Test
    @DisplayName("Test of the default address for constructors without an address argument")
    @Disabled("TODO: CellTest.cs CellConstructorTest and CellConstructorTest2 require a default cell address type")
    void cellConstructorsDefaultAddressTest() {
        assertAll(
                () -> assertEquals("A1", new Cell().getCellAddress()),
                () -> assertEquals("A1", new Cell("string", CellType.STRING).getCellAddress())
        );
    }

    @Test
    @DisplayName("Test of the constructor with value and type with a date as value")
    void cellConstructorTest2b() {
        Date date = new Date();
        Cell cell = new Cell(date, CellType.DEFAULT);
        assertEquals(CellType.DATE, cell.getDataType());
        assertEquals(date, cell.getValue());
        assertEquals(BasicStyles.getDateFormat(), cell.getCellStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the constructor with value, type and address string")
    @MethodSource("cellConstructorAddressStringData")
    void cellConstructorTest3(
            Object givenValue, Object expectedValue, CellType givenType, CellType expectedType,
            String givenAddress, String expectedAddress
    ) {
        Cell cell = new Cell(givenValue, givenType, givenAddress);
        assertEquals(expectedType, cell.getDataType());
        assertEquals(expectedValue, cell.getValue());
        assertNull(cell.getCellStyle());
        assertEquals(expectedAddress, cell.getCellAddress());
    }

    @ParameterizedTest
    @DisplayName("Test of the constructor with value, type and address object or row and column")
    @MethodSource("cellConstructorCoordinatesData")
    void cellConstructorTest4(
            Object givenValue, Object expectedValue, CellType givenType, CellType expectedType,
            int givenColumn, int givenRow, String expectedAddress
    ) {
        Address address = new Address(givenColumn, givenRow);
        Cell cell = new Cell(givenValue, givenType, address);
        Cell cell2 = new Cell(givenValue, givenType, givenColumn, givenRow);

        assertEquals(expectedType, cell.getDataType());
        assertEquals(expectedValue, cell.getValue());
        assertNull(cell.getCellStyle());
        assertEquals(expectedAddress, cell.getCellAddress());
        assertEquals(expectedType, cell2.getDataType());
        assertEquals(expectedValue, cell2.getValue());
        assertNull(cell2.getCellStyle());
        assertEquals(expectedAddress, cell2.getCellAddress());
    }

    @ParameterizedTest
    @DisplayName("Test of the setCellAddress method")
    @CsvSource(
            {
                    "A1, 0, 0, DEFAULT",
                    "J100, 9, 99, DEFAULT",
                    "$B2, 1, 1, FIXED_COLUMN",
                    "B$2, 1, 1, FIXED_ROW",
                    "$B$2, 1, 1, FIXED_ROW_AND_COLUMN"
            }
    )
    void setAddressStringPropertyTest(
            String givenAddress, int expectedColumn, int expectedRow,
            AddressType expectedType
    ) {
        Cell cell = new Cell();
        cell.setCellAddress(givenAddress);

        assertEquals(expectedColumn, cell.getCellAddress2().column());
        assertEquals(expectedRow, cell.getCellAddress2().row());
        assertEquals(expectedType, cell.getCellAddress2().type());
    }

    @ParameterizedTest
    @DisplayName("Test of the getCellAddress method")
    @CsvSource(
            {
                    "0, 0, DEFAULT, A1",
                    "9, 99, DEFAULT, J100",
                    "1, 1, FIXED_COLUMN, $B2",
                    "1, 1, FIXED_ROW, B$2",
                    "1, 1, FIXED_ROW_AND_COLUMN, $B$2"
            }
    )
    void getAddressStringPropertyTest(int givenColumn, int givenRow, AddressType givenType, String expectedAddress) {
        Cell cell = new Cell();
        cell.setCellAddressType(givenType);
        cell.setColumnNumber(givenColumn);
        cell.setRowNumber(givenRow);

        assertEquals(expectedAddress, cell.getCellAddress());
    }

    @ParameterizedTest
    @DisplayName("Test of setCellAddress2 and the column number, row number and address type getters")
    @CsvSource(
            {
                    "A1, 0, 0, DEFAULT",
                    "XFD1048576, 16383, 1048575, DEFAULT",
                    "$B2, 1, 1, FIXED_COLUMN",
                    "B$2, 1, 1, FIXED_ROW",
                    "$B$2, 1, 1, FIXED_ROW_AND_COLUMN"
            }
    )
    void setAddressPropertyTest(String givenAddress, int expectedColumn, int expectedRow, AddressType expectedType) {
        Cell cell = new Cell();
        cell.setCellAddress2(new Address(givenAddress));

        assertEquals(expectedColumn, cell.getColumnNumber());
        assertEquals(expectedRow, cell.getRowNumber());
        assertEquals(expectedType, cell.getCellAddressType());
    }

    @ParameterizedTest
    @DisplayName("Test of getCellAddress2 and the column number, row number and address type setters")
    @CsvSource(
            {
                    "0, 0, DEFAULT, A1",
                    "16383, 1048575, DEFAULT, XFD1048576",
                    "1, 1, FIXED_COLUMN, $B2",
                    "1, 1, FIXED_ROW, B$2",
                    "1, 1, FIXED_ROW_AND_COLUMN, $B$2"
            }
    )
    void getAddressPropertyTest(int givenColumn, int givenRow, AddressType givenType, String expectedAddress) {
        Cell cell = new Cell();
        cell.setColumnNumber(givenColumn);
        cell.setRowNumber(givenRow);
        cell.setCellAddressType(givenType);

        assertEquals(new Address(expectedAddress), cell.getCellAddress2());
    }

    @Test
    @DisplayName("Test of the getCellStyle method")
    void cellStyleTest() {
        Date givenDate = Date.from(Instant.parse("2020-11-01T12:30:22Z"));
        Cell cell = new Cell(givenDate, CellType.DEFAULT, new Address(0, 0));

        assertEquals(BasicStyles.getDateFormat(), cell.getCellStyle());
    }

    @Test
    @DisplayName("Test of the getCellStyle method when no style was assigned")
    void cellStyleTest2() {
        Cell cell = new Cell(42, CellType.NUMBER, new Address(0, 0));
        assertNull(cell.getCellStyle());
    }

    @Test
    @DisplayName("Test of the setStyle method")
    void cellStyleTest3() {
        Cell cell = new Cell(42, CellType.DEFAULT, new Address(0, 0));
        assertNull(cell.getCellStyle());
        Style style = BasicStyles.getBoldItalic();

        Style returnedStyle = cell.setStyle(style);

        assertEquals(style, cell.getCellStyle());
        assertSame(returnedStyle, cell.getCellStyle());
        assertSame(returnedStyle, StyleRepository.getInstance().getStyles().get(style.hashCode()));
    }

    @Test
    @DisplayName("Test of the setStyleInternal method where the style repository is unmanaged")
    void cellStyleTest3b() {
        Cell cell = new Cell(42, CellType.DEFAULT, new Address(0, 0));
        assertNull(cell.getCellStyle());
        var repository = StyleRepository.getInstance().getStyles();
        int styleCount = repository.size();
        Style style = BasicStyles.getBoldItalic();
        Style previous = repository.get(style.hashCode());

        cell.setStyleInternal(style, true);

        assertSame(style, cell.getCellStyle());
        assertEquals(styleCount, repository.size());
        assertSame(previous, repository.get(style.hashCode()));
    }

    @Test
    @DisplayName("Test of the failing setStyle method when the style is null")
    void cellStyleFailTest() {
        Cell intCell = new Cell(42, CellType.NUMBER, new Address(0, 0));
        assertThrows(StyleException.class, () -> intCell.setStyle(null));
    }

    @ParameterizedTest
    @DisplayName("Test of the setValue method on changing the data type of the cell")
    @MethodSource("setValueData")
    void setValuePropertyTest(Object initialValue, CellType initialType, Object givenValue, CellType expectedType) {
        Cell cell = new Cell(initialValue, initialType);
        assertEquals(initialType, cell.getDataType());

        cell.setValue(givenValue);

        assertEquals(expectedType, cell.getDataType());
    }

    @Test
    @DisplayName("Test of the removeStyle method")
    void removeStyleTest() {
        Style style = BasicStyles.getBold();
        Cell floatCell = new Cell(11.11f, CellType.DEFAULT, new Address(0, 0));
        floatCell.setStyle(style);
        assertEquals(style, floatCell.getCellStyle());

        floatCell.removeStyle();

        assertNull(floatCell.getCellStyle());
    }

    @ParameterizedTest
    @DisplayName("Test of the compareTo method (simplified use cases)")
    @CsvSource(
            {
                    "A1, A1, 0",
                    "A1, A2, -1",
                    "A1, B1, -1",
                    "A2, A1, 1",
                    "B1, A1, 1",
                    "A1, , -1"
            }
    )
    void compareToTest(String cell1Address, String cell2Address, int expectedResult) {
        Cell cell1 = new Cell("Test", CellType.DEFAULT, cell1Address);
        Cell cell2 = cell2Address == null ? null : new Cell("Test", CellType.DEFAULT, cell2Address);

        assertEquals(expectedResult, cell1.compareTo(cell2));
    }

    @Test
    @DisplayName("Test of the equals method (simplified use cases)")
    void equalsTest() {
        Address address = new Address(0, 0);
        assertCellEquals(null, null, "Data", address);
        assertCellEquals(27, 27, 28, address);
        assertCellEquals(0.27778f, 0.27778f, 0.27777f, address);
        assertCellEquals("ABC", "ABC", "abc", address);
        assertCellEquals("", "", " ", address);
        assertCellEquals(true, true, false, address);
        assertCellEquals(false, false, true, address);
        assertCellEquals(
                Date.from(Instant.parse("2020-10-09T08:07:06Z")),
                Date.from(Instant.parse("2020-10-09T08:07:06Z")),
                Date.from(Instant.parse("2020-10-09T08:07:05Z")), address
        );
    }

    @Test
    @DisplayName("Test of the equals method on a formula cell")
    void equalsFormulaTest() {
        Cell cell1 = new Cell("expression", CellType.FORMULA, 1, 1);
        Cell cell2 = new Cell("expression", CellType.FORMULA, 1, 1);
        Cell cell3 = new Cell("expression2", CellType.FORMULA, 1, 1);

        assertEquals(cell1, cell2);
        assertNotEquals(cell1, cell3);
    }

    @Test
    @DisplayName("Test failing of the equals method when the other cell is null (simplified use cases)")
    void equalsFailTest() {
        Cell cell1 = new Cell("test", CellType.DEFAULT, "A1");
        cell1.setStyle(BasicStyles.getBoldItalic());

        assertFalse(cell1.equals(null));
    }

    @Test
    @DisplayName(
            "Test failing of the equals method when the address of the other cell is different (simplified use " +
                    "cases)"
    )
    void equalsFailTest2() {
        Cell cell1 = new Cell("test", CellType.DEFAULT, "A1");
        cell1.setStyle(BasicStyles.getBoldItalic());
        Cell cell2 = new Cell("test", CellType.DEFAULT, new Address(99, 99));
        cell2.setStyle(BasicStyles.getBoldItalic());

        assertNotEquals(cell1, cell2);
    }

    @Test
    @DisplayName(
            "Test failing of the equals method when the style of the other cell is different (simplified use " +
                    "cases)"
    )
    void equalsFailTest3() {
        Cell cell1 = new Cell("test", CellType.DEFAULT, "A1");
        cell1.setStyle(BasicStyles.getBoldItalic());
        Cell cell2 = new Cell("test", CellType.DEFAULT, "A1");
        cell2.setStyle(BasicStyles.getItalic());

        assertNotEquals(cell1, cell2);
    }

    @Test
    @DisplayName(
            "Test of the equals method when two identical cells occur in different workbooks and worksheets " +
                    "(simplified use cases)"
    )
    void equalsFailTest4() {
        Workbook workbook1 = new Workbook(true);
        Workbook workbook2 = new Workbook(true);
        Cell cell1 = new Cell("test", CellType.DEFAULT, "A1");
        cell1.setStyle(BasicStyles.getBoldItalic());
        workbook1.getCurrentWorksheet().addCell(cell1, "A1");
        Cell cell2 = new Cell("test", CellType.DEFAULT, "A1");
        cell2.setStyle(BasicStyles.getBoldItalic());
        workbook2.getCurrentWorksheet().addCell(cell2, "A1");
        Cell cell3 = new Cell("test", CellType.DEFAULT, "A1");
        cell3.setStyle(BasicStyles.getBoldItalic());
        workbook2.addWorksheet("2nd");
        workbook2.getWorksheets().get(1).addCell(cell3, "A1");

        assertEquals(cell1, cell2);
        assertEquals(cell2, cell3);
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveCellType method (simplified use cases)")
    @MethodSource("resolveCellTypeData")
    void resolveCellTypeTest(Object givenValue, CellType givenType, CellType expectedType) {
        Cell cell = new Cell(givenValue, givenType, new Address(0, 0));

        cell.resolveCellType();

        assertEquals(expectedType, cell.getDataType());
    }

    @Test
    @DisplayName("Test of the resolveCellType method for dates and times")
    void resolveCellTypeTest2() {
        Address address = new Address(0, 0);
        Cell dateCell = new Cell(new Date(), CellType.NUMBER, address);
        dateCell.resolveCellType();
        assertEquals(CellType.DATE, dateCell.getDataType());
        dateCell = new Cell(new Date(), CellType.DEFAULT, address);
        dateCell.resolveCellType();
        assertEquals(CellType.DATE, dateCell.getDataType());

        Cell timeCell = new Cell(Duration.ofMinutes(60), CellType.NUMBER, address);
        timeCell.resolveCellType();
        assertEquals(CellType.TIME, timeCell.getDataType());
        timeCell = new Cell(Duration.ofMinutes(60), CellType.DEFAULT, address);
        timeCell.resolveCellType();
        assertEquals(CellType.TIME, timeCell.getDataType());
    }

    @ParameterizedTest
    @DisplayName("Test of the setCellLockedState method")
    @CsvSource(
            {
                    "true, true",
                    "true, false",
                    "false, true",
                    "false, false"}
    )
    void setCellLockedStateTest(boolean isLocked, boolean isHidden) {
        Cell cell = new Cell("test", CellType.DEFAULT, "A1");

        cell.setCellLockedState(isLocked, isHidden);

        assertEquals(isLocked, cell.getCellStyle().getCurrentCellXf().isLocked());
        assertEquals(isHidden, cell.getCellStyle().getCurrentCellXf().isHidden());
    }

    @ParameterizedTest
    @DisplayName("Test of the setCellLockedState method when a cell style already exists")
    @CsvSource(
            {
                    "true, true",
                    "true, false",
                    "false, true",
                    "false, false"}
    )
    void setCellLockedStateTest2(boolean isLocked, boolean isHidden) {
        Style style = new Style();
        style.getCurrentFont().setItalic(true);
        style.getCurrentCellXf().setHorizontalAlign(HorizontalAlignValue.JUSTIFY);
        Cell cell = new Cell("test", CellType.DEFAULT, "A1");
        cell.setStyle(style);

        cell.setCellLockedState(isLocked, isHidden);

        assertEquals(isLocked, cell.getCellStyle().getCurrentCellXf().isLocked());
        assertEquals(isHidden, cell.getCellStyle().getCurrentCellXf().isHidden());
        assertTrue(cell.getCellStyle().getCurrentFont().isItalic());
        assertEquals(HorizontalAlignValue.JUSTIFY, cell.getCellStyle().getCurrentCellXf().getHorizontalAlign());
    }

    @ParameterizedTest
    @DisplayName("Test of the getCellRange method with string as range")
    @CsvSource(
            delimiter = '|',
            value = {
                    "A1:A1 | A1",
                    "A1:A4 | A1,A2,A3,A4",
                    "A1:B3 | A1,A2,A3,B1,B2,B3",
                    "B3:A2 | A2,A3,B2,B3"
            }
    )
    void getCellRangeTest(String range, String expectedAddresses) {
        assertCellRange(expectedAddresses, Cell.getCellRange(range));
    }

    @ParameterizedTest
    @DisplayName("Test of the getCellRange method with start and end address strings")
    @CsvSource(
            delimiter = '|',
            value = {
                    "A1 | A1 | A1",
                    "A1 | A4 | A1,A2,A3,A4",
                    "A1 | B3 | A1,A2,A3,B1,B2,B3",
                    "B3 | A2 | A2,A3,B2,B3"
            }
    )
    void getCellRangeTest2(String startAddress, String endAddress, String expectedAddresses) {
        assertCellRange(expectedAddresses, Cell.getCellRange(startAddress, endAddress));
    }

    @ParameterizedTest
    @DisplayName("Test of the getCellRange method with start/end row and column numbers as range")
    @CsvSource(
            delimiter = '|',
            value = {
                    "0 | 0 | 0 | 0 | A1",
                    "0 | 0 | 0 | 3 | A1,A2,A3,A4",
                    "0 | 0 | 1 | 2 | A1,A2,A3,B1,B2,B3",
                    "1 | 2 | 0 | 1 | A2,A3,B2,B3"
            }
    )
    void getCellRangeTest3(int startColumn, int startRow, int endColumn, int endRow, String expectedAddresses) {
        assertCellRange(expectedAddresses, Cell.getCellRange(startColumn, startRow, endColumn, endRow));
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveCellAddress method")
    @CsvSource(
            {
                    "0, 0, DEFAULT, A1",
                    "0, 0, FIXED_COLUMN, $A1",
                    "0, 0, FIXED_ROW, A$1",
                    "0, 0, FIXED_ROW_AND_COLUMN, $A$1",
                    "5, 99, DEFAULT, F100",
                    "5, 99, FIXED_COLUMN, $F100",
                    "5, 99, FIXED_ROW, F$100",
                    "5, 99, FIXED_ROW_AND_COLUMN, $F$100",
                    "16383, 1048575, DEFAULT, XFD1048576",
                    "16383, 1048575, FIXED_COLUMN, $XFD1048576",
                    "16383, 1048575, FIXED_ROW, XFD$1048576",
                    "16383, 1048575, FIXED_ROW_AND_COLUMN, $XFD$1048576"
            }
    )
    public void resolveCellAddressTest(int column, int row, AddressType type, String expectedAddress) {
        String address = Cell.resolveCellAddress(column, row, type);
        assertEquals(expectedAddress, address);
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveCellAddress method overload")
    @CsvSource(
            {
                    "0, 0, A1",
                    "5, 99, F100",
                    "16383, 1048575, XFD1048576"
            }
    )
    public void resolveCellAddressOverloadTest(int column, int row, String expectedAddress) {
        String address = Cell.resolveCellAddress(column, row);
        assertEquals(expectedAddress, address);
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveCellCoordinate method with string as parameter")
    @CsvSource(
            {
                    "$A$1, 0, 0, FIXED_ROW_AND_COLUMN",
                    "A$1, 0, 0, FIXED_ROW",
                    "F100, 5, 99, DEFAULT",
                    "$F100, 5, 99, FIXED_COLUMN",
                    "F$100, 5, 99, FIXED_ROW",
                    "$F$100, 5, 99, FIXED_ROW_AND_COLUMN",
                    "XFD1048576, 16383, 1048575, DEFAULT",
                    "$XFD1048576, 16383, 1048575, FIXED_COLUMN",
                    "XFD$1048576, 16383, 1048575, FIXED_ROW",
                    "$XFD$1048576, 16383, 1048575, FIXED_ROW_AND_COLUMN"
            }
    )
    void resolveCellCoordinateTest(
            String addressString, int expectedColumn, int expectedRow, AddressType expectedType) {
        Address address = Cell.resolveCellCoordinate(addressString);

        assertEquals(expectedColumn, address.column());
        assertEquals(expectedRow, address.row());
        assertEquals(expectedType, address.type());
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveCellRange method")
    @CsvSource(
            {
                    "a1:a1, A1, A1",
                    "C3:C4, C3, C4",
                    "$a1:Z$10, $A1, Z$10",
                    "$R$9:a2, A2, $R$9",
                    "A1, A1, A1"
            }
    )
    void resolveCellRangeTest(String rangeString, String expectedStartAddress, String expectedEndAddress) {
        Range range = Cell.resolveCellRange(rangeString);

        assertEquals(new Address(expectedStartAddress), range.startAddress());
        assertEquals(new Address(expectedEndAddress), range.endAddress());
    }

    @ParameterizedTest
    @DisplayName("Test of the failing resolveCellRange method")
    @NullSource
    @ValueSource(
            strings = {
                    "",
                    "A2:B3:C4"}
    )
    void resolveCellRangeFailTest(String range) {
        assertThrows(FormatException.class, () -> Cell.resolveCellRange(range));
    }

    @ParameterizedTest
    @DisplayName("Test of the resolveColumn method")
    @CsvSource(
            {
                    "A, 0",
                    "c, 2",
                    "XFD, 16383"}
    )
    void resolveColumnTest(String address, int expectedColumn) {
        assertEquals(expectedColumn, Cell.resolveColumn(address));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing resolveColumn method")
    @NullSource
    @ValueSource(strings = "")
    void resolveColumnTest2(String address) {
        assertThrows(RangeException.class, () -> Cell.resolveColumn(address));
    }

    @ParameterizedTest
    @DisplayName("Test of the ResolveColumnAddress method")
    @CsvSource(
            {
                    "0, A",
                    "2, C",
                    "16383, XFD"
            }
    )
    public void resolveColumnAddressTest(int columnNumber, String expectedAddress) {
        String address = Cell.resolveColumnAddress(columnNumber);
        assertEquals(expectedAddress, address);
    }

    @Test()
    @DisplayName("Test of the failing ResolveColumnAddress method")
    public void resolveColumnAddressFailingTest() {
        Exception ex = assertThrows(RangeException.class, () -> Cell.resolveColumnAddress(-1));
        assertEquals(RangeException.class, ex.getClass());
        ex = assertThrows(RangeException.class, () -> Cell.resolveColumnAddress(16384));
        assertEquals(RangeException.class, ex.getClass());
    }

    @ParameterizedTest
    @DisplayName("Test of the validateColumnNumber method")
    @CsvSource(
            {
                    "-1, false",
                    "0, true",
                    "1, true",
                    "16382, true",
                    "16383, true",
                    "16384, false"
            }
    )
    public void validateColumnNumberTest(int column, boolean valid) {
        if (valid) {
            assertDoesNotThrow(() -> Cell.validateColumnNumber(column));
        } else {
            assertThrows(RangeException.class, () -> Cell.validateColumnNumber(column));
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the validateRowNumber method")
    @CsvSource(
            {
                    "-1, false",
                    "0, true",
                    "1, true",
                    "1048574, true",
                    "1048575, true",
                    "1048576, false"
            }
    )
    public void validateRowNumberTest(int row, boolean valid) {
        if (valid) {
            assertDoesNotThrow(() -> Cell.validateRowNumber(row));
        } else {
            assertThrows(RangeException.class, () -> Cell.validateRowNumber(row));
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the getAddressScope method")
    @CsvSource(
            {
                    "A1, SINGLE_ADDRESS",
                    "$A$1, SINGLE_ADDRESS",
                    "A1:B2, RANGE",
                    "$A$1:$C5, RANGE",
                    "A0, INVALID",
                    "ZZZZZZZZZZZZZZZZZ0, INVALID",
                    "A1:C0, INVALID",
                    "A1:ZZZZZZZZZZZZ0, INVALID",
                    "ZZZZZZZZZZ1:C1, INVALID",
                    "ZZZZZZZZZZZZZZ:ZZZZZZZZZZZZZ, INVALID",
                    ":Z5, INVALID",
                    "A2:, INVALID",
                    ":, INVALID"
            }
    )
    void addressScopeTest(String addressString, AddressScope expectedScope) {
        assertEquals(expectedScope, Cell.getAddressScope(addressString));
    }

    @ParameterizedTest
    @DisplayName("Test of the hashCode method of cells")
    @MethodSource("cellGetHashCodeData")
    void cellGetHashCodeTest(
            String address1, String address2, Object value1, Object value2,
            CellType type1, CellType type2, boolean expectedEquality
    ) {
        Cell cell1 = new Cell(value1, type1, address1);
        Cell cell2 = new Cell(value2, type2, address2);

        if (expectedEquality) {
            assertEquals(cell1.hashCode(), cell2.hashCode());
        } else {
            assertNotEquals(cell1.hashCode(), cell2.hashCode());
        }
    }

    private static void assertCellEquals(Object value1, Object value2, Object unequalValue, Address address) {
        Cell cell1 = new Cell(value1, CellType.DEFAULT, address);
        Cell cell2 = new Cell(value2, CellType.DEFAULT, address);
        Cell cell3 = new Cell(unequalValue, CellType.DEFAULT, address);

        assertEquals(cell1, cell2);
        assertNotEquals(cell1, cell3);
    }

    private static void assertCellRange(String expectedAddresses, List<Address> addresses) {
        List<Address> expected = Arrays.stream(expectedAddresses.split(",")).map(Address::new).toList();
        assertEquals(expected, addresses);
    }

    private static Stream<Arguments> cellConstructorData() {
        return Stream.of(
                Arguments.of("string", "string", CellType.STRING, CellType.STRING),
                Arguments.of(true, true, CellType.BOOL, CellType.BOOL),
                Arguments.of(false, false, CellType.BOOL, CellType.BOOL),
                Arguments.of(22, 22, CellType.NUMBER, CellType.NUMBER),
                Arguments.of(22.1f, 22.1f, CellType.NUMBER, CellType.NUMBER),
                Arguments.of("=B1", "=B1", CellType.FORMULA, CellType.FORMULA),
                Arguments.of("", "", CellType.DEFAULT, CellType.STRING),
                Arguments.of(null, null, CellType.DEFAULT, CellType.EMPTY),
                Arguments.of("", null, CellType.EMPTY, CellType.EMPTY),
                Arguments.of(11, null, CellType.EMPTY, CellType.EMPTY)
        );
    }

    private static Stream<Arguments> cellConstructorAddressStringData() {
        return Stream.of(
                Arguments.of("string", "string", CellType.STRING, CellType.STRING, "C$7", "C$7"),
                Arguments.of(true, true, CellType.BOOL, CellType.BOOL, "D100", "D100"),
                Arguments.of(false, false, CellType.BOOL, CellType.BOOL, "$A$2", "$A$2"),
                Arguments.of(22, 22, CellType.NUMBER, CellType.NUMBER, "$B5", "$B5"),
                Arguments.of(22.1f, 22.1f, CellType.NUMBER, CellType.NUMBER, "AA10", "AA10"),
                Arguments.of("=B1", "=B1", CellType.FORMULA, CellType.FORMULA, "$A$15", "$A$15"),
                Arguments.of("", "", CellType.DEFAULT, CellType.STRING, "r1", "R1"),
                Arguments.of(null, null, CellType.DEFAULT, CellType.EMPTY, "$ab$999", "$AB$999"),
                Arguments.of("", null, CellType.EMPTY, CellType.EMPTY, "c$90000", "C$90000"),
                Arguments.of(11, null, CellType.EMPTY, CellType.EMPTY, "a17", "A17")
        );
    }

    private static Stream<Arguments> cellConstructorCoordinatesData() {
        return Stream.of(
                Arguments.of("string", "string", CellType.STRING, CellType.STRING, 2, 6, "C7"),
                Arguments.of(true, true, CellType.BOOL, CellType.BOOL, 3, 99, "D100"),
                Arguments.of(false, false, CellType.BOOL, CellType.BOOL, 0, 1, "A2"),
                Arguments.of(22, 22, CellType.NUMBER, CellType.NUMBER, 1, 4, "B5"),
                Arguments.of(22.1f, 22.1f, CellType.NUMBER, CellType.NUMBER, 26, 9, "AA10"),
                Arguments.of("=B1", "=B1", CellType.FORMULA, CellType.FORMULA, 0, 14, "A15"),
                Arguments.of("", "", CellType.DEFAULT, CellType.STRING, 17, 0, "R1"),
                Arguments.of(null, null, CellType.DEFAULT, CellType.EMPTY, 27, 998, "AB999"),
                Arguments.of("", null, CellType.EMPTY, CellType.EMPTY, 2, 89999, "C90000"),
                Arguments.of(11, null, CellType.EMPTY, CellType.EMPTY, 0, 16, "A17")
        );
    }

    private static Stream<Arguments> setValueData() {
        return Stream.of(
                Arguments.of(0, CellType.NUMBER, "test", CellType.STRING),
                Arguments.of(true, CellType.BOOL, 1, CellType.NUMBER),
                Arguments.of(22.5f, CellType.NUMBER, 22, CellType.NUMBER),
                Arguments.of("True", CellType.STRING, true, CellType.BOOL),
                Arguments.of(null, CellType.EMPTY, 22, CellType.NUMBER),
                Arguments.of("test", CellType.STRING, null, CellType.EMPTY)
        );
    }

    private static Stream<Arguments> resolveCellTypeData() {
        return Stream.of(
                Arguments.of("string", CellType.NUMBER, CellType.STRING),
                Arguments.of(12, CellType.STRING, CellType.NUMBER),
                Arguments.of(-12.12d, CellType.STRING, CellType.NUMBER),
                Arguments.of(true, CellType.STRING, CellType.BOOL),
                Arguments.of(false, CellType.STRING, CellType.BOOL),
                Arguments.of("=A2", CellType.FORMULA, CellType.FORMULA),
                Arguments.of(null, CellType.STRING, CellType.EMPTY),
                Arguments.of("Actually not empty", CellType.EMPTY, CellType.EMPTY),
                Arguments.of("string", CellType.DEFAULT, CellType.STRING),
                Arguments.of(0, CellType.DEFAULT, CellType.NUMBER),
                Arguments.of(-12.12f, CellType.DEFAULT, CellType.NUMBER),
                Arguments.of(true, CellType.DEFAULT, CellType.BOOL),
                Arguments.of(false, CellType.DEFAULT, CellType.BOOL),
                Arguments.of("=A2", CellType.DEFAULT, CellType.STRING),
                Arguments.of("", CellType.DEFAULT, CellType.STRING),
                Arguments.of(null, CellType.DEFAULT, CellType.EMPTY)
        );
    }

    private static Stream<Arguments> cellGetHashCodeData() {
        return Stream.of(
                Arguments.of("A1", "A1", 23, 23, CellType.NUMBER, CellType.NUMBER, true),
                Arguments.of("C3", "C3", 42, 42, CellType.NUMBER, CellType.NUMBER, true),
                Arguments.of("D10", "D10", true, true, CellType.BOOL, CellType.BOOL, true),
                Arguments.of("E5", "E5", "3+4", "3+4", CellType.FORMULA, CellType.FORMULA, true),
                Arguments.of("F7", "F7", 1, 1, CellType.NUMBER, CellType.BOOL, false),
                Arguments.of("G8", "G8", "5+5", "5+5", CellType.FORMULA, CellType.NUMBER, false),
                Arguments.of("H4", "H4", 10, 11, CellType.NUMBER, CellType.NUMBER, false),
                Arguments.of("J12", "J12", false, true, CellType.BOOL, CellType.BOOL, false),
                Arguments.of("A1", "$A$1", 12, 12, CellType.NUMBER, CellType.NUMBER, false),
                Arguments.of("$B2", "B$2", 0.5, 0.5, CellType.NUMBER, CellType.NUMBER, false),
                Arguments.of("A1", "A2", 5, 5, CellType.NUMBER, CellType.NUMBER, false),
                Arguments.of("C10", "D10", true, true, CellType.BOOL, CellType.BOOL, false),
                Arguments.of("K1", "K1", "2024-01-01", "2024-01-01", CellType.DATE, CellType.DATE, true),
                Arguments.of("K2", "K2", "2024-01-01", "2024-01-02", CellType.DATE, CellType.DATE, false),
                Arguments.of("L1", "L1", "12:30:00", "12:30:00", CellType.TIME, CellType.TIME, true),
                Arguments.of("M1", "M1", null, null, CellType.EMPTY, CellType.EMPTY, true),
                Arguments.of("M2", "M2", null, 0, CellType.EMPTY, CellType.NUMBER, false),
                Arguments.of("N5", "N5", "SUM(A1:A3)", "SUM(A1:A3)", CellType.FORMULA, CellType.FORMULA, true),
                Arguments.of("N6", "N6", "5", 5, CellType.FORMULA, CellType.NUMBER, false)
        );
    }
}

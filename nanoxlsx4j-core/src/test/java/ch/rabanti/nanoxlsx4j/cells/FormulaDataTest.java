/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.cells;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNotSame;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.math.BigDecimal;
import java.time.Duration;
import java.util.Date;
import java.util.GregorianCalendar;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.CorePackageTestAccess;
import ch.rabanti.nanoxlsx4j.DefinedName;
import ch.rabanti.nanoxlsx4j.FormulaData;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;

public class FormulaDataTest {

    @Test
    @DisplayName("Test of the FormulaData default constructor")
    public void formulaDataConstructorTest() {
        FormulaData data = new FormulaData();

        assertEquals(FormulaData.FormulaType.NORMAL, data.getType());
        assertEquals(Cell.CellType.DEFAULT, data.getCachedValueType());
        assertNull(data.getCachedValue());
    }

    @ParameterizedTest
    @DisplayName("Test of cached value type inference in the FormulaData constructor")
    @CsvSource(
            {
                    "NULL, , DEFAULT",
                    "STRING, 0, STRING",
                    "CHAR, x, STRING",
                    "BOOLEAN, true, BOOL",
                    "BYTE, 1, NUMBER",
                    "BYTE, -1, NUMBER",
                    "SHORT, -2, NUMBER",
                    // Use Java types wide enough for the full C# ushort, uint and ulong ranges.
                    "INTEGER, 2, NUMBER",
                    "INTEGER, -3, NUMBER",
                    "LONG, 3, NUMBER",
                    "LONG, -4, NUMBER",
                    "BIG_DECIMAL, 4, NUMBER",
                    "FLOAT, 1.25, NUMBER",
                    "DOUBLE, 2.5, NUMBER"
            }
    )
    public void formulaDataConstructorTest2(String sourceType, String sourceValue, Cell.CellType expectedType) {
        Object givenCachedValue = parseCachedValue(sourceType, sourceValue);
        FormulaData data = new FormulaData("A1", givenCachedValue);

        assertEquals("A1", data.getExpression());
        assertEquals(givenCachedValue, data.getCachedValue());
        assertEquals(expectedType, data.getCachedValueType());
    }

    @Test
    @DisplayName("Test of special cached value type inference in the FormulaData constructor")
    public void formulaDataConstructorTest3() {
        assertEquals(Cell.CellType.NUMBER, new FormulaData("A1", new BigDecimal("1.25")).getCachedValueType());
        Date date = new GregorianCalendar(2026, 6, 30).getTime();
        assertEquals(Cell.CellType.DATE, new FormulaData("A1", date).getCachedValueType());
        assertEquals(Cell.CellType.TIME, new FormulaData("A1", Duration.ofHours(2)).getCachedValueType());
        assertEquals(
                Cell.CellType.ERROR,
                new FormulaData("A1", FormulaError.DIVISION_BY_ZERO).getCachedValueType()
        );
        assertEquals(Cell.CellType.STRING, new FormulaData("A1", new Object()).getCachedValueType());
    }

    @Test
    @DisplayName("Test that external workbook reference detection follows expression changes")
    public void externalReferenceExpressionChangeTest() {
        FormulaData data = new FormulaData("A1");
        assertFalse(data.hasExternalReferences());

        CorePackageTestAccess.setFormulaExpression(data, "[1]Sheet1!A1");
        assertTrue(data.hasExternalReferences());

        CorePackageTestAccess.setFormulaExpression(data, "Table1[Column]");
        assertFalse(data.hasExternalReferences());
    }

    @Test
    @DisplayName("Test that copying FormulaData preserves external workbook reference detection")
    public void externalReferenceCopyTest() {
        FormulaData data = new FormulaData("[1]Sheet1!A1");

        FormulaData copy = CorePackageTestAccess.copyFormulaData(data);

        assertTrue(copy.hasExternalReferences());
        assertEquals(data, copy);
    }

    @Test
    @DisplayName("Test of the FormulaData Copy function with cached value metadata")
    public void copyTest() {
        FormulaData data = new FormulaData("A1", "0");
        CorePackageTestAccess.setCachedValueType(data, Cell.CellType.NUMBER);
        CorePackageTestAccess.setFormulaRange(data, "A1:A2");
        data.setMasterCellAddress("A1");
        CorePackageTestAccess.setFormulaType(data, FormulaData.FormulaType.ARRAY);

        FormulaData copy = CorePackageTestAccess.copyFormulaData(data);

        assertNotSame(data, copy);
        assertEquals(data, copy);
        assertEquals(Cell.CellType.NUMBER, copy.getCachedValueType());
    }

    @Test
    @DisplayName("Test of FormulaData equality, comparison and hashing with cached value metadata")
    public void cachedValueTypeComparisonTest() {
        FormulaData number = new FormulaData("A1", "0");
        CorePackageTestAccess.setCachedValueType(number, Cell.CellType.NUMBER);
        FormulaData numberCopy = CorePackageTestAccess.copyFormulaData(number);
        FormulaData text = new FormulaData("A1", "0");
        CorePackageTestAccess.setCachedValueType(text, Cell.CellType.STRING);

        assertTrue(number.equals(numberCopy));
        assertEquals(0, number.compareTo(numberCopy));
        assertEquals(number.hashCode(), numberCopy.hashCode());
        assertFalse(number.equals(text));
        assertNotEquals(0, number.compareTo(text));
        assertNotEquals(number.hashCode(), text.hashCode());
    }

    @Test
    @DisplayName("Test of the FormulaData CompareTo method")
    public void compareToTest() {
        FormulaData data = createFormulaData();

        assertEquals(1, data.compareTo(null));
        assertEquals(0, data.compareTo(CorePackageTestAccess.copyFormulaData(data)));
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "B1", FormulaData.FormulaType.ARRAY,
                        "A1:A2", createDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.SHARED,
                        "A1:A2", createDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.ARRAY,
                        "A1:A3", createDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.ARRAY,
                        "A1:A2", createDefinedNameReference("OtherName"), null, Cell.CellType.NUMBER, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.ARRAY,
                        "A1:A2", createDefinedNameReference(), null, Cell.CellType.STRING, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.ARRAY,
                        "A1:A2", createDefinedNameReference(), 2, Cell.CellType.NUMBER, "A1"
                ))
        );
        assertNotEquals(
                0, data.compareTo(createFormulaData(
                        "A1", FormulaData.FormulaType.ARRAY,
                        "A1:A2", createDefinedNameReference(), null, Cell.CellType.NUMBER, "A2"
                ))
        );
    }

    @Test
    @DisplayName("Test of compareTo when one cached value is null")
    public void compareToNullCachedValueTest() {
        FormulaData withCache = new FormulaData("A1", "0");
        FormulaData withoutCache = new FormulaData("A1", "0");
        withoutCache.setCachedValue(null);

        assertEquals(-1, withoutCache.compareTo(withCache));
        assertEquals(1, withCache.compareTo(withoutCache));
    }

    @Test
    @DisplayName("Test of compareTo when cached values are not comparable")
    public void compareToNonComparableCachedValueTest() {
        FormulaData first = new FormulaData("A1", new Object());
        FormulaData second = new FormulaData("A1", new Object());

        assertThrows(ClassCastException.class, () -> first.compareTo(second));
    }

    @Test
    @DisplayName("Test of the strongly typed FormulaData Equals method")
    public void equalsFormulaDataTest() {
        FormulaData data = createFormulaData();

        assertFalse(data.equals((FormulaData) null));
        assertTrue(data.equals(data));
        assertTrue(data.equals(CorePackageTestAccess.copyFormulaData(data)));
        assertFalse(data.equals(createFormulaData(
                "B1", FormulaData.FormulaType.ARRAY,
                "A1:A2", data.getDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.SHARED,
                "A1:A2", data.getDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY,
                "A1:A3", data.getDefinedNameReference(), null, Cell.CellType.NUMBER, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY,
                "A1:A2", createDefinedNameReference("OtherName"), null, Cell.CellType.NUMBER, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY,
                "A1:A2", data.getDefinedNameReference(), 2, Cell.CellType.NUMBER, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY,
                "A1:A2", data.getDefinedNameReference(), null, Cell.CellType.STRING, "A1"
        )));
        assertFalse(data.equals(createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY,
                "A1:A2", data.getDefinedNameReference(), null, Cell.CellType.NUMBER, "A2"
        )));
    }

    @Test
    @DisplayName("Test of the object FormulaData Equals method")
    public void equalsObjectTest() {
        FormulaData data = createFormulaData();

        assertTrue(data.equals((Object) CorePackageTestAccess.copyFormulaData(data)));
        assertFalse(data.equals((Object) null));
        assertFalse(data.equals("Wrong type"));
    }

    @Test
    @DisplayName("Test of the FormulaData GetHashCode method")
    public void getHashCodeTest() {
        FormulaData data = createFormulaData();
        FormulaData copy = CorePackageTestAccess.copyFormulaData(data);
        FormulaData empty = new FormulaData();

        assertEquals(data.hashCode(), copy.hashCode());
        assertNotEquals(data.hashCode(), empty.hashCode());
        assertEquals(empty.hashCode(), new FormulaData().hashCode());
    }

    private static Object parseCachedValue(String sourceType, String value) {
        return switch (sourceType) {
            case "NULL" -> null;
            case "STRING" -> value;
            case "CHAR" -> value.charAt(0);
            case "BOOLEAN" -> Boolean.valueOf(value);
            case "BYTE" -> Byte.valueOf(value);
            case "SHORT" -> Short.valueOf(value);
            case "INTEGER" -> Integer.valueOf(value);
            case "LONG" -> Long.valueOf(value);
            case "BIG_DECIMAL" -> new BigDecimal(value);
            case "FLOAT" -> Float.valueOf(value);
            case "DOUBLE" -> Double.valueOf(value);
            default -> throw new IllegalArgumentException("Unknown cached value type: " + sourceType);
        };
    }

    private static FormulaData createFormulaData() {
        return createFormulaData(
                "A1", FormulaData.FormulaType.ARRAY, "A1:A2", createDefinedNameReference(), null,
                Cell.CellType.NUMBER, "A1"
        );
    }

    private static FormulaData createFormulaData(
            String expression,
            FormulaData.FormulaType type,
            String formulaRange,
            DefinedName definedName,
            Object cachedValue,
            Cell.CellType cachedValueType,
            String masterCellAddress
    ) {
        FormulaData data = new FormulaData(expression, cachedValue != null ? cachedValue : 1);
        CorePackageTestAccess.setFormulaType(data, type);
        CorePackageTestAccess.setFormulaRange(data, formulaRange);
        data.setDefinedNameReference(definedName);
        CorePackageTestAccess.setCachedValueType(data, cachedValueType);
        data.setMasterCellAddress(masterCellAddress);
        return data;
    }

    private static DefinedName createDefinedNameReference() {
        return createDefinedNameReference("definedName1");
    }

    private static DefinedName createDefinedNameReference(String name) {
        Workbook workbook = new Workbook("Sheet1");
        return workbook.addDefinedNameConstant(name, 1);
    }
}

package ch.rabanti.nanoxlsx4j.workbooks;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotSame;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Column;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.exceptions.WorksheetException;
import ch.rabanti.nanoxlsx4j.styles.BasicStyles;
import ch.rabanti.nanoxlsx4j.styles.Style;

class CopyWorksheetTest {

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetIntoThis' function by name")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetIntoThisTest(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        workbook1.copyWorksheetIntoThis(givenSourceWsName, copyName, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook1, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetIntoThis' (name) function when with disabled sanitation on " +
                    "duplicate worksheets"
    )
    public void copyWorksheetIntoThisFailTest() {
        Workbook workbook1 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(
                WorksheetException.class, () -> workbook1.copyWorksheetIntoThis("worksheet2", "worksheet1", false));
    }

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetIntoThis' function by index")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetIntoThisTest2(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        workbook1.copyWorksheetIntoThis(1, copyName, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook1, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetIntoThis' (index) function when with disabled sanitation on " +
                    "duplicate worksheets"
    )
    public void copyWorksheetIntoThisFailTest2() {
        Workbook workbook1 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(WorksheetException.class, () -> workbook1.copyWorksheetIntoThis(1, "worksheet1", false));
    }

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetIntoThis' function by reference")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetIntoThisTest3(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        workbook1.copyWorksheetIntoThis(worksheet2, copyName, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook1, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetIntoThis' (reference) function when with disabled sanitation on " +
                    "duplicate worksheets"
    )
    public void copyWorksheetIntoThisFailTest3() {
        Workbook workbook1 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(WorksheetException.class, () -> workbook1.copyWorksheetIntoThis(worksheet2, "worksheet1", false));
    }

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetTo' function by name")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetToTest(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Workbook workbook2 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        workbook1.copyWorksheetTo(givenSourceWsName, copyName, workbook2, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook2, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetTo' (name) function when with disabled sanitation on duplicate " +
                    "worksheets"
    )
    public void copyWorksheetToFailTest() {
        Workbook workbook1 = new Workbook("worksheet1");
        Workbook workbook2 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(
                WorksheetException.class,
                () -> workbook1.copyWorksheetTo("worksheet2", "worksheet1", workbook2, false)
        );
    }

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetTo' function by index")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetToTest2(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Workbook workbook2 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        workbook1.copyWorksheetTo(1, copyName, workbook2, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook2, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetTo' (index) function when with disabled sanitation on duplicate " +
                    "worksheets"
    )
    public void copyWorksheetToFailTest2() {
        Workbook workbook1 = new Workbook("worksheet1");
        Workbook workbook2 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(WorksheetException.class, () -> workbook1.copyWorksheetTo(1, "worksheet1", workbook2, false));
    }

    @ParameterizedTest
    @DisplayName("Test of the 'copyWorksheetTo' function by reference")
    @CsvSource(
            {
                    "false, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, copy, copy",
                    "true, worksheet1, worksheet2, worksheet1, worksheet2"
            }
    )
    public void copyWorksheetToTest3(
            boolean sanitize, String givenWorksheetName1, String givenSourceWsName, String copyName,
            String expectedTargetWsName
    ) {
        Workbook workbook1 = new Workbook(givenWorksheetName1);
        Workbook workbook2 = new Workbook(givenWorksheetName1);
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName(givenSourceWsName);
        workbook1.addWorksheet(worksheet2);
        Workbook.copyWorksheetTo(worksheet2, copyName, workbook2, sanitize);
        assertCopy(workbook1, givenSourceWsName, workbook2, expectedTargetWsName);
    }

    @Test
    @DisplayName(
            "Test of the failing 'copyWorksheetTo' (reference) function when with disabled sanitation on " +
                    "duplicate worksheets"
    )
    public void copyWorksheetToFailTest4() {
        Workbook workbook1 = new Workbook("worksheet1");
        Workbook workbook2 = new Workbook("worksheet1");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        assertThrows(
                WorksheetException.class, () -> Workbook.copyWorksheetTo(worksheet2, "worksheet1", workbook2, false));
    }

    @Test
    @DisplayName("Test of the failing 'copyWorksheetTo' function when no Workbook was defined")
    public void copyWorksheetToFailTest5() {
        Workbook workbook1 = null;
        Worksheet worksheet2 = createWorksheet();
        assertThrows(WorksheetException.class, () -> Workbook.copyWorksheetTo(worksheet2, "copy", workbook1));
    }

    @Test
    @DisplayName("Test of the failing 'copyWorksheetTo' function when no worksheet was defined")
    public void copyWorksheetToFailTest6() {
        Workbook workbook1 = new Workbook("worksheet1");
        Worksheet worksheet2 = null;
        assertThrows(WorksheetException.class, () -> Workbook.copyWorksheetTo(worksheet2, "copy", workbook1));
    }

    @Test
    @DisplayName("Test of the 'copy' function within the Worksheet class")
    public void copyTest() {
        Worksheet worksheet = createWorksheet();
        Worksheet worksheet2 = worksheet.copy();
        assertWorksheetCopy(worksheet, worksheet2);
    }

    @ParameterizedTest(name = "{0}")
    @DisplayName("Worksheet copy overloads sanitize duplicate names by default")
    @CsvSource(
            {
                    "into this workbook by name, false, worksheet3",
                    "into this workbook by index, false, worksheet3",
                    "into this workbook by reference, false, worksheet3",
                    "to another workbook by name, true, worksheet2",
                    "to another workbook by index, true, worksheet2"
            }
    )
    void copyWorksheetWithDefaultSanitizationTest(String overload, boolean crossWorkbook, String expectedName) {
        Workbook sourceWorkbook = new Workbook("worksheet1");
        Worksheet source = createWorksheet();
        source.setSheetName("worksheet2");
        sourceWorkbook.addWorksheet(source);
        Workbook targetWorkbook = crossWorkbook ? new Workbook("worksheet1") : sourceWorkbook;
        Worksheet currentWorksheet = targetWorkbook.getCurrentWorksheet();

        Worksheet copy = switch (overload) {
            case "into this workbook by name" -> sourceWorkbook.copyWorksheetIntoThis("worksheet2", "worksheet1");
            case "into this workbook by index" -> sourceWorkbook.copyWorksheetIntoThis(1, "worksheet1");
            case "into this workbook by reference" -> sourceWorkbook.copyWorksheetIntoThis(source, "worksheet1");
            case "to another workbook by name" ->
                    sourceWorkbook.copyWorksheetTo("worksheet2", "worksheet1", targetWorkbook);
            case "to another workbook by index" -> sourceWorkbook.copyWorksheetTo(1, "worksheet1", targetWorkbook);
            default -> throw new IllegalArgumentException("Unknown worksheet copy overload: " + overload);
        };

        assertNotSame(source, copy);
        assertEquals(expectedName, copy.getSheetName());
        assertSame(copy, targetWorkbook.getWorksheet(expectedName));
        assertSame(currentWorksheet, targetWorkbook.getCurrentWorksheet());
        assertWorksheetCopy(source, copy);
    }

    private void assertCopy(Workbook sourceWorkbook, String sourceName, Workbook targetWorkbook, String targetName) {
        Worksheet w1 = sourceWorkbook.getWorksheet(sourceName);
        Worksheet w2 = targetWorkbook.getWorksheet(targetName);
        assertWorksheetCopy(w1, w2);
    }

    private void assertWorksheetCopy(Worksheet w1, Worksheet w2) {
        assertEquals(w1.getCells().size(), w2.getCells().size());
        for (String address : w1.getCells().keySet()) {
            Cell c1 = w1.getCells().get(address);
            Cell c2 = w2.getCells().get(address);
            assertEquals(c1.getCellAddress(), c2.getCellAddress());
            assertEquals(c1.getValue(), c2.getValue());
            assertEquals(c1.getCellAddressType(), c2.getCellAddressType());
            assertStyle(c1.getCellStyle(), c2.getCellStyle());
            assertEquals(c1.getDataType(), c2.getDataType());
            if (c1.getDataType() == Cell.CellType.FORMULA) {
                assertEquals(c1.getFormula().getExpression(), c2.getFormula().getExpression());
            }
        }
        assertEquals(w1.getActivePane(), w2.getActivePane());
        assertStyle(w1.getActiveStyle(), w2.getActiveStyle());
        assertEquals(w1.getAutoFilterRange(), w2.getAutoFilterRange());

        assertEquals(w1.getColumns().size(), w2.getColumns().size());
        for (int column : w1.getColumns().keySet()) {
            Column c1 = w1.getColumns().get(column);
            Column c2 = w2.getColumns().get(column);
            assertEquals(c1.getColumnAddress(), c2.getColumnAddress());
            assertEquals(c1.hasAutoFilter(), c2.hasAutoFilter());
            assertEquals(c1.isHidden(), c2.isHidden());
            assertEquals(c1.getNumber(), c2.getNumber());
            assertEquals(c1.getWidth(), c2.getWidth());
        }
        assertEquals(w1.getCurrentCellDirection(), w2.getCurrentCellDirection());
        assertEquals(w1.getDefaultColumnWidth(), w2.getDefaultColumnWidth());
        assertEquals(w1.getDefaultRowHeight(), w2.getDefaultRowHeight());
        assertEquals(w1.getFreezeSplitPanes(), w2.getFreezeSplitPanes());
        assertEquals(w1.isHidden(), w2.isHidden());
        assertEquals(w1.getHiddenRows().size(), w2.getHiddenRows().size());
        for (int row : w1.getHiddenRows().keySet()) {
            assertEquals(w1.getHiddenRows().get(row), w2.getHiddenRows().get(row));
        }
        assertEquals(w1.getMergedCells().size(), w2.getMergedCells().size());
        for (String address : w1.getMergedCells().keySet()) {
            Range r1 = w1.getMergedCells().get(address);
            Range r2 = w2.getMergedCells().get(address);
            assertEquals(r1.startAddress(), r2.startAddress());
            assertEquals(r1.endAddress(), r2.endAddress());
        }
        assertEquals(w1.getPaneSplitAddress(), w2.getPaneSplitAddress());
        assertEquals(w1.getPaneSplitLeftWidth(), w2.getPaneSplitLeftWidth());
        assertEquals(w1.getPaneSplitTopHeight(), w2.getPaneSplitTopHeight());
        assertEquals(w1.getPaneSplitTopLeftCell(), w2.getPaneSplitTopLeftCell());
        assertEquals(w1.getRowHeights().size(), w2.getRowHeights().size());
        for (int row : w1.getRowHeights().keySet()) {
            assertEquals(w1.getRowHeights().get(row), w2.getRowHeights().get(row));
        }
        assertEquals(w1.getSelectedCells(), w2.getSelectedCells());
        assertEquals(w1.getSheetProtectionPassword(), w2.getSheetProtectionPassword());
        assertEquals(
                w1.getSheetProtectionPassword().getPasswordHash(), w2.getSheetProtectionPassword().getPasswordHash());
        assertEquals(w1.getSheetProtectionValues().size(), w2.getSheetProtectionValues().size());
        for (int i = 0; i < w1.getSheetProtectionValues().size(); i++) {
            assertEquals(w1.getSheetProtectionValues().get(i), w2.getSheetProtectionValues().get(i));
        }
        assertEquals(w1.getSheetProtection(), w2.getSheetProtection());
    }

    private void assertStyle(Style style1, Style style2) {
        if (style1 == null) {
            assertNull(style2);
        } else {
            assertEquals(style1.hashCode(), style2.hashCode());
        }
    }

    private Worksheet createWorksheet() {
        Worksheet w = new Worksheet();
        Style s1 = BasicStyles.getBoldItalic();
        Style s2 = BasicStyles.getBold().append(BasicStyles.getDateFormat());
        w.addCell("A1", "A1", s1);
        w.addCell(true, "B2");
        w.addCell(100, "C3", s2);
        w.addCell(2.23f, "D4");
        w.addCell(false, "D5");
        w.addCellFormula("=A2", "E5");
        w.setColumnWidth(2, 31.2f);
        w.setRowHeight(2, 50.6f);
        w.addHiddenColumn(1);
        w.addHiddenColumn(3);
        w.setColumnDefaultStyle(1, BasicStyles.font("Comic Sans", 42));
        w.addAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SORT);
        w.addAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.AUTO_FILTER);
        w.setSheetProtectionPassword("pwd");
        w.addHiddenRow(1);
        w.addHiddenRow(3);
        w.setCurrentCellDirection(Worksheet.CellDirection.DISABLED);
        w.setDefaultColumnWidth(55.5f);
        w.setDefaultRowHeight(45.3f);
        w.setHidden(true);
        w.mergeCells(new Range("D4:D5"));
        w.setActiveStyle(s2);
        w.setAutoFilter("B1:C2");
        w.setCurrentCellAddress("D5");
        w.addSelectedCells(new Range("C3:C3"));
        w.setSheetProtection(true);
        w.setSplit(3, 2, true, new Address("F4"), Worksheet.WorksheetPane.BOTTOM_RIGHT);
        return w;
    }
}

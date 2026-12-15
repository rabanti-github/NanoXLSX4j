package ch.rabanti.nanoxlsx4j.roundtrip.workbooks;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.styles.BasicStyles;
import ch.rabanti.nanoxlsx4j.styles.Style;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;

class CopyWorksheetTest {
    @Test
    @DisplayName("Test of the 'copyWorksheetTo' function for proper saving")
    void copyWorksheetSaveTest() throws IOException {
        Workbook workbook1 = new Workbook("worksheet1");
        Workbook workbook2 = new Workbook("worksheet1b");
        Worksheet worksheet2 = createWorksheet();
        worksheet2.setSheetName("worksheet2");
        workbook1.addWorksheet(worksheet2);
        Workbook.copyWorksheetTo(worksheet2, "copy", workbook2);
        Workbook newWorkbook = TestUtils.writeAndReadWorkbook(workbook2);
        assertEquals(workbook2.getWorksheets().size(), newWorkbook.getWorksheets().size());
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

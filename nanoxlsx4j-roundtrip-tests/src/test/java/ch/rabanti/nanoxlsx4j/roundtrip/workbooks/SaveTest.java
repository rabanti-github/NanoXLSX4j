package ch.rabanti.nanoxlsx4j.roundtrip.workbooks;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.enums.FormulaError;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class SaveTest {
    @ParameterizedTest
    @DisplayName("Test worksheet round-trip of typed error cells")
    @CsvSource(
            {
                    "NULL, #NULL!",
                    "DIVISION_BY_ZERO, #DIV/0!",
                    "VALUE, #VALUE!",
                    "REFERENCE, #REF!",
                    "NAME, #NAME?",
                    "NUMBER, #NUM!",
                    "NOT_AVAILABLE, #N/A",
                    "GETTING_DATA, #GETTING_DATA"
            }
    )
    void saveErrorCellTest(FormulaError error, String expectedValue) throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(new Cell(error, Cell.CellType.ERROR, "A1"), "A1");
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);

        String sheet = TestUtils.readZipEntry(stream.toByteArray(), "xl/worksheets/sheet1.xml");
        assertTrue(sheet.contains("t=\"e\""));
        assertTrue(sheet.contains("<v>" + expectedValue + "</v>"));

        Cell loadedCell = WorkbookReader.load(new ByteArrayInputStream(stream.toByteArray()))
                .getCurrentWorksheet().getCells().get("A1");
        assertEquals(Cell.CellType.ERROR, loadedCell.getDataType());
        assertEquals(error, loadedCell.getValue());
        assertNull(loadedCell.getFormula());
    }

    @Test
    @DisplayName("Test worksheet serialization compatibility of string-backed error cells")
    void saveStringErrorCellTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCell(new Cell("#REF!", Cell.CellType.ERROR, "A1"), "A1");
        workbook.getCurrentWorksheet().addCell(new Cell("unsupported", Cell.CellType.ERROR, "B1"), "B1");
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);

        String sheet = TestUtils.readZipEntry(stream.toByteArray(), "xl/worksheets/sheet1.xml");
        assertTrue(sheet.contains("r=\"A1\""));
        assertTrue(sheet.contains("t=\"e\""));
        assertTrue(sheet.contains("<v>#REF!</v>"));
        assertTrue(sheet.contains("<v>#NAME?</v>"));

        Workbook loadedWorkbook = WorkbookReader.load(new ByteArrayInputStream(stream.toByteArray()));
        Cell a1 = loadedWorkbook.getCurrentWorksheet().getCells().get("A1");
        Cell b1 = loadedWorkbook.getCurrentWorksheet().getCells().get("B1");
        assertEquals(FormulaError.REFERENCE, a1.getValue());
        assertEquals(FormulaError.NAME, b1.getValue());
        assertNull(a1.getFormula());
        assertNull(b1.getFormula());
    }

    @Test
    @DisplayName("Test worksheet serialization of string-backed formula time caches")
    void saveFormulaTimeCacheTest() throws IOException {
        Workbook workbook = new Workbook("worksheet1");
        workbook.getCurrentWorksheet().addCellFormula("B2", "B1");
        workbook.getCurrentWorksheet().getCells().get("B1").getFormula().setCachedValue("0.5");
        workbook.getCurrentWorksheet().getCells().get("B1").getFormula().setCachedValueType(Cell.CellType.TIME);

        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);
        String sheet = TestUtils.readZipEntry(stream.toByteArray(), "xl/worksheets/sheet1.xml");
        assertTrue(sheet.contains("r=\"B1\""));
        assertTrue(sheet.contains("t=\"normal\""));
        assertTrue(sheet.contains(">B2</f>"));
        assertTrue(sheet.contains("<v>0.5</v>"));
    }
}

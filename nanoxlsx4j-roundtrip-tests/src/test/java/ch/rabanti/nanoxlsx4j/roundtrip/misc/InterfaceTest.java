package ch.rabanti.nanoxlsx4j.roundtrip.misc;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.roundtrip.TestUtils;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PlainText;

class InterfaceTest {

    @Test
    @DisplayName("Test of the accurate handling of strings if a PlainText was passed as cell value")
    void invokePlainTextValueTest() throws IOException {
        Workbook workbook = new Workbook("worksheet");
        PlainText plainText = new PlainText("test1");
        workbook.getCurrentWorksheet().addCell(plainText, "A1");
        Workbook givenWorkbook = TestUtils.writeAndReadWorkbook(workbook);
        Cell cell = givenWorkbook.getCurrentWorksheet().getCells().get("A1");
        assertEquals(Cell.CellType.STRING, cell.getDataType());
        assertEquals("test1", cell.getValue());
    }
}

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertSame;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Workbook;

public class SharedStringWriterTest {

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        SharedStringWriter writer = new SharedStringWriter();
        Workbook workbook = new Workbook("sheet1");

        writer.setWorkbook(workbook);

        assertSame(workbook, writer.getWorkbook());
    }

}


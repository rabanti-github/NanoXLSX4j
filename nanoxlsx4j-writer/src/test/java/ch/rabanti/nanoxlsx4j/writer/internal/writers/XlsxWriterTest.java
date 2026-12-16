package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertSame;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Workbook;

class XlsxWriterTest {
    @Test
    @DisplayName("getSharedStringWriter returns the writer assigned through setSharedStringWriter")
    void sharedStringWriterGetSetTest() {
        XlsxWriter writer = new XlsxWriter(new Workbook("sheet1"));
        SharedStringWriter sharedStringWriter = new SharedStringWriter();

        writer.setSharedStringWriter(sharedStringWriter);

        assertSame(sharedStringWriter, writer.getSharedStringWriter());
    }
}

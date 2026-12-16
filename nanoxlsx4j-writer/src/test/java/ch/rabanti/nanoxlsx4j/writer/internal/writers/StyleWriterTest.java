package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertSame;

import java.nio.file.Path;
import java.util.zip.ZipFile;
import javax.xml.parsers.DocumentBuilderFactory;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.w3c.dom.Element;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.Color;

class StyleWriterTest {
    private static final String SPREADSHEET_NAMESPACE = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        StyleWriter writer = new StyleWriter();
        Workbook workbook = new Workbook("sheet1");

        writer.setWorkbook(workbook);

        assertSame(workbook, writer.getWorkbook());
    }

    @Test
    @DisplayName("The style writer omits undefined and automatic colors from the most recently used colors")
    void writeMruColorsSkipsUndefinedAndAutomaticColorsTest(@TempDir Path directory) throws Exception {
        Workbook workbook = new Workbook("sheet1");
        workbook.addMruColor(Color.createNone());
        workbook.addMruColor(Color.createAuto());
        workbook.addMruColor("FF123456");
        Path file = directory.resolve("mru-colors.xlsx");

        new XlsxWriter(workbook).save(file);

        try (ZipFile zip = new ZipFile(file.toFile())) {
            var entry = zip.getEntry("xl/styles.xml");
            assertNotNull(entry);
            try (var input = zip.getInputStream(entry)) {
                var styles = DocumentBuilderFactory.newDefaultNSInstance().newDocumentBuilder().parse(input);
                var mruColors = styles.getElementsByTagNameNS(SPREADSHEET_NAMESPACE, "mruColors");
                assertEquals(1, mruColors.getLength());
                var colors = ((Element) mruColors.item(0)).getElementsByTagNameNS(SPREADSHEET_NAMESPACE, "color");
                assertEquals(1, colors.getLength());
                assertEquals("FF123456", ((Element) colors.item(0)).getAttribute("rgb"));
            }
        }
    }
}

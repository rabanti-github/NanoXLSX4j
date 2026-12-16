package ch.rabanti.nanoxlsx4j.roundtrip;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.styles.Style;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

public final class TestUtils {
    private TestUtils() {
    }

    public static Workbook writeAndReadWorkbook(Workbook workbook) throws IOException {
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        WorkbookWriter.saveAsStream(workbook, stream, true);
        return WorkbookReader.load(new ByteArrayInputStream(stream.toByteArray()));
    }

    public static Cell saveAndReadStyledCell(Object value, Style style, String address) throws IOException {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(value, address, style);
        return writeAndReadWorkbook(workbook).getCurrentWorksheet().getCells().get(address);
    }

    public static String readZipEntry(byte[] archive, String name) throws IOException {
        try (ZipInputStream zip = new ZipInputStream(new ByteArrayInputStream(archive))) {
            for (ZipEntry entry; (entry = zip.getNextEntry()) != null; ) {
                if (name.equals(entry.getName())) {
                    return new String(zip.readAllBytes(), StandardCharsets.UTF_8);
                }
            }
        }
        throw new IOException("Missing ZIP entry " + name);
    }
}

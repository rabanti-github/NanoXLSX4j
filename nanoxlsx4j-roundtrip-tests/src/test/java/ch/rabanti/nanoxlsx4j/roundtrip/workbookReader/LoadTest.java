package ch.rabanti.nanoxlsx4j.roundtrip.workbookReader;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.writer.WorkbookWriter;

class LoadTest {
    @TempDir
    Path directory;

    @Test
    @DisplayName("Test of the load function with a file name")
    void loadTest1() throws IOException {
        Map<String, Object> data = createSampleData();
        Path name = createWorksheet("test1", data);
        Workbook workbook = WorkbookReader.load(name.toString());
        assertEquals("test1", workbook.getWorksheet(0).getSheetName());
        for (Map.Entry<String, Object> item : data.entrySet()) {
            Object value = workbook.getWorksheet(0).getCell(new Address(item.getKey())).getValue();
            if (item.getValue() instanceof Number expected) {
                assertEquals(expected.doubleValue(), ((Number) value).doubleValue(), 1e-6);
            } else {
                assertEquals(item.getValue(), value);
            }
        }
    }

    @Test
    @DisplayName("Test of the load function with a stream")
    void loadTest2() throws IOException {
        Map<String, Object> data = createSampleData();
        Path name = createWorksheet("test1", data);
        InputStream stream = Files.newInputStream(name);
        Workbook workbook = WorkbookReader.load(stream);
        assertEquals("test1", workbook.getWorksheet(0).getSheetName());
        for (Map.Entry<String, Object> item : data.entrySet()) {
            Object value = workbook.getWorksheet(0).getCell(new Address(item.getKey())).getValue();
            if (item.getValue() instanceof Number expected) {
                assertEquals(expected.doubleValue(), ((Number) value).doubleValue(), 1e-6);
            } else {
                assertEquals(item.getValue(), value);
            }
        }
    }

    @Test
    @DisplayName("Test of the loadAsync function with a file name")
    void loadAsyncFileTest() throws IOException {
        Map<String, Object> data = createSampleData();
        Path name = createWorksheet("test1", data);
        Workbook workbook = WorkbookReader.loadAsync(name.toString()).join();
        assertEquals("test1", workbook.getWorksheet(0).getSheetName());
        for (Map.Entry<String, Object> item : data.entrySet()) {
            Object value = workbook.getWorksheet(0).getCell(new Address(item.getKey())).getValue();
            if (item.getValue() instanceof Number expected) {
                assertEquals(expected.doubleValue(), ((Number) value).doubleValue(), 1e-6);
            } else {
                assertEquals(item.getValue(), value);
            }
        }
    }

    @Test
    @DisplayName("Test of the loadAsync function with a stream")
    void loadAsyncTestAsync() throws IOException {
        Map<String, Object> data = createSampleData();
        Path name = createWorksheet("test1", data);
        InputStream stream = Files.newInputStream(name);
        Workbook workbook = WorkbookReader.loadAsync(stream).join();
        assertEquals("test1", workbook.getWorksheet(0).getSheetName());
        for (Map.Entry<String, Object> item : data.entrySet()) {
            Object value = workbook.getWorksheet(0).getCell(new Address(item.getKey())).getValue();
            if (item.getValue() instanceof Number expected) {
                assertEquals(expected.doubleValue(), ((Number) value).doubleValue(), 1e-6);
            } else {
                assertEquals(item.getValue(), value);
            }
        }
    }

    private Path createWorksheet(String worksheetName, Map<String, Object> data) throws IOException {
        Path name = directory.resolve("sample.xlsx");
        Workbook workbook = new Workbook(worksheetName);
        for (Map.Entry<String, Object> cell : data.entrySet()) {
            workbook.getCurrentWorksheet().addCell(cell.getValue(), cell.getKey());
        }
        WorkbookWriter.saveAs(workbook, name);
        return name;
    }

    private static Map<String, Object> createSampleData() {
        return Map.of("A1", "test", "A2", 22, "A3", 11.1f);
    }
}

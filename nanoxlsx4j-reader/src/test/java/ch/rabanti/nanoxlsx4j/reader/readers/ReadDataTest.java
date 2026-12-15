package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.util.concurrent.CompletionException;

import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell;
import ch.rabanti.nanoxlsx4j.Range;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;

class ReadDataTest {
    @ParameterizedTest
    @DisplayName("Test of the reader functionality on invalid / unexpected values")
    @CsvSource(
            {
                    "A1, STRING, Test",
                    "B1, STRING, x",
                    "C1, NUMBER, -1.8538541667",
                    "D1, NUMBER, 2",
                    "E1, STRING, x",
                    "F1, STRING, 1",
                    // An unresolved shared string reference is returned as the string "1".
                    "G1, NUMBER, -1.5",
                    "H1, STRING, y",
                    "I1, BOOL, true",
                    "J1, BOOL, false",
                    "K1, STRING, z",
                    "L1, STRING, z",
                    "M1, STRING, a"
            }
    )
    void readInvalidDataTest(String cellAddress, Cell.CellType expectedType, String expectedValue) throws IOException {
        // A1 is a valid string.
        // B1 is declared numeric but contains a string.
        // C1 is declared as a date but contains a negative number.
        // D1 is declared as a boolean but contains 2.
        // E1 is declared as a boolean but contains "x".
        // F1 points to a missing shared string.
        // G1 is declared as a time but contains a negative number.
        // H1 has an unknown cell type, "z".
        // I1 is declared as a boolean and uses "true" in the XML instead of 1.
        // J1 is declared as a boolean and uses "FALSE" in the XML instead of 0.
        // K1 is declared as a date but contains "z".
        // L1 is declared as a time but contains "z".
        // M1 is declared as a shared string but contains the invalid index "a".
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("tampered.xlsx"));
        Cell cell = workbook.getWorksheet(0).getCells().get(cellAddress);
        assertEquals(expectedType, cell.getDataType());
        switch (expectedType) {
            case NUMBER -> assertEquals(
                    Double.parseDouble(expectedValue),
                    assertInstanceOf(Number.class, cell.getValue()).doubleValue(), 1e-7
            );
            case BOOL -> assertEquals(Boolean.valueOf(expectedValue), cell.getValue());
            default -> assertEquals(expectedValue, cell.getValue());
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the failing reader functionality on invalid XML content")
    @CsvSource(
            {
                    "invalid_workbook.xlsx",
                    "invalid_workbook_sheet-definition.xlsx",
                    "invalid_workbook_rels.xlsx",
                    "invalid_worksheet.xlsx",
                    "invalid_style.xlsx",
                    "invalid_metadata_app.xlsx",
                    "invalid_metadata_core.xlsx",
                    "invalid_shardStrings.xlsx",
                    "invalid_sharedStrings2.xlsx",
                    "invalid_relationship.xlsx",
                    "invalid_theme.xlsx",
                    "invalid_theme_system_color.xlsx",
                    "undefined_theme_system_color.xlsx",
                    "missing_worksheet.xlsx"
            }
    )
    void failingReadInvalidDataTest(String invalidFile) {
        // The fixtures contain malformed XML, missing attributes, or missing required parts.
        InputStream stream = ReaderFixtures.open(invalidFile);
        assertThrows(IOException.class, () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(stream));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing asynchronous reader functionality on invalid XML content")
    @CsvSource(
            {
                    "invalid_workbook.xlsx",
                    "invalid_workbook_sheet-definition.xlsx",
                    "invalid_workbook_rels.xlsx",
                    "invalid_worksheet.xlsx",
                    "invalid_style.xlsx",
                    "invalid_metadata_app.xlsx",
                    "invalid_metadata_core.xlsx",
                    "invalid_shardStrings.xlsx",
                    "invalid_sharedStrings2.xlsx",
                    "invalid_relationship.xlsx",
                    "invalid_theme.xlsx",
                    "invalid_theme_system_color.xlsx",
                    "undefined_theme_system_color.xlsx",
                    "empty_worksheet.xlsx",
                    "missing_worksheet.xlsx"
            }
    )
    void failingAsyncReadInvalidDataTest(String invalidFile) {
        // Check the returned future so a synchronous exception cannot satisfy this assertion.
        InputStream stream = ReaderFixtures.open(invalidFile);
        var read = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.loadAsync(stream);
        CompletionException exception = assertThrows(CompletionException.class, read::join);
        assertInstanceOf(UncheckedIOException.class, exception.getCause());
    }

    @Test
    @DisplayName("Test of the reader functionality on missing docProps documents (should not crash)")
    void readMissingDocPropsTest() throws IOException {
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("missing_docProps.xlsx"));
        assertEquals(1, workbook.getWorksheets().size());
        assertNotNull(workbook.getWorkbookMetadata());
    }

    @Test
    @DisplayName("Test of the workbook reader if the only workbook entry is a chart")
    void readChartSheetTest() throws IOException {
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("chartsheet.xlsx"));
        assertEquals(1, workbook.getWorksheets().size());
        assertTrue(workbook.getWorksheet(0).getCells().isEmpty());
    }

    @Test
    @DisplayName("Test of the workbook reader if the workbook contains worksheets chats and embedded charts")
    void readChartSheetTest2() throws IOException {
        // Sheet1 and Sheet3 contain data. Diagram1 is a chart sheet and has no cells.
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("chartsheet2.xlsx"));
        assertEquals(3, workbook.getWorksheets().size());
        assertFalse(workbook.getWorksheet("Sheet1").getCells().isEmpty());
        assertTrue(workbook.getWorksheet("Diagram1").getCells().isEmpty());
        assertFalse(workbook.getWorksheet("Sheet3").getCells().isEmpty());
    }

    @Test
    @DisplayName("Test of the reader functionality on an invalid stream")
    void readInvalidStreamTest() {
        InputStream nullStream = null;
        // Java rejects the null argument before reading the archive.
        assertThrows(NullPointerException.class, () -> ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(nullStream));
    }

    @Test
    @DisplayName("Test of the AutoFilter behavior when a worksheet is read on an address instead of a range")
    void autoFilterReadTest() throws IOException {
        // The file stores the AutoFilter as the single address A1 instead of the range A1:A1.
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("autofilter.xlsx"));
        assertEquals(new Range("A1:A1"), workbook.getWorksheet(0).getAutoFilterRange().orElseThrow());
    }

    @Test
    @DisplayName("Test of reading inline and shared strings from embedded resource")
    void readInlineAndSharedStringsTest() throws IOException {
        Workbook workbook = ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(ReaderFixtures.open("inline_shared_strings.xlsx"));
        Worksheet worksheet = workbook.getCurrentWorksheet();
        assertEquals(Cell.CellType.STRING, worksheet.getCells().get("A1").getDataType());
        assertEquals("InlineString", worksheet.getCells().get("A1").getValue());
        assertEquals(Cell.CellType.STRING, worksheet.getCells().get("B1").getDataType());
        assertEquals("SharedString", worksheet.getCells().get("B1").getValue());
    }
}

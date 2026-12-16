package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.time.Duration;
import java.util.ArrayList;
import java.util.List;
import java.util.Set;
import java.util.concurrent.atomic.AtomicBoolean;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Cell.CellType;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions.ColumnType;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions.GlobalType;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

class WorksheetReaderTest {
    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        WorksheetReader reader = new WorksheetReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        WorksheetReader reader = new WorksheetReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getCurrentWorksheetId returns the currentWorksheetId assigned through setCurrentWorksheetId")
    void currentWorksheetIdGetSetTest() {
        WorksheetReader reader = new WorksheetReader();
        reader.setCurrentWorksheetId(42);

        assertSame(42, reader.getCurrentWorksheetId());
    }

    @Test
    @DisplayName("getSharedStrings returns the sharedStrings assigned through setSharedStrings")
    void sharedStringsTest() {
        WorksheetReader reader = new WorksheetReader();
        List<String> sharedStrings = new ArrayList<>();
        sharedStrings.add("a");
        sharedStrings.add("b");

        reader.setSharedStrings(sharedStrings);

        assertSame(2, reader.getSharedStrings().size());
        assertEquals("a", reader.getSharedStrings().get(0));
        assertEquals("b", reader.getSharedStrings().get(1));
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        WorksheetReader reader = new WorksheetReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }

    @Test
    @DisplayName("The worksheet reader reports the index of a missing worksheet definition")
    void missingWorksheetDefinitionTest() {
        Workbook workbook = new Workbook(false);
        WorksheetReader reader = new WorksheetReader();
        reader.setCurrentWorksheetId(2);
        reader.init(new ByteArrayInputStream(worksheetXml("")), workbook, new ReaderOptions(), null);

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertEquals("No worksheet definition was found at index 2", failure.getCause().getMessage());
        assertTrue(workbook.getWorksheets().isEmpty());
    }

    @Test
    @DisplayName("The worksheet reader replays the complete XML for a standalone inline handler")
    void standaloneInlineHandlerReplayTest() {
        byte[] xml = worksheetXml("<sheetData><row><c r=\"A1\"><v>42</v></c></row></sheetData>");
        Workbook workbook = workbookWithWorksheetDefinition();
        WorksheetReader reader = new WorksheetReader();
        ReaderOptions options = new ReaderOptions();
        AtomicBoolean invoked = new AtomicBoolean();
        reader.init(
                new ByteArrayInputStream(xml), workbook, options, (input, result, queueId, settings, index) -> {
                    invoked.set(true);
                    assertArrayEquals(xml, assertDoesNotThrow(input::readAllBytes));
                    assertSame(workbook, result);
                    assertSame(options, settings);
                    assertEquals(PluginUUID.WORKSHEET_INLINE_READER, queueId);
                    assertEquals(0, index);
                    assertEquals(42, result.getCurrentWorksheet().getCells().get("A1").getValue());
                }
        );

        reader.execute();

        assertTrue(invoked.get());
    }

    @Test
    @DisplayName("The worksheet reader skips unrelated view entries and columns without a minimum")
    void worksheetViewsAndColumnsTest() {
        Worksheet sheet = readWorksheet(
                """
                        <sheetViews>
                          <ignored zoomScale="80"/>
                          <sheetView zoomScale="125"/>
                        </sheetViews>
                        <cols>
                          <ignored min="1" width="20"/>
                          <col max="2" width="30"/>
                          <col min="3" width="25" hidden="1"/>
                        </cols>
                        """, new ReaderOptions()
        );

        assertEquals(125, sheet.getZoomFactor());
        assertEquals(Set.of(2), sheet.getColumns().keySet());
        assertEquals(25.0f, sheet.getColumns().get(2).getWidth());
        assertTrue(sheet.getColumns().get(2).isHidden());
    }

    @Test
    @DisplayName("A formula string cell without a formula or value has an empty cached string")
    void emptyFormulaStringCellTest() {
        Worksheet sheet = readWorksheet(
                "<sheetData><row><c r=\"A1\" t=\"str\"/></row></sheetData>",
                new ReaderOptions()
        );

        var cell = sheet.getCells().get("A1");
        assertEquals(CellType.FORMULA, cell.getDataType());
        assertNull(cell.getFormula().getExpression());
        assertEquals(CellType.STRING, cell.getFormula().getCachedValueType());
        assertEquals("", cell.getFormula().getCachedValue());
    }

    @Test
    @DisplayName("An invalid date stays as text when the default date formats cannot parse it")
    void unrecognizedDateTest() {
        ReaderOptions options = new ReaderOptions();
        options.setDateTimeFormat(null);
        options.addEnforcedColumn("A", ColumnType.DATE);

        assertEquals("2025-02-29", readCell("inlineStr", "<is><t>2025-02-29</t></is>", options));
    }

    @ParameterizedTest
    @DisplayName("Day-only durations handle valid counts and values outside the supported range")
    @CsvSource(
            {
                    "2, 2",
                    "3000000,",
                    "9223372036854775808,"
            }
    )
    void dayOnlyDurationTest(String days, Integer expectedDays) {
        ReaderOptions options = new ReaderOptions();
        options.setTimeSpanFormat(null);
        options.addEnforcedColumn("A", ColumnType.TIME);

        Object expected = expectedDays == null ? days : Duration.ofDays(expectedDays);
        assertEquals(expected, readCell("inlineStr", "<is><t>" + days + "</t></is>", options));
    }

    @ParameterizedTest
    @DisplayName("Text stays unchanged when the default duration parser rejects it")
    @CsvSource(
            {
                    "not a duration",
                    "-01:02:03",
                    "24:00:00",
                    "00:60:00",
                    "00:00:60",
                    "3000000.00:00:00"
            }
    )
    void rejectedDurationTextTest(String text) {
        ReaderOptions options = new ReaderOptions();
        options.setTimeSpanFormat(null);
        options.addEnforcedColumn("A", ColumnType.TIME);

        assertEquals(text, readCell("inlineStr", "<is><t>" + text + "</t></is>", options));
    }

    @ParameterizedTest
    @DisplayName("Duration text uses ISO by default and supports optional custom format fields")
    @CsvSource(
            delimiter = '|',
            value = {
                    " | PT51H4M5S",
                    "'' | PT51H4M5S",
                    "[HH:]mm:ss[ d][ G] | 03:04:05 2"
            }
    )
    void durationTextTest(String pattern, String expected) {
        ReaderOptions options = new ReaderOptions();
        options.setTemporalLocale(null);
        options.setTimeSpanFormat(pattern);
        options.addEnforcedColumn("A", ColumnType.TIME);
        options.setGlobalEnforcingType(GlobalType.EVERYTHING_TO_STRING);

        assertEquals(expected, readCell("inlineStr", "<is><t>2.03:04:05</t></is>", options));
    }

    @ParameterizedTest
    @DisplayName("Floating-point text handles nonfinite and round-trip scientific values")
    @CsvSource(
            {
                    "1E309, Infinity",
                    "-1E309, -Infinity",
                    "4.9E-324, 5E-324",
                    "1.4E-45, 1E-45",
                    "1.2E-10, 1.2E-10",
                    "1.2, 1.2"
            }
    )
    void floatingPointTextTest(String value, String expected) {
        ReaderOptions options = new ReaderOptions();
        options.setGlobalEnforcingType(GlobalType.EVERYTHING_TO_STRING);

        assertEquals(expected, readCell("n", "<v>" + value + "</v>", options));
    }

    @Test
    @DisplayName("The worksheet reader reports an XML parsing error for a truncated column list")
    void truncatedWorksheetColumnsTest() {
        InputStream xml = ReaderXmlFixtures.truncatedXml(
                "worksheet", ReaderXmlFixtures.SPREADSHEET_NAMESPACE,
                "<cols><col min=\"1\"/>"
        );
        WorksheetReader reader = new WorksheetReader();
        reader.init(xml, workbookWithWorksheetDefinition(), new ReaderOptions(), null);

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertInstanceOf(XMLStreamException.class, failure.getCause().getCause());
    }

    @Test
    @DisplayName("nextChild returns false if the cursor runs out of events before the section closes")
    void nextChildCursorExhaustedTest() throws Exception {
        var nextChild = WorksheetReader.class.getDeclaredMethod("nextChild", XMLStreamReader.class, String.class);
        nextChild.setAccessible(true);
        // StAX throws on truncated XML, so simulate a cursor that reports exhaustion instead.
        XMLStreamReader cursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement("<cols><col/></cols>", "col");
        try {
            cursor.nextTag();
            cursor.nextTag();

            assertFalse((Boolean) nextChild.invoke(null, cursor, "cols"));
            assertTrue(cursor.isEndElement());
            assertEquals("col", cursor.getLocalName());
        } finally {
            cursor.close();
        }
    }

    private static Object readCell(String type, String content, ReaderOptions options) {
        Worksheet sheet = readWorksheet(
                "<sheetData><row><c r=\"A1\" t=\"%s\">%s</c></row></sheetData>".formatted(type, content), options);
        return sheet.getCells().get("A1").getValue();
    }

    private static Worksheet readWorksheet(String content, ReaderOptions options) {
        Workbook workbook = workbookWithWorksheetDefinition();
        WorksheetReader reader = new WorksheetReader();
        reader.init(new ByteArrayInputStream(worksheetXml(content)), workbook, options, null);
        reader.execute();
        return workbook.getCurrentWorksheet();
    }

    private static Workbook workbookWithWorksheetDefinition() {
        Workbook workbook = new Workbook(false);
        workbook.getAuxiliaryData().setData(
                PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY,
                0, new WorksheetDefinition(1, "sheet1", "rId1")
        );
        return workbook;
    }

    private static byte[] worksheetXml(String content) {
        return "<worksheet xmlns=\"%s\">%s</worksheet>".formatted(ReaderXmlFixtures.SPREADSHEET_NAMESPACE, content)
                .getBytes(StandardCharsets.UTF_8);
    }
}

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.StringReader;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.util.concurrent.atomic.AtomicBoolean;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.DefinedNameDefinition;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

class WorkbookReaderTest {

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        WorkbookReader reader = new WorkbookReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        WorkbookReader reader = new WorkbookReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        WorkbookReader reader = new WorkbookReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }

    @Test
    @DisplayName("Test of DefinedNameDefinition properties")
    void definedNamesDefinitionPropertiesTest() {
        // Hypothetical scenario (Is normally only created by a Reader plug-in)
        DefinedNameDefinition definition = new DefinedNameDefinition();
        definition.setName("Name");
        definition.setReference("1");
        definition.setLocalSheetId(2);
        definition.setComment("comment");
        assertEquals("Name", definition.getName());
        assertEquals("1", definition.getReference());
        assertEquals(2, definition.getLocalSheetId());
        assertEquals("comment", definition.getComment());
    }

    @Test
    @DisplayName("Test that FinalizingProcessor defers until all worksheets are available")
    void definedNamesFinalizingProcessorDeferredTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getAuxiliaryData().setData(
                PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY, 0,
                new WorksheetDefinition(1, "sheet1", "rId1")
        );
        workbook.getAuxiliaryData().setData(
                PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY, 1,
                new WorksheetDefinition(2, "sheet2", "rId2")
        );
        DefinedNameDefinition definition = new DefinedNameDefinition();
        definition.setName("Name");
        definition.setReference("1");
        workbook.getAuxiliaryData().setData(PluginUUID.WORKBOOK_READER, PluginUUID.DEFINED_NAME_ENTITY, 0, definition);

        AtomicBoolean invoked = new AtomicBoolean();
        FinalizingProcessor processor = new FinalizingProcessor();
        processor.init(
                workbook, null, (w, id, options, index) ->
                        invoked.set(PluginUUID.FINALIZING_INLINE_PROCESSOR.equals(id))
        );
        processor.execute();

        assertTrue(workbook.getDefinedNames().isEmpty());
        assertTrue(invoked.get());
        assertSame(workbook, processor.getWorkbook());
        assertNull(processor.getOptions());
        assertNotNull(processor.getInlinePluginHandler());
    }

    @Test
    @DisplayName("Test that FinalizingProcessor handles invalid local sheet IDs")
    void definedNamesFinalizingProcessorInvalidScopeTest() {
        Workbook workbook = new Workbook("sheet1");
        DefinedNameDefinition definition = new DefinedNameDefinition();
        definition.setName("Name");
        definition.setReference("1");
        definition.setLocalSheetId(99);
        workbook.getAuxiliaryData().setData(PluginUUID.WORKBOOK_READER, PluginUUID.DEFINED_NAME_ENTITY, 0, definition);
        FinalizingProcessor processor = new FinalizingProcessor();
        processor.init(workbook, null, null);
        processor.execute();

        assertNull(workbook.getDefinedName("Name", null).getLocalSheet());
    }

    @Test
    @DisplayName("Test that FinalizingProcessor skips formula cells consumed by an array")
    void definedNamesFinalizingProcessorOverlappingArrayTest() {
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCellFormula("RangeName", "D4");
        workbook.getCurrentWorksheet().addCellFormula("RangeName", "E4");
        DefinedNameDefinition definition = new DefinedNameDefinition();
        definition.setName("RangeName");
        definition.setReference("'sheet1'!$A$1:$B$1");
        workbook.getAuxiliaryData().setData(PluginUUID.WORKBOOK_READER, PluginUUID.DEFINED_NAME_ENTITY, 0, definition);
        FinalizingProcessor processor = new FinalizingProcessor();
        processor.init(workbook, null, null);
        processor.execute();

        assertEquals("D4", workbook.getCurrentWorksheet().getCells().get("E4").getFormula().getMasterCellAddress());
    }

    @Test
    @DisplayName("Test that readDefinedNameReference returns an empty string for a self-closing definedName element")
    void definedNamesReadReferenceSelfClosing() throws XMLStreamException {
        assertEquals("", readDefinedNameReference("<definedName name=\"X\"/>"));
    }

    @ParameterizedTest
    @DisplayName("Test that readDefinedNameReference returns supported text content")
    @CsvSource(
            delimiter = '|',
            value = {
                    "<definedName name=\"X\">sheet1!$A$1</definedName>|sheet1!$A$1",
                    "<definedName name=\"X\"><![CDATA[A&B]]></definedName>|A&B",
                    "<definedName name=\"X\" xml:space=\"preserve\">  </definedName>|'  '"
            }
    )
    void definedNamesReadReferenceTextContent(String xml, String expected) throws XMLStreamException {
        assertEquals(expected, readDefinedNameReference(xml));
    }

    @Test
    @DisplayName("The workbook reader skips unrelated events and records a sheet with no relationship ID")
    void workbookSectionsWithUnrelatedEventsTest() {
        String xml = """
                <workbook xmlns="%s">
                  <definedNames>
                    <!-- Defined names start below -->
                    <ignored/>
                    <definedName name="Example">sheet1!$A$1</definedName>
                  </definedNames>
                  <bookViews>
                    <!-- Workbook views start below -->
                    <ignored/>
                    <workbookView visibility="hidden" activeTab="0"/>
                  </bookViews>
                  <sheets>
                    <!-- Worksheets start below -->
                    <ignored/>
                    <sheet name="sheet1" sheetId="1"/>
                  </sheets>
                </workbook>
                """.formatted(ReaderXmlFixtures.SPREADSHEET_NAMESPACE);
        PluginLoader.initialize();
        Workbook workbook = new Workbook("sheet1");
        WorkbookReader reader = new WorkbookReader();
        reader.init(
                new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8)), workbook, new ReaderOptions(), null);

        reader.execute();

        var data = workbook.getAuxiliaryData();
        var definedNames = data.getDataList(
                PluginUUID.WORKBOOK_READER, PluginUUID.DEFINED_NAME_ENTITY, DefinedNameDefinition.class);
        assertEquals(1, definedNames.size());
        assertEquals("Example", definedNames.getFirst().getName());
        assertEquals("sheet1!$A$1", definedNames.getFirst().getReference());
        assertTrue(workbook.isHidden());
        assertEquals(0, data.getData(PluginUUID.WORKBOOK_READER, PluginUUID.SELECTED_WORKSHEET_ENTITY, Integer.class));
        var sheets = data.getDataList(
                PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY, WorksheetDefinition.class);
        assertEquals(1, sheets.size());
        assertEquals("sheet1", sheets.getFirst().getWorksheetName());
        assertEquals(1, sheets.getFirst().getSheetId());
        assertNull(sheets.getFirst().getRelId());
    }

    @ParameterizedTest(name = "{0}")
    @DisplayName("The workbook reader reports XML parsing errors for truncated sections")
    @CsvSource(
            delimiter = '|',
            value = {
                    "definedNames | <definedName name=\"Example\">sheet1!$A$1</definedName>",
                    "bookViews | <workbookView activeTab=\"0\"/>",
                    "sheets | <sheet name=\"sheet1\" sheetId=\"1\"/>"
            }
    )
    void truncatedWorkbookSectionTest(String section, String content) {
        PluginLoader.initialize();
        WorkbookReader reader = new WorkbookReader();
        var xml = ReaderXmlFixtures.truncatedXml(
                "workbook", ReaderXmlFixtures.SPREADSHEET_NAMESPACE,
                "<%s>%s".formatted(section, content)
        );
        reader.init(xml, new Workbook("sheet1"), new ReaderOptions(), null);

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertInstanceOf(XMLStreamException.class, failure.getCause().getCause());
    }

    @ParameterizedTest(name = "{0}")
    @DisplayName("Workbook section readers return when the cursor reports exhaustion")
    @CsvSource(
            {
                    "definedNames, readDefinedNamesInformation",
                    "bookViews, readViewInformation",
                    "sheets, readWorksheetInformation"
            }
    )
    void workbookSectionCursorExhaustedTest(String section, String methodName) throws Exception {
        var readSection = WorkbookReader.class.getDeclaredMethod(methodName, XMLStreamReader.class);
        readSection.setAccessible(true);
        // StAX throws on truncated XML, so simulate an exhausted cursor before the section closes.
        XMLStreamReader cursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement(
                "<%1$s><ignored/></%1$s>".formatted(section), "ignored");
        try {
            cursor.nextTag();
            readSection.invoke(new WorkbookReader(), cursor);

            assertTrue(cursor.isEndElement());
            assertEquals("ignored", cursor.getLocalName());
        } finally {
            cursor.close();
        }
    }

    private static String readDefinedNameReference(String xml) throws XMLStreamException {
        XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(new StringReader(xml));
        try {
            reader.nextTag();
            return WorkbookReader.readDefinedNameReference(reader);
        } finally {
            reader.close();
        }
    }
}

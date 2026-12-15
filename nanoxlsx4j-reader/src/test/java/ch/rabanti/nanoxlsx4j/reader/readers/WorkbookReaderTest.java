package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.StringReader;
import java.util.concurrent.atomic.AtomicBoolean;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.DefinedNameDefinition;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

class WorkbookReaderTest {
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

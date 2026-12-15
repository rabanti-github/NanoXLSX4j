package ch.rabanti.nanoxlsx4j.reader.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginInlineReader;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

@Isolated
public class InlineReaderPluginsTest extends ReaderPluginTestSupport {

    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for inline reader plug-ins")
    @CsvSource(
            {
                    "APP_METADATA, NanoXLSXv3",
                    "CORE_METADATA, UnitTest",
                    "INLINE_SHARED_STRING, TestValue",
                    "THEME, Theme1",
                    "STYLE, Papyrus",
                    "RELATIONSHIP, /xl/worksheets/sheet1.xml",
                    "SHARED_STRINGS, TestValue2",
                    "WORKBOOK, Worksheet01",
                    "WORKSHEET, 27"
            }
    )
    void inlineReaderPluginTest(ReaderCase testCase, String expectedReferenceValue) throws Exception {
        byte[] archive = createWorkbook(testCase, expectedReferenceValue);
        initialize(testCase.readerType);

        Workbook workbook = WorkbookReader.load(new ByteArrayInputStream(archive));
        assertNotNull(workbook);
        assertEquals(expectedReferenceValue, workbook.getWorksheet(0).getCells().get("A1").getValue());
        String singleValue = workbook.getAuxiliaryData().getData(testCase.queueUuid, 0, String.class);
        if (singleValue != null) {
            assertEquals(expectedReferenceValue, singleValue);
        } else {
            List<?> values = assertInstanceOf(List.class, workbook.getAuxiliaryData().getData(testCase.queueUuid, 1));
            assertTrue(values.contains(expectedReferenceValue), values.toString());
        }
    }

    @Test
    @DisplayName("Test that an inline core metadata reader can update the imported workbook")
    void metadataCoreInlineReaderTest() throws Exception {
        initialize(MetadataInline.class);
        try (InputStream stream = openFixture("inline_shared_strings.xlsx")) {
            Workbook workbook = WorkbookReader.load(stream);
            assertEquals("inline title", workbook.getWorkbookMetadata().getTitle());
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_METADATA_CORE_INLINE",
            queueUuid = PluginUUID.METADATA_CORE_INLINE_READER
    )
    public static class MetadataInline extends XmlInlineReader {
        private InputStream replayed;

        public MetadataInline() {
            super(PluginUUID.METADATA_CORE_INLINE_READER, "coreProperties", null, false);
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, Integer index) {
            super.init(stream, workbook, options, index);
            replayed = stream;
        }

        @Override
        public void execute() {
            try {
                String xml = new String(replayed.readAllBytes(), StandardCharsets.UTF_8);
                assertTrue(xml.contains("coreProperties"));
                getWorkbook().getWorkbookMetadata().setTitle("inline title");
            } catch (IOException exception) {
                throw new UncheckedIOException(exception);
            }
        }
    }

    private static byte[] createWorkbook(ReaderCase testCase, String expectedValue) throws IOException {
        // The C# test writes a workbook at runtime. Java's Reader tests reuse and tailor an existing XLSX fixture.
        Map<String, String> parts = readFixture("inline_shared_strings.xlsx");
        String worksheetPart = "xl/worksheets/sheet1.xml";
        String cellXml = "<c r=\"A1\" t=\"s\"><v>0</v></c>";
        if (testCase == ReaderCase.STYLE) {
            cellXml += "</row><row r=\"2\"><c r=\"A2\" s=\"3\" t=\"s\"><v>0</v></c>";
        }
        String worksheet = parts.get(worksheetPart);
        int dataStart = worksheet.indexOf("<sheetData>");
        int dataEnd = worksheet.indexOf("</sheetData>") + "</sheetData>".length();
        parts.put(
                worksheetPart, worksheet.substring(0, dataStart)
                        + "<sheetData><row r=\"1\">" + cellXml + "</row></sheetData>" + worksheet.substring(dataEnd)
        );
        parts.compute(
                "xl/sharedStrings.xml",
                (path, xml) -> xml.replace("<t>SharedString</t>", "<t>" + expectedValue + "</t>")
        );

        switch (testCase) {
            case APP_METADATA -> parts.compute(
                    "docProps/app.xml", (path, xml) ->
                            xml.replace(
                                    "<Application>NanoXLSX</Application>",
                                    "<Application>" + expectedValue + "</Application>"
                            )
            );
            case CORE_METADATA -> parts.compute(
                    "docProps/core.xml", (path, xml) ->
                            xml.replace(
                                    "</cp:coreProperties>",
                                    "<cp:category>" + expectedValue + "</cp:category></cp:coreProperties>"
                            )
            );
            case THEME -> addTheme(parts, expectedValue);
            case STYLE -> parts.compute(
                    "xl/styles.xml", (path, xml) ->
                            xml.replace(
                                            "<fonts x14ac:knownFonts=\"1\" count=\"1\">",
                                            "<fonts x14ac:knownFonts=\"1\" count=\"2\">"
                                    )
                                    .replace(
                                            "</fonts>",
                                            "<font><sz val=\"11\"/><name val=\"" + expectedValue + "\"/></font></fonts>"
                                    )
                                    .replace("<cellXfs count=\"3\">", "<cellXfs count=\"4\">")
                                    .replace(
                                            "</cellXfs>",
                                            "<xf numFmtId=\"0\" borderId=\"0\" fillId=\"0\" fontId=\"1\"/></cellXfs>"
                                    )
            );
            case WORKBOOK -> parts.compute(
                    "xl/workbook.xml", (path, xml) ->
                            xml.replace("name=\"Sheet1\"", "name=\"" + expectedValue + "\"")
            );
            case WORKSHEET -> parts.compute(
                    worksheetPart, (path, xml) ->
                            xml.replace("defaultRowHeight=\"15\"", "defaultRowHeight=\"" + expectedValue + "\"")
            );
            case INLINE_SHARED_STRING, RELATIONSHIP, SHARED_STRINGS -> {
            }
        }

        return writeArchive(parts);
    }

    private enum ReaderCase {
        // TODO Add further internal cases if the core functionaliity of readers is extended
        APP_METADATA(InlineAppMetadataReader.class, PluginUUID.METADATA_APP_INLINE_READER),
        CORE_METADATA(InlineCoreMetadataReader.class, PluginUUID.METADATA_CORE_INLINE_READER),
        INLINE_SHARED_STRING(InlineSharedStringReader.class, PluginUUID.SHARED_STRINGS_INLINE_READER),
        THEME(InlineThemeReader.class, PluginUUID.THEME_INLINE_READER),
        STYLE(InlineStyleReader.class, PluginUUID.STYLE_INLINE_READER),
        RELATIONSHIP(RelationshipReader.class, PluginUUID.RELATIONSHIP_INLINE_READER),
        SHARED_STRINGS(SharedStringsReader.class, PluginUUID.SHARED_STRINGS_INLINE_READER),
        WORKBOOK(WorkbookTestReader.class, PluginUUID.WORKBOOK_INLINE_READER),
        WORKSHEET(WorksheetReader.class, PluginUUID.WORKSHEET_INLINE_READER);

        private final Class<? extends PluginInlineReader> readerType;
        private final String queueUuid;

        ReaderCase(Class<? extends PluginInlineReader> readerType, String queueUuid) {
            this.readerType = readerType;
            this.queueUuid = queueUuid;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "MetadatAppReaderPlugIn1",
            queueUuid = PluginUUID.METADATA_APP_INLINE_READER
    )
    public static class InlineAppMetadataReader extends XmlInlineReader {
        public InlineAppMetadataReader() {
            super(PluginUUID.METADATA_APP_INLINE_READER, "Application", null, false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "MetadatCoreReaderPlugIn1",
            queueUuid = PluginUUID.METADATA_CORE_INLINE_READER
    )
    public static class InlineCoreMetadataReader extends XmlInlineReader {
        public InlineCoreMetadataReader() {
            super(PluginUUID.METADATA_CORE_INLINE_READER, "category", null, false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "SharedStringReaderPlugIn1",
            queueUuid = PluginUUID.SHARED_STRINGS_INLINE_READER
    )
    public static class InlineSharedStringReader extends XmlInlineReader {
        public InlineSharedStringReader() {
            super(PluginUUID.SHARED_STRINGS_INLINE_READER, "t", null, false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "ThemeReaderPlugIn1",
            queueUuid = PluginUUID.THEME_INLINE_READER
    )
    public static class InlineThemeReader extends XmlInlineReader {
        public InlineThemeReader() {
            super(PluginUUID.THEME_INLINE_READER, "theme", "name", false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "StyleReaderPlugIn1",
            queueUuid = PluginUUID.STYLE_INLINE_READER
    )
    public static class InlineStyleReader extends XmlInlineReader {
        public InlineStyleReader() {
            super(PluginUUID.STYLE_INLINE_READER, "name", "val", true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "RelationshipReaderPlugIn1",
            queueUuid = PluginUUID.RELATIONSHIP_INLINE_READER
    )
    public static class RelationshipReader extends XmlInlineReader {
        public RelationshipReader() {
            super(PluginUUID.RELATIONSHIP_INLINE_READER, "Relationship", "Target", true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "SharedStringsReaderPlugIn1",
            queueUuid = PluginUUID.SHARED_STRINGS_INLINE_READER
    )
    public static class SharedStringsReader extends XmlInlineReader {
        public SharedStringsReader() {
            super(PluginUUID.SHARED_STRINGS_INLINE_READER, "t", null, false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "WorkbookReaderPlugIn1",
            queueUuid = PluginUUID.WORKBOOK_INLINE_READER
    )
    public static class WorkbookTestReader extends XmlInlineReader {
        public WorkbookTestReader() {
            super(PluginUUID.WORKBOOK_INLINE_READER, "sheet", "name", false);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "WorksheetReaderPlugIn1",
            queueUuid = PluginUUID.WORKSHEET_INLINE_READER
    )
    public static class WorksheetReader extends XmlInlineReader {
        public WorksheetReader() {
            super(PluginUUID.WORKSHEET_INLINE_READER, "sheetFormatPr", "defaultRowHeight", false);
        }
    }

    private abstract static class XmlInlineReader implements PluginInlineReader {
        private final String queueUuid;
        private final String element;
        private final String attribute;
        private final boolean collectAll;
        private InputStream stream;
        private Workbook workbook;
        private InlineReaderHandler inlinePluginHandler;

        XmlInlineReader(String queueUuid, String element, String attribute, boolean collectAll) {
            this.queueUuid = queueUuid;
            this.element = element;
            this.attribute = attribute;
            this.collectAll = collectAll;
        }

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public InlineReaderHandler getInlinePluginHandler() {
            return inlinePluginHandler;
        }

        @Override
        public void setInlinePluginHandler(InlineReaderHandler inlinePluginHandler) {
            this.inlinePluginHandler = inlinePluginHandler;
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options readerOptions, Integer index) {
            this.stream = stream;
            setWorkbook(workbook);
        }

        @Override
        public void execute() {
            try {
                XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(stream);
                try {
                    List<String> values = new ArrayList<>();
                    while (reader.hasNext()) {
                        if (reader.next() == XMLStreamConstants.START_ELEMENT &&
                                element.equals(reader.getLocalName())) {
                            String value = attribute == null ? reader.getElementText() :
                                    reader.getAttributeValue(null, attribute);
                            values.add(value);
                            if (!collectAll) {
                                break;
                            }
                        }
                    }
                    if (collectAll) {
                        workbook.getAuxiliaryData().setData(queueUuid, 1, values, true);
                    } else if (!values.isEmpty()) {
                        workbook.getAuxiliaryData().setData(queueUuid, 0, values.getFirst(), true);
                    }
                } finally {
                    reader.close();
                }
            } catch (XMLStreamException exception) {
                throw new AssertionError("Could not read inline " + element + " from its workbook part", exception);
            }
        }
    }
}

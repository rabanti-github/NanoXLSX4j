package ch.rabanti.nanoxlsx4j.writer.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import javax.xml.stream.XMLStreamException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.exceptions.PluginLoadingException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.internal.interfaces.SortableMap;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.SharedStringWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WorksheetWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.themes.Theme;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.writer.internal.writers.MetadataCoreWriterFixture;

@Isolated
public class ReplacingWriterPluginsTest extends WriterPluginTestSupport {
    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for replacing writer plug-ins")
    @CsvSource(
            {
                    "ReplaceAppMetadataWriter, docProps/app.xml, replacing_app_metadata",
                    "ReplaceCoreMetadataWriter, docProps/core.xml, replacing_core_metadata",
                    "ReplaceStyleWriter, xl/styles.xml, replacing_style",
                    "ReplaceThemeWriter, xl/theme/theme1.xml, replacing_theme",
                    "ReplaceSharedStringWriter, xl/sharedStrings.xml, replacing_shared_strings",
                    "ReplaceWorksheetWriter, xl/worksheets/sheet1.xml, replacing_worksheet",
                    "ReplaceWorkbookWriter, xl/workbook.xml, replacing_workbook"
            }
    )
    void replacingWriterPluginTest(
            String writerTypeName, String expectedPath, String expectedReferenceValue)
            throws Exception {
        var writerType = nestedPluginType(writerTypeName, PluginWriter.class);
        initialize(writerType);
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(expectedReferenceValue, "A1");

        var entries = readZipEntries(saveWorkbook(workbook));

        assertZipEntry(entries, expectedPath, "<test>" + expectedReferenceValue + "</test>");
    }

    @Test
    @DisplayName("A replacement core metadata writer updates the title saved in the workbook")
    void metadataCoreWriterReplacementTest() throws Exception {
        initialize(ReplaceCoreMetadataTitleWriter.class);
        Workbook workbook = new Workbook("test");
        workbook.getWorkbookMetadata().setTitle("original title");

        var entries = readZipEntries(saveWorkbook(workbook));

        assertZipEntry(entries, "docProps/core.xml", "replacement title");
        assertFalse(entries.get("docProps/core.xml").contains("original title"));
    }

    @ParameterizedTest
    @DisplayName("Invalid writer plug-ins fail with a diagnostic for the affected part")
    @CsvSource(
            {
                    "WorksheetWriterWithoutWorksheetContract, Worksheet writer plug-in does not implement " +
                            "WorksheetWriter",
                    "NullStyleWriter, A writer plug-in returned no XML element for package part xl/styles.xml",
                    "AddWorksheetAfterRegistration, No package part was registered for worksheet index 1",
                    "AddThemeAfterRegistration, Package part was not registered: /xl/theme/theme1.xml"
            }
    )
    void invalidWriterPluginTest(String pluginType, String expectedMessage) throws Exception {
        initialize(nestedPluginType(pluginType, PluginWriter.class));
        Workbook workbook = new Workbook("sheet1");
        workbook.setWorkbookTheme(null);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(workbook));

        assertTrue(exception.getMessage().contains(expectedMessage), exception::getMessage);
    }

    @Test
    @DisplayName("A style writer replacement must implement PluginWriter")
    void incompatibleStyleWriterReplacementTest() throws Exception {
        initialize(IncompatibleStyleWriter.class);

        IOException failure = assertThrows(IOException.class, () -> saveWorkbook(new Workbook("sheet1")));

        PluginLoadingException cause = assertInstanceOf(PluginLoadingException.class, failure.getCause());
        assertEquals(
                "Plug-in " + IncompatibleStyleWriter.class.getName()
                        + " registered for " + PluginUUID.STYLE_WRITER + " does not implement " +
                        PluginWriter.class.getName(),
                cause.getMessage()
        );
    }

    @Test
    @DisplayName("An XML serialization error from a replacement writer is preserved as the cause")
    void replacementWriterXmlSerializationFailureTest() throws Exception {
        initialize(UnserializableStyleWriter.class);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook("sheet1")));

        assertTrue(exception.getMessage().contains("Could not serialize an XLSX XML part"), exception::getMessage);
        assertInstanceOf(XMLStreamException.class, exception.getCause().getCause());
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_WRITER)
    public static class IncompatibleStyleWriter implements PluginProvider {
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.WORKSHEET_WRITER)
    public static class WorksheetWriterWithoutWorksheetContract extends ReplaceStyleWriter {
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_WRITER)
    public static class NullStyleWriter extends ReplaceStyleWriter {
        @Override
        public XmlElement getProperties() {
            return null;
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_WRITER)
    public static class UnserializableStyleWriter extends ReplaceStyleWriter {
        @Override
        public XmlElement getProperties() {
            return XmlElement.createElement(null);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_LATE_WORKSHEET",
            queueUuid = PluginUUID.WRITER_PREPENDING_QUEUE
    )
    public static class AddWorksheetAfterRegistration extends ReplaceStyleWriter {
        @Override
        public void execute() {
            getWorkbook().addWorksheet("added sheet");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_LATE_THEME",
            queueUuid = PluginUUID.WRITER_PREPENDING_QUEUE
    )
    public static class AddThemeAfterRegistration extends ReplaceStyleWriter {
        @Override
        public void execute() {
            getWorkbook().setWorkbookTheme(Theme.getDefaultTheme());
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_APP_WRITER)
    public static class ReplaceAppMetadataWriter implements PluginWriter {
        private String testValue = "test";
        private Workbook workbook;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_CORE_WRITER)
    public static class ReplaceCoreMetadataWriter implements PluginWriter {
        private String testValue = "test";
        private Workbook workbook;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_WRITER)
    public static class ReplaceStyleWriter implements PluginWriter {
        private String testValue = "test";
        private Workbook workbook;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.THEME_WRITER)
    public static class ReplaceThemeWriter implements PluginWriter {
        private String testValue = "test";
        private Workbook workbook;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.SHARED_STRINGS_WRITER)
    public static class ReplaceSharedStringWriter implements SharedStringWriter {
        private String testValue = "test";
        private Workbook workbook;
        private final TestSortedMap sharedStrings = new TestSortedMap();

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public SortableMap getSharedStrings() {
            return sharedStrings;
        }

        @Override
        public int getSharedStringsTotalCount() {
            return sharedStrings.size();
        }

        @Override
        public void setSharedStringsTotalCount(int count) {
            // The map keeps its own count for this test writer.
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.WORKSHEET_WRITER)
    public static class ReplaceWorksheetWriter implements PluginWriter, WorksheetWriter {
        private String testValue = "test";
        private Workbook workbook;
        private Worksheet currentWorksheet;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public Worksheet getCurrentWorksheet() {
            return currentWorksheet;
        }

        @Override
        public void setCurrentWorksheet(Worksheet worksheet) {
            currentWorksheet = worksheet;
        }

        @Override
        public void releaseXmlElement() {
            currentWorksheet = null;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.WORKBOOK_WRITER)
    public static class ReplaceWorkbookWriter implements PluginWriter {
        private String testValue = "test";
        private Workbook workbook;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public XmlElement getProperties() {
            XmlElement element = XmlElement.createElement("test");
            element.setInnerValue(testValue);
            return element;
        }

        @Override
        public void execute() {
            // The replacement XML is constructed in getProperties().
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    private static class TestSortedMap implements SortableMap {
        private final List<FormattableText> entries = new ArrayList<>();

        @Override
        public int size() {
            return entries.size();
        }

        @Override
        public String add(FormattableText text, String referenceIndex) {
            entries.add(text);
            return text.toString();
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_CORE_WRITER)
    public static class ReplaceCoreMetadataTitleWriter extends MetadataCoreWriterFixture {
        @Override
        public void execute() {
            getWorkbook().getWorkbookMetadata().setTitle("replacement title");
            super.execute();
        }
    }
}

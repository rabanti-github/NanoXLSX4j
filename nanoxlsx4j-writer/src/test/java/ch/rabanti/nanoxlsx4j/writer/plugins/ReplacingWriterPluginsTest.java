package ch.rabanti.nanoxlsx4j.writer.plugins;

import static org.junit.jupiter.api.Assertions.assertFalse;

import java.util.ArrayList;
import java.util.List;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.internal.interfaces.FormattableText;
import ch.rabanti.nanoxlsx4j.internal.interfaces.SortableMap;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.SharedStringWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WorksheetWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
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

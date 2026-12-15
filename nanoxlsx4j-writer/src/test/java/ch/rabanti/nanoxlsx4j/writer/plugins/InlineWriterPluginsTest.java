package ch.rabanti.nanoxlsx4j.writer.plugins;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginInlineWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;

@Isolated
public class InlineWriterPluginsTest extends WriterPluginTestSupport {
    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for inline writer plug-ins")
    @CsvSource(
            {
                    "InlineAppMetadataWriter, docProps/app.xml, inline_app_metadata",
                    "InlineCoreMetadataWriter, docProps/core.xml, inline_core_metadata",
                    "InlineStyleWriter, xl/styles.xml, replacing_style",
                    "InlineThemeWriter, xl/theme/theme1.xml, replacing_theme",
                    "InlineSharedStringWriter, xl/sharedStrings.xml, replacing_shared_strings",
                    "InlineWorksheetWriter, xl/worksheets/sheet1.xml, replacing_worksheet",
                    "InlineWorkbookWriter, xl/workbook.xml, replacing_workbook"
            }
    )
    void inlineWriterPluginTest(
            String writerTypeName, String expectedPath, String expectedReferenceValue)
            throws Exception {
        var writerType = nestedPluginType(writerTypeName, PluginInlineWriter.class);
        initialize(writerType);
        Workbook workbook = new Workbook("sheet1");
        workbook.getCurrentWorksheet().addCell(expectedReferenceValue, "A1");

        var entries = readZipEntries(saveWorkbook(workbook));

        // The shared strings part already contains A1's value before the inline writer runs.
        assertZipEntry(entries, expectedPath, "<test>" + expectedReferenceValue + "</test>");
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "MetadataAppWriterPlugIn1",
            queueUuid = PluginUUID.METADATA_APP_INLINE_WRITER
    )
    public static class InlineAppMetadataWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "MetadataCoreWriterPlugIn1",
            queueUuid = PluginUUID.METADATA_CORE_INLINE_WRITER
    )
    public static class InlineCoreMetadataWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "StyleWriterPlugIn1",
            queueUuid = PluginUUID.STYLE_INLINE_WRITER
    )
    public static class InlineStyleWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "ThemeWriterPlugIn1",
            queueUuid = PluginUUID.THEME_INLINE_WRITER
    )
    public static class InlineThemeWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "SharedStringeWriterPlugIn1",
            queueUuid = PluginUUID.SHARED_STRINGS_INLINE_WRITER
    )
    public static class InlineSharedStringWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "WorksheetWriterPlugIn1",
            queueUuid = PluginUUID.WORKSHEET_INLINE_WRITER
    )
    public static class InlineWorksheetWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "WorkbookWriterPlugIn1",
            queueUuid = PluginUUID.WORKBOOK_INLINE_WRITER
    )
    public static class InlineWorkbookWriter implements PluginInlineWriter {
        private String testValue = "test";
        private Workbook workbook;
        private XmlElement rootElement;
        private WriteContext writeContext;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public XmlElement getRootElement() {
            return rootElement;
        }

        @Override
        public void setRootElement(XmlElement rootElement) {
            this.rootElement = rootElement;
        }

        @Override
        public XmlElement getXmlElement() {
            return rootElement;
        }

        @Override
        public void execute() {
            rootElement.addChildElementWithValue("test", testValue);
        }

        @Override
        public void init(XmlElement rootElement, Workbook workbook, Integer index) {
            this.workbook = workbook;
            this.rootElement = rootElement;
            var worksheet = workbook.getWorksheets().getFirst();
            if (worksheet.hasCell(0, 0)) {
                testValue = worksheet.getCells().get("A1").getValue().toString();
            }
        }
    }
}

package ch.rabanti.nanoxlsx4j.reader.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.Map;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReadProcessorHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginPackageReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReadProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

@Isolated
public class ReaderPluginLoaderTest extends ReaderPluginTestSupport {
    private static final String APPENDING_PROCESSOR = "TEST_APPENDING_READ_PROCESSOR";
    private static final String FIRST = "TEST_READER_PLUGIN_1";
    private static final String SECOND = "TEST_READER_PLUGIN_2";
    private static final String NO_STREAM = "TEST_READER_PLUGIN_NO_STREAM";
    private static final String FIRST_ORDER = "TEST_READER_PLUGIN_ORDER_1";
    private static final String SECOND_ORDER = "TEST_READER_PLUGIN_ORDER_2";
    private static final String MISSING_STREAM = "TEST_READER_PLUGIN_MISSING_STREAM";
    private static final String EXISTING_STREAM = "TEST_READER_PLUGIN_EXISTING_STREAM";

    @Test
    @DisplayName("Test of the plug-in handling initializer (should not crash and return true)")
    void initializeTest() {
        assertTrue(PluginLoader.initialize());
    }

    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for the registration of a single reader package")
    @CsvSource(
            {
                    "true, TEST_READER_PLUGIN_1",
                    "false, TEST_READER_PLUGIN_NO_STREAM"}
    )
    void readerPackageRegistrationTest(boolean prepending, String pluginUuid) throws Exception {
        initialize(prepending ? TestReaderPackage.class : TestReaderPackageWithoutStream.class);

        Workbook workbook = loadTestWorkbook();
        assertEquals("executed", workbook.getAuxiliaryData().getData(pluginUuid, 0));
    }

    @Test
    @DisplayName("Test of the plug-in handling for the registration of multiple reader packages in a queue")
    void readerPackageRegistrationTest2() throws Exception {
        initialize(TestReaderPackage.class, TestReaderPackage2.class);

        Workbook workbook = loadTestWorkbook();
        assertEquals("executed", workbook.getAuxiliaryData().getData(FIRST, 0));
        assertEquals("executed", workbook.getAuxiliaryData().getData(SECOND, 0));
    }

    @Test
    @DisplayName("Test of the plug-in handling for reader queue execution order")
    void readerQueueExecutionOrderTest() throws Exception {
        initialize(TestReaderPackageOrder2.class, TestReaderPackageOrder1.class);

        Workbook workbook = loadTestWorkbook();
        assertEquals(1, workbook.getAuxiliaryData().getData(FIRST_ORDER, 0));
        assertEquals(2000, workbook.getAuxiliaryData().getData(SECOND_ORDER, 0));
        // The second plug-in records whether the first had already run on this workbook.
        assertEquals(true, workbook.getAuxiliaryData().getData(SECOND_ORDER, 1));
    }

    @Test
    @DisplayName("Test of reader plugin with non-existent stream entry")
    void readerPackageWithMissingStreamTest() throws Exception {
        initialize(TestReaderPackageNonExistentStream.class);

        Workbook workbook = loadTestWorkbook();
        // Plugin should be skipped if stream is not found
        assertNull(workbook.getAuxiliaryData().getData(MISSING_STREAM, 0));
    }

    @Test
    @DisplayName("Test of reader plugin with existing stream entry")
    void readerPackageWithExistingStreamTest() throws Exception {
        initialize(TestReaderPackageExistingStream.class);

        Workbook workbook = loadTestWorkbook();
        // Plugin should be executed with the stream content
        assertEquals("stream_processed", workbook.getAuxiliaryData().getData(EXISTING_STREAM, 0));
    }

    @Test
    @DisplayName("The appending queue runs read processors after worksheet data is read and skips unsupported types")
    void appendingReadProcessorTest() throws Exception {
        initialize(AppendingReadProcessor.class, UnsupportedQueuedReader.class);

        Workbook workbook = loadTestWorkbook();

        assertEquals("Test", workbook.getAuxiliaryData().getData(APPENDING_PROCESSOR, 0));
    }

    private static Workbook loadTestWorkbook() throws IOException {
        Map<String, String> parts = readFixture("inline_shared_strings.xlsx");
        parts.compute("xl/workbook.xml", (path, xml) -> xml.replace("name=\"Sheet1\"", "name=\"worksheet1\""));
        parts.put(
                "xl/worksheets/sheet1.xml", """
                        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                          <sheetData>
                            <row r="1"><c r="A1" t="inlineStr"><is><t>Test</t></is></c></row>
                            <row r="2"><c r="A2"><v>123</v></c></row>
                          </sheetData>
                        </worksheet>
                        """
        );
        return WorkbookReader.load(new ByteArrayInputStream(writeArchive(parts)));
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = FIRST,
            queueUuid = PluginUUID.READER_PREPENDING_QUEUE,
            order = 199
    )
    public static class TestReaderPackage extends PackageReader {
        public TestReaderPackage() {
            super(null, "executed");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = SECOND,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 200
    )
    public static class TestReaderPackage2 extends PackageReader {
        public TestReaderPackage2() {
            super(null, "executed");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = FIRST_ORDER,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 1
    )
    public static class TestReaderPackageOrder1 extends PackageReader {
        public TestReaderPackageOrder1() {
            super(null, null);
        }

        @Override
        public void execute() {
            getWorkbook().getAuxiliaryData().setData(FIRST_ORDER, 0, annotation().order(), true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = SECOND_ORDER,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 2000
    )
    public static class TestReaderPackageOrder2 extends PackageReader {
        public TestReaderPackageOrder2() {
            super(null, null);
        }

        @Override
        public void execute() {
            var data = getWorkbook().getAuxiliaryData();
            data.setData(SECOND_ORDER, 0, annotation().order(), true);
            data.setData(SECOND_ORDER, 1, data.getData(FIRST_ORDER, 0) != null, true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = NO_STREAM,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 1000
    )
    public static class TestReaderPackageWithoutStream extends PackageReader {
        public TestReaderPackageWithoutStream() {
            super(null, "executed");
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            assertNull(stream);
            super.init(stream, workbook, options, handler);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = MISSING_STREAM,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 100
    )
    public static class TestReaderPackageNonExistentStream extends PackageReader {
        public TestReaderPackageNonExistentStream() {
            super("xl/nonexistent/file.xml", "executed");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = EXISTING_STREAM,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE,
            order = 1
    )
    public static class TestReaderPackageExistingStream extends PackageReader {
        public TestReaderPackageExistingStream() {
            super("xl/workbook.xml", "stream_processed");
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            assertNotNull(stream);
            super.init(stream, workbook, options, handler);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = APPENDING_PROCESSOR,
            queueUuid = PluginUUID.READER_APPENDING_QUEUE
    )
    public static class AppendingReadProcessor implements PluginReadProcessor {
        private Workbook workbook;
        private Options options;
        private InlineReadProcessorHandler handler;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        @Override
        public Options getOptions() {
            return options;
        }

        @Override
        public void setOptions(Options options) {
            this.options = options;
        }

        @Override
        public InlineReadProcessorHandler getInlinePluginHandler() {
            return handler;
        }

        @Override
        public void setInlinePluginHandler(InlineReadProcessorHandler handler) {
            this.handler = handler;
        }

        @Override
        public void init(Workbook workbook, Options options, InlineReadProcessorHandler handler) {
            setWorkbook(workbook);
            setOptions(options);
            setInlinePluginHandler(handler);
        }

        @Override
        public void execute() {
            assertInstanceOf(ReaderOptions.class, getOptions());
            assertNotNull(getInlinePluginHandler());
            Workbook target = getWorkbook();
            var value = target.getWorksheet(0).getCells().get("A1").getValue();
            target.getAuxiliaryData().setData(APPENDING_PROCESSOR, 0, value, true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_UNSUPPORTED_QUEUED_READER",
            queueUuid = PluginUUID.READER_APPENDING_QUEUE
    )
    public static class UnsupportedQueuedReader implements PluginReader {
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
        public void execute() {
            throw new AssertionError("The appending queue should skip this reader type");
        }
    }

    private abstract static class PackageReader implements PluginPackageReader {
        private final String entryName;
        private final String result;
        private Workbook workbook;
        private Options options;
        private InlineReaderHandler inlinePluginHandler;

        PackageReader(String entryName, String result) {
            this.entryName = entryName;
            this.result = result;
        }

        @Override
        public String getStreamEntryName() {
            return entryName;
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
        public Options getOptions() {
            return options;
        }

        @Override
        public void setOptions(Options options) {
            this.options = options;
        }

        @Override
        public InlineReaderHandler getInlinePluginHandler() {
            return inlinePluginHandler;
        }

        @Override
        public void setInlinePluginHandler(InlineReaderHandler handler) {
            inlinePluginHandler = handler;
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            setWorkbook(workbook);
            setOptions(options);
            setInlinePluginHandler(handler);
        }

        @Override
        public void execute() {
            workbook.getAuxiliaryData().setData(annotation().pluginUuid(), 0, result, true);
        }

        NanoXlsxQueuePlugin annotation() {
            return getClass().getAnnotation(NanoXlsxQueuePlugin.class);
        }
    }
}

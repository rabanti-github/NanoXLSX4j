package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collection;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginInlineReadProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginInlineReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

@Isolated
class ReaderPluginHandlerTest {
    private static final String READER_QUEUE = PluginUUID.WORKSHEET_INLINE_READER;
    private static final String PROCESSOR_QUEUE = PluginUUID.FINALIZING_INLINE_PROCESSOR;
    private static final String XML = "<worksheet/>";
    private static final List<Invocation> INVOCATIONS = new ArrayList<>();

    private final Workbook workbook = new Workbook("sheet1");
    private final ReaderOptions options = new ReaderOptions();

    @BeforeEach
    void registerPlugins() throws ReflectiveOperationException {
        resetRegistry();
        INVOCATIONS.clear();
        getClass().getModule().addExports(getClass().getPackageName(), PluginLoader.class.getModule());
        var initialize = PluginLoader.class.getDeclaredMethod("initializePluginsForTesting", Collection.class);
        initialize.setAccessible(true);
        assertEquals(true, initialize.invoke(null, List.of(RecordingReader.class, RecordingProcessor.class)));
    }

    @AfterEach
    void resetRegistry() throws ReflectiveOperationException {
        var reset = PluginLoader.class.getDeclaredMethod("resetForTesting");
        reset.setAccessible(true);
        reset.invoke(null);
    }

    @Test
    @DisplayName("The inline reader queue skips a missing input stream")
    void missingInlineStreamTest() {
        ReaderPluginHandler.handleInlineQueuePlugins(null, workbook, READER_QUEUE, options, 2);

        assertTrue(INVOCATIONS.isEmpty());
    }

    @ParameterizedTest(name = "mark supported = {0}")
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("Each inline reader gets the complete XML from a rewindable or buffered stream")
    void inlineStreamReplayTest(boolean markSupported, @TempDir Path directory) throws IOException {
        Path file = Files.writeString(directory.resolve("worksheet.xml"), XML);
        try (
                InputStream input = markSupported ? new ByteArrayInputStream(XML.getBytes(StandardCharsets.UTF_8))
                        : Files.newInputStream(file)
        ) {
            assertEquals(markSupported, input.markSupported());
            if (markSupported) {
                assertEquals('<', input.read());
            }

            ReaderPluginHandler.handleInlineQueuePlugins(input, workbook, READER_QUEUE, options, 2);

            Invocation expected = new Invocation(workbook, options, 2, XML);
            assertEquals(List.of(expected, expected), INVOCATIONS);
            assertEquals(-1, input.read());
        }
    }

    @ParameterizedTest(name = "mark supported = {0}")
    @ValueSource(
            booleans = {
                    true,
                    false}
    )
    @DisplayName("The inline reader handler preserves stream reset and buffering failures")
    void inlineStreamFailureTest(boolean markSupported) {
        IOException failure = new IOException("Worksheet stream failed");
        InputStream input = new InputStream() {
            @Override
            public boolean markSupported() {
                return markSupported;
            }

            @Override
            public int read() throws IOException {
                throw failure;
            }

            @Override
            public void reset() throws IOException {
                throw failure;
            }
        };

        UncheckedIOException exception = assertThrows(
                UncheckedIOException.class,
                () -> ReaderPluginHandler.handleInlineQueuePlugins(input, workbook, READER_QUEUE, options, 2)
        );

        assertSame(failure, exception.getCause());
        assertTrue(INVOCATIONS.isEmpty());
    }

    @Test
    @DisplayName("The inline processor receives the workbook, options, and worksheet index before execution")
    void inlineProcessorTest() {
        ReaderPluginHandler.handleInlineQueueProcessorPlugins(workbook, PROCESSOR_QUEUE, options, 3);

        assertEquals(List.of(new Invocation(workbook, options, 3, null)), INVOCATIONS);
    }

    @Test
    @DisplayName("A ZIP replay failure reports the entry name and preserves the original I/O error")
    void entryReplayFailureTest(@TempDir Path directory) throws IOException {
        String entryName = "xl/worksheets/sheet1.xml";
        Path file = directory.resolve("worksheet.zip");
        try (ZipOutputStream output = new ZipOutputStream(Files.newOutputStream(file))) {
            output.putNextEntry(new ZipEntry(entryName));
            output.write(XML.getBytes(StandardCharsets.UTF_8));
        }

        IOException failure = new IOException("ZIP entry could not be opened");
        try (
                ZipFile archive = new ZipFile(file.toFile()) {
                    @Override
                    public InputStream getInputStream(ZipEntry entry) throws IOException {
                        throw failure;
                    }
                }
        ) {
            var replay = new ReaderPluginHandler.EntryReplay(archive, archive.getEntry(entryName));

            UncheckedIOException exception = assertThrows(
                    UncheckedIOException.class,
                    () -> replay.handle(null, workbook, READER_QUEUE, options, 2)
            );

            assertEquals("Could not replay ZIP entry " + entryName, exception.getMessage());
            assertSame(failure, exception.getCause());
            assertTrue(INVOCATIONS.isEmpty());
        }
    }

    private record Invocation(Workbook workbook, Options options, Integer index, String content) {
    }

    private abstract static class RecordingPlugin implements PluginReader {
        private Workbook workbook;
        private Options options;
        private Integer index;

        @Override
        public Workbook getWorkbook() {
            return workbook;
        }

        @Override
        public void setWorkbook(Workbook workbook) {
            this.workbook = workbook;
        }

        void initialize(Workbook workbook, Options options, Integer index) {
            setWorkbook(workbook);
            this.options = options;
            this.index = index;
        }

        void record(String content) {
            INVOCATIONS.add(new Invocation(getWorkbook(), options, index, content));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "reader-handler-test-first",
            queueUuid = READER_QUEUE,
            order = 1
    )
    @NanoXlsxQueuePlugin(
            pluginUuid = "reader-handler-test-second",
            queueUuid = READER_QUEUE,
            order = 2
    )
    public static class RecordingReader extends RecordingPlugin implements PluginInlineReader {
        private InputStream input;
        private InlineReaderHandler handler;

        @Override
        public InlineReaderHandler getInlinePluginHandler() {
            return handler;
        }

        @Override
        public void setInlinePluginHandler(InlineReaderHandler handler) {
            this.handler = handler;
        }

        @Override
        public void init(InputStream input, Workbook workbook, Options options, Integer index) {
            initialize(workbook, options, index);
            this.input = input;
        }

        @Override
        public void execute() {
            try {
                record(new String(input.readAllBytes(), StandardCharsets.UTF_8));
            } catch (IOException exception) {
                throw new UncheckedIOException(exception);
            }
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "reader-handler-test-processor",
            queueUuid = PROCESSOR_QUEUE
    )
    public static class RecordingProcessor extends RecordingPlugin implements PluginInlineReadProcessor {
        @Override
        public void init(Workbook workbook, Options options, Integer index) {
            initialize(workbook, options, index);
        }

        @Override
        public void execute() {
            record(null);
        }
    }
}

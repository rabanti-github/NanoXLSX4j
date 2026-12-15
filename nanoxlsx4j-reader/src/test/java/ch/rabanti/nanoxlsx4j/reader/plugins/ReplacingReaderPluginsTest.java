package ch.rabanti.nanoxlsx4j.reader.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.util.List;
import java.util.Map;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.w3c.dom.Element;
import ch.rabanti.nanoxlsx4j.LegacyPassword;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PasswordReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.SharedStringReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.WorksheetReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.WorkbookReader;
import ch.rabanti.nanoxlsx4j.reader.internal.readers.ReplacementReaderFixtures;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

@Isolated
public class ReplacingReaderPluginsTest extends ReaderPluginTestSupport {
    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for replacing reader plug-ins")
    @CsvSource(
            delimiter = '|',
            value = {
                    "APP_METADATA|xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"",
                    "CORE_METADATA|xmlns:cp=\"http://schemas.openxmlformats" +
                            ".org/package/2006/metadata/core-properties\"",
                    "THEME|xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"",
                    "STYLE|xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"",
                    "SHARED_STRINGS|xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"",
                    "RELATIONSHIP|xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"",
                    "WORKSHEET|xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"",
                    "WORKBOOK|xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
            }
    )
    void replacingReaderPluginTest(ReaderCase testCase, String expectedDocumentFragment) throws Exception {
        initialize(testCase.readerType);
        Workbook workbook = WorkbookReader.load(new ByteArrayInputStream(createTestWorkbook(null)));

        String xml = workbook.getAuxiliaryData().getData(testCase.readerUuid, 0, String.class);
        assertNotNull(xml);
        assertTrue(xml.contains(expectedDocumentFragment), xml);
        assertEquals("Test", workbook.getWorksheet(0).getCells().get("A1").getValue());
        if (testCase == ReaderCase.CORE_METADATA) {
            assertEquals("replacement title", workbook.getWorkbookMetadata().getTitle());
        }
    }

    @ParameterizedTest
    @DisplayName("Test of the plug-in handling for replacing password reader plug-ins")
    @CsvSource(
            {
                    "916A, false",
                    ", true"}
    )
    void replacingPasswordReaderPluginTest(String expectedHash, boolean expectedThrow) throws Exception {
        initialize(expectedThrow ? ReplacePasswordIncompatibleReader.class : ReplacePasswordReader.class);
        // The fixture stores the legacy hash produced by the reference password.
        byte[] archive = createTestWorkbook(LegacyPassword.generateLegacyPasswordHash("TestPassword"));
        if (expectedThrow) {
            assertThrows(
                    NotSupportedContentException.class, () -> WorkbookReader.load(new ByteArrayInputStream(archive)));
        } else {
            Workbook workbook = WorkbookReader.load(new ByteArrayInputStream(archive));
            assertEquals(expectedHash, workbook.getWorksheet(0).getSheetProtectionPassword().getPasswordHash());
        }
    }

    private static byte[] createTestWorkbook(String passwordHash) throws IOException {
        Map<String, String> parts = readFixture("inline_shared_strings.xlsx");
        addTheme(parts, "Theme1");
        parts.compute(
                "xl/worksheets/sheet1.xml", (path, xml) -> {
                    String worksheet = xml.replaceFirst(
                            "(?s)<c r=\"A1\" t=\"inlineStr\">.*?</c>",
                            "<c r=\"A1\" t=\"s\"><v>0</v></c>"
                    );
                    if (passwordHash != null) {
                        worksheet = worksheet.replace(
                                "</sheetData>",
                                "</sheetData><sheetProtection sheet=\"1\" password=\"" + passwordHash + "\"/>"
                        );
                    }
                    return worksheet;
                }
        );
        parts.compute(
                "xl/sharedStrings.xml", (path, xml) ->
                        xml.replace("<t>SharedString</t>", "<t>Test</t>").replace("count=\"1\"", "count=\"2\"")
        );
        return writeArchive(parts);
    }

    private enum ReaderCase {
        APP_METADATA(ReplaceMetadataAppReader.class, PluginUUID.METADATA_APP_READER),
        CORE_METADATA(ReplaceMetadataCoreReader.class, PluginUUID.METADATA_CORE_READER),
        THEME(ReplaceThemeReader.class, PluginUUID.THEME_READER),
        STYLE(ReplaceStyleReader.class, PluginUUID.STYLE_READER),
        SHARED_STRINGS(ReplaceSharedStringsReader.class, PluginUUID.SHARED_STRINGS_READER),
        RELATIONSHIP(ReplaceRelationshipReader.class, PluginUUID.RELATIONSHIP_READER),
        WORKSHEET(ReplaceWorksheetReader.class, PluginUUID.WORKSHEET_READER),
        WORKBOOK(ReplaceWorkbookReader.class, PluginUUID.WORKBOOK_READER);

        private final Class<? extends DocumentReader> readerType;
        private final String readerUuid;

        ReaderCase(Class<? extends DocumentReader> readerType, String readerUuid) {
            this.readerType = readerType;
            this.readerUuid = readerUuid;
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_APP_READER)
    public static class ReplaceMetadataAppReader extends RecordingReader<DocumentReader> {
        public ReplaceMetadataAppReader() {
            super(
                    PluginUUID.METADATA_APP_READER,
                    ReplacementReaderFixtures.documentReader(PluginUUID.METADATA_APP_READER)
            );
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_CORE_READER)
    public static class ReplaceMetadataCoreReader extends RecordingReader<DocumentReader> {
        public ReplaceMetadataCoreReader() {
            super(
                    PluginUUID.METADATA_CORE_READER,
                    ReplacementReaderFixtures.documentReader(PluginUUID.METADATA_CORE_READER)
            );
        }

        @Override
        public void execute() {
            super.execute();
            getWorkbook().getWorkbookMetadata().setTitle("replacement title");
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.THEME_READER)
    public static class ReplaceThemeReader extends RecordingReader<DocumentReader> {
        public ReplaceThemeReader() {
            super(PluginUUID.THEME_READER, ReplacementReaderFixtures.documentReader(PluginUUID.THEME_READER));
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.STYLE_READER)
    public static class ReplaceStyleReader extends RecordingReader<DocumentReader> {
        public ReplaceStyleReader() {
            super(PluginUUID.STYLE_READER, ReplacementReaderFixtures.documentReader(PluginUUID.STYLE_READER));
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.RELATIONSHIP_READER)
    public static class ReplaceRelationshipReader extends RecordingReader<DocumentReader> {
        public ReplaceRelationshipReader() {
            super(PluginUUID.RELATIONSHIP_READER, null);
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.WORKBOOK_READER)
    public static class ReplaceWorkbookReader extends RecordingReader<DocumentReader> {
        public ReplaceWorkbookReader() {
            super(PluginUUID.WORKBOOK_READER, ReplacementReaderFixtures.documentReader(PluginUUID.WORKBOOK_READER));
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.SHARED_STRINGS_READER)
    public static class ReplaceSharedStringsReader extends RecordingReader<SharedStringReader>
            implements SharedStringReader {
        public ReplaceSharedStringsReader() {
            super(PluginUUID.SHARED_STRINGS_READER, ReplacementReaderFixtures.sharedStringsReader());
        }

        @Override
        public List<String> getSharedStrings() {
            return delegate.getSharedStrings();
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.WORKSHEET_READER)
    public static class ReplaceWorksheetReader extends RecordingReader<WorksheetReader> implements WorksheetReader {
        public ReplaceWorksheetReader() {
            super(PluginUUID.WORKSHEET_READER, ReplacementReaderFixtures.worksheetReader());
        }

        @Override
        public int getCurrentWorksheetId() {
            return delegate.getCurrentWorksheetId();
        }

        @Override
        public void setCurrentWorksheetId(int id) {
            delegate.setCurrentWorksheetId(id);
        }

        @Override
        public List<String> getSharedStrings() {
            return delegate.getSharedStrings();
        }

        @Override
        public void setSharedStrings(List<String> sharedStrings) {
            delegate.setSharedStrings(sharedStrings);
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.PASSWORD_READER)
    public static class ReplacePasswordReader extends LegacyPassword implements PasswordReader {
        public ReplacePasswordReader() {
            super(LegacyPassword.PasswordType.WORKSHEET_PROTECTION);
        }

        @Override
        public void init(ch.rabanti.nanoxlsx4j.enums.PasswordType type, ReaderOptions options) {
            // The reference replacement only reads the legacy hash attribute.
        }

        @Override
        public void readXmlAttributes(Element element) {
            setPasswordHash(element.getAttribute("password"));
        }
    }

    @NanoXlsxPlugin(pluginUuid = PluginUUID.PASSWORD_READER)
    public static class ReplacePasswordIncompatibleReader extends ReplacePasswordReader {
        private final PasswordReader delegate = ReplacementReaderFixtures.passwordReader();

        @Override
        public void init(ch.rabanti.nanoxlsx4j.enums.PasswordType type, ReaderOptions options) {
            delegate.init(type, options);
        }

        @Override
        public void readXmlAttributes(Element element) {
            // Java detects unsupported algorithms while reading the attributes.
            element.setAttribute("algorithmName", "SHA-512");
            delegate.readXmlAttributes(element);
        }
    }

    private abstract static class RecordingReader<T extends DocumentReader> implements DocumentReader {
        protected final T delegate;
        private final String readerUuid;
        private Workbook workbook;
        private Options options;
        private InlineReaderHandler inlinePluginHandler;
        private byte[] content;

        RecordingReader(String readerUuid, T delegate) {
            this.readerUuid = readerUuid;
            this.delegate = delegate;
        }

        @Override
        public String getDocumentType() {
            return delegate == null ? null : delegate.getDocumentType();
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
            try {
                content = stream.readAllBytes();
            } catch (IOException exception) {
                throw new UncheckedIOException(exception);
            }
            if (delegate != null) {
                delegate.init(new ByteArrayInputStream(content), workbook, options, handler);
            }
        }

        @Override
        public void execute() {
            workbook.getAuxiliaryData().setData(readerUuid, 0, new String(content, StandardCharsets.UTF_8), true);
            // Java's discovery reader has already resolved relationships before the legacy hook runs.
            if (delegate != null) {
                delegate.execute();
            }
        }
    }
}

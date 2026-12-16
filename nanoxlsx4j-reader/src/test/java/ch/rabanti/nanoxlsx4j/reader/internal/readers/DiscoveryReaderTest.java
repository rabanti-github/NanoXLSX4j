package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNotSame;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Collection;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;
import ch.rabanti.nanoxlsx4j.Address;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipCatalog;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DiscoveryPackageReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginQueueReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginProvider;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

@Isolated
class DiscoveryReaderTest {
    private static final String NAMESPACE = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String TYPE = "http://example.test/relationships/type";
    private static final String REFERENCE_TYPE = "http://example.test/type";
    private static final String WORKBOOK_RELS = "xl/_rels/workbook.xml.rels";
    private static final String SHEET_1 = "xl/worksheets/sheet1.xml";
    private static final String CUSTOM_TYPE = "http://example.test/relationships/custom";

    @TempDir
    Path directory;

    @AfterEach
    void resetRegistry() throws ReflectiveOperationException {
        Method reset = PluginLoader.class.getDeclaredMethod("resetForTesting");
        reset.setAccessible(true);
        reset.invoke(null);
    }

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        DiscoveryReader reader = new DiscoveryReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        DiscoveryReader reader = new DiscoveryReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("Discovery reader registration uses the discovery UUID")
    void registrationTest() {
        NanoXlsxPlugin annotation = DiscoveryReader.class.getAnnotation(NanoXlsxPlugin.class);
        assertNotNull(annotation);
        assertEquals(PluginUUID.DISCOVERY_READER, annotation.pluginUuid());
    }

    @Test
    @DisplayName("Discovery reader can be replaced through the plugin loader")
    void replacementRegistrationTest() throws ReflectiveOperationException {
        initializePlugins(List.of(ReplacementDiscoveryReader.class));

        var reader = PluginLoader.getPlugin(
                PluginUUID.DISCOVERY_READER,
                ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DiscoveryReader.class, new DiscoveryReader()
        );

        assertInstanceOf(ReplacementDiscoveryReader.class, reader);
    }

    @Test
    @DisplayName("Discovery reader prepares temporary catalog and leaves archive open")
    void prepareCatalogTest() throws IOException {
        try (ZipFile archive = createArchive(Map.of("example.xml", "<example/>"))) {
            Workbook workbook = new Workbook("Sheet1");
            ReaderOptions options = new ReaderOptions();
            options.setEnforceStrictValidation(true);
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, options);
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            assertNotNull(catalog);
            assertTrue(catalog.isComplete());
            assertTrue(catalog.getRelationships().isEmpty());
            assertSame(workbook, reader.getWorkbook());
            assertSame(options, reader.getOptions());
            assertEquals(1, archive.size());
            try (var stream = archive.getInputStream(archive.getEntry("example.xml"))) {
                assertEquals('<', stream.read());
            }
            workbook.getAuxiliaryData().clearTemporaryData();
            assertNull(getCatalog(workbook));
        }
    }

    @Test
    @DisplayName("Discovery reader requires a ZIP archive")
    void archiveInitializationRequiredTest() {
        DiscoveryReader reader = new DiscoveryReader();
        UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
        assertEquals("The discovery reader was not initialized with a ZIP archive.", exception.getCause().getMessage());
    }

    @Test
    @DisplayName("Discovery reader requires a workbook")
    void workbookInitializationRequiredTest() throws IOException {
        try (ZipFile archive = createArchive(Map.of("example.xml", "<example/>"))) {
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, null, new ReaderOptions());
            UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
            assertEquals(
                    "The discovery reader was not initialized with a workbook.", exception.getCause().getMessage());
        }
    }

    @Test
    @DisplayName("Discovery reader scans all relationship parts and resolves OPC targets")
    void discoverRelationshipPartsTest() throws IOException {
        try (
                ZipFile archive = createArchive(Map.of(
                        "xl/worksheets/_rels/sheet1.xml.rels", relationshipsXml(
                                relationshipXml(
                                        "rIdDrawing", "http://example.test/relationships/drawing",
                                        "../drawings/drawing1.xml"
                                )),
                        "xl/drawings/_rels/drawing1.xml.rels", relationshipsXml(
                                relationshipXml(
                                        "rIdChart", "http://example.test/relationships/chart", "../charts/chart1.xml")),
                        "xl/externalLinks/_rels/externalLink1.xml.rels", relationshipsXml(
                                "<Relationship Id=\"rIdExternal\" Type=\"http://example.test/relationships/external\""
                                        + " Target=\"https://example.test/resource\" TargetMode=\"External\"/>"),
                        "_rels/.rels", relationshipsXml(
                                relationshipXml(
                                        "rIdWorkbook", new WorkbookReader().getDocumentType(), "/xl/workbook.xml")),
                        "xl/_rels/workbook.xml.rels", relationshipsXml(
                                relationshipXml(
                                        "rIdSheet", new WorksheetReader().getDocumentType(), "worksheets/sheet1.xml"),
                                relationshipXml(
                                        "rIdExternalLink", "http://example.test/relationships/externalLink",
                                        "externalLinks/externalLink1.xml"
                                )
                        )
                ))
        ) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, new ReaderOptions());
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            var relationships = catalog.getRelationships();
            assertEquals(6, relationships.size());
            assertEquals("_rels/.rels", relationships.get(0).relationshipPartPath());
            assertEquals("xl/_rels/workbook.xml.rels", relationships.get(1).relationshipPartPath());
            assertEquals("xl/drawings/_rels/drawing1.xml.rels", relationships.get(3).relationshipPartPath());
            assertEquals("xl/externalLinks/_rels/externalLink1.xml.rels", relationships.get(4).relationshipPartPath());
            assertEquals("xl/worksheets/_rels/sheet1.xml.rels", relationships.get(5).relationshipPartPath());
            assertEquals("", relationships.get(0).sourcePartPath());
            assertEquals("xl/workbook.xml", relationships.get(0).resolvedTargetPath());
            assertEquals("xl/worksheets/sheet1.xml", relationships.get(1).resolvedTargetPath());
            assertEquals("xl/externalLinks/externalLink1.xml", relationships.get(2).resolvedTargetPath());
            assertEquals("xl/charts/chart1.xml", relationships.get(3).resolvedTargetPath());
            assertEquals(RelationshipInfo.TargetMode.EXTERNAL, relationships.get(4).targetMode());
            assertEquals("https://example.test/resource", relationships.get(4).target());
            assertNull(relationships.get(4).resolvedTargetPath());
            assertEquals("xl/drawings/drawing1.xml", relationships.get(5).resolvedTargetPath());
            assertTrue(catalog.isComplete());
        }
    }

    @Test
    @DisplayName("Tolerant discovery skips invalid entries and retains the first duplicate")
    void tolerantValidationTest() throws IOException {
        String relationships = relationshipsXml(
                relationshipXml("rId1", TYPE, "first.xml"),
                relationshipXml("rId1", TYPE, "second.xml"),
                "<Relationship Id=\"rId2\" Type=\"http://example.test/relationships/type\" />"
        );
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", relationships))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, new ReaderOptions());
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            assertEquals(1, catalog.getRelationships().size());
            assertEquals("first.xml", catalog.getRelationships().getFirst().target());
            assertEquals(2, catalog.getOnlyIssues().size());
            assertFalse(catalog.isComplete());
        }
    }

    @Test
    @DisplayName("Tolerant discovery discards a malformed relationship part transactionally")
    void tolerantMalformedPartTest() throws IOException {
        String malformed = "<Relationships xmlns=\"" + NAMESPACE + "\">"
                + relationshipXml("rId1", TYPE, "retained-only-if-invalid.xml");
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", malformed))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, new ReaderOptions());
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            assertTrue(catalog.getRelationships().isEmpty());
            assertEquals(1, catalog.getOnlyIssues().size());
            assertFalse(catalog.isComplete());
        }
    }

    @Test
    @DisplayName("Strict discovery rejects a duplicate relationship identifier")
    void strictDuplicateTest() throws IOException {
        String relationships = relationshipsXml(
                relationshipXml("rId1", TYPE, "first.xml"),
                relationshipXml("rId1", TYPE, "second.xml")
        );
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", relationships))) {
            DiscoveryReader reader = new DiscoveryReader();
            ReaderOptions options = new ReaderOptions();
            options.setEnforceStrictValidation(true);
            reader.init(archive, new Workbook("Sheet1"), options);

            UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
            assertTrue(exception.getCause().getMessage().contains("duplicated"));
        }
    }

    @ParameterizedTest
    @DisplayName("Tolerant discovery skips every invalid relationship entry category")
    @InvalidRelationshipCases
    void tolerantInvalidEntryMatrixTest(String invalidRelationship, String expectedReason) throws IOException {
        String relationships = relationshipsXml(
                relationshipXml("rIdValid", REFERENCE_TYPE, "valid.xml"), invalidRelationship);
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", relationships))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, null); // no options = non-strict mode
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            assertEquals(1, catalog.getRelationships().size());
            assertEquals(1, catalog.getOnlyIssues().size());
            assertTrue(catalog.getOnlyIssues().getFirst().reason().contains(expectedReason));
            assertFalse(catalog.isComplete());
        }
    }

    @ParameterizedTest
    @DisplayName("Strict discovery rejects every invalid relationship entry category")
    @InvalidRelationshipCases
    void strictInvalidEntryMatrixTest(String invalidRelationship, String expectedReason) throws IOException {
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", relationshipsXml(invalidRelationship)))) {
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, new Workbook("Sheet1"), readerOptions(true));

            UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
            assertTrue(exception.getMessage().contains(expectedReason));
        }
    }

    @Test
    @DisplayName("Strict discovery rejects malformed relationship XML")
    void strictMalformedPartTest() throws IOException {
        String malformed = "<Relationships xmlns=\"" + NAMESPACE + "\">";
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", malformed))) {
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, new Workbook("Sheet1"), readerOptions(true));

            UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
            assertTrue(exception.getMessage().contains("_rels/.rels"));
            assertTrue(exception.getMessage().contains("could not be parsed"));
        }
    }

    @ParameterizedTest
    @DisplayName("Structurally invalid relationship parts follow strict or tolerant validation")
    @CsvSource(
            delimiter = '|',
            value = {
                    "<Invalid xmlns=\"" + NAMESPACE + "\" /> | invalid root element",
                    "<Relationships xmlns=\"" + NAMESPACE + "\"><Invalid /></Relationships> | invalid element"
            }
    )
    void invalidRelationshipPartStructureTest(String invalidXml, String expectedDetail) throws IOException {
        for (boolean isStrict : new boolean[]{
                false,
                true}) {
            try (ZipFile archive = createArchive(Map.of("_rels/.rels", invalidXml))) {
                Workbook workbook = new Workbook("Sheet1");
                DiscoveryReader reader = new DiscoveryReader();
                reader.init(archive, workbook, readerOptions(isStrict));

                if (isStrict) {
                    UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
                    assertTrue(exception.getMessage().contains("could not be parsed"));
                    assertTrue(exception.getCause().getCause().getMessage().contains(expectedDetail));
                } else {
                    reader.execute();
                    RelationshipCatalog catalog = getCatalog(workbook);
                    assertEquals(1, catalog.getOnlyIssues().size());
                    assertTrue(catalog.getOnlyIssues().getFirst().reason().contains("could not be parsed"));
                    assertTrue(catalog.getRelationships().isEmpty());
                }
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Duplicate relationship-part ZIP entries follow strict or tolerant validation")
    @CsvSource(
            {
                    "false",
                    "true"}
    )
    void duplicateRelationshipPartEntryTest(boolean isStrict) throws IOException {
        String relationships = relationshipsXml(relationshipXml("rId1", REFERENCE_TYPE, "part.xml"));
        Path path;
        try (ZipFile archive = createArchive(Map.of("_rels/.rels", relationships, "_rels/xrels", relationships))) {
            path = Path.of(archive.getName());
        }
        // ZipOutputStream rejects duplicate entries. Replace the equal-length name in both ZIP headers.
        String zip = Files.readString(path, StandardCharsets.ISO_8859_1);
        Files.writeString(path, zip.replace("_rels/xrels", "_rels/.rels"), StandardCharsets.ISO_8859_1);
        try (ZipFile archive = new ZipFile(path.toFile())) {
            assertEquals(List.of("_rels/.rels", "_rels/.rels"), archive.stream().map(ZipEntry::getName).toList());
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, readerOptions(isStrict));

            if (isStrict) {
                UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
                assertTrue(exception.getMessage().contains("duplicated"));
            } else {
                reader.execute();
                RelationshipCatalog catalog = getCatalog(workbook);
                assertEquals(1, catalog.getRelationships().size());
                assertEquals(1, catalog.getOnlyIssues().size());
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Discovery validates relationship-part paths according to validation mode")
    @CsvSource(
            {
                    "false",
                    "true"}
    )
    void invalidRelationshipPartPathTest(boolean isStrict) throws IOException {
        String relationships = relationshipsXml(relationshipXml("rId1", REFERENCE_TYPE, "part.xml"));
        try (ZipFile archive = createArchive(Map.of("_rels/bad name.rels", relationships))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, readerOptions(isStrict));

            if (isStrict) {
                UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
                assertTrue(exception.getMessage().contains("relationship-part path"));
            } else {
                reader.execute();
                RelationshipCatalog catalog = getCatalog(workbook);
                assertTrue(catalog.getRelationships().isEmpty());
                assertEquals(1, catalog.getOnlyIssues().size());
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Discovery rejects valid URI paths with an invalid OPC relationship-part layout")
    @ValueSource(
            strings = {
                    "xl//_rels/workbook.xml.rels",
                    "xl/./_rels/workbook.xml.rels",
                    "xl/../_rels/workbook.xml.rels",
                    "_rels/workbook.xml.rels",
                    "xl/_rels/nested/workbook.xml.rels",
                    "xl/_rels/workbook.xml.RELS"
            }
    )
    void invalidRelationshipPartLayoutTest(String relationshipPartPath) throws IOException {
        String relationships = relationshipsXml(relationshipXml("rId1", REFERENCE_TYPE, "part.xml"));
        String reason = "The ZIP entry path is not a valid OPC relationship-part path.";
        try (ZipFile archive = createArchive(Map.of(relationshipPartPath, relationships))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, readerOptions(false));
            reader.execute();

            RelationshipCatalog catalog = getCatalog(workbook);
            assertTrue(catalog.getRelationships().isEmpty());
            assertEquals(1, catalog.getOnlyIssues().size());
            assertEquals(relationshipPartPath, catalog.getOnlyIssues().getFirst().relationshipPartPath());
            assertEquals(reason, catalog.getOnlyIssues().getFirst().reason());

            DiscoveryReader strictReader = new DiscoveryReader();
            strictReader.init(archive, new Workbook("Sheet1"), readerOptions(true));
            UncheckedIOException exception = assertThrows(UncheckedIOException.class, strictReader::execute);
            assertTrue(exception.getMessage().contains(relationshipPartPath));
            assertTrue(exception.getMessage().endsWith(reason));
        }
    }

    @ParameterizedTest
    @DisplayName("Invalid relationship-part URIs follow strict or tolerant validation")
    @CsvSource(
            {
                    "_rels/bad#.rels, false",
                    "_rels/bad#.rels, true",
                    "xl/_rels/bad\\name.rels, false",
                    "xl/_rels/bad\\name.rels, true",
                    "/xl/_rels/workbook.xml.rels, false",
                    "/xl/_rels/workbook.xml.rels, true"}
    )
    void invalidRelationshipPartUriTest(String relationshipPartPath, boolean isStrict) throws IOException {
        String relationships = relationshipsXml(relationshipXml("rId1", REFERENCE_TYPE, "part.xml"));
        try (ZipFile archive = createArchive(Map.of(relationshipPartPath, relationships))) {
            Workbook workbook = new Workbook("Sheet1");
            DiscoveryReader reader = new DiscoveryReader();
            reader.init(archive, workbook, readerOptions(isStrict));

            if (isStrict) {
                UncheckedIOException exception = assertThrows(UncheckedIOException.class, reader::execute);
                assertTrue(exception.getMessage().contains(relationshipPartPath));
                assertTrue(exception.getMessage().contains("relationship-part path:"));
            } else {
                reader.execute();
                RelationshipCatalog catalog = getCatalog(workbook);
                assertTrue(catalog.getRelationships().isEmpty());
                assertEquals(1, catalog.getOnlyIssues().size());
                assertEquals(relationshipPartPath, catalog.getOnlyIssues().getFirst().relationshipPartPath());
                assertTrue(catalog.getOnlyIssues().getFirst().reason().contains("relationship-part path:"));
            }
        }
    }

    @ParameterizedTest
    @DisplayName("Malformed unconsumed relationship parts follow strict or tolerant loading mode")
    @CsvSource(
            {
                    "false",
                    "true"}
    )
    void malformedOptionalPartIntegrationTest(boolean isStrict) throws IOException {
        Map<String, String> entries = createWrittenWorkbookArchive();
        entries.put("xl/custom/_rels/optional.xml.rels", "<Relationships xmlns=\"" + NAMESPACE + "\">");

        if (isStrict) {
            IOException exception = assertThrows(IOException.class, () -> loadWorkbook(entries, readerOptions(true)));
            assertTrue(exception.getMessage().contains("xl/custom/_rels/optional.xml.rels"));
        } else {
            Workbook workbook = loadWorkbook(entries, readerOptions(false));
            assertEquals(1, workbook.getWorksheets().size());
        }
    }

    @Test
    @DisplayName("XLSX reader rejects shared-string cells when the shared strings relationship is missing")
    void missingSharedStringsRelationshipWithSharedStringCellTest() throws IOException {
        Map<String, String> entries = createWorkbookWithoutSharedStringsRelationship("shared");

        IOException exception = assertThrows(IOException.class, () -> loadWorkbook(entries));
        assertTrue(exception.getMessage().contains("no shared strings relationship"));
    }

    @Test
    @DisplayName("XLSX reader permits a missing shared strings relationship when no cell uses it")
    void missingSharedStringsRelationshipWithoutSharedStringCellTest() throws IOException {
        Workbook workbook = loadWorkbook(createWorkbookWithoutSharedStringsRelationship(42));

        assertEquals(42, ((Number) workbook.getWorksheet(0).getCell(new Address("A1")).getValue()).intValue());
    }

    @Test
    @DisplayName("XLSX reader resolves renamed built-in parts through discovery")
    void renamedBuiltInPartsTest() throws IOException {
        Map<String, String> entries = createWrittenWorkbookArchive();
        renamePart(entries, "xl/workbook.xml", "custom/book7.xml", "xl/workbook.xml", "custom/book7.xml");
        entries.put("custom/_rels/book7.xml.rels", entries.remove(WORKBOOK_RELS));
        renamePart(entries, SHEET_1, "parts/grid42.xml", "xl/worksheets/sheet1.xml", "parts/grid42.xml");
        renamePart(entries, "xl/styles.xml", "parts/design9.xml", "xl/styles.xml", "parts/design9.xml");
        renamePart(entries, "xl/theme/theme1.xml", "parts/look3.xml", "xl/theme/theme1.xml", "parts/look3.xml");
        renamePart(entries, "xl/sharedStrings.xml", "parts/strings8.xml", "xl/sharedStrings.xml", "parts/strings8.xml");

        Workbook workbook = loadWorkbook(entries);
        assertEquals(1, workbook.getWorksheets().size());
        assertEquals("discovered", workbook.getWorksheet(0).getCell(new Address("A1")).getValue());
        assertNull(getCatalog(workbook));
    }

    @ParameterizedTest
    @DisplayName("XLSX reader resolves independently renamed optional built-in parts")
    @CsvSource(
            {
                    "xl/theme/theme1.xml, xl/custom/look3.xml, theme/theme1.xml, custom/look3.xml",
                    "xl/sharedStrings.xml, xl/custom/strings8.xml, sharedStrings.xml, custom/strings8.xml",
                    "docProps/app.xml, info/app9.xml, docProps/app.xml, info/app9.xml",
                    "docProps/core.xml, info/core9.xml, docProps/core.xml, info/core9.xml"
            }
    )
    void independentlyRenamedOptionalPartTest(
            String sourcePath, String renamedPath, String relationshipTarget,
            String renamedRelationshipTarget
    ) throws IOException {
        Map<String, String> entries = createWrittenWorkbookArchive();
        renamePart(entries, sourcePath, renamedPath, relationshipTarget, renamedRelationshipTarget);

        Workbook workbook = loadWorkbook(entries);
        assertEquals(1, workbook.getWorksheets().size());
        assertEquals("discovered", workbook.getWorksheet(0).getCell(new Address("A1")).getValue());
    }

    @Test
    @DisplayName("Discovery-aware registry reader executes once per matching target")
    void discoveryPackageReaderDispatchTest() throws Exception {
        initializePlugins(List.of(WorksheetDiscoveryPackageReader.class));
        Map<String, String> entries = createWrittenWorkbookArchive();
        entries.compute(
                "xl/workbook.xml", (path, xml) -> xml.replace(
                        "</sheets>",
                        "<sheet r:id=\"rIdSheet2\" sheetId=\"2\" name=\"Sheet2\"/></sheets>"
                )
        );
        addWorkbookRelationships(
                entries,
                relationshipXml("rIdSheet2", new WorksheetReader().getDocumentType(), "worksheets/sheet2.xml")
        );
        entries.put("xl/worksheets/sheet2.xml", entries.get(SHEET_1));

        Workbook workbook = loadWorkbook(entries);
        var data = workbook.getAuxiliaryData();
        assertEquals(2, data.getData(WorksheetDiscoveryPackageReader.PLUGIN_ID, 0, Integer.class));
        assertEquals(
                "xl/worksheets/sheet2.xml",
                data.getData(WorksheetDiscoveryPackageReader.PLUGIN_ID, 1, String.class)
        );
        assertNull(getCatalog(workbook));
    }

    @Test
    @DisplayName("Discovery catalog is available to registry and prepending queues in order")
    void discoveryQueueOrderTest() throws Exception {
        initializePlugins(List.of(CatalogRegistryReader.class, CatalogPrependingReader.class));

        Workbook workbook = loadWorkbook(createWrittenWorkbookArchive());
        assertEquals("registry", workbook.getAuxiliaryData().getData(CatalogRegistryReader.PLUGIN_ID, 0, String.class));
        assertEquals(
                "prepending",
                workbook.getAuxiliaryData().getData(CatalogRegistryReader.PLUGIN_ID, 1, String.class)
        );
    }

    @Test
    @DisplayName("Discovery package dispatch compares relationship types ordinally and skips external targets")
    void exactDocumentTypeDispatchTest() throws Exception {
        Map<String, String> entries = createWrittenWorkbookArchive();
        addWorkbookRelationships(
                entries,
                relationshipXml("rIdExact", CUSTOM_TYPE, "custom/exact1.xml"),
                relationshipXml("rIdCase", "HTTP://example.test/relationships/custom", "custom/case2.xml"),
                relationshipXml("rIdEscaped", "http://example.test/relationships/%63ustom", "custom/escaped3.xml"),
                relationshipXml("rIdExternal", CUSTOM_TYPE, "https://example.test/external", "External")
        );
        entries.put("xl/custom/exact1.xml", "exact");
        entries.put("xl/custom/case2.xml", "case");
        entries.put("xl/custom/escaped3.xml", "escaped");
        initializePlugins(List.of(ExactTypeDiscoveryPackageReader.class));

        Workbook workbook = loadWorkbook(entries);
        var data = workbook.getAuxiliaryData();
        assertEquals(1, data.getData(ExactTypeDiscoveryPackageReader.PLUGIN_ID, 0, Integer.class));
        assertEquals("xl/custom/exact1.xml", data.getData(ExactTypeDiscoveryPackageReader.PLUGIN_ID, 1, String.class));
    }

    @Test
    @DisplayName("XLSX reader processes only the first discovered theme relationship")
    void multipleThemeRelationshipTest() throws Exception {
        Map<String, String> entries = createWrittenWorkbookArchive();
        addWorkbookRelationships(
                entries,
                relationshipXml("rIdSecondTheme", new ThemeReader().getDocumentType(), "theme/theme2.xml")
        );
        entries.put("xl/theme/theme2.xml", "SECOND_THEME");
        initializePlugins(List.of(ThemeSelectionReader.class));

        Workbook workbook = loadWorkbook(entries);
        var data = workbook.getAuxiliaryData();
        assertEquals(1, data.getData(ThemeSelectionReader.PLUGIN_ID, 0, Integer.class));
        assertFalse(data.getData(ThemeSelectionReader.PLUGIN_ID, 1, String.class).contains("SECOND_THEME"));
    }

    @Test
    @DisplayName("XLSX reader rejects a discovery replacement that omits the catalog")
    void missingDiscoveryCatalogTest() throws Exception {
        initializePlugins(List.of(MissingCatalogDiscoveryReader.class));
        Map<String, String> entries = createWrittenWorkbookArchive();

        IOException exception = assertThrows(IOException.class, () -> loadWorkbook(entries));
        assertTrue(exception.getMessage().contains("did not provide a relationship catalog"));
    }

    @Test
    @DisplayName("Relationship lookup skips candidates from the wrong source or target mode")
    void relationshipLookupCompletesCandidateSearchTest() throws ReflectiveOperationException {
        RelationshipCatalog catalog = new RelationshipCatalog();
        catalog.tryAdd(new RelationshipInfo(
                "rIdExternal", REFERENCE_TYPE, "https://example.test",
                RelationshipInfo.TargetMode.EXTERNAL, "_rels/.rels", "xl/workbook.xml", null
        ));
        catalog.tryAdd(new RelationshipInfo(
                "rIdWrongSource", REFERENCE_TYPE, "part.xml",
                RelationshipInfo.TargetMode.INTERNAL, "_rels/.rels", "", "part.xml"
        ));
        RelationshipInfo expected = new RelationshipInfo(
                "rIdExpected", REFERENCE_TYPE, "part.xml",
                RelationshipInfo.TargetMode.INTERNAL, WORKBOOK_RELS, "xl/workbook.xml", "xl/part.xml"
        );
        catalog.tryAdd(expected);
        Method method = XlsxReader.class.getDeclaredMethod(
                "findRelationship", RelationshipCatalog.class,
                String.class, String.class, boolean.class
        );
        method.setAccessible(true);

        assertSame(expected, method.invoke(null, catalog, "xl/workbook.xml", REFERENCE_TYPE, false));
        assertNull(method.invoke(null, catalog, "missing.xml", REFERENCE_TYPE, false));
    }

    @ParameterizedTest
    @DisplayName("Required ZIP entry lookup rejects empty and absent relationship targets")
    @CsvSource(
            value = {
                    "NULL",
                    "xl/missing.xml"},
            nullValues = "NULL"
    )
    void requiredEntryMissingTest(String resolvedTargetPath) throws Exception {
        RelationshipInfo relationship = new RelationshipInfo(
                "rId1", REFERENCE_TYPE, resolvedTargetPath,
                RelationshipInfo.TargetMode.INTERNAL, WORKBOOK_RELS, "xl/workbook.xml", resolvedTargetPath
        );
        Method method = XlsxReader.class.getDeclaredMethod("requiredEntry", ZipFile.class, RelationshipInfo.class);
        method.setAccessible(true);

        try (ZipFile archive = createArchive(Map.of())) {
            InvocationTargetException invocation = assertThrows(
                    InvocationTargetException.class,
                    () -> method.invoke(null, archive, relationship)
            );
            IOException exception = assertInstanceOf(IOException.class, invocation.getCause());
            assertTrue(exception.getMessage().contains("was not found in the archive"));
        }
    }

    @ParameterizedTest
    @DisplayName("Built-in document readers expose exact relationship types")
    @CsvSource(
            {
                    "MetadataAppReader, http://schemas.openxmlformats" +
                            ".org/officeDocument/2006/relationships/extended-properties",
                    "MetadataCoreReader, http://schemas.openxmlformats" +
                            ".org/package/2006/relationships/metadata/core-properties",
                    "SharedStringsReader, http://schemas.openxmlformats" +
                            ".org/officeDocument/2006/relationships/sharedStrings",
                    "StyleReader, http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                    "ThemeReader, http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                    "WorkbookReader, http://schemas.openxmlformats" +
                            ".org/officeDocument/2006/relationships/officeDocument",
                    "WorksheetReader, http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
            }
    )
    void documentTypeTest(String readerType, String expectedDocumentType) throws ReflectiveOperationException {
        Class<? extends DocumentReader> type = Class.forName(getClass().getPackageName() + "." + readerType)
                .asSubclass(DocumentReader.class);
        DocumentReader reader = type.getDeclaredConstructor().newInstance();

        assertEquals(expectedDocumentType, reader.getDocumentType());
    }

    private ZipFile createArchive(Map<String, String> entries) throws IOException {
        return new ZipFile(writeArchive(entries).toFile());
    }

    private Path writeArchive(Map<String, String> entries) throws IOException {
        Path path = directory.resolve("discovery.xlsx");
        try (ZipOutputStream zip = new ZipOutputStream(Files.newOutputStream(path))) {
            for (var entry : entries.entrySet()) {
                zip.putNextEntry(new ZipEntry(entry.getKey()));
                zip.write(entry.getValue().getBytes(StandardCharsets.UTF_8));
                zip.closeEntry();
            }
        }
        return path;
    }

    private static RelationshipCatalog getCatalog(Workbook workbook) {
        return workbook.getAuxiliaryData().getData(
                PluginUUID.DISCOVERY_READER, PluginUUID.DISCOVERY_CATALOG_ENTITY, RelationshipCatalog.class);
    }

    private static String relationshipsXml(String... relationships) {
        return "<Relationships xmlns=\"" + NAMESPACE + "\">" + String.join("", relationships) + "</Relationships>";
    }

    private static String relationshipXml(String id, String type, String target) {
        return "<Relationship Id=\"%s\" Type=\"%s\" Target=\"%s\"/>".formatted(id, type, target);
    }

    private static String relationshipXml(String id, String type, String target, String targetMode) {
        return "<Relationship Id=\"%s\" Type=\"%s\" Target=\"%s\" TargetMode=\"%s\"/>"
                .formatted(id, type, target, targetMode);
    }

    private static ReaderOptions readerOptions(boolean isStrict) {
        ReaderOptions options = new ReaderOptions();
        options.setEnforceStrictValidation(isStrict);
        return options;
    }

    private void initializePlugins(List<Class<? extends PluginProvider>> providers)
            throws ReflectiveOperationException {
        resetRegistry();
        getClass().getModule().addExports(getClass().getPackageName(), PluginLoader.class.getModule());
        Method initialize = PluginLoader.class.getDeclaredMethod("initializePluginsForTesting", Collection.class);
        initialize.setAccessible(true);
        assertEquals(true, initialize.invoke(null, providers));
    }

    private Workbook loadWorkbook(Map<String, String> entries) throws IOException {
        return loadWorkbook(entries, new ReaderOptions());
    }

    private Workbook loadWorkbook(Map<String, String> entries, ReaderOptions options) throws IOException {
        return ch.rabanti.nanoxlsx4j.reader.WorkbookReader.load(writeArchive(entries).toString(), options);
    }

    private Map<String, String> createWrittenWorkbookArchive() throws IOException {
        // Reuse a written workbook fixture so the Reader module tests do not require the Writer module.
        Map<String, String> entries = readFixture("inline_shared_strings.xlsx");
        entries.put(SHEET_1, worksheetXml("<c r=\"A1\" t=\"s\"><v>0</v></c>"));
        entries.compute("xl/sharedStrings.xml", (path, xml) -> xml.replace("SharedString", "discovered"));
        String themePath = "xl/theme/theme1.xml";
        entries.put(themePath, readFixture("phonetics.xlsx").get(themePath));
        addWorkbookRelationships(
                entries,
                relationshipXml("rIdTheme", new ThemeReader().getDocumentType(), "/" + themePath)
        );
        entries.compute(
                "[Content_Types].xml", (path, xml) -> xml.replace(
                        "</Types>",
                        "<Override PartName=\"/xl/theme/theme1.xml\""
                                + " ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>"
                )
        );
        return entries;
    }

    private Map<String, String> createWorkbookWithoutSharedStringsRelationship(Object cellValue) throws IOException {
        Map<String, String> entries = createWrittenWorkbookArchive();
        String sharedStringsType = Pattern.quote(new SharedStringsReader().getDocumentType());
        entries.compute(
                WORKBOOK_RELS, (path, xml) -> xml.replaceFirst(
                        "<Relationship Type=\"" + sharedStringsType + "\"[^>]*/>", "")
        );
        if (cellValue instanceof String text) {
            entries.compute("xl/sharedStrings.xml", (path, xml) -> xml.replace("discovered", text));
        } else {
            entries.put(SHEET_1, worksheetXml("<c r=\"A1\"><v>" + cellValue + "</v></c>"));
        }
        return entries;
    }

    private Map<String, String> readFixture(String fixtureName) throws IOException {
        Map<String, String> entries = new LinkedHashMap<>();
        try (InputStream stream = getClass().getResourceAsStream("/xlsx/" + fixtureName)) {
            assertNotNull(stream, fixtureName);
            try (ZipInputStream zip = new ZipInputStream(stream)) {
                for (ZipEntry entry; (entry = zip.getNextEntry()) != null; ) {
                    if (!entry.isDirectory()) {
                        entries.put(entry.getName(), new String(zip.readAllBytes(), StandardCharsets.UTF_8));
                    }
                }
            }
        }
        return entries;
    }

    private static String worksheetXml(String cellXml) {
        return "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + "<sheetData><row r=\"1\">" + cellXml + "</row></sheetData></worksheet>";
    }

    private static void addWorkbookRelationships(Map<String, String> entries, String... relationships) {
        entries.compute(
                WORKBOOK_RELS, (path, xml) ->
                        xml.replace("</Relationships>", String.join("", relationships) + "</Relationships>")
        );
    }

    private static void renamePart(
            Map<String, String> entries, String sourcePath, String renamedPath,
            String relationshipTarget, String renamedRelationshipTarget
    ) {
        String content = entries.remove(sourcePath);
        assertNotNull(content, sourcePath);
        entries.put(renamedPath, content);
        entries.replaceAll((path, xml) -> xml.replace(relationshipTarget, renamedRelationshipTarget)
                .replace("PartName=\"/" + sourcePath + "\"", "PartName=\"/" + renamedPath + "\""));
    }

    @Target(ElementType.METHOD)
    @Retention(RetentionPolicy.RUNTIME)
    @CsvSource(
            delimiter = '|',
            value = {
                    "<Relationship Type=\"http://example.test/type\" Target=\"part.xml\" /> | Id attribute",
                    "<Relationship Id=\"rIdInvalid\" Target=\"part.xml\" /> | Type attribute",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\" /> | Target attribute",
                    "<Relationship Id=\"invalid:id\" Type=\"http://example.test/type\" Target=\"part.xml\"/> | NCName",
                    "<Relationship Id=\"rIdInvalid\" Type=\"relative-type\" Target=\"part.xml\"/> | absolute URI",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://[\" Target=\"part.xml\"/> | absolute URI",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\" Target=\"http://[\""
                            + " TargetMode=\"External\"/> | valid URI",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\" Target=\"part.xml\""
                            + " TargetMode=\"Remote\"/> | TargetMode",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\""
                            + " Target=\"https://example.test/part.xml\"/> | absolute URI",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\""
                            + " Target=\"//example.test/part.xml\"/> | network-path",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\" Target=\"/..\"/> | valid URI",
                    "<Relationship Id=\"rIdInvalid\" Type=\"http://example.test/type\""
                            + " Target=\"../outside.xml\"/> | valid URI"
            }
    )
    private @interface InvalidRelationshipCases {
    }

    @NanoXlsxPlugin(
            pluginUuid = PluginUUID.DISCOVERY_READER,
            order = 100
    )
    public static class ReplacementDiscoveryReader extends DiscoveryReader {
    }

    @NanoXlsxPlugin(
            pluginUuid = PluginUUID.DISCOVERY_READER,
            order = 100
    )
    public static class MissingCatalogDiscoveryReader extends DiscoveryReader {
        @Override
        public void execute() {
            // Deliberately leave the catalog unset.
        }
    }

    private abstract static class QueueReader implements PluginQueueReader {
        private Workbook workbook;
        private Options options;
        private InlineReaderHandler inlinePluginHandler;

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            this.workbook = workbook;
            this.options = options;
            this.inlinePluginHandler = handler;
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
    }

    private abstract static class RecordingDiscoveryPackageReader extends QueueReader
            implements DiscoveryPackageReader {
        private final String pluginId;
        private final String documentType;
        private RelationshipInfo relationship;
        private InputStream previousStream;

        RecordingDiscoveryPackageReader(String pluginId, String documentType) {
            this.pluginId = pluginId;
            this.documentType = documentType;
        }

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            assertNotNull(stream);
            assertNotSame(previousStream, stream);
            previousStream = stream;
            super.init(stream, workbook, options, handler);
        }

        @Override
        public String getStreamEntryName() {
            return null;
        }

        @Override
        public String getDocumentType() {
            return documentType;
        }

        @Override
        public RelationshipInfo getCurrentRelationshipInfo() {
            return relationship;
        }

        @Override
        public void setCurrentRelationshipInfo(RelationshipInfo relationshipInfo) {
            relationship = relationshipInfo;
        }

        @Override
        public void execute() {
            var data = getWorkbook().getAuxiliaryData();
            Integer count = data.getData(pluginId, 0, Integer.class);
            data.setData(pluginId, 0, count == null ? 1 : count + 1, true);
            data.setData(pluginId, 1, relationship.resolvedTargetPath(), true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = WorksheetDiscoveryPackageReader.PLUGIN_ID,
            queueUuid = PluginUUID.READER_PACKAGE_REGISTRY_QUEUE,
            order = 100
    )
    public static class WorksheetDiscoveryPackageReader extends RecordingDiscoveryPackageReader {
        private static final String PLUGIN_ID = "DISCOVERY_WORKSHEET_PACKAGE_TEST";

        public WorksheetDiscoveryPackageReader() {
            super(PLUGIN_ID, new WorksheetReader().getDocumentType());
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = CatalogRegistryReader.PLUGIN_ID,
            queueUuid = PluginUUID.READER_PACKAGE_REGISTRY_QUEUE,
            order = 10
    )
    public static class CatalogRegistryReader extends QueueReader {
        private static final String PLUGIN_ID = "DISCOVERY_CATALOG_ORDER_TEST";

        @Override
        public void execute() {
            assertNotNull(getCatalog(getWorkbook()));
            getWorkbook().getAuxiliaryData().setData(PLUGIN_ID, 0, "registry", true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "DISCOVERY_CATALOG_PREPENDING_TEST",
            queueUuid = PluginUUID.READER_PREPENDING_QUEUE,
            order = 10
    )
    public static class CatalogPrependingReader extends QueueReader {
        @Override
        public void execute() {
            assertNotNull(getCatalog(getWorkbook()));
            var data = getWorkbook().getAuxiliaryData();
            assertEquals("registry", data.getData(CatalogRegistryReader.PLUGIN_ID, 0, String.class));
            data.setData(CatalogRegistryReader.PLUGIN_ID, 1, "prepending", true);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = ExactTypeDiscoveryPackageReader.PLUGIN_ID,
            queueUuid = PluginUUID.READER_PACKAGE_REGISTRY_QUEUE,
            order = 20
    )
    public static class ExactTypeDiscoveryPackageReader extends RecordingDiscoveryPackageReader {
        private static final String PLUGIN_ID = "DISCOVERY_EXACT_TYPE_TEST";

        public ExactTypeDiscoveryPackageReader() {
            super(PLUGIN_ID, CUSTOM_TYPE);
        }
    }

    @NanoXlsxPlugin(
            pluginUuid = PluginUUID.THEME_READER,
            order = 100
    )
    public static class ThemeSelectionReader extends ThemeReader {
        private static final String PLUGIN_ID = "DISCOVERY_THEME_SELECTION_TEST";
        private InputStream stream;

        @Override
        public void init(InputStream stream, Workbook workbook, Options options, InlineReaderHandler handler) {
            super.init(stream, workbook, options, handler);
            this.stream = stream;
        }

        @Override
        public void execute() {
            var data = getWorkbook().getAuxiliaryData();
            try {
                String content = new String(stream.readAllBytes(), StandardCharsets.UTF_8);
                Integer count = data.getData(PLUGIN_ID, 0, Integer.class);
                data.setData(PLUGIN_ID, 0, count == null ? 1 : count + 1, true);
                data.setData(PLUGIN_ID, 1, content, true);
            } catch (IOException exception) {
                throw new UncheckedIOException(exception);
            }
        }
    }
}

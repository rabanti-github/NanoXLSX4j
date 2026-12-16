package ch.rabanti.nanoxlsx4j.writer.plugins;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.io.StringReader;
import java.util.AbstractList;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Map;
import javax.xml.parsers.DocumentBuilderFactory;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.xml.sax.InputSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo.TargetMode;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Plugin;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginIndexedWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginPackageRegistry;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginPackageRelationship;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PackagePartDefinition;

@Isolated
public class WriterPluginLoaderTest extends WriterPluginTestSupport {
    private static final String CONTENT_TYPE = "application/vnd.openxmlformats-package.test-file+xml";
    private static final String OFFICE_RELATIONSHIP_NAMESPACE =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String PACKAGE_RELATIONSHIP_NAMESPACE =
            "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String RELATIONSHIP_TYPE = OFFICE_RELATIONSHIP_NAMESPACE + "/tests";
    private static final String SINGLE_KEY = "single-package";
    private static final String ROOT_KEY = "root-package";
    private static final String MULTIPLE_KEY_1 = "multiple-package-1";
    private static final String MULTIPLE_KEY_2 = "multiple-package-2";
    private static final String RELATIONSHIP_SOURCE_KEY = "relationship-source";
    private static final String SECOND_RELATIONSHIP_SOURCE_KEY = "second-relationship-source";
    private static final String RELATIONSHIP_TARGET_KEY = "relationship-target";
    private static final String EXTERNAL_RELATIONSHIP_ID = "rIdExternal";
    private static final String INTERNAL_RELATIONSHIP_ID = "rIdInternal";
    private static final String EXTERNAL_RELATIONSHIP_TYPE = OFFICE_RELATIONSHIP_NAMESPACE + "/externalLinkPath";
    private static final String INTERNAL_RELATIONSHIP_TYPE = "http://example.org/relationships/internal";
    private static final String EXTERNAL_RELATIONSHIP_TARGET = "file:///C:/temp/external.xlsx";
    private static final int POST_WORKSHEET = PackagePartDefinition.POST_WORkSHEET_PACKAGE_PART_START_INDEX;

    @AfterEach
    void resetPluginCounters() {
        SingleRegistry.initCount = 0;
        SingleRegistry.executeCount = 0;
        SingleWriter.initCount = 0;
        SingleWriter.executeCount = 0;
        SingleWriter.executedIndexes.clear();
        MultipleWriter.executedIndexes.clear();
        AppendingWriter.initCount = 0;
        AppendingWriter.executeCount = 0;
        EmptyRegistry.initCount = 0;
        EmptyRegistry.executeCount = 0;
        EmptyWriter.initCount = 0;
        EmptyWriter.executeCount = 0;
        NullableKeyWriter.executeCount = 0;
        NonWriterInWriterQueue.executeCount = 0;
        WriterInPackageRegistryQueue.initCount = 0;
        WriterInPackageRegistryQueue.executeCount = 0;
    }

    @Test
    @DisplayName("Test of the plug-in handling initializer (dummy; should not crash)")
    void initializeTest() {
        PluginLoader.initialize();
    }

    @ParameterizedTest
    @DisplayName("Separate registry and indexed writer plug-ins can write one package part")
    @CsvSource(
            {
                    "SingleRegistry, SingleWriter, xl/theme/test.xml, single-package-0",
                    "RootRegistry, RootWriter, xl/rootTest.xml, root-package-0"
            }
    )
    void singlePackagePartTest(
            String registryTypeName, String writerTypeName,
            String expectedEntryPath, String expectedValue
    ) throws Exception {
        var registryType = nestedPluginType(registryTypeName, PluginPackageRegistry.class);
        var writerType = nestedPluginType(writerTypeName, PluginIndexedWriter.class);
        initialize(registryType, writerType);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, expectedEntryPath, expectedValue);
        assertZipEntry(entries, "[Content_Types].xml", "PartName=\"/" + expectedEntryPath + "\"");
    }

    @Test
    @DisplayName("Registry and indexed writer plug-ins use an explicit initialization lifecycle")
    void packagePluginLifecycleTest() throws Exception {
        initialize(SingleRegistry.class, SingleWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/theme/test.xml", "single-package-0");
        assertEquals(1, SingleRegistry.initCount);
        assertEquals(1, SingleRegistry.executeCount);
        assertEquals(1, SingleWriter.initCount);
        assertEquals(1, SingleWriter.executeCount);
        assertEquals(List.of(0), SingleWriter.executedIndexes);
    }

    @Test
    @DisplayName("Indexed writers correlate multiple package parts by key rather than position")
    void multiplePackagePartsByKeyTest() throws Exception {
        initialize(MultipleRegistry.class, MultipleWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/custom/multiple1.xml", "multiple-package-1");
        assertZipEntry(entries, "xl/custom/multiple2.xml", "multiple-package-2");
        assertEquals(List.of(0, 1), MultipleWriter.executedIndexes);
    }

    @Test
    @DisplayName("Multiple registry and indexed writer pairs can coexist")
    void multiplePackagePluginPairsTest() throws Exception {
        initialize(SingleRegistry.class, SingleWriter.class, MultipleRegistry.class, MultipleWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/theme/test.xml", "single-package-0");
        assertZipEntry(entries, "xl/custom/multiple1.xml", "multiple-package-1");
        assertZipEntry(entries, "xl/custom/multiple2.xml", "multiple-package-2");
    }

    @Test
    @DisplayName("Registered package parts can own external and internal relationships")
    void packagePartRelationshipsTest() throws Exception {
        initialize(RelationshipRegistry.class, RelationshipWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/externalLinks/externalLink1.xml", EXTERNAL_RELATIONSHIP_ID);
        assertZipEntry(entries, "xl/custom/relationshipTarget.xml", "relationship-target");

        Document sourceDocument = readZipXml(entries, "xl/externalLinks/externalLink1.xml");
        var references = sourceDocument.getDocumentElement().getElementsByTagName("reference");
        assertEquals(2, references.getLength());
        assertEquals(
                EXTERNAL_RELATIONSHIP_ID,
                ((Element) references.item(0)).getAttributeNS(OFFICE_RELATIONSHIP_NAMESPACE, "id")
        );
        assertEquals(
                INTERNAL_RELATIONSHIP_ID,
                ((Element) references.item(1)).getAttributeNS(OFFICE_RELATIONSHIP_NAMESPACE, "id")
        );

        Document relationships = readZipXml(entries, "xl/externalLinks/_rels/externalLink1.xml.rels");
        Element externalRelationship = findRelationship(relationships, EXTERNAL_RELATIONSHIP_ID);
        Element internalRelationship = findRelationship(relationships, INTERNAL_RELATIONSHIP_ID);
        assertEquals(EXTERNAL_RELATIONSHIP_TYPE, externalRelationship.getAttribute("Type"));
        assertEquals(EXTERNAL_RELATIONSHIP_TARGET, externalRelationship.getAttribute("Target"));
        assertEquals("External", externalRelationship.getAttribute("TargetMode"));
        assertEquals(INTERNAL_RELATIONSHIP_TYPE, internalRelationship.getAttribute("Type"));
        assertEquals("/xl/custom/relationshipTarget.xml", internalRelationship.getAttribute("Target"));
        assertFalse(internalRelationship.hasAttribute("TargetMode"));

        Document secondRelationships = readZipXml(entries, "xl/custom/_rels/secondSource.xml.rels");
        var secondRelationshipElements = secondRelationships.getDocumentElement()
                .getElementsByTagNameNS(PACKAGE_RELATIONSHIP_NAMESPACE, "Relationship");
        assertEquals(1, secondRelationshipElements.getLength());
        Element secondExternalRelationship = (Element) secondRelationshipElements.item(0);
        assertEquals(EXTERNAL_RELATIONSHIP_ID, secondExternalRelationship.getAttribute("Id"));
        assertEquals("https://example.org/second-target", secondExternalRelationship.getAttribute("Target"));

        assertFalse(entries.containsKey("xl/custom/_rels/relationshipTarget.xml.rels"));
    }

    @Test
    @DisplayName("Ordinary writers execute while unrelated plug-in types in the writer queue are ignored")
    void mixedAppendingQueueTest() throws Exception {
        initialize(SingleRegistry.class, SingleWriter.class, NonWriterInWriterQueue.class, AppendingWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/theme/test.xml", "single-package-0");
        assertEquals(1, AppendingWriter.initCount);
        assertEquals(1, AppendingWriter.executeCount);
        assertEquals(0, NonWriterInWriterQueue.executeCount);
    }

    @Test
    @DisplayName("The package registry queue ignores plug-ins that are not package registries")
    void packageRegistryQueueTypeFilterTest() throws Exception {
        initialize(WriterInPackageRegistryQueue.class, SingleRegistry.class, SingleWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "xl/theme/test.xml", "single-package-0");
        assertEquals(0, WriterInPackageRegistryQueue.initCount);
        assertEquals(0, WriterInPackageRegistryQueue.executeCount);
    }

    @Test
    @DisplayName("Empty registries and indexed writers are valid no-ops")
    void emptyPackagePluginsTest() throws Exception {
        initialize(EmptyRegistry.class, EmptyWriter.class);

        assertTrue(saveWorkbook(new Workbook()).length > 0);

        assertEquals(1, EmptyRegistry.initCount);
        assertEquals(1, EmptyRegistry.executeCount);
        assertEquals(1, EmptyWriter.initCount);
        assertEquals(0, EmptyWriter.executeCount);
    }

    @Test
    @DisplayName("An indexed iteration can explicitly select no package part")
    void nullPackagePartKeyTest() throws Exception {
        initialize(NullableKeyWriter.class);

        assertTrue(saveWorkbook(new Workbook()).length > 0);

        assertEquals(1, NullableKeyWriter.executeCount);
    }

    @ParameterizedTest
    @DisplayName("Invalid package registry definitions fail with contextual errors")
    @CsvSource(
            {
                    "InconsistentRegistry, Inconsistent package registry plug-in detected",
                    "NullCollectionRegistry, Null collection in package registry plug-in",
                    "BlankKeyRegistry, Blank package part index",
                    "DuplicateKeyRegistry, Duplicate package part index",
                    "InvalidDefinitionRegistry, Invalid package part definition"
            }
    )
    void invalidPackageRegistryTest(String registryTypeName, String expectedMessage)
            throws Exception {
        var registryType = nestedPluginType(registryTypeName, PluginPackageRegistry.class);
        initialize(registryType);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));
        assertTrue(exception.getMessage().contains(expectedMessage), exception::getMessage);
        assertTrue(exception.getMessage().contains(registryType.getSimpleName()), exception::getMessage);
    }

    @ParameterizedTest
    @DisplayName("Invalid package relationship definitions fail with contextual errors")
    @CsvSource(
            {
                    "NullRelationshipCollectionRegistry, Null collection in package registry plug-in",
                    "InconsistentRelationshipCollectionRegistry, Inconsistent package registry plug-in",
                    "NullPackagePartRelationshipsRegistry, Null package relationship collection",
                    "NullPackageRelationshipRegistry, Null package relationship",
                    "BlankRelationshipIdRegistry, Blank package relationship ID",
                    "InvalidRelationshipIdRegistry, Invalid package relationship ID",
                    "DuplicateRelationshipIdRegistry, Duplicate package relationship ID",
                    "BlankRelationshipTypeRegistry, Invalid package relationship type",
                    "RelativeRelationshipTypeRegistry, Invalid package relationship type",
                    "BlankRelationshipTargetRegistry, Invalid package relationship target",
                    "InvalidRelationshipTargetRegistry, Invalid package relationship target",
                    "InvalidRelationshipTargetModeRegistry, Invalid package relationship target mode",
                    "AbsoluteInternalRelationshipTargetRegistry, Absolute internal package relationship target",
                    "NetworkPathInternalRelationshipTargetRegistry, Network-path internal package relationship target"
            }
    )
    void invalidPackageRelationshipTest(String registryTypeName, String expectedMessage)
            throws Exception {
        var registryType = nestedPluginType(registryTypeName, PluginPackageRegistry.class);
        initialize(registryType);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));
        assertTrue(exception.getMessage().contains(expectedMessage), exception::getMessage);
        assertTrue(exception.getMessage().contains(registryType.getSimpleName()), exception::getMessage);
    }

    @ParameterizedTest
    @DisplayName("Invalid indexed writer output fails with contextual errors")
    @CsvSource(
            {
                    "UnknownKeyWriter, Unknown package part index",
                    "BlankKeyWriter, Blank package part index",
                    "MissingXmlWriter, Missing XML element",
                    "InvalidMaxIndexWriter, Invalid maximum index"
            }
    )
    void invalidIndexedWriterTest(String writerTypeName, String expectedMessage)
            throws Exception {
        var writerType = nestedPluginType(writerTypeName, PluginIndexedWriter.class);
        initialize(SingleRegistry.class, writerType);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));
        assertTrue(exception.getMessage().contains(expectedMessage), exception::getMessage);
        assertTrue(exception.getMessage().contains(writerType.getSimpleName()), exception::getMessage);
    }

    @Test
    @DisplayName("Indexed writers are rejected in the prepending queue")
    void indexedWriterInPrependingQueueTest() throws Exception {
        initialize(PrependingIndexedWriter.class);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));
        assertTrue(
                exception.getMessage().contains("cannot be executed in the writer prepending queue"),
                exception::getMessage
        );
        assertTrue(
                exception.getMessage().contains(PrependingIndexedWriter.class.getSimpleName()),
                exception::getMessage
        );
    }

    @Test
    @DisplayName("A package registry cannot replace a built-in part by reusing its path")
    void duplicatePackagePartPathTest() throws Exception {
        initialize(DuplicatePathRegistry.class);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));

        assertTrue(
                exception.getMessage().contains("Duplicate package part path 'xl/styles.xml'"), exception::getMessage);
    }

    @Test
    @DisplayName("Package preparation rejects a duplicate key returned after registry validation")
    void changingPackagePartKeyTest() throws Exception {
        initialize(ChangingKeyRegistry.class);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(new Workbook()));

        assertEquals("Duplicate package part index 'first'", exception.getCause().getMessage());
    }

    @ParameterizedTest
    @DisplayName("Package paths must have a filename and contain valid path segments")
    @CsvSource(
            {
                    "/, /",
                    "xl/, part.xml/",
                    "xl//custom/, part.xml",
                    "xl/./, part.xml",
                    "xl/../, part.xml"
            }
    )
    void invalidPackagePartPathTest(String path, String filename) throws Exception {
        Workbook workbook = new Workbook();
        workbook.getAuxiliaryData().setData(PathRegistry.PLUGIN_ID, 0, path, true);
        workbook.getAuxiliaryData().setData(PathRegistry.PLUGIN_ID, 1, filename, true);
        initialize(PathRegistry.class);

        IOException exception = assertThrows(IOException.class, () -> saveWorkbook(workbook));

        assertTrue(exception.getMessage().contains("Invalid package part path"), exception::getMessage);
    }

    @Test
    @DisplayName("Relationships for a package part at the ZIP root are written under _rels")
    void rootLevelPackagePartRelationshipsTest() throws Exception {
        initialize(RootLevelRelationshipRegistry.class, RootWriter.class);

        var entries = readZipEntries(saveWorkbook(new Workbook()));

        assertZipEntry(entries, "rootTest.xml", "root-package-0");
        assertZipEntry(entries, "_rels/.rels", "Target=\"/rootTest.xml\"");
        Document relationships = readZipXml(entries, "_rels/rootTest.xml.rels");
        Element relationship = findRelationship(relationships, EXTERNAL_RELATIONSHIP_ID);
        assertEquals(EXTERNAL_RELATIONSHIP_TARGET, relationship.getAttribute("Target"));
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_DUPLICATE_PATH_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class DuplicatePathRegistry extends PackageRegistryBase {
        public DuplicatePathRegistry() {
            addDefinition(POST_WORKSHEET + 5000, "xl/", "styles.xml", "duplicate-path");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_CHANGING_KEY_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class ChangingKeyRegistry extends PackageRegistryBase {
        private final List<String> keys = new AbstractList<>() {
            private boolean secondKeyRead;

            @Override
            public String get(int index) {
                if (index == 0 || secondKeyRead) {
                    return "first";
                }
                secondKeyRead = true;
                return "second";
            }

            @Override
            public int size() {
                return 2;
            }
        };

        public ChangingKeyRegistry() {
            addDefinition(POST_WORKSHEET + 1, "xl/custom/", "first.xml", "first");
            addDefinition(POST_WORKSHEET + 2, "xl/custom/", "second.xml", "second");
        }

        @Override
        public List<String> getUniquePackagePartIndices() {
            return keys;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = PathRegistry.PLUGIN_ID,
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class PathRegistry extends PackageRegistryBase {
        private static final String PLUGIN_ID = "TEST_INVALID_PACKAGE_PATH_REGISTRY";

        @Override
        public void execute() {
            var data = getWorkbook().getAuxiliaryData();
            addDefinition(
                    POST_WORKSHEET + 1, data.getData(PLUGIN_ID, 0, String.class),
                    data.getData(PLUGIN_ID, 1, String.class), "path-test"
            );
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_ROOT_LEVEL_RELATIONSHIP_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class RootLevelRelationshipRegistry extends PackageRegistryBase {
        public RootLevelRelationshipRegistry() {
            addDefinition(
                    99, "/", "rootTest.xml", ROOT_KEY, true, List.of(
                            new Relationship(
                                    EXTERNAL_RELATIONSHIP_ID, EXTERNAL_RELATIONSHIP_TYPE,
                                    EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL
                            ))
            );
        }
    }

    private static Document readZipXml(Map<String, String> entries, String path) throws Exception {
        String xml = entries.get(path);
        assertNotNull(xml, path);
        return DocumentBuilderFactory.newDefaultNSInstance().newDocumentBuilder()
                .parse(new InputSource(new StringReader(xml)));
    }

    private static Element findRelationship(Document document, String relationshipId) {
        var relationships = document.getDocumentElement()
                .getElementsByTagNameNS(PACKAGE_RELATIONSHIP_NAMESPACE, "Relationship");
        for (int index = 0; index < relationships.getLength(); index++) {
            Element relationship = (Element) relationships.item(index);
            if (relationshipId.equals(relationship.getAttribute("Id"))) {
                return relationship;
            }
        }
        throw new AssertionError("Missing relationship " + relationshipId);
    }

    private abstract static class PackageRegistryBase implements PluginPackageRegistry {
        private Workbook workbook;
        protected final List<Integer> orderNumbers = new ArrayList<>();
        protected final List<String> packagePartPaths = new ArrayList<>();
        protected final List<String> packagePartFileNames = new ArrayList<>();
        protected final List<String> contentTypes = new ArrayList<>();
        protected final List<String> relationshipTypes = new ArrayList<>();
        protected final List<Boolean> arePackagePartsRoot = new ArrayList<>();
        protected final List<String> uniquePackagePartIndices = new ArrayList<>();
        protected final List<List<PluginPackageRelationship>> packagePartRelationships = new ArrayList<>();

        @Override
        public List<Integer> getOrderNumbers() {
            return orderNumbers;
        }

        @Override
        public List<String> getPackagePartPaths() {
            return packagePartPaths;
        }

        @Override
        public List<String> getPackagePartFileNames() {
            return packagePartFileNames;
        }

        @Override
        public List<String> getContentTypes() {
            return contentTypes;
        }

        @Override
        public List<String> getRelationshipTypes() {
            return relationshipTypes;
        }

        @Override
        public List<Boolean> getArePackagePartsRoot() {
            return arePackagePartsRoot;
        }

        @Override
        public List<String> getUniquePackagePartIndices() {
            return uniquePackagePartIndices;
        }

        @Override
        public List<List<PluginPackageRelationship>> getPackagePartRelationships() {
            return packagePartRelationships;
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
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
        }

        @Override
        public void execute() {
        }

        protected void addDefinition(int orderNumber, String path, String fileName, String uniqueIndex) {
            addDefinition(orderNumber, path, fileName, uniqueIndex, false, List.of());
        }

        protected void addDefinition(
                int orderNumber, String path, String fileName, String uniqueIndex,
                boolean isRoot, List<PluginPackageRelationship> relationships
        ) {
            orderNumbers.add(orderNumber);
            packagePartPaths.add(path);
            packagePartFileNames.add(fileName);
            contentTypes.add(CONTENT_TYPE);
            relationshipTypes.add(RELATIONSHIP_TYPE);
            arePackagePartsRoot.add(isRoot);
            uniquePackagePartIndices.add(uniqueIndex);
            packagePartRelationships.add(relationships);
        }
    }

    private record Relationship(
            String getRelationshipId, String getRelationshipType, String getTarget,
            TargetMode getTargetMode
    ) implements PluginPackageRelationship {
    }

    private abstract static class IndexedWriterBase implements PluginIndexedWriter {
        private final List<String> packagePartIndices;
        private final List<String> values;
        private int currentIndex = -1;
        private Workbook workbook;
        protected XmlElement xmlElement;

        IndexedWriterBase(List<String> packagePartIndices, List<String> values) {
            this.packagePartIndices = packagePartIndices;
            this.values = values;
        }

        @Override
        public int getCurrentIndex() {
            return currentIndex;
        }

        @Override
        public void setCurrentIndex(int index) {
            currentIndex = index;
        }

        @Override
        public String gerCurrentUniquePackagePartIndex() {
            return packagePartIndices.get(currentIndex);
        }

        @Override
        public int getMaxIndex() {
            return packagePartIndices.size() - 1;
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
        public XmlElement getProperties() {
            return xmlElement;
        }

        @Override
        public void init(BaseWriter baseWriter) {
            workbook = baseWriter.getWorkbook();
        }

        @Override
        public void execute() {
            xmlElement = XmlElement.createElement("test");
            xmlElement.setInnerValue(values.get(currentIndex));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_SINGLE_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class SingleRegistry extends PackageRegistryBase {
        private static int initCount;
        private static int executeCount;

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            super.init(baseWriter);
        }

        @Override
        public void execute() {
            executeCount++;
            addDefinition(POST_WORKSHEET + 1, "xl/theme/", "test.xml", SINGLE_KEY);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_SINGLE_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE,
            order = 10
    )
    public static class SingleWriter extends IndexedWriterBase {
        private static final List<Integer> executedIndexes = new ArrayList<>();
        private static int initCount;
        private static int executeCount;

        public SingleWriter() {
            super(List.of(SINGLE_KEY), List.of("single-package-0"));
        }

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            super.init(baseWriter);
        }

        @Override
        public void execute() {
            executeCount++;
            executedIndexes.add(getCurrentIndex());
            super.execute();
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_ROOT_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class RootRegistry extends PackageRegistryBase {
        public RootRegistry() {
            addDefinition(99, "xl/", "rootTest.xml", ROOT_KEY, true, List.of());
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_ROOT_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class RootWriter extends IndexedWriterBase {
        public RootWriter() {
            super(List.of(ROOT_KEY), List.of("root-package-0"));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_MULTIPLE_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE,
            order = 10
    )
    public static class MultipleRegistry extends PackageRegistryBase {
        public MultipleRegistry() {
            addDefinition(POST_WORKSHEET + 2, "xl/custom/", "multiple1.xml", MULTIPLE_KEY_1);
            addDefinition(POST_WORKSHEET + 3, "xl/custom/", "multiple2.xml", MULTIPLE_KEY_2);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_MULTIPLE_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE,
            order = 20
    )
    public static class MultipleWriter extends IndexedWriterBase {
        private static final List<Integer> executedIndexes = new ArrayList<>();

        public MultipleWriter() {
            super(List.of(MULTIPLE_KEY_2, MULTIPLE_KEY_1), List.of("multiple-package-2", "multiple-package-1"));
        }

        @Override
        public void execute() {
            executedIndexes.add(getCurrentIndex());
            super.execute();
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_RELATIONSHIP_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class RelationshipRegistry extends PackageRegistryBase {
        @Override
        public void execute() {
            addDefinition(
                    POST_WORKSHEET + 4, "xl/externalLinks/", "externalLink1.xml",
                    RELATIONSHIP_SOURCE_KEY, false, List.of(
                            new Relationship(
                                    EXTERNAL_RELATIONSHIP_ID, EXTERNAL_RELATIONSHIP_TYPE,
                                    EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL
                            ),
                            new Relationship(
                                    INTERNAL_RELATIONSHIP_ID, INTERNAL_RELATIONSHIP_TYPE,
                                    "/xl/custom/relationshipTarget.xml", TargetMode.INTERNAL
                            )
                    )
            );
            addDefinition(
                    POST_WORKSHEET + 5, "xl/custom/", "secondSource.xml",
                    SECOND_RELATIONSHIP_SOURCE_KEY, false, List.of(
                            new Relationship(
                                    EXTERNAL_RELATIONSHIP_ID, EXTERNAL_RELATIONSHIP_TYPE,
                                    "https://example.org/second-target", TargetMode.EXTERNAL
                            ))
            );
            addDefinition(POST_WORKSHEET + 6, "xl/custom/", "relationshipTarget.xml", RELATIONSHIP_TARGET_KEY);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_RELATIONSHIP_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class RelationshipWriter extends IndexedWriterBase {
        public RelationshipWriter() {
            super(
                    List.of(RELATIONSHIP_SOURCE_KEY, SECOND_RELATIONSHIP_SOURCE_KEY, RELATIONSHIP_TARGET_KEY),
                    List.of(
                            EXTERNAL_RELATIONSHIP_ID + " " + INTERNAL_RELATIONSHIP_ID,
                            EXTERNAL_RELATIONSHIP_ID, "relationship-target"
                    )
            );
        }

        @Override
        public void execute() {
            if (getCurrentIndex() != 0) {
                super.execute();
                return;
            }

            xmlElement = XmlElement.createElement("externalLink");
            xmlElement.addNameSpaceAttribute("r", "xmlns", OFFICE_RELATIONSHIP_NAMESPACE);
            xmlElement.addChildElementWithAttribute("reference", "id", EXTERNAL_RELATIONSHIP_ID, "", "r");
            xmlElement.addChildElementWithAttribute("reference", "id", INTERNAL_RELATIONSHIP_ID, "", "r");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_EMPTY_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class EmptyRegistry extends PackageRegistryBase {
        private static int initCount;
        private static int executeCount;

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            super.init(baseWriter);
        }

        @Override
        public void execute() {
            executeCount++;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_EMPTY_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class EmptyWriter extends IndexedWriterBase {
        private static int initCount;
        private static int executeCount;

        public EmptyWriter() {
            super(List.of(), List.of());
        }

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            super.init(baseWriter);
        }

        @Override
        public void execute() {
            executeCount++;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NULLABLE_KEY_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class NullableKeyWriter extends IndexedWriterBase {
        private static int executeCount;

        public NullableKeyWriter() {
            super(Collections.singletonList(null), List.of("ignored"));
        }

        @Override
        public void execute() {
            executeCount++;
            super.execute();
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INCONSISTENT_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InconsistentRegistry extends PackageRegistryBase {
        public InconsistentRegistry() {
            addDefinition(1, "xl/", "inconsistent.xml", "inconsistent");
            packagePartFileNames.clear();
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NULL_COLLECTION_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class NullCollectionRegistry extends PackageRegistryBase {
        @Override
        public List<String> getContentTypes() {
            return null;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_BLANK_KEY_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class BlankKeyRegistry extends PackageRegistryBase {
        public BlankKeyRegistry() {
            addDefinition(1, "xl/", "blank.xml", " ");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_DUPLICATE_KEY_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class DuplicateKeyRegistry extends PackageRegistryBase {
        public DuplicateKeyRegistry() {
            addDefinition(1, "xl/custom/", "duplicate1.xml", "duplicate");
            addDefinition(2, "xl/custom/", "duplicate2.xml", "duplicate");
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INVALID_DEFINITION_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InvalidDefinitionRegistry extends PackageRegistryBase {
        public InvalidDefinitionRegistry() {
            addDefinition(1, " ", "invalid.xml", "invalid-definition");
        }
    }

    private abstract static class InvalidRelationshipRegistryBase extends PackageRegistryBase {
        InvalidRelationshipRegistryBase(List<PluginPackageRelationship> relationships) {
            addDefinition(1, "xl/custom/", "invalidRelationship.xml", "invalid-relationship", false, relationships);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NULL_RELATIONSHIP_COLLECTION_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class NullRelationshipCollectionRegistry extends PackageRegistryBase {
        @Override
        public List<List<PluginPackageRelationship>> getPackagePartRelationships() {
            return null;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INCONSISTENT_RELATIONSHIP_COLLECTION_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InconsistentRelationshipCollectionRegistry extends PackageRegistryBase {
        public InconsistentRelationshipCollectionRegistry() {
            addDefinition(1, "xl/custom/", "inconsistentRelationship.xml", "inconsistent-relationship");
            packagePartRelationships.clear();
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NULL_PACKAGE_PART_RELATIONSHIPS_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class NullPackagePartRelationshipsRegistry extends PackageRegistryBase {
        public NullPackagePartRelationshipsRegistry() {
            addDefinition(1, "xl/custom/", "nullRelationships.xml", "null-relationships", false, null);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NULL_PACKAGE_RELATIONSHIP_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class NullPackageRelationshipRegistry extends InvalidRelationshipRegistryBase {
        public NullPackageRelationshipRegistry() {
            super(Collections.singletonList(null));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_BLANK_RELATIONSHIP_ID_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class BlankRelationshipIdRegistry extends InvalidRelationshipRegistryBase {
        public BlankRelationshipIdRegistry() {
            super(List.of(new Relationship(
                    " ", EXTERNAL_RELATIONSHIP_TYPE,
                    EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL
            )));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INVALID_RELATIONSHIP_ID_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InvalidRelationshipIdRegistry extends InvalidRelationshipRegistryBase {
        public InvalidRelationshipIdRegistry() {
            super(List.of(new Relationship(
                    "1 invalid", EXTERNAL_RELATIONSHIP_TYPE,
                    EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL
            )));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_DUPLICATE_RELATIONSHIP_ID_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class DuplicateRelationshipIdRegistry extends InvalidRelationshipRegistryBase {
        public DuplicateRelationshipIdRegistry() {
            super(List.of(
                    new Relationship(
                            "rId1", EXTERNAL_RELATIONSHIP_TYPE,
                            EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL
                    ),
                    new Relationship(
                            "rId1", EXTERNAL_RELATIONSHIP_TYPE, "https://example.org/duplicate", TargetMode.EXTERNAL)
            ));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_BLANK_RELATIONSHIP_TYPE_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class BlankRelationshipTypeRegistry extends InvalidRelationshipRegistryBase {
        public BlankRelationshipTypeRegistry() {
            super(List.of(new Relationship("rId1", " ", EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL)));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_RELATIVE_RELATIONSHIP_TYPE_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class RelativeRelationshipTypeRegistry extends InvalidRelationshipRegistryBase {
        public RelativeRelationshipTypeRegistry() {
            super(List.of(
                    new Relationship("rId1", "relative/type", EXTERNAL_RELATIONSHIP_TARGET, TargetMode.EXTERNAL)));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_BLANK_RELATIONSHIP_TARGET_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class BlankRelationshipTargetRegistry extends InvalidRelationshipRegistryBase {
        public BlankRelationshipTargetRegistry() {
            super(List.of(new Relationship("rId1", EXTERNAL_RELATIONSHIP_TYPE, " ", TargetMode.EXTERNAL)));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INVALID_RELATIONSHIP_TARGET_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InvalidRelationshipTargetRegistry extends InvalidRelationshipRegistryBase {
        public InvalidRelationshipTargetRegistry() {
            super(List.of(
                    new Relationship("rId1", EXTERNAL_RELATIONSHIP_TYPE, "http://[invalid", TargetMode.EXTERNAL)));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INVALID_RELATIONSHIP_TARGET_MODE_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class InvalidRelationshipTargetModeRegistry extends InvalidRelationshipRegistryBase {
        // Java enums cannot represent the numeric value 99. Null exercises the invalid-mode check.
        public InvalidRelationshipTargetModeRegistry() {
            super(List.of(new Relationship("rId1", EXTERNAL_RELATIONSHIP_TYPE, EXTERNAL_RELATIONSHIP_TARGET, null)));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_ABSOLUTE_INTERNAL_RELATIONSHIP_TARGET_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class AbsoluteInternalRelationshipTargetRegistry extends InvalidRelationshipRegistryBase {
        public AbsoluteInternalRelationshipTargetRegistry() {
            super(List.of(new Relationship(
                    "rId1", INTERNAL_RELATIONSHIP_TYPE, "https://example.org/internal",
                    TargetMode.INTERNAL
            )));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_NETWORK_PATH_INTERNAL_RELATIONSHIP_TARGET_REGISTRY",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE
    )
    public static class NetworkPathInternalRelationshipTargetRegistry extends InvalidRelationshipRegistryBase {
        public NetworkPathInternalRelationshipTargetRegistry() {
            super(List.of(new Relationship(
                    "rId1", INTERNAL_RELATIONSHIP_TYPE, "//example.org/internal",
                    TargetMode.INTERNAL
            )));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_UNKNOWN_KEY_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class UnknownKeyWriter extends IndexedWriterBase {
        public UnknownKeyWriter() {
            super(List.of("unknown"), List.of("unknown"));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_BLANK_KEY_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class BlankKeyWriter extends IndexedWriterBase {
        public BlankKeyWriter() {
            super(List.of(" "), List.of("blank"));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_MISSING_XML_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class MissingXmlWriter extends IndexedWriterBase {
        public MissingXmlWriter() {
            super(List.of(SINGLE_KEY), List.of("missing"));
        }

        @Override
        public void execute() {
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_INVALID_MAX_INDEX_WRITER",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE
    )
    public static class InvalidMaxIndexWriter extends IndexedWriterBase {
        public InvalidMaxIndexWriter() {
            super(List.of(), List.of());
        }

        @Override
        public int getMaxIndex() {
            return -2;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_PREPENDING_INDEXED_WRITER",
            queueUuid = PluginUUID.WRITER_PREPENDING_QUEUE
    )
    public static class PrependingIndexedWriter extends IndexedWriterBase {
        public PrependingIndexedWriter() {
            super(List.of(SINGLE_KEY), List.of("prepending"));
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_ORDINARY_APPEND",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE,
            order = 30
    )
    public static class AppendingWriter implements PluginWriter {
        private Workbook workbook;

        private static int initCount;
        private static int executeCount;

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            workbook = baseWriter.getWorkbook();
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
        public XmlElement getProperties() {
            return null;
        }

        @Override
        public void execute() {
            executeCount++;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_READER_IN_WRITER_QUEUE",
            queueUuid = PluginUUID.WRITER_APPENDING_QUEUE,
            order = 25
    )
    // The Writer module cannot access the Reader SPI. A non-writer plug-in exercises the same filter.
    public static class NonWriterInWriterQueue implements Plugin {
        private static int executeCount;

        @Override
        public void execute() {
            executeCount++;
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_WRITER_IN_PACKAGE_REGISTRY_QUEUE",
            queueUuid = PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE,
            order = -10
    )
    public static class WriterInPackageRegistryQueue implements PluginWriter {
        private Workbook workbook;

        private static int initCount;
        private static int executeCount;

        @Override
        public void init(BaseWriter baseWriter) {
            initCount++;
            workbook = baseWriter.getWorkbook();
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
        public XmlElement getProperties() {
            return null;
        }

        @Override
        public void execute() {
            executeCount++;
        }
    }
}

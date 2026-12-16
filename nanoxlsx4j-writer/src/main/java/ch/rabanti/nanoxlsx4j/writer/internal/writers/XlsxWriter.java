/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import java.io.ByteArrayOutputStream;
import java.io.Closeable;
import java.io.FilterOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.net.URI;
import java.net.URISyntaxException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Set;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamWriter;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.Worksheet;
import ch.rabanti.nanoxlsx4j.annotations.InternalApi;
import ch.rabanti.nanoxlsx4j.internal.AuxiliaryData;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Plugin;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.BaseWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginIndexedWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginPackageRegistry;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginPackageRelationship;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriteProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginWriter;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.SharedStringWriter;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.styles.StyleRepository;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlElement;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.DocumentPath;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PackagePartDefinition;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PackagePartDefinition.PackagePartRelationshipDefinition;
import ch.rabanti.nanoxlsx4j.writer.internal.structures.PackagePartDefinition.PackagePartType;

/**
 * Coordinates writer plug-ins and assembles their XML parts into an XLSX (OPC ZIP) package.
 *
 * <p>Applications write workbooks through {@link ch.rabanti.nanoxlsx4j.writer.WorkbookWriter}.</p>
 */
@InternalApi
public final class XlsxWriter implements BaseWriter {

    private static final DocumentPath WORKBOOK = new DocumentPath("workbook.xml", "xl/");
    private static final DocumentPath STYLES = new DocumentPath("styles.xml", "xl/");
    private static final DocumentPath APP_PROPERTIES = new DocumentPath("app.xml", "docProps/");
    private static final DocumentPath CORE_PROPERTIES = new DocumentPath("core.xml", "docProps/");
    private static final DocumentPath SHARED_STRINGS = new DocumentPath("sharedStrings.xml", "xl/");
    private static final DocumentPath THEME = new DocumentPath("theme1.xml", "xl/theme/");

    private static final String CONTENT_TYPES_PATH = "[Content_Types].xml";
    private static final String ROOT_RELATIONSHIPS_PATH = "_rels/.rels";
    private static final String CONTENT_TYPES_NAMESPACE =
            "http://schemas.openxmlformats.org/package/2006/content-types";
    private static final String RELATIONSHIPS_NAMESPACE =
            "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String RELATIONSHIPS_CONTENT_TYPE =
            "application/vnd.openxmlformats-package.relationships+xml";
    private static final String XML_CONTENT_TYPE = "application/xml";
    private static final Pattern NC_NAME = Pattern.compile("[\\p{L}_][\\p{L}\\p{N}._\\-\\p{M}\\p{Pc}\u00b7]*");

    private int rootPackageIndex = 1;
    private int xlPackageIndex = 1;
    private final List<PackagePartDefinition> packagePartDefinitions = new ArrayList<>();
    private final Map<String, Map<String, PackagePart>> packageParts = new HashMap<>();
    private final Map<String, PackagePart> packagePartsByPath = new LinkedHashMap<>();
    private final Map<Integer, DocumentPath> worksheetPaths = new HashMap<>();
    private final Set<String> preparedWriterFeatures = new HashSet<>();
    private final Map<String, PackagePart> queuedPackageParts = new HashMap<>();
    private final List<PackageRelationship> rootRelationships = new ArrayList<>();

    private final Workbook workbook;
    private ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriterProcessingData writerProcessingData;
    private SharedStringWriter sharedStringWriter;

    /**
     * Creates an orchestrator for one workbook.
     *
     * @param workbook Workbook to write
     */
    public XlsxWriter(Workbook workbook) {
        this.workbook = Objects.requireNonNull(workbook, "workbook");
    }

    @Override
    public Workbook getWorkbook() {
        return workbook;
    }

    @Override
    public ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriterProcessingData getWriterProcessingData() {
        return writerProcessingData;
    }

    @Override
    public SharedStringWriter getSharedStringWriter() {
        return sharedStringWriter;
    }

    @Override
    public void setSharedStringWriter(SharedStringWriter sharedStringWriter) {
        this.sharedStringWriter = sharedStringWriter;
    }

    /**
     * Saves the workbook to a filename.
     *
     * @param filename destination filename
     * @throws IOException If the file or XLSX package cannot be written
     */
    public void save(String filename) throws IOException {
        if (filename == null || filename.isEmpty()) {
            throw new IOException("A filename is required to save the workbook");
        }
        try {
            save(Path.of(filename));
        } catch (InvalidPathException exception) {
            throw new IOException("Invalid workbook filename: " + filename, exception);
        }
    }

    /**
     * Saves the workbook to an explicit path.
     *
     * @param path destination path
     * @throws IOException If the file or XLSX package cannot be written
     */
    public void save(Path path) throws IOException {
        try (OutputStream stream = Files.newOutputStream(path)) {
            saveAsStream(stream, true);
        } catch (SecurityException | UnsupportedOperationException exception) {
            throw new IOException("Could not open workbook path: " + path, exception);
        }
    }

    /**
     * Saves the workbook to a stream.
     *
     * @param stream    Writable target stream
     * @param leaveOpen Whether the stream remains open after writing
     * @throws IOException If the XLSX package cannot be written
     */
    public void saveAsStream(OutputStream stream, boolean leaveOpen) throws IOException {
        Objects.requireNonNull(stream, "stream");
        try (OutputStream ownedStream = leaveOpen ? null : stream) {
            writeWorkbook(stream);
        }
    }

    private void writeWorkbook(OutputStream stream) throws IOException {
        try {
            resetWritingState();
            writerProcessingData = new ch.rabanti.nanoxlsx4j.writer.internal.structures.WriterProcessingData(
                    workbook, StyleRepository.getInstance());

            PluginLoader.initialize();

            PluginWriteProcessor preparingProcessor = WriterPluginHandler.resolvePlugin(
                    PluginUUID.PREPARING_PROCESSOR, PluginWriteProcessor.class, new PreparingProcessor());
            preparingProcessor.init(this, WriterPluginHandler::handleInlineQueueProcessorPlugins);
            preparingProcessor.execute();

            // The core compatibility processor cannot be replaced. Its inline queue may prepare optional features.
            CompatibilityProcessor compatibilityProcessor = new CompatibilityProcessor();
            compatibilityProcessor.init(this, WriterPluginHandler::handleInlineQueueProcessorPlugins);
            compatibilityProcessor.execute();

            registerCommonPackageParts();
            handlePackageRegistryQueuePlugins();
            handleQueuePlugins(PluginUUID.WRITER_PREPENDING_QUEUE);
            preparePackage();

            writeStandardParts();
            handleQueuePlugins(PluginUUID.WRITER_APPENDING_QUEUE);
            writePackage(stream);

            AuxiliaryData auxiliaryData = workbook.getAuxiliaryData();
            if (auxiliaryData != null) {
                auxiliaryData.clearTemporaryData();
            }
        } catch (Exception exception) {
            throw new IOException(
                    "An error occurred while saving. See the cause for details: " + exception.getMessage(), exception);
        }
    }

    @Override
    public void markFeatureAsPrepared(String featureUuid) {
        validateFeatureUuid(featureUuid);
        preparedWriterFeatures.add(featureUuid);
    }

    @Override
    public boolean ssFeaturePrepared(String featureUuid) {
        validateFeatureUuid(featureUuid);
        return preparedWriterFeatures.contains(featureUuid);
    }

    private void writeStandardParts() throws IOException {
        PluginWriter workbookWriter = resolveWriter(PluginUUID.WORKBOOK_WRITER, new WorkbookWriter());
        executeWriter(workbookWriter, getPackagePart(WORKBOOK));

        PluginWriter styleWriter = resolveWriter(PluginUUID.STYLE_WRITER, new StyleWriter());
        executeWriter(styleWriter, getPackagePart(STYLES));

        sharedStringWriter = WriterPluginHandler.resolvePlugin(
                PluginUUID.SHARED_STRINGS_WRITER,
                SharedStringWriter.class,
                new ch.rabanti.nanoxlsx4j.writer.internal.writers.SharedStringWriter()
        );
        sharedStringWriter.init(this);

        PluginWriter worksheetPlugin = resolveWriter(PluginUUID.WORKSHEET_WRITER, new WorksheetWriter());
        if (!(worksheetPlugin instanceof ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WorksheetWriter
                worksheetWriter)) {
            throw new IOException("Worksheet writer plug-in does not implement WorksheetWriter: "
                    + worksheetPlugin.getClass().getName());
        }
        worksheetPlugin.init(this);
        if (workbook.getWorksheets().isEmpty()) {
            writeWorksheet(worksheetPlugin, worksheetWriter, new Worksheet("sheet1"), 0);
        } else {
            for (int index = 0; index < workbook.getWorksheets().size(); index++) {
                writeWorksheet(
                        worksheetPlugin, worksheetWriter, workbook.getWorksheets().get(index), index);
            }
        }

        sharedStringWriter.execute();
        appendXmlToPackagePart(sharedStringWriter.getProperties(), getPackagePart(SHARED_STRINGS));

        if (workbook.getWorkbookMetadata() != null) {
            executeWriter(
                    resolveWriter(PluginUUID.METADATA_APP_WRITER, new MetadataAppWriter()),
                    getPackagePart(APP_PROPERTIES)
            );
            executeWriter(
                    resolveWriter(PluginUUID.METADATA_CORE_WRITER, new MetadataCoreWriter()),
                    getPackagePart(CORE_PROPERTIES)
            );
        }

        if (workbook.getWorkbookTheme() != null) {
            executeWriter(
                    resolveWriter(PluginUUID.THEME_WRITER, new ThemeWriter()),
                    getPackagePart(THEME)
            );
        }
    }

    private PluginWriter resolveWriter(String pluginUuid, PluginWriter fallback) {
        return WriterPluginHandler.resolvePlugin(pluginUuid, PluginWriter.class, fallback);
    }

    private void executeWriter(PluginWriter writer, PackagePart packagePart) throws IOException {
        writer.init(this);
        writer.execute();
        appendXmlToPackagePart(writer.getProperties(), packagePart);
    }

    private void writeWorksheet(
            PluginWriter plugin,
            ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WorksheetWriter worksheetWriter,
            Worksheet worksheet,
            int index
    ) throws IOException {
        DocumentPath documentPath = worksheetPaths.get(index);
        if (documentPath == null) {
            throw new IOException("No package part was registered for worksheet index " + index);
        }
        worksheetWriter.setCurrentWorksheet(worksheet);
        plugin.execute();
        appendXmlToPackagePart(plugin.getProperties(), getPackagePart(documentPath));
        worksheetWriter.releaseXmlElement();
    }

    private void registerCommonPackageParts() {
        registerPackagePart(
                PackagePartType.ROOT,
                PackagePartDefinition.WORKBOOK_PACKAGE_PART_INDEX,
                WORKBOOK,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
        );

        if (workbook.getWorkbookMetadata() != null) {
            int index = PackagePartDefinition.METADATA_PACKAGE_PART_START_INDEX;
            registerPackagePart(
                    PackagePartType.ROOT,
                    index,
                    CORE_PROPERTIES,
                    "application/vnd.openxmlformats-package.core-properties+xml",
                    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
            );
            registerPackagePart(
                    PackagePartType.ROOT,
                    index + 1000,
                    APP_PROPERTIES,
                    "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
            );
        }

        int worksheetOrder = PackagePartDefinition.WORKSHEET_PACKAGE_PART_START_INDEX;
        int worksheetCount = Math.max(1, workbook.getWorksheets().size());
        for (int index = 0; index < worksheetCount; index++) {
            registerPackagePart(
                    PackagePartType.WORKSHEET,
                    worksheetOrder++,
                    "sheet" + ParserUtils.toString(index + 1) + ".xml",
                    "xl/worksheets",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
            );
        }

        int postWorksheetOrder = PackagePartDefinition.POST_WORkSHEET_PACKAGE_PART_START_INDEX;
        if (workbook.getWorkbookTheme() != null) {
            registerPackagePart(
                    PackagePartType.OTHER,
                    postWorksheetOrder,
                    THEME,
                    "application/vnd.openxmlformats-officedocument.theme+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
            );
            postWorksheetOrder += 1000;
        }
        registerPackagePart(
                PackagePartType.OTHER,
                postWorksheetOrder,
                STYLES,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
        );
        postWorksheetOrder += 1000;
        registerPackagePart(
                PackagePartType.OTHER,
                postWorksheetOrder,
                SHARED_STRINGS,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
        );
        // TODO: Add the theme/media package order once embedded media is supported.

        workbook.getAuxiliaryData().setData(
                PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE,
                PluginUUID.LAST_PACKAGE_ORDER_NUMBER,
                (Object) postWorksheetOrder,
                false
        );
    }

    private void preparePackage() throws IOException {
        List<PackagePartDefinition> definitions = PackagePartDefinition.sort(packagePartDefinitions);
        PackagePartDefinition workbookDefinition = definitions.stream()
                .filter(definition -> definition.getOrderNumber()
                        == PackagePartDefinition.WORKBOOK_PACKAGE_PART_INDEX)
                .findFirst()
                .orElseThrow(() -> new IOException("The workbook package part was not registered"));
        PackagePart workbookPart = createRootPackagePart(
                workbookDefinition.getPath(),
                workbookDefinition.getContentType(),
                workbookDefinition.getRelationshipType()
        );

        for (PackagePartDefinition definition : definitions) {
            if (definition == workbookDefinition) {
                continue;
            }
            PackagePart createdPart;
            String workbookRelationshipId = null;
            if (definition.getPartType() == PackagePartType.ROOT) {
                createdPart = createRootPackagePart(
                        definition.getPath(), definition.getContentType(), definition.getRelationshipType());
            } else {
                PackagePartCreation result = createXlPackagePart(
                        workbookPart,
                        definition.getPath(),
                        definition.getContentType(),
                        definition.getRelationshipType()
                );
                createdPart = result.part();
                workbookRelationshipId = result.relationshipId();
                if (definition.getPartType() == PackagePartType.WORKSHEET) {
                    worksheetPaths.put(definition.getWorksheetIndex(), definition.getPath());
                }
            }
            if (definition.getUniquePackagePartIndex() != null) {
                PackagePart previous = queuedPackageParts.putIfAbsent(
                        definition.getUniquePackagePartIndex(), createdPart);
                if (previous != null) {
                    throw new IOException("Duplicate package part index '"
                            + definition.getUniquePackagePartIndex() + "'");
                }
                if (workbookRelationshipId != null) {
                    workbook.getAuxiliaryData().setData(
                            PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE,
                            PluginUUID.PACKAGE_PART_RELATIONSHIP_ID,
                            definition.getUniquePackagePartIndex(),
                            workbookRelationshipId
                    );
                }
            }
            createPackagePartRelationships(createdPart, definition.getRelationships());
        }
    }

    private static void createPackagePartRelationships(
            PackagePart packagePart, List<PackagePartRelationshipDefinition> relationships) {
        for (PackagePartRelationshipDefinition relationship : relationships) {
            packagePart.relationships().add(new PackageRelationship(
                    relationship.getRelationshipId(),
                    relationship.getRelationshipType(),
                    relationship.getTarget(),
                    relationship.getTargetMode()
            ));
        }
    }

    private PackagePart createRootPackagePart(
            DocumentPath documentPath, String contentType, String relationshipType) throws IOException {
        PackagePart part = createPackagePart(documentPath, contentType);
        rootRelationships.add(new PackageRelationship(
                "rId" + ParserUtils.toString(rootPackageIndex++),
                relationshipType,
                "/" + part.path(),
                RelationshipInfo.TargetMode.INTERNAL
        ));
        return part;
    }

    private PackagePartCreation createXlPackagePart(
            PackagePart parentPart,
            DocumentPath documentPath,
            String contentType,
            String relationshipType
    ) throws IOException {
        PackagePart part = createPackagePart(documentPath, contentType);
        String relationshipId = "rId" + ParserUtils.toString(xlPackageIndex++);
        parentPart.relationships().add(new PackageRelationship(
                relationshipId,
                relationshipType,
                "/" + part.path(),
                RelationshipInfo.TargetMode.INTERNAL
        ));
        return new PackagePartCreation(part, relationshipId);
    }

    private PackagePart createPackagePart(DocumentPath documentPath, String contentType) throws IOException {
        String fullPath = normalizePartPath(documentPath.getFullPath());
        if (packagePartsByPath.containsKey(fullPath)) {
            throw new IOException("Duplicate package part path '" + fullPath + "'");
        }
        PackagePart part = new PackagePart(fullPath, contentType, new ArrayList<>(), new byte[0]);
        packagePartsByPath.put(fullPath, part);
        packageParts.computeIfAbsent(documentPath.getPath(), ignored -> new HashMap<>())
                .put(documentPath.getFilename(), part);
        return part;
    }

    private void registerPackagePart(
            PackagePartType type,
            int orderNumber,
            String fileNameInPackage,
            String pathInPackage,
            String contentType,
            String relationshipType
    ) {
        packagePartDefinitions.add(new PackagePartDefinition(
                type, orderNumber, fileNameInPackage, pathInPackage, contentType, relationshipType));
    }

    private void registerPackagePart(
            PackagePartType type,
            int orderNumber,
            DocumentPath documentPath,
            String contentType,
            String relationshipType
    ) {
        packagePartDefinitions.add(new PackagePartDefinition(
                type, orderNumber, documentPath, contentType, relationshipType));
    }

    private void registerPackagePart(
            PackagePartType type,
            int orderNumber,
            DocumentPath documentPath,
            String contentType,
            String relationshipType,
            String uniquePackagePartIndex,
            List<PluginPackageRelationship> relationships
    ) {
        packagePartDefinitions.add(new PackagePartDefinition(
                type,
                orderNumber,
                documentPath,
                contentType,
                relationshipType,
                uniquePackagePartIndex,
                relationships
        ));
    }

    private void handleQueuePlugins(String queueUuid) throws IOException {
        for (PluginLoader.QueuePlugin<Plugin> queuePlugin
                : PluginLoader.getQueuePlugins(queueUuid, Plugin.class)) {
            if (!(queuePlugin.plugin() instanceof PluginWriter queueWriter)) {
                continue;
            }
            queueWriter.init(this);
            if (queueWriter instanceof PluginIndexedWriter indexedWriter) {
                handleIndexedWriter(indexedWriter, queueUuid);
            } else {
                queueWriter.execute();
            }
        }
    }

    private void handleIndexedWriter(PluginIndexedWriter indexedWriter, String queueUuid) throws IOException {
        int maxIndex = indexedWriter.getMaxIndex();
        if (maxIndex < -1) {
            throw new IOException("Invalid maximum index in indexed writer plug-in: "
                    + indexedWriter.getClass().getName());
        }
        if (maxIndex == -1) {
            return;
        }
        if (PluginUUID.WRITER_PREPENDING_QUEUE.equals(queueUuid)) {
            throw new IOException("Indexed writer plug-ins cannot be executed in the writer prepending queue: "
                    + indexedWriter.getClass().getName());
        }

        for (int index = 0; index <= maxIndex; index++) {
            indexedWriter.setCurrentIndex(index);
            indexedWriter.execute();
            String packagePartIndex = indexedWriter.gerCurrentUniquePackagePartIndex();
            if (packagePartIndex == null) {
                continue;
            }
            if (packagePartIndex.isBlank()) {
                throw new IOException("Blank package part index in indexed writer plug-in: "
                        + indexedWriter.getClass().getName());
            }
            PackagePart packagePart = queuedPackageParts.get(packagePartIndex);
            if (packagePart == null) {
                throw new IOException("Unknown package part index '" + packagePartIndex
                        + "' in indexed writer plug-in: " + indexedWriter.getClass().getName());
            }
            if (indexedWriter.getProperties() == null) {
                throw new IOException("Missing XML element in indexed writer plug-in: "
                        + indexedWriter.getClass().getName());
            }
            appendXmlToPackagePart(indexedWriter.getProperties(), packagePart);
        }
    }

    private void handlePackageRegistryQueuePlugins() throws IOException {
        for (PluginLoader.QueuePlugin<Plugin> queuePlugin
                : PluginLoader.getQueuePlugins(PluginUUID.WRITER_PACKAGE_REGISTRY_QUEUE, Plugin.class)) {
            if (!(queuePlugin.plugin() instanceof PluginPackageRegistry packageRegistry)) {
                continue;
            }
            packageRegistry.init(this);
            packageRegistry.execute();
            int count = validatePackageRegistryPlugin(packageRegistry);
            for (int index = 0; index < count; index++) {
                validatePackageRegistryEntry(packageRegistry, index);
                registerPackagePart(
                        packageRegistry.getArePackagePartsRoot().get(index)
                                ? PackagePartType.ROOT
                                : PackagePartType.OTHER,
                        packageRegistry.getOrderNumbers().get(index),
                        new DocumentPath(
                                packageRegistry.getPackagePartFileNames().get(index),
                                packageRegistry.getPackagePartPaths().get(index)
                        ),
                        packageRegistry.getContentTypes().get(index),
                        packageRegistry.getRelationshipTypes().get(index),
                        packageRegistry.getUniquePackagePartIndices().get(index),
                        packageRegistry.getPackagePartRelationships().get(index)
                );
            }
        }
    }

    private static int validatePackageRegistryPlugin(PluginPackageRegistry plugin) throws IOException {
        if (plugin.getOrderNumbers() == null
                || plugin.getArePackagePartsRoot() == null
                || plugin.getContentTypes() == null
                || plugin.getPackagePartFileNames() == null
                || plugin.getPackagePartPaths() == null
                || plugin.getRelationshipTypes() == null
                || plugin.getUniquePackagePartIndices() == null
                || plugin.getPackagePartRelationships() == null) {
            throw new IOException("Null collection in package registry plug-in: "
                    + plugin.getClass().getName());
        }
        int count = plugin.getOrderNumbers().size();
        if (plugin.getArePackagePartsRoot().size() != count
                || plugin.getContentTypes().size() != count
                || plugin.getPackagePartFileNames().size() != count
                || plugin.getPackagePartPaths().size() != count
                || plugin.getRelationshipTypes().size() != count
                || plugin.getUniquePackagePartIndices().size() != count
                || plugin.getPackagePartRelationships().size() != count) {
            throw new IOException("Inconsistent package registry plug-in detected: "
                    + plugin.getClass().getName());
        }
        return count;
    }

    private void validatePackageRegistryEntry(PluginPackageRegistry plugin, int index) throws IOException {
        String uniqueIndex = plugin.getUniquePackagePartIndices().get(index);
        if (uniqueIndex == null || uniqueIndex.isBlank()) {
            throw new IOException("Blank package part index in package registry plug-in: "
                    + plugin.getClass().getName());
        }
        boolean duplicate = packagePartDefinitions.stream().anyMatch(
                definition -> uniqueIndex.equals(definition.getUniquePackagePartIndex()));
        if (duplicate) {
            throw new IOException("Duplicate package part index '" + uniqueIndex
                    + "' in package registry plug-in: " + plugin.getClass().getName());
        }
        if (isBlank(plugin.getPackagePartPaths().get(index))
                || isBlank(plugin.getPackagePartFileNames().get(index))
                || isBlank(plugin.getContentTypes().get(index))
                || isBlank(plugin.getRelationshipTypes().get(index))) {
            throw new IOException("Invalid package part definition in package registry plug-in: "
                    + plugin.getClass().getName());
        }
        validatePackagePartRelationships(plugin, index);
    }

    private static void validatePackagePartRelationships(PluginPackageRegistry plugin, int index)
            throws IOException {
        List<PluginPackageRelationship> relationships = plugin.getPackagePartRelationships().get(index);
        if (relationships == null) {
            throw new IOException("Null package relationship collection in package registry plug-in: "
                    + plugin.getClass().getName());
        }
        Set<String> relationshipIds = new HashSet<>();
        for (PluginPackageRelationship relationship : relationships) {
            validatePackagePartRelationship(plugin, relationship, relationshipIds);
        }
    }

    private static void validatePackagePartRelationship(
            PluginPackageRegistry plugin,
            PluginPackageRelationship relationship,
            Set<String> relationshipIds
    ) throws IOException {
        String pluginName = plugin.getClass().getName();
        if (relationship == null) {
            throw new IOException("Null package relationship in package registry plug-in: " + pluginName);
        }
        String relationshipId = relationship.getRelationshipId();
        if (isBlank(relationshipId)) {
            throw new IOException("Blank package relationship ID in package registry plug-in: " + pluginName);
        }
        if (!NC_NAME.matcher(relationshipId).matches()) {
            throw new IOException("Invalid package relationship ID '" + relationshipId
                    + "' in package registry plug-in: " + pluginName);
        }
        if (!relationshipIds.add(relationshipId)) {
            throw new IOException("Duplicate package relationship ID '" + relationshipId
                    + "' in package registry plug-in: " + pluginName);
        }

        URI relationshipType = parseUri(
                relationship.getRelationshipType(),
                "Invalid package relationship type in package registry plug-in: " + pluginName
        );
        if (!relationshipType.isAbsolute()) {
            throw new IOException("Invalid package relationship type in package registry plug-in: " + pluginName);
        }
        URI target = parseUri(
                relationship.getTarget(),
                "Invalid package relationship target in package registry plug-in: " + pluginName
        );
        RelationshipInfo.TargetMode targetMode = relationship.getTargetMode();
        if (targetMode == null) {
            throw new IOException("Invalid package relationship target mode in package registry plug-in: "
                    + pluginName);
        }
        boolean rootRelativeTarget = relationship.getTarget().startsWith("/");
        if (targetMode == RelationshipInfo.TargetMode.INTERNAL
                && relationship.getTarget().startsWith("//")) {
            throw new IOException("Network-path internal package relationship target in package registry plug-in: "
                    + pluginName);
        }
        if (targetMode == RelationshipInfo.TargetMode.INTERNAL
                && target.isAbsolute()
                && !rootRelativeTarget) {
            throw new IOException("Absolute internal package relationship target in package registry plug-in: "
                    + pluginName);
        }
    }

    private static URI parseUri(String value, String message) throws IOException {
        if (isBlank(value)) {
            throw new IOException(message);
        }
        try {
            return new URI(value);
        } catch (URISyntaxException exception) {
            throw new IOException(message, exception);
        }
    }

    private void writePackage(OutputStream stream) throws IOException {
        ZipOutputStream zip = new ZipOutputStream(new NonClosingOutputStream(stream), StandardCharsets.UTF_8);
        try {
            writeZipEntry(zip, CONTENT_TYPES_PATH, createContentTypesXml());
            writeZipEntry(zip, ROOT_RELATIONSHIPS_PATH, createRelationshipsXml(rootRelationships));
            for (PackagePart part : packagePartsByPath.values()) {
                writeZipEntry(zip, part.path(), part.content());
                if (!part.relationships().isEmpty()) {
                    writeZipEntry(
                            zip,
                            getRelationshipPartPath(part.path()),
                            createRelationshipsXml(part.relationships())
                    );
                }
            }
        } catch (IOException | RuntimeException | Error failure) {
            closeAfterFailure(zip, failure);
            throw failure;
        }
        zip.close();
    }

    private static void closeAfterFailure(Closeable stream, Throwable failure) {
        try {
            stream.close();
        } catch (IOException | RuntimeException | Error closeFailure) {
            if (closeFailure != failure) {
                failure.addSuppressed(closeFailure);
            }
        }
    }

    private byte[] createContentTypesXml() throws IOException {
        XmlElement types = XmlElement.createElement("Types");
        types.addDefaultXmlNameSpace(CONTENT_TYPES_NAMESPACE);
        XmlElement relationshipsDefault = types.addChildElement("Default");
        relationshipsDefault.addAttribute("Extension", "rels");
        relationshipsDefault.addAttribute("ContentType", RELATIONSHIPS_CONTENT_TYPE);
        XmlElement xmlDefault = types.addChildElement("Default");
        xmlDefault.addAttribute("Extension", "xml");
        xmlDefault.addAttribute("ContentType", XML_CONTENT_TYPE);
        for (PackagePart part : packagePartsByPath.values()) {
            XmlElement override = types.addChildElement("Override");
            override.addAttribute("PartName", "/" + part.path());
            override.addAttribute("ContentType", part.contentType());
        }
        return serializeXml(types);
    }

    private static byte[] createRelationshipsXml(List<PackageRelationship> relationships) throws IOException {
        XmlElement root = XmlElement.createElement("Relationships");
        root.addDefaultXmlNameSpace(RELATIONSHIPS_NAMESPACE);
        for (PackageRelationship relationship : relationships) {
            XmlElement element = root.addChildElement("Relationship");
            element.addAttribute("Id", relationship.id());
            element.addAttribute("Type", relationship.type());
            element.addAttribute("Target", relationship.target());
            if (relationship.targetMode() == RelationshipInfo.TargetMode.EXTERNAL) {
                element.addAttribute("TargetMode", "External");
            }
        }
        return serializeXml(root);
    }

    private static void appendXmlToPackagePart(XmlElement rootElement, PackagePart packagePart) throws IOException {
        if (rootElement == null) {
            throw new IOException("A writer plug-in returned no XML element for package part " + packagePart.path());
        }
        packagePart.setContent(serializeXml(rootElement));
    }

    private static byte[] serializeXml(XmlElement rootElement) throws IOException {
        try (ByteArrayOutputStream stream = new ByteArrayOutputStream()) {
            stream.write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    .getBytes(StandardCharsets.UTF_8));
            XMLStreamWriter writer = XMLOutputFactory.newFactory()
                    .createXMLStreamWriter(stream, StandardCharsets.UTF_8.name());
            rootElement.writeTo(writer);
            writer.flush();
            writer.close();
            return stream.toByteArray();
        } catch (XMLStreamException exception) {
            throw new IOException("Could not serialize an XLSX XML part", exception);
        }
    }

    private static void writeZipEntry(ZipOutputStream zip, String path, byte[] content) throws IOException {
        ZipEntry entry = new ZipEntry(path);
        zip.putNextEntry(entry);
        zip.write(content);
        zip.closeEntry();
    }

    private PackagePart getPackagePart(DocumentPath documentPath) throws IOException {
        Map<String, PackagePart> pathParts = packageParts.get(documentPath.getPath());
        PackagePart part = pathParts == null ? null : pathParts.get(documentPath.getFilename());
        if (part == null) {
            throw new IOException("Package part was not registered: " + documentPath.getFullPath());
        }
        return part;
    }

    private static String normalizePartPath(String path) throws IOException {
        String normalized = path.replace('\\', '/');
        while (normalized.startsWith("/")) {
            normalized = normalized.substring(1);
        }
        if (normalized.isBlank() || normalized.endsWith("/")) {
            throw new IOException("Invalid package part path '" + path + "'");
        }
        for (String segment : normalized.split("/")) {
            if (segment.isBlank() || ".".equals(segment) || "..".equals(segment)) {
                throw new IOException("Invalid package part path '" + path + "'");
            }
        }
        return normalized;
    }

    private static String getRelationshipPartPath(String partPath) {
        int separator = partPath.lastIndexOf('/');
        if (separator < 0) {
            return "_rels/" + partPath + ".rels";
        }
        return partPath.substring(0, separator + 1)
                + "_rels/"
                + partPath.substring(separator + 1)
                + ".rels";
    }

    private static void validateFeatureUuid(String uuid) {
        if (uuid == null || uuid.isBlank()) {
            throw new IllegalArgumentException("The feature UUID must not be null, empty or whitespace");
        }
        // TODO: Add additional validation if writer feature UUIDs become centrally registered.
    }

    private void resetWritingState() {
        rootPackageIndex = 1;
        xlPackageIndex = 1;
        packagePartDefinitions.clear();
        packageParts.clear();
        packagePartsByPath.clear();
        worksheetPaths.clear();
        preparedWriterFeatures.clear();
        queuedPackageParts.clear();
        rootRelationships.clear();
        sharedStringWriter = null;
    }

    private static boolean isBlank(String value) {
        return value == null || value.isBlank();
    }

    private record PackagePartCreation(PackagePart part, String relationshipId) {
    }

    private record PackageRelationship(
            String id, String type, String target, RelationshipInfo.TargetMode targetMode
    ) {
    }

    private static final class PackagePart {
        private final String path;
        private final String contentType;
        private final List<PackageRelationship> relationships;
        private byte[] content;

        private PackagePart(
                String path,
                String contentType,
                List<PackageRelationship> relationships,
                byte[] content
        ) {
            this.path = path;
            this.contentType = contentType;
            this.relationships = relationships;
            this.content = content;
        }

        private String path() {
            return path;
        }

        private String contentType() {
            return contentType;
        }

        private List<PackageRelationship> relationships() {
            return relationships;
        }

        private byte[] content() {
            return content;
        }

        private void setContent(byte[] content) {
            this.content = content;
        }
    }

    private static final class NonClosingOutputStream extends FilterOutputStream {
        private NonClosingOutputStream(OutputStream outputStream) {
            super(outputStream);
        }

        @Override
        public void write(byte[] bytes, int offset, int length) throws IOException {
            out.write(bytes, offset, length);
        }

        @Override
        public void close() throws IOException {
            flush();
        }
    }
}

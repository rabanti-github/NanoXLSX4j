/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.Closeable;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.concurrent.CompletableFuture;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.annotations.InternalApi;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipCatalog;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo.TargetMode;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DiscoveryPackageReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginBaseReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginPackageReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginQueueReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReadProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PluginReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.SharedStringReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

/** Coordinates relationship discovery, document readers and read plug-ins for an XLSX archive. */
@InternalApi
public final class XlsxReader implements Closeable {

    private final String filePath;
    private final ReaderOptions options;
    private InputStream inputStream;
    private final ClassLoader pluginClassLoader = Thread.currentThread().getContextClassLoader();

    private XlsxReader(String filePath, ReaderOptions options) {
        this.filePath = filePath;
        this.options = options == null ? new ReaderOptions() : options;
    }

    /** Takes ownership of the input stream and consumes it once. */
    private XlsxReader(InputStream inputStream, ReaderOptions options) {
        this.filePath = null;
        this.inputStream = inputStream;
        this.options = options == null ? new ReaderOptions() : options;
    }

    public static Workbook load(String filename, ReaderOptions options) throws IOException {
        return new XlsxReader(filename, options).readAndClose();
    }

    public static Workbook load(InputStream stream, ReaderOptions options) throws IOException {
        return new XlsxReader(stream, options).readAndClose();
    }

    public static CompletableFuture<Workbook> loadAsync(String filename, ReaderOptions options) {
        return new XlsxReader(filename, options).readAsync();
    }

    public static CompletableFuture<Workbook> loadAsync(InputStream stream, ReaderOptions options) {
        return new XlsxReader(stream, options).readAsync();
    }

    private Workbook readAndClose() throws IOException {
        try (this) {
            return read();
        }
    }

    private Workbook read() throws IOException {
        try {
            if (inputStream != null) {
                return readStream();
            } else if (filePath != null && !filePath.isEmpty()) {
                Workbook workbook = readFile(Path.of(filePath));
                workbook.setFilename(filePath);
                return workbook;
            } else {
                throw new IOException("No valid stream or file path was provided to open");
            }
        } catch (UncheckedIOException exception) {
            throw exception.getCause();
        } catch (NotSupportedContentException exception) {
            throw exception;
        } catch (RuntimeException exception) {
            throw new IOException("There was an error while reading an XLSX file.", exception);
        }
    }

    private CompletableFuture<Workbook> readAsync() {
        // Keep the I/O task independent of cancellation of the returned future so it still closes its input.
        CompletableFuture<Workbook> result = new CompletableFuture<>();
        CompletableFuture.runAsync(() -> {
            try {
                result.complete(readAndClose());
            } catch (IOException exception) {
                result.completeExceptionally(new UncheckedIOException(exception));
            } catch (RuntimeException | Error failure) {
                result.completeExceptionally(failure);
            }
        });
        return result;
    }

    private Workbook readStream() throws IOException {
        InputStream source = inputStream;
        inputStream = null;
        // ZipFile needs random access. Keep the compressed archive on disk for stream inputs.
        Path temporary = null;
        try {
            try (source) {
                temporary = Files.createTempFile("nanoxlsx-reader-", ".xlsx");
                Files.copy(source, temporary, StandardCopyOption.REPLACE_EXISTING);
            }
        } catch (IOException | RuntimeException | Error failure) {
            if (temporary != null) {
                deleteAfterFailure(temporary, failure);
            }
            throw failure;
        }
        Path stagedArchive = temporary;
        try (Closeable cleanup = () -> Files.deleteIfExists(stagedArchive)) {
            return readFile(temporary);
        }
    }

    private static void deleteAfterFailure(Path path, Throwable failure) {
        try {
            Files.deleteIfExists(path);
        } catch (IOException cleanupFailure) {
            failure.addSuppressed(cleanupFailure);
        }
    }

    private Workbook readFile(Path path) throws IOException {
        try (ZipFile archive = new ZipFile(path.toFile())) {
            if (pluginClassLoader == null) {
                PluginLoader.initialize();
            } else {
                PluginLoader.initialize(pluginClassLoader);
            }
            return readArchive(archive);
        }
    }

    private Workbook readArchive(ZipFile archive) throws IOException {
        Workbook target = new Workbook(false);
        target.setImportInProgress(true);
        try {
            var discovery = PluginLoader.getPlugin(
                    PluginUUID.DISCOVERY_READER,
                    ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DiscoveryReader.class, new DiscoveryReader()
            );
            discovery.init(archive, target, options);
            discovery.execute();
            RelationshipCatalog catalog = target.getAuxiliaryData().getData(
                    PluginUUID.DISCOVERY_READER, PluginUUID.DISCOVERY_CATALOG_ENTITY, RelationshipCatalog.class);
            if (catalog == null) {
                throw new IOException("The relationship discovery reader did not provide a relationship catalog.");
            }

            runQueue(PluginUUID.READER_PACKAGE_REGISTRY_QUEUE, archive, catalog, target);
            runQueue(PluginUUID.READER_PREPENDING_QUEUE, archive, catalog, target);

            WorkbookReader workbookFallback = new WorkbookReader();
            PluginBaseReader workbookReader = PluginLoader.getPlugin(
                    PluginUUID.WORKBOOK_READER, PluginBaseReader.class, workbookFallback);
            RelationshipInfo workbookPart = findRelationship(
                    catalog, "",
                    documentType(workbookReader, workbookFallback.getDocumentType()), true
            );
            ZipEntry workbookEntry = requiredEntry(archive, workbookPart);
            String workbookPath = workbookPart.resolvedTargetPath();

            SharedStringReader sharedStrings = PluginLoader.getPlugin(
                    PluginUUID.SHARED_STRINGS_READER, SharedStringReader.class, new SharedStringsReader());
            RelationshipInfo stringsPart = findRelationship(
                    catalog, workbookPath, sharedStrings.getDocumentType(), false);
            if (stringsPart != null) {
                runReader(
                        sharedStrings, archive, requiredEntry(archive, stringsPart), target,
                        PluginLoader.hasQueuePlugins(PluginUUID.SHARED_STRINGS_INLINE_READER)
                );
            }
            readDocument(
                    archive, catalog, target, workbookPath, new ThemeReader(),
                    PluginUUID.THEME_READER, PluginUUID.THEME_INLINE_READER, false
            );
            readDocument(
                    archive, catalog, target, workbookPath, new StyleReader(),
                    PluginUUID.STYLE_READER, PluginUUID.STYLE_INLINE_READER, true
            );
            runReader(
                    workbookReader, archive, workbookEntry, target,
                    PluginLoader.hasQueuePlugins(PluginUUID.WORKBOOK_INLINE_READER)
            );

            readDocument(
                    archive, catalog, target, "", new MetadataAppReader(),
                    PluginUUID.METADATA_APP_READER, PluginUUID.METADATA_APP_INLINE_READER, false
            );
            readDocument(
                    archive, catalog, target, "", new MetadataCoreReader(),
                    PluginUUID.METADATA_CORE_READER, PluginUUID.METADATA_CORE_INLINE_READER, false
            );
            readLegacyRelationships(archive, workbookPath, target);

            readWorksheets(archive, catalog, target, workbookPath, stringsPart == null ? null : sharedStrings);
            if (target.getWorksheets().isEmpty()) {
                throw new IOException("No worksheet was found in the workbook");
            }
            runQueue(PluginUUID.READER_APPENDING_QUEUE, archive, catalog, target);
            runProcessor(
                    PluginLoader.getPlugin(
                            PluginUUID.FINALIZING_PROCESSOR, PluginReadProcessor.class, new FinalizingProcessor()),
                    target
            );
            target.getAuxiliaryData().clearTemporaryData();
            return target;
        } finally {
            target.setImportInProgress(false);
        }
    }

    private void readDocument(
            ZipFile archive, RelationshipCatalog catalog, Workbook target, String source,
            DocumentReader fallback, String readerUuid, String queueUuid, boolean required
    )
            throws IOException {
        PluginBaseReader reader = PluginLoader.getPlugin(readerUuid, PluginBaseReader.class, fallback);
        RelationshipInfo part = findRelationship(
                catalog, source, documentType(reader, fallback.getDocumentType()),
                required
        );
        if (part != null) {
            runReader(reader, archive, requiredEntry(archive, part), target, PluginLoader.hasQueuePlugins(queueUuid));
        }
    }

    private void readWorksheets(
            ZipFile archive, RelationshipCatalog catalog, Workbook target,
            String workbookPath, SharedStringReader sharedStrings
    ) throws IOException {
        var reader = PluginLoader.getPlugin(
                PluginUUID.WORKSHEET_READER,
                ch.rabanti.nanoxlsx4j.internal.interfaces.reader.WorksheetReader.class, new WorksheetReader()
        );
        reader.setSharedStrings(sharedStrings == null ? null : sharedStrings.getSharedStrings());
        boolean hasInlineReaders = PluginLoader.hasQueuePlugins(PluginUUID.WORKSHEET_INLINE_READER);
        for (int index = 0; ; index++) {
            WorksheetDefinition definition = target.getAuxiliaryData().getData(
                    PluginUUID.WORKBOOK_READER, PluginUUID.WORKSHEET_DEFINITION_ENTITY, index,
                    WorksheetDefinition.class
            );
            if (definition == null) {
                return;
            }
            RelationshipInfo part = catalog.getBySourceAndId(workbookPath, definition.getRelId());
            if (part == null) {
                throw new IOException("The relationship target of the worksheet with RelID "
                        + definition.getRelId() + " was not found");
            }
            reader.setCurrentWorksheetId(index);
            runReader(reader, archive, requiredEntry(archive, part), target, hasInlineReaders);
        }
    }

    private void readLegacyRelationships(ZipFile archive, String workbookPath, Workbook target) throws IOException {
        PluginBaseReader replacement = PluginLoader.getPlugin(
                PluginUUID.RELATIONSHIP_READER, PluginBaseReader.class, null);
        boolean hasInlineReaders = PluginLoader.hasQueuePlugins(PluginUUID.RELATIONSHIP_INLINE_READER);
        if (replacement == null && !hasInlineReaders) {
            return;
        }
        int slash = workbookPath.lastIndexOf('/') + 1;
        ZipEntry entry = archive.getEntry(workbookPath.substring(0, slash) + "_rels/"
                + workbookPath.substring(slash) + ".rels");
        if (replacement != null) {
            runReader(replacement, archive, entry, target, hasInlineReaders);
        } else if (entry != null) {
            new ReaderPluginHandler.EntryReplay(archive, entry)
                    .handle(null, target, PluginUUID.RELATIONSHIP_INLINE_READER, options, null);
        }
    }

    private void runQueue(String queueUuid, ZipFile archive, RelationshipCatalog catalog, Workbook target)
            throws IOException {
        for (var queued : PluginLoader.getQueuePlugins(queueUuid, PluginReader.class)) {
            PluginReader plugin = queued.plugin();
            if (plugin instanceof DiscoveryPackageReader discovery) {
                for (RelationshipInfo relationship : catalog.getByType(discovery.getDocumentType())) {
                    ZipEntry entry = entryFor(archive, relationship);
                    if (entry != null) {
                        discovery.setCurrentRelationshipInfo(relationship);
                        runReader(discovery, archive, entry, target, false);
                    }
                }
            } else if (plugin instanceof PluginQueueReader reader) {
                String path = reader instanceof PluginPackageReader packageReader
                        ? packageReader.getStreamEntryName() : null;
                boolean hasPath = path != null && !path.isEmpty();
                ZipEntry entry = hasPath ? archive.getEntry(path) : null;
                if (!hasPath || entry != null && !entry.isDirectory()) {
                    runReader(reader, archive, entry, target, false);
                }
            } else if (plugin instanceof PluginReadProcessor processor) {
                runProcessor(processor, target);
            }
        }
    }

    private void runProcessor(PluginReadProcessor processor, Workbook target) {
        processor.init(target, options, ReaderPluginHandler::handleInlineQueueProcessorPlugins);
        processor.execute();
    }

    private void runReader(
            PluginBaseReader reader, ZipFile archive, ZipEntry entry, Workbook target,
            boolean hasInlineReaders
    ) throws IOException {
        try (InputStream stream = entry == null ? null : archive.getInputStream(entry)) {
            InlineReaderHandler callback = hasInlineReaders && entry != null
                    ? new ReaderPluginHandler.EntryReplay(archive, entry) : null;
            reader.init(stream, target, options, callback);
            reader.execute();
        }
    }

    private static String documentType(PluginBaseReader reader, String fallback) {
        String type = reader instanceof DocumentReader document ? document.getDocumentType() : null;
        return type == null || type.isEmpty() ? fallback : type;
    }

    private static RelationshipInfo findRelationship(
            RelationshipCatalog catalog, String source, String type,
            boolean required
    ) throws IOException {
        for (RelationshipInfo part : catalog.getByType(type)) {
            if (part.targetMode() == TargetMode.INTERNAL && source.equals(part.sourcePartPath())) {
                return part;
            }
        }
        if (required) {
            String description = source.isEmpty() ? "the package root" : "'" + source + "'";
            throw new IOException("The required relationship type '" + type + "' was not found for " + description);
        }
        return null;
    }

    private static ZipEntry entryFor(ZipFile archive, RelationshipInfo part) {
        String path = part.resolvedTargetPath();
        if (part.targetMode() != TargetMode.INTERNAL || path == null || path.isEmpty()) {
            return null;
        }
        ZipEntry entry = archive.getEntry(path);
        // ZipFile may fall back to a directory with a trailing slash when looking up a name.
        return entry != null && !entry.isDirectory() && path.equals(entry.getName()) ? entry : null;
    }

    private static ZipEntry requiredEntry(ZipFile archive, RelationshipInfo part) throws IOException {
        ZipEntry entry = entryFor(archive, part);
        if (entry == null) {
            throw new IOException("The relationship target entry '" + part.resolvedTargetPath()
                    + "' was not found in the archive");
        }
        return entry;
    }

    @Override
    public void close() throws IOException {
        if (inputStream != null) {
            InputStream source = inputStream;
            inputStream = null;
            source.close();
        }
    }
}

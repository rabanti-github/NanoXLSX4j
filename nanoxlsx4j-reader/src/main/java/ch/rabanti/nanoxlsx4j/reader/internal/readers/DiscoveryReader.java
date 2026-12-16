/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.net.URI;
import java.net.URISyntaxException;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.Enumeration;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamReader;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipCatalog;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipDiscoveryIssue;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo;
import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo.TargetMode;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Discovers relationship information before the document readers execute. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.DISCOVERY_READER)
class DiscoveryReader implements ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DiscoveryReader {

    private static final String RELATIONSHIPS_NAMESPACE =
            "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final Pattern NC_NAME = Pattern.compile(
            "[\\p{L}_][\\p{L}\\p{N}\\p{M}._\\-\\u00B7\\u203F\\u2040]*");

    private ZipFile archive;
    private Workbook workbook;
    private Options options;

    /** Creates a discovery reader. */
    DiscoveryReader() {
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
    public void init(ZipFile archive, Workbook workbook, Options readerOptions) {
        this.archive = archive;
        this.workbook = workbook;
        this.options = readerOptions;
    }

    @Override
    public void execute() {
        if (archive == null) {
            throw discoveryException(
                    null, null,
                    "The discovery reader was not initialized with a ZIP archive.", null, false
            );
        }
        if (workbook == null) {
            throw discoveryException(
                    null, null,
                    "The discovery reader was not initialized with a workbook.", null, false
            );
        }
        RelationshipCatalog catalog = discoverRelationships();
        workbook.getAuxiliaryData().setData(
                PluginUUID.DISCOVERY_READER, PluginUUID.DISCOVERY_CATALOG_ENTITY, catalog);
    }

    private RelationshipCatalog discoverRelationships() {
        RelationshipCatalog catalog = new RelationshipCatalog();
        List<ZipEntry> entries = new ArrayList<>();
        Enumeration<? extends ZipEntry> archiveEntries = archive.entries();
        while (archiveEntries.hasMoreElements()) {
            ZipEntry entry = archiveEntries.nextElement();
            if (isPotentialRelationshipPart(entry.getName())) {
                entries.add(entry);
            }
        }
        entries.sort(Comparator.comparing(ZipEntry::getName));

        for (ZipEntry entry : entries) {
            SourcePartResult sourcePart = tryGetSourcePartPath(entry.getName());
            if (sourcePart.error() != null) {
                handlePartIssue(catalog, entry.getName(), sourcePart.error(), null);
                continue;
            }
            discoverRelationshipPart(entry, sourcePart.path(), catalog);
        }
        return catalog;
    }

    private void discoverRelationshipPart(
            ZipEntry entry, String sourcePartPath, RelationshipCatalog catalog) {
        List<RelationshipInfo> partRelationships = new ArrayList<>();
        List<RelationshipDiscoveryIssue> partIssues = new ArrayList<>();
        Set<String> relationshipIds = new HashSet<>();
        try (InputStream stream = archive.getInputStream(entry)) {
            XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(stream);
            try {
                boolean rootFound = false;
                int depth = -1;
                while (reader.hasNext()) {
                    int event = reader.next();
                    if (event == XMLStreamConstants.START_ELEMENT) {
                        depth++;
                        if (!rootFound) {
                            if (depth != 0 || !"Relationships".equals(reader.getLocalName())
                                    || !RELATIONSHIPS_NAMESPACE.equals(reader.getNamespaceURI())) {
                                throw new IllegalArgumentException(
                                        "The relationship part has an invalid root element.");
                            }
                            rootFound = true;
                            continue;
                        }
                        if (depth != 1 || !"Relationship".equals(reader.getLocalName())
                                || !RELATIONSHIPS_NAMESPACE.equals(reader.getNamespaceURI())) {
                            throw new IllegalArgumentException(
                                    "The relationship part contains an invalid element.");
                        }
                        RelationshipInfo relationship = parseRelationship(
                                reader, entry.getName(), sourcePartPath, partIssues);
                        if (relationship == null) {
                            continue;
                        }
                        if (!relationshipIds.add(relationship.id())) {
                            String reason =
                                    "The relationship identifier is duplicated within its source part.";
                            if (isStrictValidation()) {
                                throw createDiscoveryException(
                                        entry.getName(), relationship.id(), reason, null);
                            }
                            partIssues.add(new RelationshipDiscoveryIssue(
                                    entry.getName(), relationship.id(), reason));
                            continue;
                        }
                        partRelationships.add(relationship);
                    } else if (event == XMLStreamConstants.END_ELEMENT) {
                        depth--;
                    }
                }
            } finally {
                reader.close();
            }
        } catch (UncheckedIOException exception) {
            throw exception;
        } catch (Exception exception) {
            handlePartIssue(
                    catalog, entry.getName(), "The relationship part could not be parsed.", exception);
            return;
        }

        for (RelationshipInfo relationship : partRelationships) {
            if (!catalog.tryAdd(relationship)) {
                String reason = "The relationship identifier is duplicated within its source part.";
                if (isStrictValidation()) {
                    throw createDiscoveryException(entry.getName(), relationship.id(), reason, null);
                }
                catalog.addIssue(new RelationshipDiscoveryIssue(
                        entry.getName(), relationship.id(), reason));
            }
        }
        for (RelationshipDiscoveryIssue issue : partIssues) {
            catalog.addIssue(issue);
        }
    }

    private RelationshipInfo parseRelationship(
            XMLStreamReader reader,
            String relationshipPartPath,
            String sourcePartPath,
            List<RelationshipDiscoveryIssue> issues
    ) {
        String id = reader.getAttributeValue(null, "Id");
        String type = reader.getAttributeValue(null, "Type");
        String target = reader.getAttributeValue(null, "Target");
        String targetModeValue = reader.getAttributeValue(null, "TargetMode");
        String reason = validateRequiredAttributes(id, type, target);
        if (reason != null) {
            return handleRelationshipIssue(relationshipPartPath, id, reason, issues, null);
        }
        if (!NC_NAME.matcher(id).matches()) {
            return handleRelationshipIssue(
                    relationshipPartPath, id,
                    "The relationship identifier is not a valid XML NCName.", issues, null
            );
        }

        URI typeUri;
        URI targetUri;
        try {
            typeUri = new URI(type);
        } catch (URISyntaxException exception) {
            return handleRelationshipIssue(
                    relationshipPartPath, id,
                    "The relationship type is not an absolute URI.", issues, exception
            );
        }
        if (!typeUri.isAbsolute()) {
            return handleRelationshipIssue(
                    relationshipPartPath, id,
                    "The relationship type is not an absolute URI.", issues, null
            );
        }
        try {
            targetUri = new URI(target);
        } catch (URISyntaxException exception) {
            return handleRelationshipIssue(
                    relationshipPartPath, id,
                    "The relationship target is not a valid URI reference.", issues, exception
            );
        }

        TargetMode targetMode;
        if (targetModeValue == null || targetModeValue.isEmpty() || "Internal".equals(targetModeValue)) {
            targetMode = TargetMode.INTERNAL;
        } else if ("External".equals(targetModeValue)) {
            targetMode = TargetMode.EXTERNAL;
        } else {
            return handleRelationshipIssue(
                    relationshipPartPath, id,
                    "The relationship TargetMode is invalid.", issues, null
            );
        }

        String resolvedTargetPath = null;
        if (targetMode == TargetMode.INTERNAL) {
            boolean rootRelativeTarget = target.startsWith("/");
            if (target.startsWith("//")) {
                return handleRelationshipIssue(
                        relationshipPartPath, id,
                        "An internal relationship target cannot be a network-path reference.", issues, null
                );
            }
            if (targetUri.isAbsolute() && !rootRelativeTarget) {
                return handleRelationshipIssue(
                        relationshipPartPath, id,
                        "An internal relationship target cannot be an absolute URI.", issues, null
                );
            }
            try {
                URI sourceUri = new URI("/" + sourcePartPath);
                URI resolved = sourceUri.resolve(targetUri).normalize();
                String resolvedPath = resolved.getRawPath();
                if (resolved.isAbsolute() || resolvedPath == null
                        || resolvedPath.equals("/..") || resolvedPath.startsWith("/../")) {
                    throw new URISyntaxException(target, "Target resolves outside the package root");
                }
                resolvedTargetPath = resolvedPath.startsWith("/")
                        ? resolvedPath.substring(1) : resolvedPath;
            } catch (URISyntaxException exception) {
                return handleRelationshipIssue(
                        relationshipPartPath, id,
                        "The relationship target is not a valid URI reference.", issues, exception
                );
            }
        }

        return new RelationshipInfo(
                id, type, target, targetMode, relationshipPartPath, sourcePartPath, resolvedTargetPath);
    }

    private RelationshipInfo handleRelationshipIssue(
            String relationshipPartPath,
            String relationshipId,
            String reason,
            List<RelationshipDiscoveryIssue> issues,
            Exception cause
    ) {
        if (isStrictValidation()) {
            throw createDiscoveryException(relationshipPartPath, relationshipId, reason, cause);
        }
        issues.add(new RelationshipDiscoveryIssue(relationshipPartPath, relationshipId, reason));
        return null;
    }

    private void handlePartIssue(
            RelationshipCatalog catalog, String relationshipPartPath, String reason, Exception cause) {
        if (isStrictValidation()) {
            throw createDiscoveryException(relationshipPartPath, null, reason, cause);
        }
        catalog.addIssue(new RelationshipDiscoveryIssue(relationshipPartPath, null, reason));
    }

    private static String validateRequiredAttributes(String id, String type, String target) {
        if (id == null || id.isBlank()) {
            return "The relationship Id attribute is missing or empty.";
        }
        if (type == null || type.isBlank()) {
            return "The relationship Type attribute is missing or empty.";
        }
        if (target == null || target.isBlank()) {
            return "The relationship Target attribute is missing or empty.";
        }
        return null;
    }

    private static boolean isPotentialRelationshipPart(String path) {
        return path != null && path.toLowerCase(java.util.Locale.ROOT).endsWith(".rels")
                && (path.startsWith("_rels/") || path.contains("/_rels/"));
    }

    private static SourcePartResult tryGetSourcePartPath(String relationshipPartPath) {
        try {
            URI partUri = new URI("/" + relationshipPartPath);
            if (partUri.getQuery() != null || partUri.getFragment() != null
                    || !("/" + relationshipPartPath).equals(partUri.getRawPath())) {
                throw new URISyntaxException(
                        relationshipPartPath, "The path does not round-trip as an OPC part URI");
            }
            if (partUri.isAbsolute() || relationshipPartPath.indexOf('\\') >= 0
                    || relationshipPartPath.startsWith("/")
                    || relationshipPartPath.contains("//")
                    || relationshipPartPath.contains("/./")
                    || relationshipPartPath.contains("/../")) {
                return new SourcePartResult(
                        null,
                        "The ZIP entry path is not a valid OPC relationship-part path."
                );
            }
            if ("_rels/.rels".equals(relationshipPartPath)) {
                return new SourcePartResult("", null);
            }
            int marker = relationshipPartPath.lastIndexOf("/_rels/");
            if (marker <= 0) {
                return new SourcePartResult(
                        null,
                        "The ZIP entry path is not a valid OPC relationship-part path."
                );
            }
            String prefix = relationshipPartPath.substring(0, marker);
            String fileName = relationshipPartPath.substring(marker + "/_rels/".length());
            if (fileName.isEmpty() || fileName.contains("/") || !fileName.endsWith(".rels")) {
                return new SourcePartResult(
                        null,
                        "The ZIP entry path is not a valid OPC relationship-part path."
                );
            }
            return new SourcePartResult(prefix + "/" + fileName.substring(0, fileName.length() - 5), null);
        } catch (Exception exception) {
            return new SourcePartResult(
                    null,
                    "The ZIP entry path is not a valid OPC relationship-part path: " + exception.getMessage()
            );
        }
    }

    private static UncheckedIOException createDiscoveryException(
            String relationshipPartPath, String relationshipId, String reason, Exception cause) {
        return discoveryException(relationshipPartPath, relationshipId, reason, cause, true);
    }

    private static UncheckedIOException discoveryException(
            String relationshipPartPath,
            String relationshipId,
            String reason,
            Exception cause,
            boolean includePartContext
    ) {
        String message = reason;
        if (includePartContext) {
            String relationshipContext = relationshipId == null ? "" : " (Id '" + relationshipId + "')";
            message = "The relationship part '" + relationshipPartPath + "'"
                    + relationshipContext + " is invalid. " + reason;
        }
        IOException ioException = cause == null
                ? new IOException(message) : new IOException(message, cause);
        return new UncheckedIOException(message, ioException);
    }

    private boolean isStrictValidation() {
        return options instanceof ReaderOptions readerOptions
                && readerOptions.getEnforceStrictValidation();
    }

    private record SourcePartResult(String path, String error) {
    }
}

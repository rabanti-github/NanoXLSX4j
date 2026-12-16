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

import javax.xml.stream.XMLStreamReader;

import ch.rabanti.nanoxlsx4j.Metadata;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reader for the core metadata document embedded in XLSX packages. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_CORE_READER)
class MetadataCoreReader implements DocumentReader {

    private static final String DOCUMENT_TYPE =
            "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    private static final String READ_ERROR_MESSAGE =
            "The XML entry could not be read from the input stream. Please see the cause.";

    private InputStream stream;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /** Creates a core metadata reader. */
    MetadataCoreReader() {
    }

    @Override
    public String getDocumentType() {
        return DOCUMENT_TYPE;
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
    public void setInlinePluginHandler(InlineReaderHandler inlinePluginHandler) {
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void init(
            InputStream stream,
            Workbook workbook,
            Options readerOptions,
            InlineReaderHandler inlinePluginHandler
    ) {
        this.stream = stream;
        this.workbook = workbook;
        this.options = readerOptions;
        this.inlinePluginHandler = inlinePluginHandler;
    }

    @Override
    public void execute() {
        try (InputStream input = stream) {
            Metadata metadata = workbook.getWorkbookMetadata();
            XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
            try {
                while (reader.hasNext()) {
                    reader.next();
                    if (XmlStreamUtils.isElement(reader, "Category")) {
                        metadata.setCategory(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "ContentStatus")) {
                        metadata.setContentStatus(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Creator")) {
                        metadata.setCreator(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Description")) {
                        metadata.setDescription(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Keywords")) {
                        metadata.setKeywords(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Subject")) {
                        metadata.setSubject(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Title")) {
                        metadata.setTitle(XmlStreamUtils.readElementText(reader));
                    }
                }
                if (inlinePluginHandler != null) {
                    inlinePluginHandler.handle(
                            input, workbook, PluginUUID.METADATA_CORE_INLINE_READER, options, null);
                }
            } finally {
                reader.close();
            }
        } catch (Exception exception) {
            throw new UncheckedIOException(READ_ERROR_MESSAGE, new IOException(exception));
        }
    }
}

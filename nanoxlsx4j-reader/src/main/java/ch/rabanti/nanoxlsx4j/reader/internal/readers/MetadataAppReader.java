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

/**
 * Reader for the application metadata document embedded in XLSX packages.
 */
@NanoXlsxPlugin(pluginUuid = PluginUUID.METADATA_APP_READER)
class MetadataAppReader implements DocumentReader {

    private static final String DOCUMENT_TYPE =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
    private static final String READ_ERROR_MESSAGE =
            "The XML entry could not be read from the input stream. Please see the cause.";

    private InputStream stream;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /**
     * Creates an application metadata reader.
     */
    MetadataAppReader() {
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
                    if (XmlStreamUtils.isElement(reader, "Application")) {
                        metadata.setApplication(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "AppVersion")) {
                        metadata.setApplicationVersion(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Company")) {
                        metadata.setCompany(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "Manager")) {
                        metadata.setManager(XmlStreamUtils.readElementText(reader));
                    } else if (XmlStreamUtils.isElement(reader, "HyperlinkBase")) {
                        metadata.setHyperlinkBase(XmlStreamUtils.readElementText(reader));
                    }
                }
                if (inlinePluginHandler != null) {
                    inlinePluginHandler.handle(
                            input, workbook, PluginUUID.METADATA_APP_INLINE_READER, options, null);
                }
            } finally {
                reader.close();
            }
        } catch (Exception exception) {
            throw new UncheckedIOException(READ_ERROR_MESSAGE, new IOException(exception));
        }
    }
}

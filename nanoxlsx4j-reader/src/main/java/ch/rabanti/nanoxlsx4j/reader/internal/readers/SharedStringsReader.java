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
import java.util.ArrayList;
import java.util.List;

import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.SharedStringReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reader for the shared-strings table of XLSX packages. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.SHARED_STRINGS_READER)
class SharedStringsReader implements SharedStringReader {

    private static final String DOCUMENT_TYPE =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";

    private final List<PhoneticInfo> phoneticInfo = new ArrayList<>();
    private final List<String> sharedStrings = new ArrayList<>();
    private boolean capturePhoneticCharacters;
    private InputStream stream;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /** Creates an empty shared-strings reader. */
    SharedStringsReader() {
    }

    @Override
    public String getDocumentType() {
        return DOCUMENT_TYPE;
    }

    @Override
    public List<String> getSharedStrings() {
        return sharedStrings;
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
        if (readerOptions instanceof ReaderOptions typedOptions) {
            capturePhoneticCharacters = typedOptions.getEnforcePhoneticCharacterImport();
        }
    }

    @Override
    public void execute() {
        try (InputStream input = stream) {
            StringBuilder builder = new StringBuilder();
            XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
            try {
                while (reader.hasNext()) {
                    reader.next();
                    if (!XmlStreamUtils.isElement(reader, "si")) {
                        continue;
                    }
                    builder.setLength(0);
                    readSharedString(reader, builder);
                    sharedStrings.add(capturePhoneticCharacters
                            ? processPhoneticCharacters(builder) : builder.toString());
                }
                if (inlinePluginHandler != null) {
                    inlinePluginHandler.handle(
                            input, workbook, PluginUUID.SHARED_STRINGS_INLINE_READER, options, null);
                }
            } finally {
                reader.close();
            }
        } catch (Exception exception) {
            throw new UncheckedIOException(
                    "The XML entry could not be read from the stream. Please see the cause.",
                    new IOException(exception)
            );
        }
    }

    private void readSharedString(XMLStreamReader reader, StringBuilder builder) throws XMLStreamException {
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT && reader.getLocalName().equalsIgnoreCase("si")) {
                return;
            }
            if (event != XMLStreamConstants.START_ELEMENT) {
                continue;
            }
            if (reader.getLocalName().equalsIgnoreCase("rPh")) {
                if (capturePhoneticCharacters) {
                    readPhoneticElement(reader);
                } else {
                    skipElement(reader);
                }
            } else if (reader.getLocalName().equalsIgnoreCase("t")) {
                String text = XmlStreamUtils.readElementText(reader);
                if (!text.isEmpty()) {
                    builder.append(text);
                }
            }
        }
        throw new XMLStreamException("Unexpected end of XML while reading a shared string item", reader.getLocation());
    }

    private void readPhoneticElement(XMLStreamReader reader) throws XMLStreamException {
        String start = reader.getAttributeValue(null, "sb");
        String end = reader.getAttributeValue(null, "eb");
        String text = null;
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT && reader.getLocalName().equalsIgnoreCase("rPh")) {
                break;
            }
            if (event == XMLStreamConstants.START_ELEMENT && reader.getLocalName().equalsIgnoreCase("t")) {
                text = XmlStreamUtils.readElementText(reader);
            }
        }
        if (text != null && !text.isEmpty()) {
            phoneticInfo.add(new PhoneticInfo(text, start, end));
        }
    }

    private String processPhoneticCharacters(StringBuilder builder) {
        if (phoneticInfo.isEmpty()) {
            return builder.toString();
        }
        String text = builder.toString();
        StringBuilder result = new StringBuilder();
        int currentTextIndex = 0;
        for (PhoneticInfo info : phoneticInfo) {
            int endIndex = info.startIndex() + info.length();
            result.append(text, currentTextIndex, endIndex);
            result.append('(').append(info.value()).append(')');
            currentTextIndex = endIndex;
        }
        result.append(text, currentTextIndex, text.length());
        phoneticInfo.clear();
        return result.toString();
    }

    private static void skipElement(XMLStreamReader reader) throws XMLStreamException {
        int depth = 1;
        while (depth > 0 && reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.START_ELEMENT) {
                depth++;
            } else if (event == XMLStreamConstants.END_ELEMENT) {
                depth--;
            }
        }
    }

    private record PhoneticInfo(String value, int startIndex, int length) {
        private PhoneticInfo(String value, String start, String end) {
            this(value, ParserUtils.parseInt(start), ParserUtils.parseInt(end) - ParserUtils.parseInt(start));
        }
    }
}

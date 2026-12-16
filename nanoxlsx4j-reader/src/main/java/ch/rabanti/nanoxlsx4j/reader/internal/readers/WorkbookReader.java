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

import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.w3c.dom.Document;
import org.w3c.dom.Element;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PasswordReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.DefinedNameDefinition;
import ch.rabanti.nanoxlsx4j.reader.internal.structures.WorksheetDefinition;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginLoader;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.utils.ParserUtils;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reader for the workbook document of XLSX packages. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.WORKBOOK_READER)
class WorkbookReader implements DocumentReader {

    private static final String DOCUMENT_TYPE =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    private InputStream stream;
    private PasswordReader passwordReader;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /** Creates a workbook reader. */
    WorkbookReader() {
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
        passwordReader = PluginLoader.getPlugin(
                PluginUUID.PASSWORD_READER, PasswordReader.class, new LegacyPasswordReader());
        passwordReader.init(PasswordType.WORKBOOK_PROTECTION, (ReaderOptions) readerOptions);
    }

    @Override
    public void execute() {
        try (InputStream input = stream) {
            XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
            try {
                while (reader.hasNext()) {
                    reader.next();
                    if (XmlStreamUtils.isElement(reader, "sheets")) {
                        readWorksheetInformation(reader);
                    } else if (XmlStreamUtils.isElement(reader, "bookViews")) {
                        readViewInformation(reader);
                    } else if (XmlStreamUtils.isElement(reader, "workbookProtection")) {
                        readProtectionInformation(reader);
                    } else if (XmlStreamUtils.isElement(reader, "definedNames")) {
                        readDefinedNamesInformation(reader);
                    }
                }
                if (inlinePluginHandler != null) {
                    inlinePluginHandler.handle(input, workbook, PluginUUID.WORKBOOK_INLINE_READER, options, null);
                }
            } finally {
                reader.close();
            }
        } catch (NotSupportedContentException exception) {
            throw exception;
        } catch (Exception exception) {
            throw new UncheckedIOException(
                    "The XML entry could not be read from the input stream. Please see the cause.",
                    new IOException(exception)
            );
        }
    }

    private void readProtectionInformation(XMLStreamReader reader) throws Exception {
        boolean lockWindows = parseBinaryBooleanAttribute(reader, "lockWindows");
        boolean lockStructure = parseBinaryBooleanAttribute(reader, "lockStructure");
        workbook.setWorkbookProtection(true, lockWindows, lockStructure, null);

        Document document = DocumentBuilderFactory.newInstance().newDocumentBuilder().newDocument();
        Element protection = document.createElement("workbookProtection");
        for (int i = 0; i < reader.getAttributeCount(); i++) {
            protection.setAttribute(reader.getAttributeLocalName(i), reader.getAttributeValue(i));
        }
        passwordReader.readXmlAttributes(protection);
        if (passwordReader.passwordIsSet()) {
            workbook.getWorkbookProtectionPassword().copyFrom(passwordReader);
        }
    }

    private void readDefinedNamesInformation(XMLStreamReader reader) throws XMLStreamException {
        int index = 0;
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT
                    && reader.getLocalName().equalsIgnoreCase("definedNames")) {
                return;
            }
            if (event != XMLStreamConstants.START_ELEMENT
                    || !reader.getLocalName().equalsIgnoreCase("definedName")) {
                continue;
            }
            DefinedNameDefinition definition = new DefinedNameDefinition();
            definition.setName(reader.getAttributeValue(null, "name"));
            definition.setComment(reader.getAttributeValue(null, "comment"));
            String localSheetId = reader.getAttributeValue(null, "localSheetId");
            if (localSheetId != null && !localSheetId.isEmpty()) {
                definition.setLocalSheetId(ParserUtils.parseInt(localSheetId));
            }
            definition.setReference(readDefinedNameReference(reader));
            workbook.getAuxiliaryData().setData(
                    PluginUUID.WORKBOOK_READER, PluginUUID.DEFINED_NAME_ENTITY, index, definition);
            index++;
        }
    }

    static String readDefinedNameReference(XMLStreamReader reader) throws XMLStreamException {
        StringBuilder builder = new StringBuilder();
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT) {
                break;
            }
            if (event == XMLStreamConstants.CHARACTERS
                    || event == XMLStreamConstants.CDATA
                    || event == XMLStreamConstants.SPACE) {
                builder.append(reader.getText());
            }
        }
        return builder.toString();
    }

    private void readViewInformation(XMLStreamReader reader) throws XMLStreamException {
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT
                    && reader.getLocalName().equalsIgnoreCase("bookViews")) {
                return;
            }
            if (event != XMLStreamConstants.START_ELEMENT
                    || !reader.getLocalName().equalsIgnoreCase("workbookView")) {
                continue;
            }
            String visibility = reader.getAttributeValue(null, "visibility");
            if (visibility != null && ParserUtils.toLower(visibility).equals("hidden")) {
                workbook.setHidden(true);
            }
            String activeTab = reader.getAttributeValue(null, "activeTab");
            if (activeTab != null && !activeTab.isEmpty()) {
                workbook.getAuxiliaryData().setData(
                        PluginUUID.WORKBOOK_READER,
                        PluginUUID.SELECTED_WORKSHEET_ENTITY,
                        ParserUtils.parseInt(activeTab)
                );
            }
        }
    }

    private void readWorksheetInformation(XMLStreamReader reader) throws XMLStreamException {
        int visibleWorksheetOrder = 0;
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT && reader.getLocalName().equalsIgnoreCase("sheets")) {
                return;
            }
            if (event != XMLStreamConstants.START_ELEMENT
                    || !reader.getLocalName().equalsIgnoreCase("sheet")) {
                continue;
            }
            try {
                String sheetName = reader.getAttributeValue(null, "name");
                if (sheetName == null) {
                    sheetName = "worksheet1";
                }
                int id = ParserUtils.parseInt(reader.getAttributeValue(null, "sheetId"));
                String relId = getAttributeByLocalName(reader, "id");
                String state = reader.getAttributeValue(null, "state");
                boolean hidden = state != null && ParserUtils.toLower(state).equals("hidden");
                WorksheetDefinition definition = new WorksheetDefinition(id, sheetName, relId);
                definition.setHidden(hidden);
                workbook.getAuxiliaryData().setData(
                        PluginUUID.WORKBOOK_READER,
                        PluginUUID.WORKSHEET_DEFINITION_ENTITY,
                        visibleWorksheetOrder,
                        definition
                );
                visibleWorksheetOrder++;
            } catch (Exception exception) {
                throw new XMLStreamException(
                        "The workbook information could not be resolved. Please see the cause.", exception);
            }
        }
    }

    private static boolean parseBinaryBooleanAttribute(XMLStreamReader reader, String name) {
        String value = reader.getAttributeValue(null, name);
        return value != null && ParserUtils.parseBinaryBoolean(value) == 1;
    }

    private static String getAttributeByLocalName(XMLStreamReader reader, String localName) {
        for (int i = 0; i < reader.getAttributeCount(); i++) {
            if (reader.getAttributeLocalName(i).equals(localName)) {
                return reader.getAttributeValue(i);
            }
        }
        return null;
    }
}

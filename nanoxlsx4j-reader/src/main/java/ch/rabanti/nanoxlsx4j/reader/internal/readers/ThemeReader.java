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

import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.colors.SrgbColor;
import ch.rabanti.nanoxlsx4j.colors.SystemColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.BaseColor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Options;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.DocumentReader;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;
import ch.rabanti.nanoxlsx4j.themes.ColorScheme;
import ch.rabanti.nanoxlsx4j.themes.Theme;
import ch.rabanti.nanoxlsx4j.utils.internal.xml.XmlStreamUtils;

/** Reader for theme definitions embedded in XLSX packages. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.THEME_READER)
class ThemeReader implements DocumentReader {

    private static final String DOCUMENT_TYPE =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

    private InputStream stream;
    private Workbook workbook;
    private Options options;
    private InlineReaderHandler inlinePluginHandler;

    /** Creates a theme reader. */
    ThemeReader() {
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
            ColorScheme colorScheme = null;
            XMLStreamReader reader = XmlStreamUtils.createInputFactory().createXMLStreamReader(input);
            try {
                while (reader.hasNext()) {
                    reader.next();
                    if (XmlStreamUtils.isElement(reader, "theme") && colorScheme == null) {
                        Theme theme = new Theme(reader.getAttributeValue(null, "name"));
                        colorScheme = new ColorScheme();
                        theme.setColors(colorScheme);
                        workbook.setWorkbookTheme(theme);
                    } else if (XmlStreamUtils.isElement(reader, "clrScheme") && colorScheme != null) {
                        readColorScheme(reader, colorScheme);
                    }
                }
                if (inlinePluginHandler != null) {
                    inlinePluginHandler.handle(input, workbook, PluginUUID.THEME_INLINE_READER, options, null);
                }
            } finally {
                reader.close();
            }
        } catch (Exception exception) {
            throw new UncheckedIOException(
                    "The XML entry could not be read from the input stream. Please see the cause.",
                    new IOException(exception)
            );
        }
    }

    private static void readColorScheme(XMLStreamReader reader, ColorScheme colorScheme)
            throws XMLStreamException, IOException {
        String name = reader.getAttributeValue(null, "name");
        colorScheme.setName(name == null ? "" : name);
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT
                    && reader.getLocalName().equalsIgnoreCase("clrScheme")) {
                return;
            }
            if (event != XMLStreamConstants.START_ELEMENT) {
                continue;
            }
            String slot = reader.getLocalName();
            BaseColor color = readColorEntry(reader, slot);
            switch (slot) {
                case "dk1" -> colorScheme.setDark1(color);
                case "lt1" -> colorScheme.setLight1(color);
                case "dk2" -> colorScheme.setDark2(color);
                case "lt2" -> colorScheme.setLight2(color);
                case "accent1" -> colorScheme.setAccent1(color);
                case "accent2" -> colorScheme.setAccent2(color);
                case "accent3" -> colorScheme.setAccent3(color);
                case "accent4" -> colorScheme.setAccent4(color);
                case "accent5" -> colorScheme.setAccent5(color);
                case "accent6" -> colorScheme.setAccent6(color);
                case "hlink" -> colorScheme.setHyperlink(color);
                case "folHlink" -> colorScheme.setFollowedHyperlink(color);
                default -> {
                    // Ignore non-color-scheme children.
                }
            }
        }
        throw new XMLStreamException("Unexpected end of XML while reading <clrScheme>", reader.getLocation());
    }

    private static BaseColor readColorEntry(XMLStreamReader reader, String slotName)
            throws XMLStreamException, IOException {
        BaseColor result = null;
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.END_ELEMENT && reader.getLocalName().equals(slotName)) {
                return result;
            }
            if (event != XMLStreamConstants.START_ELEMENT) {
                continue;
            }
            if (reader.getLocalName().equalsIgnoreCase("sysClr")) {
                String value = reader.getAttributeValue(null, "val");
                if (value == null || value.isEmpty()) {
                    throw new IOException("The system color entry was null or empty");
                }
                SystemColor color = new SystemColor(SystemColor.mapStringToValue(value));
                String lastColor = reader.getAttributeValue(null, "lastClr");
                if (lastColor != null) {
                    color.setLastColor(lastColor);
                }
                result = color;
            } else if (reader.getLocalName().equalsIgnoreCase("srgbClr")) {
                result = new SrgbColor(reader.getAttributeValue(null, "val"));
            }
        }
        throw new XMLStreamException("Unexpected end of XML while reading <" + slotName + ">", reader.getLocation());
    }
}

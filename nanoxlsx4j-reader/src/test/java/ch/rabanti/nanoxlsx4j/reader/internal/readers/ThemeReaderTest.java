package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.UncheckedIOException;
import java.lang.reflect.InvocationTargetException;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.themes.ColorScheme;

class ThemeReaderTest {

    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        ThemeReader reader = new ThemeReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        ThemeReader reader = new ThemeReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        ThemeReader reader = new ThemeReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }

    @Test
    @DisplayName("The theme reader reports an XML parsing error for a truncated color scheme")
    void truncatedThemeColorSchemeTest() {
        ThemeReader reader = new ThemeReader();
        var xml = ReaderXmlFixtures.truncatedXml(
                "theme", "http://schemas.openxmlformats.org/drawingml/2006/main",
                "<themeElements><clrScheme name=\"test\"><accent1><srgbClr val=\"123456\"/>"
        );
        reader.init(xml, new Workbook("sheet1"), new ReaderOptions(), null);

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertInstanceOf(XMLStreamException.class, failure.getCause().getCause());
    }

    @Test
    @DisplayName("The theme reader rejects an exhausted cursor before the color scheme closes")
    void colorSchemeCursorExhaustedTest() throws Exception {
        var readColorScheme = ThemeReader.class.getDeclaredMethod(
                "readColorScheme", XMLStreamReader.class, ColorScheme.class);
        readColorScheme.setAccessible(true);
        XMLStreamReader cursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement(
                "<clrScheme><accent1><srgbClr val=\"123456\"/></accent1></clrScheme>", "accent1");
        try {
            cursor.nextTag();
            InvocationTargetException failure = assertThrows(
                    InvocationTargetException.class,
                    () -> readColorScheme.invoke(null, cursor, new ColorScheme())
            );

            XMLStreamException cause = assertInstanceOf(XMLStreamException.class, failure.getCause());
            assertTrue(cause.getMessage().contains("Unexpected end of XML while reading <clrScheme>"));
        } finally {
            cursor.close();
        }
    }

    @Test
    @DisplayName("The theme reader rejects an exhausted cursor before the color entry closes")
    void colorEntryCursorExhaustedTest() throws Exception {
        var readColorEntry = ThemeReader.class.getDeclaredMethod(
                "readColorEntry", XMLStreamReader.class, String.class);
        readColorEntry.setAccessible(true);
        XMLStreamReader cursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement(
                "<accent1><srgbClr val=\"123456\"/></accent1>", "srgbClr");
        try {
            cursor.nextTag();
            InvocationTargetException failure = assertThrows(
                    InvocationTargetException.class,
                    () -> readColorEntry.invoke(null, cursor, "accent1")
            );

            XMLStreamException cause = assertInstanceOf(XMLStreamException.class, failure.getCause());
            assertTrue(cause.getMessage().contains("Unexpected end of XML while reading <accent1>"));
        } finally {
            cursor.close();
        }
    }
}

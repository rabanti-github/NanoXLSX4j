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

class SharedStringsReaderTest {
    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        SharedStringsReader reader = new SharedStringsReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        SharedStringsReader reader = new SharedStringsReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        SharedStringsReader reader = new SharedStringsReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }

    @Test
    @DisplayName("The shared strings reader rejects an unclosed item without adding its partial value")
    void unclosedSharedStringTest() {
        SharedStringsReader reader = new SharedStringsReader();
        reader.init(
                ReaderXmlFixtures.truncatedXml("sst", ReaderXmlFixtures.SPREADSHEET_NAMESPACE, "<si><t>partial</t>"),
                new Workbook("sheet1"), new ReaderOptions(), null
        );

        UncheckedIOException failure = assertThrows(UncheckedIOException.class, reader::execute);

        assertInstanceOf(XMLStreamException.class, failure.getCause().getCause());
        assertTrue(reader.getSharedStrings().isEmpty());
    }

    @Test
    @DisplayName("The shared strings reader throws if the cursor runs out of events before the item closes")
    void sharedStringCursorExhaustedTest() throws Exception {
        var readSharedString = SharedStringsReader.class.getDeclaredMethod(
                "readSharedString", XMLStreamReader.class, StringBuilder.class);
        readSharedString.setAccessible(true);
        // A real parser throws on truncated XML, so simulate a cursor that reports exhaustion instead.
        XMLStreamReader exhaustedCursor = ReaderXmlFixtures.cursorExhaustedAfterEndElement(
                "<si><t>partial</t></si>", "t");
        try {
            exhaustedCursor.nextTag();
            InvocationTargetException failure = assertThrows(
                    InvocationTargetException.class,
                    () -> readSharedString.invoke(new SharedStringsReader(), exhaustedCursor, new StringBuilder())
            );

            XMLStreamException cause = assertInstanceOf(XMLStreamException.class, failure.getCause());
            assertTrue(cause.getMessage().contains("Unexpected end of XML while reading a shared string item"));
        } finally {
            exhaustedCursor.close();
        }
    }
}

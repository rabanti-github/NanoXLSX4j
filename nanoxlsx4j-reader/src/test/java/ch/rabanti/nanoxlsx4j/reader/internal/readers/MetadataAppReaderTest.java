package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertSame;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.InlineReaderHandler;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;

class MetadataAppReaderTest {
    @Test
    @DisplayName("getWorkbook returns the workbook assigned through setWorkbook")
    void workbookGetSetTest() {
        MetadataAppReader reader = new MetadataAppReader();
        Workbook workbook = new Workbook("sheet1");

        reader.setWorkbook(workbook);

        assertSame(workbook, reader.getWorkbook());
    }

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        MetadataAppReader reader = new MetadataAppReader();
        ReaderOptions options = new ReaderOptions();

        reader.setOptions(options);

        assertSame(options, reader.getOptions());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        MetadataAppReader reader = new MetadataAppReader();
        InlineReaderHandler handler = ReaderPluginHandler::handleInlineQueuePlugins;

        reader.setInlinePluginHandler(handler);

        assertSame(handler, reader.getInlinePluginHandler());
    }
}

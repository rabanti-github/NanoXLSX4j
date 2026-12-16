package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertSame;

import java.util.function.BiConsumer;

import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;

class PreparingProcessorTest {
    @Test
    @DisplayName("getWriteContext returns the context assigned through setWriteContext")
    void writeContextGetSetTest() {
        PreparingProcessor processor = new PreparingProcessor();
        WriteContext context = new XlsxWriter(new Workbook("sheet1"));

        processor.setWriteContext(context);

        assertSame(context, processor.getWriteContext());
    }

    @Test
    @DisplayName("getInlinePluginHandler returns the handler assigned through setInlinePluginHandler")
    void inlinePluginHandlerGetSetTest() {
        PreparingProcessor processor = new PreparingProcessor();
        BiConsumer<WriteContext, String> handler = WriterPluginHandler::handleInlineQueueProcessorPlugins;

        processor.setInlinePluginHandler(handler);

        assertSame(handler, processor.getInlinePluginHandler());
    }
}

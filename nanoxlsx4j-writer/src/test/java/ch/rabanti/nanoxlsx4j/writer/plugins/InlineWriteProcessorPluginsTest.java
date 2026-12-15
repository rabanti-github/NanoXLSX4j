package ch.rabanti.nanoxlsx4j.writer.plugins;

import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.util.concurrent.atomic.AtomicBoolean;
import java.util.concurrent.atomic.AtomicReference;
import java.util.function.Consumer;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.Isolated;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.Workbook;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginInlineWriteProcessor;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.WriteContext;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxQueuePlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

@Isolated
public class InlineWriteProcessorPluginsTest extends WriterPluginTestSupport {
    private static final String FEATURE_UUID = "D68FD790-6620-44F7-91FA-26E58ED6A7BD";

    @AfterEach
    void clearExecuteAction() {
        CompatibilityInlineProcessor.executeAction = null;
    }

    @Test
    @DisplayName("Test marking a writer feature as prepared from an inline processor")
    void markFeatureAsPreparedTest() throws Exception {
        AtomicBoolean prepared = new AtomicBoolean();
        CompatibilityInlineProcessor.executeAction = processor -> {
            processor.markFeatureAsPrepared(FEATURE_UUID);
            prepared.set(processor.isFeaturePrepared(FEATURE_UUID));
        };

        executeWithInjectedProcessor();

        assertTrue(prepared.get());
    }

    @Test
    @DisplayName("Test checking an unprepared writer feature from an inline processor")
    void isFeaturePreparedTest() throws Exception {
        AtomicBoolean prepared = new AtomicBoolean(true);
        CompatibilityInlineProcessor.executeAction =
                processor -> prepared.set(processor.isFeaturePrepared(FEATURE_UUID));

        executeWithInjectedProcessor();

        assertFalse(prepared.get());
    }

    @ParameterizedTest
    @DisplayName("Test validation of writer feature UUIDs from an inline processor")
    @CsvSource(
            {
                    "true, ",
                    "true, ''",
                    "true, ' '",
                    "false, ",
                    "false, ''",
                    "false, ' '"
            }
    )
    void featureUuidValidationTest(boolean markFeature, String featureUuid) throws Exception {
        AtomicReference<IllegalArgumentException> validationException = new AtomicReference<>();
        CompatibilityInlineProcessor.executeAction = processor -> {
            IllegalArgumentException exception = assertThrows(
                    IllegalArgumentException.class, () -> {
                        if (markFeature) {
                            processor.markFeatureAsPrepared(featureUuid);
                        } else {
                            processor.isFeaturePrepared(featureUuid);
                        }
                    }
            );
            validationException.set(exception);
        };

        executeWithInjectedProcessor();

        assertNotNull(validationException.get());
    }

    @Test
    @DisplayName("A preparing inline processor updates the title before core metadata is written")
    void preparingInlineProcessorTest() throws Exception {
        initialize(PreparingInline.class);

        var entries = readZipEntries(saveWorkbook(new Workbook("test")));

        assertZipEntry(entries, "docProps/core.xml", "prepared title");
    }

    private static void executeWithInjectedProcessor() throws Exception {
        initialize(CompatibilityInlineProcessor.class);
        saveWorkbook(new Workbook("worksheet1"));
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "CompatibilityInlineProcessorTest",
            queueUuid = PluginUUID.COMPATIBILITY_INLINE_PROCESSOR
    )
    public static class CompatibilityInlineProcessor implements PluginInlineWriteProcessor {
        private static Consumer<CompatibilityInlineProcessor> executeAction;
        private WriteContext writeContext;

        @Override
        public WriteContext getWriteContext() {
            return writeContext;
        }

        @Override
        public void setWriteContext(WriteContext writeContext) {
            this.writeContext = writeContext;
        }

        @Override
        public void execute() {
            executeAction.accept(this);
        }

        @Override
        public void init(WriteContext context) {
            writeContext = context;
        }

        public void markFeatureAsPrepared(String featureUuid) {
            writeContext.markFeatureAsPrepared(featureUuid);
        }

        public boolean isFeaturePrepared(String featureUuid) {
            return writeContext.ssFeaturePrepared(featureUuid);
        }
    }

    @NanoXlsxQueuePlugin(
            pluginUuid = "TEST_PREPARING_INLINE",
            queueUuid = PluginUUID.PREPARING_INLINE_PROCESSOR
    )
    public static class PreparingInline implements PluginInlineWriteProcessor {
        private WriteContext context;

        @Override
        public WriteContext getWriteContext() {
            return context;
        }

        @Override
        public void setWriteContext(WriteContext context) {
            this.context = context;
        }

        @Override
        public void init(WriteContext context) {
            setWriteContext(context);
        }

        @Override
        public void execute() {
            context.getWorkbook().getWorkbookMetadata().setTitle("prepared title");
        }
    }
}

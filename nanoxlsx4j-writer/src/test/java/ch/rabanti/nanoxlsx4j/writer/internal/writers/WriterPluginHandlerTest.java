package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

class WriterPluginHandlerTest {
    @Test
    @DisplayName("resolvePlugin rejects a fallback that does not implement PluginProvider")
    void resolvePluginRejectsNonProviderFallbackTest() {
        Object fallback = new Object();

        IllegalArgumentException exception = assertThrows(
                IllegalArgumentException.class,
                () -> WriterPluginHandler.resolvePlugin(PluginUUID.STYLE_WRITER, Object.class, fallback)
        );

        assertEquals("Fallback must implement PluginProvider", exception.getMessage());
    }
}

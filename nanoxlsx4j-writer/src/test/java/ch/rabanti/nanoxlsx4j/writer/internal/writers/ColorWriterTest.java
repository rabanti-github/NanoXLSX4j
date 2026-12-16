package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertNull;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import ch.rabanti.nanoxlsx4j.colors.Color;

class ColorWriterTest {
    @Test
    @DisplayName("getAttributeValue returns null for an undefined color")
    void getAttributeValueForUndefinedColorTest() {
        ColorWriter writer = new ColorWriter();

        assertNull(writer.getAttributeValue(Color.createNone()));
    }
}

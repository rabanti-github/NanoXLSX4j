package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

class PlainTextTest {

    @ParameterizedTest
    @DisplayName("Test of the equals implementation of the PlainText class")
    @CsvSource(
            {
                    "test, test, true",
                    "'', '', true",
                    ", , true",
                    "test, test2, false",
                    ", test, false",
                    ", '', false",
                    "'', , false",
                    "test, , false"
            }
    )
    void plainTextEqualsTest(String thisValue, String otherValue, boolean expectedEquality) {
        PlainText plainText1 = new PlainText(thisValue);
        PlainText plainText2 = new PlainText(otherValue);
        assertEquals(expectedEquality, plainText1.equals(plainText2));
    }

    @Test
    @DisplayName("Test of the equals method on a different object type")
    void plainTextEqualsTest2() {
          PlainText plainText = new PlainText("test");
          assertFalse(plainText.equals("test2"));
    }

    @ParameterizedTest
    @DisplayName("Test of the hashCode implementation of the PlainText class")
    @CsvSource(
            {
                    "'', true",
                    "' ', false",
                    "Test, false",
                    ", true"}
    )
    void plainTextHashCodeTest(String value, boolean expectedZero) {
        // Java String.hashCode() returns zero for the empty string.
        PlainText plainText = new PlainText(value);
        if (expectedZero) {
            assertEquals(0, plainText.hashCode());
        } else {
            assertNotEquals(0, plainText.hashCode());
        }
    }
}

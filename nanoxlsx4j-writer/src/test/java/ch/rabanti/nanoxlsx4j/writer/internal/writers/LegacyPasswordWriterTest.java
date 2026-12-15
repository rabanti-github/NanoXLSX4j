package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;

class LegacyPasswordWriterTest {

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing copyFrom of LegacyPasswordWriter (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordWriterCopyFromTest(PasswordType type) {
        LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
        LegacyPasswordWriter writer2 = new LegacyPasswordWriter(type, "1337");
        assertThrows(UnsupportedOperationException.class, () -> writer.copyFrom(writer2));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing setPassword of LegacyPasswordWriter (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordWriterSetPasswordTest(PasswordType type) {
        LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
        assertThrows(UnsupportedOperationException.class, () -> writer.setPassword("test"));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing unsetPassword of LegacyPasswordWriter (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordWriterUnsetPasswordTest(PasswordType type) {
        LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
        assertThrows(UnsupportedOperationException.class, writer::unsetPassword);
    }

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing getPassword of LegacyPasswordWriter (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordWriterGetPasswordTest(PasswordType type) {
        LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
        assertThrows(UnsupportedOperationException.class, writer::getPassword);
    }
}

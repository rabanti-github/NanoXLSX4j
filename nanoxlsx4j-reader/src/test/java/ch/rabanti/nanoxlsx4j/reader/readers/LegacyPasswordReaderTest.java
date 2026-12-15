package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;

class LegacyPasswordReaderTest {

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing copyFrom of LegacyPasswordReader (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordReaderCopyFromTest(PasswordType type) {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        LegacyPasswordReader reader2 = new LegacyPasswordReader();
        reader.init(type, new ReaderOptions());
        reader2.init(type, new ReaderOptions());
        assertThrows(UnsupportedOperationException.class, () -> reader.copyFrom(reader2));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing setPassword of LegacyPasswordReader (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordReaderSetPasswordTest(PasswordType type) {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        reader.init(type, new ReaderOptions());
        assertThrows(UnsupportedOperationException.class, () -> reader.setPassword("test"));
    }

    @ParameterizedTest
    @DisplayName("Test of the failing attempt of accessing unsetPassword of LegacyPasswordReader (for code coverage)")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION",
                    "WORKSHEET_PROTECTION"}
    )
    void failingLegacyPasswordReaderUnsetPasswordTest(PasswordType type) {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        reader.init(type, new ReaderOptions());
        assertThrows(UnsupportedOperationException.class, reader::unsetPassword);
    }
}

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;

class LegacyPasswordReaderTest {

    @Test
    @DisplayName("getOptions returns the options assigned through setOptions")
    void optionsGetSetTest() {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        ReaderOptions options = new ReaderOptions();
        reader.init(PasswordType.WORKBOOK_PROTECTION, options);

        assertSame(options, reader.getOptions());
    }

    @ParameterizedTest
    @DisplayName("getType returns the protection type supplied to init")
    @EnumSource(PasswordType.class)
    void protectionTypeTest(PasswordType type) {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        reader.init(type, new ReaderOptions());

        assertSame(type, reader.getType());
    }

    @Test
    @DisplayName("setPasswordHash replaces the hash returned by getPasswordHash")
    void passwordHashGetSetTest() {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        reader.setPasswordHash("916A");

        reader.setPasswordHash("ABCD");

        assertEquals("ABCD", reader.getPasswordHash());
    }

    @Test
    @DisplayName("The reader records detection of a contemporary protection algorithm when configured to ignore it")
    void contemporaryAlgorithmDetectedTest() throws ParserConfigurationException {
        LegacyPasswordReader reader = new LegacyPasswordReader();
        ReaderOptions options = new ReaderOptions();
        options.setIgnoreNotSupportedPasswordAlgorithms(true);
        reader.init(PasswordType.WORKBOOK_PROTECTION, options);
        var element = DocumentBuilderFactory.newDefaultInstance().newDocumentBuilder()
                .newDocument().createElement("workbookProtection");
        element.setAttribute("workbookAlgorithmName", "SHA-512");
        assertFalse(reader.isContemporaryAlgorithmDetected());

        reader.readXmlAttributes(element);

        assertTrue(reader.isContemporaryAlgorithmDetected());
    }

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

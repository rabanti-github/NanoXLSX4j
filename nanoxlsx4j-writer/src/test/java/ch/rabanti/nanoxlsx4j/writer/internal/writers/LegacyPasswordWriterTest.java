package ch.rabanti.nanoxlsx4j.writer.internal.writers;

import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import ch.rabanti.nanoxlsx4j.LegacyPassword;
import ch.rabanti.nanoxlsx4j.enums.PasswordType;

public class LegacyPasswordWriterTest {

    @ParameterizedTest
    @DisplayName("test of the getter getPasswordType and the getter and setter of passwordHash")
    @CsvSource(
            {
                    "WORKBOOK_PROTECTION, AF04C",
                    "WORKSHEET_PROTECTION, D400A",
                    "WORKBOOK_PROTECTION, ",
                    "WORKSHEET_PROTECTION, "
            }
    )
    void workbookGetSetTest(PasswordType type, String hash) {
        LegacyPasswordWriter writer = new LegacyPasswordWriter(type, hash);

        assertSame(type, writer.getType());
        assertSame(hash, writer.getPasswordHash());

        writer.setPasswordHash("44AD9");

        assertSame("44AD9", writer.getPasswordHash());
    }

    @Test
    @DisplayName("Test of the expected exception of the 'getPassword' method")
    void getPasswordThrowsTest() {
        LegacyPasswordWriter writer = new LegacyPasswordWriter();
        assertThrows(
                UnsupportedOperationException.class, () -> {
                    String s = writer.getPassword();
                }
        );
    }

    @Test
    @DisplayName("Test of the expected exception of the 'setPassword' method")
    void setPasswordThrowsTest() {
        LegacyPasswordWriter writer = new LegacyPasswordWriter();
        assertThrows(
                UnsupportedOperationException.class, () -> {
                    writer.setPassword("test");
                }
        );
    }

    @Test
    @DisplayName("Test of the expected exception of the 'unsetPassword' method")
    void unsetPasswordThrowsTest() {
        LegacyPasswordWriter writer = new LegacyPasswordWriter();
        assertThrows(
                UnsupportedOperationException.class, writer::unsetPassword
        );
    }

    @Test
    @DisplayName("Test of the expected exception of the 'copyFrom' method")
    void copyFromThrowsTest() {
        LegacyPasswordWriter writer = new LegacyPasswordWriter();
        LegacyPassword password = new LegacyPassword(LegacyPassword.PasswordType.WORKBOOK_PROTECTION);
        assertThrows(
                UnsupportedOperationException.class, () -> {
                    writer.copyFrom(password);
                }
        );
    }

}


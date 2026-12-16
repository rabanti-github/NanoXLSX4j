/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.reader.internal.readers;

import org.w3c.dom.Element;

import ch.rabanti.nanoxlsx4j.enums.PasswordType;
import ch.rabanti.nanoxlsx4j.exceptions.NotSupportedContentException;
import ch.rabanti.nanoxlsx4j.internal.interfaces.Password;
import ch.rabanti.nanoxlsx4j.internal.interfaces.reader.PasswordReader;
import ch.rabanti.nanoxlsx4j.options.ReaderOptions;
import ch.rabanti.nanoxlsx4j.registry.NanoXlsxPlugin;
import ch.rabanti.nanoxlsx4j.registry.PluginUUID;

/** Reads legacy workbook and worksheet protection hashes. */
@NanoXlsxPlugin(pluginUuid = PluginUUID.PASSWORD_READER)
class LegacyPasswordReader implements PasswordReader {

    private String passwordHash;
    private boolean contemporaryAlgorithmDetected;
    private PasswordType type;
    private ReaderOptions options;

    /** Creates a legacy password reader. */
    LegacyPasswordReader() {
    }

    /** @return whether a contemporary password algorithm was detected */
    public boolean isContemporaryAlgorithmDetected() {
        return contemporaryAlgorithmDetected;
    }

    /** @return current password target */
    public PasswordType getType() {
        return type;
    }

    /** @return current reader options */
    public ReaderOptions getOptions() {
        return options;
    }

    @Override
    public String getPasswordHash() {
        return passwordHash;
    }

    @Override
    public void setPasswordHash(String hash) {
        passwordHash = hash;
    }

    @Override
    public void init(PasswordType type, ReaderOptions readerOptions) {
        this.type = type;
        this.options = readerOptions;
    }

    @Override
    public void readXmlAttributes(Element element) {
        String algorithmAttribute = type == PasswordType.WORKBOOK_PROTECTION
                ? "workbookAlgorithmName" : "algorithmName";
        if (element.hasAttribute(algorithmAttribute)) {
            if (options != null && options.getIgnoreNotSupportedPasswordAlgorithms()) {
                contemporaryAlgorithmDetected = true;
            } else {
                throw new NotSupportedContentException(
                        "A not supported, contemporary password algorithm for the worksheet protection was detected. "
                                +
                                "Check possible packages to add support to NanoXLSX4j, or ignore this error by a " +
                                "reader "
                                + "option");
            }
        }

        String passwordAttribute = type == PasswordType.WORKBOOK_PROTECTION
                ? "workbookPassword" : "password";
        if (element.hasAttribute(passwordAttribute)) {
            passwordHash = element.getAttribute(passwordAttribute);
        }
    }

    @Override
    public String getPassword() {
        return null;
    }

    @Override
    public boolean passwordIsSet() {
        return passwordHash != null || contemporaryAlgorithmDetected;
    }

    @Override
    public void copyFrom(Password passwordInstance) {
        throw new UnsupportedOperationException("Password readers cannot copy password instances");
    }

    @Override
    public void setPassword(String plainText) {
        throw new UnsupportedOperationException("Password readers cannot set plain-text passwords");
    }

    @Override
    public void unsetPassword() {
        throw new UnsupportedOperationException("Password readers cannot unset passwords");
    }
}
